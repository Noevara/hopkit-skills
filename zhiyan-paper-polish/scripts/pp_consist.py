"""全文统一：逐段润色看不到全文，最后单独扫一遍。

  unify(texts, target, terms)  美式 / 英式拼写、dataset / data set 这类写法统一，直接改（写成修订，类型「统一」）
  check(texts, kinds)          缩写没给全称、全称和缩写混用、数字写法、not only 没有 but、同一概念换着叫等，只提示不改
texts 是各段带 ⟦n⟧ 占位符的文字。只用标准库。
"""
from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass

from pp_check import sentences

TOKEN = re.compile(r"⟦\d+⟧")

# ---------------------------------------------------------------- 拼写对照表（美式 → 英式）

_IZE = ("organ real recogn util minim maxim summar emphas hypothes stabil visual categor priorit general standard random "
        "synthes immobil steril fertil hybrid polymer crystall mobil ion oxid metabol character normal optim local special "
        "central neutral symbol capital critic global harmon homogen initial internal memor modern parameter personal "
        "popular regular scrutin sensit social solubil theor vapor digit final formal ideal lyophil mineral colon custom "
        "author desensit deion").split()
_IZE_SUF = ("e", "es", "ed", "ing", "ation", "ations", "er", "ers")
_YSE = "analy cataly hydroly paraly dialy electroly".split()
_YSE_SUF = ("e", "ed", "ing", "er", "ers")  # 不收 -es：analyses 也是 analysis 的复数
_PAIRS = {
    # -or / -our
    "color": "colour", "colors": "colours", "colored": "coloured", "coloring": "colouring", "colorful": "colourful",
    "colorless": "colourless", "colorimetric": "colourimetric", "behavior": "behaviour", "behaviors": "behaviours",
    "behavioral": "behavioural", "behaviorally": "behaviourally", "favor": "favour", "favors": "favours",
    "favored": "favoured", "favoring": "favouring", "favorable": "favourable", "favorably": "favourably",
    "unfavorable": "unfavourable", "favorite": "favourite", "flavor": "flavour", "flavors": "flavours",
    "honor": "honour", "honored": "honoured", "humor": "humour", "labor": "labour", "labored": "laboured",
    "neighbor": "neighbour", "neighbors": "neighbours", "neighboring": "neighbouring", "neighborhood": "neighbourhood",
    "rumor": "rumour", "tumor": "tumour", "tumors": "tumours", "tumorigenesis": "tumourigenesis", "vapor": "vapour",
    "vapors": "vapours", "odor": "odour", "odors": "odours", "odorless": "odourless", "rigor": "rigour", "vigor": "vigour",
    "endeavor": "endeavour", "endeavors": "endeavours", "harbor": "harbour", "harbors": "harbours", "harbored": "harboured",
    "harboring": "harbouring",
    # -er / -re（单独的 meter 也指仪表，英式同样写 meter，不改）
    "center": "centre", "centers": "centres", "centered": "centred", "centering": "centring", "fiber": "fibre",
    "fibers": "fibres", "liter": "litre", "liters": "litres", "milliliter": "millilitre", "milliliters": "millilitres",
    "microliter": "microlitre", "microliters": "microlitres", "millimeter": "millimetre", "millimeters": "millimetres",
    "centimeter": "centimetre", "centimeters": "centimetres", "kilometer": "kilometre", "kilometers": "kilometres",
    "nanometer": "nanometre", "nanometers": "nanometres", "micrometer": "micrometre", "micrometers": "micrometres",
    "theater": "theatre", "caliber": "calibre", "luster": "lustre",
    # 双写 l
    "modeling": "modelling", "modeled": "modelled", "modeler": "modeller", "labeled": "labelled", "labeling": "labelling",
    "relabeled": "relabelled", "unlabeled": "unlabelled", "traveled": "travelled", "traveling": "travelling",
    "canceled": "cancelled", "canceling": "cancelling", "signaling": "signalling", "fueled": "fuelled",
    "totaled": "totalled", "channeled": "channelled", "leveled": "levelled", "tunneling": "tunnelling",
    "counseling": "counselling", "enrollment": "enrolment", "enrollments": "enrolments", "fulfill": "fulfil",
    "fulfills": "fulfils", "skillful": "skilful", "installment": "instalment",
    # ae / oe
    "anemia": "anaemia", "anemic": "anaemic", "hemoglobin": "haemoglobin", "hematology": "haematology",
    "hemorrhage": "haemorrhage", "hematoma": "haematoma", "hematopoietic": "haematopoietic", "hemolysis": "haemolysis",
    "leukemia": "leukaemia", "pediatric": "paediatric", "pediatrics": "paediatrics", "anesthesia": "anaesthesia",
    "anesthetic": "anaesthetic", "anesthetized": "anaesthetized", "edema": "oedema", "estrogen": "oestrogen",
    "fetus": "foetus", "fetal": "foetal", "esophagus": "oesophagus", "esophageal": "oesophageal", "diarrhea": "diarrhoea",
    "orthopedic": "orthopaedic", "gynecology": "gynaecology", "ischemia": "ischaemia", "ischemic": "ischaemic",
    "septicemia": "septicaemia", "archeology": "archaeology", "paleontology": "palaeontology",
    # 其他
    "gray": "grey", "aging": "ageing", "judgment": "judgement", "judgments": "judgements",
    "acknowledgment": "acknowledgement", "acknowledgments": "acknowledgements", "aluminum": "aluminium",
    "artifact": "artefact", "artifacts": "artefacts", "skeptical": "sceptical", "catalog": "catalogue",
    "catalogs": "catalogues", "defense": "defence", "offense": "offence", "maneuver": "manoeuvre",
}


def _table() -> dict[str, tuple[str, str]]:
    """{美式词: (英式词, 类别)}，类别 ize 单独处理（英式稿也可以用牛津拼法 -ize）。"""
    out = {}
    for s in _IZE:
        for suf in _IZE_SUF:
            us = s + "iz" + suf
            out[us] = (s + "is" + suf, "ize")
    for s in _YSE:
        for suf in _YSE_SUF:
            out[s + "z" + suf] = (s + "s" + suf, "yse")
    for us, uk in _PAIRS.items():
        out[us] = (uk, "other")
    return out


US_UK = _table()
UK_US = {uk: (us, cat) for us, (uk, cat) in US_UK.items()}
_WORD = re.compile(r"(?<![A-Za-z\-])[A-Za-z]+(?![A-Za-z])")


def _case_like(src: str, word: str) -> str:
    if src.isupper() and len(src) > 1:
        return word.upper()
    if src[:1].isupper():
        return word[:1].upper() + word[1:]
    return word


def spelling_counts(texts) -> dict[str, Counter]:
    """{类别: Counter(us=…, uk=…)}"""
    c = {"ize": Counter(), "yse": Counter(), "other": Counter()}
    for t in texts:
        for m in _WORD.finditer(TOKEN.sub(" ", t)):
            w = m.group().lower()
            if w in US_UK:
                c[US_UK[w][1]]["us"] += 1
            elif w in UK_US:
                c[UK_US[w][1]]["uk"] += 1
    return c


def detect_style(texts) -> str:
    c = spelling_counts(texts)
    us = sum(x["us"] for x in c.values())
    uk = sum(x["uk"] for x in c.values())
    return "uk" if uk > us else "us"


@dataclass
class Fix:
    ui: int       # 第几段（texts 的下标）
    old: str
    new: str
    why: str


@dataclass
class Note:
    ui: int | None   # None = 只进报告
    find: str        # 批注挂在这段里的哪几个字上（找不到就挂整段）
    text: str
    kind: str        # 缩写 / 写法 / 数字 / 句式 / 用词


# 同一个词的几种写法：每种写法是（单数, 复数），全文按用得最多的那种统一
VARIANT_EDIT = [
    (("dataset", "datasets"), ("data set", "data sets"), ("data-set", "data-sets")),
    (("database", "databases"), ("data base", "data bases"), ("data-base", "data-bases")),
    (("email", "emails"), ("e-mail", "e-mails")),
    (("online", "online"), ("on-line", "on-line")),
    (("website", "websites"), ("web site", "web sites"), ("web-site", "web-sites")),
]


def _rx_word(w: str) -> re.Pattern:
    return re.compile(rf"(?<![A-Za-z\-]){re.escape(w).replace(r'\ ', r'\s+')}(?![A-Za-z\-])", re.I)


def unify(texts: list[str], target: str, terms=()) -> tuple[list[str], list[Fix], list[str]]:
    """返回 (统一后的各段, 改动, 报告里的说明)。target: us / uk。"""
    terms_low = {t.lower() for t in terms}
    counts = spelling_counts(texts)
    ize_uk = target == "uk" and counts["ize"]["uk"] >= counts["ize"]["us"] and counts["ize"]["uk"] > 0
    fixes: list[Fix] = []
    out = list(texts)
    done = Counter()

    def to_target(w: str) -> str | None:
        lw = w.lower()
        if lw in terms_low:
            return None
        if target == "us" and lw in UK_US:
            return UK_US[lw][0]
        if target == "uk" and lw in US_UK:
            uk, cat = US_UK[lw]
            if cat == "ize" and not ize_uk:
                return None
            return uk
        return None

    for i, t in enumerate(out):
        def rep(m):
            new = to_target(m.group())
            if not new:
                return m.group()
            new = _case_like(m.group(), new)
            fixes.append(Fix(i, m.group(), new, f"全文统一用{'美式' if target == 'us' else '英式'}拼写"))
            done[(m.group().lower(), new.lower())] += 1
            return new
        out[i] = _WORD.sub(rep, t)

    notes = []
    if done:
        kinds = "、".join(f"{a} → {b}" for (a, b), _ in done.most_common(6))
        notes.append(f"拼写统一成{'美式' if target == 'us' else '英式'}：{kinds}" + ("等" if len(done) > 6 else "")
                     + f"，共 {sum(done.values())} 处")
    if target == "uk" and counts["ize"]["us"] and not ize_uk:
        notes.append("-ize 结尾的词（organize、characterize 等）按牛津拼法保留，英式期刊也接受；期刊要求 -ise 的话请在 Word 里替换")
    if target == "uk" and ize_uk and counts["ize"]["us"]:
        notes.append("稿子里 -ise 用得多，-ize 结尾的词也统一成了 -ise")

    for family in VARIANT_EDIT:
        cnt = Counter()
        for t in out:
            for style in family:
                cnt[style] += sum(len(_rx_word(f).findall(TOKEN.sub(" ", t))) for f in set(style))
        used = [st for st in family if cnt[st]]
        if len(used) < 2:
            continue
        best = max(family, key=lambda st: (cnt[st], st == family[0]))
        n = 0
        for i in range(len(out)):
            for style in family:
                if style == best:
                    continue
                for k, f in enumerate(style):
                    def rep(m, k=k):
                        nonlocal n
                        new = _case_like(m.group(), best[k])
                        fixes.append(Fix(i, m.group(), new, f"全文统一写成 {best[0]}"))
                        n += 1
                        return new
                    out[i] = _rx_word(f).sub(rep, out[i])
        notes.append(f"{' / '.join(st[0] for st in used)} 统一写成 {best[0]}，共 {n} 处")
    return out, fixes, notes


# ---------------------------------------------------------------- 只提示不改

COMMON_ABBR = set("DNA RNA cDNA mRNA tRNA rRNA miRNA siRNA ATP ADP NADH NADPH PCR qPCR RT USA US UK EU UN WHO ANOVA SD SE SEM CI "
                  "OR HR RR AUC ROC HIV AIDS COVID UV IR NMR MRI CT PET GPS ID ISO IEEE ACM PhD MSc BSc MD AI ML GDP CO2 "
                  "NaCl HCl KCl PBS DMSO EDTA SDS PAGE BSA FBS LED".split())
ABBR = re.compile(r"(?<![A-Za-z0-9\-])([A-Z][A-Za-z0-9]*[A-Z][A-Za-z0-9]*?)(s?)(?![A-Za-z0-9\-])")
ROMAN = re.compile(r"^[IVXLC]+$")
DEF_AFTER = re.compile(r"\(\s*([A-Z][A-Za-z0-9\-]*[A-Z0-9][A-Za-z0-9\-]*)s?\s*[;,)]")
NUM_START = re.compile(r"\s*[\"“(]?(\d+(?:\.\d+)?)\s+[a-z]")
PCT_SPACE = re.compile(r"\d\s+%")
PCT_TIGHT = re.compile(r"\d%")
BIG_COMMA = re.compile(r"(?<![\d.,])\d{1,3}(?:,\d{3})+(?![\d,])")
BIG_PLAIN = re.compile(r"(?<![\d.,])\d{4,}(?![\d.,])")
FIG_SHORT = re.compile(r"(?<![.!?]\s)\bFigs?\.\s*\d")
FIG_LONG = re.compile(r"(?<![.!?]\s)(?<!^)\bFigures?\s+\d")
EG_COMMA = re.compile(r"\b(e\.g|i\.e)\.,")
EG_BARE = re.compile(r"\b(e\.g|i\.e)\.(?!,)")
NOT_ONLY = re.compile(r"\bnot\s+only\b", re.I)
BUT_AFTER = re.compile(r"\b(?:but|also|as\s+well)\b", re.I)  # Not only did X, it also Y 也算写完了
CONCEPTS = [("participants", "subjects", "respondents", "interviewees")]


def _initials_match(words: list[str], abbr: str) -> int:
    """全称是括号前的最后几个词：首字母拼成缩写（Polymerase Chain Reaction），
    或者缩写的字母按顺序出现在这几个词里（abscisic acid → ABA）。返回用了几个词，对不上返回 0。"""
    letters = "".join(c for c in abbr.upper() if c.isalpha())
    stop = ("of", "and", "the", "in", "for", "to", "a", "an", "on", "with", "by")
    for k in range(1, min(len(words), len(letters) + 3) + 1):
        cand = words[-k:]
        if cand[0].lower() in stop:
            continue
        if "".join(w[0].upper() for w in cand if w.lower() not in stop) == letters:
            return k
    for k in range(1, min(len(words), len(letters)) + 1):
        cand = words[-k:]
        joined = "".join(cand).upper()
        if cand[0].lower() in stop or not joined.startswith(letters[0]):
            continue
        it = iter(joined)
        if all(c in it for c in letters):
            return k
    return 0


def check(texts: list[str], kinds: list[str]) -> list[Note]:
    """缩写、写法变体、数字写法、not only 缺 but、同一概念换着叫。kinds 和 texts 一一对应（body / abstract / caption / title）。"""
    notes: list[Note] = []
    plain = [TOKEN.sub(" ", t) for t in texts]

    # 缩写：摘要和正文各自第一次出现都要给全称（多数期刊要求两处分别定义）
    for scope in ("abstract", "main"):
        idx = [i for i, k in enumerate(kinds) if (k == "abstract") == (scope == "abstract") and k != "title"]
        defined: dict[str, str] = {}
        seen: set[str] = set()
        for i in idx:
            s = plain[i]
            for m in DEF_AFTER.finditer(s):
                ab = m.group(1)
                before = re.findall(r"[A-Za-z][A-Za-z\-]*", s[:m.start()])[-10:]
                k = _initials_match(before, ab)
                if k:
                    defined.setdefault(ab, " ".join(before[-k:]))
            for m in ABBR.finditer(s):
                ab = m.group(1)
                if ab in seen or ab in COMMON_ABBR or ROMAN.match(ab) or len(ab) < 2 or len(ab) > 10:
                    continue
                seen.add(ab)
                pre = s[max(0, m.start() - 2):m.start()]
                if ab in defined or pre.endswith("("):
                    continue
                if re.search(rf"\b{re.escape(ab)}\s*\(", s[m.start():m.start() + len(ab) + 3]):
                    continue
                where = "摘要" if scope == "abstract" else "正文"
                notes.append(Note(i, ab, f"缩写 {ab} 在{where}第一次出现，前面没有给全称。多数期刊要求第一次出现时写全称加括号，"
                                         f"如「full name ({ab})」；如果是领域里人人都知道的缩写，可以忽略", "缩写"))
        for ab, full in defined.items():
            rx = re.compile(rf"\b{re.escape(full)}\b(?!\s*\(\s*{re.escape(ab)})", re.I)
            later = sum(len(rx.findall(plain[i])) for i in idx)
            if later >= 1:
                notes.append(Note(None, "", f"{full}（{ab}）给了缩写之后，{'摘要' if scope == 'abstract' else '正文'}里还有 {later} 处"
                                            f"写的是全称，可以统一用 {ab}", "缩写"))

    allt = "\n".join(plain[i] for i, k in enumerate(kinds) if k != "title")
    # 写法变体（只提示）
    hy = Counter(m.group().lower() for m in re.finditer(r"\b[a-z]{3,}-[a-z]{3,}\b", allt))
    for h in hy:
        a, b = h.split("-", 1)
        sp = len(re.findall(rf"\b{a}\s+{b}\b", allt, re.I))
        cl = len(re.findall(rf"\b{a}{b}\b", allt, re.I))
        if sp or cl:
            alt = f"{a} {b}" if sp else f"{a}{b}"
            notes.append(Note(None, "", f"{h} 和 {alt} 两种写法都有（{hy[h]} 处 / {sp or cl} 处）。"
                                        f"作形容词放在名词前一般加连字符，其他位置不加，请按期刊要求统一", "写法"))
    fs, fl = len(FIG_SHORT.findall(allt)), len(FIG_LONG.findall(allt))
    if fs and fl:
        notes.append(Note(None, "", f"句中引用图时 Fig. 和 Figure 混用（{fs} 处 / {fl} 处），请按期刊要求统一（不少期刊句中用 Fig.、句首用 Figure）", "写法"))
    ec, eb = len(EG_COMMA.findall(allt)), len(EG_BARE.findall(allt))
    if ec and eb:
        notes.append(Note(None, "", f"e.g. / i.e. 后面有的加逗号、有的不加（{ec} 处 / {eb} 处）；美式一般加，英式一般不加", "写法"))

    # 数字写法（只提示）
    ps, pt = len(PCT_SPACE.findall(allt)), len(PCT_TIGHT.findall(allt))
    if ps and pt:
        notes.append(Note(None, "", f"百分号前有的空格、有的不空（{ps} 处 / {pt} 处），请按期刊要求统一", "数字"))
    bc = BIG_COMMA.findall(allt)
    bp = [x for x in BIG_PLAIN.findall(allt) if not (1800 <= int(x) <= 2100)]
    if bc and bp:
        notes.append(Note(None, "", f"四位以上的数字有的用千分位逗号（如 {bc[0]}）、有的不用（如 {bp[0]}），请统一", "数字"))
    for i, k in enumerate(kinds):
        if k == "title":
            continue
        for sent in sentences(plain[i]):
            m = NUM_START.match(sent)
            if m:
                notes.append(Note(i, m.group(1), f"句子以阿拉伯数字 {m.group(1)} 开头。英文论文一般不用数字开头，可以改成英文数词或调整语序", "数字"))
            m = NOT_ONLY.search(sent)
            if m and not BUT_AFTER.search(sent, m.end()):
                notes.append(Note(i, m.group(), f"这句有「{m.group()}」，后面没有对应的 but (also)，句子像是没写完。"
                                               "补半句会改动意思，程序没有改，请作者确认原意后自己补上或改写", "句式"))

    # 同一概念换着叫（只提示，作者定用哪个）
    for group in CONCEPTS:
        c = Counter()
        for w in group:
            c[w] = len(re.findall(rf"\b{w}\b", allt, re.I))
        used = [w for w in group if c[w]]
        if len(used) >= 2:
            notes.append(Note(None, "", f"{' / '.join(f'{w}（{c[w]} 处）' for w in used)} 混用。如果指的是同一批人，建议全文统一一种叫法", "用词"))
    return notes
