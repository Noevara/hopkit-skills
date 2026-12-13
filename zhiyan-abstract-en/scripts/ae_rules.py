"""英文摘要：读摘要（标题、正文、关键词），数词数，分出背景、目的、方法、结果、结论，核对字数上限、结构缺项、方法时态、缩写没定义、中文标点、中式英语、关键词个数、和中文摘要的数字对不上。"""
from __future__ import annotations

import re

import hk_route as hk

WORD = re.compile(r"[A-Za-z0-9]+(?:[-'’.][A-Za-z0-9]+)*%?")
MOVES = ("背景", "目的", "方法", "结果", "结论")
HEAD = {
    "背景": r"background|introduction|context|rationale",
    "目的": r"objectives?|purposes?|aims?|goals?",
    "方法": r"methods?|materials and methods|methodology|design|setting|participants|patients|approach|interventions?|measures?",
    "结果": r"results?|findings?|main outcome measures?|outcomes?",
    "结论": r"conclusions?|implications?|interpretation|significance|discussion",
}
HEAD_RE = re.compile(r"^\s*(" + "|".join(HEAD.values()) + r")\s*(?:and\s+\w+\s*)?[:：.]\s*", re.I)
CUE = {
    "背景": r"\b(?:is|are) (?:a|an|one of|widely|increasingly|commonly)\b|\bhas (?:been|become)\b|\bhave (?:been|become)\b|\bremains?\b|\bhowever\b|"
            r"little is known|few studies|limited (?:evidence|research)|in recent years|growing|\bunclear\b|\bchallenge",
    "目的": r"\baims?\b|\baimed\b|objective|purpose|this (?:study|paper|article|research) (?:investigates?|examines?|explores?|proposes?|presents?)|"
            r"we (?:investigate|investigated|examine|examined|explore|explored|propose|present)\b|to (?:investigate|examine|explore|evaluate|assess|determine|compare)",
    "方法": r"\busing\b|a total of|\bwere (?:\w+ly )?(?:recruited|randomi[sz]ed|assigned|included|divided|allocated|followed|enrolled|collected|measured|analy[sz]ed|surveyed|interviewed)|\bwas (?:conducted|performed|used|measured)|"
            r"data (?:were|was|are)|\bwe (?:used|use|applied|apply|employed|employ|developed|develop|designed|design|conducted|conduct|collected|collect|analy[sz]ed|analy[sz]e|built|trained)\b|"
            r"survey|questionnaire|interview|regression|randomi[sz]ed|cohort|cross-sectional|experiment|dataset|participants|sample of|model\b|simulation",
    "结果": r"results? (?:show|showed|indicate|indicated|reveal|revealed|suggest|demonstrate)|\bfound\b|significant|increased|decreased|reduced|improved|"
            r"\d+(?:\.\d+)?\s*%|\bp\s*[<=>]|achiev|outperform|accuracy|higher|lower|associated with|correlat",
    "结论": r"conclu|these findings|our findings|this study (?:provides|suggests|shows)|implication|suggests? that|should\b|future|recommend|highlight|"
            r"provides? (?:new )?(?:evidence|insights?)|may (?:help|be|serve)|contribut",
}
CHINGLISH = [
    (r"\bwith the (?:rapid )?development of\b", "With the (rapid) development of…", "开头套话，直接写研究的问题"),
    (r"\bmore and more\b", "more and more", "改成 increasingly / a growing number of"),
    (r"\band so on\b", "and so on", "删掉，或者把例子列全"),
    (r"\ba lot of\b|\blots of\b", "a lot of", "改成 many / substantial，或者写具体数字"),
    (r"\bplays? an? (?:very )?important role\b", "play an important role", "说清楚起什么作用"),
    (r"\b(?:make|do|made|did) (?:a )?research\b", "make / do a research", "改成 conduct research / study"),
    (r"\bresearches\b", "researches", "research 一般不可数，改成 studies"),
    (r"\b(?:informations|equipments|evidences|softwares|feedbacks|advices|knowledges)\b", "不可数名词加了 s", "information、equipment、evidence 这类词不加 s"),
    (r"\bin this paper,? (?:the )?author", "the author", "改成 we / this study"),
    (r"\bvery\b", "very", "学术摘要少用 very，换成具体程度"),
    (r"\bthe results? (?:shows?|showed) that\b(?=.*\bthe results? (?:shows?|showed) that\b)", "重复用 the results show that", "换个说法"),
    (r"\bhas been paid more attention\b|\battracts? more and more attention\b", "attract more and more attention", "改成 has received increasing attention"),
]
AB_OK = {"DNA", "RNA", "mRNA", "HIV", "AIDS", "USA", "US", "UK", "EU", "UN", "WHO", "GDP", "CEO", "PhD", "MRI", "CT", "ICU", "PCR",
         "IQ", "GPS", "CO2", "PM2.5", "SD", "CI", "OR", "HR", "RR", "COVID-19", "SARS-CoV-2", "AI", "IT", "BMI", "ID", "OK", "TV", "PDF", "PC",
         "AM", "PM", "UV", "LED", "pH", "BC", "AD", "II", "III", "IV", "VI", "VII", "VIII", "IX", "XI"}
PLACE = re.compile(r"\bX{2,}\b|_{3,}|\[(?:citation|ref|TBD|TODO|\.\.\.)[^\]]*\]|【[^】]{0,12}】|\bTODO\b|\bTBD\b|\(待补充\)|（待补充）", re.I)
UKUS = [("analyse", "analyze"), ("colour", "color"), ("behaviour", "behavior"), ("organisation", "organization"),
        ("centre", "center"), ("modelling", "modeling"), ("randomised", "randomized"), ("optimise", "optimize"),
        ("utilise", "utilize"), ("programme", "program"), ("characterise", "characterize")]


def words(s):
    return WORD.findall(s or "")


def nwords(s):
    return len(words(s))


def sentences(t):
    t = re.sub(r"\b(e\.g|i\.e|et al|vs|approx|Fig|No|cf)\.", lambda m: m[0].replace(".", "§"), t or "")
    out = [x.strip().replace("§", ".") for x in re.split(r"(?<=[.!?])\s+(?=[A-Z0-9(\"“])|\n+", t) if x.strip()]
    return out


class Abstract:
    """文件格式：可选「Title: …」；可选「Abstract」一行；正文（结构化摘要每段以 Background: 这类小标题开头）；可选「Keywords: …」"""

    def __init__(self, text, name=""):
        self.name = name
        self.title = ""
        self.keywords_raw = ""
        body = []
        for x in (text or "").splitlines():
            s = re.sub(r"^#+\s*", "", x.strip())
            if not s:
                body.append("")
                continue
            m = re.match(r"^(?:title|题目)\s*[:：]\s*(.+)$", s, re.I)
            if m and not self.title:
                self.title = m[1].strip()
                continue
            m = re.match(r"^(?:key\s*words?|index terms)\s*(?:[:：—–-]+)\s*(.*)$", s, re.I)
            if m:
                self.keywords_raw = m[1].strip()
                continue
            if re.fullmatch(r"abstract\s*[:：.]?", s, re.I):
                continue
            s = re.sub(r"^abstract\s*[:：.—–-]\s*", "", s, flags=re.I)
            body.append(s)
        self.body = "\n".join(body).strip()
        if not self.body:
            raise hk.UserError("没读到摘要正文")
        self.keywords = [k.strip(" .") for k in re.split(r"[;；,，]", self.keywords_raw) if k.strip(" .")]
        self.structured, self.parts = split_parts(self.body)

    @property
    def text(self):
        return self.body


def split_parts(body):
    """结构化摘要按小标题分；一段式的按每句的提示词分"""
    paras = [p.strip() for p in re.split(r"\n", body) if p.strip()]
    heads = [HEAD_RE.match(p) for p in paras]
    if sum(1 for h in heads if h) >= 3:
        parts = {k: [] for k in MOVES}
        cur = "背景"
        for p, h in zip(paras, heads):
            if h:
                lab = h[1].lower()
                cur = next(k for k in MOVES if re.fullmatch(HEAD[k], lab, re.I) or re.fullmatch(HEAD[k], lab.split()[0], re.I))
                p = p[h.end():]
            parts[cur].append(p)
        return True, {k: " ".join(v) for k, v in parts.items()}
    ss = sentences(body)
    tags = [tag_sentence(s, i, len(ss)) for i, s in enumerate(ss)]
    first = next((i for i, x in enumerate(tags) if x in ("目的", "方法")), 0)
    for i in range(first):
        if not re.search(r"\d", ss[i]):
            tags[i] = "背景"
    for i in range(1, len(tags)):
        if MOVES.index(tags[i]) < MOVES.index(tags[i - 1]) and tags[i] == "背景":
            tags[i] = tags[i - 1]
    parts = {k: " ".join(s for s, t in zip(ss, tags) if t == k) for k in MOVES}
    return False, parts


def tag_sentence(s, i, n):
    pos = i / max(n - 1, 1)
    best, score = "背景", -1.0
    for k, pat in CUE.items():
        sc = len(re.findall(pat, s, re.I)) * 1.0
        mid = MOVES.index(k) / 4
        sc += 0.6 - abs(pos - mid)
        if sc > score:
            best, score = k, sc
    return best


NUM_WORD = {w: str(i) for i, w in enumerate("zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen "
                                              "sixteen seventeen eighteen nineteen twenty".split())}
NUM_WORD.update({w: str(i) for i, w in enumerate("january february march april may june july august september october november december".split(), 1)})
NUM_WORD.update({"thirty": "30", "forty": "40", "fifty": "50", "hundred": "100", "half": "0.5", "twice": "2", "once": "1", "first": "1", "second": "2", "third": "3"})


def nums(s, words=False):
    out = set()
    if words:
        for w in re.findall(r"[A-Za-z]+", s or ""):
            if w.lower() in NUM_WORD and w != "may":
                out.add(NUM_WORD[w.lower()])
    for m in re.finditer(r"(?<![A-Za-z.\d])(\d+(?:,\d{3})*(?:\.\d+)?)\s*(%|％)?", s or ""):
        out.add(m[1].replace(",", "") + ("%" if m[2] else ""))
    return out


def tidy_num(v):
    v = v.rstrip("%")
    return v.rstrip("0").rstrip(".") if "." in v else v


# ---------------------------------------------------------------- 核对

def check(a, limit=0, min_words=0, cn=None, want_struct=None):
    out = []
    t = a.body
    n = nwords(t)
    ss = sentences(t)
    # 字数
    if limit and n > limit:
        out.append(("✘", f"正文 {n} 词，超出上限 {limit} 词 {n - limit} 词", "先删背景里的套话和方法里的细节，结果的关键数字留着"))
    elif not limit and n > 350:
        out.append(("提醒", f"正文 {n} 词，偏长", "多数期刊要 150–300 词，学位论文按学校规定；用 --limit 按要求查"))
    if min_words and n < min_words:
        out.append(("✘", f"正文 {n} 词，不到下限 {min_words} 词", "结果多写一两个关键数字，结论写清楚意义"))
    elif n < 80 and not (limit and n > limit * 0.8):
        out.append(("提醒", f"正文只有 {n} 词，偏短", "摘要要能单独看懂：目的、方法、主要结果（带数字）、结论都要有"))
    # 结构
    miss = [k for k in ("目的", "方法", "结果", "结论") if nwords(a.parts[k]) == 0]
    if want_struct and not a.structured:
        out.append(("✘", "要求结构化摘要，但没有小标题", "分段写成 Objective: / Methods: / Results: / Conclusions:，照期刊要求的小标题"))
    if miss:
        lv = "✘" if a.structured else "提醒"
        how = "结构化摘要缺这一段" if a.structured else "按句子判断没找到这一部分（机器按关键词猜的，可能不准）"
        out.append((lv, f"缺{'、'.join(miss)}：{how}", "摘要一般写全目的、方法、结果、结论；用 phrases 命令看常用句型"))
    if nwords(a.parts["背景"]) > max(60, n * 0.35):
        out.append(("提醒", f"背景写了 {nwords(a.parts['背景'])} 词，占比太大", "背景一两句就够，篇幅留给方法和结果"))
    if nwords(a.parts["结果"]) and not re.search(r"\d", a.parts["结果"]):
        out.append(("提醒", "结果里没有一个数字", "写出主要结果的数字：样本量、百分比、效应量、p 值、准确率"))
    # 方法时态
    meth = a.parts["方法"]
    past = re.findall(r"\b(?:were|was|used|applied|employed|collected|conducted|recruited|analy[sz]ed|measured|performed|developed|designed)\b", meth)
    pres = re.findall(r"\b(?:we (?:use|apply|employ|collect|conduct|recruit|analy[sz]e|measure|perform)|(?:is|are) (?:used|applied|collected|conducted|recruited|analy[sz]ed|measured))\b", meth, re.I)
    if past and pres:
        out.append(("提醒", f"方法部分时态不统一：既有「{past[0]}」又有「{pres[0]}」", "做过的研究一般用过去时；理工科写方法、模型也常用现在时，统一一种，以目标期刊为准"))
    # 缩写
    seen = {}
    for m in re.finditer(r"(?<![\w-])([A-Za-z]*[A-Z][A-Za-z0-9.-]*[A-Z0-9][A-Za-z0-9-]*)(?![\w-])", t):
        ab = m[1].rstrip(".-")
        if sum(1 for c in ab if c.isupper()) < 2 or ab in AB_OK or len(ab) > 12:
            continue
        seen.setdefault(ab, []).append(m.start())
    undef, before, once = [], [], []
    for ab, ps in seen.items():
        d = re.search(r"\(\s*" + re.escape(ab) + r"s?\s*[;,)]", t)
        if not d:
            undef.append(ab)
        elif ps[0] < d.start():
            before.append(ab)
        elif len(ps) == 1:
            once.append(ab)
    if undef:
        out.append(("提醒", f"缩写第一次出现没写全称：{'、'.join(undef[:5])}", "第一次写成「full name (ABBR)」，摘要和正文各定义一次"))
    if before:
        out.append(("提醒", f"缩写先用了才定义：{'、'.join(before[:5])}", "把「全称 (缩写)」挪到第一次出现的地方"))
    if once:
        out.append(("提醒", f"缩写只用了一次：{'、'.join(once[:5])}", "只出现一次的直接写全称，不用缩写"))
    # 中文和全角
    allt = "\n".join([a.title, t, a.keywords_raw])
    hz = re.findall(r"[一-鿿]+", allt)
    if hz:
        out.append(("✘", f"英文摘要里有中文：{'、'.join(dict.fromkeys(hz[:4]))}", "换成英文"))
    fw = sorted(set(re.findall(r"[，。；：（）“”‘’！？、％]", allt)))
    if fw:
        out.append(("✘", f"有中文标点：{' '.join(fw)}", "换成英文标点，逗号句号后面空一格"))
    if re.search(r"[a-z][,;](?=[A-Za-z])", t):
        out.append(("提醒", "逗号、分号后面没空格", "英文标点后空一格"))
    if re.search(r"\s[,.;:](?=\s|$)", t):
        out.append(("提醒", "标点前面多了空格", "英文标点紧跟前一个词"))
    if re.search(r"\b(?:don't|can't|won't|isn't|aren't|doesn't|didn't|it's|we're|they're|couldn't|wouldn't)\b", t, re.I):
        out.append(("提醒", "用了缩略形式（don't、it's）", "学术写作写全：do not、it is"))
    # 句子
    start_num = [s for s in ss if re.match(r"\d", s)]
    if start_num:
        out.append(("提醒", f"句子以阿拉伯数字开头：「{start_num[0][:30]}」", "改写成单词（Twenty patients…）或者调整语序"))
    longs = [s for s in ss if nwords(s) > 40]
    if longs:
        out.append(("提醒", f"有 {len(longs)} 句超过 40 词：「{longs[0][:40]}…」", "拆成两句"))
    low = [s for s in ss if re.match(r"[a-z]", s) and not re.match(r"(?:e\.g|i\.e|p\b|pH|mRNA|iPhone|et al)", s)]
    if low:
        out.append(("提醒", f"句首没大写：「{low[0][:30]}」", ""))
    keys = [re.sub(r"\W+", " ", s.lower()).strip() for s in ss if nwords(s) >= 6]
    dup = [k for k in set(keys) if keys.count(k) > 1]
    if dup:
        out.append(("提醒", f"有句子重复：「{dup[0][:40]}」", "删掉一处"))
    if re.search(r"\[\d+(?:[,–-]\d+)*\]|\([A-Z][a-z]+(?: et al\.?)?,? (?:19|20)\d\d\)", t):
        out.append(("提醒", "摘要里有引用标注", "摘要一般不引文献，删掉 [1] 或 (Smith, 2020)"))
    if re.search(r"\b(?:I|my|me)\b", t):
        out.append(("提醒", "用了 I / my", "改成 we 或被动语态；单人作者有的期刊也接受 we"))
    if re.search(r"\betc\.?", t):
        out.append(("提醒", "用了 etc.", "摘要里把要说的列全，或者用 such as 举例"))
    hits = []
    for pat, show, tip in CHINGLISH:
        if re.search(pat, t, re.I | re.S):
            hits.append((show, tip))
    for show, tip in hits[:6]:
        out.append(("提醒", f"中式英语、套话：{show}", tip))
    uk = [u for u, us in UKUS if re.search(rf"\b{u}", t, re.I)]
    us = [us for u, us in UKUS if re.search(rf"\b{us}", t, re.I)]
    if uk and us:
        out.append(("提醒", f"英式美式拼写混用：{uk[0]} 和 {us[0]}", "统一一种，按目标期刊要求"))
    if re.search(r"\bp\s*[=＝]\s*0?\.000\b", t, re.I):
        out.append(("提醒", "写了 p = 0.000", "p 值不会是 0，写成 p < 0.001"))
    # 关键词
    if not a.keywords:
        out.append(("提醒", "没有关键词", "最后一行写「Keywords: word1; word2; word3」，一般 3–8 个"))
    else:
        k = len(a.keywords)
        if k < 3 or k > 8:
            out.append(("提醒", f"关键词 {k} 个", "一般 3–8 个，以期刊要求为准"))
        seps = set(re.findall(r"[;；,，]", a.keywords_raw))
        if len(seps) > 1:
            out.append(("提醒", "关键词分隔符不统一", "统一用分号或逗号"))
        if len({x.lower() for x in a.keywords}) < k:
            out.append(("提醒", "关键词有重复", ""))
        caps = {x[:1].isupper() for x in a.keywords if not re.match(r"[A-Z]{2,}", x)}
        if len(caps) > 1:
            out.append(("提醒", "关键词大小写不统一", "全部小写（专有名词除外）或者全部首字母大写"))
        if a.title and all(x.lower() in a.title.lower() for x in a.keywords):
            out.append(("提醒", "关键词全在标题里出现过", "加一两个标题里没有的词，检索时能多被搜到"))
    # 占位
    ph = sorted({m[0] for m in PLACE.finditer(allt)})
    if ph:
        out.append(("✘", f"还有没填的地方：{'、'.join(ph[:5])}", ""))
    # 和中文摘要对照
    if cn is not None:
        out += compare_cn(a, cn)
    return out


def cn_parts(text):
    body, kw = [], ""
    for x in (text or "").splitlines():
        s = x.strip()
        m = re.match(r"^关键[词字]\s*[:：]\s*(.*)$", s)
        if m:
            kw = m[1]
            continue
        if re.fullmatch(r"(?:中文)?摘\s*要\s*[:：]?", s):
            continue
        body.append(re.sub(r"^摘\s*要\s*[:：]\s*", "", s))
    return "\n".join(body).strip(), [k.strip() for k in re.split(r"[;；,，、]", kw) if k.strip()]


def compare_cn(a, cn):
    out = []
    body, kws = cn
    zn = {tidy_num(v) for v in nums(body)}
    eb = re.sub(r"\[\d+(?:[,–-]\d+)*\]", "", a.body)
    en = {tidy_num(v) for v in nums(eb)}
    enw = en | {tidy_num(v) for v in nums(eb, True)}
    miss = sorted(zn - enw, key=lambda v: (len(v), v))
    extra = sorted(en - zn, key=lambda v: (len(v), v))
    if miss:
        out.append(("✘" if len(miss) >= 2 else "提醒", f"中文摘要里的数字英文里没有：{'、'.join(miss[:6])}", "核对是漏译还是写错；单位换算过的不算错"))
    if extra:
        out.append(("提醒", f"英文摘要里的数字中文里没有：{'、'.join(extra[:6])}", "核对两边是不是一致"))
    if kws and a.keywords and len(kws) != len(a.keywords):
        out.append(("提醒", f"中文关键词 {len(kws)} 个，英文 {len(a.keywords)} 个", "一般一一对应"))
    zh = len(re.findall(r"[一-鿿]", body))
    if zh and a.body:
        r = nwords(a.body) / zh
        if r < 0.35:
            out.append(("提醒", f"中文 {zh} 字，英文才 {nwords(a.body)} 词，英文可能漏了内容", "中英文摘要内容要对应；一般英文词数是中文字数的 0.5–0.8"))
        elif r > 1.1:
            out.append(("提醒", f"中文 {zh} 字，英文却有 {nwords(a.body)} 词，英文可能多写了", "中英文摘要内容要对应"))
    return out


# ---------------------------------------------------------------- 提纲、句型

SHARE = {"背景": .15, "目的": .10, "方法": .30, "结果": .35, "结论": .10}
TIPS = {
    "背景": "一两句：这个问题为什么重要、现在还缺什么",
    "目的": "一句：这项研究要回答什么问题",
    "方法": "研究设计、对象和样本量、时间地点、主要测量和分析方法",
    "结果": "主要发现，带数字（百分比、均值、效应量、p 值、准确率）",
    "结论": "一两句：结果说明了什么、有什么用；不夸大，不写正文里没有的",
}
LABEL = {"背景": "Background", "目的": "Objective", "方法": "Methods", "结果": "Results", "结论": "Conclusions"}
PHRASES = {
    "背景": ["X is a leading cause of …", "X has received increasing attention in …", "However, little is known about …",
             "Few studies have examined …", "It remains unclear whether …"],
    "目的": ["This study aimed to investigate …", "The purpose of this study was to …", "We examined whether …",
             "This paper proposes a … for …"],
    "方法": ["A cross-sectional survey was conducted among … (n = …).", "Participants were randomly assigned to … or …",
             "Data were collected from … between … and …", "… was analyzed using multiple linear regression.",
             "We developed a … based on … and evaluated it on …"],
    "结果": ["… was significantly higher in … than in … (… vs …, p < 0.05).", "… was associated with … (OR = …, 95% CI …).",
             "The proposed method achieved an accuracy of …%, outperforming …", "A total of … participants were included."],
    "结论": ["These findings suggest that …", "This study provides evidence that …", "… may help …",
             "Further research is needed to …"],
}


def outline(words, structured):
    return [(k, LABEL[k] if structured else "", round(words * SHARE[k] / 5) * 5, TIPS[k]) for k in MOVES]
