"""一致性线索：程序按规则扫稿件，找出审稿人常抓的内部矛盾和表述问题。

线索只是线索，不一定都是问题。Codex 逐条核实：是问题的写进审稿意见，不是的写明排除理由。
"""

from __future__ import annotations

import re
from collections import defaultdict

_SKIP_SECTION = re.compile(r"references?|bibliography|参考文献|acknowledg|致谢|author contributions?|作者贡献", re.I)
_SENT = re.compile(r"(?<=[.!?;])\s+(?=[A-Z(\[“\"])|(?<=[。！？；])")


_SENT_FULL = re.compile(r"(?<=[.!?])\s+(?=[A-Z(\[“\"])|(?<=[。！？])")


def _sentences(text: str, semicolon: bool = True) -> list[str]:
    rx = _SENT if semicolon else _SENT_FULL
    return [s.strip() for s in rx.split(text) if s.strip()]


def _clip(s: str, n: int = 220, focus: str = "") -> str:
    s = re.sub(r"\s+", " ", s).strip()
    if len(s) <= n:
        return s
    i = s.find(focus) if focus else -1
    if i < 0 or i + len(focus) <= n - 1:
        return s[: n - 1] + "…"
    # 要核对的数在句子后半段：截取它前后的部分，保证摘录里能看到这个数
    a = max(0, min(i - n // 2, len(s) - n + 2))
    a = s.rfind(" ", 0, a) + 1 if s.rfind(" ", 0, a) > a - 20 else a
    return "…" + s[a: a + n - 2].rstrip() + ("…" if a + n - 2 < len(s) else "")


def _num(s: str) -> float:
    return float(s.replace(",", "").replace("，", ""))


def _scan_units(units: list[dict]) -> list[dict]:
    out = []
    for u in units:
        if u.get("类别") == "标题" or _SKIP_SECTION.search(u.get("章节") or ""):
            continue
        out.append(u)
    return out


# ---------------------------------------------------------------- 数量前后不一

_NOUNS = {
    "patient": "patients?", "sample": "samples?", "cell": "cells", "nucleus": "nuclei", "section": "(?:tissue )?sections?",
    "slide": "slides?", "spot": "spots?", "dataset": "datasets?", "subject": "subjects?", "participant": "participants?",
    "case": "cases?", "image": "images?", "specimen": "specimens?", "tumor": "tumou?rs?", "mouse": "mice",
    "animal": "animals?", "donor": "donors?", "subtype": "(?:cell )?subtypes?", "cell type": "cell types?",
    "cell state": "(?:cell(?:ular)? )?states?", "cluster": "clusters?", "gene": "genes?", "respondent": "respondents?",
    "questionnaire": "questionnaires?", "trial": "trials?", "replicate": "replicates?", "class": "classes",
}
_EN_COUNT = re.compile(
    r"(?<![\w.,])(\d{1,3}(?:,\d{3})+|\d+)(?![\d.,]\d)\s+((?:[A-Za-z][\w\-/+]*\s+){0,3}?)(" +
    "|".join(f"(?P<g{i}>{p})" for i, p in enumerate(_NOUNS.values())) + r")\b", re.I)
_EN_KEYS = list(_NOUNS.keys())
_ZH_COUNT = re.compile(
    r"(\d{1,3}(?:[,，]\d{3})+|\d+)\s*(?:例|名|位|个|张|只|份|组|株|篇)?\s*"
    r"(患者|病人|病例|样本|标本|细胞|切片|数据集|受试者|被试|参与者|小鼠|大鼠|图像|基因|问卷|亚群|亚型)")
_ZH_NORM = {"病人": "患者", "病例": "患者", "标本": "样本", "被试": "受试者", "参与者": "受试者", "亚型": "亚群"}
_LABEL_BEFORE = re.compile(r"(?:Fig(?:ure)?s?\.?|Tables?|Section|Eq\.?|Step|Phase|Grade|Stage|Level)\s*S?$", re.I)
_ENTITY = re.compile(
    r"\b([A-Z][\w\-]*[A-Z0-9][\w\-]*(?:\s[A-Z0-9][\w\-]*){0,2})\s*\(\s*(?:n\s*=\s*)?(\d{1,3}(?:,\d{3})+|\d+)\s*"
    r"(?![<>≤≥⩽⩾=\d.,])([a-z]+)?", re.U)


def _counts(units):
    by_noun = defaultdict(lambda: defaultdict(list))  # noun -> value -> [(段, 句)]
    by_entity = defaultdict(lambda: defaultdict(list))
    for u in units:
        for sent in _sentences(u["文本"]):
            for m in _EN_COUNT.finditer(sent):
                v = _num(m.group(1))
                if v < 2 or (1900 <= v <= 2100 and "," not in m.group(1)) or _LABEL_BEFORE.search(sent[: m.start()]):
                    continue
                key = next(_EN_KEYS[i] for i in range(len(_EN_KEYS)) if m.group(f"g{i}"))
                by_noun[key][m.group(1).replace(",", "")].append((u["段"], sent))
            for m in _ZH_COUNT.finditer(sent):
                v = _num(m.group(1))
                if v < 2:
                    continue
                key = _ZH_NORM.get(m.group(2), m.group(2))
                by_noun[key][m.group(1).replace(",", "").replace("，", "")].append((u["段"], sent))
            for m in _ENTITY.finditer(sent):
                if _num(m.group(2)) < 2 or re.fullmatch(r"(?:Fig(?:ure)?|Table|Eq|Ref|Section)s?\.?", m.group(1), re.I):
                    continue
                by_entity[m.group(1)][m.group(2).replace(",", "")].append((u["段"], sent))
    return by_noun, by_entity


def _fmt_values(vals: dict, limit: int = 12) -> tuple[str, list]:
    items = sorted(vals.items(), key=lambda kv: (-len(kv[1]), float(kv[0])))[:limit]
    head = "、".join(f"{int(float(k)):,}（第{'、'.join(str(p) for p in sorted({x[0] for x in v})[:4])}段）"
                    for k, v in items)
    ex = [(v[0][0], v[0][1], _shown(k, v[0][1])) for k, v in items]
    return head, ex


def _shown(k: str, sent: str) -> str:
    """数在句子里的写法（可能带千分位逗号）。"""
    n = int(float(k))
    for form in (f"{n:,}", str(n), f"{n:,}".replace(",", "，")):
        if form in sent:
            return form
    return str(n)


def _close_pairs(vals: dict) -> list[str]:
    """数值相近（相差不到 10%）的两个数，最可能是同一组对象前后写得不一致。"""
    ns = sorted(float(k) for k in vals)
    return [f"{int(a):,} 与 {int(b):,}" for a, b in zip(ns, ns[1:]) if b - a <= max(1, b * 0.1) and b >= 10]


# ---------------------------------------------------------------- 比较说法与数字

_CLAIM = re.compile(r"\b(?:best|outperform\w*|superior\w*|surpass\w*|exceed\w*|state-of-the-art|higher than|better than)\b"
                    r"|最好|最优|最佳|优于|超过|高于", re.I)
_VS = re.compile(r"\b(?:compared (?:to|with)|versus|vs\.?|than|over|relative to|second[- ]best\w*|while)\b|相比|对比|而", re.I)
_LOWER_BETTER = re.compile(r"\b(?:error|loss|rmse|mse|mae|fid|perplexity|latency|p[- ]?values?|time|cost|ece|brier)\b"
                           r"|误差|损失|耗时", re.I)
_DEC = re.compile(r"(?<![\w.])(\d+\.\d+)(?!\d|\.\d)(%?)")


def _compare_claims(units):
    found = []
    for u in units:
        sents = _sentences(u["文本"], semicolon=False)
        para_claim = bool(_CLAIM.search(u["文本"]))
        for s in sents:
            if not para_claim or _LOWER_BETTER.search(s):
                continue
            m = _VS.search(s)
            if not m:
                continue
            before = [float(x) for x, _ in _DEC.findall(s[: m.start()])]
            after = [float(x) for x, _ in _DEC.findall(s[m.end():])]
            if not before or not after:
                continue
            if len(before) != len(after) and min(len(before), len(after)) > 1:
                continue
            k = min(len(before), len(after))
            pairs = list(zip(before[-k:], after[:k]))
            bad = [(a, b) for a, b in pairs if a < b]
            if bad:
                found.append((u["段"], s, bad))
    return found


# ---------------------------------------------------------------- 图表引用

_FIG_REF = re.compile(
    r"(?<![A-Za-z])(?:(?:Extended\s+Data|Supplementa(?:ry|l))\s+)?(Fig(?:ure)?s?\.?|图|Tables?|表)\s*(S?\d+)"
    r"((?:[A-Za-z](?![a-z]{2}|\d))(?:\s*[-–,]\s*[A-Za-z](?![a-z]{2}|\d)|[A-Za-z](?![a-z]{2}|\d))*)?", re.U)
_PANEL_RANGE = re.compile(r"\(([A-Za-z])\s*[-–]\s*([A-Za-z])\)")
_PANEL_ONE = re.compile(r"\(([A-Za-z])\)")
_PANEL_COLON = re.compile(r"(?:^|[.;]\s+)([a-z])\s*[:：]\s")


def _letters(spec: str) -> tuple[set, bool]:
    spec = (spec or "").replace(" ", "")
    out, odd = set(), False
    for part in spec.split(","):
        m = re.fullmatch(r"([A-Za-z])[-–]([A-Za-z])", part)
        if m:
            a, b = m.group(1).upper(), m.group(2).upper()
            if b < a:
                odd = True
                a, b = b, a
            out |= {chr(c) for c in range(ord(a), ord(b) + 1)}
        else:
            out |= {c.upper() for c in part if c.isalpha()}
    return out, odd


def _legend_panels(text: str) -> tuple[set, list]:
    singles = [m.group(1).upper() for m in _PANEL_ONE.finditer(text)]
    singles += [m.group(1).upper() for m in _PANEL_COLON.finditer(text)]
    panels = set(singles)
    for m in _PANEL_RANGE.finditer(text):
        a, b = sorted((m.group(1).upper(), m.group(2).upper()))
        panels |= {chr(c) for c in range(ord(a), ord(b) + 1)}
    seen, dup = set(), []
    for m in _PANEL_ONE.finditer(text):
        c = m.group(1).upper()
        tail = text[m.end(): m.end() + 2]
        if c in seen and tail[:1] == " " and tail[1:2].isupper():
            dup.append(c)
        seen.add(c)
    return panels, sorted(set(dup))


def _kind(word: str) -> str:
    return "表" if word.lower().startswith(("table", "表")) else "图"


def _figures(units, caption_of):
    legends = {}  # (图/表, 编号) -> (段, 文本)
    for u in units:
        if u.get("类别") in ("图注", "表注"):
            c = caption_of(u["文本"])
            if c and c not in legends:
                legends[c] = (u["段"], u["文本"])
    refs = defaultdict(list)  # (图/表, 编号) -> [(段, 句, 字母, 反序)]
    for u in units:
        if u.get("类别") in ("图注", "表注") and caption_of(u["文本"]):
            m = re.search(r"S?\d+", u["文本"])
            body = u["文本"][m.end():] if m else u["文本"]  # 图注开头的自身编号不算引用
        else:
            body = u["文本"]
        for s in _sentences(body):
            for m in _FIG_REF.finditer(s):
                letters, odd = _letters(m.group(3))
                refs[(_kind(m.group(1)), m.group(2).upper())].append((u["段"], s, letters, odd, m.group(0)))
    return legends, refs


def _seq_gaps(nums: list[str]) -> list[str]:
    gaps = []
    for prefix in ("", "S"):
        ns = sorted(int(n[len(prefix):]) for n in nums if (n.startswith("S") == (prefix == "S")) and n[len(prefix):].isdigit())
        if ns:
            gaps += [f"{prefix}{i}" for i in range(1, ns[-1] + 1) if i not in ns]
    return gaps


# ---------------------------------------------------------------- 统计、定位词、可获取性

_SIGNIF = re.compile(r"\bsignificant(?:ly)?\b|\bsignificance\b|显著", re.I)
_TEST = re.compile(r"\bp\s*[<>=≤≥]|\bp[- ]?values?\b|\bq\s*[<=]|\bFDR\b|\bt[- ]tests?\b|wilcoxon|mann[- ]whitney|chi[- ]?square"
                   r"|anova|kruskal|fisher|delong|bootstrap|permutation|log[- ]?rank|regression|confidence interval|\bCI\b"
                   r"|检验|置信区间|P\s*[<=]|\*", re.I)
_NOVEL = re.compile(r"\bfor the first time\b|\b(?:the )?first (?:to|study|report|time|demonstrat\w*|attempt)\b"
                    r"|\bnovel\b|\bpreviously (?:unrecognized|unknown|undescribed|unreported)\b|\bunprecedented\b"
                    r"|\bpioneer\w*\b|\bparadigm\b|\bbreakthrough\b|\bgroundbreaking\b"
                    r"|首次|首创|前所未有|填补.{0,4}空白|国际领先|突破性", re.I)
_AVAIL_BAD = re.compile(r"upon (?:publication|acceptance)|(?:as of|at) the (?:date|time) of publication"
                        r"|(?:upon|on) (?:reasonable )?request|available from the (?:corresponding )?authors?"
                        r"|will be (?:made )?(?:publicly |freely |openly )?(?:available|released|deposited|shared)"
                        r"|\bx{4,}\b|\bX{4,}\b|\bTBD\b|\[(?:link|url|doi)\]|to be (?:released|announced)"
                        r"|发表后|录用后|向作者索取|联系作者获取|另行公开", re.I)
_AVAIL_OK = re.compile(r"\bGSE\d+|\bPRJ[A-Z]{2}\d+|\bEGA[SD]\d+|\bE-MTAB-\d+|\bSRP\d+|zenodo|figshare|dryad|osf\.io"
                       r"|github\.com|gitlab|10\.\d{4,9}/|\bPDB\b|accession", re.I)
_AVAIL_SECTION = re.compile(r"data|code|software|availability|可用性|数据|代码", re.I)


def scan(units: list[dict], caption_of) -> list[dict]:
    """返回线索列表：{编号, 类型, 摘要, 位置: [段], 摘录: [(段, 句)]}。"""
    us = _scan_units(units)
    clues: list[dict] = []

    def add(kind, summary, ex):
        ex = [(e[0], _clip(e[1], focus=e[2] if len(e) > 2 else "")) for e in ex][:6]
        clues.append({"类型": kind, "摘要": summary, "位置": sorted({p for p, _ in ex}), "摘录": ex})

    # 1. 同一对象的样本量前后不一（高置信）
    by_noun, by_entity = _counts(us)
    for ent, vals in by_entity.items():
        if len(vals) >= 2:
            head, ex = _fmt_values(vals)
            add("数字不一致", f"「{ent}」后面括号里的数量前后不同：{head}", ex)
    # 2. 同一类计数出现多个数（需人工判断是不是同一个量）
    for noun, vals in sorted(by_noun.items(), key=lambda kv: -len(kv[1])):
        if len(vals) < 2:
            continue
        big = [k for k in vals if float(k) >= 1000]
        if len(vals) > 12 and len(big) < 2:
            continue
        head, ex = _fmt_values(vals)
        close = _close_pairs(vals)
        add("数字核对", f"「{noun}」在全文出现 {len(vals)} 个不同的数：{head}。请确认指的是不是同一组对象（总数、各平台、各分组），"
                     f"同一组对象的数字必须一致" + (f"。数值接近、最可能是同一组对象的：{'；'.join(close)}" if close else ""), ex)

    # 3. 比较说法与数字方向相反
    for p, s, bad in _compare_claims(us):
        pairs = "、".join(f"{a:g} 对 {b:g}" for a, b in bad)
        add("说法与数字不符", f"段落里有「最好 / 优于」一类说法，但这句的数字是本文更低（{pairs}）；指标若是越高越好，结论需要改", [(p, s)])

    # 4. 图表编号与面板
    legends, refs = _figures(us, caption_of)
    have = {k for k in legends}
    for kind in ("图", "表"):
        nums = [n for (k, n) in have if k == kind]
        gaps = _seq_gaps(nums)
        if nums and gaps:
            add("图表编号", f"{kind}注编号不连续，缺：{'、'.join(gaps)}", [])
        if nums:
            only_s = all(n.startswith("S") for n in nums)
            missing = sorted({n for (k, n) in refs if k == kind and (k, n) not in have
                              and not (only_s and (k, "S" + n) in have)},
                             key=lambda n: (n.startswith("S"), int(n.lstrip("S"))))
            if missing:
                ex = [refs[(kind, n)][0][:2] for n in missing]
                add("图表编号", f"正文引用了{kind} {'、'.join(missing)}，但稿件里没有对应的{kind}注", ex)
    for (kind, num), (p, text) in sorted(legends.items(), key=lambda kv: kv[1][0]):
        if kind != "图":
            continue
        panels, dup = _legend_panels(text)
        if dup:
            add("图注面板", f"Figure {num} 的图注里面板字母重复：{'、'.join(f'({d})' for d in dup)}", [(p, text)])
        if not panels:
            continue
        miss = defaultdict(list)
        for rp, s, letters, odd, raw in refs.get((kind, num), []):
            for c in sorted(letters - panels):
                miss[c].append((rp, s))
        if miss:
            ex = [v[0] for v in miss.values()]
            add("图注面板", f"正文引用了 Figure {num} 的面板 {'、'.join(sorted(miss))}，图注里没有这些面板"
                         f"（图注有：{''.join(sorted(panels))}）", ex)
    for (kind, num), lst in refs.items():
        for rp, s, letters, odd, raw in lst:
            if odd:
                add("图注面板", f"面板范围写反了：「{raw.strip()}」", [(rp, s)])
    # 补充表：逐个列出表题和引用句，供核对是否指向正确的表
    tab_lines, tab_ex = [], []
    for (kind, num), lst in sorted(refs.items(), key=lambda kv: (kv[0][1].startswith("S"), int(kv[0][1].lstrip("S")))):
        if kind != "表":
            continue
        title = legends.get((kind, num), legends.get((kind, "S" + num), (None, "")))[1]
        title = re.sub(r"^\S+\s+(?:Table\s+)?S?\d+[:.]?\s*", "", title)[:80] if title else "（稿件里没有这个表的表题）"
        tab_lines.append(f"Table {num}：{title}")
        tab_ex += [(rp, s) for rp, s, *_ in lst[:2]]
    if len(tab_lines) >= 2:
        clues.append({"类型": "表格引用核对", "摘要": "逐个核对正文引用的表和表题内容是否对得上：" + "；".join(tab_lines),
                      "位置": sorted({p for p, _ in tab_ex}), "摘录": [(p, _clip(s)) for p, s in tab_ex][:12]})

    # 5. 「显著」但附近没有检验
    sig = []
    for u in us:
        sents = _sentences(u["文本"])
        for i, s in enumerate(sents):
            if _SIGNIF.search(s) and not _TEST.search(" ".join(sents[max(0, i - 1): i + 2])):
                sig.append((u["段"], s))
    if sig:
        add("统计表述", f"有 {len(sig)} 处写了「significant / 显著」，同一句和前后句里没看到检验方法或 p 值，"
                     f"需要确认是统计学显著还是口语用法", sig)

    # 6. 定位词
    nov = [(u["段"], s) for u in us for s in _sentences(u["文本"]) if _NOVEL.search(s)]
    if nov:
        add("新意定位", f"有 {len(nov)} 处使用了「首次 / novel / previously unrecognized」一类定位词，"
                     f"需要和检索到的近期工作对照，看能不能成立", nov)

    # 7. 数据与代码可获取性
    bad = [(u["段"], s) for u in us for s in _sentences(u["文本"]) if _AVAIL_BAD.search(s)]
    if bad:
        add("可获取性", "数据、代码或补充材料写的是「发表后公开 / 向作者索取」或占位链接，审稿时无法核查", bad)
    has_section = any(u.get("类别") == "标题" and _AVAIL_SECTION.search(u["文本"]) and "availab" in u["文本"].lower()
                      or re.search(r"数据(?:与代码)?可用性|数据获取|代码获取", u["文本"]) and u.get("类别") == "标题"
                      for u in units)
    has_link = any(_AVAIL_OK.search(u["文本"]) for u in us)
    if not has_section:
        add("可获取性", "稿件里没有找到「Data / Code availability（数据与代码可用性）」小节", [])
    elif not has_link:
        add("可获取性", "可用性声明里没有数据库登记号、DOI 或代码仓库链接", [])

    for i, c in enumerate(clues, 1):
        c["编号"] = f"C{i}"
    return clues


def render(clues: list[dict]) -> str:
    out = ["# 一致性线索", "",
           "程序按规则扫出来的线索，**不一定都是问题**，也不代表问题只有这些。",
           "逐条核实原文：是问题的写进审稿意见（意见的「线索」字段填编号）；不是问题的在 审稿.json 的「线索处理」里写明排除理由。", ""]
    if not clues:
        out.append("（没有扫到线索。）")
    for c in clues:
        loc = f"（第 {'、'.join(map(str, c['位置'][:8]))} 段）" if c["位置"] else ""
        out.append(f"## {c['编号']}　{c['类型']}{loc}")
        out.append("")
        out.append(c["摘要"])
        out.append("")
        for p, s in c["摘录"]:
            out.append(f"- 第 {p} 段：{s}")
        out.append("")
    return "\n".join(out)
