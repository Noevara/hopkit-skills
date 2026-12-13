"""AI 写作痕迹自查：逐段找出套话、空泛无实、连接词堆砌、句长过于整齐等常见痕迹，给出改写方向和需要作者补充的内容；
另外查对话残留、占位符、零宽字符、形近字、隐藏文字等必须改的问题。也能按作者填的使用记录生成 AI 使用声明。

  check    <稿件.docx|.tex|.pdf|.md|.txt> [--out 结果目录]
  declare  --init <目录>                 生成「AI使用记录.md」模板
  declare  <AI使用记录.md> [--out 目录]   按记录生成「AI使用声明.md」

不给「AI 率」，也不预测知网、维普、万方等系统的结果；不改写稿件，改稿由作者完成。只读取稿件，不修改原文件。
"""

from __future__ import annotations

import argparse
import re
import shutil
import statistics
import sys
import time
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import mr_read as mr  # noqa: E402
import zy_privacy as zp  # noqa: E402

REPORT_NAME = "AI写作痕迹自查.md"
RECORD_NAME = "AI使用记录.md"
DECL_NAME = "AI使用声明.md"
FIX, SUGGEST, NOTE = "要改", "建议改", "留意"
SUGGEST_AT = 3
WEAK_KINDS = {"句长整齐", "破折号", "含糊", "总结收尾"}  # 单独出现时不报
UserError = mr.UserError


# ---------------------------------------------------------------- 规则

def _r(rx, label, fix, vague_only=False):
    return (re.compile(rx), label, fix, vague_only)


ZH_PHRASES = [
    _r(r"随着[^，。；]{1,20}的?(不断|快速|飞速|迅猛|日益|蓬勃)?(发展|进步|普及|深入|推进)", "随着……的发展",
       "开头的铺垫，删掉，直接从研究对象或要解决的问题说起"),
    _r(r"在当今|当今社会|新时代背景下|在这个[^，。]{1,10}的时代", "在当今……", "删掉时代铺垫，直接说问题"),
    _r(r"日益(凸显|受到[^，。]{0,14}关注|成为)|引起了?[^，。]{0,8}广泛关注|受到了?越来越多的关注", "日益受到关注",
       "写清楚是哪些研究在关注，引一两篇代表文献"),
    _r(r"具有(十分|非常|极其|极为)?重要的?(理论|现实|实践|学术|应用)?(意义|价值)", "具有重要意义",
       "写清楚具体解决了什么问题、对谁有用"),
    _r(r"(起着?|发挥着?)(越来越|日益|至关|非常|十分|极其)?(重要|关键|核心|不可替代)的?作用", "发挥着重要作用",
       "写清楚起什么作用、通过什么机制，最好有数据或文献"),
    _r(r"扮演着?[^，。]{0,4}(重要|关键|核心)的?角色", "扮演着重要角色", "常见的翻译腔，改成具体作用"),
    _r(r"至关重要|不可或缺|举足轻重|不容忽视", "至关重要 / 不可或缺", "说清楚为什么重要，或删掉"),
    _r(r"提供了?(新的|有益的|重要的|有力的|全新的)?(思路|视角|参考|借鉴|依据|支撑|启示)", "提供了新的思路",
       "写出提供了什么：一个方法、一组数据，还是一个结论"),
    _r(r"奠定了?(坚实的?|良好的?|重要的?)?基础", "奠定了坚实基础", "写出后续工作具体用到了什么"),
    _r(r"具有(广阔|广泛|良好|巨大)的?(应用)?(前景|潜力)", "具有广阔前景", "写出能用在哪个具体场景，或删掉"),
    _r(r"值得(注意|一提|关注)的是", "值得注意的是", "删掉，直接说那件事"),
    _r(r"凸显了?[^，。]{0,12}的(重要性|必要性|紧迫性)", "凸显了……的重要性", "常见的翻译腔，直接说结论"),
    _r(r"面临着?(诸多|严峻的?|巨大的?)(挑战|困难)|机遇与挑战并存", "面临诸多挑战", "列出一两个具体挑战"),
    _r(r"呈现出?(多元化|多样化|复杂化|快速增长)的?(趋势|特点|态势)", "呈现出多元化趋势", "用数据说明趋势"),
    _r(r"全方位|多维度|多层次|全链路|系统性地", "多维度 / 全方位", "说具体是哪几个方面"),
    _r(r"开启[^，。]{0,8}(新篇章|新征程)|注入(新的?)?(活力|动力)|迈上新台阶|方兴未艾|如火如荼|蓬勃发展",
       "口号式表达", "论文里不用，删掉"),
    _r(r"赋能|助力|抓手|底层逻辑|闭环", "赋能 / 助力", "换成具体动作"),
    _r(r"有效(提升|提高|促进|解决|改善|增强)了?|显著(提升|提高|改善|增强)了?", "有效提升 / 显著改善",
       "写出提升了多少、和什么比", vague_only=True),
]

EN_STRONG = [
    r"delv(e|es|ed|ing)", r"tapestry", r"intricac(y|ies)|intricate", r"meticulous(ly)?", r"commendabl[ey]",
    r"showcas(e|es|ed|ing)", r"pivotal", r"underscor(e|es|ed|ing)", r"realms?", r"multifaceted", r"testament",
    r"ever-evolving|ever-changing", r"paramount", r"invaluable", r"noteworthy", r"groundbreaking",
    r"seamless(ly)?", r"unwavering", r"embark(s|ed|ing)?", r"shed(s|ding)? (new )?light on", r"nuanced",
    r"cutting-edge", r"holistic", r"harness(es|ed|ing)?", r"bolster(s|ed|ing)?", r"foster(s|ed|ing)?",
    r"garner(s|ed|ing)?", r"navigat(e|es|ing) the (complex|intricac)\w*", r"plays? an? (crucial|pivotal|vital) role",
    r"(it is|it's) (worth|important to) not(ing|e) that", r"paves? the way", r"in today's (fast-paced|digital|rapidly)",
]
EN_WEAK = [r"crucial", r"comprehensive(ly)?", r"notably", r"moreover", r"furthermore", r"additionally",
           r"enhanc(e|es|ed|ing)", r"insights?", r"landscape", r"vital", r"valuable", r"potential",
           r"robust", r"leverag(e|es|ed|ing)", r"streamlin(e|ed|ing)"]
EN_STRONG_RX = [re.compile(rf"\b({w})\b", re.I) for w in EN_STRONG]
EN_WEAK_RX = [re.compile(rf"\b({w})\b", re.I) for w in EN_WEAK]

ZH_CONN = re.compile(r"^(首先|其次|再次|最后|此外|另外|同时|与此同时|然而|但是|因此|所以|总之|综上所述|综上|由此可见|可见|"
                     r"进一步(地|而言)?|值得注意的是|具体而言|具体来说|换言之|一方面|另一方面|不仅如此|更重要的是|总的来说|"
                     r"从而|而且|并且|基于此|在此基础上|鉴于此)")
EN_CONN = re.compile(r"^(Moreover|Furthermore|Additionally|In addition|Notably|Importantly|Consequently|Therefore|"
                     r"Thus|Hence|However|Overall|In conclusion|In summary|Ultimately|Specifically|Similarly|"
                     r"Meanwhile|Subsequently|Interestingly|Accordingly)\b")
ZH_CLOSE = re.compile(r"^(综上所述|总之|总而言之|总的来说|由此可见|因此，?(本研究|该研究|这一?研究)|"
                      r"这(一|些)?(研究|发现|结果|工作)?(为|对)[^。]{0,40}(具有|提供|奠定))")
EN_CLOSE = re.compile(r"^(Overall|In conclusion|In summary|Taken together|Ultimately|In essence)\b|"
                      r"paves? the way|opens? (up )?new avenues|holds? (great|significant|considerable) promise", re.I)
CLOSE_OK_SEC = re.compile(r"结论|总结|结语|讨论|摘要|展望|Conclusion|Summary|Discussion|Abstract|Outlook", re.I)
ZH_HEDGE = re.compile(r"在一定程度上|一定的(影响|作用|意义|价值)|可能会|或许|有望|有助于")
EN_HEDGE = re.compile(r"\b(may|might|could|potentially|arguably|to some extent|it is possible)\b", re.I)
ZH_EVAL = re.compile(r"重要|关键|显著|有效|广泛|深远|巨大|极大|核心|重大|积极|良好|突出|日益|不断|深刻")
EN_EVAL = re.compile(r"\b(important|crucial|significant(ly)?|essential|key|critical|vital|effective(ly)?|valuable|"
                     r"profound|substantial|considerable|remarkabl[ey]|novel|promising)\b", re.I)

CITE = re.compile(r"\[\d+(?:\s*[-–,，]\s*\d+)*\]|\\cite\w*\{|[（(][^（）()]{1,40}[，,]\s*(?:19|20)\d{2}[a-z]?[）)]|"
                  r"et al\.|等人?\s*[\[（(]|\^\{?\d|[¹²³⁴⁵⁶⁷⁸⁹]")
QUOTE = re.compile(r"[「“\"][^」”\"]{2,}[」”\"]")
ACRONYM = re.compile(r"\b[A-Z][A-Z0-9]{1,}[a-z]?\b")

RESIDUE = [
    (re.compile(r"以下是[^。\n]{0,20}(润色|修改|改写|翻译|优化|版本|内容|建议|回答)"), "AI 对话的开场白"),
    (re.compile(r"作为(一个|一名)?\s*(AI|人工智能|语言模型|大模型|AI 助手)|我(是|作为)(一个)?\s*(AI|人工智能|语言模型)"), "AI 自称"),
    (re.compile(r"希望(以上|这些|本次)?(内容|回答|建议|修改)?(能)?对(你|您)有所?帮助"), "AI 对话的结束语"),
    (re.compile(r"如果(你|您)(还)?(需要|有其他|想要)[^。\n]{0,30}(请|随时|可以)"), "AI 对话的结束语"),
    (re.compile(r"(当然|好的)[！!，,]\s*(以下|这是|下面|我)"), "AI 对话的开场白"),
    (re.compile(r"截至我的知识|我的知识(截止|更新)|我无法(访问|浏览|联网)"), "AI 自称"),
    (re.compile(r"(修改|润色|改写)(后的?(版本|内容|段落)|说明)[:：]"), "AI 对话的开场白"),
    (re.compile(r"【(此处|插入|待补充|请补充|请插入|请填写|填写)[^】]{0,30}】|[\[［](插入|此处|引用|请补充)[^\]］]{0,30}[\]］]|"
                r"（(此处|请)(插入|补充|添加)[^）]{0,30}）"), "没填的占位符"),
    (re.compile(r"\bAs an AI\b|\bas an AI language model\b|\bI hope this helps\b|\bCertainly[!,]\s*(here|below)|"
                r"\bHere(?:'s| is) (?:a|the|your) (?:revised|polished|rewritten|improved|refined)\b|\bFeel free to\b|"
                r"\bas of my (?:knowledge|last) (?:cutoff|update)\b|\bRegenerate response\b", re.I), "AI 对话残留"),
    (re.compile(r"\[(?:insert|citation needed|add (?:reference|citation)|placeholder|author name)[^\]]{0,40}\]", re.I),
     "没填的占位符"),
]
MD_RESIDUE = re.compile(r"^\s*#{1,4}\s+\S|\*\*[^*\n]{2,40}\*\*|^\s*[-*]\s+\*\*|^\s*```")
ZERO_WIDTH = re.compile(r"[​‌‍⁠᠎]|(?<=.)﻿")
MIXED_SCRIPT = re.compile(r"\b(?=\w*[A-Za-z])(?=\w*[Ѐ-ӿ])\w+")
REF_HEAD = re.compile(r"^(?:[\d.\s]*|第[一二三四五六七八九十\d]+[章节]\s*)?(参考文献|References|Bibliography|REFERENCES|Works Cited)\s*$")
BACK_HEAD = re.compile(r"致谢|附录|Acknowledg|Appendix", re.I)
REF_ENTRY = re.compile(r"^\s*\[\d+\]\s*\S|\[[JMDCRSNZP](?:/OL)?\]|^\s*\d+\.\s+[A-Z][a-z]+,\s+[A-Z]\.")
KEYWORDS = re.compile(r"^\s*(关键词|关键字|Key\s*words?|Index Terms)\s*[:：]", re.I)


# ---------------------------------------------------------------- 文本工具

def snippet(s: str, n: int = 60) -> str:
    s = re.sub(r"\s+", " ", s).strip().replace("|", "/")
    return s if len(s) <= n else s[:n] + "…"


def zh_sentences(t: str) -> list[str]:
    return [s.strip() for s in re.split(r"(?<=[。！？!?])", t) if len(s.strip()) >= 4]


_ABBR = re.compile(r"\b(et al|e\.g|i\.e|Fig|Figs|Eq|Eqs|Ref|Refs|vs|approx|No|Dr|Mr|Ms|cf|Tab)\.", re.I)


def en_sentences(t: str) -> list[str]:
    t = _ABBR.sub(lambda m: m.group(0).replace(".", "∯"), t)
    parts = re.split(r"(?<=[.!?])\s+(?=[A-Z(\"“])", t)
    return [p.replace("∯", ".").strip() for p in parts if len(p.split()) >= 3]


def zh_len(s: str) -> int:
    return len(re.sub(r"\s", "", s))


def cv(lengths: list[int]) -> float | None:
    if len(lengths) < 5:
        return None
    m = statistics.mean(lengths)
    return statistics.pstdev(lengths) / m if m else None


def is_specific(t: str, zh: bool) -> bool:
    if re.search(r"\d", t) or CITE.search(t) or QUOTE.search(t):
        return True
    if zh:
        return len(re.findall(r"[A-Za-z][A-Za-z0-9\-]+", t)) >= 2
    return len(ACRONYM.findall(t)) >= 1


# ---------------------------------------------------------------- 逐段检查

class Para:
    def __init__(self, u: dict, zh: bool):
        self.u, self.zh = u, zh
        self.text = u["文本"]
        self.signals: list[tuple[str, int, str]] = []  # (类别, 分, 说明)
        self.phrases: list[tuple[str, str, str]] = []  # (原文, 标签, 改法)
        self.asks: list[str] = []
        self.ways: list[str] = []

    @property
    def score(self) -> int:
        return sum(s[1] for s in self.signals)

    @property
    def level(self) -> str:
        if not any(s[0] not in WEAK_KINDS for s in self.signals):
            return ""
        return SUGGEST if self.score >= SUGGEST_AT else NOTE

    def loc(self) -> str:
        s = f"第 {self.u['段']} 段"
        if self.u.get("页"):
            s += f"（第 {self.u['页']} 页）"
        sec = self.u.get("章节") or ""
        return s + (f"·{snippet(sec, 18)}" if sec else "")


def check_para(p: Para):
    t, zh = p.text, p.zh
    sents = zh_sentences(t) if zh else en_sentences(t)
    size = zh_len(t) if zh else len(t.split())
    specific = is_specific(t, zh)

    if zh:
        seen = set()
        for rx, label, fix, vague_only in ZH_PHRASES:
            if vague_only and specific:
                continue
            m = rx.search(t)
            if m and label not in seen:
                seen.add(label)
                p.phrases.append((m.group(0), label, fix))
        if p.phrases:
            p.signals.append(("套话", min(3, len(p.phrases)),
                              "套话 " + "、".join(f"「{h}」" for h, _, _ in p.phrases[:4])))
    else:
        strong = []
        for rx in EN_STRONG_RX:
            m = rx.search(t)
            if m and m.group(0).lower() not in strong:
                strong.append(m.group(0).lower())
        weak = [m.group(0).lower() for rx in EN_WEAK_RX for m in [rx.search(t)] if m]
        pts = min(3, len(strong)) + (1 if len(weak) >= 4 else 0)
        if pts:
            words = strong + (weak if len(weak) >= 4 else [])
            p.phrases = [(w, w, "") for w in words]
            p.signals.append(("高频词", min(3, pts), "AI 高频词 " + "、".join(words[:6])))

    evals = len((ZH_EVAL if zh else EN_EVAL).findall(t))
    long_enough, very_long = (120, 150) if zh else (80, 110)
    if not specific and size >= long_enough and evals >= 2:
        p.signals.append(("空泛", 2, f"全段 {size} {'字' if zh else '词'}，有「重要、显著」这类评价，却没有数据、文献或具体对象"))
    elif not specific and size >= very_long:
        p.signals.append(("空泛", 1, f"全段 {size} {'字' if zh else '词'}，没有数据、文献或具体对象"))

    conn = ZH_CONN if zh else EN_CONN
    nc = sum(1 for s in sents if conn.match(s))
    if len(sents) >= 4 and nc >= 3 and nc / len(sents) >= 0.6:
        p.signals.append(("连接词", 2 if nc / len(sents) >= 0.8 else 1, f"{len(sents)} 句里 {nc} 句用连接词开头"))

    if zh:
        clauses = [c.strip() for c in re.split(r"[。；！？]", t) if zh_len(c) >= 6]
        heads = Counter(c[:2] for c in clauses if not re.match(r"[\d一二三四五六七八九十第（(]", c))
        if heads:
            h, n = heads.most_common(1)[0]
            if n >= 3 and n / len(clauses) >= 0.5:
                p.signals.append(("排比", 1, f"{n} 个分句都以「{h}」开头"))

    c = cv([zh_len(s) if zh else len(s.split()) for s in sents])
    if c is not None and c < 0.25:
        p.signals.append(("句长整齐", 1, f"{len(sents)} 句长短几乎一样（变化系数 {c:.2f}）"))

    sec = p.u.get("章节") or ""
    if sents and not CLOSE_OK_SEC.search(sec):
        last = sents[-1]
        if (ZH_CLOSE.search(last) if zh else EN_CLOSE.search(last)):
            p.signals.append(("总结收尾", 1, f"段尾总结句「{snippet(last, 24)}」"))

    nh = len((ZH_HEDGE if zh else EN_HEDGE).findall(t))
    if nh >= (3 if zh else 4):
        p.signals.append(("含糊", 1, f"「可能、一定程度上」这类含糊说法 {nh} 处"))

    if not zh and t.count("—") >= 3:
        p.signals.append(("破折号", 1, f"破折号 {t.count('—')} 处"))

    advise(p)


def advise(p: Para):
    kinds = {s[0] for s in p.signals}
    if "空泛" in kinds:
        p.ways.append("补上只有你才有的内容：自己的数据、实验或调研里的具体发现、引用的文献，任选一项落到这段里")
        p.asks.append("这段的判断依据是什么？对应你的哪组数据、哪篇文献，或哪次实验 / 访谈？")
    for hit, label, fix in p.phrases[:3]:
        if fix:
            p.ways.append(f"「{hit}」：{fix}")
    if "高频词" in kinds:
        p.ways.append("把这些词换成更直接的说法（如 delve into → examine，underscore → show），能删就删")
    if any(lbl == "具有重要意义" for _, lbl, _ in p.phrases):
        p.asks.append("「重要意义」具体是什么：解决了谁的什么问题？")
    if "连接词" in kinds:
        p.ways.append("删掉一半句首连接词，让前后句靠内容本身衔接（前句的结果是后句的原因时，因果自然就清楚）")
    if "排比" in kinds:
        p.ways.append("排比的几项里只留和你研究最相关的一项展开讲，其他合并成一句")
        p.asks.append("这几点里，哪一点是你的研究真正回答了的？")
    if "句长整齐" in kinds:
        p.ways.append("把有因果关系的两句合成一句讲透，把最关键的结论单独成一个短句")
    if "总结收尾" in kinds:
        p.ways.append("删掉段尾的总结句，或换成这一段特有的结论")
    if "含糊" in kinds:
        p.ways.append("能确定的地方去掉「可能、一定程度上」；不确定的说明依据和范围")
    if "破折号" in kinds:
        p.ways.append("破折号改成逗号、括号或拆成两句")


def residue_hits(u: dict, suffix: str) -> list[tuple[str, str]]:
    t, out = u["文本"], []
    for rx, label in RESIDUE:
        m = rx.search(t)
        if m and all(label != x for x, _ in out):
            out.append((label, m.group(0)))
    if suffix in (".docx", ".pdf") and MD_RESIDUE.search(t):
        out.append(("Markdown 符号残留", MD_RESIDUE.search(t).group(0).strip()))
    n = len(ZERO_WIDTH.findall(t))
    if n:
        out.append(("零宽字符", f"{n} 个看不见的字符"))
    for m in MIXED_SCRIPT.finditer(t):
        out.append(("形近字替换", f"「{m.group(0)}」里混了西里尔字母"))
        break
    return out


def docx_hidden(path: Path) -> list[tuple[int, str, str]]:
    """正文里隐藏、白色或极小字号的文字（段落序号、类别、文字）。"""
    from docx import Document
    from docx.text.paragraph import Paragraph

    doc = Document(str(path))
    out, pi = [], -1
    for el in doc.element.body.iterchildren():
        if el.tag.rsplit("}", 1)[-1] != "p":
            continue
        pi += 1
        for r in Paragraph(el, doc).runs:
            txt = r.text.strip()
            if not txt:
                continue
            f, kind = r.font, ""
            try:
                rgb = f.color.rgb if f.color is not None and f.color.type is not None else None
            except Exception:  # noqa: BLE001
                rgb = None
            if f.hidden:
                kind = "隐藏文字"
            elif rgb is not None and str(rgb).upper() == "FFFFFF":
                kind = "白色文字"
            elif f.size is not None and f.size.pt <= 2:
                kind = "极小字号文字"
            if kind:
                out.append((pi, kind, txt))
    return out


# ---------------------------------------------------------------- 全文

class Result:
    def __init__(self, path: Path):
        self.path = path
        units, self.title, _ = mr.read_manuscript(path)
        self.units = units
        self.fixes: list[dict] = []
        self.paras: list[Para] = []
        self.skipped_ref = self.skipped_short = 0
        suffix = path.suffix.lower()
        in_ref = False
        for u in units:
            t = u["文本"]
            for label, hit in residue_hits(u, suffix):
                self.fixes.append({"u": u, "kind": label, "hit": hit})
            if u["标题"]:
                if REF_HEAD.match(t.strip()):
                    in_ref = True
                elif in_ref and BACK_HEAD.search(t):
                    in_ref = False
                continue
            if in_ref or REF_ENTRY.search(t):
                self.skipped_ref += 1
                continue
            if u["类别"] != "正文" or KEYWORDS.match(t) or (suffix == ".docx" and u.get("位置") is None):
                continue
            zh = mr.is_cjk_text([t])
            if (zh_len(t) < 60) if zh else (len(t.split()) < 40):
                self.skipped_short += 1
                continue
            p = Para(u, zh)
            check_para(p)
            self.paras.append(p)
        if suffix == ".docx":
            by_pos = {u.get("位置"): u for u in units if u.get("位置") is not None}
            for pi, kind, txt in docx_hidden(path):
                u = by_pos.get(pi) or {"段": "?", "文本": txt, "章节": "", "位置": pi}
                self.fixes.append({"u": u, "kind": kind, "hit": snippet(txt, 30)})
        self.fixes.sort(key=lambda f: f["u"]["段"] if isinstance(f["u"]["段"], int) else 10 ** 6)

    def stats(self) -> dict:
        zh = [p for p in self.paras if p.zh]
        en = [p for p in self.paras if not p.zh]
        out = {"zh": len(zh), "en": len(en)}
        for key, group, split, ln, conn in (("zh", zh, zh_sentences, zh_len, ZH_CONN),
                                             ("en", en, en_sentences, lambda s: len(s.split()), EN_CONN)):
            sents = [s for p in group for s in split(p.text)]
            out[key + "_sents"] = len(sents)
            out[key + "_cv"] = cv([ln(s) for s in sents]) if len(sents) >= 10 else None
            out[key + "_conn"] = (sum(1 for s in sents if conn.match(s)) / len(sents)) if len(sents) >= 10 else None
        cnt = Counter(lbl for p in self.paras for _, lbl, _ in p.phrases)
        out["top"] = [(k, v) for k, v in cnt.most_common(8) if v >= 2]
        return out


# ---------------------------------------------------------------- 报告

DISCLAIMER = ("> 这份自查只按常见的 AI 写作痕迹逐段提示，不是知网、维普、万方、Turnitin 等检测系统的结果，"
              "不给出「AI 率」，也不预测这些系统会怎么判。被提示的段落不一定是 AI 写的，没被提示的也不代表能通过检测。"
              "学校用哪个系统、阈值多少、怎么处理，以学校的正式通知为准。")


def build_report(res: Result) -> str:
    st = res.stats()
    sug = [p for p in res.paras if p.level == SUGGEST]
    note = [p for p in res.paras if p.level == NOTE]
    L = ["# AI 写作痕迹自查", "", f"稿件：{res.path.name}  ", f"检查时间：{time.strftime('%Y-%m-%d %H:%M')}", "",
         f"检查了正文 {len(res.paras)} 段（中文 {st['zh']} 段、英文 {st['en']} 段）；"
         f"参考文献 {res.skipped_ref} 条、短段落 {res.skipped_short} 段没有检查。", "",
         f"**要改 {len(res.fixes)} 处，建议改 {len(sug)} 段，留意 {len(note)} 段。**", "", DISCLAIMER]

    L += ["", "## 要改", ""]
    if res.fixes:
        L += ["对话残留、没填的占位符、看不见的字符和隐藏文字：不管学校查不查 AI，这些都必须改掉。"
              "零宽字符、形近字、隐藏 / 白色文字是一些「降 AI」工具的做法，被发现会按故意规避检测处理。", "",
              "| # | 位置 | 问题 | 原文 |", "|---|---|---|---|"]
        for i, f in enumerate(res.fixes, 1):
            u = f["u"]
            L.append(f"| {i} | 第 {u['段']} 段 | {f['kind']} | {snippet(f['hit'], 40)} |")
    else:
        L.append("无。")

    L += ["", "## 建议改", ""]
    if sug:
        L.append("痕迹集中的段落。改的办法是把作者自己的内容放进去，不是换同义词。每段的「要你补充的」需要你自己回答。")
        for p in sug:
            L += ["", f"### {p.loc()}", "", f"> {snippet(p.text, 120)}", "", "痕迹："]
            L += [f"- {s[2]}" for s in p.signals]
            if p.ways:
                L += ["", "改写方向："]
                L += [f"{i}. {w}" for i, w in enumerate(dict.fromkeys(p.ways), 1)]
            if p.asks:
                L += ["", "要你补充的："]
                L += [f"- {a}" for a in dict.fromkeys(p.asks)]
    else:
        L.append("无。")

    L += ["", "## 留意", ""]
    if note:
        L += ["痕迹较少的段落，改不改由你决定。", "", "| 位置 | 痕迹 | 段首 |", "|---|---|---|"]
        for p in note:
            L.append(f"| {p.loc()} | {'；'.join(s[2] for s in p.signals).replace('|', '/')} | {snippet(p.text, 30)} |")
    else:
        L.append("无。")

    L += ["", "## 全文概况", "", "| 项目 | 本稿 | 说明 |", "|---|---|---|"]
    for key, name in (("zh", "中文"), ("en", "英文")):
        if st[key + "_cv"] is not None:
            L.append(f"| {name}句长变化系数 | {st[key + '_cv']:.2f}（{st[key + '_sents']} 句） | "
                     "越小说明句子长短越整齐。整齐本身不是错，只在和其他痕迹一起出现时才值得看 |")
        if st[key + "_conn"] is not None:
            L.append(f"| {name}句首连接词占比 | {st[key + '_conn']:.0%} | 「此外、因此、Moreover」这类开头占全部句子的比例 |")
    if st["top"]:
        L.append("| 出现最多的套话 | " + "、".join(f"「{k}」{v} 段" for k, v in st["top"]) + " | 同一种说法反复出现，最容易让人读出模板感 |")

    L += ["", "## 需人工确认", ""]
    todo = ["图片、公式、表格里的文字没有检查。",
            "引用的文献是否真实存在、和原文是否一致：用「参考文献核验」技能（zhiyan-ref-check）查。",
            "学校用哪个检测系统、阈值多少，以学校正式通知为准；不同系统对同一篇稿件的结果可能差别很大。",
            "用 AI 帮忙改过的段落，记进「AI使用记录.md」，最后生成 AI 使用声明。"]
    if res.path.suffix.lower() == ".pdf":
        todo.insert(0, "PDF 的分段可能和原文不同；要改的地方请在 Word 原稿里找。")
    L += [f"- [ ] {t}" for t in todo]
    L += ["", "---", "", DISCLAIMER, ""]
    return "\n".join(L)


def comment_copy(res: Result, out_dir: Path) -> Path | None:
    """docx：复制一份，在要改和建议改的段落上加 Word 批注。"""
    from docx import Document
    from docx.text.paragraph import Paragraph

    notes: dict[int, list[str]] = {}
    for f in res.fixes:
        pos = f["u"].get("位置")
        if pos is not None:
            notes.setdefault(pos, []).append(f"要改：{f['kind']}（{f['hit']}）")
    for p in res.paras:
        if p.level == SUGGEST and p.u.get("位置") is not None:
            msg = "建议改：" + "；".join(s[2] for s in p.signals)
            if p.ways:
                msg += "。改写方向：" + "；".join(list(dict.fromkeys(p.ways))[:2])
            if p.asks:
                msg += "。要你补充：" + p.asks[0]
            notes.setdefault(p.u["位置"], []).append(msg)
    if not notes:
        return None
    dest = out_dir / f"批注版_{res.path.name}"
    shutil.copy2(res.path, dest)
    doc = Document(str(dest))
    pi = -1
    for el in doc.element.body.iterchildren():
        if el.tag.rsplit("}", 1)[-1] != "p":
            continue
        pi += 1
        if pi not in notes:
            continue
        runs = [r for r in Paragraph(el, doc).runs if r.text]
        if runs:
            doc.add_comment(runs, text="\n".join(notes[pi]), author="AI 写作痕迹自查", initials="AI")
    doc.save(str(dest))
    return dest


def write_text(dest: Path, text: str):
    try:
        dest.write_text(text, encoding="utf-8")
    except PermissionError as e:
        raise UserError(f"没法写入 {dest}，请关闭正在打开它的程序后重试") from e


def cmd_check(args) -> int:
    path = Path(args.manuscript).expanduser().resolve()
    if not path.is_file():
        raise UserError(f"找不到稿件文件：{path}")
    suf = path.suffix.lower()
    if suf in mr.SKIP_HINT:
        raise UserError(f"{path.name} 是{mr.SKIP_HINT[suf]}")
    if suf not in mr.MS_SUFFIX:
        raise UserError("稿件请用 .docx、.tex、.pdf、.md 或 .txt")
    zp.require(args, [path], mode="marks")
    res = Result(path)
    if not res.paras and not res.fixes:
        raise UserError(f"{path.name} 里没有读到可以检查的正文段落（每段至少 60 个汉字或 40 个英文词）")
    out = Path(args.out).expanduser().resolve() if args.out else path.parent / f"AI痕迹自查_{path.stem}"
    out.mkdir(parents=True, exist_ok=True)
    dest = out / REPORT_NAME
    write_text(dest, build_report(res))
    copy = None
    if suf == ".docx":
        try:
            copy = comment_copy(res, out)
        except PermissionError as e:
            raise UserError(f"没法写入批注版，请关闭 Word 里打开的「批注版_{path.name}」后重试") from e
    print(f"已生成自查报告：{dest}")
    if copy:
        print(f"已生成批注版：{copy}")
    sug = sum(1 for p in res.paras if p.level == SUGGEST)
    note = sum(1 for p in res.paras if p.level == NOTE)
    print(f"统计：检查 {len(res.paras)} 段｜要改 {len(res.fixes)} 处｜建议改 {sug} 段｜留意 {note} 段")
    return 0


# ---------------------------------------------------------------- AI 使用声明

RECORD_TEMPLATE = """# AI 使用记录

> 照实填写，生成声明时只用这里写的内容，不会替你补。
> 用过的用途把 [ ] 改成 [x]，冒号后面写用在哪一章、具体做了什么。没用过的保持 [ ]。

## 基本信息

- 论文题目：
- 论文类型：（学位论文 / 期刊论文 / 课程论文，选一个）
- 学校或期刊：
- 是否使用过生成式 AI：（是 / 否）

## 用过的工具

<!-- 每个工具一行，格式：名称｜模型或版本｜使用时间。例如：某某助手｜某某模型｜2026 年 9 月至 10 月 -->

- 工具：

## 用途

- [ ] 语言润色：
- [ ] 翻译：
- [ ] 文献检索与整理：
- [ ] 提纲与思路讨论：
- [ ] 生成部分文字初稿：
- [ ] 代码编写或调试：
- [ ] 数据分析：
- [ ] 图表制作：
- [ ] 其他：

## 没有使用 AI 的部分

- （例如：研究设计、实验数据、结果分析和结论均由作者独立完成）

## 人工核查

- （例如：AI 修改过的内容逐句核对；AI 提供的文献逐条查到原文核对）
"""

USES = {
    "语言润色": "improve the language and readability",
    "翻译": "translate parts of the text",
    "文献检索与整理": "search for and organize literature",
    "提纲与思路讨论": "discuss the outline and ideas",
    "生成部分文字初稿": "draft parts of the text",
    "代码编写或调试": "write or debug code",
    "数据分析": "assist with data analysis",
    "图表制作": "prepare figures or tables",
    "其他": "other purposes",
}
PH = "【待填写：{}】"


def _clean(v: str) -> str:
    v = re.sub(r"<!--.*?-->", "", v).strip()
    return "" if re.fullmatch(r"[（(].*[）)]", v) else v


def parse_record(text: str) -> dict:
    text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
    rec = {"tools": [], "uses": [], "not_ai": [], "review": []}
    sec = ""
    for ln in text.splitlines():
        s = ln.strip()
        if s.startswith("## "):
            sec = s[3:].strip()
            continue
        if not s.startswith(("-", "*")):
            continue
        item = s[1:].strip()
        m = re.match(r"\[([ xX✓])\]\s*([^：:]+)[：:]?(.*)", item)
        if sec.startswith("用途") and m:
            if m.group(1).strip():
                rec["uses"].append((m.group(2).strip(), _clean(m.group(3))))
            continue
        k, _, v = item.partition("：") if "：" in item else item.partition(":")
        v = _clean(v)
        if sec.startswith("基本信息"):
            rec[k.strip()] = v
        elif sec.startswith("用过的工具") and k.strip() == "工具" and v:
            rec["tools"].append([x.strip() for x in re.split(r"[｜|]", v)])
        elif sec.startswith("没有使用") and _clean(item):
            rec["not_ai"].append(_clean(item))
        elif sec.startswith("人工核查") and _clean(item):
            rec["review"].append(_clean(item))
    return rec


def en_list(xs: list[str]) -> str:
    if len(xs) <= 2:
        return " and ".join(xs)
    return ", ".join(xs[:-1]) + ", and " + xs[-1]


def tool_zh(t: list[str]) -> str:
    name = t[0] if t else ""
    extra = "，".join(x for x in t[1:3] if x)
    return f"{name}（{extra}）" if extra else name


def build_declaration(rec: dict) -> tuple[str, list[str]]:
    todo = []

    def need(key, what):
        v = rec.get(key, "")
        if not v:
            todo.append(what)
            return PH.format(what)
        return v

    title = need("论文题目", "论文题目")
    kind = rec.get("论文类型", "")
    used = rec.get("是否使用过生成式 AI", "")
    L = ["# AI 使用声明（草稿）", "", f"论文：{title}  ", f"生成时间：{time.strftime('%Y-%m-%d %H:%M')}", "",
         "> 下面的文字只来自你填的「AI使用记录.md」。学校或期刊有指定格式的，以指定格式为准，把这里的内容填进去。", ""]
    if used.startswith("否"):
        L += ["## 中文", "", "本人在本论文的研究和写作过程中未使用生成式人工智能工具。", "",
              "## English", "", "No generative AI or AI-assisted technologies were used in the preparation of this work.", ""]
        return "\n".join(L), todo
    if not rec["tools"]:
        raise UserError("记录里「用过的工具」没有填。没用过 AI 的，在「是否使用过生成式 AI」后面写「否」")
    if not rec["uses"]:
        raise UserError("记录里「用途」一项都没勾。用过的把 [ ] 改成 [x]，冒号后写用在哪一章、做了什么")

    tools = "、".join(tool_zh(t) for t in rec["tools"])
    uses_zh = []
    for name, detail in rec["uses"]:
        if not detail:
            todo.append(f"「{name}」用在哪一章、做了什么")
            detail = PH.format(f"{name}用在哪一章、做了什么")
        uses_zh.append(f"{name}（{detail}）")
    not_ai = "；".join(rec["not_ai"]) or PH.format("哪些部分没有使用 AI")
    review = "；".join(rec["review"]) or PH.format("怎么核查 AI 处理过的内容")
    if not rec["not_ai"]:
        todo.append("哪些部分没有使用 AI")
    if not rec["review"]:
        todo.append("怎么核查 AI 处理过的内容")

    zh = (f"本人在撰写本论文的过程中使用了以下生成式人工智能工具：{tools}。用途为：{'；'.join(uses_zh)}。"
          f"{not_ai.rstrip('。')}。{review.rstrip('。')}。本人已对上述工具处理过的内容逐一审阅和修改，"
          "对论文的全部内容负责；人工智能工具不作为论文作者。")
    L += ["## 中文（学位论文 / 中文期刊）", "", zh, ""]

    names = en_list([t[0] for t in rec["tools"] if t])
    purpose = en_list([USES.get(n, n) for n, _ in rec["uses"]])
    details = [f"{n}：{d}" for n, d in rec["uses"] if d]
    en = (f"During the preparation of this work, the author(s) used {names} in order to {purpose}. "
          "After using this tool/service, the author(s) reviewed and edited the content as needed and take(s) "
          "full responsibility for the content of the publication.")
    L += ["## English（期刊投稿）", "", en, ""]
    if details:
        L += ["期刊要求写明具体章节时，把下面的说明译成英文接在上面那段后面：", ""]
        L += [f"- {d}" for d in details]
        L.append("")
    L += ["## 简短版（致谢或方法部分）", "",
          f"本文在{'、'.join(n for n, _ in rec['uses'])}方面使用了生成式人工智能工具（{'、'.join(t[0] for t in rec['tools'])}）辅助，"
          "相关内容均经作者核对和修改。", ""]
    warn = []
    if any(n == "生成部分文字初稿" for n, _ in rec["uses"]):
        warn.append("你勾了「生成部分文字初稿」。不少学校和期刊对 AI 生成正文有限制，提交前对照学校或期刊的规定确认允许范围。")
    if any(n == "数据分析" for n, _ in rec["uses"]):
        warn.append("用 AI 做过数据分析的，方法部分最好写明用的什么工具、做了哪一步，结果是否经过人工复核。")
    if kind.startswith("学位"):
        warn.append("学位论文通常要和学校的原创性声明放在一起，位置和格式以学院通知为准。")
    if warn:
        L += ["## 提醒", ""] + [f"- {w}" for w in warn] + [""]
    if todo:
        L += ["## 还没填的", ""] + [f"- [ ] {t}" for t in todo] + [""]
    return "\n".join(L), todo


def cmd_declare(args) -> int:
    if args.init:
        d = Path(args.init).expanduser().resolve()
        if not d.is_dir():
            raise UserError(f"找不到目录：{d}")
        dest = d / RECORD_NAME
        if dest.exists():
            raise UserError(f"{dest} 已经存在，没有覆盖。接着填它就行")
        write_text(dest, RECORD_TEMPLATE)
        print(f"已生成使用记录模板：{dest}")
        return 0
    if not args.record:
        raise UserError("请给出「AI使用记录.md」的路径，或用 --init <目录> 先生成模板")
    rp = Path(args.record).expanduser().resolve()
    if not rp.is_file():
        raise UserError(f"找不到使用记录：{rp}")
    text, todo = build_declaration(parse_record(mr.read_text_file(rp)))
    out = Path(args.out).expanduser().resolve() if args.out else rp.parent
    out.mkdir(parents=True, exist_ok=True)
    dest = out / DECL_NAME
    write_text(dest, text)
    print(f"已生成 AI 使用声明：{dest}")
    print(f"统计：还没填 {len(todo)} 项" + (f"（{'；'.join(todo)}）" if todo else ""))
    return 0


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except Exception:  # noqa: BLE001
            pass
    ap = argparse.ArgumentParser(prog="ai_trace.py", description="AI 写作痕迹自查和 AI 使用声明（不给 AI 率，不改写稿件）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    c = sub.add_parser("check", help="逐段检查稿件，生成 AI写作痕迹自查.md（docx 另生成批注版）")
    c.add_argument("manuscript", help="稿件文件（.docx、.tex、.pdf、.md、.txt）")
    c.add_argument("--out", "-o", help="结果目录（默认在稿件旁边建「AI痕迹自查_稿件名」）")
    zp.add_args(c, full=False)
    d = sub.add_parser("declare", help="按 AI使用记录.md 生成 AI 使用声明")
    d.add_argument("record", nargs="?", help="AI使用记录.md 的路径")
    d.add_argument("--init", metavar="目录", help="在这个目录生成 AI使用记录.md 模板")
    d.add_argument("--out", "-o", help="声明写到哪个目录（默认和记录同目录）")
    args = ap.parse_args(argv)
    try:
        return cmd_check(args) if args.cmd == "check" else cmd_declare(args)
    except UserError as e:
        print(f"出错：{e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
