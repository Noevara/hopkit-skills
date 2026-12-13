"""国家社科基金《课题论证活页》的硬性检查：六部分齐不齐、总字数 ≤ 7000、选题说明 ≤ 300、课题名称 ≤ 40 字不加副标题、
不直接照搬《重点研究方向》、不透露申请人身份。

评审技能（zhiyan-nssf-review）和初稿技能（zhiyan-nssf-draft）共用，出处见 references/nssf_2026.md。
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

LIMIT_TOTAL = 7000
LIMIT_INTRO = 300
LIMIT_TITLE = 40
LIMIT_KEYWORDS = 3
NEAR_TOTAL = 6800  # 超过它就提醒：不同软件统计口径差几十字
SHORT_TOTAL = 4000

PARTS = ("选题说明", "选题依据", "研究内容", "创新之处", "预期成果", "参考文献")
_ALIAS = {
    "选题说明": r"选题说明",
    "选题依据": r"选题依据|选题的?(?:学术史|意义|价值)|学术史梳理",
    "研究内容": r"研究内容",
    "创新之处": r"创新之处|特色(?:和|与)创新|创新点",
    "预期成果": r"预期成果",
    "参考文献": r"(?:主要)?(?:中外)?参考文献",
}
_LEAD = r"^\s*(?:[(（\[【]?\s*(?:\d{1,2}|[一二三四五六七八九十]{1,2})\s*[)）\]】、.．]?\s*)?[\[【「]?\s*"
_PART_RX = {k: re.compile(_LEAD + f"(?:{v})" + r"(?:[与和及、][㐀-鿿]{1,8}){0,3}\s*[\]】」]?\s*(?=$|[\s：:（(，,。]|[\]】」])")
            for k, v in _ALIAS.items()}
_TITLE_LINE = re.compile(r"^\s*课题名称\s*[:：]\s*(.*)$")

# 研究内容、创新之处等的要素（缺了只提醒，评审专家会细看）
NEEDS = {
    "选题说明": (("具体问题", r"问题"), ("研究视角", r"视角|角度|切入"), ("核心概念", r"概念|内涵|界定|指的是|是指")),
    "选题依据": (("学术史梳理", r"学术史|研究进展|研究现状|已有研究|既有研究|相关研究"),
             ("对照国家社科基金同类项目", r"国家社科基金|国家社会科学基金|社科基金|同类项目|已立项"),
             ("学术价值", r"学术价值|理论价值|理论意义|学术意义"), ("应用价值", r"应用价值|现实意义|实践价值|应用意义|决策")),
    "研究内容": (("主要目标", r"目标"), ("重点难点", r"重点|难点"), ("整体框架", r"框架|提纲|目录|结构|总体思路"),
             ("研究计划", r"研究计划|进度|时间安排|年\s*\d{1,2}\s*月|第[一二三四五]年|阶段"), ("可行性", r"可行")),
    "创新之处": (("学术观点", r"观点|理论|命题|发现"), ("研究方法", r"方法|数据|资料|路径|技术")),
    "预期成果": (("成果形式", r"专著|研究报告|论文|译著|论文集|工具书|软件|数据库|咨询报告|要报|决策咨询"),
             ("宣传转化", r"转化|宣传|推广|报送|采纳|政策建议|咨询|普及|传播"),
             ("学术价值和社会效益", r"学术价值|社会效益|社会价值|学术影响|理论贡献")),
}
OUTLINE = re.compile(r"^\s*(?:第\s*[一二三四五六七八九十\d]+\s*[章节部分篇编]|子课题\s*[一二三四五六七八九十\d]+|专题\s*[一二三四五六七八九十\d]+"
                     r"|[一二三四五六七八九十]+\s*[、.．]|[(（]\s*[一二三四五六七八九十\d]+\s*[)）]|\d+(?:\.\d+)?\s*[、.．]?\s*[㐀-鿿])")
_SUBHEAD = re.compile(r"^\W*\w{0,3}\W*(?:主要)?(?:研究)?(?:目标|重点|难点|重点难点|整体框架|总体框架|框架思路|研究计划|计划|可行性|研究计划及(?:其)?可行性|"
                      r"学术观点|研究方法|成果形式)\W*$")
INLINE_OUTLINE = re.compile(r"第\s*[一二三四五六七八九十\d]+\s*[章部分篇]|子课题\s*[一二三四五六七八九十\d]+|专题\s*[一二三四五六七八九十\d]+")

# 身份泄露
SELF = r"(?:本人|笔者|申请人|课题负责人|项目负责人|课题主持人|本课题组|课题组|本团队|我们团队|我们课题组|作者本人)"
_SELF_WORK = re.compile(SELF + r"[^。；\n]{0,30}?(?:发表|出版|主持|承担|获批|立项|获得|荣获|入选|撰写|出版了|主编|参与了?|完成了?)")
_BOOK = re.compile(r"《[^》]{2,40}》")
_PROJECT_NO = re.compile(r"(?<![A-Za-z\d])(?:\d{2}(?:&?[A-Z]{1,4})\d{3,4}|\d{2}[A-Z]{2,3}[A-Z]?\d{2,4}|[2-9]\d{7})(?![A-Za-z\d])")
_PROJECT_NO_CTX = re.compile(r"批准号|项目编号|课题编号|项目号|编号\s*[:：]|资助\s*[(（]|基金项目\s*[:：]")
_OWN_UNIT = re.compile(r"我校|本校|我院|本院|本所|我所|本单位|我单位|所在单位|所在学校|所在高校|本中心|我中心|我系|本系|本学科点|本研究基地")
_OWN_PLACE = re.compile(r"我省|本省|我市|本市|我区|本区|我州|本州|我县|本县")
_ADVISOR = re.compile(r"[㐀-鿿]{2,4}\s*(?:教授|研究员|先生|老师|导师)\s*(?:的)?(?:指导|门下|悉心|带领|团队)|师从\s*[㐀-鿿]{2,4}|导师\s*[㐀-鿿]{2,4}\s*(?:教授|研究员)")
_ACK = re.compile(r"本(?:研究|文|课题)(?:得到|受到?)[^。]{0,30}(?:资助|支持)|感谢[^。]{0,20}(?:教授|研究员|老师|基金)")
_CONTACT = re.compile(r"[\w.+-]+@[\w-]+\.[\w.]+|(?<!\d)1[3-9]\d{9}(?!\d)|(?<!\d)\d{17}[\dXx](?!\d)|orcid\.org|ORCID", re.I)
_ROLE = re.compile(r"(?:本人|笔者|申请人)(?:系|是|为|现为|担任|任)[^。；，,]{0,20}(?:教授|副教授|讲师|研究员|博士|院长|主任|所长|书记|博导|硕导|首席)")
_SUBTITLE = re.compile(r"——|—|--|：|:|\s-\s")

_CJK = re.compile(r"[㐀-鿿]")
_CITE = re.compile(r"([㐀-鿿]{2,4})(?:等人?|和[㐀-鿿]{2,4})?\s*[（(]\s*((?:19|20)\d{2})\s*[)）]"
                   r"|([A-Z][A-Za-z'\-]+(?:\s+(?:和|and|&)\s+[A-Z][A-Za-z'\-]+)?)(?:\s*等人?|\s+et al\.?)?\s*[（(]\s*((?:19|20)\d{2})\s*[)）]")
_FW_PUNCT = re.compile(r"[　-〿＀-￯—…‘’“”]")
_WORD = re.compile(r"[A-Za-z0-9]+(?:[.'’\-][A-Za-z0-9]+)*")


def count_words(text: str) -> int:
    """按 Word「字数」的口径：汉字、中文标点各算 1 个，英文单词、一串数字各算 1 个。"""
    t = unicodedata.normalize("NFC", text or "")
    return len(_CJK.findall(t)) + len(_FW_PUNCT.findall(t)) + len(_WORD.findall(t))


def title_len(title: str) -> int:
    """课题名称字数：汉字、标点、字母数字都按 1 个算（申请书「不超过 40 个汉字（含标点符号）」，按最严的口径）。"""
    return len(re.sub(r"\s", "", title or ""))


def _canon(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKC", s or "").lower() if c.isalnum())


def load_directions(path: Path) -> list[str]:
    if not path.exists():
        return []
    return [x.strip() for x in path.read_text("utf-8").splitlines() if x.strip() and not x.startswith("#")]


def part_of_heading(text: str) -> str | None:
    t = text.strip()
    if len(t) > 160:
        return None
    for name, rx in _PART_RX.items():
        if rx.match(t):
            return name
    return None


@dataclass
class Sheet:
    title: str = ""
    parts: dict = field(default_factory=dict)       # 部分 → {"段": [段号], "字数": n}
    total: int = 0
    errors: list = field(default_factory=list)     # (类别, 说明, [段号])
    warnings: list = field(default_factory=list)
    order: list = field(default_factory=list)
    refs: int = 0

    @property
    def ok(self) -> bool:
        return not self.errors


def assign_parts(units: list[dict]) -> tuple[str, dict, list]:
    """给每段标「部分」（六部分之一，课题名称和之前的标「开头」）；返回 (课题名称, 各部分统计, 出现顺序)。"""
    title, part, order = "", "开头", []
    stat: dict[str, dict] = {}
    for u in units:
        m = _TITLE_LINE.match(u["文本"])
        if m and part == "开头":
            title = m.group(1).strip()
            u["部分"] = "课题名称"
            continue
        name = part_of_heading(u["文本"])
        if name and (u.get("类别") == "标题" or len(u["文本"].strip()) <= 60 or name != part):
            if name not in order:
                order.append(name)
            part = name
            u["小标题"] = True
        u["部分"] = part
        st = stat.setdefault(part, {"段": [], "字数": 0, "正文字数": 0})
        st["段"].append(u["段"])
        n = count_words(u["文本"])
        st["字数"] += n
        if not u.get("小标题"):
            st["正文字数"] += n
    return title, stat, order


def _sentences(units, parts=None):
    for u in units:
        if parts and u.get("部分") not in parts:
            continue
        for s in re.split(r"(?<=[。；！？!?])", u["文本"]):
            if s.strip():
                yield u, s.strip()


_REF_NO = re.compile(r"(?:^|\s)[\[［【]\s*\d{1,3}\s*[\]］】]|(?:^|\s)\d{1,3}\s*[.．、]\s*(?=[A-Za-z㐀-鿿])")


def _ref_entries(units) -> list[dict]:
    return [u for u in units if u.get("部分") == "参考文献" and not part_of_heading(u["文本"]) and len(u["文本"].strip()) > 8]


def count_refs(units) -> int:
    n = 0
    for u in _ref_entries(units):
        n += max(1, len(_REF_NO.findall(u["文本"])))
    return n


def check_sheet(units: list[dict], title: str = "", settings: dict | None = None,
                directions: list[str] | None = None, n_images: int = 0) -> Sheet:
    """units：read_manuscript 的段落（段、文本、类别）；title：申请书上的课题名称（用户给的，可空）；
    settings：申请人姓名、单位、课题组成员（只用来查泄露，不写进报告）。"""
    st = settings or {}
    sh = Sheet()
    t_in, stat, order = assign_parts(units)
    sh.title, sh.parts, sh.order = (title or t_in).strip(), stat, order
    E = lambda kind, msg, paras=(): sh.errors.append((kind, msg, list(paras)))  # noqa: E731
    W = lambda kind, msg, paras=(): sh.warnings.append((kind, msg, list(paras)))  # noqa: E731

    # 一、六部分
    miss = [p for p in PARTS if p not in stat]
    if miss:
        E("结构", f"缺「{'」「'.join(miss)}」。活页要按官方提纲的六部分写：{'、'.join(PARTS)}；"
                  f"标题照提纲写（如「1. 选题说明」），程序才能分开统计")
    seq = [p for p in order if p in PARTS]
    if seq != sorted(seq, key=PARTS.index):
        W("结构", f"六部分的顺序是「{'→'.join(seq)}」，官方提纲是「{'→'.join(PARTS)}」，评审专家按提纲顺序看")
    if "开头" in stat and stat["开头"]["字数"] > 50:
        W("结构", f"「选题说明」之前还有 {stat['开头']['字数']} 字（第 {stat['开头']['段'][0]} 段起），活页开头除课题名称外直接写选题说明",
          stat["开头"]["段"][:3])

    # 二、字数
    sh.total = sum(v["字数"] for k, v in stat.items() if k in PARTS or k == "开头")
    if sh.total > LIMIT_TOTAL:
        E("字数", f"论证共约 {sh.total} 字，超过 {LIMIT_TOTAL} 字上限（含图表内容）{sh.total - LIMIT_TOTAL} 字")
    elif 0 < sh.total < SHORT_TOTAL:
        W("字数", f"论证只有约 {sh.total} 字，上限是 {LIMIT_TOTAL}。字数不是越多越好，但这么短，研究内容的框架、"
                  f"计划和可行性通常展开不了，评审专家会觉得论证不充分")
    elif sh.total > NEAR_TOTAL:
        W("字数", f"论证共约 {sh.total} 字，离 {LIMIT_TOTAL} 字上限不到 {LIMIT_TOTAL - sh.total} 字。各软件统计口径不同，"
                  f"提交前用 Word「审阅 → 字数统计」再核一遍，留点余量")
    intro = stat.get("选题说明", {}).get("正文字数", 0)
    if intro > LIMIT_INTRO:
        E("字数", f"选题说明正文约 {intro} 字（不含标题行），超过 {LIMIT_INTRO} 字", stat["选题说明"]["段"][:1])
    elif intro > LIMIT_INTRO - 10:
        W("字数", f"选题说明正文约 {intro} 字，贴着 {LIMIT_INTRO} 字上限，标题行如果也算就超了，留点余量", stat["选题说明"]["段"][:1])
    if n_images:
        W("字数", f"文档里有 {n_images} 张图片，图片里的字没算进上面的字数；公告说 7000 字「含图表内容」，"
                  f"图里的字也要算进去，或把图改成可编辑的表格")
    for k in ("选题依据", "预期成果", "参考文献"):
        if k in stat and sh.total and stat[k]["字数"] > sh.total * {"选题依据": 0.35, "预期成果": 0.12, "参考文献": 0.2}[k]:
            W("篇幅", f"「{k}」约 {stat[k]['字数']} 字，占全文 {stat[k]['字数'] / sh.total:.0%}。官方提纲对它标了"
                      f"{'「学术史梳理……（略写）」' if k == '选题依据' else '「略写」'}，篇幅应让给研究内容", stat[k]["段"][:1])

    # 三、课题名称
    t = sh.title
    if not t:
        E("课题名称", "没找到课题名称：活页第一行写「课题名称：……」，或运行时用 --title 给出申请书上的课题名称")
    else:
        n = title_len(t)
        if n > LIMIT_TITLE:
            E("课题名称", f"课题名称「{t}」{n} 字，超过 {LIMIT_TITLE} 字（含标点符号）")
        if _SUBTITLE.search(t):
            W("课题名称", f"课题名称「{t}」像是带了副标题（有破折号或冒号）。申请书和活页都要求「一般不加副标题」")
        if title and t_in and _canon(title) != _canon(t_in):
            E("课题名称", f"活页上的课题名称「{t_in}」和申请书上的「{title}」不一致，活页说明要求两处一致")
        ct = _canon(t)
        for d in directions or []:
            cd = _canon(d)
            if len(cd) >= 4 and (ct == cd or (cd in ct and len(ct) - len(cd) <= 4)):
                W("课题名称", f"课题名称和《重点研究方向》里的「{d}」几乎一样。公告要求「不直接将研究方向作为具体选题申报」，"
                            f"要从学科视角细化成具体问题")
                break

    # 四、要素
    for part, needs in NEEDS.items():
        if part not in stat:
            continue
        txt = "\n".join(u["文本"] for u in units if u.get("部分") == part)
        lack = [name for name, rx in needs if not re.search(rx, txt)]
        if lack:
            W("要素", f"「{part}」里没找到「{'」「'.join(lack)}」相关的字眼。官方提纲要求写到这些内容，确认是不是漏了",
              stat[part]["段"][:1])
    if "研究内容" in stat:
        body = [u for u in units if u.get("部分") == "研究内容"]
        lines = sum(1 for u in body if OUTLINE.match(u["文本"]) and len(u["文本"]) <= 80 and not _SUBHEAD.search(u["文本"]))
        inline = len(set(INLINE_OUTLINE.findall("".join(u["文本"] for u in body))))
        if lines < 3 and inline < 3:
            W("要素", "「研究内容」里没找到提纲或目录（至少三条「第一章 / 子课题一 / 一、……」）。官方提纲写明「框架思路要列出提纲或目录」",
              stat["研究内容"]["段"][:1])

    # 五、参考文献
    sh.refs = count_refs(units)
    if "参考文献" in stat and not sh.refs:
        W("参考文献", "「参考文献」下面没有条目")
    elif sh.refs > 60:
        W("参考文献", f"参考文献 {sh.refs} 条，官方提纲标了「略写」，列主要的就够，省下字数给研究内容")

    if sh.refs:
        listed = "\n".join(u["文本"] for u in _ref_entries(units))
        miss = []
        for u in units:
            if u.get("部分") not in PARTS[:5]:
                continue
            for m in _CITE.finditer(u["文本"]):
                who, year = m.group(1) or m.group(3), m.group(2) or m.group(4)
                key = who.split()[0] if not _CJK.match(who) else who[:2]
                if not re.search(re.escape(key) + r"[\s\S]{0,200}?" + year, listed) and f"{who}（{year}）" not in miss:
                    miss.append(f"{who}（{year}）")
        if miss:
            W("参考文献", f"正文引了 {'、'.join(miss[:8])}{' 等' if len(miss) > 8 else ''}，参考文献里没找到对应条目（作者或年份对不上）。"
                        f"评审专家会顺手核对，正文和列表要一致")

    # 六、身份泄露
    _check_anonymity(units, st, E, W)
    return sh


def _names(st: dict) -> list[tuple[str, str]]:
    out = []
    for k, label in (("申请人", "申请人姓名"), ("单位", "单位"), ("成员", "课题组成员"), ("导师", "导师"), ("其他", "身份信息")):
        v = st.get(k) or []
        for x in (v if isinstance(v, list) else re.split(r"[,，、;；\s]+", str(v))):
            x = str(x).strip()
            if len(x) >= 2:
                out.append((x, label))
                if label == "单位":
                    short = re.sub(r"(?:学院|学系|系|研究所|研究院|研究中心|中心|学部)$", "", x)
                    for piece in re.findall(r"[㐀-鿿]{2,}(?:大学|学院|社会科学院|党校|研究院)", x):
                        if piece != x:
                            out.append((piece, label))
                    if short != x and len(short) >= 4:
                        out.append((short, label))
    return out


def _check_anonymity(units, st, E, W) -> None:
    names = _names(st)
    refs = {u["段"] for u in _ref_entries(units)}
    for u in units:
        if u.get("部分") == "课题名称":
            continue
        txt, p = u["文本"], [u["段"]]
        for name, label in names:
            if name in txt:
                if u["段"] in refs and label in ("申请人姓名", "课题组成员"):
                    W("匿名", f"参考文献里有{label}「{name}」的成果。可以引，但不能标明是自己的；集中大量自引也容易被认出来", p)
                else:
                    E("匿名", f"第 {u['段']} 段出现了{label}「{name}」，活页不能有任何可能透露身份的信息", p)
        for m in _CONTACT.finditer(txt):
            E("匿名", f"第 {u['段']} 段有联系方式或证件号（「{m.group(0)}」）", p)
        for m in _ADVISOR.finditer(txt):
            E("匿名", f"第 {u['段']} 段提到了导师或指导人（「{m.group(0)}」），能据此推断申请人", p)
        if _PROJECT_NO_CTX.search(txt) or (u["段"] not in refs and _SELF_WORK.search(txt)):
            for m in _PROJECT_NO.finditer(txt):
                E("匿名", f"第 {u['段']} 段有项目批准号或编号（「{m.group(0)}」），可以直接查到负责人", p)
        for m in _ROLE.finditer(txt):
            E("匿名", f"第 {u['段']} 段写了申请人的职称职务（「{m.group(0)}」）", p)
        for m in _OWN_UNIT.finditer(txt):
            W("匿名", f"第 {u['段']} 段有「{m.group(0)}」：会让评审专家去猜单位，改成中性说法（如「课题组所在地」也尽量不提）", p)
            break
        for m in _OWN_PLACE.finditer(txt):
            W("匿名", f"第 {u['段']} 段有「{m.group(0)}」：暴露所在地区，结合选题可能缩小到具体单位，确认是否必要", p)
            break
        if _ACK.search(txt):
            W("匿名", f"第 {u['段']} 段像是致谢或基金资助说明，活页里不写", p)
    for u, s in _sentences(units):
        if u["段"] in refs:
            continue
        m = _SELF_WORK.search(s)
        if not m:
            continue
        if _BOOK.search(s) or re.search(r"(?:19|20)\d{2}\s*年", s):
            E("匿名", f"第 {u['段']} 段说了自己的成果并带了书名、刊名或年份（「{s[:60]}」），评审专家一查就知道是谁。"
                      f"活页里只能概括说「前期已有相关研究积累」，具体成果写在申请书表三", [u["段"]])
        else:
            W("匿名", f"第 {u['段']} 段提到自己的工作（「{m.group(0)}」）。不带书名、刊名、年份可以，"
                      f"但别写出能让人检索到的细节", [u["段"]])


def render(sh: Sheet, units: list[dict]) -> str:
    out = ["# 课题论证活页格式检查", ""]
    out.append(f"- 课题名称：{sh.title or '（没找到）'}（{title_len(sh.title)} 字，上限 {LIMIT_TITLE}）")
    out.append(f"- 参考文献：{sh.refs} 条")
    out.append(f"- 论证字数：约 {sh.total} 字（上限 {LIMIT_TOTAL}，含各部分标题；按 Word「字数」口径：汉字和中文标点各算 1、英文单词和数字各算 1）")
    rows = ["| 部分 | 段 | 字数 |", "|---|---|---|"]
    for p in ("开头",) + PARTS:
        if p in sh.parts:
            v = sh.parts[p]
            rows.append(f"| {p} | 第 {v['段'][0]}–{v['段'][-1]} 段 | {v['字数']} |")
        elif p != "开头":
            rows.append(f"| {p} | **缺** | – |")
    out += ["", *rows, ""]
    if sh.errors:
        out += ["## 必须改（不改可能被形式审查退回或在匿名评审中失分）", ""]
        out += [f"- 【{k}】{m}" for k, m, _ in sh.errors] + [""]
    if sh.warnings:
        out += ["## 请确认", ""]
        out += [f"- 【{k}】{m}" for k, m, _ in sh.warnings] + [""]
    if not sh.errors and not sh.warnings:
        out += ["没有发现格式问题。", ""]
    out.append("字数是程序按 Word 口径估的，提交前用 Word「审阅 → 字数统计」再核一遍；身份泄露只能查出常见写法，最后请自己通读一遍。")
    return "\n".join(out)
