"""核对提纲.json 和 初稿.json（国家社科基金年度项目）：每段标了依据（材料段号 M1-3 / 文献 L5 / 同类项目 P2），
数字、年份有出处，文献和同类项目只来自导入或检索结果，研究基础逐句能在申请人材料里找到；
活页部分匿名、不写本人成果、不写「首次」「填补空白」，按活页提纲组装后查六部分、7000 字、选题说明 300 字、课题名称 40 字。"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path

import ns_sheet
import zy_facts as zf
from mr_search import DOI_RE, LREF, norm_doi
from ns_import import PROJECT_NO, work_full
from quote_check import NumberIndex, canon, numbers_in

TYPES = ("重点", "一般", "青年", "西部")
RTYPES = ("基础研究", "应用研究", "综合研究", "其他研究")
YEARS = {"基础研究": (3, 5), "应用研究": (2, 3), "综合研究": (2, 5), "其他研究": (2, 5)}
FORMS = ("专著", "译著", "论文集", "研究报告", "工具书", "电脑软件", "其他")
SHEET_PARTS = ("选题说明", "选题依据", "研究内容", "创新之处", "预期成果")
DPARTS = SHEET_PARTS + ("研究基础",)
HEAD = {"选题说明": "1. [选题说明]", "选题依据": "2. [选题依据]", "研究内容": "3. [研究内容]", "创新之处": "4. [创新之处]",
        "预期成果": "5. [预期成果]", "参考文献": "6. [参考文献]", "研究基础": "研究基础（申请书表三）"}
SUGGEST_OK = ("研究内容", "创新之处", "预期成果")

MID = re.compile(r"(?<![A-Za-z0-9])M\d+-\d+(?![\d-])")
PREF = re.compile(r"(?<![A-Za-z0-9\-])P\d+(?![\d\-])")
HOLE = re.compile(r"【待补充[:：]\s*([^【】]{2,}?)\s*】")
HOLE_MAX = 120
BAD_HOLE = re.compile(r"【待补充[:：]?\s*】|【待补充[^:：】]|\[待补充")
FILLER = re.compile(r"[XＸ×]{2,}|某某|〇〇|○○|\[姓名\]|\[单位\]|\[导师\]|（此处[^）]{0,10}）")
OVERCLAIM = re.compile(
    r"填补[^，。；\n]{0,8}?空白|(?:国内外|国内|国际|世界|全球|学界)(?:上)?(?:首次|首创|领先|一流水平|先进水平|前沿水平)|首创|颠覆性|革命性的?突破|"
    r"(?:将|拟|有望)?首次(?:揭示|发现|提出|阐明|证实|构建|建立|实现|系统|将)|前所未有|开创性")
PROMISE = re.compile(r"(?:获得|取得|得到|争取)[^，。；\n]{0,12}(?:批示|采纳)|(?:必将|一定能?|确保|保证)[^，。；\n]{0,12}"
                     r"(?:发表|出版|采纳|批示|转化|取得)")
ROLE = re.compile(r"主持|负责人|独著|独立作者|第一作者|通讯作者|已发表|发表|已出版|出版|已录用|录用|结项|(?:一|二|三|特)等奖|"
                  r"(?<![A-Za-z])(?:CSSCI|SSCI|A&HCI|SCI)(?![A-Za-z])|权威期刊|核心期刊|转载|批示|采纳")
COUNT = re.compile(r"(?:\d+|[一二两三四五六七八九十]+)\s*(?:篇|项|次|部|件|本)")
AUTHOR_YEAR = re.compile(r"[A-Z][a-z]+\s+et al\.?|[A-Z][a-z]+\s*等(?:人)?\s*[（(]?\s*(?:19|20)\d{2}|"
                         r"[（(][^（）()\n]{1,30}?[，,]\s*(?:19|20)\d{2}[a-z]?[）)]|[㐀-鿿]{2,4}(?:等人?|团队|课题组)\s*[（(]?\s*(?:19|20)\d{2}")
ZH_CITE = re.compile(r"([㐀-鿿]{2,3})(?:和[㐀-鿿]{2,3})?\s*[（(]\s*((?:19|20)\d{2})\s*[)）]")
NOT_NAME = re.compile(r"研究|课题|项目|报告|文件|意见|通知|规定|办法|数据|统计|调查|年鉴|公报|决定|纲要|规划|方案|政策|会议|讲话|指出|"
                      r"年|月|版|修订|发布|印发|公布")
YEAR = re.compile(r"(?<!\d)((?:19|20)\d{2})\s*年(?!代)")
FORBID_SEC = re.compile(r"摘\s*要|abstract|预算|经费|budget", re.I)
SUMMARY_SENT = re.compile(r"^(?:这些|以上|上述|综上|总之|由此)")
SENT_SPLIT = re.compile(r"(?<=[。！？；!?;])")
LIT_CLAIM = re.compile(
    r"(?:研究|文献|学者|学界|研究者)(?:们)?(?:已|也|普遍|多|大多)?(?:发现|表明|显示|证实|指出|认为|提出|揭示|探讨|分析|关注)|"
    r"(?:已有|既有|现有|近年来?的?|此前|早期|大量|不少|多项|越来越多的?|国外|国内|相关)(?:的)?(?:研究|文献|成果|学者)|据报道|有学者")
PROJ_CLAIM = re.compile(r"已立项|同类项目|国家社(?:会)?科(?:学)?基金(?:已|近年|近五年|此前|先后)")
OWN_SENT = re.compile(r"本课题|本研究|本项目|课题组|申请人|前期|预调研|我们")
SELF = r"(?:本人|笔者|申请人|课题负责人|项目负责人|课题主持人|本课题组|课题组|本团队|我们团队|我们课题组|作者本人)"
SELF_PUB = re.compile(SELF + r"[^。；\n]{0,30}?(?:发表|出版|主持|获批|立项|荣获|入选|主编|撰写的|结项)")
OWN_UNIT = re.compile(r"我校|本校|我院|本院|本所|我所|本单位|我单位|所在单位|所在学校|所在高校|本中心|我中心|我系|本系|"
                      r"我省|本省|我市|本市|我区|本区|我州|本州|我县|本县")
DATA_HARD = re.compile(r"(?:数据|资料|样本|问卷)(?:的)?(?:获取|收集|搜集|采集|获得)|(?:获取|收集|搜集|采集|获得)[^，。；]{0,6}(?:数据|资料|样本)|"
                       r"调研(?:难度|困难|难以)|难以(?:进入|获取)")
WEST = re.compile(r"西部|西南|西北|内蒙古|广西|海南|重庆|四川|贵州|云南|西藏|陕西|甘肃|青海|宁夏|新疆|民族地区|边疆")
PHD = re.compile(r"博士(?:学位)?论文|博士后出站报告")
QTY = re.compile(r"(?<![\d.A-Za-z])(\d+(?:\.\d+)?)\s*(?:份|人|名|户|家|所|个(?:城市|县|区|村|社区|案例|个案|样本|地区|省份?|站点|平台)|"
                 r"座城市|场|轮|次访谈|个月)")
SUBHEAD = re.compile(r"^\s*#{1,3}\s*\S")
TRACE_MIN = 0.5
SUGGEST = ("建议",)


def _s(v) -> str:
    if v is None:
        return ""
    if isinstance(v, (list, tuple)):
        return "；".join(_s(x) for x in v if _s(x))
    return str(v).strip()


def _list(v) -> list:
    if v in (None, ""):
        return []
    return v if isinstance(v, list) else [v]


def _ids(v) -> list[str]:
    out = []
    for x in _list(v):
        out += [t.strip().upper() if re.fullmatch(r"[A-Za-z]\d+(?:-\d+)?", t.strip()) else t.strip()
                for t in re.split(r"[,，、;；\s]+", _s(x)) if t.strip()]
    return out


def load_json(path: Path) -> tuple[dict | None, str]:
    try:
        raw = path.read_bytes()
    except FileNotFoundError:
        return None, "文件不存在"
    encs = ("utf-16",) if raw[:2] in (b"\xff\xfe", b"\xfe\xff") else ("utf-8-sig", "gb18030")
    for enc in encs:
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        return None, "文字编码无法识别，请另存为 UTF-8 编码"
    try:
        d = json.loads(text)
    except json.JSONDecodeError as e:
        hint = ("可能少了逗号" if "delimiter" in e.msg else "可能多了逗号，或键名没加双引号" if "property name" in e.msg
                else "引号没有配对；文字里的英文双引号要写成 \\\" 或换成中文引号" if "Unterminated" in e.msg
                else "字符串里有换行，请删掉或写成 \\n" if "control character" in e.msg else e.msg)
        return None, f"JSON 格式有误：第 {e.lineno} 行第 {e.colno} 列附近（{hint}）"
    if not isinstance(d, dict):
        return None, "最外层应该是 { … }"
    return d, ""


def _strip_ids(s: str) -> str:
    s = LREF.sub(" ", s)
    s = PREF.sub(" ", s)
    s = MID.sub(" ", s)
    s = DOI_RE.sub(" ", s)
    s = PROJECT_NO.sub(" ", s)
    s = re.sub(r"(?:第|子课题|专题|目标|任务|阶段)\s*[（(]?\d+[）)]?", " ", s)
    s = re.sub(r"(?:图|表)\s*\d+", " ", s)
    s = YEAR.sub(" ", s)
    return s


def plain_of(text: str) -> str:
    return HOLE.sub(" ", text)


def _grams(s: str) -> set[str]:
    c = canon(s)
    return {c[i:i + 2] for i in range(len(c) - 1)}


def similar(a: str, b: str) -> float:
    ga, gb = _grams(a), _grams(b)
    return len(ga & gb) / max(1, min(len(ga), len(gb)))


def direction_hit(title: str, directions: list[str]) -> str:
    ct = ns_sheet._canon(title)
    for d in directions or []:
        cd = ns_sheet._canon(d)
        if len(cd) >= 4 and (ct == cd or (cd in ct and len(ct) - len(cd) <= 4)):
            return d
    return ""


def project_text(p: dict) -> str:
    """正文里 P 编号换成的文字：《名称》（批准号）；没名称的写「国家社科基金××项目（批准号）」。"""
    no = p.get("批准号") or (f"{p['年份']}年" if p.get("年份") else "")
    if p.get("名称"):
        return f"《{p['名称']}》" + (f"（{no}）" if no else "")
    return f"国家社科基金{p.get('类别') or ''}项目" + (f"（{no}）" if no else "")


@dataclass
class Result:
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    filled: bool = False
    title: str = ""
    sections: list[dict] = field(default_factory=list)
    holes: list[tuple[str, str]] = field(default_factory=list)
    cited: list[str] = field(default_factory=list)     # 活页里引用的 L 编号，按第一次出现的顺序
    pcited: list[str] = field(default_factory=list)    # 活页里提到的 P 编号
    suggest: list = field(default_factory=list)
    sheet: object = None
    units: list = field(default_factory=list)
    words: int = 0

    @property
    def ok(self) -> bool:
        return self.filled and not self.errors


class Ctx:
    def __init__(self, mats: list[dict], search: dict, settings: dict, directions: list[str] | None = None):
        self.mats = {m["编号"]: m for m in mats}
        self.mat_text = "\n".join(m["文本"] for m in mats)
        self.mat_flat = canon(self.mat_text)
        self.mat_grams = set()
        for m in mats:
            self.mat_grams |= _grams(m["文本"])
        search = search or {}
        self.works = [w for w in search.get("works", []) if not w.get("本稿")]
        self.wid = {w["编号"]: w for w in self.works}
        self.wdoi = {w["DOI"]: w for w in self.works if w.get("DOI")}
        self.projects = list(search.get("projects", []))
        self.pid = {p["编号"]: p for p in self.projects}
        self.imported = bool(search.get("imports"))
        self.searched = bool(search.get("queries")) or self.imported
        self.has_projects = any(x.get("类型") == "项目" for x in search.get("imports", [])) or bool(self.projects)
        self.settings = settings
        self.directions = directions or []
        self.mat_dois = {norm_doi(m.group(0)) for m in DOI_RE.finditer(self.mat_text)}
        self.mat_nums = NumberIndex([(k, m["文本"]) for k, m in self.mats.items()])
        self.all_nums = NumberIndex([(k, m["文本"]) for k, m in self.mats.items()] +
                                    [(w["编号"], self.wtext(w)) for w in self.works] +
                                    [(p["编号"], self.ptext(p)) for p in self.projects])

    @staticmethod
    def wtext(w: dict) -> str:
        return " ".join(_s(w.get(k)) for k in ("题目", "摘要", "关键词", "来源"))

    @staticmethod
    def ptext(p: dict) -> str:
        return " ".join(_s(p.get(k)) for k in ("名称", "类别", "学科", "相关成果"))

    def text_of(self, mids, lids, pids=()) -> list[str]:
        return ([self.mats[i]["文本"] for i in mids if i in self.mats] + [self.wtext(self.wid[i]) for i in lids if i in self.wid]
                + [self.ptext(self.pid[i]) for i in pids if i in self.pid])

    def years_of(self, lids, pids) -> set[str]:
        return ({str(self.wid[i].get("年份")) for i in lids if i in self.wid} |
                {str(self.pid[i].get("年份")) for i in pids if i in self.pid})


# ---------------------------------------------------------------- 通用检查

def check_ids(ctx: Ctx, ids: list[str], where: str, E: list) -> tuple[list[str], list[str], list[str]]:
    mids, lids, pids = [], [], []
    for t in ids:
        if t in SUGGEST:
            continue
        if MID.fullmatch(t):
            (mids.append(t) if t in ctx.mats else
             E.append(f"{where} 的依据写了 {t}，材料里没有这一段（材料段号见「材料/材料.md」）"))
        elif re.fullmatch(r"L\d+", t):
            (lids.append(t) if t in ctx.wid else E.append(f"{where} 的依据写了 {t}，导入和检索结果里没有这个编号"))
        elif re.fullmatch(r"P\d+", t):
            (pids.append(t) if t in ctx.pid else E.append(f"{where} 的依据写了 {t}，导入的同类项目里没有这个编号"))
        else:
            E.append(f"{where} 的依据「{t}」看不懂：只写材料段号（M1-3）、文献编号（L5）、同类项目编号（P2）或「建议」")
    return mids, lids, pids


def check_wording(ctx: Ctx, text: str, where: str, E: list) -> tuple[list[str], list[str]]:
    """首次、填补空白、XX 占位、待补充写法、文献和项目引用。返回正文里写到的 (L 编号, P 编号)。"""
    for m in OVERCLAIM.finditer(text):
        E.append(f"{where}：「{m.group(0)}」。没做的研究不能说首次、填补空白，评审专家会对照已立项项目和知网文献挑这一点；"
                 f"改成具体说和已有研究、同类项目有什么不同")
    for m in PROMISE.finditer(text):
        E.append(f"{where}：「{m.group(0)}」。不能承诺获得批示、被采纳或一定发表，写成「拟形成……报送……」这类自己能做到的事")
    for m in FILLER.finditer(text):
        E.append(f"{where}：「{m.group(0)}」。不要留 XX、某某这类空，要申请人补的写成【待补充：要补什么】")
    if BAD_HOLE.search(text):
        E.append(f"{where}：【待补充】的写法不对，写成【待补充：要补什么】（中文方括号，冒号后写清要补的内容）")
    for h in HOLE.findall(text):
        if len(h.strip()) > HOLE_MAX:
            E.append(f"{where}：【待补充：{h.strip()[:20]}…】有 {len(h.strip())} 字，太长了（最多 {HOLE_MAX} 字）。"
                     f"冒号后只写要补什么；原因写到正文里，或拆成几处【待补充】")
    for m in MID.finditer(text):
        E.append(f"{where} 正文里写了材料段号 {m.group(0)}。材料段号只写在「依据」里，正文不写")
        break
    lids, pids = [], []
    for m in LREF.finditer(text):
        if m.group(0) in ctx.wid:
            lids.append(m.group(0))
        else:
            E.append(f"{where} 写了 {m.group(0)}，导入和检索结果里没有这个编号。文献只能来自「检索结果.md」")
    for m in PREF.finditer(text):
        if m.group(0) in ctx.pid:
            pids.append(m.group(0))
        else:
            E.append(f"{where} 写了 {m.group(0)}，导入的同类项目里没有这个编号。同类项目只能来自「检索结果.md」")
    for m in DOI_RE.finditer(text):
        d = norm_doi(m.group(0))
        if d in ctx.wdoi:
            lids.append(ctx.wdoi[d]["编号"])
        elif d not in ctx.mat_dois:
            E.append(f"{where} 里的 DOI {d} 不在导入和检索结果里，材料里也没有。不能凭记忆写文献")
    plain = plain_of(text)
    bad = [m.group(0).strip() for m in AUTHOR_YEAR.finditer(plain)]
    bad += [m.group(0).strip() for m in ZH_CITE.finditer(plain) if not NOT_NAME.search(m.group(1))
            and m.group(0).strip() not in " ".join(bad)]
    for b in bad:
        E.append(f"{where} 写了「{b}」。文献一律用检索结果的编号引用（如「……L5」），生成时程序换成 [n] 并列出参考文献；"
                 f"不凭记忆写作者和年份")
    return lids, pids


def check_numbers(ctx: Ctx, text: str, mids, lids, pids, where: str, E: list, own_only: bool = False,
                  miss: list | None = None) -> None:
    """miss 不为 None 时（起草时的建议），哪里都找不到的数字记进 miss，不算错。"""
    plain = _strip_ids(plain_of(text))
    idx = NumberIndex([("x", t) for t in (ctx.text_of(mids, []) if own_only else ctx.text_of(mids, lids, pids))])
    pool = ctx.mat_nums if own_only else ctx.all_nums
    for s, pct in dict.fromkeys(numbers_in(plain)):
        if idx.find(s, pct)[0]:
            continue
        shown = s + ("%" if pct else "")
        st, at = pool.find(s, pct)
        if st and miss is not None and not any(MID.fullmatch(str(x)) for x in at):
            miss.append((where, shown))
        elif st:
            E.append(f"{where} 的数字 {shown} 出自 {'、'.join(map(str, at[:3]))}，「依据」里没标，补上")
        elif miss is not None:
            miss.append((where, shown))
        else:
            what = "你的材料" if own_only else "你的材料和导入的文献、项目"
            E.append(f"{where} 的数字 {shown} 在{what}里都找不到。不能编数字：删掉，或写成【待补充：…】请申请人填真实数据")
    years = ctx.years_of(lids, pids)
    own = " ".join(ctx.text_of(mids, []))
    for m in YEAR.finditer(plain_of(text)):
        y = m.group(1)
        if y in years or y in own or (miss is not None and int(y) >= 2026):
            continue   # 研究计划里的年份（2027 年 3 月……）是起草时的安排
        E.append(f"{where} 的「{m.group(0)}」在标的文献、项目和材料里都对不上。年份要和所引文献、项目一致，或照材料写")


def check_qty(ctx: Ctx, text: str, mids, where: str, E: list, lenient: list | None = None) -> None:
    """带单位的小数字（3 个城市、30 名受访者）：照材料写，或写成建议 / 待补充。"""
    idx = NumberIndex([("x", t) for t in ctx.text_of(mids, [])])
    for m in QTY.finditer(plain_of(text)):
        v = m.group(1)
        if "." not in v and int(v) > 10:
            continue
        if idx.find(v)[0] or canon(m.group(0)) in ctx.mat_flat:
            continue
        if lenient is not None:
            lenient.append((where, m.group(0)))
        else:
            E.append(f"{where} 的「{m.group(0)}」在标的材料里找不到。调研地点、样本量、访谈人数照材料写；"
                     f"材料里没有的写成【待补充：…】，或者在研究内容里作为建议写、依据标「建议」")


def trace_ratio(ctx: Ctx, sent: str) -> float:
    g = _grams(sent)
    return len(g & ctx.mat_grams) / len(g) if g else 1.0


def check_basis(ctx: Ctx, text: str, mids, where: str, E: list) -> None:
    """研究基础：每句能在申请人材料里找到；角色、数量、刊名、奖项照材料写。"""
    plain = plain_of(text)
    srcs = [m["文本"] for m in ctx.mats.values()]
    # 角色、数量、书名刊名只和这段标的材料比（材料别处出现的「主持」「社会学研究」不算数）
    flat = canon(" ".join(ctx.text_of(mids, []))) if mids else ctx.mat_flat
    for _line, kind, v, c in zf.check_facts(_strip_ids(plain), srcs):
        if kind == "数字":
            continue
        E.append(f"{where} 的{kind}「{v}」在你的材料里找不到（原句：{c}）。研究基础只能照材料写，不确定的写【待补充：…】")
    for m in ROLE.finditer(plain):
        if canon(m.group(0)) not in flat:
            E.append(f"{where}「{m.group(0)}」在材料里找不到。角色和成果照材料写：「参与」不能写成「主持」，没发表的不能写发表")
    for m in COUNT.finditer(plain):
        if canon(m.group(0)) not in flat:
            E.append(f"{where}「{m.group(0)}」在材料里找不到。论文、著作、项目的数量照材料写，不确定的写【待补充：…】")
    for b in re.findall(r"《[^》]{2,40}》", plain):
        if canon(b) not in flat:
            E.append(f"{where} 的{b}在标的材料里找不到。书名、刊名、项目名照材料写")
    for sent in SENT_SPLIT.split(_strip_ids(plain)):
        if len(canon(sent)) < 12 or SUMMARY_SENT.search(sent.strip()):
            continue
        r = trace_ratio(ctx, sent)
        if r < TRACE_MIN:
            E.append(f"{where}：「{sent.strip()[:40]}」在材料里找不到依据（和材料重合 {r:.0%}）。研究基础不能编，"
                     f"材料里没有的写成【待补充：…】")


# ---------------------------------------------------------------- 提纲

def _item(v) -> tuple[str, list[str]]:
    if isinstance(v, dict):
        return _s(v.get("文字")), _ids(v.get("依据"))
    return _s(v), []


def outline_filled(d: dict | None) -> bool:
    if not d:
        return False
    pts = d.get("选题要点") if isinstance(d.get("选题要点"), dict) else {}
    return bool(_s(d.get("课题名称")) or any(_item(v)[0] for v in pts.values())
                or any(isinstance(c, dict) and _s(c.get("标题")) for c in _list(d.get("框架提纲"))))


def check_title(ctx: Ctx, t: str, E: list, W: list) -> None:
    if not t:
        E.append("还没有课题名称")
        return
    n = ns_sheet.title_len(t)
    if n > ns_sheet.LIMIT_TITLE:
        E.append(f"课题名称「{t}」{n} 字，超过 {ns_sheet.LIMIT_TITLE} 字（含标点符号）")
    if ns_sheet._SUBTITLE.search(t):
        E.append(f"课题名称「{t}」带了副标题（破折号或冒号）。申请书和活页要求一般不加副标题，把限定合进一句里")
    d = direction_hit(t, ctx.directions)
    if d:
        E.append(f"课题名称和《重点研究方向》里的「{d}」几乎一样。公告要求不直接把研究方向当选题，要从学科视角细化成具体问题")
    if re.search(r"(?:体系|机制|路径|对策)研究$", t) and n <= 12:
        W.append(f"课题名称「{t}」偏泛，看不出研究对象和视角。写清「谁 / 什么 + 什么视角 + 什么问题」")


def check_outline(d: dict | None, err: str, ctx: Ctx) -> Result:
    res = Result()
    E, W = res.errors, res.warnings
    if d is None:
        res.filled = True
        E.append(f"提纲.json {err}")
        return res
    res.filled = outline_filled(d)
    if not res.filled:
        return res
    st = ctx.settings
    kind = _s(d.get("项目类别")) or _s(st.get("项目类别"))
    rtype = _s(d.get("研究类型")) or _s(st.get("研究类型"))
    if kind not in TYPES:
        E.append(f"项目类别「{kind}」看不懂，只能是 {' / '.join(TYPES)}（本技能只写年度项目这四类）")
    if rtype not in RTYPES:
        E.append(f"研究类型「{rtype}」看不懂，只能是 {' / '.join(RTYPES)}（申请书数据表里要选，问用户）")
    res.title = _s(d.get("课题名称"))
    check_title(ctx, res.title, E, W)
    if res.title:
        check_wording(ctx, res.title, "课题名称", E)

    def text_check(text, ids, where, lenient=None):
        mids, lids, pids = check_ids(ctx, ids, where, E)
        l2, p2 = check_wording(ctx, text, where, E)
        check_numbers(ctx, text, mids, lids + l2, pids + p2, where, E, miss=lenient)
        check_qty(ctx, text, mids, where, E, lenient)
        res.holes.extend((where, h.strip()) for h in HOLE.findall(text))
        return mids, lids + l2, pids + p2

    pts = d.get("选题要点") if isinstance(d.get("选题要点"), dict) else {}
    for k in ("具体问题", "研究视角", "核心概念"):
        t, ids = _item(pts.get(k))
        if not t:
            E.append(f"「选题要点」的「{k}」没写。选题说明要讲清具体问题、研究视角和核心概念（活页提纲原文）")
        else:
            text_check(t, ids, f"选题要点「{k}」")

    goals = [_s(g) for g in _list(d.get("主要目标")) if _s(g)]
    if not goals:
        E.append("「主要目标」没写，列 1～3 条")
    for i, g in enumerate(goals, 1):
        text_check(g, [], f"主要目标 {i}")

    key, kids = _item(d.get("重点"))
    hard, hids = _item(d.get("难点"))
    if not key:
        E.append("「重点」没写：本课题要集中力量解决的核心问题")
    else:
        text_check(key, kids, "重点")
    if not hard:
        E.append("「难点」没写：研究本身难在哪（理论、识别、解释上的难处）")
    else:
        text_check(hard, hids, "难点")
        if DATA_HARD.search(plain_of(hard)):
            E.append(f"难点写成了数据或调研获取（「{DATA_HARD.search(plain_of(hard)).group(0)}」）。评审专家看到这种写法会"
                     f"质疑可行性；难点写研究本身难在哪，数据怎么拿到写在可行性里")
        if key and similar(plain_of(key), plain_of(hard)) > 0.7:
            E.append("「重点」和「难点」写的几乎是同一件事。重点是要解决的核心问题，难点是解决它时卡在哪，分开写")

    frame = [c for c in _list(d.get("框架提纲")) if isinstance(c, dict)]
    if len(frame) < 3:
        E.append(f"「框架提纲」只有 {len(frame)} 条。活页提纲要求「框架思路要列出提纲或目录」，至少列 3 条（第一章 / 子课题一 / 一、……）")
    covered = set()
    for i, c in enumerate(frame, 1):
        where = f"框架提纲 {i}"
        t = _s(c.get("标题"))
        if not t:
            E.append(f"{where} 没有「标题」")
            continue
        if not ns_sheet.OUTLINE.match(t):
            E.append(f"{where}「{t[:30]}」开头要带序号（第一章 / 子课题一 / 一、），评审专家和格式检查都按序号认提纲")
        if len(t) > 80:
            E.append(f"{where} 标题 {len(t)} 字，太长，提纲每条一行（80 字以内），展开的内容写在「要点」")
        ids = _ids(c.get("依据"))
        text_check(t + "\n" + _s(c.get("要点")), ids, where, lenient=[] if "建议" in ids else None)
        tg = []
        for x in _list(c.get("对应目标")):
            try:
                tg.append(int(str(x).strip()))
            except ValueError:
                E.append(f"{where} 的「对应目标」写数字（第几条主要目标），不是「{x}」")
        if not tg:
            E.append(f"{where} 没写「对应目标」")
        for g in tg:
            if not 1 <= g <= len(goals):
                E.append(f"{where} 对应目标 {g}，主要目标只有 {len(goals)} 条")
            covered.add(g)
    for i in range(1, len(goals) + 1):
        if frame and i not in covered:
            E.append(f"主要目标 {i} 在框架提纲里没有对应的章节。目标和框架要对得上，评审专家会逐条对")

    diff = [x for x in _list(d.get("与同类项目的区别")) if isinstance(x, dict)]
    if ctx.projects:
        if not diff:
            E.append("导入了国家社科基金同类项目，「与同类项目的区别」要逐项写：{\"项目\": \"P3\", \"区别\": …}。"
                     "活页提纲要求写清「相对于……国家社科基金同类项目的独到学术价值」")
        seen = set()
        for i, x in enumerate(diff, 1):
            p = _s(x.get("项目")).upper()
            where = f"与同类项目的区别 {i}"
            if p not in ctx.pid:
                E.append(f"{where} 的「项目」写「{p or '（空）'}」，导入的同类项目里没有。写 P 编号（见「检索结果.md」）")
                continue
            seen.add(p)
            t = _s(x.get("区别"))
            if not t:
                E.append(f"{where}（{p}）没写「区别」：已立项项目关注什么，本课题的视角、对象或方法哪里不同")
            else:
                text_check(t, _ids(x.get("依据")) + [p], where)
        left = [p for p in ctx.pid if p not in seen]
        if left and diff:
            W.append(f"同类项目 {'、'.join(left[:6])} 没写区别。不相关的可以不写，相近的要写清区别，否则会被认为重复研究")
    elif ctx.searched:
        W.append("还没导入国家社科基金同类项目清单。请用户到国家社科基金项目数据库按关键词查近五年立项，"
                 "复制结果后用 import --projects 导入；没有的话，选题依据里的同类项目对照只能写成【待补充】")

    res_ = d.get("预期成果") if isinstance(d.get("预期成果"), dict) else {}
    forms = [_s(x) for x in _list(res_.get("形式")) if _s(x)]
    if not forms:
        E.append(f"「预期成果」的「形式」没写，从 {' / '.join(FORMS)} 里选（申请书可多选），问用户打算出什么")
    for f in forms:
        if f not in FORMS:
            E.append(f"预期成果形式「{f}」不是申请书里的选项，只能是 {' / '.join(FORMS)}（论文写「论文集」或在说明里写系列论文）")
    if _s(res_.get("说明")):
        text_check(_s(res_.get("说明")), _ids(res_.get("依据")), "预期成果「说明」", lenient=[])

    plan = d.get("研究计划") if isinstance(d.get("研究计划"), dict) else {}
    try:
        yrs = int(str(plan.get("年限") or "").strip().rstrip("年"))
    except ValueError:
        yrs = 0
    if not yrs:
        E.append("「研究计划」的「年限」没写（几年完成，写整数）")
    elif rtype in YEARS:
        lo, hi = YEARS[rtype]
        if not lo <= yrs <= hi:
            E.append(f"研究计划 {yrs} 年，{rtype}一般 {lo}—{hi} 年完成（申报公告）。和用户确认后改")
    if _s(plan.get("文字")):
        text_check(_s(plan.get("文字")), _ids(plan.get("依据")), "研究计划", lenient=[])
    else:
        E.append("「研究计划」的「文字」没写：分几个阶段、各做什么")

    if kind == "西部":
        t, ids = _item(d.get("立足西部"))
        if not t:
            E.append("西部项目要写「立足西部」：选题怎样立足西部地区实际和优势（研究对象、地点、问题来自西部）")
        else:
            text_check(t, ids, "立足西部")
            if not WEST.search(t):
                E.append("「立足西部」里没看到西部地区的具体对象或地点")
    for x in _list(d.get("缺的材料")):
        if _s(x):
            res.holes.append(("缺的材料", _s(x)))
    if not ctx.searched:
        E.append("还没导入知网文献，也没做检索。先 import 知网导出的文献和同类项目清单，选题和新意要对照已有研究再定")
    return res


# ---------------------------------------------------------------- 初稿

def draft_filled(d: dict | None) -> bool:
    if not d:
        return False
    return any(isinstance(s, dict) and any(isinstance(p, dict) and _s(p.get("文字")) for p in _list(s.get("段落")))
               for s in _list(d.get("章节")))


def cite_order(sections, known=None) -> list[str]:
    """活页里引用的 L 编号，按第一次出现的顺序；known 给了时只留导入和检索结果里有的。"""
    out = []
    for s in sections:
        if s["部分"] not in SHEET_PARTS:
            continue
        for p in s["段落"]:
            for m in LREF.finditer(p["文字"]):
                if m.group(0) not in out and (known is None or m.group(0) in known):
                    out.append(m.group(0))
    return out


def render_text(text: str, num: dict, ctx: Ctx) -> str:
    """L5 → [n]，连着写的 L3、L5 → [1,2]；P2 → 《项目名称》（批准号）。"""
    def doi(m):
        w = ctx.wdoi.get(norm_doi(m.group(0)))
        return w["编号"] if w else m.group(0)
    text = DOI_RE.sub(doi, text)

    def group(m):
        ids = LREF.findall(m.group(0))
        ns = sorted({num[i] for i in ids if i in num})
        return "[" + ",".join(map(str, ns)) + "]" if ns else m.group(0)
    one = f"(?:{LREF.pattern})(?![A-Za-z])"
    text = re.sub(rf"[（(]?\s*{one}(?:\s*[,，、;；]?\s*{one})*\s*[）)]?", group, text)
    text = re.sub(r"\s+(\[\d)", r"\1", text)
    text = PREF.sub(lambda m: project_text(ctx.pid[m.group(0)]) if m.group(0) in ctx.pid else m.group(0), text)
    return re.sub(r"\s+(《)", r"\1", text)


def sheet_units(title: str, sections: list[dict], num: dict, ctx: Ctx) -> list[dict]:
    """按活页的样子组装段落（课题名称、六部分标题、正文、参考文献），交给 ns_sheet 查。"""
    units = [{"文本": f"课题名称：{title}", "类别": "正文"}]
    for part in SHEET_PARTS:
        units.append({"文本": HEAD[part], "类别": "标题"})
        for s in sections:
            if s["部分"] != part:
                continue
            for p in s["段落"]:
                t = render_text(p["文字"], num, ctx)
                sub = re.match(r"^\s*#{1,3}\s*(.+)$", t)
                units.append({"文本": sub.group(1).strip() if sub else t, "类别": "标题" if sub else "正文"})
    units.append({"文本": HEAD["参考文献"], "类别": "标题"})
    for t, n in num.items():
        units.append({"文本": f"[{n}] {work_full(ctx.wid[t])}", "类别": "正文"})
    for i, u in enumerate(units, 1):
        u["段"] = i
    return units


ESCALATE = ("要素", "课题名称", "匿名")


def check_draft(d: dict | None, err: str, ctx: Ctx, outline: dict | None = None) -> Result:
    res = Result()
    E, W = res.errors, res.warnings
    if d is None:
        res.filled = True
        E.append(f"初稿.json {err}")
        return res
    secs = d.get("章节")
    if not isinstance(secs, list):
        res.filled = True
        E.append("「章节」应该是列表 [ … ]")
        return res
    res.filled = draft_filled(d)
    if not res.filled:
        return res
    st = ctx.settings
    kind = _s(st.get("项目类别"))
    res.title = _s(d.get("课题名称"))
    check_title(ctx, res.title, E, W)
    if res.title:
        check_wording(ctx, res.title, "课题名称", E)
    if outline and _s(outline.get("课题名称")) and res.title and \
            ns_sheet._canon(_s(outline.get("课题名称"))) != ns_sheet._canon(res.title):
        E.append(f"初稿的课题名称「{res.title}」和确认过的提纲「{_s(outline.get('课题名称'))}」不一致。"
                 f"要改题目先改提纲，再给用户确认")
    seen = []
    pcited: list[str] = []
    for si, s in enumerate(secs, 1):
        if not isinstance(s, dict):
            E.append(f"章节 {si} 应该是 {{ … }}")
            continue
        part = _s(s.get("部分"))
        name = part or f"章节 {si}"
        if FORBID_SEC.search(part) or FORBID_SEC.search(_s(s.get("标题"))):
            E.append(f"「{name}」：本技能只起草课题论证活页和表三研究基础，不写摘要和经费预算")
            continue
        if part == "参考文献":
            E.append("「参考文献」不用写：程序按正文引用的 L 编号自动生成。要补自己读过的文献，生成后在 Word 里加")
            continue
        if part not in DPARTS:
            E.append(f"「{name}」的「部分」写「{part}」，只能是 {' / '.join(DPARTS)}")
            continue
        if part in seen:
            E.append(f"「{part}」写了两遍，合成一个章节")
            continue
        seen.append(part)
        sec = {"部分": part, "段落": []}
        res.sections.append(sec)
        sheet = part in SHEET_PARTS
        for pi, p in enumerate(_list(s.get("段落")), 1):
            where = f"「{part}」第 {pi} 段"
            if not isinstance(p, dict):
                E.append(f"{where} 应该写成 {{\"文字\": …, \"依据\": […]}}")
                continue
            text = _s(p.get("文字"))
            if not text:
                continue
            if SUBHEAD.match(text):
                check_wording(ctx, text, where, E)
                if part == "选题说明":
                    E.append(f"{where}：选题说明只有 300 字，不分小标题")
                sec["段落"].append({"文字": text, "依据": [], "建议": False, "小标题": True})
                continue
            ids = _ids(p.get("依据"))
            sug = "建议" in ids
            mids, lids, pids = check_ids(ctx, ids, where, E)
            holes = [h.strip() for h in HOLE.findall(text)]
            if not ids and not holes:
                E.append(f"{where} 没标「依据」。每段写清来自哪段材料（M1-3）、哪篇文献（L5）、哪个同类项目（P2），"
                         f"研究内容里起草时提出的安排标「建议」；材料里没有的写【待补充：…】")
            if sug and part not in SUGGEST_OK:
                E.append(f"{where} 的依据写了「建议」。{part}只能照材料、文献和同类项目写，不能自己提；没有的写【待补充：…】")
            in_l, in_p = check_wording(ctx, text, where, E)
            if part == "研究基础":
                if in_l or in_p:
                    E.append(f"{where} 引了文献或同类项目编号。研究基础（表三）只照你的材料写自己的成果和项目")
            else:
                for t in in_l:
                    if t not in res.cited:
                        res.cited.append(t)
                for t in in_p:
                    if t not in pcited:
                        pcited.append(t)
            if part == "选题依据":
                for t in lids:
                    if t not in in_l:
                        E.append(f"{where} 依据里有 {t}，正文没引。在用到这篇的句子后面写 {t}（生成时换成 [n]）")
                for t in pids:
                    if t not in in_p:
                        E.append(f"{where} 依据里有 {t}，正文没提。在说到这个项目的地方写 {t}（生成时换成项目名称和批准号）")
                for sent in SENT_SPLIT.split(HOLE.sub("〔待补充〕", text)):
                    bare = sent.replace("〔待补充〕", " ")
                    cited = LREF.search(sent) or DOI_RE.search(sent) or PREF.search(sent) or "〔待补充〕" in sent
                    if LIT_CLAIM.search(bare) and not OWN_SENT.search(bare) and not cited:
                        E.append(f"{where}：「{sent.strip()[:40]}」说的是已有研究，句子后面要标文献编号（L5）；"
                                 f"导入结果里没有合适的，写成【待补充：引用一篇……的文献】，不凭记忆引")
                    elif PROJ_CLAIM.search(bare) and not (PREF.search(sent) or "〔待补充〕" in sent):
                        E.append(f"{where}：「{sent.strip()[:40]}」说的是已立项项目，要标同类项目编号（P2）；"
                                 f"没导入的写成【待补充：对照国家社科基金同类项目……】")
            if sheet:
                for m in SELF_PUB.finditer(plain_of(text)):
                    E.append(f"{where}：「{m.group(0)}」。活页匿名评审，不写自己发表、出版、主持过什么，"
                             f"前期成果写在研究基础（申请书表三）；可行性里只能概括说「前期已有相关研究积累」")
                for m in OWN_UNIT.finditer(text):
                    E.append(f"{where}：「{m.group(0)}」会透露单位或所在地，活页里不写。改成具体的研究对象或地区名，"
                             f"或者不提")
                    break
            own = part == "研究基础"
            lenient = sug and not own
            check_numbers(ctx, text, mids, sorted(set(lids) | set(in_l)), sorted(set(pids) | set(in_p)), where, E,
                          own_only=own, miss=res.suggest if lenient else None)
            check_qty(ctx, text, mids, where, E, res.suggest if lenient else None)
            if own:
                check_basis(ctx, text, mids, where, E)
            if len(text) > 1200:
                W.append(f"{where} 有 {len(text)} 字，太长，拆成几段")
            res.holes.extend((part, h) for h in holes)
            sec["段落"].append({"文字": text, "依据": ids, "建议": sug})
    for part in DPARTS:
        if part not in seen:
            E.append(f"缺「{part}」部分。材料不够也要有这一节，写一段说明要补什么：【待补充：…】")
    res.pcited = pcited

    def part_text(name):
        return "\n".join(p["文字"] for s in res.sections if s["部分"] == name for p in s["段落"] if not p.get("小标题"))

    basis_text = part_text("选题依据")
    if basis_text:
        if ctx.projects and not PREF.search(basis_text):
            E.append("「选题依据」没对照国家社科基金同类项目。活页提纲要求写「相对于已有研究特别是国家社科基金同类项目的独到学术价值」，"
                     "写清和哪几个已立项项目（P 编号）的区别")
        elif not ctx.projects and not re.search(r"同类项目", basis_text):
            E.append("「选题依据」没对照国家社科基金同类项目，也没留【待补充：对照国家社科基金同类项目……】。"
                     "没导入同类项目清单时留一处待补充，提醒申请人去项目数据库查")
    if outline:
        rc = part_text("研究内容") + "\n" + "\n".join(p["文字"] for s in res.sections if s["部分"] == "研究内容"
                                                    for p in s["段落"])
        for i, c in enumerate([c for c in _list(outline.get("框架提纲")) if isinstance(c, dict)], 1):
            t = _s(c.get("标题"))
            g = _grams(t)
            if t and len(g & _grams(rc)) / max(1, len(g)) < 0.6:
                W.append(f"提纲里的框架 {i}「{t[:30]}」在初稿「研究内容」里没找到，和确认过的提纲对不上")
        for x in _list(outline.get("与同类项目的区别")):
            p = _s(x.get("项目")).upper() if isinstance(x, dict) else ""
            if p in ctx.pid and p not in pcited:
                W.append(f"提纲里写了和 {p} 的区别，初稿活页里没提到 {p}")
    inno = part_text("创新之处")
    if inno and not (LREF.search(inno) or PREF.search(inno) or HOLE.search(inno) or res.cited):
        W.append("创新之处没对照任何已有研究。写清和哪几篇文献（L 编号）、哪个同类项目（P 编号）相比新在哪")
    if kind == "西部" and not WEST.search(part_text("选题说明") + part_text("选题依据") + part_text("研究内容")):
        E.append("西部项目的活页里没看到立足西部的内容（研究对象、地点、问题来自西部地区）")
    basis = part_text("研究基础")
    phd_said = re.search(r"博士[^。]{0,60}(?:区别|不同|重复)|(?:区别|不同|重复)[^。]{0,60}博士", plain_of(basis))
    if basis and PHD.search(ctx.mat_text) and not (phd_said or any("博士" in h for _, h in res.holes)):
        E.append("材料里提到博士论文，研究基础要写本课题和博士论文的联系和区别（公告：预期成果与原论文重复不超过 60%），"
                 "材料里没写就留【待补充：本课题与博士论文的联系和区别】")

    # 按活页组装，查六部分、字数、课题名称、匿名
    if res.title and all(p in seen for p in SHEET_PARTS):
        num = {t: i for i, t in enumerate(cite_order(res.sections, ctx.wid), 1)}
        res.units = sheet_units(res.title, res.sections, num, ctx)
        names = {k: st.get(k) for k in ("申请人", "单位", "成员", "导师") if st.get(k)}
        sh = ns_sheet.check_sheet(res.units, title=res.title, settings=names, directions=ctx.directions)
        res.sheet, res.words = sh, sh.total
        for kd, msg, _ in sh.errors:
            E.append(f"活页格式【{kd}】{msg}")
        for kd, msg, _ in sh.warnings:
            if kd in ESCALATE and "参考文献里" not in msg and not (kd == "课题名称" and msg in " ".join(E)):
                E.append(f"活页格式【{kd}】{msg}")
            elif kd not in ("课题名称",):
                W.append(f"活页格式【{kd}】{msg}")
    return res
