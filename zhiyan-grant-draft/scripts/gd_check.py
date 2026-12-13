"""核对提纲.json 和 初稿.json：每段标了依据（材料段号 M1-3 / 检索文献 L5），数字、年份有出处，研究基础逐句能在申请人材料里找到，
文献只来自检索结果，没有「国际首次」这类说法，材料里没有的写成【待补充：…】，不写摘要和预算。"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path

import zy_facts as zf
from mr_search import DOI_RE, LREF, families, fold, norm_doi
from quote_check import NumberIndex as _NumberIndex
from quote_check import canon, numbers_in

_ALNUM_ID = re.compile(r"[A-Za-z][A-Za-z0-9_\-]*\d[A-Za-z0-9_\-]*")
# 13C-CH4、15N、18O 这类同位素标记里的质量数不是数据，免得 13C 被读成 13、12C 对上「12 年」
ISOTOPE = re.compile(r"(?<![\d.])\d{1,3}(?=(?:C|N|O|H|S|P|Fe|Cl|Br)(?![a-z]))")


def NumberIndex(units):
    """来源里的 H3K18、CD163、PD-1 这类编号不算数字（正文那边 numbers_in 也会去掉），免得 18% 靠 H3K18 对上。"""
    return _NumberIndex([(k, _ALNUM_ID.sub(" ", ISOTOPE.sub(" ", t or ""))) for k, t in units])

TYPES = ("面上", "青年基金C类", "青年基金B类", "青年基金A类", "地区")
CLASSIFIED = ("面上", "青年基金C类")
YOUTH = ("青年基金C类", "青年基金B类", "青年基金A类")
ATTRS = ("自由探索类", "目标导向类")
DPARTS = ("立项依据", "研究内容", "研究方案", "创新点", "研究基础")
MAX_CONTENTS = {"青年基金C类": 4, "地区": 4, "面上": 5, "青年基金B类": 5, "青年基金A类": 6}
CHARS_PER_PAGE = 900

MID = re.compile(r"(?<![A-Za-z0-9])M\d+-\d+(?![\d-])")
HOLE = re.compile(r"【待补充[:：]\s*([^【】]{2,}?)\s*】")
HOLE_MAX = 120   # 冒号后只写要补什么；再长多半是把解释、原因也塞进去了，那些写在正文里
BAD_HOLE = re.compile(r"【待补充[:：]?\s*】|【待补充[^:：】]|\[待补充")
FILLER = re.compile(r"[XＸ×]{2,}|某某|〇〇|○○|\[姓名\]|\[单位\]|\[导师\]|（此处[^）]{0,10}）")
OVERCLAIM = re.compile(
    r"填补[^，。；\n]{0,8}?空白|(?:国内外|国内|国际|世界|全球)(?:上)?(?:首次|首创|领先|一流水平|先进水平|前沿水平)|首创|颠覆性|革命性的?突破|"
    r"(?:将|拟|有望)?首次(?:揭示|发现|提出|阐明|证实|报道|建立|实现|系统)|"
    r"(?:必将|一定能|一定会|必然能|保证)(?:取得|发表|解决|实现|成功)")
ROLE = re.compile(r"主持|负责人|第一作者|通讯作者|共同一作|独立作者|独立完成|已发表|发表|已录用|录用|已授权|授权|"
                  r"(?:一|二|三|特)等奖|(?<![A-Za-z])(?:SCI|SSCI|EI|CSSCI)(?![A-Za-z])|顶刊|影响因子")
COUNT = re.compile(r"(?:\d+|[一二两三四五六七八九十]+)\s*(?:篇|项|次|部|件|本)")
AUTHOR_YEAR = re.compile(r"[A-Z][a-z]+\s+et al\.?|[A-Z][a-z]+\s*等(?:人)?\s*[（(]?\s*(?:19|20)\d{2}|"
                         r"[（(][^（）()\n]{1,30}?[，,]\s*(?:19|20)\d{2}[a-z]?[）)]|[㐀-鿿]{2,4}(?:等人?|团队|课题组)\s*[（(]?\s*(?:19|20)\d{2}")
YEAR = re.compile(r"(?<!\d)((?:19|20)\d{2})\s*年(?!代)")
FORBID_SEC = re.compile(r"摘\s*要|abstract|预算|经费|budget", re.I)
TECH_GOAL = re.compile(r"^(?:本项目)?(?:拟|旨在|将|要)?(?:建立|构建|开发|搭建|研制|设计|打造|研发)|(?:平台|系统|数据库|软件)(?:的)?(?:建立|构建|开发)?[。？?]?$")
QUESTION = re.compile(r"[？?]|如何|是否|为何|为什么|怎样|什么|哪些|机制|规律|关系")
SUMMARY_SENT = re.compile(r"^(?:这些|以上|上述|综上|总之|由此)")
SENT_SPLIT = re.compile(r"(?<=[。！？；!?;])")
PLAN_NEEDS = (("样本量", re.compile(r"样本量|例数|每组\s*\d|[nN]\s*=\s*\d|\d+\s*(?:只|例|名|对)")),
              ("对照", re.compile(r"对照")),
              ("统计方法", re.compile(r"统计")))
TRACE_MIN = 0.5
SUGGEST = ("建议",)   # 依据写「建议」：起草时提出的设计，要申请人确认
# 带单位的量（每组 8 只、3 次重复、10 mg/kg）：小数字也要有出处，样本量、剂量不能编
QTY = re.compile(r"(?<![\d.A-Za-z])(\d+(?:\.\d+)?)\s*(?:只|例|名|组|对|窝|批|[次个](?:生物学|技术)?重复|次|天|周|个月|小时|分钟|"
                 r"mg|μg|ug|ng|mL|ml|μL|uL|μM|uM|nM|mM|kg|Gy)(?![A-Za-z])")
LIT_CLAIM = re.compile(r"(?:研究|工作|报道|文献|证据|实验)(?:已|也)?(?:发现|表明|显示|证实|提示|报道|揭示)|"
                       r"(?:已有|既往|近期|最近|此前|先前|早期|大量|多项|越来越多的|有)(?:研究|报道|工作|证据)|据报道|有学者|学者们?(?:发现|指出|提出)")
OWN_SENT = re.compile(r"申请人|前期|预实验|我们|本课题组|本项目")
STD_ALPHA = re.compile(r"[Pp]\s*[<＜]\s*0\.05|α\s*[=＝]\s*0\.05|检验水准\s*0\.05")
SUBHEAD = re.compile(r"^\s*#{1,3}\s*\S")
INDEP = re.compile(r"导师|独立|博士(?:期间|阶段|课题)|博士后(?:期间|课题)|合作者")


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
        out += [t.strip().upper() for t in re.split(r"[,，、;；\s]+", _s(x)) if t.strip()]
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
    s = MID.sub(" ", s)
    s = DOI_RE.sub(" ", s)
    s = re.sub(r"(?:研究内容|内容|目标|子课题|任务|创新点|方案|关键问题|第)\s*[（(]?\d+[）)]?", " ", s)
    s = re.sub(r"(?:图|表|Fig(?:ure)?\.?|Table)\s*S?\d+[A-Za-z]?", " ", s, flags=re.I)
    s = YEAR.sub(" ", s)
    s = STD_ALPHA.sub(" ", s)
    s = ISOTOPE.sub(" ", s)
    return s


def plain_of(text: str) -> str:
    return HOLE.sub(" ", text)


@dataclass
class Result:
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    filled: bool = False
    sections: list[dict] = field(default_factory=list)
    holes: list[tuple[str, str]] = field(default_factory=list)
    cited: list[str] = field(default_factory=list)     # L 编号，按第一次出现的顺序
    chars: int = 0
    suggest: list = field(default_factory=list)   # 研究方案里起草时提出、要申请人确认的数字

    @property
    def ok(self) -> bool:
        return self.filled and not self.errors


class Ctx:
    def __init__(self, mats: list[dict], search: dict, settings: dict):
        self.mats = {m["编号"]: m for m in mats}
        self.mat_text = "\n".join(m["文本"] for m in mats)
        self.mat_flat = canon(self.mat_text)
        self.mat_grams = set()
        for m in mats:
            c = canon(m["文本"])
            self.mat_grams |= {c[i:i + 2] for i in range(len(c) - 1)}
        self.works = [w for w in (search or {}).get("works", []) if not w.get("本稿")]
        self.wid = {w["编号"]: w for w in self.works}
        self.wdoi = {w["DOI"]: w for w in self.works if w.get("DOI")}
        self.searched = bool((search or {}).get("queries"))
        self.settings = settings
        self.mat_dois = {norm_doi(m.group(0)) for m in DOI_RE.finditer(self.mat_text)}
        self.mat_nums = NumberIndex([(k, m["文本"]) for k, m in self.mats.items()])
        self.all_nums = NumberIndex([(k, m["文本"]) for k, m in self.mats.items()] +
                                    [(w["编号"], self.wtext(w)) for w in self.works])

    @staticmethod
    def wtext(w: dict) -> str:
        return (w.get("题目") or "") + " " + (w.get("摘要") or "")

    def text_of(self, mids, lids) -> list[str]:
        return [self.mats[i]["文本"] for i in mids if i in self.mats] + [self.wtext(self.wid[i]) for i in lids if i in self.wid]


# ---------------------------------------------------------------- 通用检查

def check_ids(ctx: Ctx, ids: list[str], where: str, E: list) -> tuple[list[str], list[str]]:
    mids, lids = [], []
    for t in ids:
        if t in SUGGEST:
            continue
        if MID.fullmatch(t):
            if t in ctx.mats:
                mids.append(t)
            else:
                E.append(f"{where} 的依据写了 {t}，材料里没有这一段（材料段号见「材料/材料.md」）")
        elif re.fullmatch(r"L\d+", t):
            if t in ctx.wid:
                lids.append(t)
            else:
                E.append(f"{where} 的依据写了 {t}，检索结果里没有这个编号")
        else:
            E.append(f"{where} 的依据「{t}」看不懂：只写材料段号（M1-3）、检索文献编号（L5）或「建议」")
    return mids, lids


def check_wording(ctx: Ctx, text: str, where: str, E: list) -> list[str]:
    """国际首次、XX 占位、待补充写法、文献引用。返回正文里写到的 L 编号。"""
    for m in OVERCLAIM.finditer(text):
        E.append(f"{where}：「{m.group(0)}」。没做的研究不能说首次、领先、填补空白，函评专家会对照文献挑这一点；"
                 f"改成具体说和检索到的已有工作有什么不同")
    for m in FILLER.finditer(text):
        E.append(f"{where}：「{m.group(0)}」。不要留 XX、某某这类空，要申请人补的写成【待补充：要补什么】")
    if BAD_HOLE.search(text):
        E.append(f"{where}：【待补充】的写法不对，写成【待补充：要补什么】（中文方括号，冒号后写清要补的内容）")
    for h in HOLE.findall(text):
        if len(h.strip()) > HOLE_MAX:
            E.append(f"{where}：【待补充：{h.strip()[:20]}…】有 {len(h.strip())} 字，太长了（最多 {HOLE_MAX} 字）。"
                     f"冒号后只写要补什么；为什么要补、检索时遇到了什么，写到正文里，或拆成几处【待补充】")
    for m in MID.finditer(text):
        E.append(f"{where} 正文里写了材料段号 {m.group(0)}。材料段号只写在「依据」里，正文不写")
        break
    lids = []
    for m in LREF.finditer(text):
        if m.group(0) in ctx.wid:
            lids.append(m.group(0))
        else:
            E.append(f"{where} 写了 {m.group(0)}，检索结果里没有这个编号。文献只能来自「检索结果.md」")
    for m in DOI_RE.finditer(text):
        d = norm_doi(m.group(0))
        if d in ctx.wdoi:
            lids.append(ctx.wdoi[d]["编号"])
        elif d not in ctx.mat_dois:
            E.append(f"{where} 里的 DOI {d} 不在检索结果里，材料里也没有。不能凭记忆写文献")
    for m in AUTHOR_YEAR.finditer(plain_of(text)):
        E.append(f"{where} 写了「{m.group(0).strip()}」。文献一律用检索结果的编号引用（如「……L5」），生成时程序换成 [n] 并列出参考文献；"
                 f"不凭记忆写作者和年份")
    return lids


def check_numbers(ctx: Ctx, text: str, mids, lids, where: str, E: list, own_only: bool = False,
                  miss: list | None = None) -> None:
    """miss 不为 None 时，哪里都找不到的数字记进 miss（起草时的建议值），不算错。"""
    plain = _strip_ids(plain_of(text))
    idx = NumberIndex([("x", t) for t in (ctx.text_of(mids, []) if own_only else ctx.text_of(mids, lids))])
    pool = ctx.mat_nums if own_only else ctx.all_nums
    for s, pct in dict.fromkeys(numbers_in(plain)):   # 同一个数字写两遍只报一次
        if idx.find(s, pct)[0]:
            continue
        shown = s + ("%" if pct else "")
        st, at = pool.find(s, pct)
        if st and miss is not None and not any(MID.fullmatch(str(x)) for x in at):
            # 能写「建议」的地方，数字只在没引的文献里碰巧出现（如 0.25 mm 粒级），按建议值处理，不逼着引不相干的文献
            miss.append((where, shown))
        elif st:
            E.append(f"{where} 的数字 {shown} 出自 {'、'.join(map(str, at[:3]))}，「依据」里没标，补上")
        elif miss is not None:
            miss.append((where, shown))
        else:
            what = "你的材料" if own_only else "你的材料和检索结果"
            E.append(f"{where} 的数字 {shown} 在{what}里都找不到。不能编数字：删掉，或写成【待补充：…】请申请人填真实数据")
    years = {str(ctx.wid[i].get("年份")) for i in lids if i in ctx.wid}
    own = " ".join(ctx.text_of(mids, []))
    for m in YEAR.finditer(plain_of(text)):
        y = m.group(1)
        if y in years or y in own:
            continue
        E.append(f"{where} 的「{m.group(0)}」在标的文献和材料里都对不上。年份要和所引文献的发表年份一致，或照材料写")


def _grams(s: str) -> set[str]:
    c = canon(s)
    return {c[i:i + 2] for i in range(len(c) - 1)}


def trace_ratio(ctx: Ctx, sent: str) -> float:
    g = _grams(sent)
    return len(g & ctx.mat_grams) / len(g) if g else 1.0


def check_qty(ctx: Ctx, text: str, mids, where: str, E: list, lenient: list | None = None) -> None:
    """带单位的小数字（每组 8 只、3 次重复）：照材料写，或写成建议 / 待补充。"""
    own = ctx.text_of(mids, [])
    idx = NumberIndex([("x", t) for t in own])
    plain = plain_of(text)
    for m in QTY.finditer(plain):
        v = m.group(1)
        if "." not in v and int(v) > 10:
            continue  # 大数字 check_numbers 已经查过
        if idx.find(v)[0] or canon(m.group(0)) in ctx.mat_flat:
            continue
        if lenient is not None:
            lenient.append((where, m.group(0)))
        else:
            E.append(f"{where} 的「{m.group(0)}」在标的材料里找不到。样本量、剂量、次数照材料写；"
                     f"材料里没有的写成【待补充：…】，或者在研究方案里作为建议写、依据标「建议」")


# ---------------------------------------------------------------- 提纲

def _item(v) -> tuple[str, list[str]]:
    if isinstance(v, dict):
        return _s(v.get("文字")), _ids(v.get("依据"))
    return _s(v), []


def outline_filled(d: dict | None) -> bool:
    if not d:
        return False
    return bool(_item(d.get("科学问题"))[0] or any(isinstance(c, dict) and _s(c.get("标题")) for c in _list(d.get("研究内容"))))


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
    kind = _s(d.get("项目类型")) or _s(ctx.settings.get("项目类型"))
    if kind not in TYPES:
        E.append(f"项目类型「{kind}」看不懂，只能是 {' / '.join(TYPES)}")
    attr = _s(d.get("研究属性")) or _s(ctx.settings.get("研究属性"))
    if kind in CLASSIFIED and attr not in ATTRS:
        E.append(f"{kind}按研究属性分类评审，「研究属性」写 {' / '.join(ATTRS)}（问用户选哪一类）")
    if not _s(d.get("题目")):
        W.append("还没有题目。题目写清研究对象和要回答的问题，不写「平台」「体系」这类大词")

    def text_check(text, ids, where, lenient=None, report_ids=True):
        mids, lids = check_ids(ctx, ids, where, E if report_ids else [])
        lids += check_wording(ctx, text, where, E)
        check_numbers(ctx, text, mids, lids, where, E, miss=lenient)
        check_qty(ctx, text, mids, where, E, lenient)
        res.holes += [(where, h.strip()) for h in HOLE.findall(text)]
        return mids, lids

    q, qids = _item(d.get("科学问题"))
    if not q:
        E.append("「科学问题」没写。写成一个要回答的问题：什么机制 / 规律 / 关系还不清楚")
    else:
        text_check(q, qids, "科学问题")
        core = plain_of(q).strip()
        if TECH_GOAL.search(core):
            E.append(f"科学问题写成了技术目标（「{core[:40]}」）。建平台、建模型、开发系统是手段，不是科学问题；"
                     f"写成要回答的问题，如「X 是否 / 如何通过 Y 影响 Z」")
        elif not QUESTION.search(core):
            W.append("科学问题读起来不像一个问题。函评专家第一眼找的是「要回答什么」，建议写成「X 是否 / 如何……」")
    h, hids = _item(d.get("假说"))
    if h:
        text_check(h, hids, "假说")

    goals = [_s(g) for g in _list(d.get("研究目标")) if _s(g)]
    if not goals:
        E.append("「研究目标」没写，列 1～3 条")
    for i, g in enumerate(goals, 1):
        text_check(g, [], f"研究目标 {i}")
    if goals and all(TECH_GOAL.search(plain_of(g).strip()) for g in goals):
        W.append("研究目标全是「建立 / 构建 / 开发」，看不出要阐明什么。至少有一条写要阐明的机制或规律")

    contents = [c for c in _list(d.get("研究内容")) if isinstance(c, dict)]
    n = len(contents)
    cap = MAX_CONTENTS.get(kind, 5)
    if n == 0:
        E.append("「研究内容」没写")
    elif n > cap:
        E.append(f"研究内容有 {n} 项，{kind or '这类项目'}一般不超过 {cap - 1} 项。内容太多是函评最常见的意见之一"
                 f"（经费和年限做不完），合并或砍掉和科学问题关系远的")
    elif kind == "青年基金C类" and n > 3:
        W.append(f"研究内容有 {n} 项。C 类 30 万、3 年，通常 2～3 项更稳妥")
    elif n == 1:
        W.append("研究内容只有 1 项，看看能不能按逻辑拆成 2～3 个层层递进的问题")
    covered = set()
    for i, c in enumerate(contents, 1):
        where = f"研究内容 {i}"
        title = _s(c.get("标题"))
        if not title:
            E.append(f"{where} 没有「标题」")
        ask = _s(c.get("要回答的问题"))
        if not ask:
            E.append(f"{where} 没写「要回答的问题」：每项内容要说清楚回答科学问题的哪一部分")
        # 一项内容只有一个「依据」，三栏都按它核对数字；依据本身写错只在标题那栏报一次
        for k in ("标题", "要回答的问题", "主要做法"):
            if _s(c.get(k)):
                text_check(_s(c.get(k)), _ids(c.get("依据")), f"{where}「{k}」",
                           lenient=[] if k == "主要做法" else None, report_ids=k == "标题")
        tg = []
        for x in _list(c.get("对应目标")):
            try:
                tg.append(int(str(x).strip()))
            except ValueError:
                E.append(f"{where} 的「对应目标」写数字（第几条研究目标），不是「{x}」")
        if not tg:
            E.append(f"{where} 没写「对应目标」")
        for t in tg:
            if not 1 <= t <= len(goals):
                E.append(f"{where} 对应目标 {t}，研究目标只有 {len(goals)} 条")
            covered.add(t)
    for i in range(1, len(goals) + 1):
        if contents and i not in covered:
            E.append(f"研究目标 {i} 没有研究内容对应。目标、内容、方案要一一对得上，函评专家会逐条对")

    if kind in YOUTH:
        sep, sids = _item(d.get("与导师课题的区别"))
        if not sep:
            E.append("青年类项目要写「与导师课题的区别」：本项目和博士 / 博后导师的课题有什么不同、哪些是申请人自己的想法。"
                     "材料里没有就写【待补充：…】请申请人自己写；申请人和导师课题确实无关的写「不适用：原因」")
        elif not sep.startswith("不适用"):
            text_check(sep, sids, "与导师课题的区别")
    for i, x in enumerate(_list(d.get("缺的材料")), 1):
        if _s(x):
            res.holes.append(("缺的材料", _s(x)))
    if not ctx.searched:
        E.append("还没做文献检索。先 search，提纲里的科学问题和研究内容要对照检索到的已有工作再定")
    return res


# ---------------------------------------------------------------- 初稿

def draft_filled(d: dict | None) -> bool:
    if not d:
        return False
    return any(isinstance(s, dict) and any(isinstance(p, dict) and _s(p.get("文字")) for p in _list(s.get("段落")))
               for s in _list(d.get("章节")))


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
    kind = _s(ctx.settings.get("项目类型"))
    if not _s(d.get("题目")):
        E.append("初稿没有「题目」")
    else:
        check_wording(ctx, _s(d["题目"]), "题目", E)
    seen_parts = []
    cited: list[str] = []
    body_all = []
    for si, s in enumerate(secs, 1):
        if not isinstance(s, dict):
            E.append(f"章节 {si} 应该是 {{ … }}")
            continue
        part, title = _s(s.get("部分")), _s(s.get("标题"))
        name = title or part or f"章节 {si}"
        if FORBID_SEC.search(title) or FORBID_SEC.search(part):
            E.append(f"「{name}」：本技能只起草正文，不写摘要和预算。摘要等正文改定后由申请人自己概括；"
                     f"青年类项目包干制不编预算，其他类型用「基金申请书检查与预算」技能")
            continue
        if part not in DPARTS:
            E.append(f"「{name}」的「部分」写「{part}」，只能是 {' / '.join(DPARTS)}")
            continue
        seen_parts.append(part)
        paras = [p for p in _list(s.get("段落"))]
        sec = {"部分": part, "标题": title, "段落": []}
        res.sections.append(sec)
        for pi, p in enumerate(paras, 1):
            where = f"「{name}」第 {pi} 段"
            if not isinstance(p, dict):
                E.append(f"{where} 应该写成 {{\"文字\": …, \"依据\": […]}}")
                continue
            text = _s(p.get("文字"))
            if not text:
                continue
            if SUBHEAD.match(text):
                check_wording(ctx, text, where, E)
                sec["段落"].append({"文字": text, "依据": [], "建议": False, "小标题": True})
                continue
            ids = _ids(p.get("依据"))
            sug = any(t in SUGGEST for t in ids)
            mids, lids = check_ids(ctx, ids, where, E)
            holes = [h.strip() for h in HOLE.findall(text)]
            if not ids and not holes:
                E.append(f"{where} 没标「依据」。每段写清来自哪段材料（M1-3）、哪篇检索文献（L5），"
                         f"研究方案里起草时提出的设计标「建议」；材料里没有的写【待补充：…】")
            if sug and part not in ("研究内容", "研究方案", "创新点"):
                E.append(f"{where} 的依据写了「建议」。{part}只能照材料和检索文献写，不能自己提；没有的写【待补充：…】")
            in_text = check_wording(ctx, text, where, E)
            for t in in_text:
                if t not in cited:
                    cited.append(t)
            if part == "立项依据":
                for t in lids:
                    if t not in in_text:
                        E.append(f"{where} 依据里有 {t}，正文没引。在用到这篇的句子后面写 {t}（生成时换成 [n]）")
                # 【待补充：…；…】里的分号、句号不切句，整处当一个记号，免得切出半截被当成正文
                for sent in SENT_SPLIT.split(HOLE.sub("〔待补充〕", text)):
                    if LIT_CLAIM.search(sent.replace("〔待补充〕", " ")) and not OWN_SENT.search(sent) and not (LREF.search(sent) or DOI_RE.search(sent) or "〔待补充〕" in sent):
                        E.append(f"{where}：「{sent.strip()[:40]}」说的是已有研究，句子后面要标检索文献编号（L5）；"
                                 f"检索结果里没有合适的，写成【待补充：引用一篇……的文献】，不凭记忆引")
            own = part == "研究基础"
            lenient = sug and not own   # 起草时提出的设计：材料里没有的数字不算错，列进「要你确认的建议」
            nerr: list[str] = []
            check_numbers(ctx, text, mids, sorted(set(lids) | set(in_text)), where, nerr, own_only=own, miss=res.suggest if lenient else None)
            E += nerr
            check_qty(ctx, text, mids, where, E, res.suggest if lenient else None)
            if own:
                check_basis(ctx, text, mids, where, E)
            if len(text) > 1500:
                W.append(f"{where} 有 {len(text)} 字，太长，拆成几段")
            res.holes += [(name, h) for h in holes]
            sec["段落"].append({"文字": text, "依据": ids, "建议": sug})
            body_all.append(text)
    for part in DPARTS:
        if part not in seen_parts:
            E.append(f"缺「{part}」部分。材料不够也要有这一节，写一段说明要补什么：【待补充：…】")
    res.cited = cited

    def part_text(name):
        return "\n".join(p["文字"] for s in res.sections if s["部分"] == name for p in s["段落"] if not p.get("小标题"))

    plan = part_text("研究方案")
    if plan:
        for what, rx in PLAN_NEEDS:
            if not rx.search(plan):
                E.append(f"研究方案没写{what}。方法专家必看这一条：写上，或写成【待补充：{what}】请申请人定")
    inno = part_text("创新点")
    if inno and not ctx.searched:
        E.append("还没做文献检索就写了创新点。先 search，创新点要对照检索到的已有工作写")
    elif inno and not (LREF.search(inno) or HOLE.search(inno)):
        W.append("创新点没对照任何检索文献。写清和哪几篇已有工作（L 编号）相比新在哪，函评专家会这样核对")
    basis = part_text("研究基础")
    if basis and not re.search(r"条件|平台|仪器|设备|实验室|样本库", basis):
        W.append("研究基础没写工作条件（实验平台、仪器、样本来源）。材料里有就写上，没有就写【待补充：工作条件】")
    if kind in YOUTH and not INDEP.search("\n".join(body_all)):
        E.append("青年类项目要写申请人的独立性：本项目和导师课题的区别、哪些是自己的想法。材料里没有就写【待补充：…】")
    if outline:
        rc = part_text("研究内容")
        for i, c in enumerate([c for c in _list(outline.get("研究内容")) if isinstance(c, dict)], 1):
            t = _s(c.get("标题"))
            g = _grams(t)
            if t and rc and len(g & _grams(rc)) / max(1, len(g)) < 0.6:
                W.append(f"提纲里的研究内容 {i}「{t[:30]}」在初稿「研究内容」里没找到，和确认过的提纲对不上")
    res.chars = sum(len(canon(plain_of(t))) for t in body_all)
    pages = res.chars / CHARS_PER_PAGE
    if pages > 30:
        E.append(f"正文约 {res.chars} 字，粗估 {pages:.0f} 页，超过 30 页（「瘦身提质」上限），删减")
    elif pages > 26:
        W.append(f"正文约 {res.chars} 字，粗估 {pages:.0f} 页，接近 30 页上限，申请人补充图表后可能超")
    return res


def check_basis(ctx: Ctx, text: str, mids, where: str, E: list) -> None:
    """研究基础：每句能在申请人材料里找到；角色、数量、英文名、奖项照材料写。"""
    plain = plain_of(text)
    srcs = list(ctx.mats[k]["文本"] for k in ctx.mats)
    for _line, kind, v, c in zf.check_facts(_strip_ids(plain), srcs):
        if kind == "数字":
            continue  # check_numbers 已经查过
        E.append(f"{where} 的{kind}「{v}」在你的材料里找不到（原句：{c}）。研究基础只能照材料写，不确定的写【待补充：…】")
    for m in ROLE.finditer(plain):
        if canon(m.group(0)) not in ctx.mat_flat:
            E.append(f"{where}「{m.group(0)}」在材料里找不到。角色和成果照材料写：「参与」不能写成「主持」，没发表的不能写发表")
    for m in COUNT.finditer(plain):
        if canon(m.group(0)) not in ctx.mat_flat:
            E.append(f"{where}「{m.group(0)}」在材料里找不到。论文、项目、专利的数量照材料写，不确定的写【待补充：…】")
    for sent in SENT_SPLIT.split(_strip_ids(plain)):
        if len(canon(sent)) < 12 or SUMMARY_SENT.search(sent.strip()):
            continue
        r = trace_ratio(ctx, sent)
        if r < TRACE_MIN:
            E.append(f"{where}：「{sent.strip()[:40]}」在材料里找不到依据（和材料重合 {r:.0%}）。研究基础不能编，"
                     f"材料里没有的写成【待补充：…】")
