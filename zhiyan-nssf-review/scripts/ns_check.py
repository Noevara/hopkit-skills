"""核对评审.json：原文逐字存在、数字有出处、文献和同类项目来自检索 / 导入结果、必查清单都有结论（活页格式检查查出的问题不能漏）、
不替申请人写段落、不预测能否立项。"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path

import ns_sheet
from mr_search import DOI_RE, LREF, families, fold, norm_doi
from quote_check import EXACT, MOVED, NEAR, SHORT, Match, NumberIndex, Source, canon, fmt_units, numbers_in

TYPES = ("重点", "一般", "青年", "西部")
RTYPES = ("基础研究", "应用研究", "综合研究", "其他研究")
ROLES = ("本学科小同行", "方法专家", "学科评审组大同行")
SEVERITY = ("必改", "建议", "小问题")
PARTS = ("课题名称",) + ns_sheet.PARTS + ("其他",)
WEST_ITEM = "是否立足西部实际"
ANON_ITEM = "活页是否匿名"
FORMAT_ITEM = "字数和格式"
CHECKLIST = (
    "选题说明是否讲清问题、视角和概念",
    "课题名称是否具体、不照搬研究方向",
    "学术史梳理是否有评析而非罗列",
    "是否对照了国家社科基金同类项目",
    "学术价值和应用价值是否具体",
    "重点难点是否找准",
    "整体框架是否有提纲且对应目标",
    "研究计划和可行性是否可信",
    "学术观点和研究方法是否有创新",
    "预期成果是否实在",
    WEST_ITEM,
    ANON_ITEM,
    FORMAT_ITEM,
    "表述是否严谨规范",
)
VERDICT = ("有问题", "未发现问题", "不适用")

_CJK = re.compile(r"[㐀-鿿]")
_PRAISE = re.compile(r"非常出色|十分出色|令人印象深刻|堪称|里程碑|开创性|极具价值|意义重大|非常重要|十分重要|水平很高|国际一流|填补空白|"
                     r"\b(?:excellent|outstanding|impressive|remarkable|groundbreaking)\b", re.I)
_VERDICT_WORDS = re.compile(
    r"(?:建议|予以|优先|同意|不予|不建议)(?:资助|立项|入围)|(?:资助|立项)(?:意见|建议)\s*[:：]|"
    r"(?:获批|中标|资助|立项|入围)(?:的)?(?:概率|可能性?|机会|几率|希望)|命中率|"
    r"\d+\s*[%％]\s*(?:的)?(?:概率|可能|把握)|评审等级|(?:打|给|评)\s*\d+(?:\.\d+)?\s*分|"
    r"综合评价\s*[:：]?\s*[ABCD优良中差](?![A-Za-z])|(?:评为|定为|给予?)\s*[ABCD]\s*(?:类|档|等|级)(?![A-Za-z])|"
    r"(?:能|可以|可能|有望|很难|难以)(?:获批|立项|入围|中标|拿到资助|获得资助)")
_REWRITE = re.compile(r"(?:改为|改成|改写为|改写成|写成|修改为|替换为|可写为|可以写|参考写法|示例写法)\s*[:：]?\s*[「“\"]([^」”\"]{50,})")
_RETITLE = re.compile(r"(?:改为|改成|改写为|改写成|修改为|替换为|可写为|可以写|可拟为|拟为|建议题目|题目可以是|如)\s*[:：]?\s*"
                      r"[「“\"《]([^」”\"》]{8,})")
_EN_CITE = re.compile(r"\b([A-Z][A-Za-z'\-]+(?:[ -][A-Z][A-Za-z'\-]+)?)\s+(?:et al\.?|and colleagues)(?:,|\s)*[(\[]?\s*((?:19|20)\d{2})\b")
_ZH_CITE = re.compile(r"([㐀-鿿]{2,3})(?:等人?|团队|课题组|和[㐀-鿿]{2,3})?\s*[（(]\s*((?:19|20)\d{2})\s*[)）]")
_LID = re.compile(r"^L\d+$")
_PID = re.compile(r"^P\d+$")
PREF = re.compile(r"(?<![A-Za-z0-9\-])P\d+(?![\d\-])")
_NOT_NAME = re.compile(r"研究|课题|项目|报告|文件|意见|通知|规定|办法|数据|统计|调查|年鉴|公报|决定|纲要|规划|方案|政策|会议|讲话|指出")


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


def _para_no(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    t = re.sub(r"[第段\s]", "", _s(v))
    return int(t) if t.isdigit() else None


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
                else "引号没有配对；原文里的英文双引号要写成 \\\" 或换成中文引号" if "Unterminated" in e.msg
                else "字符串里有换行，请删掉或写成 \\n" if "control character" in e.msg else e.msg)
        return None, f"JSON 格式有误：第 {e.lineno} 行第 {e.colno} 列附近（{hint}）"
    if not isinstance(d, dict):
        return None, "最外层应该是 { … }"
    return d, ""


def format_issues(sh: ns_sheet.Sheet) -> list[dict]:
    """活页格式检查的结果编号 F1、F2…（必须改在前），评审.json 的必查清单可以直接引用。"""
    out = []
    for level, items in (("必须改", sh.errors), ("请确认", sh.warnings)):
        for kind, msg, paras in items:
            out.append({"编号": f"F{len(out) + 1}", "级别": level, "类别": kind, "说明": msg, "段": paras})
    return out


def sheet_of(units: list[dict], settings: dict, directions: list[str]) -> tuple[ns_sheet.Sheet, list[dict]]:
    names = {k: settings.get(k) for k in ("申请人", "单位", "成员", "导师", "其他") if settings.get(k)}
    sh = ns_sheet.check_sheet(units, title=settings.get("课题名称") or "", settings=names, directions=directions,
                              n_images=int(settings.get("图片数") or 0))
    return sh, format_issues(sh)


@dataclass
class Result:
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    filled: bool = False
    info: dict = field(default_factory=dict)
    experts: list[dict] = field(default_factory=list)
    by_id: dict = field(default_factory=dict)
    checklist: list[dict] = field(default_factory=list)
    novelty: dict = field(default_factory=dict)
    summary: dict = field(default_factory=dict)
    cited: list[dict] = field(default_factory=list)
    projects: list[dict] = field(default_factory=list)
    fmt: list[dict] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return self.filled and not self.errors


class Ctx:
    def __init__(self, units, search, settings: dict, directions: list[str] | None = None):
        self.units = units
        self.by = {u["段"]: u for u in units}
        self.src = Source([(u["段"], u["文本"]) for u in units], "段")
        search = search or {}
        self.works = [w for w in search.get("works", []) if not w.get("本稿")]
        self.wid = {w["编号"]: w for w in self.works}
        self.wdoi = {w["DOI"]: w for w in self.works if w.get("DOI")}
        self.projects = list(search.get("projects", []))
        self.pid = {p["编号"]: p for p in self.projects}
        self.queries = list(search.get("queries", []))
        self.imports = list(search.get("imports", []))
        self.searched = bool(self.queries or self.imports)
        self.settings = settings
        self.sheet, self.fmt = sheet_of(units, settings, directions or [])
        self.fid = {f["编号"]: f for f in self.fmt}
        alltext = "\n".join(u["文本"] for u in units)
        self.ms_fold = fold(alltext)
        self.ms_dois = {norm_doi(m.group(0)) for m in DOI_RE.finditer(alltext)}
        extra = [(f"文献{w['编号']}", (w.get("题目") or "") + " " + (w.get("摘要") or "")) for w in self.works]
        extra += [(f"项目{p['编号']}", " ".join(_s(p.get(k)) for k in ("批准号", "名称", "年份", "相关成果")))
                  for p in self.projects]
        extra.append(("格式检查", " ".join(f["说明"] for f in self.fmt)))
        extra.append(("设置", " ".join(_s(v) for k, v in settings.items()
                                     if isinstance(v, (str, int, float)) and k not in ("申请人", "单位", "导师"))))
        self.nums = NumberIndex([(u["段"], u["文本"]) for u in units] + extra)
        self.used: dict[str, dict] = {}
        self.used_p: dict[str, dict] = {}


def _quote(ctx: Ctx, quote: str, para):
    if para in ctx.by and canon(quote) and canon(quote) == canon(ctx.by[para]["文本"]):
        return Match(EXACT, [para], 1.0, ctx.by[para]["文本"])
    return ctx.src.locate(quote, para)


def _quote_err(where: str, m) -> str | None:
    if m.status == EXACT:
        return f"{where}：原文跨了第 {fmt_units(m.units)} 段，请只摘一段里的话" if len(m.units) > 1 else None
    if m.status == MOVED:
        return f"{where}：段号不对，{m.note}，请把段号改成 {fmt_units(m.units)}"
    if m.status == NEAR:
        return f"{where}：{m.note}。活页原文是：「{m.original}」"
    if m.status == SHORT:
        return f"{where}：{m.note}（整段很短的可以照抄整段）"
    tail = f"最接近的是第 {fmt_units(m.units)} 段：「{m.original[:150]}」。" if m.original else ""
    return f"{where}：活页里找不到这句话（{m.note}）。{tail}原文必须从「原文/活页.md」逐字复制，不能概括"


def _check_refs(ctx: Ctx, text: str, where: str, E: list) -> None:
    for m in LREF.finditer(text):
        w = ctx.wid.get(m.group(0))
        if w:
            ctx.used[w["编号"]] = w
        else:
            E.append(f"{where} 写了 {m.group(0)}，检索和导入的文献里没有这个编号")
    for m in PREF.finditer(text):
        p = ctx.pid.get(m.group(0))
        if p:
            ctx.used_p[p["编号"]] = p
        else:
            E.append(f"{where} 写了 {m.group(0)}，导入的同类项目里没有这个编号")
    for m in DOI_RE.finditer(text):
        d = norm_doi(m.group(0))
        if d in ctx.wdoi:
            ctx.used[ctx.wdoi[d]["编号"]] = ctx.wdoi[d]
        elif d not in ctx.ms_dois:
            E.append(f"{where} 里的 DOI {d} 不在检索结果里，活页里也没有。只能引用「检索结果.md」里的文献")
    for rx in (_EN_CITE, _ZH_CITE):
        for m in rx.finditer(text):
            name, year = m.group(1), int(m.group(2))
            if _CJK.search(name) and _NOT_NAME.search(name):
                continue
            fam = fold(name.split()[-1] if not _CJK.search(name) else name[:1])
            hits = [w for w in ctx.works if w.get("年份") == year and fam in families(w)]
            if hits:
                for w in hits:
                    ctx.used[w["编号"]] = w
                continue
            if fold(name) in ctx.ms_fold and str(year) in ctx.ms_fold:
                continue
            E.append(f"{where} 提到了「{m.group(0).strip()}」，这篇不在检索和导入的文献里，活页里也没出现。"
                     f"不能凭记忆写文献：先用 search 查到或从知网导入，在「文献」里写编号；查不到就删掉")


def _strip_ids(s: str) -> str:
    s = re.sub(r"\bE\d-\d+\b|\b[LPF]\d+\b", " ", s)
    s = ns_sheet._PROJECT_NO.sub(" ", s)
    s = DOI_RE.sub(" ", s)
    s = re.sub(r"(?:第\s*)?\d+\s*段", " ", s)
    s = re.sub(r"(?:图|表|参考文献|文献)\s*\d+", " ", s)
    s = re.sub(r"(?:研究内容|内容|目标|子课题|专题|任务|第)\s*[（(]?\d+[）)]?", " ", s)
    s = re.sub(r"\b(?:19|20)\d{2}\s*年?", " ", s)
    s = re.sub(r"(?:不超过|上限|限|以内|超过)\s*\d+\s*字|\d+\s*字(?:以内|上限)", " ", s)
    return s


def check_review(rv: dict | None, err: str, ctx: Ctx) -> Result:
    res = Result(fmt=ctx.fmt)
    if rv is None:
        res.filled = True
        res.errors.append(f"评审.json {err}")
        return res
    experts = rv.get("专家")
    if not isinstance(experts, list):
        res.filled = True
        res.errors.append("「专家」应该是列表 [ … ]")
        return res
    res.filled = any(isinstance(r, dict) and any(isinstance(o, dict) and _s(o.get("要点")) for o in _list(r.get("意见")))
                     for r in experts)
    if not res.filled:
        return res
    E, W = res.errors, res.warnings

    info = rv.get("活页信息") or {}
    res.info = info if isinstance(info, dict) else {}
    kind, rtype = _s(res.info.get("项目类别")), _s(res.info.get("研究类型"))
    if kind not in TYPES:
        E.append(f"活页信息的「项目类别」只能是 {' / '.join(TYPES)}" + (f"（现在是「{kind}」）" if kind else ""))
    if rtype not in RTYPES:
        E.append(f"活页信息的「研究类型」只能是 {' / '.join(RTYPES)}（以申请书数据表里选的为准）"
                 + (f"（现在是「{rtype}」）" if rtype else ""))
    if not _s(res.info.get("学科")):
        E.append("活页信息里没写「学科」（一级学科加具体方向，如「社会学·劳动社会学」），三位专家的方向要按它定")
    if not ctx.searched:
        E.append("还没做文献检索，也没导入知网文献。社科选题的已有研究主要在知网：请用户从知网导出文献后运行 import，"
                 "外文文献可以用 search 查。新意判断要有检索依据")
    elif not any(ni.get("类型") == "文献" for ni in ctx.imports):
        W.append("只用了 OpenAlex / Semantic Scholar 检索，没导入知网文献。这两个库收的中文期刊很少，"
                 "国内同行的工作多半没查到，新意对比的结论要说明这一点")

    if len(experts) != 3:
        E.append(f"「专家」有 {len(experts)} 位，按 references/review_criteria.md 写 3 位（{'、'.join(ROLES)}各一位）")
    roles = [_s(r.get("角色")) for r in experts if isinstance(r, dict)]
    if len(experts) == 3 and sorted(roles) != sorted(ROLES):
        E.append(f"三位专家的「角色」要是 {' / '.join(ROLES)} 各一位（现在是 {'、'.join(x or '空' for x in roles)}）")
    seen_e, seen_o = set(), set()
    for i, r in enumerate(experts, 1):
        if not isinstance(r, dict):
            E.append(f"「专家」第 {i} 项格式不对")
            continue
        eid = _s(r.get("编号")) or f"E{i}"
        if eid in seen_e:
            E.append(f"专家编号「{eid}」重复")
        seen_e.add(eid)
        ne = {"编号": eid, "角色": _s(r.get("角色")), "方向": _s(r.get("方向")), "总体评价": _s(r.get("总体评价")), "意见": []}
        res.experts.append(ne)
        who = f"专家 {eid}"
        if not ne["方向"] or re.fullmatch(r"(?:专家|评审)?\s*[A-Z\d]|(?:本学科)?小同行|(?:学科评审组)?大同行|方法专家", ne["方向"]):
            E.append(f"{who} 的「方向」要写具体的研究方向（如「劳动社会学、平台经济」），不要写「小同行」「专家 A」")
        if not ne["总体评价"]:
            E.append(f"{who} 没写「总体评价」：一句话说明活页研究什么，再说最主要的问题")
        else:
            m = _PRAISE.search(ne["总体评价"])
            if m:
                W.append(f"{who} 的总体评价里有「{m.group(0)}」这类夸奖。模拟评审是为了找问题，优点一句带过即可")
            m = _VERDICT_WORDS.search(ne["总体评价"])
            if m:
                E.append(f"{who} 的总体评价里有「{m.group(0)}」。不写立项建议、打分、等级和获批概率：模拟评审预测不了结果")
        ops = _list(r.get("意见"))
        if not ops:
            E.append(f"{who} 没有意见")
        for j, o in enumerate(ops, 1):
            if not isinstance(o, dict):
                E.append(f"{who} 的第 {j} 条意见格式不对")
                continue
            oid = _s(o.get("编号")) or f"{eid}-{j}"
            if oid in seen_o:
                E.append(f"意见编号「{oid}」重复")
            seen_o.add(oid)
            no = _check_opinion(ctx, o, oid, eid, E, W)
            ne["意见"].append(no)
            res.by_id[oid] = no
        nmust = sum(1 for o in ne["意见"] if o["严重程度"] == "必改")
        if nmust < 2:
            E.append(f"{who} 只有 {nmust} 条「必改」。每位专家至少找出 2 条会影响评分的主要缺点；"
                     f"找不到说明看得不够深，回到必查清单再过一遍")

    _check_checklist(rv, ctx, res, kind)
    _check_novelty(rv, ctx, res)
    _check_summary(rv, ctx, res)
    _check_duplicates(res)
    res.cited = sorted(ctx.used.values(), key=lambda w: int(w["编号"][1:]))
    res.projects = sorted(ctx.used_p.values(), key=lambda p: int(p["编号"][1:]))
    return res


def _check_opinion(ctx: Ctx, o: dict, oid: str, eid: str, E: list, W: list) -> dict:
    where = f"意见 {oid}"
    sev, part = _s(o.get("严重程度")), _s(o.get("涉及部分"))
    no = {"编号": oid, "专家": eid, "要点": _s(o.get("要点")), "说明": _s(o.get("说明")), "建议": _s(o.get("建议")),
          "严重程度": sev, "涉及部分": part, "原文": [], "文献": [], "同类项目": []}
    for k, tip in (("要点", "一句话写清是什么问题"), ("说明", "问题具体在哪、评审专家为什么会在意"),
                   ("建议", "改什么、补什么（不替申请人写段落）")):
        if not no[k]:
            E.append(f"{where} 没写「{k}」：{tip}")
    if sev not in SEVERITY:
        E.append(f"{where} 的「严重程度」只能是 {' / '.join(SEVERITY)}" + (f"（现在是「{sev}」）" if sev else ""))
    if part not in PARTS:
        E.append(f"{where} 的「涉及部分」只能是 {' / '.join(PARTS)}" + (f"（现在是「{part}」）" if part else ""))
    m = _REWRITE.search(no["建议"])
    if m:
        E.append(f"{where} 的「建议」里替申请人写了一段文字（「{m.group(1)[:30]}…」）。申请材料要由申请人本人撰写，"
                 f"本技能只指出问题和修改方向：写清要改什么、补什么，不给成段的替换文字")
    elif part == "课题名称":
        m = _RETITLE.search(no["建议"])
        if m:
            E.append(f"{where} 的「建议」替申请人拟了题目（「{m.group(1)[:30]}」）。只说题目该往哪个方向收窄、突出什么，"
                     f"不给现成的题目")
    for k in ("要点", "说明", "建议"):
        mv = _VERDICT_WORDS.search(no[k])
        if mv:
            E.append(f"{where} 的「{k}」里有「{mv.group(0)}」。不写立项建议、打分和获批概率")

    quotes = _list(o.get("原文"))
    if not quotes:
        E.append(f"{where} 没有「原文」：写段号和从活页逐字摘的话（说的是「活页没有写某件事」时，摘最相关的一句，并在说明里写 find 查过）")
    for k, q in enumerate(quotes, 1):
        w2 = f"{where} 原文 {k}"
        if not isinstance(q, dict):
            E.append(f"{w2} 格式不对，应为 {{\"段\": 12, \"原文\": \"…\"}}")
            continue
        n, quote = _para_no(q.get("段")), _s(q.get("原文"))
        if n is None or n not in ctx.by:
            E.append(f"{w2} 的段号「{_s(q.get('段'))}」不是活页的段号（共 {len(ctx.units)} 段）")
            continue
        if not quote:
            E.append(f"{w2} 没写「原文」：从活页第 {n} 段逐字复制")
            continue
        mq = _quote(ctx, quote, n)
        msg = _quote_err(w2, mq)
        if msg:
            E.append(msg)
            continue
        u = ctx.by[mq.units[0]]
        no["原文"].append({"段": u["段"], "部分": u.get("部分", ""), "章节": u.get("章节") or "", "页": u.get("页"), "原文": quote})
    if part in PARTS and part != "其他" and no["原文"]:
        got = {q["部分"] for q in no["原文"]}
        if part not in got and not (got & {"开头", "其他"}):
            W.append(f"{where} 的「涉及部分」写的是「{part}」，引用的原文在「{'、'.join(sorted(got))}」，确认写得对")

    for x in _list(o.get("文献")):
        t = _s(x).upper()
        if not t:
            continue
        if _PID.match(t):
            p = ctx.pid.get(t)
            if p is None:
                E.append(f"{where} 的「文献」写了「{t}」，导入的同类项目里没有这个编号")
                continue
            ctx.used_p[t] = p
            no["同类项目"].append(t)
            continue
        w = ctx.wid.get(t) if _LID.match(t) else ctx.wdoi.get(norm_doi(t))
        if w is None:
            E.append(f"{where} 的「文献」写了「{_s(x)}」，不在检索和导入结果里。只能写「检索结果.md」里的编号（L3、P2）或 DOI")
            continue
        ctx.used[w["编号"]] = w
        no["文献"].append(w["编号"])
    for k in ("要点", "说明", "建议"):
        _check_refs(ctx, no[k], f"{where} 的「{k}」", E)

    qnums = NumberIndex([("引文", " ".join(q["原文"] for q in no["原文"]))])
    for k in ("要点", "说明"):
        for s, pct in numbers_in(_strip_ids(no[k])):
            if qnums.find(s, pct)[0] or ctx.nums.find(s, pct)[0]:
                continue
            E.append(f"{where} 的「{k}」里的数字 {s}{'%' if pct else ''} 在活页、格式检查和检索结果里都找不到。不能编数字，"
                     f"从活页原文核对后再写")
    return no


def _check_checklist(rv: dict, ctx: Ctx, res: Result, kind: str) -> None:
    E, W = res.errors, res.warnings
    got = {}
    for i, it in enumerate(_list(rv.get("必查清单")), 1):
        if not isinstance(it, dict):
            E.append(f"「必查清单」第 {i} 项格式不对")
            continue
        got[_s(it.get("项目"))] = it
    for name in got:
        if name not in CHECKLIST:
            E.append(f"「必查清单」里的「{name}」不是清单项目。项目名照抄框架里的，不要改")
    must_fmt = {f["编号"] for f in ctx.fmt if f["级别"] == "必须改"}
    anon_must = {f["编号"] for f in ctx.fmt if f["级别"] == "必须改" and f["类别"] == "匿名"}
    form_must = must_fmt - anon_must
    for name in CHECKLIST:
        it = got.get(name)
        if not it:
            E.append(f"必查清单缺「{name}」")
            continue
        v, basis = _s(it.get("结论")), _s(it.get("依据"))
        ops = [_s(x).upper() if re.fullmatch(r"[fF]\d+", _s(x)) else _s(x) for x in _list(it.get("意见")) if _s(x)]
        where = f"必查清单「{name}」"
        if v not in VERDICT:
            E.append(f"{where} 的「结论」只能是 {' / '.join(VERDICT)}" + (f"（现在是「{v}」）" if v else ""))
            continue
        bad = [x for x in ops if x not in res.by_id and x not in ctx.fid]
        if bad:
            E.append(f"{where} 的「意见」里 {'、'.join(bad)} 不是意见编号，也不是格式检查的编号（F1…）")
        if v == "有问题" and not ops:
            E.append(f"{where} 结论是「有问题」，在「意见」里写对应的意见编号（或格式检查的 F 编号）")
        if v in ("未发现问题", "不适用") and len(basis) < 15:
            E.append(f"{where} 结论是「{v}」，要在「依据」里写清看了哪几段、为什么，不能只写「已核对」")
        if v == "不适用":
            if name != WEST_ITEM:
                E.append(f"{where} 每份活页都要判断，不能写不适用")
            elif kind == "西部":
                E.append(f"{where}：西部项目要立足西部实际，不能写不适用")
        if name == WEST_ITEM and kind and kind != "西部" and v != "不适用":
            W.append(f"{where}：申报的是{kind}项目，这一项一般写「不适用」")
        for item, need in ((ANON_ITEM, anon_must), (FORMAT_ITEM, form_must)):
            if name != item or not need:
                continue
            if v != "有问题":
                E.append(f"{where}：活页格式检查已经查出必须改的问题（{'、'.join(sorted(need, key=lambda x: int(x[1:])))}），"
                         f"结论应是「有问题」，并在「意见」里写这些编号")
            else:
                miss = need - set(ops)
                if miss:
                    W.append(f"{where} 的「意见」没包含格式检查的 {'、'.join(sorted(miss, key=lambda x: int(x[1:])))}，"
                             f"确认是不是漏了")
        _check_refs(ctx, basis, where, E)
        res.checklist.append({"项目": name, "结论": v, "意见": ops, "依据": basis})


def _check_novelty(rv: dict, ctx: Ctx, res: Result) -> None:
    E = res.errors
    nv = rv.get("新意对比") or {}
    if not isinstance(nv, dict):
        E.append("「新意对比」格式不对，应为 {\"同类项目\": [ … ], \"相近文献\": [ … ], \"总结\": \"…\"}")
        return
    prow, wrow = [], []
    for i, x in enumerate(_list(nv.get("同类项目")), 1):
        where = f"新意对比「同类项目」第 {i} 项"
        if not isinstance(x, dict):
            E.append(f"{where} 格式不对")
            continue
        t = _s(x.get("项目")).upper()
        p = ctx.pid.get(t)
        if p is None:
            E.append(f"{where} 的「项目」写了「{_s(x.get('项目'))}」，导入的同类项目里没有（写编号如 P3）")
            continue
        did, diff = _s(x.get("已立项项目关注什么")), _s(x.get("本课题的区别"))
        if not did or not diff:
            E.append(f"{where}（{t}）要写「已立项项目关注什么」和「本课题的区别」")
        for k, v in (("已立项项目关注什么", did), ("本课题的区别", diff)):
            _check_refs(ctx, v, f"{where} 的「{k}」", E)
        ctx.used_p[t] = p
        prow.append({"项目": t, "已立项项目关注什么": did, "本课题的区别": diff, "project": p})
    for i, x in enumerate(_list(nv.get("相近文献")), 1):
        where = f"新意对比「相近文献」第 {i} 项"
        if not isinstance(x, dict):
            E.append(f"{where} 格式不对")
            continue
        t = _s(x.get("文献"))
        w = ctx.wid.get(t.upper()) if _LID.match(t.upper()) else ctx.wdoi.get(norm_doi(t))
        if w is None:
            E.append(f"{where} 的「文献」写了「{t}」，不在检索和导入的文献里（写编号如 L3）")
            continue
        did, inc = _s(x.get("已有研究做到了什么")), _s(x.get("本课题的增量"))
        if not did or not inc:
            E.append(f"{where}（{w['编号']}）要写「已有研究做到了什么」和「本课题的增量」")
        for k, v in (("已有研究做到了什么", did), ("本课题的增量", inc)):
            _check_refs(ctx, v, f"{where} 的「{k}」", E)
        ctx.used[w["编号"]] = w
        wrow.append({"文献": w["编号"], "已有研究做到了什么": did, "本课题的增量": inc, "work": w})
    summary = _s(nv.get("总结"))
    if not summary:
        E.append("「新意对比」没写「总结」：相对已立项同类项目和近年研究，本课题的增量在哪、哪些「首次」「填补空白」的说法站不住")
    else:
        if ctx.projects and not prow and not re.search(r"未(?:发现|找到|检索到)(?:相近|相似|同类)", summary):
            E.append("导入了同类项目，「新意对比」却没有逐项对照。挑最接近的几项写进「同类项目」；"
                     "确实都不相近的，在「总结」里写「未发现相近的同类项目」并说明理由")
        if not ctx.projects and not re.search(r"同类项目", summary):
            E.append("没导入国家社科基金同类项目，「总结」里要如实写明「没有对照同类项目」，并提醒申请人自己到"
                     "国家社科基金项目数据库按关键词查近五年立项（选题依据要求说明相对同类项目的价值）")
        if not prow and not wrow and ctx.works and not re.search(r"未(?:发现|找到|检索到)", summary):
            E.append("「新意对比」没有列相近文献或同类项目。确实没有相近的，在「总结」里如实写「未发现相近研究」")
    _check_refs(ctx, summary, "新意对比的「总结」", E)
    res.novelty = {"同类项目": prow, "相近文献": wrow, "总结": summary}


def _check_summary(rv: dict, ctx: Ctx, res: Result) -> None:
    E, W = res.errors, res.warnings
    sm = rv.get("综合意见") or {}
    if not isinstance(sm, dict):
        E.append("「综合意见」格式不对")
        return
    body = _s(sm.get("正文"))
    if len(body) < 80:
        E.append("综合意见的「正文」太短：概括活页、三位专家的共同关切、提交前最该改的几处")
    m = _VERDICT_WORDS.search(body)
    if m:
        E.append(f"综合意见里有「{m.group(0)}」。不写立项建议、打分、等级和获批概率，模拟评审只帮申请人提前发现问题")
    _check_refs(ctx, body, "综合意见", E)
    cons = []
    for i, c in enumerate(_list(sm.get("共识问题")), 1):
        where = f"共识问题 {i}"
        if not isinstance(c, dict):
            E.append(f"{where} 格式不对")
            continue
        ids = [_s(x) for x in _list(c.get("涉及")) if _s(x)]
        bad = [x for x in ids if x not in res.by_id]
        if bad:
            E.append(f"{where} 的「涉及」里 {'、'.join(bad)} 不是意见编号")
        if len({res.by_id[x]["专家"] for x in ids if x in res.by_id}) < 2:
            E.append(f"{where} 的「涉及」要包含至少两位专家的意见编号；只有一位提到的不算共识")
        if not _s(c.get("标题")) or not _s(c.get("说明")):
            E.append(f"{where} 要写「标题」和「说明」")
        cons.append({"标题": _s(c.get("标题")), "说明": _s(c.get("说明")), "涉及": ids})
    first = [_s(x).upper() if re.fullmatch(r"[fF]\d+", _s(x)) else _s(x) for x in _list(sm.get("优先修改")) if _s(x)]
    bad = [x for x in first if x not in res.by_id and x not in ctx.fid]
    if bad:
        E.append(f"综合意见的「优先修改」里 {'、'.join(bad)} 不是意见编号，也不是格式检查的编号")
    if not first:
        E.append("综合意见没写「优先修改」：列出提交前最该先改的 3～5 条意见编号（格式检查里必须改的可写 F 编号）")
    must = [f["编号"] for f in ctx.fmt if f["级别"] == "必须改"]
    covered = set(first) | {x for c in res.checklist for x in c["意见"]}
    left = [x for x in must if x not in covered]
    if left:
        W.append(f"格式检查里必须改的 {'、'.join(left)} 没出现在必查清单或优先修改里，确认不是漏了")
    res.summary = {"正文": body, "共识问题": cons, "优先修改": [x for x in first if x in res.by_id or x in ctx.fid]}


def _bigrams(s: str) -> set:
    c = canon(s)
    return {c[i:i + 2] for i in range(len(c) - 1)}


def _check_duplicates(res: Result) -> None:
    grouped = [set(c["涉及"]) for c in res.summary.get("共识问题", [])]
    ops = list(res.by_id.values())
    for i, a in enumerate(ops):
        for b in ops[i + 1:]:
            if a["专家"] == b["专家"]:
                continue
            ba, bb = _bigrams(a["要点"]), _bigrams(b["要点"])
            if len(ba & bb) / max(1, min(len(ba), len(bb))) < 0.6:
                continue
            if any({a["编号"], b["编号"]} <= g for g in grouped):
                continue
            res.errors.append(f"{a['编号']} 和 {b['编号']} 是两位专家提的同一个问题（要点很像）。放进综合意见的同一条「共识问题」"
                              f"（涉及写这两个编号），或者删掉一条；如果其实是两个问题，把要点写得能区分开")
