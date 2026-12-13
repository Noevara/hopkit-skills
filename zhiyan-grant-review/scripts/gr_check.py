"""核对函评.json：原文逐字存在、数字有出处、文献来自检索结果、必查清单都有结论、不替申请人写段落、不预测资助结果。"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path

from mr_search import DOI_RE, LREF, families, fold, norm_doi
from quote_check import EXACT, MOVED, NEAR, SHORT, Match, NumberIndex, Source, canon, fmt_units, numbers_in

TYPES = ("面上", "青年基金C类", "青年基金B类", "青年基金A类", "地区")
CLASSIFIED = ("面上", "青年基金C类")      # 按研究属性分类评审的类型
YOUTH = ("青年基金C类", "青年基金B类", "青年基金A类")
ATTRS = ("自由探索类", "目标导向类")
ROLES = ("小同行", "方法专家", "大同行")
SEVERITY = ("必改", "建议", "小问题")
PARTS = ("题目与摘要", "立项依据", "研究内容", "研究方案", "创新点", "研究基础", "其他")
CHECKLIST = (
    "科学问题是否凝练",
    "研究属性是否匹配",
    "创新性（对照检索结果）",
    "研究目标、内容与方案是否对应",
    "研究内容是否过多",
    "技术路线与难点是否可行",
    "研究基础是否支撑本项目",
    "立项依据的文献是否充分",
    "申请人的独立性与潜力",
)
VERDICT = ("有问题", "未发现问题", "不适用")

# 申请书章节标题 → 部分（先匹配的优先）
_PART_RULES = (
    ("参考文献", re.compile(r"参考文献|references", re.I)),
    ("题目与摘要", re.compile(r"摘\s*要|abstract", re.I)),
    ("立项依据", re.compile(r"立项依据")),
    ("研究基础", re.compile(r"研究基础|工作基础|工作条件|前期(?:工作|研究|结果)|承担.*项目|完成.*项目")),
    ("创新点", re.compile(r"特色与创新|创新之处|创新点")),
    ("研究方案", re.compile(r"研究方案|技术路线|可行性|研究计划|预期(?:研究)?(?:结果|成果)|实验设计")),
    ("研究内容", re.compile(r"研究内容|研究目标|科学问题|拟解决")),
    ("其他", re.compile(r"其他需要说明|附件|签字|承诺")),
)
CORE = {"立项依据": ("立项依据",), "研究内容": ("研究内容", "研究方案", "创新点"), "研究基础": ("研究基础",)}

_CJK = re.compile(r"[㐀-鿿]")
_PRAISE = re.compile(r"非常出色|十分出色|令人印象深刻|堪称|里程碑|开创性|极具价值|意义重大|非常重要|十分重要|水平很高|国际一流|"
                     r"\b(?:excellent|outstanding|impressive|remarkable|groundbreaking)\b", re.I)
_VERDICT_WORDS = re.compile(
    r"(?:建议|予以|优先|同意|不予|不建议)资助|资助(?:意见|建议)\s*[:：]|(?:获批|中标|资助|立项)(?:的)?(?:概率|可能性?|机会|几率)|命中率|"
    r"\d+\s*[%％]\s*(?:的)?(?:概率|可能|把握)|评审等级|综合评价\s*[:：]?\s*[ABCD优良中差](?![A-Za-z])|(?:评为|定为|给予?)\s*[ABCD]\s*(?:类|档|等|级)(?![A-Za-z])|"
    r"(?:能|可以|可能|有望|很难|难以)(?:获批|中标|拿到资助|获得资助)")
_REWRITE = re.compile(r"(?:改为|改成|改写为|改写成|写成|修改为|替换为|可写为|可以写|参考写法|示例写法)\s*[:：]?\s*[「“\"]([^」”\"]{50,})")
_EN_CITE = re.compile(r"\b([A-Z][A-Za-z'\-]+(?:[ -][A-Z][A-Za-z'\-]+)?)\s+(?:et al\.?|and colleagues)(?:,|\s)*[(\[]?\s*((?:19|20)\d{2})\b")
_ZH_CITE = re.compile(r"([㐀-鿿]{2,4})(?:等人?|团队|课题组)\s*[（(]?\s*((?:19|20)\d{2})\s*年?")
_LID = re.compile(r"^L\d+$")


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


def assign_parts(units: list[dict]) -> dict:
    """按章节标题给每段标「部分」；返回各部分的段数和字数。"""
    part = "开头"
    stat: dict[str, list[int]] = {}
    for u in units:
        if u["类别"] == "标题":
            for name, rx in _PART_RULES:
                if rx.search(u["文本"]):
                    part = name
                    break
        u["部分"] = part
        st = stat.setdefault(part, [0, 0])
        st[0] += 1
        if u["类别"] != "标题":
            st[1] += len(re.sub(r"\s", "", u["文本"]))
    return {k: {"段数": v[0], "字数": v[1]} for k, v in stat.items()}


def missing_core(parts: dict) -> list[str]:
    return [k for k, alts in CORE.items() if not any(a in parts for a in alts)]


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

    @property
    def ok(self) -> bool:
        return self.filled and not self.errors


class Ctx:
    def __init__(self, units, search, settings: dict):
        self.units = units
        self.by = {u["段"]: u for u in units}
        self.src = Source([(u["段"], u["文本"]) for u in units], "段")
        self.works = [w for w in (search or {}).get("works", []) if not w.get("本稿")]
        self.wid = {w["编号"]: w for w in self.works}
        self.wdoi = {w["DOI"]: w for w in self.works if w.get("DOI")}
        self.searched = bool((search or {}).get("queries"))
        self.settings = settings
        alltext = "\n".join(u["文本"] for u in units)
        self.ms_fold = fold(alltext)
        self.ms_dois = {norm_doi(m.group(0)) for m in DOI_RE.finditer(alltext)}
        extra = [(f"文献{w['编号']}", (w.get("题目") or "") + " " + (w.get("摘要") or "")) for w in self.works]
        extra.append(("设置", " ".join(_s(v) for v in settings.values() if isinstance(v, (str, int, float)))))
        self.nums = NumberIndex([(u["段"], u["文本"]) for u in units] + extra)
        self.used: dict[str, dict] = {}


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
        return f"{where}：{m.note}。申请书原文是：「{m.original}」"
    if m.status == SHORT:
        return f"{where}：{m.note}（整段很短的可以照抄整段）"
    tail = f"最接近的是第 {fmt_units(m.units)} 段：「{m.original[:150]}」。" if m.original else ""
    return f"{where}：申请书里找不到这句话（{m.note}）。{tail}原文必须从「原文/申请书.md」逐字复制，不能概括"


def _check_refs(ctx: Ctx, text: str, where: str, E: list) -> None:
    for m in LREF.finditer(text):
        w = ctx.wid.get(m.group(0))
        if w:
            ctx.used[w["编号"]] = w
        else:
            E.append(f"{where} 写了 {m.group(0)}，检索结果里没有这个编号")
    for m in DOI_RE.finditer(text):
        d = norm_doi(m.group(0))
        if d in ctx.wdoi:
            ctx.used[ctx.wdoi[d]["编号"]] = ctx.wdoi[d]
        elif d not in ctx.ms_dois:
            E.append(f"{where} 里的 DOI {d} 不在检索结果里，申请书里也没有。只能引用「检索结果.md」里的文献")
    for rx in (_EN_CITE, _ZH_CITE):
        for m in rx.finditer(text):
            name, year = m.group(1), int(m.group(2))
            fam = fold(name.split()[-1] if not _CJK.search(name) else name[:1])
            hits = [w for w in ctx.works if w.get("年份") == year and fam in families(w)]
            if hits:
                for w in hits:
                    ctx.used[w["编号"]] = w
                continue
            if fold(name) in ctx.ms_fold and str(year) in ctx.ms_fold:
                continue
            E.append(f"{where} 提到了「{m.group(0).strip()}」，这篇不在检索结果里，申请书里也没出现。"
                     f"不能凭记忆写文献：先用 search 查到它，在「文献」里写编号；查不到就删掉")


def _strip_ids(s: str) -> str:
    s = re.sub(r"\bE\d-\d+\b|\bL\d+\b", " ", s)
    s = DOI_RE.sub(" ", s)
    s = re.sub(r"(?:第\s*)?\d+\s*段", " ", s)
    s = re.sub(r"(?:图|表|Fig(?:ure)?\.?|Table|参考文献|文献)\s*S?\d+[A-Za-z]?", " ", s, flags=re.I)
    s = re.sub(r"(?:研究内容|内容|目标|子课题|任务|创新点|方案|第)\s*[（(]?\d+[）)]?", " ", s)
    s = re.sub(r"\b(?:19|20)\d{2}\s*年", " ", s)
    return s


def check_review(rv: dict | None, err: str, ctx: Ctx) -> Result:
    res = Result()
    if rv is None:
        res.filled = True
        res.errors.append(f"函评.json {err}")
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

    info = rv.get("申请书信息") or {}
    res.info = info if isinstance(info, dict) else {}
    kind, attr = _s(res.info.get("项目类型")), _s(res.info.get("研究属性"))
    if kind not in TYPES:
        E.append(f"申请书信息的「项目类型」只能是 {' / '.join(TYPES)}" + (f"（现在是「{kind}」）" if kind else ""))
    if kind in CLASSIFIED and attr not in ATTRS:
        E.append(f"{kind}按研究属性分类评审，「研究属性」要写 {' / '.join(ATTRS)}（以申请书里选的为准）")
    elif kind and kind not in CLASSIFIED and attr not in ATTRS + ("不适用", ""):
        E.append(f"「研究属性」只能是 {' / '.join(ATTRS)} 或「不适用」")
    if not _s(res.info.get("学科")):
        E.append("申请书信息里没写「学科」（具体到细分方向，如「肺癌免疫治疗耐药」），三位专家的方向要按它定")
    if not ctx.searched:
        E.append("还没做新意检索。先从立项依据和创新点里提 3～6 组英文关键词运行 search，创新性判断要有检索依据")

    if len(experts) != 3:
        E.append(f"「专家」有 {len(experts)} 位，按 references/review_criteria.md 写 3 位（小同行、方法专家、大同行各一位）")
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
        if not ne["方向"] or re.fullmatch(r"(?:专家|评审)?\s*[A-Z\d]|小同行|大同行|方法专家", ne["方向"]):
            E.append(f"{who} 的「方向」要写具体的研究方向（如「单细胞多组学计算方法」），不要写「小同行」「专家 A」")
        if not ne["总体评价"]:
            E.append(f"{who} 没写「总体评价」：一句话说明申请书做什么，再说最主要的问题")
        else:
            m = _PRAISE.search(ne["总体评价"])
            if m:
                W.append(f"{who} 的总体评价里有「{m.group(0)}」这类夸奖。模拟函评是为了找问题，优点一句带过即可")
            m = _VERDICT_WORDS.search(ne["总体评价"])
            if m:
                E.append(f"{who} 的总体评价里有「{m.group(0)}」。不写资助建议、等级和获批概率：模拟评审预测不了结果")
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
            E.append(f"{who} 只有 {nmust} 条「必改」。每位专家至少找出 2 条会被写进函评意见的主要缺点；"
                     f"找不到说明看得不够深，回到必查清单再过一遍")

    _check_checklist(rv, ctx, res, kind)
    _check_novelty(rv, ctx, res)
    _check_summary(rv, ctx, res)
    _check_duplicates(res)
    res.cited = sorted(ctx.used.values(), key=lambda w: int(w["编号"][1:]))
    return res


def _check_opinion(ctx: Ctx, o: dict, oid: str, eid: str, E: list, W: list) -> dict:
    where = f"意见 {oid}"
    sev, part = _s(o.get("严重程度")), _s(o.get("涉及部分"))
    no = {"编号": oid, "专家": eid, "要点": _s(o.get("要点")), "说明": _s(o.get("说明")), "建议": _s(o.get("建议")),
          "严重程度": sev, "涉及部分": part, "原文": [], "文献": []}
    for k, tip in (("要点", "一句话写清是什么问题"), ("说明", "问题具体在哪、函评专家为什么会在意"),
                   ("建议", "改什么、补什么（不替申请人写段落）")):
        if not no[k]:
            E.append(f"{where} 没写「{k}」：{tip}")
    if sev not in SEVERITY:
        E.append(f"{where} 的「严重程度」只能是 {' / '.join(SEVERITY)}" + (f"（现在是「{sev}」）" if sev else ""))
    if part not in PARTS:
        E.append(f"{where} 的「涉及部分」只能是 {' / '.join(PARTS)}" + (f"（现在是「{part}」）" if part else ""))
    m = _REWRITE.search(no["建议"])
    if m:
        E.append(f"{where} 的「建议」里替申请人写了一段文字（「{m.group(1)[:30]}…」）。基金委规定不得使用生成式人工智能"
                 f"直接生成的申请书内容，本技能只指出问题和修改方向：写清要改什么、补什么，不给成段的替换文字")
    for k in ("要点", "说明", "建议"):
        mv = _VERDICT_WORDS.search(no[k])
        if mv:
            E.append(f"{where} 的「{k}」里有「{mv.group(0)}」。不写资助建议和获批概率")

    quotes = _list(o.get("原文"))
    if not quotes:
        E.append(f"{where} 没有「原文」：写段号和从申请书逐字摘的话（说的是「申请书没有写某件事」时，摘最相关的一句，并在说明里写 find 查过）")
    for k, q in enumerate(quotes, 1):
        w2 = f"{where} 原文 {k}"
        if not isinstance(q, dict):
            E.append(f"{w2} 格式不对，应为 {{\"段\": 12, \"原文\": \"…\"}}")
            continue
        n, quote = _para_no(q.get("段")), _s(q.get("原文"))
        if n is None or n not in ctx.by:
            E.append(f"{w2} 的段号「{_s(q.get('段'))}」不是申请书的段号（共 {len(ctx.units)} 段）")
            continue
        if not quote:
            E.append(f"{w2} 没写「原文」：从申请书第 {n} 段逐字复制")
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
        t = _s(x)
        if not t:
            continue
        w = ctx.wid.get(t.upper()) if _LID.match(t.upper()) else ctx.wdoi.get(norm_doi(t))
        if w is None:
            E.append(f"{where} 的「文献」写了「{t}」，不在检索结果里。只能写「检索结果.md」里的编号（L3）或 DOI")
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
            E.append(f"{where} 的「{k}」里的数字 {s}{'%' if pct else ''} 在申请书和检索结果里都找不到。不能编数字，"
                     f"从申请书原文核对后再写")
    return no


def _check_checklist(rv: dict, ctx: Ctx, res: Result, kind: str) -> None:
    E = res.errors
    got = {}
    for i, it in enumerate(_list(rv.get("必查清单")), 1):
        if not isinstance(it, dict):
            E.append(f"「必查清单」第 {i} 项格式不对")
            continue
        got[_s(it.get("项目"))] = it
    for name in got:
        if name not in CHECKLIST:
            E.append(f"「必查清单」里的「{name}」不是清单项目。项目名照抄框架里的，不要改")
    for name in CHECKLIST:
        it = got.get(name)
        if not it:
            E.append(f"必查清单缺「{name}」")
            continue
        v, basis = _s(it.get("结论")), _s(it.get("依据"))
        ops = [_s(x) for x in _list(it.get("意见")) if _s(x)]
        where = f"必查清单「{name}」"
        if v not in VERDICT:
            E.append(f"{where} 的「结论」只能是 {' / '.join(VERDICT)}" + (f"（现在是「{v}」）" if v else ""))
            continue
        bad = [x for x in ops if x not in res.by_id]
        if bad:
            E.append(f"{where} 的「意见」里 {'、'.join(bad)} 不是意见编号")
        if v == "有问题" and not ops:
            E.append(f"{where} 结论是「有问题」，在「意见」里写对应的意见编号")
        if v in ("未发现问题", "不适用") and len(basis) < 15:
            E.append(f"{where} 结论是「{v}」，要在「依据」里写清看了哪几段、为什么，不能只写「已核对」")
        if v == "不适用":
            if name == "研究属性是否匹配" and kind in CLASSIFIED:
                E.append(f"{where}：{kind}按研究属性分类评审，不能写不适用")
            if name == "申请人的独立性与潜力" and kind in YOUTH:
                E.append(f"{where}：青年科学基金重点评价申请人本人，不能写不适用")
            if name not in ("研究属性是否匹配", "申请人的独立性与潜力"):
                E.append(f"{where} 每份申请书都要判断，不能写不适用")
        _check_refs(ctx, basis, where, E)
        res.checklist.append({"项目": name, "结论": v, "意见": ops, "依据": basis})


def _check_novelty(rv: dict, ctx: Ctx, res: Result) -> None:
    E = res.errors
    nv = rv.get("新意对比") or {}
    if not isinstance(nv, dict):
        E.append("「新意对比」格式不对，应为 {\"相近工作\": [ … ], \"总结\": \"…\"}")
        return
    rows = []
    for i, x in enumerate(_list(nv.get("相近工作")), 1):
        where = f"新意对比 第 {i} 项"
        if not isinstance(x, dict):
            E.append(f"{where} 格式不对")
            continue
        t = _s(x.get("文献"))
        w = ctx.wid.get(t.upper()) if _LID.match(t.upper()) else ctx.wdoi.get(norm_doi(t))
        if w is None:
            E.append(f"{where} 的「文献」写了「{t}」，不在检索结果里（写编号如 L3）")
            continue
        did, inc = _s(x.get("已有工作做到了什么")), _s(x.get("本申请的增量"))
        if not did or not inc:
            E.append(f"{where}（{w['编号']}）要写「已有工作做到了什么」和「本申请的增量」")
        for k, v in (("已有工作做到了什么", did), ("本申请的增量", inc)):
            _check_refs(ctx, v, f"{where} 的「{k}」", E)
        ctx.used[w["编号"]] = w
        rows.append({"文献": w["编号"], "已有工作做到了什么": did, "本申请的增量": inc, "work": w})
    summary = _s(nv.get("总结"))
    if not summary:
        E.append("「新意对比」没写「总结」：相对近 5 年工作的增量在哪、哪些「首次」「国际领先」的说法站不住")
    elif not rows and not re.search(r"未检索到|没有检索到|未找到", summary):
        E.append("「新意对比」没有列相近工作。确实没检索到的，在「总结」里如实写「未检索到相近工作」，并建议申请人自己再查")
    _check_refs(ctx, summary, "新意对比的「总结」", E)
    res.novelty = {"相近工作": rows, "总结": summary}


def _check_summary(rv: dict, ctx: Ctx, res: Result) -> None:
    E = res.errors
    sm = rv.get("综合意见") or {}
    if not isinstance(sm, dict):
        E.append("「综合意见」格式不对")
        return
    body = _s(sm.get("正文"))
    if len(body) < 80:
        E.append("综合意见的「正文」太短：概括申请书、三位专家的共同关切、提交前最该改的几处")
    m = _VERDICT_WORDS.search(body)
    if m:
        E.append(f"综合意见里有「{m.group(0)}」。不写资助建议、等级和获批概率，模拟函评只帮申请人提前发现问题")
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
    first = [_s(x) for x in _list(sm.get("优先修改")) if _s(x)]
    bad = [x for x in first if x not in res.by_id]
    if bad:
        E.append(f"综合意见的「优先修改」里 {'、'.join(bad)} 不是意见编号")
    if not first:
        E.append("综合意见没写「优先修改」：列出提交前最该先改的 3～5 条意见编号")
    res.summary = {"正文": body, "共识问题": cons, "优先修改": [x for x in first if x in res.by_id]}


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
