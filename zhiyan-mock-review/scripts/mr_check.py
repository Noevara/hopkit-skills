"""核对审稿.json：原文逐字存在、数字有出处、文献来自检索结果、必查清单和一致性线索都有结论。"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path

from mr_search import DOI_RE, LREF, families, fold, norm_doi
from quote_check import EXACT, MISSING, MOVED, NEAR, SHORT, NumberIndex, Source, canon, fmt_units, numbers_in

SEVERITY = ("必改", "建议", "小问题")
WORK = ("改文字", "补分析", "补实验", "补数据或代码")
MS_TYPES = ("实验研究", "方法或算法", "数据资源", "临床或转化", "综述")
CHECKLIST = (
    "新意与定位",
    "核心论点是否经过作者自己的对照检验",
    "统计单位、重复与多重比较",
    "对照与消融是否完整",
    "比较是否公平（基线来源、分辨率、调参预算）",
    "数据、代码与补充材料能否获取",
    "表述是否超出证据",
    "图表核对",
)
VERDICT = ("有问题", "未发现问题", "不适用")
LEVEL = ("大修", "小修")
_CJK = re.compile(r"[㐀-鿿]")
_PRAISE = re.compile(r"\b(?:excellent|outstanding|impressive|remarkable|elegant|groundbreaking|tour de force|"
                     r"beautifully|exceptional(?:ly)?|landmark)\b|非常出色|十分出色|令人印象深刻|堪称|里程碑|开创性|极具价值", re.I)
_EN_CITE = re.compile(r"\b([A-Z][A-Za-z'\-]+(?:[ -][A-Z][A-Za-z'\-]+)?)\s+(?:et al\.?|and colleagues|and co-workers)"
                      r"(?:,|\s)*[(\[]?\s*((?:19|20)\d{2})\b")
_EN_CITE2 = re.compile(r"\b([A-Z][A-Za-z'\-]+)\s+(?:&|and)\s+[A-Z][A-Za-z'\-]+,?\s*[(\[]?\s*((?:19|20)\d{2})\b")
_ZH_CITE = re.compile(r"([㐀-鿿]{2,4})(?:等人?|团队|课题组)\s*[（(]?\s*((?:19|20)\d{2})\s*年?")
_LID = re.compile(r"^L\d+$")
_PAGE = re.compile(r"(?:Fig(?:ure)?s?\.?|图|Tables?|表)\s*(S?\d+)", re.I)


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
    # Windows PowerShell 5.1 重定向写出的是 UTF-16，Set-Content 写出的是系统 ANSI（中文系统为 GBK）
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


@dataclass
class Result:
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    filled: bool = False
    reviewers: list[dict] = field(default_factory=list)   # 规范化后的审稿人和意见
    by_id: dict = field(default_factory=dict)             # 意见编号 -> 规范化意见
    checklist: list[dict] = field(default_factory=list)
    clue_rows: list[dict] = field(default_factory=list)
    novelty: dict = field(default_factory=dict)
    editor: dict = field(default_factory=dict)
    info: dict = field(default_factory=dict)
    cited: list[dict] = field(default_factory=list)       # 用到的检索文献

    @property
    def ok(self) -> bool:
        return self.filled and not self.errors


class Ctx:
    def __init__(self, units, clues, search, figs, title, zh_review):
        self.units = units
        self.by = {u["段"]: u for u in units}
        self.src = Source([(u["段"], u["文本"]) for u in units], "段")
        self.clues = {c["编号"]: c for c in clues}
        self.works = [w for w in (search or {}).get("works", []) if not w.get("本稿")]
        self.wid = {w["编号"]: w for w in self.works}
        self.wdoi = {w["DOI"]: w for w in self.works if w.get("DOI")}
        self.searched = bool((search or {}).get("queries"))
        self.figs = set(figs or [])
        self.title = title
        self.zh_review = zh_review
        alltext = "\n".join(u["文本"] for u in units)
        self.ms_fold = fold(alltext)
        self.ms_dois = {norm_doi(m.group(0)) for m in DOI_RE.finditer(alltext)}
        self.fig_nums = set()
        for u in units:
            for m in _PAGE.finditer(u["文本"]):
                self.fig_nums.add(m.group(1).upper())
        extra = [(f"文献{w['编号']}", (w.get("题目") or "") + " " + (w.get("摘要") or "")) for w in self.works]
        self.nums = NumberIndex([(u["段"], u["文本"]) for u in units] + extra)
        self.used_works: dict[str, dict] = {}


def _quote(ctx: Ctx, quote: str, para):
    if para in ctx.by and canon(quote) and canon(quote) == canon(ctx.by[para]["文本"]):
        from quote_check import Match
        return Match(EXACT, [para], 1.0, ctx.by[para]["文本"])
    return ctx.src.locate(quote, para)


def _quote_err(where: str, m) -> str | None:
    if m.status == EXACT:
        return f"{where}：原文跨了第 {fmt_units(m.units)} 段，请只摘一段里的话" if len(m.units) > 1 else None
    if m.status == MOVED:
        return f"{where}：段号不对，{m.note}，请把段号改成 {fmt_units(m.units)}"
    if m.status == NEAR:
        return f"{where}：{m.note}。稿件原文是：「{m.original}」"
    if m.status == SHORT:
        return f"{where}：{m.note}（整段很短的可以照抄整段）"
    tail = f"最接近的是第 {fmt_units(m.units)} 段：「{m.original[:150]}」。" if m.original else ""
    return f"{where}：稿件里找不到这句话（{m.note}）。{tail}原文必须从「原文/稿件.md」逐字复制，不能概括或翻译"


def _blank_quotes(s: str) -> str:
    return re.sub(r"「[^」]*」|“[^”]*”|\"[^\"]*\"", lambda m: " " * len(m.group()), s)


def _check_refs(ctx: Ctx, text: str, where: str, errors: list, ids_ok: set) -> None:
    """正文里出现的 DOI、L 编号、「某某 et al. 2024」必须来自检索结果或稿件本身。"""
    for m in LREF.finditer(text):
        w = ctx.wid.get(m.group(0))
        if w:
            ctx.used_works[w["编号"]] = w
        else:
            errors.append(f"{where} 写了 {m.group(0)}，检索结果里没有这个编号（如果不是文献编号，换个写法，如 L2-norm）")
    for m in DOI_RE.finditer(text):
        d = norm_doi(m.group(0))
        if d in ctx.wdoi:
            ctx.used_works[ctx.wdoi[d]["编号"]] = ctx.wdoi[d]
        elif d not in ctx.ms_dois:
            errors.append(f"{where} 里的 DOI {d} 不在检索结果里，稿件里也没有。只能引用「检索结果.md」里的文献；"
                          f"想补充的方向可以先用 search 查，查到了再引用")
    for rx in (_EN_CITE, _EN_CITE2, _ZH_CITE):
        for m in rx.finditer(text):
            name, year = m.group(1), int(m.group(2))
            fam = fold(name.split()[-1] if not _CJK.search(name) else name[:1])
            hits = [w for w in ctx.works if w.get("年份") == year and fam in families(w)]
            if hits:
                for w in hits:
                    ctx.used_works[w["编号"]] = w
                continue
            if fold(name) in ctx.ms_fold and str(year) in ctx.ms_fold:
                continue
            errors.append(f"{where} 提到了「{m.group(0).strip()}」，这篇不在检索结果里，稿件里也没出现。"
                          f"不能凭记忆写文献：先用 search 查到它，在「文献」里写编号；查不到就删掉")


def check_review(rv: dict | None, err: str, ctx: Ctx) -> Result:
    res = Result()
    if rv is None:
        res.filled = True
        res.errors.append(f"审稿.json {err}")
        return res
    reviewers = rv.get("审稿人")
    if not isinstance(reviewers, list):
        res.filled = True
        res.errors.append("「审稿人」应该是列表 [ … ]")
        return res
    res.filled = any(isinstance(r, dict) and any(isinstance(o, dict) and _s(o.get("要点")) for o in _list(r.get("意见")))
                     for r in reviewers)
    if not res.filled:
        return res
    E, W = res.errors, res.warnings

    info = rv.get("稿件信息") or {}
    res.info = info if isinstance(info, dict) else {}
    mtype = _s(res.info.get("稿件类型"))
    if mtype not in MS_TYPES:
        E.append(f"稿件信息的「稿件类型」写的是「{mtype}」，只能是 {' / '.join(MS_TYPES)}" if mtype else
                 f"稿件信息里没写「稿件类型」（{' / '.join(MS_TYPES)}）")
    if not _s(res.info.get("学科")):
        E.append("稿件信息里没写「学科」（具体到二级方向，如「神经肿瘤 / 空间转录组」），审稿人的方向要按学科定")
    if not ctx.searched:
        E.append("还没做新意检索。先从摘要和核心结论里提 3～6 组关键词运行 search，新意判断要有检索依据")

    if len(reviewers) != 3:
        E.append(f"「审稿人」有 {len(reviewers)} 位，按 references/reviewer_panels.md 的组合写 3 位")
    seen_rid, seen_oid = set(), set()
    for i, r in enumerate(reviewers, 1):
        if not isinstance(r, dict):
            E.append(f"「审稿人」第 {i} 项格式不对")
            continue
        rid = _s(r.get("编号")) or f"R{i}"
        if rid in seen_rid:
            E.append(f"审稿人编号「{rid}」重复")
        seen_rid.add(rid)
        nr = {"编号": rid, "方向": _s(r.get("方向")), "关注": _s(r.get("关注")), "总体评价": _s(r.get("总体评价")),
              "意见": []}
        res.reviewers.append(nr)
        who = f"审稿人 {rid}"
        if not nr["方向"]:
            E.append(f"{who} 没写「方向」：按稿件学科写具体的专业方向，如「神经病理」「空间组学计算方法」")
        if not nr["总体评价"]:
            E.append(f"{who} 没写「总体评价」：两三句话概括稿件做了什么、最主要的问题是什么")
        elif _PRAISE.search(nr["总体评价"]):
            W.append(f"{who} 的总体评价里有「{_PRAISE.search(nr['总体评价']).group(0)}」这类夸奖。"
                     f"模拟审稿的用处是找问题，客套话对作者没有帮助，优点一句带过即可")
        ops = _list(r.get("意见"))
        if not ops:
            E.append(f"{who} 没有意见")
        for j, o in enumerate(ops, 1):
            if not isinstance(o, dict):
                E.append(f"{who} 的第 {j} 条意见格式不对")
                continue
            oid = _s(o.get("编号")) or f"{rid}-{j}"
            if oid in seen_oid:
                E.append(f"意见编号「{oid}」重复")
            seen_oid.add(oid)
            no = _check_opinion(ctx, o, oid, rid, E, W)
            nr["意见"].append(no)
            res.by_id[oid] = no
        nmust = sum(1 for o in nr["意见"] if o["严重程度"] == "必改")
        if nmust < 2:
            E.append(f"{who} 只有 {nmust} 条「必改」。每位审稿人至少找出 2 条必须改的问题；"
                     f"实在找不到，说明审得不够深，回到必查清单再逐项过一遍")

    _check_clues(rv, ctx, res)
    _check_checklist(rv, ctx, res)
    _check_novelty(rv, ctx, res)
    _check_editor(rv, ctx, res)
    _check_duplicates(res)
    res.cited = sorted(ctx.used_works.values(), key=lambda w: int(w["编号"][1:]))
    return res


def _check_opinion(ctx: Ctx, o: dict, oid: str, rid: str, E: list, W: list) -> dict:
    where = f"意见 {oid}"
    sev, work = _s(o.get("严重程度")), _s(o.get("工作类型"))
    no = {"编号": oid, "审稿人": rid, "要点": _s(o.get("要点")), "说明": _s(o.get("说明")), "建议": _s(o.get("建议")),
          "严重程度": sev, "工作类型": work, "图": _s(o.get("图")), "看图": [_s(x) for x in _list(o.get("看图")) if _s(x)],
          "线索": [_s(x).upper() for x in _list(o.get("线索")) if _s(x)], "文献": [], "原文": []}
    if not no["要点"]:
        E.append(f"{where} 没写「要点」：用一句中文写清是什么问题")
    elif ctx.zh_review is False and not _CJK.search(no["要点"]):
        W.append(f"{where} 的「要点」请用中文写（修改任务表给作者看），「说明」「建议」用审稿语言")
    if not no["说明"]:
        E.append(f"{where} 没写「说明」：问题具体在哪、为什么审稿人会在意")
    if not no["建议"]:
        E.append(f"{where} 没写「建议」：作者具体怎么改、补什么")
    if sev not in SEVERITY:
        E.append(f"{where} 的「严重程度」只能是 {' / '.join(SEVERITY)}" + (f"（现在是「{sev}」）" if sev else ""))
    if work not in WORK:
        E.append(f"{where} 的「工作类型」只能是 {' / '.join(WORK)}" + (f"（现在是「{work}」）" if work else ""))
    if ctx.zh_review is False:
        for k in ("说明", "建议"):
            plain = _blank_quotes(no[k])
            if _CJK.search(plain):
                W.append(f"{where} 的「{k}」里有中文；审稿语言是英文，审稿意见文件会原样输出")
                break

    for k, q in enumerate(_list(o.get("原文")), 1):
        w2 = f"{where} 原文 {k}"
        if not isinstance(q, dict):
            E.append(f"{w2} 格式不对，应为 {{\"段\": 12, \"原文\": \"…\"}}")
            continue
        n, quote = _para_no(q.get("段")), _s(q.get("原文"))
        if n is None or n not in ctx.by:
            E.append(f"{w2} 的段号「{_s(q.get('段'))}」不是稿件的段号（共 {len(ctx.units)} 段）")
            continue
        if not quote:
            E.append(f"{w2} 没写「原文」：从稿件第 {n} 段逐字复制")
            continue
        m = _quote(ctx, quote, n)
        msg = _quote_err(w2, m)
        if msg:
            E.append(msg)
            continue
        u = ctx.by[m.units[0]]
        no["原文"].append({"段": u["段"], "章节": u.get("章节") or "", "页": u.get("页"), "原文": quote})

    if no["图"]:
        miss = [x.upper() for x in _PAGE.findall(no["图"]) if x.upper() not in ctx.fig_nums]
        if miss:
            E.append(f"{where} 的「图」写了 {'、'.join(miss)}，稿件里没有这个图表编号")
    for f in no["看图"]:
        if f not in ctx.figs:
            E.append(f"{where} 的「看图」写了「{f}」，原文/图/ 里没有这个文件" +
                     (f"（有：{'、'.join(sorted(ctx.figs)[:8])}…）" if ctx.figs else "（这份稿件没有导出图片）"))
    if not _list(o.get("原文")) and not (no["图"] and no["看图"]):
        E.append(f"{where} 没有定位：写「原文」（段号 + 逐字摘录）；只能在图上看出来的问题，写「图」和「看图」（看的是哪张图片）")

    for c in no["线索"]:
        if c not in ctx.clues:
            E.append(f"{where} 的「线索」写了 {c}，一致性线索里没有这个编号")

    for x in _list(o.get("文献")):
        t = _s(x)
        if not t:
            continue
        w = ctx.wid.get(t.upper()) if _LID.match(t.upper()) else ctx.wdoi.get(norm_doi(t))
        if w is None:
            E.append(f"{where} 的「文献」写了「{t}」，不在检索结果里。只能写「检索结果.md」里的编号（L3）或 DOI")
            continue
        ctx.used_works[w["编号"]] = w
        no["文献"].append(w["编号"])
    for k in ("要点", "说明", "建议"):
        _check_refs(ctx, no[k], f"{where} 的「{k}」", E, set())

    quotes = " ".join(q["原文"] for q in no["原文"])
    qnums = NumberIndex([("引文", quotes)])
    for k in ("要点", "说明"):
        for s, pct in numbers_in(_strip_ids(no[k])):
            if qnums.find(s, pct)[0] or ctx.nums.find(s, pct)[0]:
                continue
            shown = s + ("%" if pct else "")
            if no["看图"]:
                W.append(f"{where} 的「{k}」里的数字 {shown} 在稿件文字里找不到，如果是从图上读的，请再看一眼图确认")
            else:
                E.append(f"{where} 的「{k}」里的数字 {shown} 在稿件和检索结果里都找不到。不能编数字：从稿件原文核对后再写；"
                         f"如果是从图上读出来的，在「看图」里写图片文件名")
    return no


def _strip_ids(s: str) -> str:
    s = re.sub(r"\b[RCL]\d+(?:-\d+)?\b", " ", s)
    s = DOI_RE.sub(" ", s)
    s = re.sub(r"(?:第\s*)?\d+\s*段", " ", s)
    return re.sub(r"(?:Fig(?:ure)?s?\.?|图|Tables?|表|Section|Eq\.?|Ref\.?|参考文献)\s*S?\d+[A-Za-z]?", " ", s, flags=re.I)


def _check_clues(rv: dict, ctx: Ctx, res: Result) -> None:
    E = res.errors
    used: dict[str, list[str]] = {}
    for o in res.by_id.values():
        for c in o["线索"]:
            used.setdefault(c, []).append(o["编号"])
    handled: dict[str, dict] = {}
    for i, h in enumerate(_list(rv.get("线索处理")), 1):
        if not isinstance(h, dict):
            E.append(f"「线索处理」第 {i} 项格式不对，应为 {{\"编号\": \"C3\", \"结论\": \"排除\", \"理由\": \"…\"}}")
            continue
        cid = _s(h.get("编号")).upper()
        if cid not in ctx.clues:
            E.append(f"「线索处理」里的 {cid or '（空）'} 不是一致性线索的编号")
            continue
        handled[cid] = h
    for cid, c in ctx.clues.items():
        h = handled.get(cid)
        verdict = _s(h.get("结论")) if h else ""
        reason = _s(h.get("理由")) if h else ""
        if cid in used:
            if verdict == "排除":
                E.append(f"线索 {cid} 在「线索处理」里写了排除，但意见 {'、'.join(used[cid])} 又引用了它，二选一")
                continue
            res.clue_rows.append({"编号": cid, "类型": c["类型"], "摘要": c["摘要"], "结论": "采纳", "去向": "、".join(used[cid]),
                                  "理由": reason})
            continue
        if not h:
            E.append(f"线索 {cid}（{c['类型']}）还没处理：核实原文后，是问题就写进某条意见并在「线索」里填 {cid}；"
                     f"不是问题就在「线索处理」里写「排除」和理由")
            continue
        if verdict == "采纳":
            E.append(f"线索 {cid} 写了采纳，但没有哪条意见的「线索」里有 {cid}")
            continue
        if verdict != "排除":
            E.append(f"线索 {cid} 的「结论」只能是「排除」（采纳的直接在意见的「线索」里写编号）")
            continue
        if len(reason) < 8:
            E.append(f"线索 {cid} 排除了但理由太短：写清核实了什么、为什么不是问题（如「223,113 是新生成数据，245,736 含公共数据，第 41 段已说明」）")
            continue
        res.clue_rows.append({"编号": cid, "类型": c["类型"], "摘要": c["摘要"], "结论": "排除", "去向": "", "理由": reason})


def _check_checklist(rv: dict, ctx: Ctx, res: Result) -> None:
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
        v = _s(it.get("结论"))
        ops = [_s(x) for x in _list(it.get("意见")) if _s(x)]
        basis = _s(it.get("依据"))
        looked = [_s(x) for x in _list(it.get("看图")) if _s(x)]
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
            E.append(f"{where} 结论是「{v}」，要在「依据」里写清核对了什么（看了哪几段、哪张表、作者怎么处理的），不能只写「已核对」")
        if name == "新意与定位" and v == "不适用":
            E.append(f"{where} 不能写不适用，新意每篇稿件都要判断")
        if name == "核心论点是否经过作者自己的对照检验" and v == "不适用" and _s(res.info.get("稿件类型")) != "综述":
            E.append(f"{where} 只有综述可以写不适用：拿作者自己的对照、消融和基线结果，检验核心论点是否真的成立")
        if name == "图表核对":
            for f in looked:
                if f not in ctx.figs:
                    E.append(f"{where} 的「看图」写了「{f}」，原文/图/ 里没有这个文件")
            if ctx.figs and v == "不适用":
                E.append(f"{where}：原文/图/ 里有 {len(ctx.figs)} 张图，要逐张看图核对，不能写不适用")
            if ctx.figs and not looked:
                E.append(f"{where}：在「看图」里列出看过的图片文件名（原文/图/ 里的全部图页都要看）")
            elif ctx.figs:
                # zoom 放大出来的「第31页_右上.png」不必单列，看过放大图也算看过原图页
                seen = set(looked) | {re.sub(r"_[^_]+(\.\w+)$", r"\1", f) for f in looked}
                rest = sorted(f for f in ctx.figs - seen if not re.search(r"页_[^_]+\.\w+$", f))
                if rest:
                    res.warnings.append(f"{where}：还有 {len(rest)} 张图没列进「看图」（{'、'.join(rest[:6])}"
                                        f"{'…' if len(rest) > 6 else ''}），确认都看过了")
        if it.get("段") not in (None, "") and _s(it.get("原文")):
            n = _para_no(it.get("段"))
            if n not in ctx.by:
                E.append(f"{where} 的段号 {it.get('段')} 不是稿件段号")
            else:
                msg = _quote_err(where, _quote(ctx, _s(it.get("原文")), n))
                if msg:
                    E.append(msg)
        _check_refs(ctx, basis, where, E, set())
        res.checklist.append({"项目": name, "结论": v, "意见": ops, "依据": basis, "看图": looked})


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
        did, inc = _s(x.get("已有工作做到了什么")), _s(x.get("本稿的增量"))
        if not did or not inc:
            E.append(f"{where}（{w['编号']}）要写「已有工作做到了什么」和「本稿的增量」")
        for k, v in (("已有工作做到了什么", did), ("本稿的增量", inc)):
            _check_refs(ctx, v, f"{where} 的「{k}」", E, set())
        ctx.used_works[w["编号"]] = w
        rows.append({"文献": w["编号"], "已有工作做到了什么": did, "本稿的增量": inc, "work": w})
    summary = _s(nv.get("总结"))
    if not summary:
        E.append("「新意对比」没写「总结」：本稿相对近 3 年工作的增量在哪、哪些定位说法站不住")
    elif not rows and not re.search(r"未检索到|没有检索到|未找到|no closely related|not find", summary, re.I):
        E.append("「新意对比」没有列相近工作。确实没检索到的，在「总结」里如实写「未检索到相近工作」，并建议作者自己再查")
    _check_refs(ctx, summary, "新意对比的「总结」", E, set())
    res.novelty = {"相近工作": rows, "总结": summary}


def _check_editor(rv: dict, ctx: Ctx, res: Result) -> None:
    E = res.errors
    ed = rv.get("编辑信") or {}
    if not isinstance(ed, dict):
        E.append("「编辑信」格式不对")
        return
    level, body = _s(ed.get("修改程度")), _s(ed.get("正文"))
    if level not in LEVEL:
        E.append(f"编辑信的「修改程度」只能是 {' / '.join(LEVEL)}（这是对修改工作量的判断，不是录用预测）")
    if len(body) < 80:
        E.append("编辑信的「正文」太短：概括稿件、三位审稿人的共同关切、重投前必须完成的工作")
    if re.search(r"录用(?:概率|可能性)|\d+\s*%\s*(?:的)?(?:概率|可能)|chance of acceptance|likely to be accepted|probability", body, re.I):
        E.append("编辑信里不要预测录用概率。模拟审稿只帮作者提前发现问题")
    _check_refs(ctx, body, "编辑信", E, set())
    cons = []
    for i, c in enumerate(_list(ed.get("共识问题")), 1):
        where = f"共识问题 {i}"
        if not isinstance(c, dict):
            E.append(f"{where} 格式不对")
            continue
        ids = [_s(x) for x in _list(c.get("涉及")) if _s(x)]
        bad = [x for x in ids if x not in res.by_id]
        if bad:
            E.append(f"{where} 的「涉及」里 {'、'.join(bad)} 不是意见编号")
        whos = {res.by_id[x]["审稿人"] for x in ids if x in res.by_id}
        if len(whos) < 2:
            E.append(f"{where} 的「涉及」要包含至少两位审稿人的意见编号；只有一位提到的不算共识")
        if not _s(c.get("标题")) or not _s(c.get("说明")):
            E.append(f"{where} 要写「标题」和「说明」")
        cons.append({"标题": _s(c.get("标题")), "说明": _s(c.get("说明")), "涉及": ids})
    res.editor = {"修改程度": level, "正文": body, "共识问题": cons}


def _bigrams(s: str) -> set:
    c = canon(s)
    return {c[i:i + 2] for i in range(len(c) - 1)}


def _check_duplicates(res: Result) -> None:
    grouped = [set(c["涉及"]) for c in res.editor.get("共识问题", [])]
    ops = list(res.by_id.values())
    for i, a in enumerate(ops):
        for b in ops[i + 1:]:
            if a["审稿人"] == b["审稿人"]:
                continue
            same_clue = set(a["线索"]) & set(b["线索"])
            ba, bb = _bigrams(a["要点"]), _bigrams(b["要点"])
            sim = len(ba & bb) / max(1, min(len(ba), len(bb)))
            if not same_clue and sim < 0.6:
                continue
            if any({a["编号"], b["编号"]} <= g for g in grouped):
                continue
            why = f"都引用了线索 {'、'.join(sorted(same_clue))}" if same_clue else "要点很像"
            res.errors.append(f"{a['编号']} 和 {b['编号']} 是两位审稿人提的同一个问题（{why}）。放进编辑信的同一条「共识问题」"
                              f"（涉及写这两个编号），或者删掉一条；如果其实是两个不同的问题，把要点写得能区分开")
