"""核对选刊.json：期刊都有画像，范围原文和稿件原文逐字存在，相近论文属于该刊，数字有出处，
不写没有数据支持的影响因子、分区和录用率，推荐审稿人来自检索到的论文作者。"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path

from mr_search import DOI_RE, LREF, fold
from quote_check import EXACT, MOVED, NEAR, SHORT, Match, NumberIndex, Source, canon, fmt_units, numbers_in

TIERS = ("冲刺", "匹配", "保底")
MS_TYPES = ("研究论文", "综述", "快报或短文", "方法、数据或资源")
USER_FIELDS = ("影响因子", "JCR分区", "中科院分区")
_JID = re.compile(r"^J\d+$")
_LID = re.compile(r"^L\d+$")
_CJK = re.compile(r"[㐀-鿿]")
_METRIC_I = re.compile(r"影响因子|impact\s*factor|cite\s*score|中科院|分区|(?<![统同唯单])[一二三四1-4]\s*区(?![间域别块分])|顶刊|top\s*期刊",
                       re.I)
_METRIC_C = re.compile(r"\b(?:J?IF|JCR|SJR|SNIP|Q[1-4])\b")
_BANNED = re.compile(r"录用率|接收率|录取率|中稿率|命中率|录用(?:概率|可能性|几率)|保证录用|包录用|稳过|必中|"
                     r"acceptance\s+rate|chance\s+of\s+acceptance|likely\s+to\s+be\s+accepted|guaranteed?\s+acceptance", re.I)
_CLAIM = re.compile(r"for the first time|\bfirst (?:study|report|demonstration|time|to)\b|\bnovel\b|unprecedented|"
                    r"breakthrough|state-of-the-art|首次|开创性|突破性|国际领先|国内领先|填补.{0,4}空白", re.I)
_HEAD_END = re.compile(r"^\s*(?:\d+\.?\s*)?(?:abstract|summary|introduction|background|keywords?|摘\s*要|引\s*言|前\s*言|关键词)", re.I)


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


def has_user_metrics(e: dict) -> bool:
    return any(_s((e.get("用户") or {}).get(k)) for k in USER_FIELDS)


def _name_key(s: str) -> str:
    return re.sub(r"[^a-z㐀-鿿]", "", fold(s))


def _name_variants(author: str) -> set[str]:
    parts = [p for p in re.split(r"[\s,]+", fold(author)) if p]
    out = {_name_key(author)}
    if len(parts) >= 2:
        out.add(_name_key(" ".join(reversed(parts))))
        out.add(_name_key(" ".join([parts[-1]] + parts[:-1])))
    return out


@dataclass
class Result:
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    filled: bool = False
    summary: dict = field(default_factory=dict)
    recs: list[dict] = field(default_factory=list)
    rejects: list[dict] = field(default_factory=list)
    plan: dict = field(default_factory=dict)
    reviewers: list[dict] = field(default_factory=list)
    cover: dict = field(default_factory=dict)
    cited: list[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return self.filled and not self.errors


class Ctx:
    def __init__(self, units, title, settings, journals: dict, works: list[dict], scopes: dict[str, str]):
        self.units = units
        self.by = {u["段"]: u for u in units}
        self.src = Source([(u["段"], u["文本"]) for u in units], "段")
        self.title = title
        self.settings = settings
        self.J = journals
        self.works = {w["编号"]: w for w in works if w.get("编号") and not w.get("本稿")}
        self.ms_fold = fold("\n".join(u["文本"] for u in units))
        self.ms_nums = NumberIndex([(u["段"], u["文本"]) for u in units])
        self.scope: dict[str, Source] = {}
        for j, text in scopes.items():
            paras = [p.strip() for p in (text or "").split("\n") if p.strip()]
            if paras:
                self.scope[j] = Source(list(enumerate(paras, 1)), "段")
        self.jnums = {j: NumberIndex([("期刊", _blob(e))]) for j, e in journals.items()}
        self.all_jnums = NumberIndex([("期刊", _blob(e)) for e in journals.values()])
        self.cons_nums = NumberIndex([("约束", json.dumps(settings.get("约束") or {}, ensure_ascii=False))])
        end = next((i for i, u in enumerate(units[:15]) if _HEAD_END.match(u["文本"])), min(10, len(units)))
        self.author_block = _name_key(" ".join(u["文本"] for u in units[:max(end, 1)]))
        self.used: dict[str, dict] = {}

    def profiled(self) -> list[str]:
        return [j for j, e in self.J.items() if e.get("画像")]

    def works_of(self, j: str) -> set[str]:
        sid = self.J[j].get("期刊ID")
        return {k for k, w in self.works.items() if sid and w.get("期刊ID") == sid}


def _blob(e: dict) -> str:
    return json.dumps({k: e.get(k) for k in ("画像", "统计", "用户")}, ensure_ascii=False)


def _strip_ids(s: str) -> str:
    s = re.sub(r"\b[JL]\d+\b", " ", s)
    s = DOI_RE.sub(" ", s)
    s = re.sub(r"\b\d{4}-\d{3}[\dXx]\b", " ", s)
    s = re.sub(r"(?:第\s*)?\d+\s*段", " ", s)
    return re.sub(r"(?:Fig(?:ure)?s?\.?|图|Tables?|表|Section|Eq\.?|Ref\.?|参考文献)\s*S?\d+[A-Za-z]?", " ", s, flags=re.I)


def _bad_numbers(text: str, idxs: list) -> list[str]:
    bad = []
    for s, pct in numbers_in(_strip_ids(text)):
        if not any(ix.find(s, pct)[0] for ix in idxs):
            bad.append(s + ("%" if pct else ""))
    return bad


def _quote(ctx: Ctx, quote: str, para) -> Match:
    if para in ctx.by and canon(quote) and canon(quote) == canon(ctx.by[para]["文本"]):
        return Match(EXACT, [para], 1.0, ctx.by[para]["文本"])
    return ctx.src.locate(quote, para)


def _quote_err(where: str, m: Match) -> str | None:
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


def _ms_quotes(ctx: Ctx, items, where: str, E: list) -> list[dict]:
    out = []
    for k, q in enumerate(_list(items), 1):
        w2 = f"{where} 第 {k} 条"
        if not isinstance(q, dict):
            E.append(f"{w2} 格式不对，应为 {{\"段\": 12, \"原文\": \"…\"}}")
            continue
        n, quote = _para_no(q.get("段")), _s(q.get("原文"))
        if not n and not quote:
            continue
        if n is None or n not in ctx.by:
            E.append(f"{w2} 的段号「{_s(q.get('段'))}」不是稿件的段号（共 {len(ctx.units)} 段）")
            continue
        if not quote:
            E.append(f"{w2} 没写「原文」：从稿件第 {n} 段逐字复制")
            continue
        msg = _quote_err(w2, _quote(ctx, quote, n))
        if msg:
            E.append(msg)
            continue
        u = ctx.by[n]
        out.append({"段": n, "章节": u.get("章节") or "", "页": u.get("页"), "原文": quote})
    return out


def _lids_in(ctx: Ctx, text: str, where: str, E: list) -> list[str]:
    got = []
    for m in LREF.finditer(text):
        lid = m.group(0)
        if lid in ctx.works:
            ctx.used[lid] = ctx.works[lid]
            got.append(lid)
        else:
            E.append(f"{where} 写了 {lid}，检索结果里没有这个编号")
    return got


def _words(ctx: Ctx, text: str, where: str, j: str | None, E: list) -> None:
    """不写录用率；没有用户提供的指标时不写影响因子和分区。"""
    m = _BANNED.search(text)
    if m:
        E.append(f"{where} 写了「{m.group(0)}」。没有任何可靠数据能算出录用率或录用概率，删掉；"
                 f"要表达把握大小，用分层（冲刺 / 匹配 / 保底）和对口程度来说")
    m = _METRIC_I.search(text) or _METRIC_C.search(text)
    if m and not (j and has_user_metrics(ctx.J.get(j) or {})):
        E.append(f"{where} 写了「{m.group(0)}」。程序没有影响因子和分区数据，"
                 + ("这本期刊用户也没有提供，" if j else "")
                 + "不能凭记忆写。报告的数据说明里已经告诉用户去哪里查；用户提供了数值的，用 import 导入后才能写")


def check_plan(plan: dict | None, err: str, ctx: Ctx) -> Result:
    res = Result()
    if plan is None:
        res.filled = True
        res.errors.append(f"选刊.json {err}")
        return res
    recs = plan.get("推荐")
    if not isinstance(recs, list):
        res.filled = True
        res.errors.append("「推荐」应该是列表 [ … ]")
        return res
    info = plan.get("稿件概况") if isinstance(plan.get("稿件概况"), dict) else {}
    res.filled = bool(_s(info.get("研究问题"))) or any(isinstance(r, dict) and _s(r.get("期刊")) for r in recs)
    if not res.filled:
        return res
    E, W = res.errors, res.warnings
    _check_summary(ctx, info, res)
    profiled = ctx.profiled()
    if not profiled:
        E.append("还没有期刊画像。先运行 profile，再按画像写推荐")
    seen: dict[str, str] = {}
    for i, r in enumerate(recs, 1):
        if not isinstance(r, dict):
            E.append(f"「推荐」第 {i} 项格式不对")
            continue
        nr = _check_rec(ctx, r, i, seen, res)
        if nr:
            res.recs.append(nr)
    for i, r in enumerate(_list(plan.get("不推荐")), 1):
        where = f"「不推荐」第 {i} 项"
        if not isinstance(r, dict):
            E.append(f"{where} 格式不对，应为 {{\"期刊\": \"J5\", \"理由\": \"…\"}}")
            continue
        j = _s(r.get("期刊")).upper()
        reason = _s(r.get("理由"))
        if not j and not reason:
            continue
        if j not in ctx.J:
            E.append(f"{where} 的「期刊」写的是「{_s(r.get('期刊'))}」，要写候选期刊编号（如 J5）")
            continue
        if j in seen:
            E.append(f"{j} 同时出现在{seen[j]}和「不推荐」里，二选一")
            continue
        seen[j] = "「不推荐」"
        if len(reason) < 8:
            E.append(f"{where}（{j}）的「理由」太短：写清为什么不合适（方向不对口、以综述为主、费用超预算、风险提示……）")
        _words(ctx, reason, f"{where}（{j}）的「理由」", j, E)
        _lids_in(ctx, reason, f"{where}（{j}）的「理由」", E)
        bad = _bad_numbers(reason, [ctx.jnums[j], ctx.ms_nums, ctx.cons_nums])
        if bad:
            E.append(f"{where}（{j}）的「理由」里的数字 {'、'.join(bad)} 在期刊画像、稿件和投稿要求里都找不到，不能编数字")
        res.rejects.append({"期刊": j, "名称": ctx.J[j].get("期刊", ""), "理由": reason})
    miss = [j for j in profiled if j not in seen]
    if miss:
        E.append(f"做过画像的 {'、'.join(miss)} 没有结论：每本都要放进「推荐」或「不推荐」（不推荐写一句理由）")
    n = len(res.recs)
    if n and not 3 <= n <= 8:
        E.append(f"「推荐」有 {n} 本，写 3～8 本" + ("；画像不够的话，先 profile 更多候选期刊" if n < 3 else ""))
    tiers = [r["分层"] for r in res.recs]
    for t in ("匹配", "保底"):
        if res.recs and t not in tiers:
            E.append(f"「推荐」里没有「{t}」。至少要有一本匹配档和一本保底，用户才有退路")
    _check_plan_order(ctx, plan.get("投稿计划"), res)
    _check_reviewers(ctx, plan.get("推荐审稿人"), res)
    _check_cover(ctx, plan.get("Cover letter"), res)
    res.cited = sorted(ctx.used, key=lambda x: int(x[1:]))
    return res


def _check_summary(ctx: Ctx, info: dict, res: Result) -> None:
    E = res.errors
    s = {k: _s(info.get(k)) for k in ("题目", "研究问题", "主要贡献", "稿件类型", "学科")}
    s["题目"] = s["题目"] or ctx.title
    if not s["研究问题"]:
        E.append("稿件概况没写「研究问题」：一两句话说清稿件要解决什么问题")
    if not s["主要贡献"]:
        E.append("稿件概况没写「主要贡献」：方法、数据、发现各是什么，选刊就看这几点和期刊对不对口")
    if s["稿件类型"] not in MS_TYPES:
        E.append(f"稿件概况的「稿件类型」只能是 {' / '.join(MS_TYPES)}" + (f"（现在是「{s['稿件类型']}」）" if s["稿件类型"] else ""))
    if not s["学科"]:
        E.append("稿件概况没写「学科」：具体到二级方向，如「材料化学 / 钙钛矿太阳能电池」")
    s["证据"] = _ms_quotes(ctx, info.get("证据"), "稿件概况的「证据」", E)
    if not s["证据"]:
        E.append("稿件概况的「证据」至少摘 1 段稿件原文（摘要或结论里最能说明贡献的一句），写段号和逐字原文")
    for k in ("研究问题", "主要贡献"):
        bad = _bad_numbers(s[k], [ctx.ms_nums])
        if bad:
            E.append(f"稿件概况的「{k}」里的数字 {'、'.join(bad)} 在稿件里找不到")
        _words(ctx, s[k], f"稿件概况的「{k}」", None, E)
    res.summary = s


def _check_rec(ctx: Ctx, r: dict, i: int, seen: dict, res: Result) -> dict | None:
    E, W = res.errors, res.warnings
    raw = _s(r.get("期刊"))
    j = raw.upper()
    where = f"「推荐」第 {i} 项"
    if not _JID.match(j) or j not in ctx.J:
        guess = [k for k, e in ctx.J.items() if raw and fold(raw) == fold(e.get("期刊", ""))]
        E.append(f"{where} 的「期刊」写的是「{raw}」，要写候选期刊编号" + (f"（{guess[0]}）" if guess else "（见候选期刊.md）"))
        return None
    e = ctx.J[j]
    where = f"推荐 {j}（{e.get('期刊', '')}）"
    if j in seen:
        E.append(f"{j} 在{seen[j]}里已经出现过，每本期刊只写一次")
        return None
    seen[j] = "「推荐」"
    p = e.get("画像")
    if not p:
        E.append(f"{where} 还没有画像。先运行 profile {j}，看过画像再决定推不推荐")
        return None
    manual = bool(p.get("手动"))
    nr = {"期刊": j, "名称": e.get("期刊", ""), "分层": _s(r.get("分层")), "对口理由": _s(r.get("对口理由")),
          "范围原文": [], "相近论文": [], "档次对比": _s(r.get("档次对比")), "稿件证据": [],
          "风险与注意": _s(r.get("风险与注意")), "文章类型": _s(r.get("文章类型")), "要改的地方": _s(r.get("要改的地方")),
          "风险": list(p.get("风险") or [])}
    if nr["分层"] not in TIERS:
        E.append(f"{where} 的「分层」只能是 {' / '.join(TIERS)}" + (f"（现在是「{nr['分层']}」）" if nr["分层"] else ""))
    if len(nr["对口理由"]) < 20:
        E.append(f"{where} 的「对口理由」太短：稿件的哪一点对上了期刊范围里的哪一点，刊内近期发过什么类似的工作")

    src = ctx.scope.get(j)
    quotes = [_s(x) for x in _list(r.get("范围原文")) if _s(x)]
    if src is None:
        E.append(f"{where} 还没有 Aims & Scope 原文（范围原文/{j}.txt）。用 scope 补上，"
                 f"对口判断要以期刊自己写的范围为准")
    elif not quotes:
        E.append(f"{where} 的「范围原文」至少摘 1 句：从「范围原文/{j}.txt」逐字复制和稿件对口的那句")
    else:
        for k, q in enumerate(quotes, 1):
            m = src.locate(q)
            w2 = f"{where} 的范围原文 {k}"
            if m.status in (EXACT, MOVED):
                nr["范围原文"].append(q)
            elif m.status == NEAR:
                E.append(f"{w2}：{m.note}。官网原文是：「{m.original}」")
            elif m.status == SHORT:
                E.append(f"{w2}：{m.note}")
            else:
                E.append(f"{w2}：Aims & Scope 原文里找不到这句话（{m.note}）。从「范围原文/{j}.txt」逐字复制，不能概括或翻译")

    own = ctx.works_of(j)
    for x in _list(r.get("相近论文")):
        t = _s(x).upper()
        if not t:
            continue
        if not _LID.match(t) or t not in ctx.works:
            E.append(f"{where} 的「相近论文」写了「{_s(x)}」，检索结果里没有这个编号（写 L 编号，见期刊画像.md）")
        elif t not in own:
            w = ctx.works[t]
            E.append(f"{where} 的「相近论文」{t} 发表在「{w.get('来源', '')}」，不是这本期刊。只能写这本期刊自己发表的论文")
        else:
            ctx.used[t] = ctx.works[t]
            nr["相近论文"].append(t)
    have = len(p.get("相近论文") or [])
    if not manual:
        if have >= 2 and len(nr["相近论文"]) < 2:
            E.append(f"{where} 的「相近论文」至少写 2 篇这本期刊近几年发表的、和稿件最接近的论文（期刊画像.md 里列了 {have} 篇）")
        elif have < 2:
            W.append(f"{where}：这本期刊近几年只检索到 {have} 篇相近论文，对口程度存疑，请在「风险与注意」里说明")
    if len(nr["档次对比"]) < 30:
        E.append(f"{where} 的「档次对比」太短：拿稿件和刊内相近论文比数据规模、方法深度、验证程度，说清稿件在这本刊里大概处在什么位置")
    elif not manual and own and not (set(LREF.findall(nr["档次对比"])) & own):
        E.append(f"{where} 的「档次对比」要点名比较的是哪几篇刊内论文（写 L 编号）")
    nr["稿件证据"] = _ms_quotes(ctx, r.get("稿件证据"), f"{where} 的稿件证据", E)
    if not nr["稿件证据"]:
        E.append(f"{where} 的「稿件证据」至少摘 1 段稿件原文，说明对口的是稿件里的哪部分")
    if nr["风险"] and len(nr["风险与注意"]) < 10:
        E.append(f"{where} 有程序提示的风险（{'；'.join(nr['风险'])}），要在「风险与注意」里逐条说明怎么看、用户要核实什么")
    if not nr["文章类型"]:
        E.append(f"{where} 没写「文章类型」：投这本刊用哪个栏目（如 Article、Letter、Research Paper），以期刊作者指南为准")
    if not nr["要改的地方"]:
        W.append(f"{where} 没写「要改的地方」：按这本期刊的定位，稿件的题目、摘要侧重或篇幅要怎么调")
    excl = [x for x in ((ctx.settings.get("约束") or {}).get("排除出版社") or []) if x.strip()]
    pub = (p.get("出版社") or "").lower()
    for x in excl:
        if x.strip().lower() in pub:
            E.append(f"{where} 的出版社是 {p.get('出版社')}，在用户要排除的名单里，不能推荐")
    quotes_text = " ".join(q["原文"] for q in nr["稿件证据"])
    idxs = [NumberIndex([("引文", quotes_text)]), ctx.ms_nums, ctx.jnums[j], ctx.cons_nums]
    idxs += [NumberIndex([(lid, (w.get("题目") or "") + " " + (w.get("摘要") or ""))]) for lid, w in ctx.works.items()
             if lid in nr["相近论文"]]
    for k in ("对口理由", "档次对比", "风险与注意", "要改的地方", "文章类型"):
        v = nr[k]
        if not v:
            continue
        _words(ctx, v, f"{where} 的「{k}」", j, E)
        _lids_in(ctx, v, f"{where} 的「{k}」", E)
        bad = _bad_numbers(v, idxs)
        if bad:
            E.append(f"{where} 的「{k}」里的数字 {'、'.join(bad)} 在稿件、期刊画像、所引论文和投稿要求里都找不到。不能编数字；"
                     f"比较用的数字从画像和论文摘要里照抄")
    for q in nr["范围原文"]:
        _words(ctx, q, f"{where} 的范围原文", j, [])  # 官网原文里出现 impact 之类的词不算
    return nr


def _check_plan_order(ctx: Ctx, plan, res: Result) -> None:
    E, W = res.errors, res.warnings
    plan = plan if isinstance(plan, dict) else {}
    order = [_s(x).upper() for x in _list(plan.get("顺序")) if _s(x)]
    note = _s(plan.get("说明"))
    rec_ids = {r["期刊"]: r for r in res.recs}
    bad = [x for x in order if x not in rec_ids]
    if bad:
        E.append(f"投稿计划的「顺序」里 {'、'.join(bad)} 不在「推荐」里")
    if len(set(order)) != len(order):
        E.append("投稿计划的「顺序」里有重复的期刊")
    if len(order) < 2:
        E.append("投稿计划的「顺序」至少排 2 本（写 J 编号），第一本被拒后转投哪本要提前想好")
    if len(note) < 20:
        E.append("投稿计划没写「说明」：为什么这样排，转投时要改什么，和截止时间怎么配合")
    rank = {"冲刺": 0, "匹配": 1, "保底": 2}
    tiers = [rank.get(rec_ids[x]["分层"], 1) for x in order if x in rec_ids]
    if any(a > b for a, b in zip(tiers, tiers[1:])):
        W.append("投稿顺序里有保底排在匹配或冲刺前面的情况，确认这是有意安排（比如赶时间），并在说明里写清楚")
    _words(ctx, note, "投稿计划的「说明」", None, E)
    _lids_in(ctx, note, "投稿计划的「说明」", E)
    bad = _bad_numbers(note, [ctx.ms_nums, ctx.all_jnums, ctx.cons_nums])
    if bad:
        E.append(f"投稿计划的「说明」里的数字 {'、'.join(bad)} 在期刊画像和投稿要求里都找不到。"
                 f"总时间由程序按审稿周期中位数算好写进报告，说明里不要自己加总")
    res.plan = {"顺序": [x for x in order if x in rec_ids], "说明": note}


def _check_reviewers(ctx: Ctx, items, res: Result) -> None:
    E, W = res.errors, res.warnings
    items = [x for x in _list(items) if not (isinstance(x, dict) and not _s(x.get("姓名")) and not _list(x.get("依据")))]
    if not items:
        W.append("「推荐审稿人」是空的：只有用户说了推荐审稿人自己定、不用列时才这样，否则从检索到的相近论文作者里挑 3～6 位")
        return
    if len(items) < 3:
        E.append(f"「推荐审稿人」写了 {len(items)} 位，至少写 3 位（最多 6 位），从检索到的相近论文作者里挑")
    elif len(items) > 6:
        E.append(f"「推荐审稿人」写了 {len(items)} 位，最多 6 位")
    seen_names, by_work = set(), {}
    for i, x in enumerate(items, 1):
        where = f"推荐审稿人第 {i} 位"
        if not isinstance(x, dict):
            E.append(f"{where} 格式不对，应为 {{\"姓名\": \"…\", \"依据\": [\"L3\"], \"说明\": \"…\"}}")
            continue
        name, why = _s(x.get("姓名")), _s(x.get("说明"))
        where = f"推荐审稿人「{name or i}」"
        lids = []
        for t in _list(x.get("依据")):
            t = _s(t).upper()
            if t in ctx.works:
                lids.append(t)
                ctx.used[t] = ctx.works[t]
            elif t:
                E.append(f"{where} 的「依据」写了「{t}」，检索结果里没有这个编号")
        if not name:
            E.append(f"{where} 没写「姓名」")
            continue
        if not lids:
            E.append(f"{where} 的「依据」要写他/她发表的相近论文编号（L 编号），推荐理由要有论文支撑")
            continue
        key = _name_key(name)
        if key in seen_names:
            E.append(f"推荐审稿人「{name}」重复了")
        seen_names.add(key)
        authors = [a for lid in lids for a in ctx.works[lid].get("作者") or []]
        if not any(key in _name_variants(a) for a in authors):
            shown = "；".join(dict.fromkeys(authors))[:300]
            E.append(f"{where} 不在「依据」论文的作者里（作者有：{shown}）。姓名照作者列表原样写")
        if len(key) >= 6 and key in ctx.author_block:
            E.append(f"{where} 出现在稿件的作者信息里，不能推荐自己人当审稿人")
        if not why:
            E.append(f"{where} 没写「说明」：他/她的哪项工作和稿件相关，适合审稿件的哪部分")
        _lids_in(ctx, why, f"{where} 的「说明」", E)
        for lid in lids:
            by_work.setdefault(lid, []).append(name)
        res.reviewers.append({"姓名": name, "依据": lids, "说明": why})
    for lid, names in by_work.items():
        if len(names) >= 2:
            W.append(f"推荐审稿人 {'、'.join(names)} 是同一篇论文（{lid}）的作者，可能是同一个团队，期刊一般希望审稿人来自不同单位")


def _check_cover(ctx: Ctx, cl, res: Result) -> None:
    E, W = res.errors, res.warnings
    cl = cl if isinstance(cl, dict) else {}
    j = _s(cl.get("期刊")).upper()
    body = _s(cl.get("正文"))
    rec_ids = [r["期刊"] for r in res.recs]
    if j not in rec_ids:
        E.append(f"Cover letter 的「期刊」写的是「{_s(cl.get('期刊'))}」，要写「推荐」里的一本（J 编号），一般是投稿顺序的第一本")
    elif res.plan.get("顺序") and j != res.plan["顺序"][0]:
        W.append(f"Cover letter 写给 {j}，但投稿顺序第一本是 {res.plan['顺序'][0]}，确认是不是要换")
    if len(body) < 200:
        E.append("Cover letter 的「正文」太短：写给编辑，说清研究问题、主要发现、为什么适合这本期刊（对上期刊范围），以及必要的声明")
    if j in ctx.J and not (ctx.J[j].get("画像") or {}).get("手动") and len(_CJK.findall(body)) > len(body) * 0.1:
        W.append("Cover letter 是给英文期刊编辑的，正文请用英文写")
    _words(ctx, body, "Cover letter", None, E)
    if LREF.search(body):
        E.append("Cover letter 是给编辑看的，不要写检索编号（L…），要提相关论文就写作者和年份")
    bad = _bad_numbers(body, [ctx.ms_nums])
    if bad:
        E.append(f"Cover letter 里的数字 {'、'.join(bad)} 在稿件里找不到。给编辑的数字必须和稿件一致")
    for m in _CLAIM.finditer(body):
        if fold(m.group(0)) not in ctx.ms_fold:
            W.append(f"Cover letter 里写了「{m.group(0)}」，稿件里没有这样说。给编辑的新意说法要和稿件一致，没把握就删掉")
    res.cover = {"期刊": j, "名称": (ctx.J.get(j) or {}).get("期刊", ""), "正文": body}
