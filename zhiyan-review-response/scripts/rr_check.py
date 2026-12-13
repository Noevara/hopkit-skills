"""核对回应.json：每条意见都有人回应、修改位置和依据的原文逐字在稿件里、新数据没有被编出来。"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path

from quote_check import EXACT, MISSING, MOVED, NEAR, SHORT, NumberIndex, Source, canon, fmt_units, numbers_in

TYPES = ("必改", "可商榷", "审稿人误解", "需作者判断")
WHOLE = ("全文", "补充材料", "图表文件")
PH = re.compile(r"【[^】]*】")
TODO_PH = re.compile(r"【\s*待补充[^】]*】")
_REFS = re.compile(
    r"(?:\b(?:sections?|sec\.|figures?|figs?\.|tables?|refs?\.|references?|eqs?\.|equations?|schemes?|panels?|"
    r"lines?|pages?|pp?\.|ll?\.|comments?|points?)|§|图|表|式|章节|第)\s*S?\d+(?:\.\d+)*[a-z]?"
    r"(?:\s*(?:[-–—~,，、]|and|和|与|至)\s*S?\d+(?:\.\d+)*[a-z]?)*", re.I)
_CITES = re.compile(r"\[\d+(?:\s*[-–,，]\s*\d+)*\]")
_PAGE_LINE = re.compile(r"\b(?:page|p\.|pp\.|line|lines|ll?\.)\s*\d+|第\s*\d+\s*[页行]", re.I)
_DID = re.compile(
    r"\bwe (?:have )?(?:now )?(?:performed|measured|conducted|carried out|collected|acquired|recorded|repeated|re-?ran|"
    r"synthesi[sz]ed|prepared|obtained|tested|added new|fabricated)\b|我们(?:已经|已)?(?:补做|补充了?实验|重新测|测量了|测试了|补测|新增了?实验)", re.I)
_RUDE = re.compile(
    r"\breviewer (?:is|was|has been) (?:wrong|mistaken|incorrect|confused)|\bmisunderstood\b|\bmisread\b|"
    r"\bfailed to (?:notice|read|understand|see)|\bclearly (?:did not|didn't|missed|overlooked)|\bobviously\b|"
    r"\bas (?:we |already )?(?:clearly )?stated\b|审稿人(?:错了|理解错|没有?看|误解了|搞错)|显然|众所周知", re.I)
_CJK = re.compile(r"[㐀-鿿]")


def _s(v) -> str:
    return str(v).strip() if v is not None else ""


def load_json(path: Path) -> tuple[dict | None, str]:
    try:
        text = path.read_text(encoding="utf-8-sig")
    except FileNotFoundError:
        return None, "文件不存在"
    try:
        d = json.loads(text)
    except json.JSONDecodeError as e:
        return None, f"JSON 格式有误：第 {e.lineno} 行第 {e.colno} 列附近（{_json_hint(e.msg)}）"
    if not isinstance(d, dict):
        return None, "最外层应该是 { … }"
    return d, ""


def _json_hint(msg: str) -> str:
    if "delimiter" in msg:
        return "可能少了逗号"
    if "Expecting property name" in msg:
        return "可能多了逗号，或键名没加双引号"
    if "Unterminated string" in msg:
        return "引号没有配对；原文里的英文双引号要写成 \\\" 或换成中文引号"
    if "Invalid control character" in msg:
        return "字符串里有换行，请把换行删掉或写成 \\n"
    return msg


def strip_ph(s: str) -> str:
    return PH.sub(" ", s or "")


def _blank_refs(s: str) -> str:
    s = _REFS.sub(lambda m: " " * len(m.group()), s)
    return _CITES.sub(lambda m: " " * len(m.group()), s)


def _para_no(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    t = re.sub(r"[第段\s]", "", _s(v))
    return int(t) if t.isdigit() else None


@dataclass
class ItemResult:
    iid: str
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    places: list[dict] = field(default_factory=list)   # 核对后的修改位置：段、章节、原文、改法
    basis: list[dict] = field(default_factory=list)    # 核对后的依据
    todos: list[str] = field(default_factory=list)     # 【待补充…】

    @property
    def ok(self) -> bool:
        return not self.errors


@dataclass
class Result:
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    items: list[dict] = field(default_factory=list)    # 规范化后的意见
    by_id: dict = field(default_factory=dict)          # 编号 -> ItemResult
    uncovered: list[int] = field(default_factory=list)
    filled: bool = False

    @property
    def ok(self) -> bool:
        return self.filled and not self.errors and all(r.ok for r in self.by_id.values())

    def n_errors(self) -> int:
        return len(self.errors) + sum(len(r.errors) for r in self.by_id.values())


def check_response(resp: dict | None, err: str, comments: list[dict], ms: list[dict], zh: bool) -> Result:
    res = Result()
    if resp is None:
        res.filled = True
        res.errors.append(f"回应.json {err}")
        return res
    items = resp.get("意见")
    if not isinstance(items, list):
        res.filled = True
        res.errors.append("「意见」应该是列表 [ … ]")
        return res
    res.filled = any(_s(it.get("回应草稿")) or _s(it.get("类型")) for it in items if isinstance(it, dict))
    if not res.filled:
        return res

    cby = {u["段"]: u for u in comments}
    mby = {u["段"]: u for u in ms}
    body = [u["段"] for u in comments if u["类别"] == "正文"]
    msrc = Source([(u["段"], u["文本"]) for u in ms], "段")
    csrc = Source([(u["段"], u["文本"]) for u in comments], "段")
    provided = resp.get("作者提供的新数据") or []
    if not isinstance(provided, list):
        res.errors.append("「作者提供的新数据」应该是列表 [ {\"编号\": …, \"内容\": …} ]")
        provided = []
    prov_ids, prov_texts = set(), []
    for i, p in enumerate(provided, 1):
        if not isinstance(p, dict) or not _s(p.get("内容")):
            res.errors.append(f"「作者提供的新数据」第 {i} 项要写「编号」和「内容」（作者告诉你的结果原话）")
            continue
        prov_ids.add(_s(p.get("编号")).upper())
        prov_texts.append(_s(p.get("内容")))
    nums = NumberIndex([(u["段"], u["文本"]) for u in ms] + [(f"意见{u['段']}", u["文本"]) for u in comments]
                       + [(f"作者{i}", t) for i, t in enumerate(prov_texts)])

    skip = resp.get("不需回应的段") or []
    if not isinstance(skip, list):
        res.errors.append("「不需回应的段」应该是段号列表，如 [3, 17]")
        skip = []
    owner: dict[int, list[str]] = {}
    for p in skip:
        n = _para_no(p)
        if n is None or n not in cby:
            res.errors.append(f"「不需回应的段」里的 {p} 不是审稿意见的段号（共 {len(comments)} 段）")
            continue
        owner.setdefault(n, []).append("不需回应")

    seen = set()
    for i, it in enumerate(items, 1):
        if not isinstance(it, dict):
            res.errors.append(f"「意见」第 {i} 项格式不对，应为 {{\"编号\": …, \"意见段\": [ … ], …}}")
            continue
        iid = _s(it.get("编号")) or f"第{i}项"
        if iid in seen:
            res.errors.append(f"编号「{iid}」重复了，每条意见一个编号")
            iid = f"{iid}（第{i}项）"
        seen.add(iid)
        r = ItemResult(iid)
        res.by_id[iid] = r
        paras = []
        for p in it.get("意见段") or []:
            n = _para_no(p)
            if n is None or n not in cby:
                r.errors.append(f"意见段里的 {p} 不是审稿意见的段号（共 {len(comments)} 段）")
            elif cby[n]["类别"] != "正文":
                r.errors.append(f"意见段里的第 {n} 段是{cby[n]['类别']}（「{cby[n]['文本'][:40]}」），不是意见内容，请去掉")
            else:
                paras.append(n)
                owner.setdefault(n, []).append(iid)
        if not paras:
            r.errors.append("没写「意见段」：这条回应对应审稿意见的哪几段？写段号列表，如 [5]")
        reviewer = _s(it.get("审稿人")) or (cby[paras[0]]["审稿人"] if paras else "")
        kind = _s(it.get("类型"))
        new = _s(it.get("新实验或新数据"))
        draft = _s(it.get("回应草稿"))
        decide = _s(it.get("待作者决定"))
        norm = {"编号": iid, "审稿人": reviewer, "意见段": paras, "意见要点": _s(it.get("意见要点")), "类型": kind,
                "新实验或新数据": new, "回应思路": _s(it.get("回应思路")), "回应草稿": draft, "待作者决定": decide,
                "意见原文": "\n\n".join(cby[n]["文本"] for n in paras)}
        res.items.append(norm)

        if not norm["意见要点"]:
            r.errors.append("「意见要点」是空的：用一两句中文写清审稿人要什么")
        if kind not in TYPES:
            r.errors.append(f"「类型」写的是「{kind}」，只能是 {' / '.join(TYPES)}" if kind else
                            f"没写「类型」（{' / '.join(TYPES)}）")
        if not draft:
            r.errors.append("「回应草稿」是空的")
        if not norm["回应思路"]:
            r.warnings.append("「回应思路」是空的：用中文写一两句打算怎么回，方便作者先判断方向对不对")

        # 修改位置
        for j, pl in enumerate(it.get("修改位置") or [], 1):
            where = f"修改位置 {j}"
            if not isinstance(pl, dict):
                r.errors.append(f"{where} 格式不对，应为 {{\"段\": …, \"原文\": …, \"改法\": …}}")
                continue
            how = _s(pl.get("改法"))
            quote = _s(pl.get("原文"))
            raw = pl.get("段")
            n = _para_no(raw)
            if not how:
                r.errors.append(f"{where} 没写「改法」：具体怎么改")
            if n is None:
                tag = _s(raw)
                if tag not in WHOLE:
                    r.errors.append(f"{where} 的「段」写的是「{tag}」：写稿件的段号（数字），涉及整篇的写「全文」，"
                                    f"补充材料写「补充材料」，图片文件本身写「图表文件」")
                    continue
                if quote:
                    m = _locate(msrc, mby, quote, None)
                    if m.status != EXACT:
                        r.errors.append(f"{where}：「原文」在稿件里找不到（{m.note or m.status}）。"
                                        f"写「{tag}」时原文可以不填；要填就从稿件逐字复制")
                r.places.append({"段": tag, "章节": "", "原文": quote, "改法": how, "位置": None})
                continue
            if n not in mby:
                r.errors.append(f"{where} 的段号 {n} 超出范围，稿件共 {len(ms)} 段")
                continue
            if not quote:
                r.errors.append(f"{where} 没写「原文」：从稿件第 {n} 段逐字复制要改的那句话")
                continue
            m = _locate(msrc, mby, quote, n)
            if not _report(r, where, m, "稿件"):
                continue
            u = mby[m.units[0]]
            r.places.append({"段": u["段"], "章节": u["章节"], "原文": quote, "改法": how, "位置": u.get("位置")})
            for x in numbers_in(_blank_refs(strip_ph(how))):
                if not nums.find(*x)[0]:
                    r.warnings.append(f"{where} 的改法里有数字 {x[0]}{'%' if x[1] else ''}，稿件和审稿意见里都没有。"
                                      f"如果是还没测的参数或新结果，写成【待补充：…】，由作者填")
        if kind == "必改" and not r.places:
            r.errors.append("类型是「必改」，但没写「修改位置」：稿件哪一段、怎么改")

        # 依据
        has_ms_basis = False
        for j, b in enumerate(it.get("依据") or [], 1):
            where = f"依据 {j}"
            if not isinstance(b, dict):
                r.errors.append(f"{where} 格式不对")
                continue
            quote = _s(b.get("原文"))
            note = _s(b.get("说明"))
            if b.get("段") not in (None, ""):
                n = _para_no(b.get("段"))
                if n is None or n not in mby:
                    r.errors.append(f"{where} 的段号 {b.get('段')} 不是稿件的段号（共 {len(ms)} 段）")
                    continue
                if not quote:
                    r.errors.append(f"{where} 没写「原文」：从稿件第 {n} 段逐字复制作为依据的那句话")
                    continue
                m = _locate(msrc, mby, quote, n)
                if _report(r, where, m, "稿件"):
                    has_ms_basis = True
                    r.basis.append({"来源": f"稿件第 {m.units[0]} 段", "原文": quote, "说明": note})
            elif b.get("意见段") not in (None, ""):
                n = _para_no(b.get("意见段"))
                if n is None or n not in cby:
                    r.errors.append(f"{where} 的意见段 {b.get('意见段')} 不是审稿意见的段号")
                    continue
                if not quote:
                    r.errors.append(f"{where} 没写「原文」：从审稿意见第 {n} 段逐字复制")
                    continue
                m = _locate(csrc, cby, quote, n)
                if _report(r, where, m, "审稿意见"):
                    r.basis.append({"来源": f"审稿意见第 {m.units[0]} 段", "原文": quote, "说明": note})
            elif _s(b.get("出处")):
                r.basis.append({"来源": _s(b.get("出处")), "原文": quote, "说明": note})
                r.warnings.append(f"{where} 来自稿件以外（{_s(b.get('出处'))}），程序核对不了，请作者自己翻原文核实后再用")
            else:
                r.errors.append(f"{where} 要写「段」+「原文」（稿件里的话）、「意见段」+「原文」（审稿意见里的话），或「出处」（别的文献）")
            if not note:
                r.warnings.append(f"{where} 没写「说明」：这条依据说明了什么")
        if kind in ("可商榷", "审稿人误解") and not r.basis:
            r.errors.append(f"类型是「{kind}」，要给出「依据」：稿件里哪句话、或哪篇文献支持你的看法。拿不出依据的，改成「必改」或「需作者判断」")
        if kind == "审稿人误解" and not has_ms_basis:
            r.errors.append("类型是「审稿人误解」，依据里至少要有一条稿件原文（说明稿件其实已经写了什么）")
        if kind == "审稿人误解" and not r.places:
            r.warnings.append("审稿人读错了，往往说明这里写得不够清楚。可以考虑在稿件里补一句说明，回应时语气会更好")
        if kind == "需作者判断" and not decide:
            r.errors.append("类型是「需作者判断」，要在「待作者决定」里写清楚请作者决定什么（如「要不要引用这三篇」）")

        # 草稿：新数据红线
        r.todos = TODO_PH.findall(draft) + [t for pl in r.places for t in TODO_PH.findall(pl["改法"])]
        plain = strip_ph(draft)
        given = iid.upper() in prov_ids
        if new and not given and not TODO_PH.search(draft):
            r.errors.append("「新实验或新数据」不为空，但回应草稿里没有【待补充：…】。新实验的结果只能由作者做完后填，"
                            "草稿里写成【待补充：TRPL 寿命数据】这样的占位；作者已经给了结果的，记进「作者提供的新数据」")
        for x in numbers_in(_blank_refs(plain)):
            if not nums.find(*x)[0]:
                r.errors.append(f"回应草稿里的数字 {x[0]}{'%' if x[1] else ''} 在稿件、审稿意见和「作者提供的新数据」里都找不到。"
                                f"不能编数据：还没有的写成【待补充：…】；作者告诉你的结果先记进「作者提供的新数据」")
        if _DID.search(plain) and not given:
            hit = _DID.search(plain).group(0)
            if new:
                r.warnings.append(f"草稿写了「{hit}」，像是新实验已经做完。作者还没给出结果前，请写成计划或【待补充】，不要写成已完成")
            else:
                r.warnings.append(f"草稿写了「{hit}」。如果这是要补做的新实验或新测量，请在「新实验或新数据」里写明；"
                                  f"只是重新整理已有数据的可以忽略")
        if _PAGE_LINE.search(plain):
            r.warnings.append(f"草稿里写了页码或行号（「{_PAGE_LINE.search(plain).group(0)}」）。改完稿件页码会变，"
                              f"请写成【待补充：页码、行号】，改完再填")
        if not zh and _CJK.search(plain):
            r.warnings.append("审稿意见是英文的，回应草稿里有中文（【】里的除外）。给作者看的说明写在「回应思路」里")
        m = _RUDE.search(re.sub(r"\"[^\"]*\"|“[^”]*”|「[^」]*」", " ", plain))  # 引号里是在转述原句
        if m:
            r.warnings.append(f"草稿里有「{m.group(0)}」，语气可能让审稿人不舒服。即使审稿人读错了，也用"
                              f"「We apologize for the lack of clarity」「感谢审稿人指出，我们补充说明了…」这样的说法")

    for n in body:
        own = owner.get(n, [])
        if not own:
            res.uncovered.append(n)
        elif len(own) > 1:
            res.errors.append(f"审稿意见第 {n} 段同时出现在 {'、'.join(own)} 里，一段只归一条意见")
    if res.uncovered:
        res.errors.append(f"审稿意见第 {fmt_units(res.uncovered)} 段还没有回应：放进某条意见的「意见段」，"
                          f"或者确实不用回应（如客套话），放进「不需回应的段」")
    return res


def _locate(src: Source, by: dict, quote: str, para):
    if para in by and canon(quote) and canon(quote) == canon(by[para]["文本"]):
        from quote_check import Match
        return Match(EXACT, [para], 1.0, by[para]["文本"])
    return src.locate(quote, para)


def _report(r: ItemResult, where: str, m, what: str) -> bool:
    if m.status == EXACT:
        if len(m.units) > 1:
            r.errors.append(f"{where}：原文跨了第 {fmt_units(m.units)} 段，请只摘一段里的话")
            return False
        return True
    if m.status == MOVED:
        r.errors.append(f"{where}：段号不对，{m.note}，请把段号改成 {fmt_units(m.units)}")
    elif m.status == NEAR:
        r.errors.append(f"{where}：{m.note}。{what}原文是：「{m.original}」")
    elif m.status == SHORT:
        r.errors.append(f"{where}：{m.note}（整段很短的，可以照抄整段）")
    elif m.status == MISSING:
        tail = f"最接近的是第 {fmt_units(m.units)} 段：「{m.original[:150]}」。" if m.original else ""
        r.errors.append(f"{where}：{what}里找不到这句话（{m.note}）。{tail}原文必须逐字复制，不能概括或改写")
    return False
