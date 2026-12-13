"""核对：编码手册是否完整、每条编码的引文是否逐字出现在标注的那一段、编码名是否都在手册里。"""

from __future__ import annotations

import difflib
import json
import re
from dataclasses import dataclass, field
from pathlib import Path

from quote_check import EXACT, MISSING, MOVED, NEAR, SHORT, Source, canon, fmt_units

INVALID = "无效回答"
PENDING = "待人工确认"


# ---------- 读 JSON ----------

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
        return "引号没有配对；引文里的英文双引号要写成 \\\" 或换成中文引号"
    if "Invalid control character" in msg:
        return "字符串里有换行，请把换行删掉或写成 \\n"
    return msg


def _s(v) -> str:
    return str(v).strip() if v is not None else ""


# ---------- 编码手册 ----------

@dataclass
class Codebook:
    question: str = ""
    themes: list[dict] = field(default_factory=list)
    codes: list[dict] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    @property
    def code_names(self) -> list[str]:
        return [c["编码"] for c in self.codes]

    @property
    def theme_names(self) -> list[str]:
        return [t["主题"] for t in self.themes]

    def theme_of(self, code: str) -> str:
        for c in self.codes:
            if c["编码"] == code:
                return c.get("主题", "")
        return ""

    def code(self, name: str) -> dict:
        return next((c for c in self.codes if c["编码"] == name), {})

    def suggest(self, name: str) -> str:
        close = difflib.get_close_matches(name, self.code_names, n=2, cutoff=0.4)
        return f"，是不是「{'」或「'.join(close)}」？" if close else "。如果是新编码，请先加进编码手册并写好定义"


def load_codebook(path: Path) -> Codebook:
    cb = Codebook()
    d, err = load_json(path)
    if d is None:
        cb.errors.append(f"编码手册.json {err}")
        return cb
    cb.question = _s(d.get("研究问题"))
    raw_t = d.get("主题") or []
    raw_c = d.get("编码") or []
    if not isinstance(raw_t, list) or not isinstance(raw_c, list):
        cb.errors.append("编码手册里的「主题」和「编码」都应该是列表 [ … ]")
        return cb
    for i, t in enumerate(raw_t, 1):
        if not isinstance(t, dict) or not _s(t.get("主题")):
            cb.errors.append(f"编码手册「主题」第 {i} 项缺少主题名")
            continue
        if _s(t["主题"]) in cb.theme_names:
            cb.errors.append(f"主题「{_s(t['主题'])}」重复了")
            continue
        cb.themes.append({"主题": _s(t["主题"]), "说明": _s(t.get("说明"))})
    for i, c in enumerate(raw_c, 1):
        if not isinstance(c, dict) or not _s(c.get("编码")):
            cb.errors.append(f"编码手册「编码」第 {i} 项缺少编码名")
            continue
        name = _s(c["编码"])
        if name in cb.code_names:
            cb.errors.append(f"编码「{name}」重复了，同名编码请合并")
            continue
        if name in (INVALID,) or name.startswith(PENDING):
            cb.errors.append(f"「{name}」是保留词，不能当编码名")
            continue
        item = {k: _s(c.get(k)) for k in ("编码", "定义", "纳入", "排除", "主题")}
        cb.codes.append(item)
        if not item["定义"]:
            cb.warnings.append(f"编码「{name}」没写定义。编码手册要让别人照着也能编出一样的结果，请用一两句话写清楚")
        if len(name) > 20:
            cb.warnings.append(f"编码「{name}」太长，编码名尽量简短（10 个字以内），细节写进定义")
    if cb.themes:
        for c in cb.codes:
            t = c["主题"]
            if not t:
                cb.errors.append(f"编码「{c['编码']}」还没归到主题。已经开始归纳主题了，每个编码都要写「主题」"
                                 f"（现有主题：{'、'.join(cb.theme_names)}）")
            elif t not in cb.theme_names:
                cb.errors.append(f"编码「{c['编码']}」的主题「{t}」不在主题列表里，请先在「主题」里加上，或改成已有主题")
        for t in cb.themes:
            if not any(c["主题"] == t["主题"] for c in cb.codes):
                cb.warnings.append(f"主题「{t['主题']}」下面没有编码")
            if not t["说明"]:
                cb.warnings.append(f"主题「{t['主题']}」没写说明")
    else:
        stray = [c["编码"] for c in cb.codes if c["主题"]]
        if stray:
            cb.errors.append(f"编码 {'、'.join(stray[:5])} 写了主题，但「主题」列表是空的，请把主题加进「主题」列表")
    return cb


# ---------- 访谈稿编码 ----------

@dataclass
class Seg:
    idx: int
    para: object
    quote: str
    codes: list[str]
    pending: str
    status: str = ""
    found: list = field(default_factory=list)
    original: str = ""
    note: str = ""
    speaker: str = ""


@dataclass
class DocResult:
    did: str
    filled: bool = False
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    segs: list[Seg] = field(default_factory=list)
    uncoded: list[int] = field(default_factory=list)  # 没编码的受访者发言（段号）

    @property
    def ok(self) -> bool:
        return self.filled and not self.errors

    def summary(self) -> str:
        if not self.filled:
            return "未填写"
        if self.errors:
            return f"{len(self.errors)} 处要改"
        return f"全部一致（{len(self.segs)} 处）" + (f"，{len(self.warnings)} 条提醒" if self.warnings else "")


def _para_hint(v) -> int | None:
    if isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    s = re.sub(r"[第段\s]", "", _s(v))
    return int(s) if s.isdigit() else None


def _codes(v) -> list[str]:
    if v is None or v == "":
        return []
    if isinstance(v, str):
        return [x for x in re.split(r"\s*[、,，;；]\s*", v.strip()) if x]
    if isinstance(v, list):
        return [_s(x) for x in v if _s(x)]
    return [_s(v)]


def _pending(v) -> tuple[str, bool]:
    """(拿不准的原因, 是否写了「待人工确认」却没写原因)"""
    if v is True:
        return "", True
    s = _s(v) if v not in (None, False) else ""
    s = re.sub(r"^待人工确认\s*[:：]?\s*", "", s)
    if s in ("是", "true", "True", "yes"):
        return "", True
    return s, False


def check_doc(did: str, coding: dict | None, err: str, units: list[dict], cb: Codebook) -> DocResult:
    r = DocResult(did)
    if coding is None:
        r.filled = True
        r.errors.append(err)
        return r
    segs = coding.get("片段")
    if segs in (None, []):
        return r
    r.filled = True
    if not isinstance(segs, list):
        r.errors.append("「片段」应该是列表 [ … ]")
        return r
    if _s(coding.get("编号")) and _s(coding.get("编号")).upper() != did:
        r.errors.append(f"「编号」写的是 {coding['编号']}，这个文件对应的是 {did}，请改回 {did}")
    by_no = {u["段"]: u for u in units}
    src = Source([(u["段"], u["文本"]) for u in units], "段")
    names = set(cb.code_names)
    seen = set()
    for i, s in enumerate(segs, 1):
        where = f"片段 {i}"
        if not isinstance(s, dict):
            r.errors.append(f"{where} 格式不对，应为 {{\"段\": …, \"原文\": …, \"编码\": [ … ]}}")
            continue
        quote = _s(s.get("原文"))
        para = _para_hint(s.get("段"))
        codes = _codes(s.get("编码"))
        reason, bare = _pending(s.get(PENDING))
        seg = Seg(i, s.get("段"), quote, codes, reason)
        r.segs.append(seg)
        if para is None:
            r.errors.append(f"{where} 没写段号（「段」写数字，如 5）")
        elif para not in by_no:
            r.errors.append(f"{where} 的段号 {para} 超出范围，{did} 共 {len(units)} 段")
            para = None
        if not quote:
            r.errors.append(f"{where} 的「原文」是空的")
        else:
            m = src.locate(quote, para)
            seg.status, seg.found, seg.original, seg.note = m.status, m.units, m.original, m.note
            if m.status == MOVED:
                r.errors.append(f"{where}：段号不对，{m.note}，请把「段」改成 {fmt_units(m.units)}")
            elif m.status == NEAR:
                r.errors.append(f"{where}：{m.note}。原文是：「{m.original}」")
            elif m.status == SHORT:
                r.errors.append(f"{where}：{m.note}")
            elif m.status == MISSING:
                tail = f"。最接近的是第 {fmt_units(m.units)} 段：「{m.original[:150]}」" if m.original else ""
                r.errors.append(f"{where}：第 {para or '?'} 段找不到这句话（{m.note}）{tail}。"
                                f"引文必须从原文逐字复制，不能概括或改写")
            if m.status in (EXACT, NEAR) and len(m.units) > 1:
                r.errors.append(f"{where}：引文跨了第 {fmt_units(m.units)} 段，请拆成每段一条")
            if m.status in (EXACT, NEAR, MOVED) and m.units:
                u = by_no.get(m.units[0], {})
                seg.speaker = u.get("说话人", "")
                if u.get("角色") == "访谈者":
                    who = "访谈者" if u["说话人"] == "访谈者" else f"访谈者（{u['说话人']}）"
                    r.errors.append(f"{where}：第 {m.units[0]} 段是{who}说的话，不能当作受访者的观点编码；"
                                    f"请改用受访者的原话")
                elif u.get("角色") == "无":
                    r.warnings.append(f"{where}：第 {m.units[0]} 段不是受访者的发言（像是标题或说明），请确认")
        if bare:
            r.errors.append(f"{where} 标了「待人工确认」，但没写为什么拿不准。请写明原因，"
                            f"如「说不清说的是哪方面的原因，可归入 A 也可归入 B」")
        if not codes and not reason and not bare:
            r.errors.append(f"{where} 没有编码。拿不准的不要硬归，写上「待人工确认」和原因")
        for c in codes:
            if c not in names:
                r.errors.append(f"{where} 的编码「{c}」不在编码手册里{cb.suggest(c)}")
            key = (para, c)
            if para and key in seen:
                r.warnings.append(f"{where}：第 {para} 段已经编过「{c}」了，同一段同一编码只需一条")
            seen.add(key)
    covered = {u for sg in r.segs if sg.status in (EXACT, NEAR) for u in sg.found}
    talk = [u["段"] for u in units if u["角色"] == "受访者" and len(canon(u["文本"])) >= 15]
    r.uncoded = [p for p in talk if p not in covered]
    if talk and len(r.uncoded) > len(talk) / 2:
        r.warnings.append(f"受访者发言 {len(talk)} 段，只编了 {len(talk) - len(r.uncoded)} 段。"
                          f"没编码的段落（第 {fmt_units(r.uncoded[:20])} 段）请确认确实与研究问题无关")
    return r


# ---------- 问卷编码 ----------

@dataclass
class RowCode:
    row: int
    codes: list[str]
    pending: str = ""
    invalid: bool = False


@dataclass
class BatchResult:
    bid: str
    filled: bool = False
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    rows: dict = field(default_factory=dict)  # 行号 -> RowCode
    todo: list[int] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return self.filled and not self.errors and not self.todo

    def summary(self) -> str:
        if not self.filled:
            return "未填写"
        if self.errors:
            return f"{len(self.errors)} 处要改"
        return f"全部填好（{len(self.rows)} 条）" + (f"，{len(self.warnings)} 条提醒" if self.warnings else "")


def check_batch(bid: str, coding: dict | None, err: str, expect: list[int], cb: Codebook) -> BatchResult:
    r = BatchResult(bid)
    if coding is None:
        r.filled = True
        r.errors.append(err)
        return r
    m = coding.get("编码")
    if not isinstance(m, dict):
        r.filled = True
        r.errors.append("「编码」应该是 {\"行号\": [编码, …]} 的形式")
        return r
    names = set(cb.code_names)
    want = set(expect)
    got = {}
    for k, v in m.items():
        ks = re.sub(r"[第行\s]", "", str(k))
        if not ks.isdigit():
            r.errors.append(f"「{k}」不是行号，键要写成行号数字，如 \"12\"")
            continue
        got[int(ks)] = v
    if not any(_codes(v) for v in got.values()):
        return r
    r.filled = True
    extra = sorted(set(got) - want)
    if extra:
        r.errors.append(f"第 {fmt_units(extra[:20])} 行不在这一批里（或是重复回答，跟着第一条走），请删掉")
    for row in expect:
        items = _codes(got.get(row))
        if not items:
            r.todo.append(row)
            continue
        rc = RowCode(row, [])
        for it in items:
            if it == INVALID:
                rc.invalid = True
            elif it.startswith(PENDING):
                reason, _ = _pending(it)
                if not reason:
                    r.errors.append(f"第 {row} 行写了「待人工确认」但没写原因，格式是「待人工确认：原因」")
                rc.pending = reason or "（未写原因）"
            else:
                rc.codes.append(it)
                if it not in names:
                    r.errors.append(f"第 {row} 行的编码「{it}」不在编码手册里{cb.suggest(it)}")
        if rc.invalid and (rc.codes or rc.pending):
            r.errors.append(f"第 {row} 行既标了「无效回答」又有编码，请二选一")
        r.rows[row] = rc
    if r.todo:
        r.errors.append(f"还有 {len(r.todo)} 条没编码：第 {fmt_units(r.todo[:30])} 行" + ("等" if len(r.todo) > 30 else ""))
    return r


def unused_codes(cb: Codebook, used: set[str]) -> list[str]:
    return [c for c in cb.code_names if c not in used]
