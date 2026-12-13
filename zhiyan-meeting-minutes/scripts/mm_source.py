"""原文（转写文本或会议记录）：编出处号、写成 原文.md、读回来，以及给核对用的数字 / 日期 / 时间索引。"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

from quote_check import NumberIndex, canon

SOURCE_NAME = "原文.md"
UNIT_RX = re.compile(r"^\[(?P<id>[TR]\d+)(?:\s+(?P<span>[^\]]*))?\]\s?(?P<text>.*)$")


class UserError(Exception):
    pass


@dataclass
class Unit:
    id: str
    span: str = ""
    text: str = ""
    group: str = ""
    flag: str = ""


@dataclass
class SourceDoc:
    title: str
    units: list[Unit] = field(default_factory=list)

    def by_id(self) -> dict[str, Unit]:
        return {u.id: u for u in self.units}


def fmt_ts(sec: float) -> str:
    sec = int(round(sec))
    h, m, s = sec // 3600, sec % 3600 // 60, sec % 60
    return f"{h}:{m:02d}:{s:02d}" if h else f"{m:02d}:{s:02d}"


def write_source(path: Path, doc: SourceDoc, note: str) -> None:
    lines = [f"# {doc.title}", "", f"> {note}", ""]
    group = None
    multi = len({u.group for u in doc.units}) > 1
    for u in doc.units:
        if multi and u.group != group:
            group = u.group
            lines += [f"## {group}", ""]
        head = f"[{u.id} {u.span}]" if u.span else f"[{u.id}]"
        lines.append(f"{head} {u.text}".rstrip())
        if u.flag:
            lines.append(f"> ⚠ {u.id}：{u.flag}")
        lines.append("")
    path.write_text("\n".join(lines), encoding="utf-8")


def read_source(path: Path) -> SourceDoc:
    if not path.exists():
        raise UserError(f"找不到原文「{path.name}」。纪要草稿要和 {SOURCE_NAME} 放在同一个结果文件夹里，"
                        "请先用 transcribe（录音）或 prepare（文字记录）生成。")
    doc = SourceDoc(title="")
    cur: Unit | None = None
    group = ""
    for raw in path.read_text(encoding="utf-8").splitlines():
        line = raw.strip()
        if line.startswith("# ") and not doc.title:
            doc.title = line[2:].strip()
            continue
        if line.startswith("## "):
            group, cur = line[3:].strip(), None
            continue
        if line.startswith(">"):
            m = re.match(r">\s*⚠\s*([TR]\d+)[：:]\s*(.*)", line)
            if m and cur and cur.id == m[1]:
                cur.flag = m[2]
            continue
        m = UNIT_RX.match(line)
        if m:
            cur = Unit(m["id"], (m["span"] or "").strip(), m["text"].strip(), group)
            doc.units.append(cur)
        elif line and cur:
            cur.text = (cur.text + "\n" + line).strip()
    if not doc.units:
        raise UserError(f"{path.name} 里没有带编号的段落（形如「[T1 00:00–02:00] ……」）。"
                        "编号被改掉了的话，请重新生成原文。")
    return doc


# ---------------------------------------------------------------- 中文数字

_D = {"零": 0, "〇": 0, "○": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4,
      "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
_U = {"十": 10, "百": 100, "千": 1000}
_BIG = {"万": 10 ** 4, "亿": 10 ** 8}
_CN_RUN = re.compile(r"(百分之)?([零〇○一二两三四五六七八九十百千万亿]+)(?:点([零〇○一二三四五六七八九]+))?")


def cn_int(s: str) -> int | None:
    if not s:
        return None
    if all(c in _D for c in s):
        return int("".join(str(_D[c]) for c in s)) if len(s) > 1 else _D[s]
    total = section = num = 0
    for c in s:
        if c in _D:
            num = _D[c]
        elif c in _U:
            section += (num or 1) * _U[c]
            num = 0
        elif c in _BIG:
            total += (section + num) * _BIG[c]
            section = num = 0
    return total + section + num


def arabic(text: str) -> str:
    """把口语里的中文数字换成阿拉伯数字：一百五十度→150度，百分之二十二点三→22.3%，十月十七日→10月17日。"""

    def rep(m: re.Match) -> str:
        n = cn_int(m[2])
        if n is None:
            return m[0]
        s = str(n) + ("." + "".join(str(_D[c]) for c in m[3]) if m[3] else "")
        return s + "%" if m[1] else s

    return _CN_RUN.sub(rep, unicodedata.normalize("NFKC", text or ""))


# ---------------------------------------------------------------- 日期、时间

_DATE = re.compile(r"(\d{1,2})\s*月\s*(\d{1,2})\s*[日号]")
_DAY = re.compile(r"(?<![\d月])(\d{1,2})\s*[日号](?!\s*[\d楼室])")
_CLOCK = re.compile(r"(?<!\d)(\d{1,2})\s*[:：]\s*(\d{2})(?!\d)")
_DIAN = re.compile(r"(?<![\d.])(\d{1,2})\s*点(?:\s*(半|一刻|三刻|(\d{1,2})\s*分?))?")
_DIAN_STRICT = re.compile(r"(?:上午|下午|晚上|中午|早上|凌晨|傍晚)\s*" + _DIAN.pattern[len("(?<![\\d.])"):])


def dates_in(text: str, bare_day: bool = False) -> set[tuple[int, int]]:
    """bare_day：原文里只说「二十号」没说几月的，记成 (0, 20)。"""
    t = arabic(text)
    out = {(int(a), int(b)) for a, b in _DATE.findall(t)}
    if bare_day:
        out |= {(0, int(b)) for b in _DAY.findall(_DATE.sub(" ", t))}
    return {d for d in out if 0 <= d[0] <= 12 and 1 <= d[1] <= 31}


def times_in(text: str, strict: bool = False) -> set[tuple[int, int]]:
    """strict：草稿里只认 14:00 和「下午两点」这类写法，免得把「两点意见」当成时间。"""
    t = arabic(text)
    out = set()
    for h, m in _CLOCK.findall(t):
        out.add((int(h) % 12, int(m)))
    for m in (_DIAN_STRICT if strict else _DIAN).finditer(t):
        h = int(m[1])
        if h > 24:
            continue
        mi = {"半": 30, "一刻": 15, "三刻": 45}.get(m[2] or "", None)
        if mi is None:
            mi = int(m[3]) if m[3] else 0
        out.add((h % 12, mi))
    return out


def strip_dates_times(text: str) -> str:
    t = arabic(text)
    for rx in (_DATE, _CLOCK, _DIAN):
        t = rx.sub(lambda m: " " * len(m.group()), t)
    return t


class Evidence:
    """原文的数字、日期、时间、文字索引，核对草稿用。"""

    def __init__(self, doc: SourceDoc):
        self.units = doc.by_id()
        self._ar = {k: arabic(u.text) for k, u in self.units.items()}
        self._canon = {k: canon(u.text) for k, u in self.units.items()}
        self._dates = {k: dates_in(u.text, True) for k, u in self.units.items()}
        self._times = {k: times_in(u.text) for k, u in self.units.items()}
        self.all = NumberIndex(list(self._ar.items()))

    def _order(self, ids):
        keys = list(self.units)
        return sorted(ids, key=keys.index)

    def number(self, num: str, pct: bool, ids: list[str]) -> tuple[bool, list[str]]:
        # 不接受百分数↔小数换算，免得 1.5% 对上「150 度」
        idx = NumberIndex([(i, self._ar[i]) for i in ids if i in self._ar])
        st, locs = idx.find(num, pct)
        if st and not st.startswith("换算"):
            return True, list(locs)
        st, locs = self.all.find(num, pct)
        return False, self._order(locs)[:3] if st and not st.startswith("换算") else []

    def date(self, d, ids):
        """原文只说了「二十号」的，草稿写 10月20日 也算对上（月份由 Codex 按会议日期推，核对清单里会写明）。"""
        hit = lambda v: d in v or (0, d[1]) in v  # noqa: E731
        if any(hit(self._dates.get(i, ())) for i in ids):
            return True, []
        return False, self._order([k for k, v in self._dates.items() if hit(v)])[:3]

    def month_said(self, d, ids) -> bool:
        return any(d in self._dates.get(i, ()) for i in ids)

    def time(self, t, ids):
        if any(t in self._times.get(i, ()) for i in ids):
            return True, []
        return False, self._order([k for k, v in self._times.items() if t in v])[:3]

    def name(self, name: str, ids: list[str]) -> tuple[bool, list[str]]:
        c = canon(name)
        if not c:
            return True, []
        if any(c in self._canon.get(i, "") for i in ids):
            return True, []
        return False, self._order([k for k, v in self._canon.items() if c in v])[:3]
