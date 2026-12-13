"""引文核对：检查一段摘录是否逐字出现在原文的指定位置（页 / 行 / 条），以及概括里的数字有没有出处。

各技能共用。源文件在 _shared/quote_check.py，打包时由 pack.sh 复制进技能的 scripts/，不要在技能里单独改。

比较时忽略大小写、空格、换行、标点和连字符（PDF 换行断词、全角半角、弯直引号都不影响），
只比较文字和数字本身；省略号（… 或 ...）可以把一段引文拆成几截分别查找。
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from decimal import ROUND_HALF_EVEN, ROUND_HALF_UP, Decimal, InvalidOperation
from difflib import SequenceMatcher

EXACT = "一致"
NEAR = "近似"
MOVED = "位置不符"
MISSING = "找不到"
SHORT = "引文太短"

_ELLIPSIS = re.compile(r"\s*(?:…+|\.{3,}|。{3,})\s*")
_CJK = re.compile(r"[㐀-鿿豈-﫿]")


def _keep(c: str) -> bool:
    return c.isalnum() and c != "_"


def canon(s: str) -> str:
    """比较用的规范形式：NFKC、小写、只留文字和数字。"""
    return "".join(c for c in unicodedata.normalize("NFKC", s).lower() if _keep(c))


@dataclass
class Match:
    status: str
    units: list = field(default_factory=list)  # 实际找到的位置（页码 / 行号）
    score: float = 1.0
    original: str = ""  # 原文中对应（或最接近）的文字
    note: str = ""

    @property
    def ok(self) -> bool:
        return self.status == EXACT


class Source:
    """一份原文，按单位（页、行、条）切好。units: [(位置标签, 文本)]。"""

    def __init__(self, units: list[tuple], unit: str = "页"):
        self.unit = unit
        self.labels = [u[0] for u in units]
        self.texts = [unicodedata.normalize("NFKC", u[1] or "") for u in units]
        buf, owner, pos = [], [], []
        for i, t in enumerate(self.texts):
            for j, c in enumerate(t.lower()):
                if _keep(c):
                    buf.append(c)
                    owner.append(i)
                    pos.append(j)
        self.canon = "".join(buf)
        self._owner = owner
        self._pos = pos
        self._nums: NumberIndex | None = None

    # ---------- 引文 ----------

    def locate(self, quote: str, hint=None) -> Match:
        """hint：引文标注的位置（单个标签、列表或 "5-6" 这样的范围）。"""
        want = _expand_hint(hint)
        parts = [p for p in _ELLIPSIS.split(quote or "") if canon(p)]
        if not parts:
            return Match(MISSING, score=0.0, note="引文是空的")
        if sum(len(canon(p)) for p in parts) < _min_len(quote):
            return Match(SHORT, note="引文太短，几个词到处都能找到，证明不了出处；请摘一整句")
        results = [self._locate_one(canon(p), want) for p in parts]
        units = sorted({u for r in results for u in r.units}, key=self.labels.index)
        original = " … ".join(r.original for r in results)
        worst = min(results, key=lambda r: _RANK[r.status])
        score = min(r.score for r in results)
        if worst.status == MISSING:
            return Match(MISSING, units, score, original, worst.note)
        if want and not (set(units) & want):
            return Match(MOVED, units, score, original,
                         f"原文在第 {_fmt_units(units)} {self.unit}，不在标注的第 {_fmt_units(sorted(want, key=_sort_key))} {self.unit}")
        return Match(worst.status, units, score, original, worst.note)

    def _locate_one(self, q: str, want: set) -> Match:
        hits = [m.start() for m in re.finditer(re.escape(q), self.canon)]
        if hits:
            spans = [self._units_of(s, s + len(q)) for s in hits]
            best = next((i for i, sp in enumerate(spans) if want and set(sp) & want), 0)
            s = hits[best]
            return Match(EXACT, spans[best], 1.0, self._original(s, s + len(q)))
        start, end, score = self._fuzzy(q)
        if score >= 0.9 and self._only_digits_extra(q, start, end):
            # 原文里多出来的只是脚注编号（如 beneficiaries2），视为一致
            return Match(EXACT, self._units_of(start, end), 1.0, self._original(start, end))
        if score >= 0.9:
            return Match(NEAR, self._units_of(start, end), score, self._original(start, end),
                         f"与原文有少量出入，请改成原文的写法")
        if score >= 0.6:
            return Match(MISSING, self._units_of(start, end), score, self._original(start, end),
                         f"原文里没有这句话，最接近的一段相似度只有 {score:.0%}，可能是改写或记错了")
        return Match(MISSING, [], score, "", "原文里没有这句话")

    def _fuzzy(self, q: str) -> tuple[int, int, float]:
        m = len(q)
        k = 4 if _CJK.search(q) else 8
        if m < k:
            return 0, 0, 0.0
        anchors = sorted({0, m // 4, m // 2, (3 * m) // 4, m - k})
        starts = set()
        for a in anchors:
            gram = q[a:a + k]
            i, n = self.canon.find(gram), 0
            while i >= 0 and n < 40:
                starts.add(max(0, i - a))
                i, n = self.canon.find(gram, i + 1), n + 1
        best = (0, 0, 0.0)
        pad = max(5, m // 5)
        for s in starts:
            lo, hi = max(0, s - pad), min(len(self.canon), s + m + pad)
            sm = SequenceMatcher(None, q, self.canon[lo:hi], autojunk=False)
            blocks = [b for b in sm.get_matching_blocks() if b.size]
            if not blocks:
                continue
            span = blocks[-1].b + blocks[-1].size - blocks[0].b
            score = 2 * sum(b.size for b in blocks) / (m + span)
            if score > best[2]:
                best = (lo + blocks[0].b, lo + blocks[-1].b + blocks[-1].size, score)
        return best

    def _only_digits_extra(self, q: str, s: int, e: int) -> bool:
        seg = self.canon[s:e]
        sm = SequenceMatcher(None, q, seg, autojunk=False)
        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == "equal":
                continue
            if tag != "insert" or not seg[j1:j2].isdigit() or j2 - j1 > 3:
                return False
        return True

    def _units_of(self, s: int, e: int) -> list:
        if e <= s:
            return []
        idx = sorted(set(self._owner[s:e]))
        return [self.labels[i] for i in idx]

    def _original(self, s: int, e: int) -> str:
        if e <= s:
            return ""
        i0, j0 = self._owner[s], self._pos[s]
        i1, j1 = self._owner[e - 1], self._pos[e - 1]
        if i0 == i1:
            text = self.texts[i0][j0:j1 + 1]
        else:
            text = self.texts[i0][j0:] + " " + " ".join(self.texts[i0 + 1:i1]) + " " + self.texts[i1][:j1 + 1]
        return re.sub(r"\s+", " ", text).strip()

    # ---------- 数字 ----------

    def numbers(self) -> "NumberIndex":
        if self._nums is None:
            self._nums = NumberIndex(list(zip(self.labels, self.texts)))
        return self._nums

    def unit_text(self, label) -> str:
        return self.texts[self.labels.index(label)] if label in self.labels else ""


_RANK = {MISSING: 0, SHORT: 0, MOVED: 1, NEAR: 2, EXACT: 3}


def _min_len(quote: str) -> int:
    return 10 if _CJK.search(quote) else 30


def _sort_key(x):
    return (0, x) if isinstance(x, int) else (1, str(x))


def _expand_hint(hint) -> set:
    if hint is None or hint == "" or hint == []:
        return set()
    if isinstance(hint, str):
        items = [x for x in re.split(r"\s*[、,，;；]\s*", hint) if x.strip()]  # "5、7" / "5, 7"
    else:
        items = list(hint) if isinstance(hint, (list, tuple, set)) else [hint]
    out = set()
    for h in items:
        if isinstance(h, int):
            out.add(h)
            continue
        s = str(h).strip()
        # 「第 5 页」「p. 5」「pp. 5-6」这样的写法只取数字
        s = re.sub(r"^(?:第\s*|pp?\.?\s*)(?=\d)|(?<=\d)\s*[页頁]$", "", s, flags=re.I).strip()
        m = re.fullmatch(r"(\d+)\s*[-–—~～至]\s*(\d+)", s)
        if m:
            out.update(range(int(m[1]), int(m[2]) + 1))
        elif s.isdigit():
            out.add(int(s))
        elif s:
            out.add(s)
    return out


def _fmt_units(units) -> str:
    units = list(units)
    if units and all(isinstance(u, int) for u in units):
        runs, start, prev = [], units[0], units[0]
        for u in units[1:] + [None]:
            if u is not None and u == prev + 1:
                prev = u
                continue
            runs.append(f"{start}" if start == prev else f"{start}–{prev}")
            if u is not None:
                start = prev = u
        return "、".join(runs)
    return "、".join(map(str, units))


fmt_units = _fmt_units
expand_hint = _expand_hint


# ---------- 数字出处 ----------

_BLANKS = [
    # 2026-09-29 / 2026年9月 / 2026.09.29；只认 19xx、20xx 开头，且点号写法要年月日齐全，免得把 4408.78 当成日期
    re.compile(r"(?<!\d)(?:19|20)\d{2}\s*(?:[-/年]\s*\d{1,2}(?:\s*[-/月]\s*\d{1,2}\s*日?)?|\.\d{1,2}\.\d{1,2})(?!\d)"),
    re.compile(r"\d{1,2}\s*月\s*\d{1,2}\s*日?"),
    re.compile(r"\d{1,2}:\d{2}"),
    re.compile(r"[A-Za-z][A-Za-z0-9_\-]*\d[A-Za-z0-9_\-]*"),  # L01、H1、R2、COVID-19 等编号
    re.compile(r"第\s*\d+\s*[页行条章节轮]"),
    re.compile(r"[pP]\.\s*\d+"),
]
_NUM = re.compile(r"(?<![\d.])(\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)(?![\d])(\s*(?:%|％|个百分点|percent|per cent|pp))?")


def _norm(s: str) -> str:
    s = s.replace(",", "")
    ip, _, fp = s.partition(".")
    ip = ip.lstrip("0") or "0"
    fp = fp.rstrip("0")
    return ip + ("." + fp if fp else "")


def numbers_in(text: str, skip_small: bool = True) -> list[tuple[str, bool]]:
    """概括里要核对的数字：[(数字, 是否百分数)]。0～10 的整数和年份不核对。"""
    blanked = unicodedata.normalize("NFKC", text or "")
    for rx in _BLANKS:
        blanked = rx.sub(lambda m: " " * len(m.group()), blanked)
    out = []
    for m in _NUM.finditer(blanked):
        s = m.group(1)
        pct = bool(m.group(2))
        if "." not in s and "," not in s:
            v = int(s)
            if skip_small and (v <= 10 or (1900 <= v <= 2100 and not pct)):
                continue
        out.append((s, pct))
    return out


class NumberIndex:
    """原文里出现过的数字（含四舍五入后的写法），按位置索引。"""

    def __init__(self, units: list[tuple]):
        self.exact: dict[str, list] = {}
        self.rounded: dict[int, dict[str, list]] = {d: {} for d in range(4)}
        for label, text in units:
            for m in _NUM.finditer(unicodedata.normalize("NFKC", text or "")):
                self._add(m.group(1), label)

    def _add(self, raw: str, label):
        s = raw.replace(",", "")
        n = _norm(s)
        self.exact.setdefault(n, [])
        if label not in self.exact[n]:
            self.exact[n].append(label)
        dec = len(s.partition(".")[2])
        try:
            v = Decimal(s)
        except InvalidOperation:
            return
        for d in range(min(dec, 4)):
            q = Decimal(1).scaleb(-d)
            for mode in (ROUND_HALF_UP, ROUND_HALF_EVEN):
                bucket = self.rounded[d].setdefault(_norm(str(v.quantize(q, rounding=mode))), [])
                if label not in bucket:
                    bucket.append(label)

    def find(self, s: str, percent: bool = False) -> tuple[str, list]:
        n = _norm(s)
        if n in self.exact:
            return "一致", self.exact[n]
        d = len(n.partition(".")[2])
        if d < 4 and n in self.rounded[d]:
            return "四舍五入一致", self.rounded[d][n]
        try:
            v = Decimal(n)
        except InvalidOperation:
            return "", []
        # 百分数与小数互换：12.3% ↔ 0.123
        for alt in ([v / 100] if percent else []) + [v * 100]:
            a = _norm(format(alt.normalize(), "f"))
            if a in self.exact:
                return "换算一致（百分数）", self.exact[a]
            da = len(a.partition(".")[2])
            if da < 4 and a in self.rounded[da]:
                return "换算一致（百分数）", self.rounded[da][a]
        return "", []


def check_numbers(summary: str, quotes: list[str], src: Source, pages: set) -> list[tuple[str, str, list]]:
    """概括里的每个数字到哪里找到了：[(数字, 结论, 位置)]。
    结论：引文中 / 引用页 / 别处（给出位置）/ 未找到。"""
    in_quotes = NumberIndex([("引文", q) for q in quotes])
    allnum = src.numbers()
    out = []
    for s, pct in numbers_in(summary):
        shown = s + ("%" if pct else "")
        st, _ = in_quotes.find(s, pct)
        if st:
            out.append((shown, "引文中", []))
            continue
        st, locs = allnum.find(s, pct)
        if not st:
            out.append((shown, "未找到", []))
        elif set(locs) & pages:
            out.append((shown, "引用页", sorted(set(locs) & pages, key=_sort_key)))
        else:
            out.append((shown, "别处", sorted(locs, key=_sort_key)))
    return out
