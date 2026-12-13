"""数字核对：HTML 里出现的每个数字，到原始材料和计算记录里找出处。"""

from __future__ import annotations

import re
from dataclasses import dataclass
from decimal import ROUND_HALF_EVEN, ROUND_HALF_UP, Decimal, InvalidOperation
from html.parser import HTMLParser
from pathlib import Path

from materials import Doc

SKIP_ATTR = "data-zy-skip"

_BLANKS = [
    re.compile(r"\b10\.\d{4,9}/[^\s<>\"，。；）)]+"),  # DOI
    re.compile(r"arXiv\s*[:：]?\s*\d{4}\.\d{4,5}(?:v\d+)?", re.I),
    re.compile(r"\d{4}\s*[-/.年]\s*\d{1,2}(?:\s*[-/.月]\s*\d{1,2}\s*日?)?"),  # 2026-09-29 / 2026年9月
    re.compile(r"\d{1,2}\s*月\s*\d{1,2}\s*日?"),
    re.compile(r"(?<![\d.])\d{1,2}/\d{1,2}(?![\d/])"),  # 9/24
    re.compile(r"\d{1,2}:\d{2}"),
    re.compile(r"[A-Za-z][A-Za-z0-9_\-]*\d[A-Za-z0-9_\-]*"),  # B3-08、Zhang2025 等编号
]
_NUM = re.compile(r"(?<![\d.])(\d+(?:\.\d+)?)(?![\d])(\s*%)?")
_ANY_NUM = re.compile(r"\d+(?:\.\d+)?")


def norm(s: str) -> str:
    ip, _, fp = s.partition(".")
    ip = ip.lstrip("0") or "0"
    fp = fp.rstrip("0")
    return ip + ("." + fp if fp else "")


def _decimals(s: str) -> int:
    return len(s.partition(".")[2])


@dataclass
class Hit:
    area: str
    number: str
    percent: bool
    context: str
    status: str = ""
    where: str = ""


class Corpus:
    def __init__(self, docs: list[Doc]):
        self.exact: dict[str, list[tuple[str, int]]] = {}
        self.rounded: dict[int, dict[str, list[tuple[str, int]]]] = {d: {} for d in range(4)}
        for doc in docs:
            for ln, line in enumerate(doc.lines, 1):
                for m in _ANY_NUM.finditer(line):
                    self._add(m.group(), (doc.rel, ln))

    def _add(self, s: str, loc):
        self.exact.setdefault(norm(s), []).append(loc)
        dec = _decimals(s)
        try:
            v = Decimal(s)
        except InvalidOperation:
            return
        for d in range(min(dec, 4)):
            q = Decimal(1).scaleb(-d)
            for mode in (ROUND_HALF_UP, ROUND_HALF_EVEN):
                key = norm(str(v.quantize(q, rounding=mode)))
                bucket = self.rounded[d].setdefault(key, [])
                if loc not in bucket:
                    bucket.append(loc)

    def find(self, s: str, percent: bool) -> tuple[str, list[tuple[str, int]]]:
        n = norm(s)
        if n in self.exact:
            return "一致", self.exact[n]
        d = _decimals(n)
        if d < 4 and n in self.rounded[d]:
            return "四舍五入一致", self.rounded[d][n]
        if percent:
            frac = norm(str(Decimal(s) / 100))
            if frac in self.exact:
                return "换算一致（百分数）", self.exact[frac]
        return "", []


# ---------- 从 HTML 里取文字 ----------

@dataclass
class Item:
    area: str      # 所在区块标题
    text: str      # 参与数字核对的文字（不含 data-zy-skip 部分）
    full: str      # 全部文字（隐私扫描用）
    sources: str   # 区块的依据文件
    kind: str = "text"  # text / attr / comment


_BLOCK = {"p", "li", "td", "th", "h1", "h2", "h3", "h4", "h5", "h6", "div", "figcaption", "dt", "dd", "text",
          "summary", "caption", "header", "footer", "section", "article", "nav", "ul", "ol", "table", "tr",
          "blockquote", "pre", "figure", "main", "aside", "title", "dl", "body", "html", "head", "svg", "g"}
_VOID = {"br", "img", "hr", "meta", "link", "input", "source", "wbr", "col", "area", "base", "embed", "param",
         "track", "circle", "rect", "line", "path", "polyline", "polygon", "ellipse", "stop", "use"}
_PRIVACY_ATTRS = {"alt", "title", "href", "aria-label", "content", "data-zy-title", "placeholder", "value", "download"}
_AREA_TAGS = {"header": "标题区", "footer": "页脚", "nav": "目录", "title": "网页标题"}


@dataclass
class _El:
    tag: str
    skip: bool
    area: str | None
    sources: str | None


class _Parser(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.stack: list[_El] = []
        self.buf: list[tuple[str, bool]] = []
        self.items: list[Item] = []

    def _area(self) -> str:
        return next((e.area for e in reversed(self.stack) if e.area), "正文")

    def _sources(self) -> str:
        return next((e.sources for e in reversed(self.stack) if e.sources), "")

    def _skipped(self) -> bool:
        return any(e.skip for e in self.stack)

    def flush(self):
        if not self.buf:
            return
        vis = " ".join("".join(t for t, s in self.buf if not s).split())
        full = " ".join("".join(t for t, _ in self.buf).split())
        self.buf = []
        if full:
            self.items.append(Item(self._area(), vis, full, self._sources()))

    def _attrs(self, attrs):
        for k, v in attrs:
            if k in _PRIVACY_ATTRS and v and not v.startswith("data:"):
                self.items.append(Item(self._area(), "", v, self._sources(), "attr"))

    def handle_starttag(self, tag, attrs):
        d = dict(attrs)
        if tag in _BLOCK:
            self.flush()
        if tag in _VOID:
            self._attrs(attrs)
            return
        skip = SKIP_ATTR in d or tag in ("script", "style", "title")
        area = d.get("data-zy-title") if tag == "section" else _AREA_TAGS.get(tag)
        self.stack.append(_El(tag, skip, area, d.get("data-zy-sources") if tag == "section" else None))
        self._attrs(attrs)

    def handle_startendtag(self, tag, attrs):
        if tag in _BLOCK:
            self.flush()
        self._attrs(attrs)

    def handle_endtag(self, tag):
        if tag in _VOID or not any(e.tag == tag for e in self.stack):
            return
        if tag in _BLOCK:
            self.flush()
        while self.stack:
            if self.stack.pop().tag == tag:
                break

    def handle_data(self, data):
        if self.stack and self.stack[-1].tag == "style":
            return
        self.buf.append((data, self._skipped()))

    def handle_comment(self, data):
        if data.strip():
            self.items.append(Item(self._area(), "", data.strip(), self._sources(), "comment"))


def html_items(html_text: str) -> list[Item]:
    p = _Parser()
    p.feed(html_text)
    p.close()
    p.flush()
    return p.items


def numbers_in(text: str) -> list[tuple[str, bool]]:
    blanked = text
    for rx in _BLANKS:
        blanked = rx.sub(lambda m: " " * len(m.group()), blanked)
    out = []
    for m in _NUM.finditer(blanked):
        s = m.group(1)
        if "." not in s and (int(s) <= 10 or (1900 <= int(s) <= 2100 and not m.group(2))):
            continue  # 序号、篇数这类小整数和年份不逐个核对
        out.append((s, bool(m.group(2))))
    return out


def _loc_text(locs: list[tuple[str, int]], prefer: list[str]) -> str:
    ranked = sorted(locs, key=lambda l: (not any(p and p in l[0] for p in prefer), l[0], l[1]))
    shown = [f"{rel} 第 {ln} 行" for rel, ln in ranked[:2]]
    more = f" 等 {len(locs)} 处" if len(locs) > 2 else ""
    return "；".join(shown) + more


def check(html_text: str, docs: list[Doc]) -> list[Hit]:
    corpus = Corpus(docs)
    rels = [d.rel for d in docs]
    hits: list[Hit] = []
    seen = set()
    for it in html_items(html_text):
        if it.kind != "text" or not it.text:
            continue
        prefer = [r for r in rels if r in it.sources or Path(r).name in it.sources]
        for s, pct in numbers_in(it.text):
            key = (it.area, s, it.text)
            if key in seen:
                continue
            seen.add(key)
            status, locs = corpus.find(s, pct)
            h = Hit(it.area, s + ("%" if pct else ""), pct, it.text if len(it.text) <= 60 else it.text[:58] + "…")
            h.status = status or "未找到"
            h.where = _loc_text(locs, prefer) if locs else ""
            hits.append(h)
    return hits


def _cell(s: str) -> str:
    return s.replace("|", "／").replace("\n", " ")


def checklist_markdown(html_name: str, hits: list[Hit], privacy_lines: list[str], privacy_count: int,
                       chart_notes: list[str], warnings: list[str], manual: list[str], generated: str) -> str:
    missing = [h for h in hits if h.status == "未找到"]
    found = [h for h in hits if h.status != "未找到"]
    lines = [
        f"# 核对清单 · {html_name}",
        "",
        f"生成时间：{generated}",
        "",
        (f"- 数字：网页里共有 {len(hits)} 处数字，**{len(missing)} 处没在材料里找到，需要你确认**；{len(found)} 处在材料或计算记录里找到了出处。"
         if missing else f"- 数字：网页里共有 {len(hits)} 处数字，0 处没在材料里找到，全部在材料或计算记录里找到了出处。")
        + "（0～10 的整数、年份、日期、DOI 和样品编号不逐个核对。）",
        f"- 隐私：{'**发现 ' + str(privacy_count) + ' 处需要处理**，公开发布前必须改掉' if privacy_count else '没有发现需要处理的个人信息'}。",
        "",
        "## 一、需要你确认的数字",
        "",
    ]
    if missing:
        lines += ["| 区块 | 数字 | 所在句子 | 怎么处理 |", "|---|---|---|---|"]
        for h in missing:
            lines.append(f"| {_cell(h.area)} | {h.number} | {_cell(h.context)} | 材料里没有这个数。如果是自己算的，用 stats 算出来；如果说不清来源，请删掉或改正 |")
    else:
        lines.append("没有。网页里的数字都能在材料里找到出处。")
    lines += ["", "## 二、隐私扫描", ""] + privacy_lines
    lines += ["", "## 三、已找到出处的数字", "",
              "「一致」只说明材料里出现过这个数，请顺手点开位置，确认说的是同一件事。", ""]
    if found:
        lines += ["| 区块 | 数字 | 所在句子 | 结论 | 出处 |", "|---|---|---|---|---|"]
        for h in found:
            lines.append(f"| {_cell(h.area)} | {h.number} | {_cell(h.context)} | {h.status} | {_cell(h.where)} |")
    else:
        lines.append("无。")
    lines += ["", "## 四、图表数据来源", ""]
    lines += [f"- {n}" for n in chart_notes] if chart_notes else ["本份网页没有数据图表（或这是复核，图表来源见首次生成时的核对清单）。"]
    lines += ["", "## 五、提醒", ""]
    lines += [f"- {w}" for w in warnings] if warnings else ["没有。"]
    lines += ["", "## 六、还需要你自己看一眼的", ""]
    lines += [f"- [ ] {m}" for m in manual]
    return "\n".join(lines) + "\n"
