"""数字核对：PPT 里出现的每个数字，到原始材料、论文原文和计算记录里找出处。

开题、答辩两个技能共用，比 report-ppt 的版本多认图表公式编号、文献序号、章节号。
源文件在 _shared/deck_numcheck.py，打包时复制进技能的 scripts/，不要在技能里单独改。
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from decimal import ROUND_HALF_EVEN, ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path

from materials import Doc

SKIP_SHAPE_PREFIX = "zy-skip"

_BLANKS = [
    re.compile(r"\d{4}\s*[-/.年]\s*\d{1,2}(?:\s*[-/.月]\s*\d{1,2}\s*日?)?"),  # 2026-09-29 / 2026年9月
    re.compile(r"\d{1,2}\s*月\s*\d{1,2}\s*日?"),
    re.compile(r"(?<![\d.])\d{1,2}/\d{1,2}(?![\d/])"),  # 9/24
    re.compile(r"\d{1,2}:\d{2}"),
    re.compile(r"[A-Za-z][A-Za-z0-9_\-]*\d[A-Za-z0-9_\-]*"),  # B3-08、Zhang2025 等编号
    re.compile(r"[图表式](?:\s*\d+(?:[-.．]\d+)*)"),  # 图 3-2、表 4.1
    re.compile(r"(?:Fig\.?|Figure|Table|Eq\.?)\s*\d+(?:[-.]\d+)*", re.I),
    re.compile(r"[\[［【〔]\s*\d+(?:\s*[-–,，、]\s*\d+)*\s*[\]］】〕]"),  # 文献序号 [12]、[3-5]
    re.compile(r"第\s*\d+\s*[章节条页卷期部篇]"),
    re.compile(r"\(\s*\d+[-.]\d+\s*\)"),  # 公式编号 (3-1)
    re.compile(r"(?:P|p|pp)\.?\s*\d+(?:\s*[-–]\s*\d+)?"),  # 页码 p.25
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
    page: int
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

    def find(self, s: str, percent: bool, prefer: list[str]) -> tuple[str, list[tuple[str, int]]]:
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


def slide_items(pptx_path: Path) -> list[tuple[int, str, str]]:
    """[(页码, 段落文本, 备注全文)]，跳过页脚、页码等装饰文字。"""
    from pptx import Presentation

    out = []
    for i, slide in enumerate(Presentation(str(pptx_path)).slides, 1):
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        texts: list[str] = []
        for shape in slide.shapes:
            _collect(shape, texts)
        out.extend((i, t, notes) for t in texts)
        if not texts and notes:
            out.append((i, "", notes))
    return out


def _collect(shape, texts: list[str]):
    if shape.name.startswith(SKIP_SHAPE_PREFIX):
        return
    if shape.shape_type == 6:
        for s in shape.shapes:
            _collect(s, texts)
        return
    if shape.has_text_frame:
        texts.extend(p.text.strip() for p in shape.text_frame.paragraphs if p.text.strip())
    if getattr(shape, "has_table", False) and shape.has_table:
        for row in shape.table.rows:
            for c in row.cells:
                if c.text.strip():
                    texts.append(c.text.strip())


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


def check(pptx_path: Path, docs: list[Doc]) -> list[Hit]:
    corpus = Corpus(docs)
    rels = [d.rel for d in docs]
    hits: list[Hit] = []
    seen = set()
    for page, text, notes in slide_items(pptx_path):
        prefer = [r for r in rels if r in notes or Path(r).name in notes]
        for s, pct in numbers_in(text):
            key = (page, s, text)
            if key in seen:
                continue
            seen.add(key)
            status, locs = corpus.find(s, pct, prefer)
            h = Hit(page, s + ("%" if pct else ""), pct, text if len(text) <= 60 else text[:58] + "…")
            h.status = status or "未找到"
            h.where = _loc_text(locs, prefer) if locs else ""
            hits.append(h)
    # 讲稿和备注里的数字一样要讲出口，也核对；「依据：」那行是文件名，不算
    done = set()
    for page, _, notes in slide_items(pptx_path):
        if page in done or not notes:
            continue
        done.add(page)
        prefer = [r for r in rels if r in notes or Path(r).name in notes]
        for line in notes.splitlines():
            if line.startswith("依据：") or line.startswith("讲稿时长"):
                continue
            for s, pct in numbers_in(line):
                status, locs = corpus.find(s, pct, prefer)
                short = line.lstrip("· ").strip()
                h = Hit(page, s + ("%" if pct else ""), pct, "（备注）" + (short if len(short) <= 56 else short[:54] + "…"))
                h.status = status or "未找到"
                h.where = _loc_text(locs, prefer) if locs else ""
                hits.append(h)
    return hits


def _cell(s: str) -> str:
    return s.replace("|", "／").replace("\n", " ")


def checklist_markdown(pptx_name: str, hits: list[Hit], chart_notes: list[str], layout_warnings: list[str],
                       manual: list[str], generated: str) -> str:
    missing = [h for h in hits if h.status == "未找到"]
    found = [h for h in hits if h.status != "未找到"]
    lines = [
        f"# 核对清单 · {pptx_name}",
        "",
        f"生成时间：{generated}",
        "",
        f"PPT 里共有 {len(hits)} 处数字：**{len(missing)} 处没在材料里找到，需要你确认**；{len(found)} 处在材料或计算记录里找到了出处。"
        "（0～10 的整数、年份、日期、样品编号、图表公式编号、文献序号不逐个核对；公式图片里的数字要自己看。）",
        "",
        "## 一、需要你确认的数字",
        "",
    ]
    if missing:
        lines += ["| 页 | 数字 | 所在句子 | 怎么处理 |", "|---|---|---|---|"]
        for h in missing:
            lines.append(f"| {h.page} | {h.number} | {_cell(h.context)} | 材料里没有这个数。如果是自己算的，补进计算记录；如果说不清来源，请删掉或改正 |")
    else:
        lines.append("没有。PPT 里的数字都能在材料里找到出处。")
    lines += ["", "## 二、已找到出处的数字", "",
              "「一致」只说明材料里出现过这个数，请顺手点开位置，确认说的是同一件事。", ""]
    if found:
        lines += ["| 页 | 数字 | 所在句子 | 结论 | 出处 |", "|---|---|---|---|---|"]
        for h in found:
            lines.append(f"| {h.page} | {h.number} | {_cell(h.context)} | {h.status} | {_cell(h.where)} |")
    else:
        lines.append("无。")
    lines += ["", "## 三、图表数据来源", ""]
    lines += [f"- {n}" for n in chart_notes] if chart_notes else ["本份 PPT 没有数据图表。"]
    lines += ["", "## 四、排版提醒", ""]
    lines += [f"- {w}" for w in layout_warnings] if layout_warnings else ["没有发现文字超出版面的页。"]
    lines += ["", "## 五、还需要你自己看一眼的", ""]
    lines += [f"- [ ] {m}" for m in manual]
    return "\n".join(lines) + "\n"
