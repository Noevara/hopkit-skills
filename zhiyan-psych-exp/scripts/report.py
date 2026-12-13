"""Word 报告：三线表、带斜体统计符号的段落、数字格式（中文期刊 / APA）。"""
from __future__ import annotations

import math
import re

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

MINUS = "−"


class Fmt:
    def __init__(self, style: str):
        self.apa = style.upper().startswith("APA")

    def num(self, x, d=2) -> str:
        if x is None or (isinstance(x, float) and (math.isnan(x) or math.isinf(x))):
            return "—"
        s = f"{x:.{d}f}"
        if float(s) == 0:
            s = s.lstrip("-")
        return s.replace("-", MINUS)

    def bnum(self, x, d=2) -> str:
        """取值不超过 1 的量（p、r、α、β）：APA 去掉前导 0。"""
        s = self.num(x, d)
        if self.apa:
            s = re.sub(r"^(−?)0\.", r"\1.", s)
        return s

    def p(self, p) -> str:
        if p is None or (isinstance(p, float) and math.isnan(p)):
            return "«p» = —"
        if p < 0.001:
            return "«p» < " + ("." if self.apa else "0.") + "001"
        return "«p» = " + self.bnum(p, 3)

    def pcell(self, p) -> str:
        if p is None or (isinstance(p, float) and math.isnan(p)):
            return "—"
        if p < 0.001:
            return "< " + ("." if self.apa else "0.") + "001"
        return self.bnum(p, 3)

    @staticmethod
    def stars(p) -> str:
        if p is None or (isinstance(p, float) and math.isnan(p)):
            return ""
        return "***" if p < 0.001 else "**" if p < 0.01 else "*" if p < 0.05 else ""

    def pct(self, x, d=2) -> str:
        return self.num(x, d) + "%"

    def ci(self, lo, hi, d=2) -> str:
        return f"[{self.num(lo, d)}, {self.num(hi, d)}]"

    def star_note(self) -> str:
        z = "." if self.apa else "0."
        return f"*«p» < {z}05，**«p» < {z}01，***«p» < {z}001。"


def _set_font(run, size=None, bold=None, italic=None, east="宋体", latin="Times New Roman"):
    run.font.name = latin
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.append(rf)
    rf.set(qn("w:eastAsia"), east)
    rf.set(qn("w:ascii"), latin)
    rf.set(qn("w:hAnsi"), latin)
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic


def add_rich(par, text, size=None, bold=None, east="宋体"):
    """«x» 内的文字设为斜体（统计符号），^a 设为上标（表注标记），_{x} 设为下标（如 η²_{p}）。"""
    for i, seg in enumerate(re.split(r"«|»", text)):
        if not seg:
            continue
        for j, part in enumerate(re.split(r"(\^[a-z]+|_\{[^}]*\})", seg)):
            if not part:
                continue
            sup = j % 2 == 1 and part.startswith("^")
            sub = j % 2 == 1 and part.startswith("_{")
            r = par.add_run(part[1:] if sup else part[2:-1] if sub else part)
            _set_font(r, size=size, bold=bold, italic=(i % 2 == 1) or None, east=east)
            if sup:
                r.font.superscript = True
            if sub:
                r.font.subscript = True
    return par


_EDGES = ["top", "left", "bottom", "right", "insideH", "insideV"]
_TCPR_AFTER_BORDERS = ["shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark"]


def _border(cell, edge, sz):
    """设单元格某条边；同一条边重复设置时覆盖，子元素保持 schema 顺序。"""
    tcPr = cell._tc.get_or_add_tcPr()
    b = tcPr.find(qn("w:tcBorders"))
    if b is None:
        b = OxmlElement("w:tcBorders")
        nxt = next((tcPr.find(qn(f"w:{t}")) for t in _TCPR_AFTER_BORDERS if tcPr.find(qn(f"w:{t}")) is not None), None)
        if nxt is not None:
            nxt.addprevious(b)
        else:
            tcPr.append(b)
    old = b.find(qn(f"w:{edge}"))
    if old is not None:
        b.remove(old)
    e = OxmlElement(f"w:{edge}")
    e.set(qn("w:val"), "single" if sz else "nil")
    if sz:
        e.set(qn("w:sz"), str(sz))
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), "000000")
    pos = _EDGES.index(edge)
    for later in _EDGES[pos + 1:]:
        el = b.find(qn(f"w:{later}"))
        if el is not None:
            el.addprevious(e)
            return
    b.append(e)


def _cm(text) -> float:
    """按 10.5 磅字估算单行显示所需宽度（厘米），含单元格左右边距。"""
    s = re.sub(r"[«»]", "", str(text or ""))
    s = re.sub(r"\^[a-z]+", "", s)
    s = re.sub(r"_\{([^}]*)\}", r"\1", s)
    cjk = sum(1 for ch in s if ord(ch) > 0x2E80)
    return (len(s) - cjk) * 0.19 + cjk * 0.39 + 0.45


def _auto_widths(heads, rows, ncol, spans, total=16.0, cap=6.5, scale=1.0) -> list[float]:
    spanned = {k for a, b in spans for k in range(a, b + 1)}
    cm = []
    for ci in range(ncol):
        cells = [r[ci] if ci < len(r) else "" for r in heads[1:] + rows]
        if not (len(heads) > 1 and ci in spanned):
            cells.append(heads[0][ci])
        cm.append(min(max([_cm(c) * scale for c in cells] + [1.3 * scale]), cap))
    for a, b in spans:
        head_need = _cm(heads[0][a]) * scale
        have = sum(cm[a:b + 1])
        if have < head_need:
            for k in range(a, b + 1):
                cm[k] *= head_need / have
    need = list(cm)
    s = sum(cm)
    if s > total:
        short = [i for i, n in enumerate(need) if n <= 3.2]
        rest = total - sum(cm[i] for i in short)
        long_ = [i for i in range(ncol) if i not in short]
        if long_ and rest >= 2.5 * len(long_):
            k = rest / sum(cm[i] for i in long_)
            cm = [w * k if i in long_ else w for i, w in enumerate(cm)]
        else:
            cm = [w * total / s for w in cm]
    return cm


class Report:
    def __init__(self, style: str, body_size: float = 12):
        self.f = Fmt(style)
        self.doc = Document()
        self.body = body_size
        self.n_table = 0
        self.n_fig = 0
        sec = self.doc.sections[0]
        from docx.shared import Cm
        sec.left_margin = sec.right_margin = Cm(2.5)
        sec.top_margin = sec.bottom_margin = Cm(2.5)
        st = self.doc.styles["Normal"]
        st.font.name = "Times New Roman"
        st.font.size = Pt(body_size)
        st.element.get_or_add_rPr()
        rf = st.element.rPr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts")
            st.element.rPr.append(rf)
        rf.set(qn("w:eastAsia"), "宋体")
        st.paragraph_format.line_spacing = 1.5
        st.paragraph_format.space_after = Pt(0)

    def title(self, text, sub=None):
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_rich(p, text, size=16, bold=True, east="黑体")
        if sub:
            p = self.doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            add_rich(p, sub, size=10.5)

    def heading(self, text, level=1):
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(12 if level == 1 else 6)
        p.paragraph_format.space_after = Pt(6 if level == 1 else 3)
        add_rich(p, text, size=14 if level == 1 else 12, bold=True, east="黑体")

    def para(self, text, indent=True, size=None):
        p = self.doc.add_paragraph()
        if indent:
            p.paragraph_format.first_line_indent = Pt((size or self.body) * 2)
        add_rich(p, text, size=size)
        return p

    def bullet(self, text):
        p = self.doc.add_paragraph()
        p.paragraph_format.left_indent = Pt(self.body * 2)
        add_rich(p, "• " + text, size=self.body)

    def table(self, title, header, rows, note=None, first_left=True, widths=None, header2=None, size=10.5):
        """三线表。header2：第二行表头（多层表头时），header 里用 None 表示与左侧合并。size：表内字号，列多的表用 9。"""
        self.n_table += 1
        f = self.f
        cap = self.doc.add_paragraph()
        cap.paragraph_format.space_before = Pt(9)
        cap.paragraph_format.keep_with_next = True
        cap.paragraph_format.line_spacing = 1.2
        if f.apa:
            add_rich(cap, f"表 {self.n_table}", size=10.5, bold=True, east="黑体")
            cap2 = self.doc.add_paragraph()
            cap2.paragraph_format.keep_with_next = True
            cap2.paragraph_format.line_spacing = 1.2
            add_rich(cap2, "«" + title + "»", size=10.5)
        else:
            cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            add_rich(cap, f"表 {self.n_table}　{title}", size=10.5, bold=True, east="黑体")
        heads = [header] + ([header2] if header2 else [])
        ncol = len(header)
        t = self.doc.add_table(rows=len(heads) + len(rows), cols=ncol)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        tblPr = t._tbl.tblPr
        bd = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            e = OxmlElement(f"w:{edge}")
            e.set(qn("w:val"), "nil")
            bd.append(e)
        nxt = next((tblPr.find(qn(f"w:{n}")) for n in ("shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption")
                    if tblPr.find(qn(f"w:{n}")) is not None), None)
        if nxt is not None:
            nxt.addprevious(bd)
        else:
            tblPr.append(bd)
        for ri, row in enumerate(heads + rows):
            for ci in range(ncol):
                val = row[ci] if ci < len(row) else ""
                cell = t.cell(ri, ci)
                p = cell.paragraphs[0]
                p.paragraph_format.line_spacing = 1.15
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if (ci == 0 and first_left and ri >= len(heads)) else WD_ALIGN_PARAGRAPH.CENTER
                if val is not None:
                    add_rich(p, str(val), size=size)
        # 第一行表头里写 None 的格子与左侧合并（只做横向合并）
        spans = []
        if header2:
            ci = 0
            while ci < ncol:
                cj = ci
                while cj + 1 < ncol and header[cj + 1] is None:
                    cj += 1
                if cj > ci:
                    spans.append((ci, cj))
                ci = cj + 1
        last = len(heads) + len(rows) - 1
        for ci in range(ncol):
            _border(t.cell(0, ci), "top", 12)
            _border(t.cell(len(heads) - 1, ci), "bottom", 6)
            _border(t.cell(last, ci), "bottom", 12)
        for ci, cj in spans:
            for k in range(ci, cj + 1):
                _border(t.cell(0, k), "bottom", 4)
        if not widths:
            widths = _auto_widths(heads, rows, ncol, spans, scale=size / 10.5)
        from docx.shared import Cm
        t.autofit = False
        for ci, w in enumerate(widths):
            t.columns[ci].width = Cm(w)
            for r in t.rows:
                r.cells[ci].width = Cm(w)
        for ci, cj in spans:
            t.cell(0, ci).merge(t.cell(0, cj))
        if note:
            p = self.doc.add_paragraph()
            p.paragraph_format.line_spacing = 1.2
            p.paragraph_format.space_after = Pt(6)
            add_rich(p, ("«注». " if f.apa else "注：") + note, size=9)
        else:
            self.doc.add_paragraph().paragraph_format.line_spacing = 1.0

    def figure(self, path, title, note=None, width_cm=None):
        """插图。中文期刊：图在上、图题在图下居中；APA：「图 n」和斜体图题在图上方。"""
        from docx.shared import Cm
        self.n_fig += 1
        f = self.f
        if f.apa:
            cap = self.doc.add_paragraph()
            cap.paragraph_format.space_before = Pt(9)
            cap.paragraph_format.keep_with_next = True
            add_rich(cap, f"图 {self.n_fig}", size=10.5, bold=True, east="黑体")
            cap2 = self.doc.add_paragraph()
            cap2.paragraph_format.keep_with_next = True
            add_rich(cap2, "«" + title + "»", size=10.5)
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.keep_with_next = True
        if width_cm is None:
            try:
                from PIL import Image
                with Image.open(path) as im:
                    dpi = (im.info.get("dpi") or (300, 300))[0] or 300
                    width_cm = min(14.5, im.size[0] / float(dpi) * 2.54)
            except Exception:
                width_cm = 13.5
        p.add_run().add_picture(str(path), width=Cm(width_cm))
        if not f.apa:
            cap = self.doc.add_paragraph()
            cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cap.paragraph_format.line_spacing = 1.2
            add_rich(cap, f"图 {self.n_fig}　{title}", size=10.5, bold=True, east="黑体")
        if note:
            q = self.doc.add_paragraph()
            q.paragraph_format.line_spacing = 1.2
            q.paragraph_format.space_after = Pt(6)
            add_rich(q, ("«注». " if f.apa else "注：") + note, size=9)

    def save(self, path):
        self.doc.save(path)
