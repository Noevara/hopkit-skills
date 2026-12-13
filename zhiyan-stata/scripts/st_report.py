"""三线表 Word（回归结果）：每次分析追加到同一份「回归结果.docx」，同时在屏幕上打印纯文本表。"""
from __future__ import annotations

import math
import re
from pathlib import Path

import hk_route as hk

APA = False


def num(v, d=2):
    if v is None or (isinstance(v, float) and (math.isnan(v))):
        return "—"
    if isinstance(v, float) and math.isinf(v):
        return "∞"
    s = f"{v:.{d}f}"
    return "0.00" if s in ("-0.00", "-0.000") else s


def pv(p):
    if p is None or (isinstance(p, float) and math.isnan(p)):
        return "—"
    s = "< 0.001" if p < 0.001 else f"{p:.3f}"
    return s.replace("0.", ".", 1) if APA else s


def pw(p):
    """正文里的 p 写法：p < 0.001 / p = 0.023"""
    if p < 0.001:
        return "p < .001" if APA else "p < 0.001"
    return f"p = {pv(p)}"


def nr(v, d=2):
    """APA 下不超过 1 的量（r、β、η²）去掉前导 0"""
    s = num(v, d)
    return s.replace("0.", ".", 1) if APA and abs(v) < 1 else s


def apa(text):
    return re.sub(r"\bp ([<=>]) 0\.", r"p \1 .", text) if APA else text


def star(p):
    """经济学惯例：* p < 0.1，** p < 0.05，*** p < 0.01"""
    if p is None or (isinstance(p, float) and math.isnan(p)):
        return ""
    return "***" if p < 0.01 else "**" if p < 0.05 else "*" if p < 0.1 else ""


def width(s):
    import unicodedata
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


class Report:
    def __init__(self, out_dir, new=False):
        self.dir = Path(out_dir)
        self.dir.mkdir(parents=True, exist_ok=True)
        self.path = self.dir / "回归结果.docx"
        self.new = new or not self.path.exists()
        self.items = []

    def h(self, text):
        self.items.append(("h", text))
        print(f"\n## {text}")

    def p(self, text, draft=False):
        text = apa(text)
        self.items.append(("p", text, draft))
        print(("【结果段落草稿】" if draft else "") + text)

    def img(self, path, caption):
        self.items.append(("img", str(path), caption))
        print(f"图：{path}")

    def table(self, title, head, rows, note=None):
        note = apa(note) if note else note
        self.items.append(("t", title, head, rows, note))
        print(f"\n{title}")
        cols = list(zip(*([head] + rows)))
        ws = [max(width(x) for x in c) for c in cols]

        def line(r):
            return "  ".join(str(x) + " " * (w - width(x)) for x, w in zip(r, ws))
        print(line(head))
        print("-" * (sum(ws) + 2 * (len(ws) - 1)))
        for r in rows:
            print(line(r))
        if note:
            print("注：" + note)

    def save(self):
        from docx import Document
        from docx.enum.table import WD_TABLE_ALIGNMENT
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        from docx.shared import Cm, Pt
        if self.new:
            d = Document()
            s = d.sections[0]
            s.page_width, s.page_height = Cm(21), Cm(29.7)
            s.left_margin = s.right_margin = Cm(2.5)
            st = d.styles["Normal"]
            st.font.name, st.font.size = "Times New Roman", Pt(10.5)
            st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
            st.paragraph_format.line_spacing = 1.5
            for lv in (1, 2):
                hs = d.styles[f"Heading {lv}"]
                hs.font.name, hs.font.size = "Times New Roman", Pt(14 if lv == 1 else 12)
                hs.font.color.rgb = None
                hs.element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
            d.add_heading("回归结果", 1)
        else:
            try:
                d = Document(str(self.path))
            except Exception:  # noqa: BLE001
                raise hk.UserError(f"{self.path.name} 打不开（可能正在 Word 里开着），关掉再来，或者加 --new 另起一份") from None
        nt = sum(1 for t in d.paragraphs if t.text.startswith("表 ") and "  " in t.text)

        def border(tbl_cell, edge, sz):
            tcPr = tbl_cell._tc.get_or_add_tcPr()
            b = tcPr.find(qn("w:tcBorders"))
            if b is None:
                b = OxmlElement("w:tcBorders")
                tcPr.append(b)
            e = OxmlElement(f"w:{edge}")
            for k, v in (("w:val", "single"), ("w:sz", str(sz)), ("w:space", "0"), ("w:color", "000000")):
                e.set(qn(k), v)
            b.append(e)
        for it in self.items:
            if it[0] == "h":
                d.add_heading(it[1], 2)
            elif it[0] == "img":
                d.add_picture(it[1], width=Cm(15))
                d.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
                cap = d.add_paragraph(it[2])
                cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                cap.runs[0].font.size = Pt(9.5)
            elif it[0] == "p":
                para = d.add_paragraph()
                if it[2]:
                    r = para.add_run("【结果段落草稿，核对后再用】")
                    r.font.size = Pt(9)
                para.add_run(it[1])
                para.paragraph_format.first_line_indent = Pt(21)
            else:
                _, title, head, rows, note = it
                nt += 1
                cap = d.add_paragraph(f"表 {nt}  {title}")
                cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                cap.runs[0].bold = True
                cap.paragraph_format.keep_with_next = True
                t = d.add_table(rows=len(rows) + 1, cols=len(head))
                t.alignment = WD_TABLE_ALIGNMENT.CENTER
                tblPr = t._tbl.tblPr
                bd = OxmlElement("w:tblBorders")
                for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
                    e = OxmlElement(f"w:{edge}")
                    e.set(qn("w:val"), "nil")
                    bd.append(e)
                tblPr.append(bd)
                for i, row in enumerate([head] + rows):
                    for j, v in enumerate(row):
                        c = t.cell(i, j)
                        c.text = str(v)
                        pp = c.paragraphs[0]
                        pp.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
                        pp.paragraph_format.line_spacing = 1.15
                        pp.paragraph_format.first_line_indent = Pt(0)
                        for r in pp.runs:
                            r.font.size = Pt(9.5)
                        if i == 0:
                            border(c, "top", 12)
                            border(c, "bottom", 6)
                        if i == len(rows):
                            border(c, "bottom", 12)
                # 列宽按内容长短分配，免得置信区间折行
                ws = [max(width(str(r[j])) for r in [head] + rows) + 2 for j in range(len(head))]
                tot = sum(ws)
                t.autofit = False
                for j, w in enumerate(ws):
                    cw = Cm(max(1.2, 16 * w / tot))
                    t.columns[j].width = cw
                    gc = t._tbl.tblGrid.findall(qn("w:gridCol"))
                    if j < len(gc):
                        gc[j].set(qn("w:w"), str(int(cw.twips)))
                    for i in range(len(rows) + 1):
                        t.cell(i, j).width = cw
                if note:
                    n = d.add_paragraph("注：" + note)
                    n.runs[0].font.size = Pt(9)
                    n.paragraph_format.first_line_indent = Pt(0)
                d.add_paragraph()
        try:
            d.save(str(self.path))
        except PermissionError:
            raise hk.UserError(f"{self.path.name} 存不进去（可能正在 Word 里开着），关掉再来") from None
        print(f"\n已{'写入' if self.new else '追加到'}：{self.path}")
        return self.path
