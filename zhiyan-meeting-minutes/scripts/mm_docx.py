"""纪要 Word：A4，标题黑体小二，正文宋体小四、1.5 倍行距，待办做成表格，出处标记去掉，【待…】标黄。"""

from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from mm_check import PLACEHOLDER, SECTIONS, TAG, Draft

CN = "一二三四五六七八九十"
BODY, BODY_PT = "宋体", 12
HEAD, HEAD_PT = "黑体", 14
TITLE_PT = 18
LATIN = "Times New Roman"


def _cn(i: int) -> str:
    return CN[i - 1] if i <= 10 else ("" if i < 20 else CN[i // 10 - 1]) + "十" + (CN[i % 10 - 1] if i % 10 else "")


def plain(s: str) -> str:
    s = TAG.sub("", s)
    s = re.sub(r"\*\*(.+?)\*\*|__(.+?)__", lambda m: m[1] or m[2], s)
    s = re.sub(r"`([^`]*)`", r"\1", s)
    return re.sub(r"\s+([，。；：、）])", r"\1", s).strip()


def _end(s: str) -> str:
    return s if not s or s[-1] in "。！？；：…）)" or PLACEHOLDER.search(s[-6:]) else s + "。"


def _fonts(run, cn: str, size: float, bold: bool = False):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = LATIN
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for k in ("w:ascii", "w:hAnsi", "w:cs"):
        rf.set(qn(k), LATIN)
    rf.set(qn("w:eastAsia"), cn)


def _fmt(p, before=0, after=0, first=None, left=None, align=None, line=1.5, keep=False):
    f = p.paragraph_format
    f.keep_with_next = keep
    f.space_before, f.space_after = Pt(before), Pt(after)
    f.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    f.line_spacing = line
    if first is not None:
        f.first_line_indent = first
    if left is not None:
        f.left_indent = left
    if align is not None:
        p.alignment = align


def _runs(p, text: str, cn=BODY, size=BODY_PT, bold=False):
    pos = 0
    for m in PLACEHOLDER.finditer(text):
        if m.start() > pos:
            _fonts(p.add_run(text[pos:m.start()]), cn, size, bold)
        r = p.add_run(m.group())
        _fonts(r, cn, size, bold)
        r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        pos = m.end()
    if pos < len(text):
        _fonts(p.add_run(text[pos:]), cn, size, bold)


def _page_number(section):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for kind, txt in (("begin", None), (None, "PAGE"), ("end", None)):
        r = p.add_run()
        _fonts(r, BODY, 10.5)
        if kind:
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), kind)
            r._element.append(fc)
        else:
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = txt
            r._element.append(it)


def _cell(cell, text, bold=False, align=None, shade=False):
    cell.text = ""
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    p = cell.paragraphs[0]
    _fmt(p, line=1.25, align=align)
    _runs(p, text, BODY, 10.5, bold)
    if shade:
        tcPr = cell._element.get_or_add_tcPr()
        sh = OxmlElement("w:shd")
        sh.set(qn("w:val"), "clear")
        sh.set(qn("w:fill"), "E7E6E6")
        tcPr.append(sh)


def _borders(tbl):
    b = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{side}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:color"), "000000")
        b.append(e)
    tbl._element.tblPr.append(b)


def build_docx(d: Draft, out: Path) -> None:
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin = sec.bottom_margin = Cm(2.54)
    sec.left_margin = sec.right_margin = Cm(3.0)
    _page_number(sec)
    indent = Pt(BODY_PT * 2)

    p = doc.add_paragraph()
    _fmt(p, after=12, align=WD_ALIGN_PARAGRAPH.CENTER)
    _runs(p, plain(d.title) or "会议纪要", HEAD, TITLE_PT, True)

    for k, v in d.header:
        p = doc.add_paragraph()
        _fmt(p)
        _runs(p, f"{k}：", BODY, BODY_PT, True)
        _runs(p, plain(v) or "【待填写】")

    order = [s for s in d.sections if s in SECTIONS] + [s for s in d.sections if s not in SECTIONS]
    for n, s in enumerate(order, 1):
        items = [i for i in d.items if i.section == s]
        p = doc.add_paragraph()
        _fmt(p, before=12, after=6, keep=True)
        _runs(p, f"{_cn(n)}、{s}", HEAD, HEAD_PT, True)
        if not items or all(i.is_none for i in items):
            p = doc.add_paragraph()
            _fmt(p, first=indent)
            _runs(p, "无。")
            continue

        if s == "待办任务":
            rows = [i for i in items if not i.is_none]
            tbl = doc.add_table(rows=1 + len(rows), cols=4)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            tbl.autofit = False
            _borders(tbl)
            cols = (("序号", 1.3), ("任务内容", 8.0), ("负责人", 2.8), ("截止时间", 2.9))
            for g, (_, wd) in zip(tbl._tbl.tblGrid.findall(qn("w:gridCol")), cols):
                g.set(qn("w:w"), str(int(Cm(wd).twips)))
            for c, (h, wd) in enumerate(cols):
                _cell(tbl.rows[0].cells[c], h, True, WD_ALIGN_PARAGRAPH.CENTER, shade=True)
                for r in tbl.rows:
                    r.cells[c].width = Cm(wd)
            trPr = tbl.rows[0]._tr.get_or_add_trPr()
            hdr = OxmlElement("w:tblHeader")
            hdr.set(qn("w:val"), "true")
            trPr.append(hdr)
            for r in tbl.rows[:-1]:
                for c in r.cells:
                    c.paragraphs[0].paragraph_format.keep_with_next = True
            for r, it in enumerate(rows, 1):
                cells = tbl.rows[r].cells
                _cell(cells[0], str(r), align=WD_ALIGN_PARAGRAPH.CENTER)
                _cell(cells[1], plain(it.task))
                _cell(cells[2], plain(it.owner or "") or "【待指定】", align=WD_ALIGN_PARAGRAPH.CENTER)
                _cell(cells[3], plain(it.due or "") or "【待确定】", align=WD_ALIGN_PARAGRAPH.CENTER)
            continue

        topic, k = None, 0
        for it in items:
            if it.is_none:
                continue
            if it.topic and it.topic != topic:
                topic, k = it.topic, 0
                p = doc.add_paragraph()
                _fmt(p, before=4, first=indent, keep=True)
                idx = [t for t in dict.fromkeys(i.topic for i in items if i.topic)].index(topic) + 1
                _runs(p, f"（{_cn(idx)}）{plain(topic)}", BODY, BODY_PT, True)
            p = doc.add_paragraph()
            if it.level:
                _fmt(p, left=indent * 2)
                _runs(p, "· " + _end(plain(it.text)))
            else:
                k += 1
                _fmt(p, first=indent)
                _runs(p, f"{k}. " + _end(plain(it.text)))
    doc.save(str(out))
