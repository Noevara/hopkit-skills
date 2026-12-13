"""生成 Word：A4，标题黑体，正文宋体小四、1.5 倍行距，【待填写】标黄，正文里不带任何出处标记。"""

from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from wr_check import PLACEHOLDER, REVIEW_SECTION, Draft, _NONE

CN_NUM = "一二三四五六七八九十"
BODY, BODY_PT = "宋体", 12  # 小四
HEAD, HEAD_PT = "黑体", 14  # 四号
TITLE_PT = 18  # 小二
LATIN = "Times New Roman"


def _num_cn(i: int) -> str:
    if i <= 10:
        return CN_NUM[i - 1]
    return ("" if i < 20 else CN_NUM[i // 10 - 1]) + "十" + (CN_NUM[i % 10 - 1] if i % 10 else "")


def plain(s: str) -> str:
    """去掉 Markdown 的加粗、斜体、行内代码记号。"""
    s = re.sub(r"\*\*(.+?)\*\*|__(.+?)__", lambda m: m[1] or m[2], s)
    s = re.sub(r"(?<![*\w])\*(?!\s)(.+?)(?<!\s)\*(?!\*)", r"\1", s)
    s = re.sub(r"`([^`]*)`", r"\1", s)
    return s.strip()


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


def _para_fmt(p, before=0, after=0, first_indent=None, left=None, align=None, line=1.5):
    f = p.paragraph_format
    f.space_before, f.space_after = Pt(before), Pt(after)
    f.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    f.line_spacing = line
    if first_indent is not None:
        f.first_line_indent = first_indent
    if left is not None:
        f.left_indent = left
    if align is not None:
        p.alignment = align


def _runs(p, text: str, cn=BODY, size=BODY_PT, bold=False):
    """写文字；【待填写】标黄。"""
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


def _cell(cell, text, bold=False, align=None):
    cell.text = ""
    p = cell.paragraphs[0]
    _para_fmt(p, line=1.25, align=align)
    _runs(p, text, BODY, 10.5, bold)


def _borders(tbl):
    tblPr = tbl._element.tblPr
    b = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{side}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:color"), "000000")
        b.append(e)
    tblPr.append(b)


def build_docx(draft: Draft, mat: dict, out: Path) -> None:
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin = sec.bottom_margin = Cm(2.54)
    sec.left_margin = sec.right_margin = Cm(3.0)
    _page_number(sec)
    st = doc.styles["Normal"]
    st.font.name, st.font.size = LATIN, Pt(BODY_PT)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), BODY)

    title = plain(draft.title) or f"{mat['名称']}（{mat['时间范围']['写法']}）"
    p = doc.add_paragraph()
    _para_fmt(p, after=6, align=WD_ALIGN_PARAGRAPH.CENTER)
    _runs(p, title, HEAD, TITLE_PT, True)

    name = draft.name or "【待填写】"
    p = doc.add_paragraph()
    _para_fmt(p, after=12, align=WD_ALIGN_PARAGRAPH.CENTER)
    _runs(p, f"汇报人：{plain(name)}　　时间：{mat['时间范围']['写法']}", BODY, BODY_PT)
    for _, h in draft.header:
        if h.startswith(">") or re.match(r"^\s*(?:[-*]\s*)?(?:姓名|汇报人|报告人)\s*[：:]", h):
            continue
        p = doc.add_paragraph()
        _para_fmt(p, align=WD_ALIGN_PARAGRAPH.CENTER)
        _runs(p, plain(re.sub(r"^[-*]\s+", "", h)), BODY, BODY_PT)

    plans = {x["编号"]: x for x in ((mat.get("上期") or {}).get("计划") or [])}
    by_sec: dict[str, list] = {}
    for it in draft.items:
        by_sec.setdefault(it.section, []).append(it)

    for k, (sname, _) in enumerate(draft.sections, 1):
        p = doc.add_paragraph()
        _para_fmt(p, before=12, after=6)
        _runs(p, f"{_num_cn(k)}、{sname}", HEAD, HEAD_PT, True)
        items = by_sec.get(sname, [])
        if sname == REVIEW_SECTION and items:
            tbl = doc.add_table(rows=1, cols=3)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            _borders(tbl)
            for c, h in zip(tbl.rows[0].cells, ("上期计划", "完成情况", "说明")):
                _cell(c, h, True, WD_ALIGN_PARAGRAPH.CENTER)
            for it in items:
                if not it.plan:
                    continue
                row = tbl.add_row().cells
                _cell(row[0], plain(plans.get(it.plan, {}).get("计划", it.plan)))
                _cell(row[1], it.status or "【待填写】", align=WD_ALIGN_PARAGRAPH.CENTER)
                _cell(row[2], plain(it.text) or "—")
            tbl.autofit = False
            widths = (Cm(5.6), Cm(2.4), Cm(7.0))
            for col, w in zip(tbl.columns, widths):
                col.width = w
            for row in tbl.rows:
                for c, w in zip(row.cells, widths):
                    c.width = w
            continue
        # 按小标题分组
        n, cur_sub = 0, None
        only_none = len(items) == 1 and _NONE.match(items[0].text)
        for it in items:
            if it.sub and it.sub != cur_sub:
                cur_sub = it.sub
                n = 0
                p = doc.add_paragraph()
                _para_fmt(p, before=6)
                _runs(p, plain(it.sub), BODY, BODY_PT, True)
            text = plain(it.text)
            p = doc.add_paragraph()
            if only_none:
                _para_fmt(p, first_indent=Pt(BODY_PT * 2))
                _runs(p, text.rstrip("。") + "。")
                continue
            if it.level >= 2:
                _para_fmt(p, left=Pt(BODY_PT * 4), first_indent=Pt(-BODY_PT))
                _runs(p, "· " + text)
            else:
                n += 1
                _para_fmt(p, left=Pt(BODY_PT * 2), first_indent=Pt(-BODY_PT * 1.5))
                _runs(p, f"{n}. {text}")
    doc.save(str(out))
