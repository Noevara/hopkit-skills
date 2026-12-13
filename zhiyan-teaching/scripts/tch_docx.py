"""Word 文件：教学大纲、教案、习题、答案与解析。A4，宋体小四、1.5 倍行距，黑体标题，公式：行内转可编辑文字，单独一行的转图片。"""

from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_COLOR_INDEX, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from tch_math import FormulaError, Renderer, block_of, clip_rich, latex_runs, math_plain, split_inline
from tch_spec import BLANK, LETTERS, PLACEHOLDER, TYPE_ORDER, Course, Exercise, Lesson, choice_letters, judge_word

CN = "一二三四五六七八九十"
BODY, BODY_PT = "宋体", 12
HEAD, HEAD_PT = "黑体", 14
TITLE_PT = 18
SMALL = 10.5
LATIN = "Times New Roman"


def _cn(i: int) -> str:
    return CN[i - 1] if i <= 10 else ("" if i < 20 else CN[i // 10 - 1]) + "十" + (CN[i % 10 - 1] if i % 10 else "")


def _fonts(run, cn: str, size: float, bold: bool = False, italic: bool = False):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = LATIN
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for k in ("w:ascii", "w:hAnsi", "w:cs"):
        rf.set(qn(k), LATIN)
    rf.set(qn("w:eastAsia"), cn)


def _fmt(p, before=0, after=0, first=None, left=None, align=None, line=1.5, keep=False, hanging=None):
    f = p.paragraph_format
    f.keep_with_next = keep
    f.space_before, f.space_after = Pt(before), Pt(after)
    f.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    f.line_spacing = line
    if first is not None:
        f.first_line_indent = first
    if left is not None:
        f.left_indent = left
    if hanging is not None:
        f.left_indent = (left or 0) + hanging
        f.first_line_indent = -hanging
    if align is not None:
        p.alignment = align


class Writer:
    def __init__(self, renderer: Renderer):
        self.renderer = renderer

    def runs(self, p, text: str, cn=BODY, size=BODY_PT, bold=False, color: str | None = None):
        """文字：**加粗**、$行内公式$（可编辑）、【待…】黄色高亮、____ 填空线。"""
        for part in re.split(r"(\*\*.+?\*\*)", text or ""):
            if not part:
                continue
            b = part.startswith("**") and part.endswith("**") and len(part) > 4
            if b:
                part = part[2:-2]
            for kind, v in split_inline(part):
                if kind == "m":
                    try:
                        segs = latex_runs(v)
                    except FormulaError:
                        self._r(p, f"${v}$", cn, size, bold or b, color="C62828")
                        continue
                    for s in segs:
                        r = self._r(p, s.text, cn, size, bold or b or s.bold, italic=s.italic, color=color)
                        if s.script:
                            r.font.superscript = s.script > 0
                            r.font.subscript = s.script < 0
                    continue
                v = v.replace("\\$", "$")
                pos = 0
                for m in PLACEHOLDER.finditer(v):
                    if m.start() > pos:
                        self._plain(p, v[pos:m.start()], cn, size, bold or b, color)
                    r = self._r(p, m.group(), cn, size, bold or b, color=color)
                    r.font.highlight_color = WD_COLOR_INDEX.YELLOW
                    pos = m.end()
                if pos < len(v):
                    self._plain(p, v[pos:], cn, size, bold or b, color)

    def _plain(self, p, text, cn, size, bold, color):
        pos = 0
        for m in re.finditer(r"_{3,}|＿{2,}", text):
            if m.start() > pos:
                self._r(p, text[pos:m.start()], cn, size, bold, color=color)
            r = self._r(p, "\u00a0" * 12, cn, size, bold, color=color)  # 不换行空格：行尾也不会被吞掉
            r.font.underline = True
            pos = m.end()
        if pos < len(text):
            self._r(p, text[pos:], cn, size, bold, color=color)

    @staticmethod
    def _r(p, text, cn, size, bold, italic=False, color=None):
        r = p.add_run(text)
        _fonts(r, cn, size, bold, italic)
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
        return r

    def formula(self, container, latex: str, size=BODY_PT, max_w_cm=14.0):
        img = self.renderer.render(latex, size * 1.1)
        p = container.add_paragraph()
        _fmt(p, before=3, after=3, align=WD_ALIGN_PARAGRAPH.CENTER, line=1.0)
        w_cm = min(img.w_in * 2.54, max_w_cm)
        r = p.add_run()
        pic = r.add_picture(str(img.path), width=Cm(w_cm))
        pic._inline.docPr.set("descr", f"LaTeX: {latex}")
        return p

    def para(self, container, text: str, size=BODY_PT, first_indent=True, cn=BODY, bold=False, line=1.5, after=0,
             left=None, hanging=None, align=None, max_w_cm=14.0, keep=False):
        """一段文字；整段是 $$...$$ 的放公式图片。"""
        blk = block_of(text)
        if blk is not None:
            return self.formula(container, blk, size, max_w_cm)
        p = container.add_paragraph()
        _fmt(p, first=Pt(size * 2) if first_indent and hanging is None else None, line=line, after=after, left=left,
             hanging=hanging, align=align, keep=keep)
        self.runs(p, text, cn, size, bold)
        return p

    def heading(self, doc, text, level=1):
        p = doc.add_paragraph()
        size = HEAD_PT if level == 1 else BODY_PT
        _fmt(p, before=12 if level == 1 else 6, after=6 if level == 1 else 3, keep=True)
        self.runs(p, text, HEAD, size, True)
        return p

    def title(self, doc, text, sub: str | None = None):
        p = doc.add_paragraph()
        _fmt(p, after=6 if sub else 12, align=WD_ALIGN_PARAGRAPH.CENTER)
        self.runs(p, text, HEAD, TITLE_PT, True)
        if sub:
            p = doc.add_paragraph()
            _fmt(p, after=12, align=WD_ALIGN_PARAGRAPH.CENTER)
            self.runs(p, sub, BODY, BODY_PT)

    def cell(self, cell, text, bold=False, align=None, shade=False, size=SMALL, cn=BODY, lines: list[str] | None = None):
        cell.text = ""
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        items = lines if lines is not None else [text]
        first = True
        for t in items or [""]:
            blk = block_of(t)
            if blk is not None:
                p = cell.paragraphs[0] if first else cell.add_paragraph()
                _fmt(p, line=1.0, align=WD_ALIGN_PARAGRAPH.CENTER, before=2, after=2)
                img = self.renderer.render(blk, size * 1.2)
                p.add_run().add_picture(str(img.path), width=Cm(min(img.w_in * 2.54, (cell.width or Cm(8)) / 360000 - 0.3)))
            else:
                p = cell.paragraphs[0] if first else cell.add_paragraph()
                _fmt(p, line=1.25, align=align)
                self.runs(p, t, cn, size, bold)
            first = False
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


def table(doc, rows: int, widths_cm: list[float], header=True):
    tbl = doc.add_table(rows=rows, cols=len(widths_cm))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _borders(tbl)
    for g, wd in zip(tbl._tbl.tblGrid.findall(qn("w:gridCol")), widths_cm):
        g.set(qn("w:w"), str(int(Cm(wd).twips)))
    for r in tbl.rows:
        for c, wd in enumerate(widths_cm):
            r.cells[c].width = Cm(wd)
    if header:
        trPr = tbl.rows[0]._tr.get_or_add_trPr()
        h = OxmlElement("w:tblHeader")
        h.set(qn("w:val"), "true")
        trPr.append(h)
    return tbl


def _no_split(tbl):
    for r in tbl.rows:
        trPr = r._tr.get_or_add_trPr()
        cs = OxmlElement("w:cantSplit")
        cs.set(qn("w:val"), "true")
        trPr.append(cs)


def _page_number(section):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for kind, txt in (("begin", None), (None, "PAGE"), ("end", None)):
        r = p.add_run()
        _fonts(r, BODY, SMALL)
        if kind:
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), kind)
            r._element.append(fc)
        else:
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = txt
            r._element.append(it)


def new_doc(margin_lr=3.0) -> Document:
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.orientation = WD_ORIENT.PORTRAIT
    sec.top_margin = sec.bottom_margin = Cm(2.54)
    sec.left_margin = sec.right_margin = Cm(margin_lr)
    _page_number(sec)
    st = doc.styles["Normal"]
    st.font.name = LATIN
    st.font.size = Pt(BODY_PT)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), BODY)
    return doc


def _join(xs: list[str], sep="；") -> str:
    return sep.join(x.rstrip("。；;") for x in xs if x)


# ---------------------------------------------------------------- 教学大纲

def build_syllabus(c: Course, W: Writer, out: Path):
    S = c.syllabus or {}
    doc = new_doc()
    W.title(doc, f"《{c.course}》课程教学大纲")
    info = [("课程名称", c.course), ("课程代码", S.get("code", "")), ("学分", S.get("credits", "")),
            ("总学时", _hours_text(S)), ("课程性质", S.get("type", "")), ("开课学期", c.semester or S.get("semester", "")),
            ("适用专业", c.audience or S.get("audience", "")), ("先修课程", _flat(S.get("prereq", ""))),
            ("授课教师", c.teacher), ("开课单位", c.school or S.get("department", ""))]
    info = [(k, str(v)) for k, v in info if str(v).strip()]
    if len(info) % 2:
        info.append(("", ""))
    tbl = table(doc, len(info) // 2, [2.6, 4.9, 2.6, 4.9], header=False)
    for i in range(0, len(info), 2):
        row = tbl.rows[i // 2].cells
        for j in range(2):
            k, v = info[i + j]
            W.cell(row[j * 2], k, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, shade=bool(k))
            W.cell(row[j * 2 + 1], v)
    n = 0
    if S.get("description"):
        n += 1
        W.heading(doc, f"{_cn(n)}、课程简介")
        for t in _lines(S["description"]):
            W.para(doc, t)
    objs = [o for o in S.get("objectives") or [] if isinstance(o, dict)]
    if objs:
        n += 1
        W.heading(doc, f"{_cn(n)}、课程目标")
        for o in objs:
            W.para(doc, f"**课程目标 {o.get('id', '')}**：{o.get('text', '')}")
        sup = [o for o in objs if o.get("supports")]
        if sup:
            p = doc.add_paragraph()
            _fmt(p, before=6, after=3, keep=True)
            W.runs(p, "课程目标与毕业要求的对应关系", HEAD, BODY_PT, True)
            t = table(doc, 1 + len(objs), [2.6, 7.4, 5.0])
            for j, h in enumerate(("课程目标", "目标内容", "支撑的毕业要求")):
                W.cell(t.rows[0].cells[j], h, True, WD_ALIGN_PARAGRAPH.CENTER, shade=True)
            for i, o in enumerate(objs, 1):
                W.cell(t.rows[i].cells[0], str(o.get("id", "")), align=WD_ALIGN_PARAGRAPH.CENTER)
                W.cell(t.rows[i].cells[1], str(o.get("text", "")))
                W.cell(t.rows[i].cells[2], _flat(o.get("supports", "")))
    sched = [r for r in S.get("schedule") or [] if isinstance(r, dict)]
    if sched:
        n += 1
        W.heading(doc, f"{_cn(n)}、教学内容与学时安排")
        has_week = any(r.get("week") not in (None, "") for r in sched)
        has_method = any(r.get("method") for r in sched)
        cols = ([("周次", 1.6)] if has_week else []) + [("教学内容", 3.2), ("主要知识点", 5.0 if has_method else 6.6),
                                                       ("学时", 1.2), ("课程目标", 2.1)] + ([("教学方式", 2.1)] if has_method else [])
        scale = 15.0 / sum(w for _, w in cols)
        t = table(doc, 2 + len(sched), [w * scale for _, w in cols])
        for j, (h, _) in enumerate(cols):
            W.cell(t.rows[0].cells[j], h, True, WD_ALIGN_PARAGRAPH.CENTER, shade=True)
        total = 0.0
        for i, r in enumerate(sched, 1):
            vals = ([str(r.get("week", ""))] if has_week else []) + [str(r.get("topic", "")), _flat(r.get("content", "")),
                                                                   _num_text(r.get("hours")), _flat(r.get("objectives", ""), "、")]
            if has_method:
                vals.append(_flat(r.get("method", ""), "、"))
            for j, v in enumerate(vals):
                center = cols[j][0] in ("周次", "学时", "课程目标", "教学方式")
                W.cell(t.rows[i].cells[j], v, align=WD_ALIGN_PARAGRAPH.CENTER if center else None)
            try:
                total += float(r.get("hours") or 0)
            except (TypeError, ValueError):
                pass
        last = t.rows[-1].cells
        k = [h for h, _ in cols].index("学时")
        merged = last[0].merge(last[k - 1]) if k > 1 else last[0]
        W.cell(merged, "合计", True, WD_ALIGN_PARAGRAPH.CENTER)
        W.cell(last[k], f"{total:g}", True, WD_ALIGN_PARAGRAPH.CENTER)
        for j in range(k + 1, len(cols)):
            W.cell(last[j], "")
    asm = [a for a in S.get("assessment") or [] if isinstance(a, dict)]
    if asm:
        n += 1
        W.heading(doc, f"{_cn(n)}、考核方式与成绩评定")
        t = table(doc, 2 + len(asm), [3.2, 1.8, 7.0, 3.0])
        for j, h in enumerate(("考核项目", "占比", "考核内容与要求", "对应课程目标")):
            W.cell(t.rows[0].cells[j], h, True, WD_ALIGN_PARAGRAPH.CENTER, shade=True)
        tot = 0.0
        for i, a in enumerate(asm, 1):
            W.cell(t.rows[i].cells[0], str(a.get("item", "")), align=WD_ALIGN_PARAGRAPH.CENTER)
            W.cell(t.rows[i].cells[1], f"{_num_text(a.get('weight'))}%", align=WD_ALIGN_PARAGRAPH.CENTER)
            W.cell(t.rows[i].cells[2], _flat(a.get("content", a.get("desc", ""))))
            W.cell(t.rows[i].cells[3], _flat(a.get("objectives", ""), "、"), align=WD_ALIGN_PARAGRAPH.CENTER)
            try:
                tot += float(a.get("weight") or 0)
            except (TypeError, ValueError):
                pass
        last = t.rows[-1].cells
        W.cell(last[0], "合计", True, WD_ALIGN_PARAGRAPH.CENTER)
        W.cell(last[1], f"{tot:g}%", True, WD_ALIGN_PARAGRAPH.CENTER)
        W.cell(last[2], "")
        W.cell(last[3], "")
        if objs and any(a.get("objectives") for a in asm):
            p = doc.add_paragraph()
            _fmt(p, before=6, after=3, keep=True)
            W.runs(p, "课程目标与考核项目对应矩阵", HEAD, BODY_PT, True)
            ids = [str(o.get("id", "")) for o in objs]
            w0 = 3.2
            t = table(doc, 1 + len(asm), [w0] + [(15 - w0) / len(ids)] * len(ids))
            W.cell(t.rows[0].cells[0], "考核项目", True, WD_ALIGN_PARAGRAPH.CENTER, shade=True)
            for j, co in enumerate(ids, 1):
                W.cell(t.rows[0].cells[j], co, True, WD_ALIGN_PARAGRAPH.CENTER, shade=True)
            for i, a in enumerate(asm, 1):
                refs = [str(x) for x in (a.get("objectives") or [])] if isinstance(a.get("objectives"), list) else [str(a.get("objectives") or "")]
                W.cell(t.rows[i].cells[0], str(a.get("item", "")), align=WD_ALIGN_PARAGRAPH.CENTER)
                for j, co in enumerate(ids, 1):
                    W.cell(t.rows[i].cells[j], "√" if co in refs else "", align=WD_ALIGN_PARAGRAPH.CENTER)
    books = S.get("textbooks") or S.get("references")
    if books:
        n += 1
        W.heading(doc, f"{_cn(n)}、教材与参考资料")
        for k, b in enumerate(books if isinstance(books, list) else [books], 1):
            W.para(doc, f"[{k}] {b}", first_indent=False, hanging=Pt(BODY_PT * 2))
    for extra in S.get("sections") or []:
        if isinstance(extra, dict) and extra.get("title"):
            n += 1
            W.heading(doc, f"{_cn(n)}、{extra['title']}")
            for t in _lines(extra.get("text", "")):
                W.para(doc, t)
    doc.save(str(out))


def _hours_text(S: dict) -> str:
    h = S.get("hours")
    if isinstance(h, dict):
        parts = [f"{k} {v}" for k, v in h.items() if k not in ("total", "总学时")]
        tot = h.get("total", h.get("总学时", ""))
        return f"{tot}（{'，'.join(parts)}）" if parts else str(tot)
    return str(h if h is not None else "")


def _num_text(v) -> str:
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return "" if v is None else str(v)


def _flat(v, sep="；") -> str:
    if isinstance(v, list):
        return sep.join(str(x) for x in v)
    return "" if v is None else str(v)


def _lines(v) -> list[str]:
    if isinstance(v, list):
        return [str(x) for x in v]
    return [x for x in str(v or "").split("\n") if x.strip()]


# ---------------------------------------------------------------- 教案

def build_plans(c: Course, W: Writer, out: Path, pages: dict[str, dict[int, list[int]]], ppt_names: dict[str, str]):
    doc = new_doc(margin_lr=2.2)
    full = 16.6
    W.title(doc, f"《{c.course}》教案", " ".join(x for x in [c.school, c.semester] if x) or None)
    for li, L in enumerate(c.lessons):
        if li:
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        p = doc.add_paragraph()
        _fmt(p, before=6, after=6, align=WD_ALIGN_PARAGRAPH.CENTER, keep=True)
        W.runs(p, f"第 {L.no} 讲　{L.title}" if len(c.lessons) > 1 else L.title, HEAD, HEAD_PT, True)
        info = [("课程名称", c.course), ("授课教师", c.teacher or "【待填写】"),
                ("授课对象", c.audience or "【待填写】"), ("学时", f"{L.periods:g} 学时（{L.periods * c.lesson_minutes:g} 分钟）"),
                ("课型", L.kind or "新授课"), ("授课时间", "【待填写】")]
        t = table(doc, 3, [2.4, 5.9, 2.4, 5.9], header=False)
        for i in range(3):
            for j in range(2):
                k, v = info[i * 2 + j]
                W.cell(t.rows[i].cells[j * 2], k, True, WD_ALIGN_PARAGRAPH.CENTER, shade=True)
                W.cell(t.rows[i].cells[j * 2 + 1], v)
        blocks = []
        if L.analysis:
            blocks.append(("学情分析", _lines(L.analysis)))
        blocks.append(("教学目标", [f"{oid}　{t}" for oid, t in L.objectives] or ["【待填写】"]))
        blocks.append(("教学重点", L.key_points or ["【待填写】"]))
        blocks.append(("教学难点", L.difficult_points or ["【待填写】"]))
        if L.methods:
            blocks.append(("教学方法", [_join(L.methods, "、")]))
        res = list(L.resources)
        if L.id in ppt_names:
            res.insert(0, f"多媒体课件《{ppt_names[L.id]}》")
        if res:
            blocks.append(("教学资源", [_join(res, "；")]))
        t = table(doc, len(blocks), [2.4, full - 2.4], header=False)
        for i, (k, vs) in enumerate(blocks):
            W.cell(t.rows[i].cells[0], k, True, WD_ALIGN_PARAGRAPH.CENTER, shade=True)
            W.cell(t.rows[i].cells[1], "", lines=[(f"{n}. {v}" if len(vs) > 1 and k in ("教学重点", "教学难点") else v) for n, v in enumerate(vs, 1)])
        _no_split(t)

        p = doc.add_paragraph()
        _fmt(p, before=12, after=4, keep=True)
        W.runs(p, "教学过程", HEAD, BODY_PT, True)
        has_design = any(s.design for s in L.process)
        cols = [("教学环节\n（时间）", 2.4), ("教师活动", 6.4 if has_design else 8.0), ("学生活动", 3.6 if has_design else 4.6)]
        if has_design:
            cols.append(("设计意图", 2.6))
        cols.append(("课件", 1.6))
        scale = full / sum(w for _, w in cols)
        t = table(doc, 1 + len(L.process), [w * scale for _, w in cols])
        for j, (h, _) in enumerate(cols):
            W.cell(t.rows[0].cells[j], "", True, WD_ALIGN_PARAGRAPH.CENTER, shade=True,
                   lines=h.split("\n"))
        pg = pages.get(L.id, {})
        for i, s in enumerate(L.process, 1):
            cells = t.rows[i].cells
            head = [s.name, f"（{s.minutes:g} 分钟）" if s.minutes is not None else "（【待填写】）"]
            if s.objectives:
                head.append("目标 " + "、".join(s.objectives))
            W.cell(cells[0], "", True, WD_ALIGN_PARAGRAPH.CENTER, lines=head)
            W.cell(cells[1], "", lines=_lines(s.teacher) or [""])
            W.cell(cells[2], "", lines=_lines(s.students) or [""])
            k = 3
            if has_design:
                W.cell(cells[3], "", lines=_lines(s.design) or [""])
                k = 4
            W.cell(cells[k], _pages_text(pg.get(i - 1, [])), align=WD_ALIGN_PARAGRAPH.CENTER)
        _no_split(t)

        tail = []
        if L.board:
            tail.append(("板书设计", L.board))
        exs = c.ex_by_id()
        hw = [f"习题 {h}" if h in exs else h for h in L.homework]
        tail.append(("作业布置", hw or ["【待填写】"]))
        tail.append(("教学反思", _lines(L.reflection) or ["【待课后填写】"]))
        t = table(doc, len(tail), [2.4, full - 2.4], header=False)
        for i, (k, vs) in enumerate(tail):
            W.cell(t.rows[i].cells[0], k, True, WD_ALIGN_PARAGRAPH.CENTER, shade=True)
            W.cell(t.rows[i].cells[1], "", lines=vs)
            if k == "教学反思" and not L.reflection:
                t.rows[i].height = Cm(3.0)
    doc.save(str(out))


def _pages_text(ps: list[int]) -> str:
    if not ps:
        return "—"
    runs, start, prev = [], ps[0], ps[0]
    for x in ps[1:] + [None]:
        if x is not None and x == prev + 1:
            prev = x
            continue
        runs.append(f"{start}" if start == prev else f"{start}–{prev}")
        if x is not None:
            start = prev = x
    return "第 " + "、".join(runs) + " 页"


# ---------------------------------------------------------------- 习题

def group_exercises(c: Course) -> list[tuple[str, list[Exercise]]]:
    by = {}
    for e in c.exercises:
        by.setdefault(e.type, []).append(e)
    return [(t, by[t]) for t in TYPE_ORDER if t in by]


def _score_text(es: list[Exercise]) -> str:
    sc = [e.score for e in es]
    if any(s is None for s in sc):
        return ""
    tot = sum(sc)
    if len(set(sc)) == 1:
        return f"（每题 {sc[0]:g} 分，共 {tot:g} 分）"
    return f"（共 {tot:g} 分）"


def _options(W: Writer, doc, e: Exercise, indent):
    if not e.options:
        return
    em = max(len(math_plain(o)) for o in e.options)
    per = 4 if em <= 6 else 2 if em <= 16 else 1
    for i in range(0, len(e.options), per):
        p = doc.add_paragraph()
        _fmt(p, left=indent, line=1.5)
        tab_w = Cm(14.5 / per)
        for k in range(per):
            p.paragraph_format.tab_stops.add_tab_stop(indent + tab_w * k)
        for k, o in enumerate(e.options[i:i + per]):
            if k:
                W._r(p, "\t", BODY, BODY_PT, False)
            W.runs(p, f"{LETTERS[i + k]}. {o}")


def build_exercises(c: Course, W: Writer, out: Path, with_answers: bool):
    doc = new_doc()
    W.title(doc, f"《{c.course}》习题" + ("答案与解析" if with_answers else ""),
            "　".join(x for x in [c.audience, c.semester] if x) or None)
    groups = group_exercises(c)
    num = 0
    indent = Pt(BODY_PT * 1.5)
    for gi, (typ, es) in enumerate(groups, 1):
        W.heading(doc, f"{_cn(gi)}、{typ}{_score_text(es)}")
        for e in es:
            num += 1
            stem = e.stem
            if e.type == "判断题":
                stem = stem.rstrip() + ("（　　）" if not BLANK.search(stem) else "")
            elif e.type == "选择题" and not BLANK.search(stem) and not with_answers:
                stem = stem.rstrip() + "（　　）"
            lines = _lines(stem)
            p = W.para(doc, f"{num}. {lines[0]}", first_indent=False, hanging=indent, keep=bool(e.options))
            for extra in lines[1:]:
                W.para(doc, extra, first_indent=False, left=indent)
            if e.figure:
                fp = c.resolve(e.figure)
                if fp.exists():
                    q = doc.add_paragraph()
                    _fmt(q, align=WD_ALIGN_PARAGRAPH.CENTER, line=1.0, before=3, after=3)
                    q.add_run().add_picture(str(fp), height=Cm(4.0))
            _options(W, doc, e, indent)
            if with_answers:
                ans = judge_word(e.answer) if e.type == "判断题" else (choice_letters(e.answer) if e.type == "选择题" else e.answer)
                if e.type == "填空题" and e.blanks:
                    ans = "；".join(f"（{k}）{b}" for k, b in enumerate(e.blanks, 1)) if len(e.blanks) > 1 else e.blanks[0]
                p = doc.add_paragraph()
                _fmt(p, left=indent, line=1.5)
                W.runs(p, "【答案】", HEAD, BODY_PT, True)
                blk = block_of(ans)
                if blk is not None:
                    W.formula(doc, blk)
                else:
                    W.runs(p, ans or "【待填写】")
                if e.solution:
                    sol = _lines(e.solution)
                    p = doc.add_paragraph()
                    _fmt(p, left=indent, line=1.5, keep=True)
                    W.runs(p, "【解析】", HEAD, BODY_PT, True)
                    if block_of(sol[0]) is None:
                        W.runs(p, sol[0])
                        sol = sol[1:]
                    for s in sol:
                        W.para(doc, s, first_indent=False, left=indent)
                meta = [x for x in [f"难度：{e.difficulty}" if e.difficulty else "",
                                    f"对应目标：{'、'.join(e.objectives)}" if e.objectives else ""] if x]
                if meta:
                    p = doc.add_paragraph()
                    _fmt(p, left=indent, line=1.25, after=6)
                    W._r(p, "　".join(meta), BODY, SMALL, False, color="6B7280")
            elif e.type in ("计算题", "证明题", "综合题", "分析题", "简答题", "论述题"):
                for _ in range(4 if e.type == "简答题" else 6):
                    doc.add_paragraph()
    if with_answers and any(e.objectives for e in c.exercises):
        W.heading(doc, f"{_cn(len(groups) + 1)}、题目与教学目标对应表")
        t = table(doc, 1 + len(c.exercises), [2.0, 2.4, 6.6, 2.0, 2.0])
        for j, h in enumerate(("题号", "题型", "考查内容", "对应目标", "难度")):
            W.cell(t.rows[0].cells[j], h, True, WD_ALIGN_PARAGRAPH.CENTER, shade=True)
        n = 0
        for _, es in groups:
            for e in es:
                n += 1
                r = t.rows[n].cells
                W.cell(r[0], f"{n}（{e.id}）", align=WD_ALIGN_PARAGRAPH.CENTER)
                W.cell(r[1], e.type, align=WD_ALIGN_PARAGRAPH.CENTER)
                W.cell(r[2], clip_rich(e.stem.split("\n")[0], 30))
                W.cell(r[3], "、".join(e.objectives), align=WD_ALIGN_PARAGRAPH.CENTER)
                W.cell(r[4], e.difficulty, align=WD_ALIGN_PARAGRAPH.CENTER)
    doc.save(str(out))
