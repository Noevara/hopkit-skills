"""技能共用：把简单的 Markdown 写成 Word（python-docx）。

支持：# / ## / ### 标题、段落、- 或 * 列表、1. 编号、**加粗**、| 表格 |、以 >> 开头的行右对齐（落款、日期）、
单独一行 --- 换页之外的分隔线忽略、单独一行 [分页] 换页。
  md_to_docx(markdown文字, 输出路径, kind="resume" | "letter" | "essay")
"""
from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

_KINDS = {
    "resume": {"body": "宋体", "head": "黑体", "size": 10.5, "margin": 2.0, "first_indent": False, "title_center": True},
    "letter": {"body": "仿宋", "head": "黑体", "size": 14, "margin": 2.54, "first_indent": True, "title_center": True},
    "essay": {"body": "Times New Roman", "head": "Times New Roman", "size": 12, "margin": 2.54, "first_indent": False,
              "title_center": True, "space_after": 8, "line": 1.5},
}
_EAST = {"Times New Roman": "宋体"}
_BOLD = re.compile(r"\*\*(.+?)\*\*")


def _font(run, name, size=None, bold=None):
    run.font.name = name
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), _EAST.get(name, name))
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold


def _runs(p, text, name, size):
    pos = 0
    for m in _BOLD.finditer(text):
        if m.start() > pos:
            _font(p.add_run(text[pos:m.start()]), name, size)
        _font(p.add_run(m[1]), name, size, True)
        pos = m.end()
    if pos < len(text):
        _font(p.add_run(text[pos:]), name, size)


def _table(doc, rows, k):
    cells = [[c.strip() for c in r.strip().strip("|").split("|")] for r in rows]
    cells = [r for r in cells if not all(re.fullmatch(r":?-{2,}:?", c) for c in r)]
    if not cells:
        return
    n = max(len(r) for r in cells)
    t = doc.add_table(rows=len(cells), cols=n)
    t.style = "Table Grid"
    for i, r in enumerate(cells):
        for j in range(n):
            p = t.cell(i, j).paragraphs[0]
            _runs(p, r[j] if j < len(r) else "", k["head"] if i == 0 else k["body"], k["size"] - 1 if k["size"] > 11 else k["size"])


def md_to_docx(md: str, out: Path, kind: str = "resume") -> Path:
    k = _KINDS[kind]
    doc = Document()
    for s in doc.sections:
        s.top_margin = s.bottom_margin = s.left_margin = s.right_margin = Cm(k["margin"])
    lines = md.replace("\r\n", "\n").split("\n")
    i, first_title = 0, True
    while i < len(lines):
        line = lines[i].rstrip()
        s = line.strip()
        if not s or re.fullmatch(r"-{3,}|\*{3,}", s):
            i += 1
            continue
        if s == "[分页]":
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
            i += 1
            continue
        if s.startswith("|"):
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(lines[i])
                i += 1
            _table(doc, rows, k)
            continue
        m = re.match(r"^(#{1,3})\s+(.*)$", s)
        if m:
            level = len(m[1])
            p = doc.add_paragraph()
            size = {1: k["size"] + 8, 2: k["size"] + 2, 3: k["size"] + 1}[level]
            _runs(p, m[2].replace("**", ""), k["head"], size)
            for r in p.runs:
                r.bold = True
            if level == 1 and first_title and k["title_center"]:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            first_title = False
            p.paragraph_format.space_before = Pt(6 if level > 1 else 0)
            p.paragraph_format.space_after = Pt(4)
            i += 1
            continue
        p = doc.add_paragraph()
        bullet = re.match(r"^[-*•]\s+(.*)$", s)
        num = re.match(r"^(\d+)[.、)]\s*(.*)$", s)
        if s.startswith(">>"):
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            _runs(p, s[2:].strip(), k["body"], k["size"])
        elif bullet:
            p.paragraph_format.left_indent = Cm(0.6)
            p.paragraph_format.first_line_indent = Cm(-0.4)
            _runs(p, "• " + bullet[1], k["body"], k["size"])
        elif num:
            p.paragraph_format.left_indent = Cm(0.7)
            p.paragraph_format.first_line_indent = Cm(-0.5)
            _runs(p, f"{num[1]}. {num[2]}", k["body"], k["size"])
        else:
            if k["first_indent"] and not s.endswith(("：", ":")):
                p.paragraph_format.first_line_indent = Pt(k["size"] * 2)
            _runs(p, s, k["body"], k["size"])
        p.paragraph_format.space_after = Pt(k.get("space_after", 2 if kind == "resume" else 0))
        p.paragraph_format.line_spacing = k.get("line", 1.15 if kind == "resume" else Pt(28))
        i += 1
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))
    return out
