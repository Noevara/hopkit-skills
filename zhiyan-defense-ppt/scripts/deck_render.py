"""把汇报内容（JSON）排成可编辑的 .pptx：统一版式、原生可编辑图表、讲述要点写进备注。

各技能共用。源文件在 _shared/deck_render.py，打包时复制进技能的 scripts/，不要在技能里单独改。
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches as _Inches, Pt as _Pt

import datatools as dtl

SLIDE_W, SLIDE_H = 13.333, 7.5
MARGIN_X = 0.7
BODY_W = SLIDE_W - 2 * MARGIN_X
BODY_BOTTOM = 6.8
SCALE = 1.0  # 模板页面大小不是 13.33×7.5 时的缩放比例：版面一律按高 7.5 英寸设计，输出时等比放大
DESIGN_BODY_W = BODY_W


def Inches(v):  # noqa: N802
    return _Inches(v * SCALE)


def Pt(v):  # noqa: N802
    return _Pt(v * SCALE)


def configure(width_in: float, height_in: float):
    """按实际页面大小（学校模板可能是 4:3 或别的尺寸）调整版面。"""
    global SCALE, SLIDE_W, SLIDE_H, BODY_W
    SCALE = height_in / 7.5
    SLIDE_H = 7.5
    SLIDE_W = width_in / SCALE
    BODY_W = SLIDE_W - 2 * MARGIN_X


def set_body(left: float, width: float, bottom: float):
    """学校模板的内容区（设计单位）。"""
    global MARGIN_X, BODY_W, BODY_BOTTOM
    MARGIN_X, BODY_W, BODY_BOTTOM = left, width, bottom


def wide(v: float) -> float:
    """按 16:9 写的宽度，换成当前内容区宽度下的值。"""
    return v if BODY_W == DESIGN_BODY_W else v * BODY_W / DESIGN_BODY_W

THEMES = {
    "组会汇报": {"primary": "1F3A5F", "accent": "D9822B", "tint": "EDF2F8", "soft": "C9D6E3"},
    "中期报告": {"primary": "3B2D5C", "accent": "D9822B", "tint": "F0EDF6", "soft": "D2CBE3"},
}
KIND_ALIASES = {"组会": "组会汇报", "周报": "组会汇报", "中期":"中期报告", "中期答辩": "中期报告", "中期检查": "中期报告"}
TEXT, MUTED, LINE, ZEBRA, WHITE = "1F2937", "6B7280", "D1D5DB", "F6F7F9", "FFFFFF"
SERIES_COLORS = ["1F3A5F", "D9822B", "3A8FB7", "4E9A6B", "B5517A", "7A7A7A"]
STATUS_COLORS = [
    (("未动", "未开始", "没做", "未做", "未完成"), "C62828"),
    (("进行中", "部分", "推进中", "未完", "进行"), "B7791F"),
    (("完成",), "2E7D32"),
    (("调整", "取消", "推迟", "暂缓", "改为"), "6B7280"),
]
SLIDE_TYPES = ("bullets", "plan_review", "chart", "image", "table", "issues", "next", "discussion")
PAGE_RANGE = {"组会汇报": (5, 10), "中期报告": (10, 20)}


class SpecError(Exception):
    pass


def rgb(h: str) -> RGBColor:
    return RGBColor.from_string(h)


@dataclass
class Ctx:
    spec_dir: Path
    roots: list[Path]
    out_dir: Path
    theme: dict
    kind: str
    footer: str
    font_ea: str = "Microsoft YaHei"
    font_latin: str = "Arial"
    show_sources: bool = False
    inline_math: bool = False  # 文字里的 $...$ 转成上下标、斜体（需要 tch_math）
    warnings: list[str] = field(default_factory=list)
    chart_notes: list[str] = field(default_factory=list)
    manual: list[str] = field(default_factory=list)
    chart_blocks: list[str] = field(default_factory=list)
    quote_items: list[dict] = field(default_factory=list)  # 引文页的原文，生成后逐字核对
    ref_items: list[dict] = field(default_factory=list)  # 参考文献页的条目
    formulas: object = None  # tch_math.Renderer，用到公式页时才建
    script: list[dict] = field(default_factory=list)  # 每页的讲稿和估计时长

    def resolve(self, p: str) -> Path:
        cand = Path(p).expanduser()
        if cand.is_absolute():
            return cand
        for base in [*self.roots, self.spec_dir]:
            if (base / cand).exists():
                return base / cand
        return (self.roots[0] if self.roots else self.spec_dir) / cand

    def rel(self, path: Path) -> str:
        for base in self.roots:
            try:
                return path.resolve().relative_to(base.resolve()).as_posix()
            except ValueError:
                continue
        return path.name


# ---------- 文字 ----------

def style_font(font, size: float, bold=False, color=TEXT, ctx: Ctx | None = None, italic=False):
    font.size = Pt(size)
    font.bold = bold
    font.italic = italic
    font.color.rgb = rgb(color)
    latin = ctx.font_latin if ctx else "Arial"
    ea = ctx.font_ea if ctx else "Microsoft YaHei"
    font.name = latin
    rpr = font._rPr
    for old in rpr.findall(qn("a:ea")):
        rpr.remove(old)
    el = OxmlElement("a:ea")
    el.set("typeface", ea)
    rpr.find(qn("a:latin")).addnext(el)


def rich_runs(text: str) -> list[tuple[str, bool]]:
    parts = re.split(r"(\*\*.+?\*\*)", text)
    return [(p[2:-2], True) if p.startswith("**") and p.endswith("**") else (p, False) for p in parts if p]


def text_em(s: str) -> float:
    w = 0.0
    for ch in s.replace("**", ""):
        o = ord(ch)
        if o >= 0x2E80:
            w += 1.0
        elif ch == " ":
            w += 0.28
        elif ch.isupper() or ch.isdigit():
            w += 0.62
        else:
            w += 0.52
    return w


@dataclass
class Para:
    text: str
    level: int = 0
    bullet: bool = True
    bold: bool = False
    color: str = TEXT
    suffix: str = ""  # 小号灰字（依据文件）
    rel_size: float = 0  # 相对基准字号的增减


def est_height(paras: list[Para], size: float, width_in: float, line=1.25, gap=0.45) -> float:
    total = 0.0
    for p in paras:
        sz = size + p.rel_size - (3 if p.level else 0)
        indent = (0.32 + 0.3 * p.level) if p.bullet else 0
        avail = max(width_in - indent - 0.1, 0.5)
        em = sz / 72
        chars = text_em(p.text) + (text_em(p.suffix) * 0.65 if p.suffix else 0)
        lines = max(1, math.ceil(chars * em / avail))
        total += lines * em * line + sz * gap / 72
    return total + 0.1


def fit_size(paras, width, height, sizes=(20, 19, 18, 17, 16, 15, 14, 13, 12)) -> tuple[float, bool]:
    for s in sizes:
        if est_height(paras, s, width) <= height:
            return s, True
    return sizes[-1], False


def add_box(slide, x, y, w, h, name: str | None = None, anchor=MSO_ANCHOR.TOP, margin=0.05):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = anchor
    for side in ("left", "right", "top", "bottom"):
        setattr(tf, f"margin_{side}", Inches(margin))
    return tb


def write_paras(tf, paras: list[Para], size: float, ctx: Ctx, align=PP_ALIGN.LEFT, line=1.15, gap=0.45):
    first = True
    for para in paras:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        sz = size + para.rel_size - (3 if para.level else 0)
        p.alignment = align
        p.line_spacing = line
        p.space_after = Pt(sz * gap)
        for txt, b in rich_runs(para.text):
            color = ctx.theme["primary"] if b and not para.bold else para.color
            if ctx.inline_math and "$" in txt and _math_runs(p, txt, sz, b or para.bold, color, ctx):
                continue
            r = p.add_run()
            r.text = txt
            style_font(r.font, sz, bold=b or para.bold, color=color, ctx=ctx)
        if para.suffix:
            r = p.add_run()
            r.text = f"  {para.suffix}"
            style_font(r.font, max(sz * 0.62, 9), color=MUTED, ctx=ctx)
        if para.bullet:
            _bullet(p, para.level, ctx, sz)


def _math_runs(p, text: str, size: float, bold: bool, color: str, ctx: Ctx) -> bool:
    import tch_math as tm

    parts = tm.split_inline(text)
    if not any(kind == "m" for kind, _ in parts):
        return False
    for kind, v in parts:
        try:
            segs = tm.latex_runs(v) if kind == "m" else [tm.Seg(v)]
        except tm.FormulaError as e:
            ctx.warnings.append(f"公式「{v[:30]}」没有转成上下标，按原文显示：{e}")
            segs = [tm.Seg(v)]
        for seg in segs:
            r = p.add_run()
            r.text = seg.text
            style_font(r.font, size, bold=bold or seg.bold, color=color, ctx=ctx, italic=seg.italic)
            if seg.script:
                r.font._rPr.set("baseline", "30000" if seg.script > 0 else "-25000")
    return True


def _bullet(p, level: int, ctx: Ctx, size: float):
    ppr = p._p.get_or_add_pPr()
    mar = Inches(0.32 + 0.3 * level)
    ppr.set("marL", str(int(mar)))
    ppr.set("indent", str(-int(Inches(0.28))))
    clr = OxmlElement("a:buClr")
    c = OxmlElement("a:srgbClr")
    c.set("val", ctx.theme["accent"] if level == 0 else MUTED)
    clr.append(c)
    ppr.append(clr)
    sz = OxmlElement("a:buSzPct")
    sz.set("val", "100000")
    ppr.append(sz)
    fnt = OxmlElement("a:buFont")
    fnt.set("typeface", "Arial")
    ppr.append(fnt)
    ch = OxmlElement("a:buChar")
    ch.set("char", "■" if level == 0 else "–")
    if level == 0:
        sz.set("val", "60000")
    ppr.append(ch)


def rect(slide, x, y, w, h, fill: str, shape=MSO_SHAPE.RECTANGLE, name: str | None = None, line: str | None = None):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        s.name = name
    s.fill.solid()
    s.fill.fore_color.rgb = rgb(fill)
    if line:
        s.line.color.rgb = rgb(line)
        s.line.width = Pt(0.75)
    else:
        s.line.fill.background()
    s.shadow.inherit = False
    if s.has_text_frame:
        s.text_frame.text = ""
    return s


def blend(hex_color: str, toward: str = "FFFFFF", t: float = 0.5) -> str:
    a = [int(hex_color[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(toward[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join(f"{round(x + (y - x) * t):02X}" for x, y in zip(a, b))


# ---------- 内容解析 ----------

def as_list(v) -> list:
    if v is None:
        return []
    return v if isinstance(v, list) else [v]


def point_paras(points, ctx: Ctx, sources: list[str]) -> list[Para]:
    out = []
    for pt in as_list(points):
        if isinstance(pt, str):
            out.append(Para(pt))
            continue
        if not isinstance(pt, dict) or "text" not in pt:
            raise SpecError(f"要点格式不对：{pt!r}。要点可以是一句话，或 {{\"text\": ..., \"source\": ...}}")
        src = [str(s) for s in as_list(pt.get("source"))]
        sources.extend(src)
        out.append(Para(pt["text"], suffix=_src_tag(src, ctx)))
        for sub in as_list(pt.get("sub")):
            if isinstance(sub, dict):
                ssrc = [str(s) for s in as_list(sub.get("source"))]
                sources.extend(ssrc)
                out.append(Para(sub.get("text", ""), level=1, color="4B5563", suffix=_src_tag(ssrc, ctx)))
            else:
                out.append(Para(str(sub), level=1, color="4B5563"))
    return out


def _src_tag(src: list[str], ctx: Ctx) -> str:
    if not ctx.show_sources or not src:
        return ""
    return "〔" + "；".join(Path(s).name for s in src) + "〕"


def status_color(status: str) -> str:
    for words, color in STATUS_COLORS:
        if any(w in status for w in words):
            return color
    return MUTED


# ---------- 页面骨架 ----------

def page_frame(slide, title: str, page: int, total: int, ctx: Ctx, key: str | None) -> float:
    rect(slide, MARGIN_X, 0.5, 0.09, 0.52, ctx.theme["accent"], name="zy-skip-bar")
    tb = add_box(slide, MARGIN_X + 0.22, 0.38, BODY_W - 0.3, 0.78, anchor=MSO_ANCHOR.MIDDLE)
    size, ok = fit_size([Para(title, bullet=False)], BODY_W - 0.4, 0.78, sizes=(28, 26, 24, 22, 20))
    write_paras(tb.text_frame, [Para(title, bullet=False, bold=True, color=ctx.theme["primary"])], size, ctx)
    if not ok:
        ctx.warnings.append(f"第 {page} 页标题太长，建议压缩到一行（20 字以内）")
    line = slide.shapes.add_connector(1, Inches(MARGIN_X), Inches(1.28), Inches(SLIDE_W - MARGIN_X), Inches(1.28))
    line.name = "zy-skip-rule"
    line.line.color.rgb = rgb(LINE)
    line.line.width = Pt(0.75)
    ft = add_box(slide, MARGIN_X, 7.0, 8, 0.3, name="zy-skip-footer", anchor=MSO_ANCHOR.MIDDLE)
    write_paras(ft.text_frame, [Para(ctx.footer, bullet=False, color=MUTED)], 10, ctx)
    pn = add_box(slide, SLIDE_W - MARGIN_X - 2, 7.0, 2, 0.3, name="zy-skip-page", anchor=MSO_ANCHOR.MIDDLE)
    write_paras(pn.text_frame, [Para(f"{page} / {total}", bullet=False, color=MUTED)], 10, ctx, align=PP_ALIGN.RIGHT)
    return key_box(slide, key, 1.5, page, ctx)


def key_box(slide, key: str | None, top: float, page: int, ctx: Ctx) -> float:
    """正文上方的一句话结论，返回下面正文开始的位置。"""
    if not key:
        return top
    paras = [Para(key, bullet=False, bold=True, color=ctx.theme["primary"])]
    size, ok = fit_size(paras, BODY_W - 0.6, 0.62, sizes=(18, 17, 16, 15, 14))
    h = 0.68 if ok else 0.95
    box = rect(slide, MARGIN_X, top, BODY_W, h, ctx.theme["tint"], shape=MSO_SHAPE.RECTANGLE)
    rect(slide, MARGIN_X, top, 0.06, h, ctx.theme["primary"], name="zy-skip-keybar")
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.3)
    tf.margin_right = Inches(0.2)
    write_paras(tf, paras, size, ctx)
    if not ok:
        ctx.warnings.append(f"第 {page} 页的结论句偏长，建议一句话说完（30 字以内）")
    return top + h + 0.3


def notes(slide, spec: dict, sources: list[str]):
    lines = []
    for n in as_list(spec.get("notes")):
        lines.append(f"· {n}")
    uniq = list(dict.fromkeys(s for s in sources if s))
    if uniq:
        lines.append("")
        lines.append("依据：" + "；".join(uniq))
    if lines:
        slide.notes_slide.notes_text_frame.text = "\n".join(lines).strip()


# ---------- 各类页面 ----------

def _balance_title(title: str, size: float, width: float) -> list[str]:
    """标题恰好折成两行且第二行很短时，在靠中间的自然断点换行，避免末行只剩一两个字。"""
    per_line = (width - 0.1) / (size / 72)
    total = text_em(title)
    if total <= per_line or total > per_line * 2 or "\n" in title:
        return [title]
    cuts = [i + 1 for i, ch in enumerate(title) if ch in " ：:，,、—"] + \
           [i for i, ch in enumerate(title) if ch in "与和及的" and i > 0]
    cuts = [c for c in cuts if text_em(title[:c]) <= per_line and text_em(title[c:]) <= per_line
            and not title[c:].lstrip()[:1].isdigit()]
    if not cuts:
        return [title]
    best = min(cuts, key=lambda c: abs(text_em(title[:c]) - total / 2))
    return [title[:best].rstrip(), title[best:].lstrip()]


def cover(prs, spec: dict, ctx: Ctx):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    th = ctx.theme
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = rgb(th["primary"])
    rect(s, 9.6, -1.8, 6.2, 6.2, blend(th["primary"], "FFFFFF", 0.08), shape=MSO_SHAPE.OVAL, name="zy-skip-deco1")
    rect(s, 11.2, 4.6, 3.6, 3.6, blend(th["primary"], "FFFFFF", 0.14), shape=MSO_SHAPE.OVAL, name="zy-skip-deco2")
    chip = add_box(s, 0.9, 1.25, 4, 0.45, anchor=MSO_ANCHOR.MIDDLE)
    write_paras(chip.text_frame, [Para(spec.get("label") or ctx.kind, bullet=False, color=th["soft"], bold=True)], 16, ctx)
    rect(s, 0.9, 1.85, 0.9, 0.07, th["accent"], name="zy-skip-coverbar")
    title = spec.get("title") or ctx.kind
    tb = add_box(s, 0.9, 2.15, 10.2, 1.9, anchor=MSO_ANCHOR.TOP)
    size, ok = fit_size([Para(title, bullet=False)], 10.0, 1.9, sizes=(40, 36, 34, 32, 30, 28))
    lines = _balance_title(title, size, 10.0)
    write_paras(tb.text_frame, [Para(t, bullet=False, bold=True, color=WHITE) for t in lines], size, ctx, line=1.1, gap=0)
    if not ok:
        ctx.warnings.append("封面标题太长，建议控制在两行以内")
    y = 2.15 + min(est_height([Para(title, bullet=False)], size, 10.0, line=1.1), 1.9) + 0.15
    if spec.get("subtitle"):
        st = add_box(s, 0.9, y, 10.2, 0.9)
        write_paras(st.text_frame, [Para(spec["subtitle"], bullet=False, color=th["soft"])], 20, ctx)
    info = []
    who = "　　".join(x for x in [f"{spec.get('author_label', '汇报人')}：{spec['author']}" if spec.get("author") else "",
                                f"{spec.get('advisor_label', '导师')}：{spec['advisor']}" if spec.get("advisor") else ""] if x)
    if who:
        info.append(who)
    tail = " · ".join(x for x in [spec.get("group", ""), spec.get("date", "")] if x)
    if tail:
        info.append(tail)
    if info:
        ib = add_box(s, 0.9, 5.35, 10, 1.2, name="zy-skip-coverinfo")
        write_paras(ib.text_frame, [Para(t, bullet=False, color=WHITE if i == 0 else th["soft"]) for i, t in enumerate(info)], 16, ctx, gap=0.5)
    notes(s, spec.get("cover", {}) if isinstance(spec.get("cover"), dict) else {}, [])


def bullets_slide(s, spec, top, page, ctx: Ctx, sources):
    paras = point_paras(spec.get("points"), ctx, sources)
    if not paras:
        raise SpecError(f"第 {page} 页（bullets）没有 points")
    h = BODY_BOTTOM - top
    size, ok = fit_size(paras, BODY_W, h)
    tb = add_box(s, MARGIN_X, top, BODY_W, h)
    write_paras(tb.text_frame, paras, size, ctx)
    if not ok:
        ctx.warnings.append(f"第 {page} 页要点太多，字号已缩到 12 号仍放不下，建议拆成两页或删减")


def side_points(s, spec, x, top, w, page, ctx, sources):
    paras = point_paras(spec.get("points"), ctx, sources)
    if not paras:
        return
    h = BODY_BOTTOM - top
    size, ok = fit_size(paras, w, h, sizes=(18, 17, 16, 15, 14, 13, 12))
    tb = add_box(s, x, top, w, h)
    write_paras(tb.text_frame, paras, size, ctx)
    if not ok:
        ctx.warnings.append(f"第 {page} 页右侧文字太多，建议精简到 3 条以内")


def _table(s, x, top, widths, header, rows, page, ctx: Ctx, cell_paras=None, max_h=None):
    max_h = max_h or (BODY_BOTTOM - top)
    n_rows = len(rows) + 1
    # 估算字号
    size = 14
    for size in (15, 14, 13, 12, 11):
        h = _table_height(widths, header, rows, size)
        if h <= max_h:
            break
    else:
        ctx.warnings.append(f"第 {page} 页表格行数或文字太多，建议拆页或只保留关键行")
    gf = s.shapes.add_table(n_rows, len(widths), Inches(x), Inches(top), Inches(sum(widths)), Inches(0.4 * n_rows))
    tbl = gf.table
    tbl.first_row = True
    tbl.horz_banding = False
    for i, w in enumerate(widths):
        tbl.columns[i].width = Inches(w)
    for r in range(n_rows):
        tbl.rows[r].height = Inches(0.42 if r == 0 else 0.4)
        for c in range(len(widths)):
            cell = tbl.cell(r, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(ctx.theme["primary"] if r == 0 else (ZEBRA if r % 2 == 0 else WHITE))
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Inches(0.1)
            cell.margin_top = cell.margin_bottom = Inches(0.05)
            tf = cell.text_frame
            tf.word_wrap = True
            if r == 0:
                write_paras(tf, [Para(str(header[c]), bullet=False, bold=True, color=WHITE)], size, ctx)
            else:
                val = rows[r - 1][c]
                paras = cell_paras(r - 1, c, val) if cell_paras else None
                write_paras(tf, paras or [Para(str(val), bullet=False)], size, ctx, gap=0.15)
    return gf


def _table_height(widths, header, rows, size):
    total = 0.0
    for row in [header, *rows]:
        hs = [est_height([Para(str(v), bullet=False)], size, w - 0.2, gap=0.15) + 0.1 for v, w in zip(row, widths)]
        total += max(max(hs), 0.4)
    return total


def plan_review_slide(s, spec, top, page, ctx: Ctx, sources):
    rows_in = as_list(spec.get("rows"))
    if not rows_in:
        raise SpecError(f"第 {page} 页（plan_review）没有 rows")
    show_src = ctx.show_sources
    header = ["计划", "状态", "说明"] + (["依据"] if show_src else [])
    widths = [wide(w) for w in ([4.6, 1.5, 5.8] if not show_src else [3.9, 1.4, 4.4, 2.2])]
    rows = []
    for r in rows_in:
        if not isinstance(r, dict) or "item" not in r or "status" not in r:
            raise SpecError(f"第 {page} 页的计划条目要写成 {{\"item\": ..., \"status\": ..., \"note\": ...}}")
        src = [str(x) for x in as_list(r.get("source"))]
        sources.extend(src)
        row = [r["item"], r["status"], r.get("note", "")]
        if show_src:
            row.append("；".join(Path(x).name for x in src))
        rows.append(row)

    def cell_paras(ri, ci, val):
        if ci == 1:
            return [Para(f"● {val}", bullet=False, bold=True, color=status_color(str(val)))]
        if ci == 3:
            return [Para(str(val), bullet=False, color=MUTED, rel_size=-2)]
        return None

    _table(s, MARGIN_X, top, widths, header, rows, page, ctx, cell_paras)
    ctx.manual.append(f"第 {page} 页「{spec.get('title', '计划对照')}」的状态是根据材料判断的，请逐条确认：做了就是做了，没做就写没做")


def issues_slide(s, spec, top, page, ctx: Ctx, sources):
    items = as_list(spec.get("items"))
    if not items:
        raise SpecError(f"第 {page} 页（issues）没有 items")
    labels = [("problem", "问题", ctx.theme["primary"]), ("tried", "已经试过", MUTED), ("ask", "希望老师", ctx.theme["accent"])]
    for it in items:
        if not isinstance(it, dict) or "problem" not in it:
            raise SpecError(f"第 {page} 页的卡点要写成 {{\"problem\": ..., \"tried\": ..., \"ask\": ...}}")
        sources.extend(str(x) for x in as_list(it.get("source")))
    if len(items) <= 3:
        gap = 0.3
        w = (BODY_W - gap * (len(items) - 1)) / len(items)
        h = BODY_BOTTOM - top
        for i, it in enumerate(items):
            x = MARGIN_X + i * (w + gap)
            rect(s, x, top, w, h, ctx.theme["tint"])
            rect(s, x, top, w, 0.07, ctx.theme["accent"], name="zy-skip-cardbar")
            paras = []
            for k, label, color in labels:
                if it.get(k):
                    paras.append(Para(label, bullet=False, bold=True, color=color, rel_size=-3))
                    paras.append(Para(str(it[k]), bullet=False, bold=(k == "problem"), color=TEXT))
            size, ok = fit_size(paras, w - 0.5, h - 0.45, sizes=(18, 17, 16, 15, 14, 13, 12))
            tb = add_box(s, x + 0.22, top + 0.25, w - 0.44, h - 0.4)
            write_paras(tb.text_frame, paras, size, ctx, gap=0.35)
            if not ok:
                ctx.warnings.append(f"第 {page} 页第 {i + 1} 个卡点文字太多，建议每栏一两句话")
    else:
        rows = [[it.get("problem", ""), it.get("tried", ""), it.get("ask", "")] for it in items]
        _table(s, MARGIN_X, top, [wide(w) for w in (4.4, 3.7, 3.8)], ["问题", "已经试过", "希望老师"], rows, page, ctx)
    ctx.manual.append(f"第 {page} 页「{spec.get('title', '遇到的问题')}」里写的困难和想请老师决定的事，是否就是你想当面问的")


def next_slide(s, spec, top, page, ctx: Ctx, sources):
    items = as_list(spec.get("items"))
    if not items:
        raise SpecError(f"第 {page} 页（next）没有 items")
    rows = []
    for it in items:
        if isinstance(it, str):
            it = {"task": it}
        sources.extend(str(x) for x in as_list(it.get("source")))
        rows.append([it.get("task", ""), it.get("when", ""), it.get("output", "")])
    _table(s, MARGIN_X, top, [wide(w) for w in (5.6, 2.0, 4.3)], ["任务", "预计完成", "产出 / 怎样算完成"], rows, page, ctx)


def discussion_slide(s, spec, top, page, ctx: Ctx, sources):
    qs = as_list(spec.get("questions") or spec.get("points"))
    if not qs:
        raise SpecError(f"第 {page} 页（discussion）没有 questions")
    n = len(qs)
    avail = BODY_BOTTOM - top
    h = min(1.15, (avail - 0.25 * (n - 1)) / n)
    for i, q in enumerate(qs):
        text = q if isinstance(q, str) else q.get("text", "")
        if isinstance(q, dict):
            sources.extend(str(x) for x in as_list(q.get("source")))
        y = top + i * (h + 0.25)
        circ = rect(s, MARGIN_X, y + (h - 0.62) / 2, 0.62, 0.62, ctx.theme["accent"], shape=MSO_SHAPE.OVAL, name="zy-skip-num")
        tf = circ.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = 0
        write_paras(tf, [Para(str(i + 1), bullet=False, bold=True, color=WHITE)], 20, ctx, align=PP_ALIGN.CENTER)
        paras = [Para(text, bullet=False)]
        size, ok = fit_size(paras, BODY_W - 1.1, h, sizes=(20, 19, 18, 17, 16, 15, 14))
        tb = add_box(s, MARGIN_X + 0.95, y, BODY_W - 0.95, h, anchor=MSO_ANCHOR.MIDDLE)
        write_paras(tb.text_frame, paras, size, ctx)
        if not ok:
            ctx.warnings.append(f"第 {page} 页第 {i + 1} 个问题太长，建议一句话问清楚")


def image_slide(s, spec, top, page, ctx: Ctx, sources):
    if not spec.get("image"):
        raise SpecError(f"第 {page} 页（image）没有 image")
    path = ctx.resolve(spec["image"])
    if not path.exists():
        raise SpecError(f"第 {page} 页的图片不存在：{spec['image']}")
    sources.append(ctx.rel(path))
    has_pts = bool(spec.get("points"))
    box_w = wide(7.6) if has_pts else BODY_W
    cap = spec.get("caption")
    box_h = BODY_BOTTOM - top - (0.45 if cap else 0)
    _place_picture(s, path, MARGIN_X, top, box_w, box_h)
    if cap:
        cb = add_box(s, MARGIN_X, top + box_h + 0.05, box_w, 0.4, name="zy-skip-caption")
        write_paras(cb.text_frame, [Para(cap, bullet=False, color=MUTED)], 12, ctx, align=PP_ALIGN.CENTER)
    if has_pts:
        side_points(s, spec, MARGIN_X + box_w + 0.4, top, BODY_W - box_w - 0.4, page, ctx, sources)
    ctx.manual.append(f"第 {page} 页的图片「{ctx.rel(path)}」是原图直接放入的，请确认是最新版本，坐标轴、单位、图例完整")


def _place_picture(s, path: Path, x, y, w, h):
    from PIL import Image

    with Image.open(path) as im:
        iw, ih = im.size
    scale = min(w / iw, h / ih)
    pw, ph = iw * scale, ih * scale
    s.shapes.add_picture(str(path), Inches(x + (w - pw) / 2), Inches(y + (h - ph) / 2), Inches(pw), Inches(ph))


def table_slide(s, spec, top, page, ctx: Ctx, sources):
    has_pts = bool(spec.get("points"))
    total_w = wide(8.0) if has_pts else BODY_W
    if spec.get("data"):
        path = ctx.resolve(spec["data"])
        t = dtl.load_table(path, spec.get("sheet"))
        sources.append(ctx.rel(path))
        cols = as_list(spec.get("columns")) or t.header
        idx = [t.col(c) for c in cols]
        rows = [[r[i] for i in idx] for r in t.rows]
        limit = spec.get("max_rows")
        if limit and len(rows) > limit:
            ctx.warnings.append(f"第 {page} 页表格只显示了前 {limit} 行（共 {len(rows)} 行）")
            rows = rows[:limit]
        header = [t.header[i] for i in idx]
    else:
        header = as_list(spec.get("columns"))
        rows = [as_list(r) for r in as_list(spec.get("rows"))]
        if not header or not rows:
            raise SpecError(f"第 {page} 页（table）需要 data（数据文件），或 columns + rows")
        sources.extend(str(x) for x in as_list(spec.get("source")))
    rows = [[str(c) for c in r] + [""] * (len(header) - len(r)) for r in rows]
    weights = [max(text_em(str(h)) + 1.5, *(min(text_em(r[i]), 16) + 1 for r in rows), 2.5) for i, h in enumerate(header)]
    widths = [total_w * w / sum(weights) for w in weights]
    _table(s, MARGIN_X, top, widths, header, rows, page, ctx)
    if has_pts:
        side_points(s, spec, MARGIN_X + total_w + 0.4, top, BODY_W - total_w - 0.4, page, ctx, sources)


# ---------- 图表 ----------

def chart_slide(s, spec, top, page, ctx: Ctx, sources):
    ch = spec.get("chart")
    if not isinstance(ch, dict) or not ch.get("data"):
        raise SpecError(f"第 {page} 页（chart）需要 chart.data（数据文件）")
    path = ctx.resolve(ch["data"])
    t = dtl.load_table(path, ch.get("sheet"))
    rel = ctx.rel(path)
    sources.append(rel)
    kind = ch.get("type", "bar")
    ys = [str(y) for y in as_list(ch.get("y"))]
    if not ys or not ch.get("x"):
        raise SpecError(f"第 {page} 页图表需要 x（横轴列）和 y（数值列）")
    x = str(ch["x"])
    agg = ch.get("agg", "mean" if kind == "bar" else "none")
    err = ch.get("error", "sd") if agg == "mean" else "none"
    rows, dropped = dtl.split_excluded(t, bool(ch.get("keep_all")))
    decs = {y: dtl.decimals_of([r[t.col(y)] for r in t.rows]) for y in ys}
    src_dec = max(decs.values())
    has_pts = bool(spec.get("points"))
    cw = wide(7.8) if has_pts else BODY_W
    ch_h = BODY_BOTTOM - top - 0.4
    title = spec.get("title", "")

    errors: list[list[float]] = []
    short = ""
    if kind == "scatter":
        data = XyChartData()
        xi = t.col(x)
        for y in ys:
            yi = t.col(y)
            ser = data.add_series(y)
            for r in rows:
                xv, yv = dtl.to_num(r[xi]), dtl.to_num(r[yi])
                if xv is not None and yv is not None:
                    ser.add_data_point(xv, yv)
        xl_type = XL_CHART_TYPE.XY_SCATTER
        what = f"「{'、'.join(ys)}」对「{x}」逐点绘制"
    elif agg == "mean":
        data = CategoryChartData()
        groups: list[str] = []
        per_y = []
        for y in ys:
            st = dtl.group_stats(t, rows, y, x)
            per_y.append(st)
            for g in st:
                if g.group not in groups:
                    groups.append(g.group)
            ctx.chart_blocks.append(dtl.stats_markdown(t, rel, y, x, st, dropped, ch.get("baseline"), decs[y],
                                                       purpose=f"第 {page} 页图表「{title}」"))
        data.categories = groups
        peaks = [max(abs(g.mean) for g in st) for st in per_y]
        if len(peaks) > 1 and min(peaks) > 0 and max(peaks) / min(peaks) > 10:
            ctx.warnings.append(f"第 {page} 页的几个数值列量级相差很大（{'、'.join(ys)}），放在一张图里小的那组几乎看不见，建议分成几张图")
        for y, st in zip(ys, per_y):
            m = {g.group: g for g in st}
            data.add_series(y, [round(m[g].mean, decs[y] + 2) if g in m else None for g in groups])
            if err in ("sd", "se"):
                errors.append([(getattr(m[g], err) or 0) if g in m else 0 for g in groups])
        xl_type = XL_CHART_TYPE.LINE_MARKERS if kind == "line" else XL_CHART_TYPE.COLUMN_CLUSTERED
        ns = sorted({g.n for st in per_y for g in st})
        n_txt = f"n = {ns[0]}" if len(ns) == 1 else f"每组 n = {ns[0]}–{ns[-1]}"
        err_txt = {"sd": "均值 ± 标准差", "se": "均值 ± 标准误"}.get(err, "均值")
        what = f"「{'、'.join(ys)}」按「{x}」分组，{err_txt}（{n_txt}）"
        short = f"{err_txt}，{n_txt}"
    else:
        data = CategoryChartData()
        xi = t.col(x)
        data.categories = [r[xi] for r in rows]
        for y in ys:
            yi = t.col(y)
            data.add_series(y, [dtl.to_num(r[yi]) for r in rows])
        xl_type = XL_CHART_TYPE.LINE_MARKERS if kind == "line" else XL_CHART_TYPE.COLUMN_CLUSTERED
        what = f"「{'、'.join(ys)}」逐行绘制（未做统计汇总）"

    gf = s.shapes.add_chart(xl_type, Inches(MARGIN_X), Inches(top), Inches(cw), Inches(ch_h), data)
    chart = gf.chart
    n_points = len(data.categories) if kind != "scatter" else 0
    # 均值标签和计算记录取同样的小数位（原始数据位数 + 2，去掉末尾的 0 由 Excel 格式做不到，统一按记录位数）
    label_decs = [decs[y] + 2 if agg == "mean" and kind != "scatter" else decs[y] for y in ys]
    _style_chart(chart, kind, ys, ch, ctx, label_decs, has_err=bool(errors), n_points=n_points)
    for ser, e in zip(chart.plots[0].series, errors):
        _error_bars(ser, e)

    parts = [f"数据：{Path(rel).name}"]
    if short:
        parts.append(short)
    if dropped:
        parts.append(f"已按备注剔除 {'、'.join(k for k, _ in dropped)}")
    note = " · ".join(parts)
    nb = add_box(s, MARGIN_X, top + ch_h + 0.02, cw, 0.36, name="zy-skip-chartnote")
    note_size = 10.5 if text_em(note) * 10.5 / 72 <= cw - 0.1 else 9
    write_paras(nb.text_frame, [Para(note, bullet=False, color=MUTED)], note_size, ctx)
    record = "；计算过程见 计算记录.md" if agg == "mean" and kind != "scatter" else ""
    drop_txt = f"；按数据备注剔除 {len(dropped)} 行（{'；'.join(f'{k}：{why}' for k, why in dropped)}）" if dropped else ""
    ctx.chart_notes.append(f"第 {page} 页「{title}」：{rel} 的{what}{drop_txt}{record}。图表数据由脚本直接读取原始文件生成，没有手工改动")
    if dropped:
        ctx.manual.append(f"第 {page} 页图表按数据备注剔除了 {'、'.join(k for k, _ in dropped)}，汇报时主动说明剔除原因")
    if has_pts:
        side_points(s, spec, MARGIN_X + cw + 0.4, top, BODY_W - cw - 0.4, page, ctx, sources)


def _style_chart(chart, kind, ys, ch, ctx: Ctx, decs: list[int], has_err: bool, n_points: int):
    style_font(chart.font, 13, color="374151", ctx=ctx)
    chart.has_title = False
    multi = len(ys) > 1
    chart.has_legend = multi
    if multi:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
    plot = chart.plots[0]
    colors = [ctx.theme["primary"], ctx.theme["accent"], *SERIES_COLORS[2:]]
    for i, ser in enumerate(plot.series):
        color = colors[i % len(colors)]
        if kind in ("line", "scatter"):
            ser.format.line.color.rgb = rgb(color)
            ser.format.line.width = Pt(2.25)
            ser.marker.style = XL_MARKER_STYLE.CIRCLE
            ser.marker.size = 8
            ser.marker.format.fill.solid()
            ser.marker.format.fill.fore_color.rgb = rgb(color)
            ser.marker.format.line.color.rgb = rgb(color)
            if kind == "scatter":
                ser.format.line.fill.background()
        else:
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = rgb(color)
            ser.invert_if_negative = False
    if kind == "bar":
        plot.gap_width = 70
        plot.overlap = -10 if multi else 0
    if ch.get("labels", kind != "scatter" and n_points * len(ys) <= 24):
        for ser, dec in zip(plot.series, decs):
            dl = ser.data_labels
            dl.show_value = True
            dl.number_format = "0" if dec == 0 else "0." + "0" * dec
            dl.number_format_is_linked = False
            if kind == "bar" and has_err:
                dl.position = XL_LABEL_POSITION.INSIDE_END
                style_font(dl.font, 12, bold=True, color=WHITE, ctx=ctx)
            else:
                dl.position = XL_LABEL_POSITION.OUTSIDE_END if kind == "bar" else XL_LABEL_POSITION.ABOVE
                style_font(dl.font, 12, bold=True, color="374151", ctx=ctx)
    va = chart.value_axis
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = rgb("E5E7EB")
    va.format.line.fill.background()
    style_font(va.tick_labels.font, 12, color=MUTED, ctx=ctx)
    if ch.get("y_min") is not None:
        va.minimum_scale = float(ch["y_min"])
    if ch.get("y_max") is not None:
        va.maximum_scale = float(ch["y_max"])
    ca = chart.category_axis
    ca.format.line.color.rgb = rgb("9CA3AF")
    ca.has_major_gridlines = False
    style_font(ca.tick_labels.font, 13, color="374151", ctx=ctx)
    for axis, key in ((va, "y_title"), (ca, "x_title")):
        label = ch.get(key)
        if label is None and key == "y_title" and not multi:
            label = ys[0]
        if label:
            axis.has_title = True
            axis.axis_title.text_frame.text = str(label)
            style_font(axis.axis_title.text_frame.paragraphs[0].runs[0].font, 12, color=MUTED, ctx=ctx)


def _error_bars(series, values: list[float]):
    ser = series._element
    eb = OxmlElement("c:errBars")
    if ser.getparent().tag == qn("c:lineChart"):
        d = OxmlElement("c:errDir")
        d.set("val", "y")
        eb.append(d)
    for tag, val in (("c:errBarType", "both"), ("c:errValType", "cust"), ("c:noEndCap", "0")):
        el = OxmlElement(tag)
        el.set("val", val)
        eb.append(el)
    for side in ("c:plus", "c:minus"):
        holder = OxmlElement(side)
        lit = OxmlElement("c:numLit")
        fc = OxmlElement("c:formatCode")
        fc.text = "General"
        lit.append(fc)
        cnt = OxmlElement("c:ptCount")
        cnt.set("val", str(len(values)))
        lit.append(cnt)
        for i, v in enumerate(values):
            pt = OxmlElement("c:pt")
            pt.set("idx", str(i))
            vv = OxmlElement("c:v")
            vv.text = f"{v:.6g}"
            pt.append(vv)
            lit.append(pt)
        holder.append(lit)
        eb.append(holder)
    sppr = OxmlElement("c:spPr")
    ln = OxmlElement("a:ln")
    ln.set("w", str(int(Pt(1.25))))
    fill = OxmlElement("a:solidFill")
    clr = OxmlElement("a:srgbClr")
    clr.set("val", "374151")
    fill.append(clr)
    ln.append(fill)
    sppr.append(ln)
    eb.append(sppr)
    anchor = ser.find(qn("c:cat"))
    if anchor is None:
        anchor = ser.find(qn("c:val"))
    anchor.addprevious(eb)


# ---------- 总装 ----------

RENDERERS = {
    "bullets": bullets_slide,
    "plan_review": plan_review_slide,
    "chart": chart_slide,
    "image": image_slide,
    "table": table_slide,
    "issues": issues_slide,
    "next": next_slide,
    "discussion": discussion_slide,
}
DEFAULT_TITLES = {"plan_review": "上周计划完成情况", "issues": "遇到的问题", "next": "下周计划", "discussion": "请老师指导"}


def build(spec: dict, ctx: Ctx) -> Presentation:
    slides = as_list(spec.get("slides"))
    if not slides:
        raise SpecError("内容文件里没有 slides")
    for i, sp in enumerate(slides, 2):
        if not isinstance(sp, dict) or sp.get("type") not in RENDERERS:
            raise SpecError(f"第 {i} 页的 type 不对：{sp.get('type') if isinstance(sp, dict) else sp!r}。可用：{'、'.join(SLIDE_TYPES)}")
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    cover(prs, spec, ctx)
    total = len(slides) + 1
    for i, sp in enumerate(slides, 2):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        title = sp.get("title") or DEFAULT_TITLES.get(sp["type"], "")
        sp = {**sp, "title": title}
        top = page_frame(s, title, i, total, ctx, sp.get("key"))
        sources: list[str] = []
        RENDERERS[sp["type"]](s, sp, top, i, ctx, sources)
        notes(s, sp, sources)
    lo, hi = PAGE_RANGE.get(ctx.kind, (5, 9))
    if not lo <= total <= hi:
        ctx.warnings.append(f"一共 {total} 页（含封面）。{ctx.kind}一般 {lo}～{hi} 页比较合适")
    return prs
