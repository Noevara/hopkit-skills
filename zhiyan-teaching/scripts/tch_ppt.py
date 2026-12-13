"""课件 PPT：每一讲一个 .pptx。版式沿用组会汇报 PPT 的排版能力，行内公式转成可编辑文字，
单独成行的公式渲染成高清图片，讲稿写进备注，例题、练习可以分「出题页 / 解答页」两张放。"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from tch_math import FormulaError, Renderer, block_of, clip_rich, latex_runs, math_plain, split_inline
from tch_spec import LETTERS, PLACEHOLDER, Course, Exercise, Lesson, choice_letters, judge_word

SLIDE_W, SLIDE_H = 13.333, 7.5
MARGIN_X = 0.7
BODY_W = SLIDE_W - 2 * MARGIN_X
BODY_BOTTOM = 6.8

THEMES = {
    "蓝": {"primary": "1F3A5F", "accent": "D9822B", "tint": "EDF2F8", "soft": "C9D6E3"},
    "绿": {"primary": "0E4D4A", "accent": "C9A227", "tint": "E8F3F1", "soft": "BFD9D5"},
    "紫": {"primary": "3B2D5C", "accent": "D9822B", "tint": "F0EDF6", "soft": "D2CBE3"},
    "红": {"primary": "7A1F2B", "accent": "C9A227", "tint": "F7EDEE", "soft": "E2C6CA"},
}
TEXT, MUTED, LINE, ZEBRA, WHITE, OK = "1F2937", "6B7280", "D1D5DB", "F6F7F9", "FFFFFF", "2E7D32"
MATH_FONT = "Times New Roman"
DEFAULT_TITLES = {"objectives": "本节目标", "exercise": "课堂练习", "summary": "课堂小结"}


@dataclass
class Ctx:
    course: Course
    lesson: Lesson
    theme: dict
    renderer: Renderer
    footer: str
    font_ea: str = "Microsoft YaHei"
    font_latin: str = "Arial"
    warnings: list[str] = field(default_factory=list)
    manual: list[str] = field(default_factory=list)
    example_no: int = 0
    exercise_no: int = 0


# ---------------------------------------------------------------- 文字

def rgb(h: str) -> RGBColor:
    return RGBColor.from_string(h)


def style_font(font, size: float, bold=False, color=TEXT, ctx: Ctx | None = None, italic=False, latin=None):
    font.size = Pt(size)
    font.bold = bold
    font.italic = italic
    font.color.rgb = rgb(color)
    font.name = latin or (ctx.font_latin if ctx else "Arial")
    rpr = font._rPr
    for old in rpr.findall(qn("a:ea")):
        rpr.remove(old)
    el = OxmlElement("a:ea")
    el.set("typeface", ctx.font_ea if ctx else "Microsoft YaHei")
    rpr.find(qn("a:latin")).addnext(el)


def text_em(s: str) -> float:
    w = 0.0
    for ch in math_plain(s).replace("**", ""):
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
    rel_size: float = 0
    num: int = 0  # >0：自动编号（1. 2. 3.），从 num 开始
    gap: float | None = None


@dataclass
class Formula:
    latex: str
    align: str = "center"


def est_height(paras: list[Para], size: float, width_in: float, line=1.2, gap=0.45) -> float:
    total = 0.0
    for p in paras:
        sz = size + p.rel_size - (3 if p.level else 0)
        indent = (0.32 + 0.3 * p.level) if (p.bullet or p.num) else 0
        avail = max(width_in - indent - 0.1, 0.5)
        em = sz / 72
        lines = max(1, math.ceil(text_em(p.text) * em / avail))
        total += lines * em * line * 1.08 + sz * (gap if p.gap is None else p.gap) / 72
    return total + 0.1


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


def add_rich(p, text: str, size: float, ctx: Ctx, bold=False, color=TEXT):
    """一段文字：**加粗**、$行内公式$、【待…】（标红）。"""
    for part in re.split(r"(\*\*.+?\*\*)", text or ""):
        if not part:
            continue
        b = part.startswith("**") and part.endswith("**") and len(part) > 4
        if b:
            part = part[2:-2]
        col = ctx.theme["primary"] if b and not bold and color == TEXT else color
        for kind, v in split_inline(part):
            if kind == "t":
                pos = 0
                v = v.replace("\\$", "$")
                for m in PLACEHOLDER.finditer(v):
                    if m.start() > pos:
                        _run(p, v[pos:m.start()], size, ctx, bold or b, col)
                    _run(p, m.group(), size, ctx, True, "C62828")
                    pos = m.end()
                if pos < len(v):
                    _run(p, v[pos:], size, ctx, bold or b, col)
            else:
                try:
                    segs = latex_runs(v)
                except FormulaError:
                    _run(p, f"${v}$", size, ctx, bold or b, "C62828")
                    continue
                for s in segs:
                    r = _run(p, s.text, size, ctx, bold or b or s.bold, col, italic=s.italic, latin=MATH_FONT)
                    if s.script:
                        r.font._rPr.set("baseline", "30000" if s.script > 0 else "-25000")


def _run(p, text, size, ctx, bold, color, italic=False, latin=None):
    r = p.add_run()
    r.text = text
    style_font(r.font, size, bold=bold, color=color, ctx=ctx, italic=italic, latin=latin)
    return r


def write_paras(tf, paras: list[Para], size: float, ctx: Ctx, align=PP_ALIGN.LEFT, line=1.15, gap=0.45, first=True):
    for para in paras:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        sz = size + para.rel_size - (3 if para.level else 0)
        p.alignment = align
        p.line_spacing = line
        p.space_after = Pt(sz * (gap if para.gap is None else para.gap))
        add_rich(p, para.text, sz, ctx, para.bold, para.color)
        if para.num:
            _numbered(p, para.num, ctx)
        elif para.bullet:
            _bullet(p, para.level, ctx)


def _bullet(p, level: int, ctx: Ctx):
    ppr = p._p.get_or_add_pPr()
    ppr.set("marL", str(int(Inches(0.32 + 0.3 * level))))
    ppr.set("indent", str(-int(Inches(0.28))))
    clr = OxmlElement("a:buClr")
    c = OxmlElement("a:srgbClr")
    c.set("val", ctx.theme["accent"] if level == 0 else MUTED)
    clr.append(c)
    ppr.append(clr)
    sz = OxmlElement("a:buSzPct")
    sz.set("val", "60000" if level == 0 else "100000")
    ppr.append(sz)
    fnt = OxmlElement("a:buFont")
    fnt.set("typeface", "Arial")
    ppr.append(fnt)
    ch = OxmlElement("a:buChar")
    ch.set("char", "■" if level == 0 else "–")
    ppr.append(ch)


def _numbered(p, start: int, ctx: Ctx):
    ppr = p._p.get_or_add_pPr()
    ppr.set("marL", str(int(Inches(0.42))))
    ppr.set("indent", str(-int(Inches(0.42))))
    clr = OxmlElement("a:buClr")
    c = OxmlElement("a:srgbClr")
    c.set("val", ctx.theme["primary"])
    clr.append(c)
    ppr.append(clr)
    fnt = OxmlElement("a:buFont")
    fnt.set("typeface", "+mj-lt")
    ppr.append(fnt)
    an = OxmlElement("a:buAutoNum")
    an.set("type", "arabicPeriod")
    if start > 1:
        an.set("startAt", str(start))
    ppr.append(an)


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


def as_list(v) -> list:
    if v is None or v == "":
        return []
    return v if isinstance(v, list) else [v]


# ---------------------------------------------------------------- 文字 + 公式 混排

def items_of(points, numbered=False) -> list:
    """要点列表 → [Para | Formula]。整条是 $$...$$ 的变成公式图片；{text, sub} 支持二级要点。"""
    out, n = [], 0
    for pt in as_list(points):
        if isinstance(pt, dict):
            text, subs = str(pt.get("text", "")), as_list(pt.get("sub"))
        else:
            text, subs = str(pt), []
        blk = block_of(text)
        if blk is not None:
            out.append(Formula(blk))
        else:
            n += 1
            out.append(Para(text, bullet=not numbered, num=n if numbered else 0))
        for s in subs:
            sb = block_of(str(s))
            out.append(Formula(sb) if sb is not None else Para(str(s), level=1, color="4B5563"))
    return out


def _formula_size(size: float) -> float:
    return size * 1.15


def flow_height(items: list, size: float, w: float, ctx: Ctx) -> float:
    total, group = 0.0, []
    for it in items + [None]:
        if isinstance(it, Para):
            group.append(it)
            continue
        if group:
            total += est_height(group, size, w)
            group = []
        if isinstance(it, Formula):
            img = ctx.renderer.render(it.latex, _formula_size(size), TEXT)
            sc = min(1.0, (w - 0.2) / img.w_in)
            total += img.h_in * sc + 0.22
    return total


def fit_flow(items, w, h, ctx: Ctx, sizes=(22, 21, 20, 19, 18, 17, 16, 15, 14, 13, 12)) -> tuple[float, bool]:
    for s in sizes:
        if flow_height(items, s, w, ctx) <= h:
            return s, True
    return sizes[-1], False


def place_flow(slide, items, x, top, w, h, ctx: Ctx, size: float, color=TEXT, anchor_mid=False):
    """依次放文字框和公式图片。返回实际用掉的高度。"""
    y = top
    used = flow_height(items, size, w, ctx)
    if anchor_mid and used < h:
        y += (h - used) / 2
    group: list[Para] = []
    for it in items + [None]:
        if isinstance(it, Para):
            group.append(it)
            continue
        if group:
            gh = est_height(group, size, w)
            tb = add_box(slide, x, y, w, gh + 0.05)
            write_paras(tb.text_frame, [Para(**{**p.__dict__, "color": color if p.color == TEXT else p.color}) for p in group],
                        size, ctx)
            y += gh
            group = []
        if isinstance(it, Formula):
            img = ctx.renderer.render(it.latex, _formula_size(size), color)
            sc = min(1.0, (w - 0.2) / img.w_in)
            pw, ph = img.w_in * sc, img.h_in * sc
            px = x + (w - pw) / 2 if it.align == "center" else x + 0.4
            pic = slide.shapes.add_picture(str(img.path), Inches(px), Inches(y + 0.08), Inches(pw), Inches(ph))
            pic.name = "公式"
            _alt(pic, it.latex)
            if sc < 0.85:
                ctx.warnings.append(f"公式「{it.latex[:30]}」太宽，已缩小到 {sc:.0%}，建议拆成两行")
            y += ph + 0.22
    return y - top


def _alt(pic, latex: str):
    pic._element.nvPicPr.cNvPr.set("descr", f"LaTeX: {latex}")


# ---------------------------------------------------------------- 页面骨架

def page_frame(slide, title: str, page: int, total: int, ctx: Ctx, key: str | None = None) -> float:
    th = ctx.theme
    rect(slide, MARGIN_X, 0.5, 0.09, 0.52, th["accent"], name="zy-skip-bar")
    tb = add_box(slide, MARGIN_X + 0.22, 0.38, BODY_W - 0.3, 0.78, anchor=MSO_ANCHOR.MIDDLE)
    size = 28
    for size in (28, 26, 24, 22, 20):
        if est_height([Para(title, bullet=False)], size, BODY_W - 0.4, gap=0) <= 0.8:
            break
    else:
        ctx.warnings.append(f"第 {page} 页标题太长，建议压缩到一行（20 字以内）")
    write_paras(tb.text_frame, [Para(title, bullet=False, bold=True, color=th["primary"])], size, ctx)
    line = slide.shapes.add_connector(1, Inches(MARGIN_X), Inches(1.28), Inches(SLIDE_W - MARGIN_X), Inches(1.28))
    line.name = "zy-skip-rule"
    line.line.color.rgb = rgb(LINE)
    line.line.width = Pt(0.75)
    ft = add_box(slide, MARGIN_X, 7.0, 9, 0.3, name="zy-skip-footer", anchor=MSO_ANCHOR.MIDDLE)
    write_paras(ft.text_frame, [Para(ctx.footer, bullet=False, color=MUTED)], 10, ctx)
    pn = add_box(slide, SLIDE_W - MARGIN_X - 2, 7.0, 2, 0.3, name="zy-skip-page", anchor=MSO_ANCHOR.MIDDLE)
    write_paras(pn.text_frame, [Para(f"{page} / {total}", bullet=False, color=MUTED)], 10, ctx, align=PP_ALIGN.RIGHT)
    top = 1.5
    if key:
        paras = [Para(key, bullet=False, bold=True, color=th["primary"])]
        ok = est_height(paras, 18, BODY_W - 0.6) <= 0.62
        h = 0.68 if ok else 0.95
        box = rect(slide, MARGIN_X, top, BODY_W, h, th["tint"])
        rect(slide, MARGIN_X, top, 0.06, h, th["primary"], name="zy-skip-keybar")
        tf = box.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.3)
        tf.margin_right = Inches(0.2)
        write_paras(tf, paras, 18 if ok else 15, ctx)
        if not ok:
            ctx.warnings.append(f"第 {page} 页的 key（板书要点）偏长，建议一句话说完（30 字以内）")
        top += h + 0.3
    return top


def set_notes(slide, lines: list[str]):
    text = "\n".join(x for x in lines if x is not None).strip()
    if text:
        slide.notes_slide.notes_text_frame.text = math_plain(text)


def _chip(slide, x, y, text, ctx: Ctx, fill=None, color=WHITE, size=14, w=None):
    w = w or (text_em(text) * size / 72 + 0.4)
    c = rect(slide, x, y, w, 0.42, fill or ctx.theme["accent"], shape=MSO_SHAPE.ROUNDED_RECTANGLE, name="zy-skip-chip")
    tf = c.text_frame
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    write_paras(tf, [Para(text, bullet=False, bold=True, color=color)], size, ctx, align=PP_ALIGN.CENTER)
    return w


# ---------------------------------------------------------------- 各类页面

def cover(prs, ctx: Ctx):
    c, L, th = ctx.course, ctx.lesson, ctx.theme
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = rgb(th["primary"])
    rect(s, 9.6, -1.8, 6.2, 6.2, blend(th["primary"], "FFFFFF", 0.08), shape=MSO_SHAPE.OVAL, name="zy-skip-deco1")
    rect(s, 11.2, 4.6, 3.6, 3.6, blend(th["primary"], "FFFFFF", 0.14), shape=MSO_SHAPE.OVAL, name="zy-skip-deco2")
    chip = add_box(s, 0.9, 1.25, 9, 0.45, anchor=MSO_ANCHOR.MIDDLE)
    label = c.course + (f" · 第 {L.no} 讲" if len(c.lessons) > 1 else "")
    write_paras(chip.text_frame, [Para(label, bullet=False, color=th["soft"], bold=True)], 16, ctx)
    rect(s, 0.9, 1.85, 0.9, 0.07, th["accent"], name="zy-skip-coverbar")
    tb = add_box(s, 0.9, 2.15, 10.2, 2.0)
    size = 40
    for size in (40, 36, 34, 32, 30, 28):
        if est_height([Para(L.title, bullet=False)], size, 10.0, line=1.1, gap=0) <= 1.9:
            break
    write_paras(tb.text_frame, [Para(L.title, bullet=False, bold=True, color=WHITE)], size, ctx, line=1.1, gap=0)
    info = []
    who = "　　".join(x for x in [f"主讲：{c.teacher}" if c.teacher else "", c.school] if x)
    if who:
        info.append(who)
    tail = " · ".join(x for x in [c.audience, c.semester] if x)
    if tail:
        info.append(tail)
    if info:
        ib = add_box(s, 0.9, 5.35, 10, 1.2, name="zy-skip-coverinfo")
        write_paras(ib.text_frame, [Para(t, bullet=False, color=WHITE if i == 0 else th["soft"]) for i, t in enumerate(info)],
                    16, ctx, gap=0.5)
    return s


def objectives_slide(s, sp, top, page, ctx: Ctx):
    pts = as_list(sp.get("points")) or [t for _, t in ctx.lesson.objectives]
    if not pts:
        raise ValueError("本节目标页没有内容：写 points，或在这一讲写 objectives")
    n = len(pts)
    avail = BODY_BOTTOM - top
    h = min(1.1, (avail - 0.22 * (n - 1)) / n)
    for i, q in enumerate(pts):
        y = top + i * (h + 0.22)
        circ = rect(s, MARGIN_X, y + (h - 0.6) / 2, 0.6, 0.6, ctx.theme["accent"], shape=MSO_SHAPE.OVAL, name="zy-skip-num")
        tf = circ.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = 0
        write_paras(tf, [Para(str(i + 1), bullet=False, bold=True, color=WHITE)], 20, ctx, align=PP_ALIGN.CENTER)
        paras = [Para(str(q), bullet=False, gap=0)]
        size = 22
        for size in (22, 21, 20, 19, 18, 17, 16, 15, 14):
            if est_height(paras, size, BODY_W - 1.1) <= h:
                break
        else:
            ctx.warnings.append(f"第 {page} 页第 {i + 1} 条目标太长，建议一句话写清楚")
        tb = add_box(s, MARGIN_X + 0.95, y, BODY_W - 0.95, h, anchor=MSO_ANCHOR.MIDDLE)
        write_paras(tb.text_frame, paras, size, ctx)


def bullets_slide(s, sp, top, page, ctx: Ctx):
    items = items_of(sp.get("points"), numbered=bool(sp.get("numbered")))
    if not items:
        raise ValueError(f"第 {page} 页（bullets）没有 points")
    has_img = bool(sp.get("image"))
    w = 6.9 if has_img else BODY_W
    h = BODY_BOTTOM - top
    size, ok = fit_flow(items, w, h, ctx)
    place_flow(s, items, MARGIN_X, top, w, h, ctx, size)
    if not ok:
        ctx.warnings.append(f"第 {page} 页要点太多，字号缩到 12 号仍放不下，建议拆成两页")
    if has_img:
        _picture(s, ctx.course.resolve(sp["image"]), MARGIN_X + w + 0.4, top, BODY_W - w - 0.4, h - (0.45 if sp.get("caption") else 0))
        if sp.get("caption"):
            cb = add_box(s, MARGIN_X + w + 0.4, BODY_BOTTOM - 0.4, BODY_W - w - 0.4, 0.4)
            write_paras(cb.text_frame, [Para(sp["caption"], bullet=False, color=MUTED)], 12, ctx, align=PP_ALIGN.CENTER)


def formula_slide(s, sp, top, page, ctx: Ctx):
    fs = [block_of(f) if block_of(f) is not None else f.strip().strip("$") for f in as_list(sp.get("formula"))]
    if not fs:
        raise ValueError(f"第 {page} 页（formula）没有 formula")
    where = as_list(sp.get("where"))
    points = items_of(sp.get("points"))
    th = ctx.theme
    imgs = [ctx.renderer.render(f, 34, th["primary"]) for f in fs]
    gap = 0.25
    box_h = sum(min(1.0, (BODY_W - 1.0) / im.w_in) * im.h_in for im in imgs) + gap * (len(imgs) - 1) + 0.7
    rest = BODY_BOTTOM - top - box_h - 0.3
    if rest < 1.0 and (where or points):
        scale = max(0.55, (BODY_BOTTOM - top - 1.3 - 0.7) / max(box_h - 0.7, 0.1))
        imgs = [ctx.renderer.render(f, 34 * scale, th["primary"]) for f in fs]
        box_h = sum(min(1.0, (BODY_W - 1.0) / im.w_in) * im.h_in for im in imgs) + gap * (len(imgs) - 1) + 0.7
        rest = BODY_BOTTOM - top - box_h - 0.3
    rect(s, MARGIN_X, top, BODY_W, box_h, th["tint"])
    rect(s, MARGIN_X, top, 0.06, box_h, th["primary"], name="zy-skip-keybar")
    y = top + 0.35
    for f, im in zip(fs, imgs):
        sc = min(1.0, (BODY_W - 1.0) / im.w_in)
        if sc < 0.85:
            ctx.warnings.append(f"第 {page} 页的公式太宽，已缩小到 {sc:.0%}")
        pic = s.shapes.add_picture(str(im.path), Inches(MARGIN_X + (BODY_W - im.w_in * sc) / 2), Inches(y),
                                   Inches(im.w_in * sc), Inches(im.h_in * sc))
        pic.name = "公式"
        _alt(pic, f)
        y += im.h_in * sc + gap
    y = top + box_h + 0.3
    items = []
    if where:
        items.append(Para("式中：", bullet=False, bold=True, color=MUTED, rel_size=-2, gap=0.2))
        items += [Para(str(x), rel_size=-2) for x in where]
    items += points
    if items:
        size, ok = fit_flow(items, BODY_W, rest, ctx, sizes=(20, 19, 18, 17, 16, 15, 14, 13, 12))
        place_flow(s, items, MARGIN_X, y, BODY_W, rest, ctx, size)
        if not ok:
            ctx.warnings.append(f"第 {page} 页公式下面的说明太多，建议拆页")


def _picture(s, path: Path, x, y, w, h):
    from PIL import Image

    with Image.open(path) as im:
        iw, ih = im.size
    scale = min(w / iw, h / ih)
    pw, ph = iw * scale, ih * scale
    s.shapes.add_picture(str(path), Inches(x + (w - pw) / 2), Inches(y + (h - ph) / 2), Inches(pw), Inches(ph))


def _card(s, x, y, w, h, label: str, items, ctx: Ctx, page, what, fill=None, sizes=(22, 21, 20, 19, 18, 17, 16, 15, 14, 13, 12)):
    rect(s, x, y, w, h, fill or ctx.theme["tint"])
    lw = _chip(s, x + 0.25, y + 0.22, label, ctx, size=14)
    inner_w = w - 0.5
    size, ok = fit_flow(items, inner_w, h - 0.85, ctx, sizes=sizes)
    place_flow(s, items, x + 0.25, y + 0.75, inner_w, h - 0.85, ctx, size)
    if not ok:
        ctx.warnings.append(f"第 {page} 页{what}文字太多，放不下，建议拆页或精简")
    return lw


def example_slide(s, sp, top, page, ctx: Ctx, part: str = "full", no: int = 0):
    """part：full 题目 + 解答；problem 只出题；solution 题目缩小 + 解答。"""
    th = ctx.theme
    prob = items_of(sp.get("problem"))
    for it in prob:
        if isinstance(it, Para):
            it.bullet = False
    fig = sp.get("figure")
    steps = items_of(sp.get("steps"))
    for it in steps:
        if isinstance(it, Para) and it.level == 0:
            it.bullet = False
    if sp.get("answer"):
        steps.append(Para("答：" + str(sp["answer"]).removeprefix("答：").removeprefix("答:"), bullet=False, bold=True,
                          color=th["primary"]))
    label = f"例 {no}" if no else "例题"
    fig_w = 3.6 if fig else 0
    total_h = BODY_BOTTOM - top
    if part == "problem":
        _card(s, MARGIN_X, top, BODY_W - (fig_w + 0.3 if fig else 0), total_h, label, prob, ctx, page, "（例题题目）")
        if fig:
            _picture(s, ctx.course.resolve(fig), MARGIN_X + BODY_W - fig_w, top, fig_w, total_h)
        return
    pw = BODY_W - (fig_w + 0.3 if fig else 0)
    psize, _ = fit_flow(prob, pw - 0.5, 10, ctx, sizes=(18,))
    ph = min(max(flow_height(prob, 18 if part == "full" else 16, pw - 0.5, ctx) + 0.9, 1.4), total_h * 0.45)
    _card(s, MARGIN_X, top, pw, ph, label, prob, ctx, page, "（例题题目）", sizes=(18, 17, 16, 15, 14, 13, 12))
    if fig:
        _picture(s, ctx.course.resolve(fig), MARGIN_X + BODY_W - fig_w, top, fig_w, ph)
    y = top + ph + 0.25
    if not steps:
        return
    sol = [Para("解：", bullet=False, bold=True, color=th["accent"], gap=0.15)] + steps
    size, ok = fit_flow(sol, BODY_W, BODY_BOTTOM - y, ctx, sizes=(20, 19, 18, 17, 16, 15, 14, 13, 12))
    place_flow(s, sol, MARGIN_X, y, BODY_W, BODY_BOTTOM - y, ctx, size)
    if not ok:
        ctx.warnings.append(f"第 {page} 页例题解答太长，放不下。建议把 reveal 设为 true（出题、解答分两页），或精简步骤")


def _ex_items(e: Exercise, no: int, ctx: Ctx, reveal: bool) -> list:
    out = [Para(f"**{no}.** " + (f"（{e.type[:-1]}）" if e.type in ("判断题", "填空题") else "") + e.stem, bullet=False, gap=0.25)]
    if e.options:
        right = set(choice_letters(e.answer)) if reveal else set()
        opts = [(LETTERS[k], o) for k, o in enumerate(e.options)]
        longest = max(text_em(o) for _, o in opts)
        per = 4 if longest <= 7 else 2 if longest <= 18 else 1
        for i in range(0, len(opts), per):
            row = opts[i:i + per]
            txt = "　　".join((f"**{k}. {o}** ✓" if k in right else f"{k}. {o}") for k, o in row)
            out.append(Para(txt, bullet=False, rel_size=-1, gap=0.15, color=OK if reveal and any(k in right for k, _ in row) and per == 1 else TEXT))
    if reveal:
        ans = judge_word(e.answer) if e.type == "判断题" else e.answer
        if e.type != "选择题":
            out.append(Para(f"答案：{ans}", bullet=False, bold=True, color=OK, gap=0.15))
        for it in items_of(e.solution) if e.solution else []:
            if isinstance(it, Para):
                it.bullet, it.rel_size, it.color = False, -2, "4B5563"
            out.append(it)
    out[-1].gap = 0.6
    return out


def exercise_slide(s, sp, top, page, ctx: Ctx, reveal=False, start=1):
    exs = ctx.course.ex_by_id()
    items = []
    for k, x in enumerate(as_list(sp.get("exercises"))):
        items += _ex_items(exs[x], start + k, ctx, reveal)
    if sp.get("tip"):
        items.append(Para(sp["tip"], bullet=False, color=MUTED, rel_size=-3))
    size, ok = fit_flow(items, BODY_W, BODY_BOTTOM - top, ctx, sizes=(22, 21, 20, 19, 18, 17, 16, 15, 14, 13, 12))
    place_flow(s, items, MARGIN_X, top, BODY_W, BODY_BOTTOM - top, ctx, size)
    if not ok:
        ctx.warnings.append(f"第 {page} 页练习题放不下，建议一页放一两道题")


def table_slide(s, sp, top, page, ctx: Ctx):
    header = [str(x) for x in as_list(sp.get("columns"))]
    rows = [[str(c) for c in as_list(r)] for r in as_list(sp.get("rows"))]
    if not header or not rows:
        raise ValueError(f"第 {page} 页（table）需要 columns 和 rows")
    rows = [r + [""] * (len(header) - len(r)) for r in rows]
    pts = items_of(sp.get("points"))
    pts_h = flow_height(pts, 16, BODY_W, ctx) if pts else 0
    max_h = BODY_BOTTOM - top - (pts_h + 0.2 if pts else 0)
    weights = [max(text_em(h) + 1.5, *(min(text_em(r[i]), 16) + 1 for r in rows), 2.5) for i, h in enumerate(header)]
    widths = [BODY_W * w / sum(weights) for w in weights]
    size = 16
    for size in (18, 17, 16, 15, 14, 13, 12, 11):
        th_ = sum(max(max(est_height([Para(v, bullet=False)], size, w - 0.2, gap=0.15) + 0.1 for v, w in zip(row, widths)), 0.42)
                  for row in [header, *rows])
        if th_ <= max_h:
            break
    else:
        ctx.warnings.append(f"第 {page} 页表格放不下，建议拆页或删减")
    gf = s.shapes.add_table(len(rows) + 1, len(header), Inches(MARGIN_X), Inches(top), Inches(BODY_W), Inches(0.42 * (len(rows) + 1)))
    tbl = gf.table
    for i, w in enumerate(widths):
        tbl.columns[i].width = Inches(w)
    for r in range(len(rows) + 1):
        tbl.rows[r].height = Inches(0.42)
        for c in range(len(header)):
            cell = tbl.cell(r, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(ctx.theme["primary"] if r == 0 else (ZEBRA if r % 2 == 0 else WHITE))
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Inches(0.1)
            cell.margin_top = cell.margin_bottom = Inches(0.05)
            cell.text_frame.word_wrap = True
            if r == 0:
                write_paras(cell.text_frame, [Para(header[c], bullet=False, bold=True, color=WHITE)], size, ctx)
            else:
                write_paras(cell.text_frame, [Para(rows[r - 1][c], bullet=False, bold=(c == 0 and bool(sp.get("first_bold"))))],
                            size, ctx, gap=0.1)
    if pts:
        y = min(top + th_ + 0.3, BODY_BOTTOM - pts_h)
        place_flow(s, pts, MARGIN_X, y, BODY_W, pts_h, ctx, 16)


def image_slide(s, sp, top, page, ctx: Ctx):
    path = ctx.course.resolve(sp["image"])
    pts = items_of(sp.get("points"))
    box_w = 7.6 if pts else BODY_W
    cap = sp.get("caption")
    box_h = BODY_BOTTOM - top - (0.45 if cap else 0)
    _picture(s, path, MARGIN_X, top, box_w, box_h)
    if cap:
        cb = add_box(s, MARGIN_X, top + box_h + 0.05, box_w, 0.4, name="zy-skip-caption")
        write_paras(cb.text_frame, [Para(cap, bullet=False, color=MUTED)], 12, ctx, align=PP_ALIGN.CENTER)
    if pts:
        w = BODY_W - box_w - 0.4
        size, ok = fit_flow(pts, w, BODY_BOTTOM - top, ctx, sizes=(18, 17, 16, 15, 14, 13, 12))
        place_flow(s, pts, MARGIN_X + box_w + 0.4, top, w, BODY_BOTTOM - top, ctx, size)
        if not ok:
            ctx.warnings.append(f"第 {page} 页图片旁的文字太多，建议 3 条以内")
    ctx.manual.append(f"第 {page} 页的图片「{sp['image']}」：请确认图是对的、清楚，有出处的注明出处")


def two_column_slide(s, sp, top, page, ctx: Ctx):
    cols = [sp.get("left") or {}, sp.get("right") or {}]
    if not all(isinstance(c, dict) and c.get("points") for c in cols):
        raise ValueError(f"第 {page} 页（two_column）需要 left 和 right，各写 title 和 points")
    gap = 0.4
    w = (BODY_W - gap) / 2
    h = BODY_BOTTOM - top
    fills = [ctx.theme["tint"], blend(ctx.theme["accent"], "FFFFFF", 0.88)]
    chips = [None, blend(ctx.theme["accent"], "000000", 0.05)]
    for i, col in enumerate(cols):
        x = MARGIN_X + i * (w + gap)
        rect(s, x, top, w, h, fills[i])
        if col.get("title"):
            _chip(s, x + 0.25, top + 0.22, str(col["title"]), ctx, fill=chips[i] or ctx.theme["primary"], size=15)
        items = items_of(col["points"])
        y0 = top + (0.8 if col.get("title") else 0.25)
        size, ok = fit_flow(items, w - 0.5, h - (y0 - top) - 0.15, ctx, sizes=(20, 19, 18, 17, 16, 15, 14, 13, 12))
        place_flow(s, items, x + 0.25, y0, w - 0.5, h - (y0 - top) - 0.15, ctx, size)
        if not ok:
            ctx.warnings.append(f"第 {page} 页{'左' if i == 0 else '右'}栏文字太多，建议精简")


def section_slide(prs, sp, ctx: Ctx, no: int, page: int, total: int):
    th = ctx.theme
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = rgb(th["primary"])
    rect(s, -1.5, 3.2, 5.0, 5.0, blend(th["primary"], "FFFFFF", 0.07), shape=MSO_SHAPE.OVAL, name="zy-skip-deco1")
    nb = add_box(s, 1.2, 2.0, 3.0, 1.6, anchor=MSO_ANCHOR.MIDDLE)
    write_paras(nb.text_frame, [Para(f"{no:02d}", bullet=False, bold=True, color=th["accent"])], 72, ctx)
    rect(s, 4.2, 2.25, 0.06, 1.1, th["soft"], name="zy-skip-bar")
    tb = add_box(s, 4.6, 2.0, 7.8, 1.6, anchor=MSO_ANCHOR.MIDDLE)
    paras = [Para(sp.get("title", ""), bullet=False, bold=True, color=WHITE, gap=0.2)]
    if sp.get("subtitle"):
        paras.append(Para(sp["subtitle"], bullet=False, color=th["soft"], rel_size=-14))
    write_paras(tb.text_frame, paras, 36, ctx)
    pn = add_box(s, SLIDE_W - MARGIN_X - 2, 7.0, 2, 0.3, name="zy-skip-page", anchor=MSO_ANCHOR.MIDDLE)
    write_paras(pn.text_frame, [Para(f"{page} / {total}", bullet=False, color=th["soft"])], 10, ctx, align=PP_ALIGN.RIGHT)
    return s


def summary_slide(s, sp, top, page, ctx: Ctx):
    items = items_of(sp.get("points"), numbered=True)
    hw = as_list(sp.get("homework")) if sp.get("homework") not in (None, True) else (ctx.lesson.homework if sp.get("homework", True) else [])
    exs = ctx.course.ex_by_id()
    hw = [f"习题 {h}：{clip_rich(exs[h].stem.split(chr(10))[0], 36)}" if h in exs else str(h) for h in hw]
    hw_h = 0
    if hw:
        hw_items = [Para(x, bullet=True, rel_size=-2) for x in hw]
        hw_h = min(est_height(hw_items, 18, BODY_W - 0.5) + 0.85, 2.6)
    main_h = BODY_BOTTOM - top - (hw_h + 0.3 if hw else 0)
    if items:
        size, ok = fit_flow(items, BODY_W, main_h, ctx)
        place_flow(s, items, MARGIN_X, top, BODY_W, main_h, ctx, size)
        if not ok:
            ctx.warnings.append(f"第 {page} 页小结太长，建议 3～5 条")
    if hw:
        _card(s, MARGIN_X, BODY_BOTTOM - hw_h, BODY_W, hw_h, "课后作业", [Para(x, rel_size=-2) for x in hw], ctx, page,
              "（课后作业）", sizes=(18, 17, 16, 15, 14, 13, 12))


RENDER = {"objectives": objectives_slide, "bullets": bullets_slide, "formula": formula_slide, "table": table_slide,
          "image": image_slide, "two_column": two_column_slide, "summary": summary_slide}


# ---------------------------------------------------------------- 总装

@dataclass
class Plan:
    stage: int
    sp: dict
    part: str = "full"  # example: problem / solution；exercise: ask / answer
    no: int = 0
    start: int = 1


def plan_pages(L: Lesson) -> list[Plan]:
    out, ex_no, q_no = [], 0, 0
    for si, st in enumerate(L.process):
        for sp in st.slides:
            t = sp["type"]
            if t == "example":
                ex_no += 1
                if sp.get("reveal"):
                    out += [Plan(si, sp, "problem", ex_no), Plan(si, sp, "solution", ex_no)]
                else:
                    out.append(Plan(si, sp, "full", ex_no))
            elif t == "exercise":
                start = q_no + 1
                q_no += len(as_list(sp.get("exercises")))
                out.append(Plan(si, sp, "ask", start=start))
                if sp.get("reveal", True):
                    out.append(Plan(si, sp, "answer", start=start))
            else:
                out.append(Plan(si, sp))
    return out


def build_lesson(ctx: Ctx) -> Presentation:
    L = ctx.lesson
    plans = plan_pages(L)
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    cov = cover(prs, ctx)
    set_notes(cov, [f"本讲 {L.periods:g} 课时（{L.periods * ctx.course.lesson_minutes:g} 分钟）。",
                    "教学环节：" + "→".join(f"{s.name}（{s.minutes:g} 分钟）" for s in L.process if s.minutes is not None)])
    total = len(plans) + 1
    sec_no = 0
    exs = ctx.course.ex_by_id()
    for page, pl in enumerate(plans, 2):
        st = L.process[pl.stage]
        sp, t = pl.sp, pl.sp["type"]
        stage_note = f"【{st.name}】" + (f"本环节约 {st.minutes:g} 分钟" if st.minutes is not None else "")
        if t == "section":
            sec_no += 1
            s = section_slide(prs, sp, ctx, int(sp.get("no") or sec_no), page, total)
            set_notes(s, [stage_note, *map(str, as_list(sp.get("notes")))])
            continue
        s = prs.slides.add_slide(prs.slide_layouts[6])
        title = sp.get("title") or DEFAULT_TITLES.get(t) or (f"例 {pl.no}" if t == "example" else st.name)
        if t == "exercise" and pl.part == "answer":
            title = f"{title}（答案）"
        if t == "example" and pl.part == "solution":
            title = f"{title}（解答）" if sp.get("title") else f"例 {pl.no}（解答）"
        top = page_frame(s, title, page, total, ctx, sp.get("key") if pl.part in ("full", "problem", "ask") else None)
        notes = [stage_note, *map(str, as_list(sp.get("notes")))]
        if t == "example":
            example_slide(s, sp, top, page, ctx, pl.part, pl.no)
            if pl.part == "problem":
                notes.append("下一页是解答。先让学生想一想、说思路，再翻页。")
        elif t == "exercise":
            exercise_slide(s, sp, top, page, ctx, reveal=pl.part == "answer", start=pl.start)
            for k, x in enumerate(as_list(sp.get("exercises"))):
                e = exs[x]
                notes.append(f"第 {pl.start + k} 题（{e.id}）答案：{judge_word(e.answer) if e.type == '判断题' else e.answer}"
                             + (f"；解析：{e.solution}" if e.solution else ""))
            if pl.part == "ask" and sp.get("reveal", True):
                notes.append("下一页是答案。")
        else:
            RENDER[t](s, sp, top, page, ctx)
        set_notes(s, notes)
    n_min = L.periods * ctx.course.lesson_minutes
    if total > n_min * 0.8:
        ctx.warnings.append(f"一共 {total} 页，{n_min:g} 分钟的课平均每页不到 1 分钟，页数偏多")
    return prs
