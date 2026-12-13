"""把作图方案导出成 PPT：每个元素都是 PPT 自己的形状，能单独选中、改字、改颜色、挪位置。

幻灯片尺寸就是画布尺寸（毫米），字号和图上一样，复制进别的 PPT 或 Word 也是原大小。
"""

import io
import math
import re

from lxml import etree
from matplotlib.colors import to_hex
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

import schematic_lib as lib
import vec_trace

EMU_MM = 36000
LOCAL = 100          # 自由曲线里的坐标单位：0.01 mm

# 图上用的中文字体名 → Office 认的名字
EA_NAME = {"黑体": "黑体", "宋体": "宋体", "微软雅黑": "微软雅黑"}
DEFAULT_Z = {"group": 0, "line": 1, "arrow": 1, "brace": 1, "text": 3}


def mm(v):
    return Emu(int(round(v * EMU_MM)))


def _hex(c):
    if c is None or c == "none":
        return None
    try:
        return to_hex(c).lstrip("#").upper()
    except ValueError:
        return "4D4D4D"


def _strip_style(shape):
    """add_shape 自带主题样式（蓝底、白字、阴影），去掉后全部自己设。"""
    st = shape._element.find(qn("p:style"))
    if st is not None:
        shape._element.remove(st)


def _set_fill(shape, color, alpha=1.0):
    h = _hex(color)
    if not h:
        shape.fill.background()
        return
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(h)
    if alpha < 1.0:
        clr = shape.fill._xPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
        a = etree.SubElement(clr, qn("a:alpha"))
        a.set("val", str(int(alpha * 100000)))


def _set_line(shape, color, lw, dashed=False):
    h = _hex(color)
    if not h or not lw:
        shape.line.fill.background()
        return
    shape.line.color.rgb = RGBColor.from_string(h)
    shape.line.width = Pt(lw)
    if dashed:
        shape.line.dash_style = MSO_LINE_DASH_STYLE.DASH


def _line_ends(shape, head=None, tail=None, size="med"):
    ln = shape.line._get_or_add_ln()
    for tag, kind in (("a:headEnd", head), ("a:tailEnd", tail)):
        if not kind:
            continue
        el = etree.SubElement(ln, qn(tag))
        el.set("type", kind)
        el.set("w", size)
        el.set("len", size)


# ---------------------------------------------------------------- 文字


_SUB = dict(zip(lib._SUB_CHARS, lib._SUB_ASCII))
_SUP = dict(zip(lib._SUP_CHARS, lib._SUP_ASCII))


def _runs(text):
    """把文字拆成 (片段, 上下标)。PbI₂ → [("PbI", 0), ("2", -1)]；也认 $_{2}$ 这种写法。"""
    out = []

    def push(s, k):
        if not s:
            return
        if out and out[-1][1] == k:
            out[-1] = (out[-1][0] + s, k)
        else:
            out.append((s, k))

    pos = 0
    for m in lib._MATH_SEG.finditer(text):
        _plain_runs(text[pos:m.start()], push)
        inner = m.group(0)[1:-1]
        for part in re.finditer(r"([_^])\{([^}]*)\}|([_^])(.)|([^_^]+)", inner):
            if part.group(1):
                push(part.group(2), -1 if part.group(1) == "_" else 1)
            elif part.group(3):
                push(part.group(4), -1 if part.group(3) == "_" else 1)
            else:
                push(part.group(5).replace("\\", ""), 0)
        pos = m.end()
    _plain_runs(text[pos:], push)
    return out


def _plain_runs(s, push):
    for ch in s:
        if ch in _SUB:
            push(_SUB[ch], -1)
        elif ch in _SUP:
            push(_SUP[ch], 1)
        else:
            push(ch, 0)


def _fill_text(tf, text, size, color, bold, italic, align, spec, line_spacing=1.35):
    latin = spec.get("_font_latin_want", "Arial")
    ea = EA_NAME.get(spec.get("_font_cjk_want"), "黑体")
    tf.clear()
    for i, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"left": PP_ALIGN.LEFT, "right": PP_ALIGN.RIGHT}.get(align, PP_ALIGN.CENTER)
        p.line_spacing = round(line_spacing / 1.2, 2)
        p.space_before = p.space_after = Pt(0)
        for seg, k in _runs(line) or [("", 0)]:
            r = p.add_run()
            r.text = seg
            f = r.font
            f.size = Pt(size)
            f.bold = bool(bold)
            f.italic = bool(italic)
            f.color.rgb = RGBColor.from_string(_hex(color) or "1A1A1A")
            f.name = latin
            rpr = r._r.get_or_add_rPr()
            lat = rpr.find(qn("a:latin"))
            eael = etree.Element(qn("a:ea"))
            eael.set("typeface", ea)
            lat.addnext(eael)
            if k:
                rpr.set("baseline", "-25000" if k < 0 else "30000")


def _text_frame(shape, pad, valign, wrap=True):
    tf = shape.text_frame
    tf.word_wrap = wrap
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = mm(pad)
    tf.margin_top = tf.margin_bottom = mm(min(pad, 0.5))
    tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "bottom": MSO_ANCHOR.BOTTOM}.get(valign, MSO_ANCHOR.MIDDLE)
    return tf


# ---------------------------------------------------------------- 自由曲线


def _freeform(shapes, subpaths, closed=True, name=None):
    """subpaths 是画布毫米坐标的子路径，段写法同 vec_trace：("M", p) / ("L", p) / ("C", p1, p2, p3) / ("Q", c, p)。"""
    pts = [pt for sp in subpaths for seg in sp for pt in seg[1:]]
    x0, y0 = min(p[0] for p in pts), min(p[1] for p in pts)
    x1, y1 = max(p[0] for p in pts), max(p[1] for p in pts)
    w, h = max(x1 - x0, 0.01), max(y1 - y0, 0.01)
    shape = shapes.add_shape(MSO_SHAPE.RECTANGLE, mm(x0), mm(y0), mm(w), mm(h))
    _strip_style(shape)
    if name:
        shape.name = name
    sppr = shape._element.spPr
    prst = sppr.find(qn("a:prstGeom"))
    geom = etree.Element(qn("a:custGeom"))
    for tag in ("a:avLst", "a:gdLst", "a:ahLst", "a:cxnLst"):
        etree.SubElement(geom, qn(tag))
    rect = etree.SubElement(geom, qn("a:rect"))
    for k, v in (("l", "l"), ("t", "t"), ("r", "r"), ("b", "b")):
        rect.set(k, v)
    lst = etree.SubElement(geom, qn("a:pathLst"))
    path = etree.SubElement(lst, qn("a:path"))
    path.set("w", str(max(1, round(w * LOCAL))))
    path.set("h", str(max(1, round(h * LOCAL))))
    if not closed:
        path.set("fill", "none")

    def pt(parent, p):
        e = etree.SubElement(parent, qn("a:pt"))
        e.set("x", str(round((p[0] - x0) * LOCAL)))
        e.set("y", str(round((p[1] - y0) * LOCAL)))

    tags = {"M": "a:moveTo", "L": "a:lnTo", "C": "a:cubicBezTo", "Q": "a:quadBezTo"}
    for sp in subpaths:
        for seg in sp:
            op = etree.SubElement(path, qn(tags[seg[0]]))
            for p in seg[1:]:
                pt(op, p)
        if closed:
            etree.SubElement(path, qn("a:close"))
    sppr.replace(prst, geom)
    return shape


# ---------------------------------------------------------------- 各类元素


def _box_like(shapes, e, spec, kind, bbox):
    x, y, w, h = bbox
    face, edge, tcol, lw = lib.style_of(e, spec)
    shape = shapes.add_shape(kind, mm(x), mm(y), mm(w), mm(h))
    _strip_style(shape)
    if kind == MSO_SHAPE.ROUNDED_RECTANGLE:
        shape.adjustments[0] = min(0.5, e.get("round", 1.2) / max(min(w, h), 0.01))
    _set_fill(shape, face, e.get("alpha", 1.0))
    _set_line(shape, edge, lw, e.get("dashed"))
    label = e.get("text") or e.get("label")
    tf = _text_frame(shape, e.get("pad", 1.0), e.get("valign", "center"))
    if label:
        _fill_text(tf, label, e.get("font_size", spec["_size"]), tcol, e.get("bold"), e.get("italic"),
                   e.get("align", "center"), spec, e.get("line_spacing", 1.35))
    return shape


def add_box(shapes, e, spec):
    r = e.get("round", 1.2)
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if r and r > 0 else MSO_SHAPE.RECTANGLE
    shape = _box_like(shapes, e, spec, kind, e["xywh"])
    sh = vec_trace.shadow_of(e)
    if sh:
        _outer_shadow(shape, sh)
    return shape


def _outer_shadow(shape, sh):
    """PPT 自带的外阴影（格式 → 阴影里能改）。"""
    sppr = shape._element.spPr
    lst = etree.SubElement(sppr, qn("a:effectLst"))
    o = etree.SubElement(lst, qn("a:outerShdw"))
    dist = math.hypot(sh["dx"], sh["dy"])
    o.set("blurRad", str(int(sh["blur"] * 2 * EMU_MM)))
    o.set("dist", str(int(dist * EMU_MM)))
    o.set("dir", str(int(math.degrees(math.atan2(sh["dy"], sh["dx"])) % 360 * 60000)))
    o.set("algn", "ctr")
    o.set("rotWithShape", "0")
    clr = etree.SubElement(o, qn("a:srgbClr"))
    clr.set("val", _hex(sh["color"]) or "000000")
    a = etree.SubElement(clr, qn("a:alpha"))
    a.set("val", str(int(min(1.0, sh["alpha"] * 1.6) * 100000)))


def add_circle(shapes, e, spec):
    cx, cy = e["center"]
    rx = e.get("rx", e.get("r", 5))
    ry = e.get("ry", e.get("r", 5))
    return _box_like(shapes, e, spec, MSO_SHAPE.OVAL, (cx - rx, cy - ry, 2 * rx, 2 * ry))


def add_polygon(shapes, e, spec):
    pts = [tuple(p) for p in e["points"]]
    face, edge, tcol, lw = lib.style_of(e, spec)
    sp = [("M", pts[0])] + [("L", p) for p in pts[1:]]
    shape = _freeform(shapes, [sp], closed=True)
    _set_fill(shape, face, e.get("alpha", 1.0))
    _set_line(shape, edge, lw, e.get("dashed"))
    if e.get("text"):
        tf = _text_frame(shape, e.get("pad", 1.0), e.get("valign", "center"))
        _fill_text(tf, e["text"], e.get("font_size", spec["_size"]), tcol, e.get("bold"), e.get("italic"),
                   e.get("align", "center"), spec)
    return shape


def _line_color(e, spec):
    col = e.get("color")
    if not isinstance(col, str):
        col = spec["_palette"][int(col or 0) % len(spec["_palette"])]
    elif col in spec.get("_roles", {}):
        col = spec["_roles"][col]
    return col


ARROW_ENDS = {
    "-|>": (None, "triangle"), "->": (None, "arrow"), "<|-|>": ("triangle", "triangle"),
    "<->": ("arrow", "arrow"), "<|-": ("triangle", None), "<-": ("arrow", None),
    "-": (None, None), "simple": (None, "triangle"), "|-|": (None, None),
}


def add_arrow(shapes, e, spec, arrow=True):
    pts = [tuple(p) for p in e["points"]]
    if len(pts) < 2 or pts[0] == pts[-1] and len(pts) == 2:
        return None
    col = _line_color(e, spec)
    lw = e.get("line_width", spec["_lw"])
    rad = e.get("curve", 0.0) if len(pts) == 2 else 0.0
    if rad:
        (ax_, ay), (bx, by) = pts
        mx, my = (ax_ + bx) / 2, (ay + by) / 2
        c = (mx - rad * (by - ay), my + rad * (bx - ax_))
        sp = [("M", pts[0]), ("Q", c, pts[1])]
    else:
        sp = [("M", pts[0])] + [("L", p) for p in pts[1:]]
    shape = _freeform(shapes, [sp], closed=False, name=e.get("id"))
    shape.fill.background()
    style = e.get("arrow_style", "-|>") if arrow else "-"
    style = {"实线箭头": "-|>", "细箭头": "->", "开放箭头": "->", "双向箭头": "<|-|>",
             "抑制箭头": "|-|", "无箭头": "-", "粗箭头": "simple", "虚线箭头": "-|>"}.get(style, style)
    _set_line(shape, col, lw * (2.2 if style == "simple" else 1), e.get("dashed"))
    head, tail = ARROW_ENDS.get(style, (None, "triangle"))
    # PPT 的箭头宽 = 线宽 × 倍数（sm 2、med 3、lg 5）。细线用 lg 才和 matplotlib 画的差不多大；
    # LibreOffice 预览会画得比 PowerPoint 大一圈，以 PowerPoint 为准
    _line_ends(shape, head, tail, "lg" if lw <= 1.5 else "med")
    if style == "|-|":
        # 抑制箭头：终点画一道短横
        (px, py), (qx, qy) = pts[-2], pts[-1]
        ux, uy = lib._norm((qx - px, qy - py))
        half = max(1.2, lw * 0.9)
        bar = [("M", (qx - uy * half, qy + ux * half)), ("L", (qx + uy * half, qy - ux * half))]
        b = _freeform(shapes, [bar], closed=False)
        b.fill.background()
        _set_line(b, col, lw * 1.3)
    return shape


def add_text(shapes, e, spec):
    text = e.get("text", "")
    if not text:
        return None
    size = e.get("font_size", spec["_size"])
    lines = text.split("\n")
    em = size * 0.3528
    w = max(lib.text_weight(re.sub(r"\$|[_^]\{|\}", "", ln)) for ln in lines) * em * 1.08 + 0.8
    h = len(lines) * em * e.get("line_spacing", 1.3) + 0.4
    x, y = e["xy"]
    ha, va = e.get("align", "center"), e.get("valign", "center")
    left = {"left": x, "right": x - w}.get(ha, x - w / 2)
    top = {"top": y, "bottom": y - h, "baseline": y - h}.get(va, y - h / 2)
    shape = shapes.add_textbox(mm(left), mm(top), mm(w), mm(h))
    tf = _text_frame(shape, 0, va, wrap=False)
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    col = e.get("color", "#1A1A1A")
    if not isinstance(col, str):
        col = spec["_palette"][int(col) % len(spec["_palette"])]
    _fill_text(tf, text, size, col, e.get("bold"), e.get("italic"), ha, spec, e.get("line_spacing", 1.3))
    if e.get("rotate"):
        shape.rotation = -float(e["rotate"])
    return shape


def add_brace(shapes, e, spec):
    x, y = e["xy"]
    length = e.get("length", 20)
    depth = e.get("depth", 2.0)
    d = e.get("direction", "right")
    pts = []
    for i in range(41):
        t = i / 40
        b = depth * math.sin(math.pi * t)
        pts.append({"right": (x + b, y + t * length), "left": (x - b, y + t * length),
                    "down": (x + t * length, y + b)}.get(d, (x + t * length, y - b)))
    shape = _freeform(shapes, [[("M", pts[0])] + [("L", p) for p in pts[1:]]], closed=False, name=e.get("id"))
    shape.fill.background()
    _set_line(shape, e.get("color", "#4D4D4D"), e.get("line_width", spec["_lw"]))
    return shape


def add_group(shapes, e, spec):
    if not e.get("frame", True):
        return None
    b = e["bbox"]
    face, edge, tcol, lw = lib.style_of(e, spec)
    pad = 0.6
    shape = shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, mm(b[0] - pad), mm(b[1] - pad),
                             mm(b[2] + 2 * pad), mm(b[3] + 2 * pad))
    _strip_style(shape)
    shape.adjustments[0] = min(0.5, 1.5 / max(min(b[2], b[3]), 0.01))
    _set_fill(shape, e.get("fill", "none"), e.get("alpha", 1.0))
    _set_line(shape, edge, lw, True)
    if e.get("id"):
        shape.name = e["id"]
    if e.get("text"):
        fs = e.get("font_size", spec["_size"])
        add_text(shapes, {"type": "text", "xy": [b[0] + 1.5, b[1] - fs * 0.3528 * 0.35], "text": e["text"],
                          "align": "left", "valign": "bottom", "font_size": fs, "color": tcol,
                          "bold": e.get("bold", True)}, spec)
    return shape


def add_image(shapes, e, spec, notes):
    x, y, w, h = e["xywh"]
    if e.get("trace"):
        paths, note = vec_trace.trace_element(e, spec)
        if not paths:
            return None
        grp = shapes.add_group_shape()
        for p in paths:
            s = _freeform(grp.shapes, p["subpaths"], closed=True)
            _set_fill(s, p["fill"], e.get("alpha", 1.0))
            s.line.fill.background()
        if e.get("id"):
            grp.name = e["id"]
        return grp
    img = vec_trace.erase(vec_trace.element_image(e, spec), e.get("erase"), e["xywh"])
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    pic = shapes.add_picture(buf, mm(x), mm(y), mm(w), mm(h))
    if e.get("id"):
        pic.name = e["id"]
    notes.append(e.get("id") or "（未命名图片）")
    return pic


ADDERS = {"box": add_box, "circle": add_circle, "ellipse": add_circle, "polygon": add_polygon,
          "arrow": add_arrow, "line": lambda s, e, spec: add_arrow(s, e, spec, arrow=False),
          "text": add_text, "brace": add_brace, "group": add_group}


def export_pptx(spec, path):
    """spec 是 schematic_lib.prepare 之后的方案（坐标、颜色、字体都已解析）。返回 (形状数, 位图元素列表, 问题)。"""
    prs = Presentation()
    prs.slide_width = mm(spec["width_mm"])
    prs.slide_height = mm(spec["height_mm"])
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = spec.get("background", "white")
    if bg not in (None, "none", "white", "#FFFFFF", "#ffffff"):
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor.from_string(_hex(bg))

    elems = [e for e in spec["elements"] if e.get("type") != "image" or True]
    order = sorted(range(len(elems)), key=lambda i: (elems[i].get("z", DEFAULT_Z.get(elems[i].get("type"), 2)), i))
    bitmaps, problems, n = [], [], 0
    for i in order:
        e = elems[i]
        t = e.get("type", "box")
        try:
            if t == "image":
                shape = add_image(slide.shapes, e, spec, bitmaps)
            elif t in ADDERS:
                shape = ADDERS[t](slide.shapes, e, spec)
            else:
                continue
        except Exception as ex:   # 一个元素出错不拖垮整张 PPT
            problems.append(f"元素 {e.get('id')}（{t}）没放进 PPT：{type(ex).__name__}: {ex}")
            continue
        if shape is not None:
            n += 1
            if e.get("id") and t not in ("image", "group", "arrow", "brace"):
                shape.name = e["id"]
    prs.save(path)
    return n, bitmaps, problems
