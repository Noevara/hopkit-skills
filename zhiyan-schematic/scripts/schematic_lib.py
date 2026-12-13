"""Hopkit 科研示意图 —— 渲染核心。

坐标系：单位是毫米（mm），原点在画布左上角，y 轴向下（和读论文的习惯一致）。
一份 JSON 描述图上有哪些元素、怎么摆，本模块负责画出来并做检查。

对外只有 render_spec() 一个入口，其它函数是实现细节。
"""

import copy
import json
import math
import os
import re

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.font_manager as fm
import numpy as np
from matplotlib.patches import (Circle, Ellipse, FancyArrowPatch, FancyBboxPatch,
                                Polygon, Rectangle)
from matplotlib.path import Path

MM = 1.0 / 25.4          # 毫米 → 英寸

# ---------------------------------------------------------------- 字体

# 按平台列出中文字体候选，找不到就依次往下试。
CJK_CANDIDATES = {
    "黑体": ["Heiti SC", "PingFang SC", "Hiragino Sans GB", "STHeiti", "Noto Sans CJK SC",
             "Source Han Sans SC", "Microsoft YaHei", "SimHei", "WenQuanYi Micro Hei", "Arial Unicode MS"],
    "宋体": ["Songti SC", "STSong", "SimSun", "Noto Serif CJK SC", "Source Han Serif SC",
             "Microsoft YaHei", "Arial Unicode MS"],
    "微软雅黑": ["Microsoft YaHei", "PingFang SC", "Heiti SC", "Noto Sans CJK SC", "Arial Unicode MS"],
}
LATIN_CANDIDATES = {
    "Arial": ["Arial", "Helvetica", "Helvetica Neue", "Liberation Sans", "DejaVu Sans"],
    "Times New Roman": ["Times New Roman", "Times", "Liberation Serif", "DejaVu Serif"],
}

_FONT_CACHE = {}


def _installed():
    names = set()
    for f in fm.fontManager.ttflist:
        names.add(f.name)
    return names


def resolve_font(want):
    """把一个字体名（可能是「黑体」或 Arial）解析成本机真实存在的字体名。"""
    if want in _FONT_CACHE:
        return _FONT_CACHE[want]
    have = _installed()
    chain = CJK_CANDIDATES.get(want) or LATIN_CANDIDATES.get(want) or [want]
    for name in chain:
        if name in have:
            _FONT_CACHE[want] = name
            return name
    for name in chain:
        if want in have:
            _FONT_CACHE[want] = want
            return want
    _FONT_CACHE[want] = "DejaVu Sans"
    return "DejaVu Sans"


# 中日韩文字、全角标点，以及 ℃ ℉ № 这类只有中文字体才带的符号
CJK_RE = re.compile("[\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef\u3000-\u303f\u2100-\u214f]")


def text_weight(s):
    """估算字符串的宽度（单位：em）。中文字符按 1 个字宽算，西文按 0.55。"""
    w = 0.0
    for ch in s:
        w += 1.0 if CJK_RE.match(ch) else 0.55
    return w


def wrap_text(text, max_em):
    """把文字按最大宽度（em）折行。尊重用户手写的换行符。"""
    if max_em <= 0:
        return text.split("\n")
    out = []
    for para in text.split("\n"):
        if not para:
            out.append("")
            continue
        line, cur = "", 0.0
        for ch in para:
            w = 1.0 if CJK_RE.match(ch) else 0.55
            if cur + w > max_em and line:
                out.append(line)
                line, cur = ch, w
            else:
                line += ch
                cur += w
        if line:
            out.append(line)
    return out


# ---------------------------------------------------------------- 几何工具


def _lerp(a, b, t):
    return (a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t)


def _norm(v):
    d = math.hypot(v[0], v[1])
    return (v[0] / d, v[1] / d) if d else (0.0, 0.0)


def box_anchor(box, side):
    """方框某条边的中心点。box 是 [x, y, w, h]。"""
    x, y, w, h = box
    return {
        "top": (x + w / 2, y), "bottom": (x + w / 2, y + h),
        "left": (x, y + h / 2), "right": (x + w, y + h / 2),
        "topleft": (x, y), "topright": (x + w, y),
        "bottomleft": (x, y + h), "bottomright": (x + w, y + h),
        "center": (x + w / 2, y + h / 2),
    }.get(side, (x + w / 2, y + h / 2))


def ellipse_anchor(cx, cy, rx, ry, side):
    """椭圆/圆形边界上的点。按角度取，保证箭头贴在边界上而不是圆心。"""
    deg = {"top": -90, "bottom": 90, "left": 180, "right": 0,
           "topleft": -135, "topright": -45, "bottomleft": 135, "bottomright": 45,
           "center": 0}.get(side, 0)
    a = math.radians(deg)
    return (cx + rx * math.cos(a), cy + ry * math.sin(a))


def boundary_point(elem, side):
    """取某个元素某条边的锚点，供箭头连接。"""
    t = elem.get("type")
    if t in ("box", "image"):
        return box_anchor(elem["xywh"], side)
    if t == "ellipse":
        return ellipse_anchor(*elem["center"], elem["rx"], elem["ry"], side)
    if t == "circle":
        r = elem["r"]
        return ellipse_anchor(*elem["center"], r, r, side)
    if t == "group":
        return box_anchor(elem["bbox"], side)
    c = elem.get("center") or (elem.get("xywh") or [0, 0, 0, 0])[:2]
    return tuple(c)


def default_side(elem, toward):
    """没有写 from_side 时，自动挑朝向目标的那条边。"""
    c = elem.get("_center", (0, 0))
    dx, dy = toward[0] - c[0], toward[1] - c[1]
    if abs(dx) >= abs(dy):
        return "right" if dx > 0 else "left"
    return "bottom" if dy > 0 else "top"


def elem_center(elem):
    t = elem.get("type")
    if t in ("box", "image", "group"):
        b = elem.get("xywh") or elem.get("bbox")
        return (b[0] + b[2] / 2, b[1] + b[3] / 2)
    if t in ("ellipse", "circle"):
        return tuple(elem["center"])
    if t in ("arrow", "line"):
        pts = elem.get("points") or []
        if not pts:
            return (0.0, 0.0)
        p1, p2 = pts[0], pts[-1]
        return ((p1[0] + p2[0]) / 2, (p1[1] + p2[1]) / 2)
    if t in ("polyline", "polygon"):
        pts = elem.get("points") or []
        if not pts:
            return (0.0, 0.0)
        return (sum(p[0] for p in pts) / len(pts), sum(p[1] for p in pts) / len(pts))
    if t == "text":
        return tuple(elem.get("xy") or (0.0, 0.0))
    if t == "brace":
        return tuple(elem.get("xy") or (0.0, 0.0))
    return (0.0, 0.0)


# ---------------------------------------------------------------- 样式解析


def resolve_color(val, palette, idx):
    if val is None:
        return palette[idx % len(palette)]
    if isinstance(val, str) and val in PALETTE_SOFT:
        return PALETTE_SOFT[val]
    return val


PALETTE_SOFT = {}          # 由 schematic.py 在加载 presets 后填


def style_of(elem, spec):
    """把一个元素的颜色相关字段解析成 (face, edge, text, lw)。

    支持三种写法：直接写颜色 / 写语义角色（"材料"）/ 写配色序号（数字）。
    """
    from presets import ROLE_COLORS, ROLE_EDGE
    pal = spec["_palette"]
    role = elem.get("role")
    idx = elem.get("color", 0)
    if isinstance(idx, str) and idx in ROLE_COLORS:
        role = idx
        idx = 0
    face = elem.get("fill")
    edge = elem.get("edge")
    if face is None:
        face = ROLE_COLORS.get(role, "none") if role else pal[int(idx) % len(pal)]
    if edge is None:
        edge = ROLE_EDGE.get(role, "#4D4D4D") if role else "#4D4D4D"
    if elem.get("fill") == "none":
        face = "none"
    text = elem.get("text_color", "#1A1A1A")
    lw = elem.get("line_width", spec["_lw"])
    return face, edge, text, lw


# ---------------------------------------------------------------- 元素绘制


def draw_box(ax, e, spec, checks):
    x, y, w, h = e["xywh"]
    face, edge, tcol, lw = style_of(e, spec)
    r = e.get("round", 1.2)
    ls = "--" if e.get("dashed") else "-"
    alpha = e.get("alpha", 1.0)
    if r and r > 0:
        patch = FancyBboxPatch((x + r, y + r), max(w - 2 * r, 0.1), max(h - 2 * r, 0.1),
                               boxstyle=f"round,pad={r},rounding_size={r}",
                               fc=face, ec=edge, lw=lw, ls=ls, alpha=alpha, zorder=e.get("z", 2))
    else:
        patch = Rectangle((x, y), w, h, fc=face, ec=edge, lw=lw, ls=ls, alpha=alpha, zorder=e.get("z", 2))
    ax.add_patch(patch)
    _draw_box_text(ax, e, (x, y, w, h), tcol, spec, checks)
    if e.get("shadow"):
        pass
    checks["elements"].append(("box", e.get("id"), (x, y, w, h)))


def font_for(text, spec):
    """按文字内容选字体：出现中文就用中文字体，否则用西文字体。

    英文期刊的 preset 里西文是 Arial、中文是黑体，分开选才不会出方框。
    中文字体（宋体/黑体）一般也带西文，所以含中文的串整串交给它就行。
    """
    if CJK_RE.search(text or ""):
        return spec.get("_font_cjk") or spec["_font"]
    return spec.get("_font_latin") or spec["_font"]


def _draw_box_text(ax, e, box, tcol, spec, checks):
    label = e.get("text") or e.get("label")
    if not label:
        return
    x, y, w, h = box
    pad = e.get("pad", 1.0)
    size = e.get("font_size", spec["_size"])
    align = e.get("align", "center")
    valign = e.get("valign", "center")

    # 中文字宽约等于字号，据此把方框内宽换算成可容纳的字符数
    max_em = (w - 2 * pad) / (size * 0.3528)      # pt → mm：1pt = 0.3528mm
    lines = wrap_text(label, max_em)
    line_h = size * 0.3528 * e.get("line_spacing", 1.35)
    total = line_h * len(lines)

    if valign == "center":
        ty = y + h / 2 - total / 2 + line_h * 0.36
    elif valign == "top":
        ty = y + pad + line_h * 0.36
    else:
        ty = y + h - pad - total + line_h * 0.36
    tx = {"center": x + w / 2, "left": x + pad, "right": x + w - pad}[align]
    ha = {"center": "center", "left": "left", "right": "right"}[align]
    bold = e.get("bold", False)
    ax.text(tx, ty, mathify("\n".join(lines)), ha=ha, va="top", fontsize=size, color=tcol,
            fontweight="bold" if bold else "normal", fontfamily=font_for(label, spec),
            linespacing=e.get("line_spacing", 1.35), zorder=e.get("z", 2) + 0.1)

    # 文字是否放得下：估算高度和实际可用高度比较
    if total > h - 0.5:
        checks["problems"].append(
            f"元素 {e.get('id')}：文字「{_clip(label)}」在方框里放不下"
            f"（需要约 {total:.1f} mm，框高 {h:.1f} mm），请加大方框、调小字号或缩短文字")


def draw_ellipse(ax, e, spec, checks):
    cx, cy = e["center"]
    rx = e.get("rx", e.get("r", 5))
    ry = e.get("ry", e.get("r", 5))
    face, edge, tcol, lw = style_of(e, spec)
    ls = "--" if e.get("dashed") else "-"
    ax.add_patch(Ellipse((cx, cy), rx * 2, ry * 2, fc=face, ec=edge, lw=lw, ls=ls,
                         alpha=e.get("alpha", 1.0), zorder=e.get("z", 2)))
    _draw_box_text(ax, e, (cx - rx, cy - ry, rx * 2, ry * 2), tcol, spec, checks)
    checks["elements"].append(("ellipse", e.get("id"), (cx - rx, cy - ry, rx * 2, ry * 2)))


def draw_circle(ax, e, spec, checks):
    cx, cy = e["center"]
    r = e["r"]
    face, edge, tcol, lw = style_of(e, spec)
    ax.add_patch(Circle((cx, cy), r, fc=face, ec=edge, lw=lw, ls="--" if e.get("dashed") else "-",
                        alpha=e.get("alpha", 1.0), zorder=e.get("z", 2)))
    _draw_box_text(ax, e, (cx - r, cy - r, 2 * r, 2 * r), tcol, spec, checks)
    checks["elements"].append(("circle", e.get("id"), (cx - r, cy - r, 2 * r, 2 * r)))


def draw_polygon(ax, e, spec, checks):
    pts = e["points"]
    face, edge, tcol, lw = style_of(e, spec)
    ax.add_patch(Polygon(pts, closed=True, fc=face, ec=edge, lw=lw, ls="--" if e.get("dashed") else "-",
                         alpha=e.get("alpha", 1.0), zorder=e.get("z", 2)))
    xs = [p[0] for p in pts]
    ys = [p[1] for p in pts]
    b = (min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys))
    _draw_box_text(ax, e, b, tcol, spec, checks)
    checks["elements"].append(("polygon", e.get("id"), b))


def draw_line(ax, e, spec, checks):
    pts = e["points"]
    col = e.get("color")
    if not isinstance(col, str):
        col = spec["_palette"][int(col or 0) % len(spec["_palette"])]
    lw = e.get("line_width", spec["_lw"])
    ls = e.get("dash", "--" if e.get("dashed") else "-")
    xs, ys = [p[0] for p in pts], [p[1] for p in pts]
    ax.plot(xs, ys, color=col, lw=lw, ls=ls, solid_capstyle="round",
            zorder=e.get("z", 1), alpha=e.get("alpha", 1.0))


def draw_arrow(ax, e, spec, checks):
    pts = e["points"]
    col = e.get("color")
    if not isinstance(col, str):
        col = spec["_palette"][int(col or 0) % len(spec["_palette"])]
    lw = e.get("line_width", spec["_lw"])
    style = e.get("arrow_style", "-|>")
    style = {"实线箭头": "-|>", "细箭头": "->", "开放箭头": "->", "双向箭头": "<|-|>",
             "抑制箭头": "|-|", "无箭头": "-", "粗箭头": "simple"}.get(style, style)
    ls = "--" if e.get("dashed") else "-"
    ms = e.get("head_size", max(8, lw * 6))
    rad = e.get("curve", 0.0)
    z = e.get("z", 1)
    if len(pts) == 2:
        ax.add_patch(FancyArrowPatch(pts[0], pts[1], arrowstyle=style, mutation_scale=ms,
                                     color=col, lw=lw, ls=ls, shrinkA=0, shrinkB=0,
                                     connectionstyle=f"arc3,rad={rad}", zorder=z,
                                     alpha=e.get("alpha", 1.0), joinstyle="miter"))
    else:
        # 折线箭头：前几段是普通线，最后一段带箭头
        xs = [p[0] for p in pts[:-1]]
        ys = [p[1] for p in pts[:-1]]
        ax.plot(xs, ys, color=col, lw=lw, ls=ls, solid_capstyle="round", zorder=z)
        ax.add_patch(FancyArrowPatch(pts[-2], pts[-1], arrowstyle=style, mutation_scale=ms,
                                     color=col, lw=lw, ls=ls, shrinkA=0, shrinkB=0, zorder=z))
    checks["arrows"].append((e.get("id"), tuple(pts[0]), tuple(pts[-1])))


def draw_text(ax, e, spec, checks):
    x, y = e["xy"]
    size = e.get("font_size", spec["_size"])
    col = e.get("color", "#1A1A1A")
    if not isinstance(col, str):
        col = spec["_palette"][int(col) % len(spec["_palette"])]
    rot = e.get("rotate", 0)
    ax.text(x, y, mathify(e.get("text", "")), ha=e.get("align", "center"), va=e.get("valign", "center"),
            fontsize=size, color=col, rotation=rot, fontfamily=font_for(e.get("text", ""), spec),
            fontweight="bold" if e.get("bold") else "normal",
            style="italic" if e.get("italic") else "normal",
            zorder=e.get("z", 3), linespacing=e.get("line_spacing", 1.3))


def draw_brace(ax, e, spec, checks):
    """花括号：用来把一组元素括起来标注，比如「同一批次」。"""
    x, y = e["xy"]
    length = e.get("length", 20)
    depth = e.get("depth", 2.0)
    direction = e.get("direction", "right")
    col = e.get("color", "#4D4D4D")
    lw = e.get("line_width", spec["_lw"])
    n = 40
    t = np.linspace(0, 1, n)
    bulge = depth * np.sin(np.pi * t)
    if direction == "right":
        xs, ys = x + bulge, y + t * length
    elif direction == "left":
        xs, ys = x - bulge, y + t * length
    elif direction == "down":
        xs, ys = x + t * length, y + bulge
    else:
        xs, ys = x + t * length, y - bulge
    ax.plot(xs, ys, color=col, lw=lw, zorder=e.get("z", 1))


def draw_image(ax, e, spec, checks):
    from PIL import Image
    path = e["path"]
    if not os.path.isabs(path):
        path = os.path.join(spec["_base"], path)
    if not os.path.exists(path):
        checks["problems"].append(f"元素 {e.get('id')}：找不到图片文件 {path}")
        return
    img = Image.open(path).convert("RGBA")
    x, y, w, h = e["xywh"]
    ax.imshow(np.asarray(img), extent=(x, x + w, y + h, y), zorder=e.get("z", 2),
              interpolation=e.get("interpolation", "lanczos"))
    if e.get("frame"):
        ax.add_patch(Rectangle((x, y), w, h, fc="none", ec=e.get("edge", "#4D4D4D"),
                               lw=e.get("line_width", spec["_lw"]), zorder=e.get("z", 2) + 1))
    checks["elements"].append(("image", e.get("id"), (x, y, w, h)))


def draw_group(ax, e, spec, checks):
    """分组：给一组元素画个底框和标题，或只做逻辑分组（frame=false）。"""
    b = e["bbox"]
    if not e.get("frame", True):
        return
    face, edge, tcol, lw = style_of(e, spec)
    ls = "--"
    ax.add_patch(FancyBboxPatch((b[0], b[1]), b[2], b[3],
                                boxstyle="round,pad=0.6,rounding_size=1.5",
                                fc=e.get("fill", "none"), ec=edge, lw=lw, ls=ls,
                                alpha=e.get("alpha", 1.0), zorder=e.get("z", 0)))
    if e.get("text"):
        fs = e.get("font_size", spec["_size"])
        ax.text(b[0] + 1.5, b[1] - fs * 0.3528 * 0.35, e["text"], ha="left", va="bottom",
                fontsize=fs, color=tcol,
                fontweight="bold" if e.get("bold", True) else "normal",
                fontfamily=font_for(e["text"], spec), zorder=1)
    checks["elements"].append(("group", e.get("id"), tuple(b)))


DRAWERS = {
    "box": draw_box, "ellipse": draw_ellipse, "circle": draw_circle,
    "polygon": draw_polygon, "line": draw_line, "arrow": draw_arrow,
    "text": draw_text, "brace": draw_brace, "image": draw_image, "group": draw_group,
}


def _clip(s, n=14):
    s = str(s).replace("\n", " ")
    return s if len(s) <= n else s[:n] + "…"


# ---------------------------------------------------------------- 元素预处理


def layout_grid(items, spec):
    """把 rows/cols 网格布局展开成具体坐标。给不爱算坐标的人用。"""
    g = spec.get("grid")
    if not g:
        return
    x0, y0 = g.get("origin", [10, 10])
    bw, bh = g["box"], g.get("size", [30, 14])
    gx, gy = g.get("gap", [8, 8])
    for i, item in enumerate(items):
        if item.get("_has_xy"):
            continue
        r, c = divmod(i, g.get("cols", 1))
        item["xywh"] = [x0 + c * (bw + gx), y0 + r * (bh + gy), bw, bh]


def preprocess(spec):
    """补齐推导字段：元素中心、箭头端点自动吸附到方框边界。"""
    spec.setdefault("_checks", {"problems": [], "warnings": [], "elements": [], "arrows": []})
    spec.setdefault("elements", [])
    by_id = {}
    for e in spec["elements"]:
        if e.get("id"):
            if e["id"] in by_id:
                spec["_checks"]["problems"].append(f"有两个元素的 id 都叫「{e['id']}」，id 必须唯一")
            by_id[e["id"]] = e
    for e in spec["elements"]:
        e["_has_xy"] = "xy" in e or "xywh" in e or "center" in e
    layout_grid(spec["elements"], spec)

    for e in spec["elements"]:
        if e.get("type") not in ("box", "image", "group") and "xywh" in e:
            e["type"] = "box"
        e["_center"] = elem_center(e)

    # 箭头：端点可以是 [x,y]、"元素id"、"元素id.边"
    for e in spec["elements"]:
        if e.get("type") not in ("arrow", "line"):
            continue
        pts = []
        for raw in e.get("points", []):
            pts.append(_resolve_pt(raw, by_id, spec))
        e["_raw_points"] = e.get("points")
        e["points"] = pts

    # 写 from/to 的简写箭头：自动吸附到边界
    for e in spec["elements"]:
        if e.get("type") != "arrow" or e.get("points"):
            continue
        src, dst = e.get("from"), e.get("to")
        if src is None or dst is None:
            spec["_checks"]["problems"].append(
                f"箭头 {e.get('id')} 缺少 from / to（或者用 points 直接写坐标）")
            e["points"] = [(0, 0), (0, 0)]
            continue
        a = _node(src, by_id, spec)
        b = _node(dst, by_id, spec)
        ac, bc = a["_center"], b["_center"]
        sa = e.get("from_side") or (default_side(a, bc) if a is not b else "right")
        sb = e.get("to_side") or (default_side(b, ac) if a is not b else "left")
        p1 = boundary_point(a, sa) if a.get("type") in ("box", "ellipse", "circle", "group", "image") else ac
        p2 = boundary_point(b, sb) if b.get("type") in ("box", "ellipse", "circle", "group", "image") else bc
        if e.get("route") == "ortho" or e.get("elbow"):
            # 折一拐还是折两拐，看箭头从哪条边出、进哪条边：
            # 任一端走左右边就横向折，否则纵向折。
            sides = {sa, sb}
            if sides & {"left", "right"}:
                mid = (p1[0] + p2[0]) / 2
                e["points"] = [p1, (mid, p1[1]), (mid, p2[1]), p2]
            else:
                midy = (p1[1] + p2[1]) / 2
                e["points"] = [p1, (p1[0], midy), (p2[0], midy), p2]
        else:
            e["points"] = [p1, p2]
        if e.get("gap"):
            g = e["gap"]
            e["points"][0] = _shift_along(p1, e["points"][1], g)
            e["points"][-1] = _shift_along(p2, e["points"][-2], g)

    # 箭头端点定下来之后再补中心，供后面的检查用
    for e in spec["elements"]:
        e["_center"] = elem_center(e)


def _shift_along(p, toward, d):
    u = _norm((toward[0] - p[0], toward[1] - p[1]))
    return (p[0] + u[0] * d, p[1] + u[1] * d)


def _node(raw, by_id, spec):
    if isinstance(raw, str):
        key = raw.split(".")[0]
        if key not in by_id:
            spec["_checks"]["problems"].append(f"箭头引用了不存在的元素 id「{raw}」")
            return {"_center": (0, 0), "type": "point"}
        return by_id[key]
    return {"_center": tuple(raw), "type": "point"}


def _resolve_pt(raw, by_id, spec):
    if isinstance(raw, (list, tuple)):
        return tuple(raw)
    if isinstance(raw, str):
        if "." in raw:
            key, side = raw.split(".", 1)
            if key in by_id:
                return boundary_point(by_id[key], side)
            spec["_checks"]["problems"].append(f"箭头端点引用了不存在的元素「{raw}」")
            return (0, 0)
        if raw in by_id:
            return by_id[raw]["_center"]
        spec["_checks"]["problems"].append(f"箭头端点引用了不存在的元素「{raw}」")
        return (0, 0)
    return (0, 0)


# ---------------------------------------------------------------- 出图检查


INK = 235


def check_render(fig, ax, spec, checks):
    """渲染后检查：中文字体有没有缺字、文字有没有超出画布、有没有压在一起。"""
    W, H = spec["width_mm"], spec["height_mm"]
    fig.canvas.draw()
    renderer = fig.canvas.get_renderer()

    # 1) 元素是否超出画布
    for kind, eid, b in checks["elements"]:
        x, y, w, h = b
        if x < -0.5 or y < -0.5 or x + w > W + 0.5 or y + h > H + 0.5:
            checks["problems"].append(
                f"元素 {eid}（{kind}）超出了画布：位置 x={x:.1f} y={y:.1f} 宽={w:.1f} 高={h:.1f}，"
                f"画布是 {W}×{H} mm")

    # 2) 文字是否超出画布
    for t in ax.texts:
        bb = t.get_window_extent(renderer=renderer).transformed(ax.transData.inverted())
        if bb.x0 < -1 or bb.x1 > W + 1 or bb.y0 < -1 or bb.y1 > H + 1:
            checks["warnings"].append(
                f"文字「{_clip(t.get_text())}」贴到或超出画布边缘（x {bb.x0:.1f}–{bb.x1:.1f}，"
                f"y {bb.y0:.1f}–{bb.y1:.1f}）")

    # 3) 方框互相重叠
    boxes = [(eid, b) for kind, eid, b in checks["elements"] if kind in ("box", "image")]
    for i in range(len(boxes)):
        for j in range(i + 1, len(boxes)):
            a_id, a = boxes[i]
            b_id, b = boxes[j]
            ox = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
            oy = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
            if ox > 1.0 and oy > 1.0:
                checks["warnings"].append(
                    f"元素 {a_id} 和 {b_id} 有重叠（横向 {ox:.1f} mm、纵向 {oy:.1f} mm），"
                    f"确认是有意叠放还是位置要挪一下")

    # 4) 箭头穿过不相干的方框
    for aid, p1, p2 in checks["arrows"]:
        for kind, eid, b in checks["elements"]:
            if kind != "box" or eid is None or eid in (aid or ""):
                continue
            if _seg_hits_rect(p1, p2, b):
                checks["warnings"].append(
                    f"箭头 {aid} 从 {_clip(str(p1))} 到 {_clip(str(p2))} 穿过方框 {eid}，"
                    f"确认是否要绕开")

    # 5) 字号小于期刊下限
    min_size = spec["_preset"]["min_size"]
    for t in ax.texts:
        if t.get_fontsize() < min_size - 0.01:
            checks["problems"].append(
                f"文字「{_clip(t.get_text())}」字号 {t.get_fontsize():g} 磅，"
                f"小于 {spec['_preset']['name']} 的下限 {min_size} 磅，投稿会被打回")


def _seg_hits_rect(p, q, rect, inset=1.0):
    x, y, w, h = rect
    x0, y0, x1, y1 = x + inset, y + inset, x + w - inset, y + h - inset
    if x1 <= x0 or y1 <= y0:
        return False
    # 端点矩形本身算穿过，这里只查中间部分
    for t in np.linspace(0.05, 0.95, 24):
        px = p[0] + (q[0] - p[0]) * t
        py = p[1] + (q[1] - p[1]) * t
        if x0 < px < x1 and y0 < py < y1:
            return True
    return False


def check_missing_glyphs(fig, ax, spec, checks):
    """缺字检测：每条文字都用它实际用的字体查一遍字符覆盖。"""
    try:
        from matplotlib.ft2font import FT2Font
    except Exception:
        return

    paths = {}
    for f in fm.fontManager.ttflist:
        paths.setdefault(f.name, f.fname)

    cmaps = {}

    def cmap_of(name):
        if name not in cmaps:
            p = paths.get(name)
            if not p:
                try:
                    p = fm.findfont(name, fallback_to_default=False)
                except Exception:
                    p = None
            cmaps[name] = FT2Font(p).get_charmap() if p else None
        return cmaps[name]

    missing = {}
    for t in ax.texts:
        cmap = cmap_of(t.get_fontproperties().get_name())
        if not cmap:
            continue
        # 数学排版的部分交给 matplotlib 自己的字体，不用本机字体查
        for ch in _plain_part(t.get_text()):
            if ord(ch) > 0x2000 and ord(ch) not in cmap:
                missing.setdefault(t.get_fontproperties().get_name(), set()).add(ch)

    for name, chars in missing.items():
        checks["problems"].append(
            f"字体「{name}」里没有这些字符：{''.join(sorted(chars))[:20]}，"
            f"图上会显示成方框。请换字体（字体字段）或把符号改成普通写法")


# Unicode 上下标 → mathtext，让没有这些字形的字体也能正常显示。
# 宋体、黑体、Times New Roman 普遍缺 U+2080–U+2089 和 U+207A–U+207F。
_SUB_CHARS = "₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎"
_SUP_CHARS = "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿⁱ"
_SUB_ASCII = "0123456789+-=()"
_SUP_ASCII = "0123456789+-=()ni"
_MATH_SEG = re.compile(r"\$[^$]*\$")


def mathify(text):
    """把上下标字符转成 mathtext：PbI₂ → PbI$_2$、MA⁺ → MA$^+$。

    已经手写过的 $...$ 段原样保留，避免张冠李戴。
    """
    if not text or not any(c in _SUB_CHARS or c in _SUP_CHARS for c in text):
        return text
    out = []
    last = 0
    for m in _MATH_SEG.finditer(text):
        out.append(_convert_scripts(text[last:m.start()]))
        out.append(m.group(0))
        last = m.end()
    out.append(_convert_scripts(text[last:]))
    return "".join(out)


def _convert_scripts(text):
    res, i = [], 0
    while i < len(text):
        ch = text[i]
        table, ascii_table, marker = (
            (_SUB_CHARS, _SUB_ASCII, "_") if ch in _SUB_CHARS else
            (_SUP_CHARS, _SUP_ASCII, "^") if ch in _SUP_CHARS else
            (None, None, None))
        if table is None:
            res.append(ch)
            i += 1
            continue
        run = []
        while i < len(text) and text[i] in table:
            run.append(ascii_table[table.index(text[i])])
            i += 1
        res.append("$%s{%s}$" % (marker, "".join(run)))
    return "".join(res)


def _plain_part(text):
    """去掉 mathtext 段，只留下要按本机字体查覆盖率的普通字符。"""
    return _MATH_SEG.sub("", text or "")


# ---------------------------------------------------------------- 主渲染


def render_spec(spec, out_dir, base_dir=".", stem=None, overwrite=False):
    """把一份作图方案渲染成图片，返回 (输出文件列表, 检查结果)。

    overwrite=True 时同名文件直接盖掉，给「改脚本重画」用——
    重画的是同一张图，不该越画越多。
    """
    from presets import PRESETS, PALETTES, ROLE_COLORS

    preset_name = spec.get("preset", "中文期刊")
    if preset_name not in PRESETS:
        raise SpecError(f"preset 写的是「{preset_name}」，可选：{'、'.join(PRESETS)}")
    preset = PRESETS[preset_name]

    pal_name = spec.get("palette", "okabe-ito")
    if pal_name not in PALETTES:
        raise SpecError(f"palette 写的是「{pal_name}」，可选：{'、'.join(PALETTES)}")
    palette = PALETTES[pal_name]

    # 尺寸：写了 width_mm / height_mm 就用写的，否则按栏宽
    W = spec.get("width_mm") or preset["widths"].get(spec.get("layout", "single"), preset["widths"]["single"])
    H = spec.get("height_mm") or spec.get("height") or 60
    if H > preset["max_height"]:
        H = preset["max_height"]

    want_latin = spec.get("font_latin") or preset["latin"]
    want_cjk = spec.get("font") if CJK_CANDIDATES.get(spec.get("font")) else preset["cjk"]
    if preset["lang"] == "zh":
        want_cjk = spec.get("font") or preset["cjk"]
    font = resolve_font(want_cjk)
    font_latin = resolve_font(want_latin)
    if want_cjk == want_latin:
        font = font_latin
    size = spec.get("font_size", preset["size"])
    lw = spec.get("line_width", preset["line_width"])
    bg = spec.get("background", "white")

    checks = {"problems": [], "warnings": [], "elements": [], "arrows": []}
    spec = dict(spec)
    spec.update({"_palette": palette, "_preset": preset, "_font": font,
                 "_font_cjk": font, "_font_latin": font_latin, "_size": size,
                 "_lw": lw, "_base": base_dir, "_checks": checks,
                 "width_mm": W, "height_mm": H})
    preprocess(spec)

    fig = plt.figure(figsize=(W * MM, H * MM))
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, W)
    ax.set_ylim(H, 0)                # y 轴向下，符合读图习惯
    ax.axis("off")
    ax.set_facecolor(bg)
    fig.patch.set_facecolor(bg)

    for e in spec.get("elements", []):
        t = e.get("type", "box")
        drawer = DRAWERS.get(t)
        if not drawer:
            checks["problems"].append(
                f"元素 {e.get('id')} 的 type 写的是「{t}」，不认识的类型。"
                f"可选：{'、'.join(DRAWERS)}")
            continue
        try:
            drawer(ax, e, spec, checks)
        except KeyError as ex:
            checks["problems"].append(f"元素 {e.get('id')}（{t}）缺少必填字段 {ex}")
        except Exception as ex:
            checks["problems"].append(f"元素 {e.get('id')}（{t}）画不出来：{type(ex).__name__}: {ex}")

    check_render(fig, ax, spec, checks)
    check_missing_glyphs(fig, ax, spec, checks)

    stem = stem or spec.get("title") or "示意图"
    stem = re.sub(r"[\\/:*?\"<>|]", "_", str(stem))
    if not overwrite:
        stem = _unique_stem(out_dir, stem)
    formats = spec.get("formats") or preset["formats"]
    dpi = spec.get("dpi", preset["dpi"])
    written = []
    for fmt in formats:
        p = os.path.join(out_dir, f"{stem}.{fmt}")
        kw = {"compress_level": 6} if fmt == "png" else None
        fig.savefig(p, format=fmt, dpi=dpi, facecolor=bg, bbox_inches=None,
                    **( {"pil_kwargs": kw} if kw else {} ))
        written.append(p)
    prev = os.path.join(out_dir, f"{stem}_预览.png")
    fig.savefig(prev, dpi=110, facecolor=bg)
    written.append(prev)
    plt.close(fig)
    return written, checks, stem, (W, H), font


def _unique_stem(out_dir, stem):
    if not any(os.path.exists(os.path.join(out_dir, f"{stem}.{f}"))
               for f in ("png", "pdf", "svg", "tif", "tiff")):
        return stem
    i = 2
    while any(os.path.exists(os.path.join(out_dir, f"{stem}_{i}.{f}"))
              for f in ("png", "pdf", "svg", "tif", "tiff")):
        i += 1
    return f"{stem}_{i}"


class SpecError(Exception):
    pass


def load_spec(path):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except json.JSONDecodeError as e:
        raise SpecError(
            f"作图方案不是合法的 JSON：第 {e.lineno} 行第 {e.colno} 列 —— {e.msg}\n"
            f"常见原因：用了中文引号「」‘’，或者最后一项后面多了一个逗号。")
    except FileNotFoundError:
        raise SpecError(f"找不到文件：{path}")
