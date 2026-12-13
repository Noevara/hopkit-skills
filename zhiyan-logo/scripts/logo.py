"""Logo 设计：按名称、风格出 8 种文字 Logo 方案（总览图 + 每个方案的 SVG / PNG）；选定一个出全套文件：
彩色、黑色、反白的 SVG / PDF / 透明底 PNG，图标版各尺寸和 favicon，头像，标志规范图和应用预览；
核对 Logo 图片小尺寸看不看得清、颜色多少、是不是透明底，名称里的品牌名、地名和不能注册的字样，字体能不能免费商用。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import glob
import json
import math
import os
import re
import sys
from pathlib import Path

import hk_route as hk
import logo_rules as R

U = 100  # 名称字号（单位），其余按它的比例
SVG_NS = "http:" + "//www.w3.org/2000/svg"  # SVG 文件规定要写的命名空间标识，只是一个名字，不会去联网
_fonts = {}
_pil = {}
CUSTOM = {"黑": None, "宋": None}


# ---------------------------------------------------------------- 字体

def font_dirs():
    home = Path.home()
    win = os.environ.get("WINDIR", r"C:\Windows")
    ds = [home / "Library/Fonts", Path("/Library/Fonts"), Path("/System/Library/Fonts"),
          Path("/System/Library/Fonts/Supplemental"), Path(win) / "Fonts",
          Path(os.environ.get("LOCALAPPDATA", str(home))) / "Microsoft/Windows/Fonts",
          home / ".local/share/fonts", home / ".fonts"]
    out = [d for d in ds if d.is_dir()]
    for d in ("/usr/share/fonts", "/usr/local/share/fonts"):
        if os.path.isdir(d):
            out += [Path(x) for x in glob.glob(d + "/**/", recursive=True)]
    return out


def all_font_files():
    fs = []
    for d in font_dirs():
        try:
            fs += [p for p in d.iterdir() if p.suffix.lower() in (".ttf", ".ttc", ".otf")]
        except OSError:
            pass
    return fs


def pick_face(path):
    """ttc 里挑粗一点的简体那一个"""
    if not str(path).lower().endswith(".ttc"):
        return 0
    from fontTools.ttLib import TTCollection
    try:
        names = [str(f["name"].getDebugName(4) or "") for f in TTCollection(str(path), lazy=True).fonts]
    except Exception:
        return 0
    for want in (r"SC.*(Bold|Medium)|(Bold|Medium).*SC", r"SC|GB|简", r"Bold|Medium|Heavy"):
        for i, n in enumerate(names):
            if re.search(want, n) and "Light" not in n:
                return i
    return 0


def find_font(role):
    """返回 (路径, ttc 序号, 能否免费商用 True/False/None)"""
    if CUSTOM.get(role):
        p = Path(CUSTOM[role]).expanduser()
        if not p.is_file():
            raise hk.UserError(f"字体文件不存在：{p}")
        free = next((fr for pat, _, fr in R.FONTS if re.search(pat, p.name, re.I)), None)
        return str(p), pick_face(p), free
    files = all_font_files()
    for want in (role, "黑"):
        for pat, r, free in R.FONTS:
            if r != want:
                continue
            hit = sorted(p for p in files if re.search(pat, p.name, re.I))
            if hit:
                return str(hit[0]), pick_face(hit[0]), free
    raise hk.UserError("电脑上没找到中文字体：用 --font 指定一个 .ttf / .otf 字体文件（推荐能免费商用的" + R.FREE_TIP + "）")


class Font:
    def __init__(self, role):
        from fontTools.ttLib import TTFont
        self.path, self.idx, self.free = find_font(role)
        self.tt = TTFont(self.path, fontNumber=self.idx, lazy=True)
        self.upm = self.tt["head"].unitsPerEm
        self.cmap = self.tt.getBestCmap()
        self.gs = self.tt.getGlyphSet()
        self.hmtx = self.tt["hmtx"]
        self.name = str(self.tt["name"].getDebugName(4) or Path(self.path).stem)

    def has(self, ch):
        return ord(ch) in self.cmap

    def adv(self, ch):
        g = self.cmap.get(ord(ch))
        if g is None:
            return 1.0 if ord(ch) > 0x2E80 else 0.5
        return self.hmtx[g][0] / self.upm

    def width(self, s, size, sp=0.0):
        if not s:
            return 0.0
        return sum(self.adv(c) for c in s) * size + sp * size * (len(s) - 1)

    def outline(self, ch, x, y, size, rot=0.0, cx=None, cy=None):
        """字形轮廓（绝对坐标，y 向下）：[('M',x,y),('L',x,y),('C',x1,y1,x2,y2,x,y),('Z',)]"""
        from fontTools.pens.basePen import BasePen
        g = self.cmap.get(ord(ch))
        if g is None:
            return []
        s = size / self.upm
        ca, sa = math.cos(math.radians(rot)), math.sin(math.radians(rot))

        def tf(p):
            px, py = x + p[0] * s, y - p[1] * s
            if rot and cx is not None:
                dx, dy = px - cx, py - cy
                px, py = cx + dx * ca - dy * sa, cy + dx * sa + dy * ca
            return px, py

        out = []

        class Pen(BasePen):
            def _moveTo(self, p):
                out.append(("M",) + tf(p))

            def _lineTo(self, p):
                out.append(("L",) + tf(p))

            def _curveToOne(self, a, b, c):
                out.append(("C",) + tf(a) + tf(b) + tf(c))

            def _qCurveToOne(self, a, b):
                p0 = self._getCurrentPoint()
                c1 = (p0[0] + 2 / 3 * (a[0] - p0[0]), p0[1] + 2 / 3 * (a[1] - p0[1]))
                c2 = (b[0] + 2 / 3 * (a[0] - b[0]), b[1] + 2 / 3 * (a[1] - b[1]))
                out.append(("C",) + tf(c1) + tf(c2) + tf(b))

            def _closePath(self):
                out.append(("Z",))

            _endPath = _closePath

        self.gs[g].draw(Pen(self.gs))
        return out


def fonts():
    if not _fonts:
        _fonts["黑"] = Font("黑")
        try:
            _fonts["宋"] = Font("宋")
        except hk.UserError:
            _fonts["宋"] = _fonts["黑"]
    return _fonts


def pil_font(role, px):
    from PIL import ImageFont
    f = fonts()[role]
    key = (f.path, f.idx, int(round(px)))
    if key not in _pil:
        _pil[key] = ImageFont.truetype(f.path, max(4, int(round(px))), index=f.idx)
    return _pil[key]


# ---------------------------------------------------------------- 颜色

def hexrgb(s):
    s = s.lstrip("#")
    return tuple(int(s[i:i + 2], 16) for i in (0, 2, 4))


def lum(rgb):
    def ch(c):
        c = c / 255
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = (ch(c) for c in rgb[:3])
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast(a, b):
    la, lb = sorted((lum(a), lum(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


def cmyk(rgb):
    r, g, b = (c / 255 for c in rgb)
    k = 1 - max(r, g, b)
    if k >= 1:
        return 0, 0, 0, 100
    return tuple(round(v * 100) for v in ((1 - r - k) / (1 - k), (1 - g - k) / (1 - k), (1 - b - k) / (1 - k), k))


def color_of(s, what):
    s = str(s).strip()
    if re.match(r"^#?[0-9a-fA-F]{6}$", s):
        return "#" + s.lstrip("#").upper()
    k = s.rstrip("色")
    if k in R.COLORS:
        return R.COLORS[k]
    raise hk.UserError(f"{what} 写 {'、'.join(R.COLORS)}，或者 #RRGGBB（不认识「{s}」）")


# ---------------------------------------------------------------- 画面：图形用单位坐标（y 向下），颜色写 P 主色 / S 辅色 / K 字色 / W 底色

def T(s, x, y, size, fill="K", sp=0.0, role="黑"):
    return {"t": "text", "s": s, "x": x, "y": y, "size": size, "fill": fill, "sp": sp, "role": role}


def T_center(s, cx, y, size, fill="K", sp=0.0, role="黑"):
    w = fonts()[role].width(s, size, sp)
    return T(s, cx - w / 2, y, size, fill, sp, role)


def glyph_box(it):
    return it["cx"] - it["size"] / 2, it["cy"] - it["size"] / 2, it["cx"] + it["size"] / 2, it["cy"] + it["size"] / 2


def item_box(it):
    t, sw = it["t"], it.get("sw", 0) / 2
    if t == "rect":
        return it["x"] - sw, it["y"] - sw, it["x"] + it["w"] + sw, it["y"] + it["h"] + sw
    if t == "circle":
        return it["cx"] - it["r"] - sw, it["cy"] - it["r"] - sw, it["cx"] + it["r"] + sw, it["cy"] + it["r"] + sw
    if t == "poly":
        xs, ys = [p[0] for p in it["pts"]], [p[1] for p in it["pts"]]
        return min(xs) - sw, min(ys) - sw, max(xs) + sw, max(ys) + sw
    if t == "line":
        return min(it["x1"], it["x2"]) - sw, min(it["y1"], it["y2"]) - sw, max(it["x1"], it["x2"]) + sw, max(it["y1"], it["y2"]) + sw
    if t == "text":
        w = fonts()[it["role"]].width(it["s"], it["size"], it["sp"])
        return it["x"], it["y"] - 0.88 * it["size"], it["x"] + w, it["y"] + 0.12 * it["size"]
    return glyph_box(it)


def scene_box(items):
    bs = [item_box(i) for i in items]
    return min(b[0] for b in bs), min(b[1] for b in bs), max(b[2] for b in bs), max(b[3] for b in bs)


def text_glyphs(it):
    """把一行字拆成 (字, 左边 x, 基线 y, 字号)"""
    f = fonts()[it["role"]]
    x, out = it["x"], []
    for c in it["s"]:
        out.append((c, x, it["y"], it["size"]))
        x += f.adv(c) * it["size"] + it["sp"] * it["size"]
    return out


def glyph_origin(it):
    f = fonts()[it["role"]]
    return it["cx"] - f.adv(it["ch"]) * it["size"] / 2, it["cy"] + 0.38 * it["size"]


def outlines(it):
    f = fonts()[it["role"]]
    if it["t"] == "text":
        out = []
        for c, x, y, sz in text_glyphs(it):
            out += f.outline(c, x, y, sz)
        return out
    x, y = glyph_origin(it)
    return f.outline(it["ch"], x, y, it["size"], it.get("rot", 0), it["cx"], it["cy"])


def frame(items, pad, square=False):
    x0, y0, x1, y1 = scene_box(items)
    p = pad * max(x1 - x0, y1 - y0)
    x0, y0, x1, y1 = x0 - p, y0 - p, x1 + p, y1 + p
    if square:
        w, h = x1 - x0, y1 - y0
        d = max(w, h)
        x0, x1 = x0 - (d - w) / 2, x1 + (d - w) / 2
        y0, y1 = y0 - (d - h) / 2, y1 + (d - h) / 2
    return x0, y0, x1, y1


def col(cm, k):
    if k in (None, "none"):
        return None
    return cm.get(k, k)


def to_svg(items, cm, bg=None, pad=0.06, square=False):
    x0, y0, x1, y1 = frame(items, pad, square)
    w, h = x1 - x0, y1 - y0
    f = lambda v: f"{v:.2f}".rstrip("0").rstrip(".")
    out = [f'<svg xmlns="{SVG_NS}" viewBox="{f(x0)} {f(y0)} {f(w)} {f(h)}" '
           f'width="{f(w * 4)}" height="{f(h * 4)}">']
    if bg:
        out.append(f'<rect x="{f(x0)}" y="{f(y0)}" width="{f(w)}" height="{f(h)}" fill="{bg}"/>')
    for it in items:
        fill, stroke = col(cm, it.get("fill")), col(cm, it.get("stroke"))
        st = f' fill="{fill or "none"}"' + (f' stroke="{stroke}" stroke-width="{f(it["sw"])}"' if stroke else "")
        t = it["t"]
        if t == "rect":
            out.append(f'<rect x="{f(it["x"])}" y="{f(it["y"])}" width="{f(it["w"])}" height="{f(it["h"])}" '
                       f'rx="{f(it.get("r", 0))}"{st}/>')
        elif t == "circle":
            out.append(f'<circle cx="{f(it["cx"])}" cy="{f(it["cy"])}" r="{f(it["r"])}"{st}/>')
        elif t == "poly":
            out.append(f'<polygon points="{" ".join(f(a) + "," + f(b) for a, b in it["pts"])}"{st}/>')
        elif t == "line":
            out.append(f'<line x1="{f(it["x1"])}" y1="{f(it["y1"])}" x2="{f(it["x2"])}" y2="{f(it["y2"])}" '
                       f'stroke="{stroke}" stroke-width="{f(it["sw"])}" stroke-linecap="round"/>')
        else:
            d = "".join(c[0] + " ".join(f(v) for v in c[1:]) for c in outlines(it))
            if d:
                out.append(f'<path d="{d}" fill="{fill}"/>')
    out.append("</svg>")
    return "\n".join(out) + "\n"


def to_png(items, cm, size, bg=None, pad=0.06, square=False, by="w"):
    """size 是输出宽（by=w）或高（by=h）像素；bg=None 是透明底"""
    from PIL import Image, ImageDraw
    x0, y0, x1, y1 = frame(items, pad, square)
    w, h = x1 - x0, y1 - y0
    k = size / (w if by == "w" else h)
    ss = 4 if size <= 1200 else 2
    K = k * ss
    W, H = max(1, round(w * K)), max(1, round(h * K))
    base = (0, 0, 0, 0) if bg is None else hexrgb(bg) + (255,)
    img = Image.new("RGBA", (W, H), base)
    d = ImageDraw.Draw(img)
    X = lambda v: (v - x0) * K
    Y = lambda v: (v - y0) * K
    for it in items:
        fill, stroke = col(cm, it.get("fill")), col(cm, it.get("stroke"))
        fc = hexrgb(fill) + (255,) if fill else None
        sc = hexrgb(stroke) + (255,) if stroke else None
        sw = max(1, round(it.get("sw", 0) * K)) if stroke else 0
        t = it["t"]
        if t == "rect":
            box = (X(it["x"]), Y(it["y"]), X(it["x"] + it["w"]), Y(it["y"] + it["h"]))
            d.rounded_rectangle(box, radius=it.get("r", 0) * K, fill=fc, outline=sc, width=sw)
        elif t == "circle":
            r = it["r"] * K
            d.ellipse((X(it["cx"]) - r, Y(it["cy"]) - r, X(it["cx"]) + r, Y(it["cy"]) + r), fill=fc, outline=sc, width=sw)
        elif t == "poly":
            pts = [(X(a), Y(b)) for a, b in it["pts"]]
            if fc:
                d.polygon(pts, fill=fc)
            if sc:
                d.line(pts + [pts[0], pts[1]], fill=sc, width=sw, joint="curve")
        elif t == "line":
            d.line((X(it["x1"]), Y(it["y1"]), X(it["x2"]), Y(it["y2"])), fill=sc, width=sw)
        elif t == "text":
            for c, x, y, sz in text_glyphs(it):
                d.text((X(x), Y(y)), c, font=pil_font(it["role"], sz * K), fill=fc, anchor="ls")
        else:
            sz = it["size"] * K
            S = int(sz * 2.2)
            tmp = Image.new("RGBA", (S, S), (0, 0, 0, 0))
            ox, oy = glyph_origin(it)
            ImageDraw.Draw(tmp).text((S / 2 + (ox - it["cx"]) * K, S / 2 + (oy - it["cy"]) * K), it["ch"],
                                     font=pil_font(it["role"], sz), fill=fc, anchor="ls")
            tmp = tmp.rotate(-it.get("rot", 0), resample=Image.BICUBIC, center=(S / 2, S / 2))
            img.alpha_composite(tmp, (int(round(X(it["cx"]) - S / 2)), int(round(Y(it["cy"]) - S / 2))))
    if ss > 1:
        img = img.resize((max(1, round(w * k)), max(1, round(h * k))), Image.LANCZOS)
    return img


def to_pdf(items, cm, path, width_mm=160, bg=None, pad=0.06):
    from reportlab.lib.units import mm
    from reportlab.pdfgen import canvas
    x0, y0, x1, y1 = frame(items, pad)
    w, h = x1 - x0, y1 - y0
    k = width_mm * mm / w
    c = canvas.Canvas(str(path), pagesize=(w * k, h * k))
    c.setTitle(Path(path).stem)
    X = lambda v: (v - x0) * k
    Y = lambda v: (y1 - v) * k
    if bg:
        c.setFillColorRGB(*(v / 255 for v in hexrgb(bg)))
        c.rect(0, 0, w * k, h * k, stroke=0, fill=1)
    for it in items:
        fill, stroke = col(cm, it.get("fill")), col(cm, it.get("stroke"))
        if fill:
            c.setFillColorRGB(*(v / 255 for v in hexrgb(fill)))
        if stroke:
            c.setStrokeColorRGB(*(v / 255 for v in hexrgb(stroke)))
            c.setLineWidth(it["sw"] * k)
        t, F, S = it["t"], 1 if fill else 0, 1 if stroke else 0
        if t == "rect":
            c.roundRect(X(it["x"]), Y(it["y"] + it["h"]), it["w"] * k, it["h"] * k, it.get("r", 0) * k, stroke=S, fill=F)
        elif t == "circle":
            c.circle(X(it["cx"]), Y(it["cy"]), it["r"] * k, stroke=S, fill=F)
        elif t == "poly":
            p = c.beginPath()
            p.moveTo(X(it["pts"][0][0]), Y(it["pts"][0][1]))
            for a, b in it["pts"][1:]:
                p.lineTo(X(a), Y(b))
            p.close()
            c.drawPath(p, stroke=S, fill=F)
        elif t == "line":
            c.setLineCap(1)
            c.line(X(it["x1"]), Y(it["y1"]), X(it["x2"]), Y(it["y2"]))
        else:
            p = c.beginPath()
            for cmd in outlines(it):
                if cmd[0] == "M":
                    p.moveTo(X(cmd[1]), Y(cmd[2]))
                elif cmd[0] == "L":
                    p.lineTo(X(cmd[1]), Y(cmd[2]))
                elif cmd[0] == "C":
                    p.curveTo(X(cmd[1]), Y(cmd[2]), X(cmd[3]), Y(cmd[4]), X(cmd[5]), Y(cmd[6]))
                else:
                    p.close()
            c.drawPath(p, stroke=0, fill=1, fillMode=1)
    c.showPage()
    c.save()


# ---------------------------------------------------------------- 8 种方案

RADIUS = {"可爱": 0.32, "活泼": 0.22, "科技": 0.16, "自然": 0.26, "稳重": 0.08, "中式": 0.04, "高端": 0.0, "简约": 0.0}


def lines_of(p, name_fill="K", sub_fill="T", sp=0.06):
    ls = [dict(s=p["name"], size=U, fill=name_fill, sp=sp, role=p["role"])]
    if p["en"]:
        ls.append(dict(s=p["en"], size=0.30 * U, fill=sub_fill, sp=0.18, role="黑"))
    if p["slogan"]:
        ls.append(dict(s=p["slogan"], size=0.26 * U, fill=sub_fill if not p["en"] else ("W" if name_fill == "W" else "K"),
                       sp=0.12, role="黑"))
    return ls


def block(ls, x=0.0, cx=None, top=0.0):
    """一组文字竖着排：返回 (items, 上, 下, 宽)"""
    items, y, prev = [], top, None
    for ln in ls:
        y += (0.12 * prev["size"] + 0.2 * ln["size"] if prev else 0) + 0.88 * ln["size"]
        if cx is None:
            items.append(T(ln["s"], x, y, ln["size"], ln["fill"], ln["sp"], ln["role"]))
        else:
            items.append(T_center(ln["s"], cx, y, ln["size"], ln["fill"], ln["sp"], ln["role"]))
        prev = ln
    w = max(fonts()[ln["role"]].width(ln["s"], ln["size"], ln["sp"]) for ln in ls)
    return items, top, y + 0.12 * prev["size"], w


def mono_glyph(ch, cx, cy, size, fill, role):
    return {"t": "glyph", "ch": ch, "cx": cx, "cy": cy, "size": size, "fill": fill, "rot": 0, "role": role}


def mono_text(s, cx, cy, size, fill):
    """1~2 个英文字母居中（大写字母的视觉中心约在基线上 0.36 个字号）"""
    return T_center(s, cx, cy + 0.36 * size, size, fill, 0.02, "黑")


def hexagon(cx, cy, r):
    return [(cx + r * math.cos(math.radians(a)), cy + r * math.sin(math.radians(a))) for a in range(-90, 270, 60)]


def star(cx, cy, r):
    pts = []
    for i in range(10):
        a = math.radians(-90 + i * 36)
        rr = r if i % 2 == 0 else r * 0.42
        pts.append((cx + rr * math.cos(a), cy + rr * math.sin(a)))
    return pts


def v_square(p, icon_only=False):
    tx, top, bot, w = block(lines_of(p), 0, top=0)
    B = max(bot - top, 1.3 * U)
    cy = (top + bot) / 2
    r = RADIUS[p["style"]] * B
    icon = [{"t": "rect", "x": -B - 0.3 * U, "y": cy - B / 2, "w": B, "h": B, "r": r, "fill": "P"},
            mono_glyph(p["name"][0], -B / 2 - 0.3 * U, cy, 0.7 * B, "W", p["role"])]
    return icon if icon_only else icon + tx


def v_circle(p, icon_only=False):
    tx, top, bot, w = block(lines_of(p), 0, top=0)
    D = max(bot - top, 1.3 * U)
    cy, cx = (top + bot) / 2, -D / 2 - 0.3 * U
    m = p["mono"]
    size = 0.58 * D if len(m) == 1 else 0.44 * D
    icon = [{"t": "circle", "cx": cx, "cy": cy, "r": D / 2, "fill": "P"}, mono_text(m, cx, cy, size, "W"),
            {"t": "circle", "cx": cx, "cy": cy, "r": D / 2 - 0.07 * D, "fill": None, "stroke": "W", "sw": 0.018 * D}]
    return icon if icon_only else icon + tx


def v_hex(p, icon_only=False):
    r = 0.95 * U
    icon = [{"t": "poly", "pts": hexagon(0, 0, r), "fill": None, "stroke": "P", "sw": 0.08 * U},
            mono_glyph(p["name"][0], 0, 0, 0.92 * U, "P", p["role"])]
    if icon_only:
        return icon
    tx, *_ = block(lines_of(p, sp=0.1), cx=0, top=r + 0.35 * U)
    return icon + tx


def v_plain(p, icon_only=False):
    if icon_only:
        return v_square(p, True)
    sp = 0.16
    name = T_center(p["name"], 0, 0, U, "K", sp, p["role"])
    w = fonts()[p["role"]].width(p["name"], U, sp)
    out = [name, {"t": "line", "x1": -w / 2, "y1": 0.34 * U, "x2": w / 2, "y2": 0.34 * U, "stroke": "P", "sw": 0.045 * U},
           {"t": "rect", "x": -w / 2 - 0.16 * U, "y": -0.86 * U, "w": 0.1 * U, "h": 0.1 * U, "fill": "S"}]
    rest = lines_of(p)[1:]
    if rest:
        for ln in rest:
            ln["sp"] = 0.4 if ln["s"] == p["en"] else 0.2
        tx, *_ = block(rest, cx=0, top=0.52 * U)
        out += tx
    return out


def arc_text(s, R0, size, fill, center_deg, role, sp=0.12, inside=False):
    f = fonts()[role]
    advs = [f.adv(c) * size + sp * size for c in s]
    span = sum(advs) - sp * size
    out, pos = [], -span / 2
    for c, a in zip(s, advs):
        mid = pos + (a - sp * size) / 2
        ang = center_deg + (math.degrees(mid / R0) if not inside else -math.degrees(mid / R0))
        rad = math.radians(ang)
        cx, cy = R0 * math.cos(rad), R0 * math.sin(rad)
        rot = ang + 90 if not inside else ang - 90
        if c.strip():
            out.append({"t": "glyph", "ch": c, "cx": cx, "cy": cy, "size": size, "fill": fill, "rot": rot, "role": role})
        pos += a
    return out


def v_badge(p, icon_only=False):
    if icon_only:
        return v_circle(p, True)
    Ro = 1.65 * U
    out = [{"t": "circle", "cx": 0, "cy": 0, "r": Ro, "fill": None, "stroke": "P", "sw": 0.08 * U},
           {"t": "circle", "cx": 0, "cy": 0, "r": Ro - 0.36 * U, "fill": None, "stroke": "P", "sw": 0.025 * U}]
    f = fonts()[p["role"]]
    n = p["name"]
    size = min(0.95 * U, 2.3 * U / max(0.1, f.width(n, 1, 0.04)))
    out.append(T_center(n, 0, 0.3 * size, size, "K", 0.04, p["role"]))
    ring = Ro - 0.18 * U
    top = (p["en"] or p["slogan"] or "").upper() if p["en"] else (p["slogan"] or "")
    if top:
        sz = 0.21 * U if p["en"] else 0.2 * U
        out += arc_text(top[:28], ring, sz, "P", -90, "黑", 0.14 if p["en"] else 0.1)
    if p["en"] and p["slogan"]:
        out += arc_text(p["slogan"][:14], ring, 0.19 * U, "P", 90, "黑", 0.12, inside=True)
    else:
        for a, r in ((78, 0.08), (90, 0.11), (102, 0.08)):
            rad = math.radians(a)
            out.append({"t": "poly", "pts": star(ring * math.cos(rad), ring * math.sin(rad), r * U), "fill": "S"})
    out.insert(2, {"t": "line", "x1": -0.75 * U, "y1": 0.5 * U, "x2": 0.75 * U, "y2": 0.5 * U, "stroke": "S", "sw": 0.025 * U})
    return out


def is_cjk(c):
    return "\u3400" <= c <= "\u9fff"


def v_seal(p, icon_only=False):
    if not all(is_cjk(c) for c in p["name"]):       # 带字母的名称不竖排，横着放进方框
        f = fonts()[p["role"]]
        size = min(U, 3.2 * U / max(0.1, f.width(p["name"], 1, 0.06)))
        w = f.width(p["name"], size, 0.06)
        W, H = w + 0.6 * U, size + 0.6 * U
        out = [{"t": "rect", "x": -W / 2, "y": -H / 2, "w": W, "h": H, "r": 0.06 * U, "fill": "P"},
               {"t": "rect", "x": -W / 2 + 0.07 * U, "y": -H / 2 + 0.07 * U, "w": W - 0.14 * U, "h": H - 0.14 * U,
                "r": 0.04 * U, "fill": None, "stroke": "W", "sw": 0.02 * U},
               T_center(p["name"], 0, 0.36 * size, size, "W", 0.06, p["role"])]
        if icon_only:
            return v_circle(p, True)
        chars = None
    else:
        chars = [c for c in p["name"] if c.strip()][:8]
    if chars is None:
        rest = lines_of(p)[1:]
        if rest:
            for ln in rest:
                ln["fill"] = "K"
            tx, *_ = block(rest, cx=0, top=H / 2 + 0.28 * U)
            out += tx
        return out
    n = len(chars)
    cols = 1 if n <= 3 else 2 if n <= 6 else 2
    rows = math.ceil(n / cols)
    c, m = 0.92 * U, 0.2 * U
    W, H = cols * c + 2 * m, rows * c + 2 * m
    out = [{"t": "rect", "x": -W / 2, "y": -H / 2, "w": W, "h": H, "r": 0.06 * U, "fill": "P"},
           {"t": "rect", "x": -W / 2 + 0.07 * U, "y": -H / 2 + 0.07 * U, "w": W - 0.14 * U, "h": H - 0.14 * U,
            "r": 0.04 * U, "fill": None, "stroke": "W", "sw": 0.02 * U}]
    for i, ch in enumerate(chars):
        col_i, row = divmod(i, rows)            # 竖排、从右往左
        cx = W / 2 - m - c / 2 - col_i * c
        cy = -H / 2 + m + c / 2 + row * c
        out.append(mono_glyph(ch, cx, cy, 0.86 * c, "W", "宋"))
    if icon_only:
        return out
    rest = lines_of(p)[1:]
    if rest:
        for ln in rest:
            ln["fill"] = "K"
        tx, *_ = block(rest, cx=0, top=H / 2 + 0.28 * U)
        out += tx
    return out


def v_block(p, icon_only=False):
    if icon_only:
        return v_square(p, True)
    tx, top, bot, w = block(lines_of(p, "W", "W"), cx=0, top=0)
    pad = 0.42 * U
    r = RADIUS[p["style"]] * (bot - top + 2 * pad) * 0.5
    return [{"t": "rect", "x": -w / 2 - pad, "y": top - pad, "w": w + 2 * pad, "h": bot - top + 2 * pad, "r": r, "fill": "P"}] + tx


def v_frame(p, icon_only=False):
    if icon_only:
        return v_circle(p, True)
    f = fonts()[p["role"]]
    w = f.width(p["name"], U, 0.08)
    h = 1.6 * U
    dot = 0.22 * U
    x0 = -(w + dot + 0.25 * U) / 2
    out = [{"t": "rect", "x": x0 - 0.5 * U, "y": -h / 2, "w": w + dot + 0.25 * U + U, "h": h, "r": h / 2,
            "fill": None, "stroke": "P", "sw": 0.06 * U},
           {"t": "circle", "cx": x0 + dot / 2, "cy": 0, "r": dot / 2, "fill": "S"},
           T(p["name"], x0 + dot + 0.25 * U, 0.38 * U, U, "K", 0.08, p["role"])]
    rest = lines_of(p)[1:]
    if rest:
        for ln in rest:
            ln["fill"] = "P"
        tx, *_ = block(rest, cx=0, top=h / 2 + 0.25 * U)
        out += tx
    return out


VARIANTS = [("横排·方块首字", v_square), ("横排·圆形字母", v_circle), ("上下·六边形", v_hex), ("纯文字", v_plain),
            ("圆形徽章", v_badge), ("方形印章", v_seal), ("色块反白", v_block), ("胶囊线框", v_frame)]


# ---------------------------------------------------------------- 名称、风格、配色

def guess_style(industry, name):
    for text in (industry or "", name or ""):
        for k in sorted(R.INDUSTRY, key=len, reverse=True):
            if k and k.lower() in text.lower():
                return R.INDUSTRY[k], k
    return "简约", ""


def initials(name, en):
    if en:
        ws = [w for w in re.split(r"[\s\-_&·.]+", en) if w and w[0].isalnum()]
        if len(ws) >= 2:
            return (ws[0][0] + ws[1][0]).upper()
        return en.strip()[0].upper()
    try:
        from pypinyin import lazy_pinyin, Style
        ps = [x for x in lazy_pinyin([c for c in name if "一" <= c <= "鿿"][:2], style=Style.FIRST_LETTER) if x]
        if ps:
            return "".join(ps).upper()[:2]
    except ImportError:
        pass
    return name[0].upper()


def profile(d):
    """d 是参数字典（make 的参数或方案.json），返回画图要用的 p 和颜色表 cm"""
    name = re.sub(r"\s+", "", str(d.get("name") or ""))
    if not name:
        raise hk.UserError("要写名称，比如：make 青禾轻食")
    if len(name) > 12:
        raise hk.UserError(f"名称「{name}」{len(name)} 个字太长了：Logo 里写简称（字号），全称放在名片、门头的副标题里")
    style = d.get("style") or guess_style(d.get("industry"), name)[0]
    if style not in R.STYLES:
        raise hk.UserError("风格写 " + "、".join(R.STYLES))
    sp, ss, sk, role, _ = R.STYLES[style]
    P = color_of(d["color"], "--color") if d.get("color") else sp
    S = color_of(d["color2"], "--color2") if d.get("color2") else ss
    K = sk
    if d.get("color") and not d.get("color2"):
        S = R.STYLES[style][1] if contrast(hexrgb(P), hexrgb(ss)) > 1.4 else "#8C8C8C"
    if contrast(hexrgb(K), (255, 255, 255)) < 7:
        K = "#1A1A1A"
    en = str(d.get("en") or "").strip()
    slogan = str(d.get("slogan") or "").strip()
    if d.get("font"):
        CUSTOM["黑"] = CUSTOM["宋"] = d["font"]
    p = {"name": name, "en": en, "slogan": slogan, "style": style, "role": d.get("role") or role,
         "mono": (d.get("mono") or initials(name, en))[:2]}
    cm = {"P": P, "S": S, "K": K, "W": "#FFFFFF",
          "T": S if contrast(hexrgb(S), (255, 255, 255)) >= 3 else P}  # T：英文、标语的字色，太浅就用主色
    return p, cm


def name_issues(name, en="", slogan="", industry=""):
    out = []
    whole = " ".join(x for x in (name, en) if x)
    for m in dict.fromkeys(x.group(0) for x in R.BRANDS.finditer(whole)):
        out.append(("✘", f"名称里有知名品牌或卡通形象「{m}」", "商标注册会被驳回，用了还可能被告侵权；换成自己的字号"))
    for m in dict.fromkeys(x.group(0) for x in R.FORBID.finditer(whole)):
        out.append(("✘", f"名称里有「{m}」", "商标法第十条：国家名称、国际组织、奥运、红十字等字样不能作商标"))
    for m in dict.fromkeys(x.group(0) for x in R.PLACES.finditer(name)):
        out.append(("提醒", f"名称里有地名「{m}」", "县级以上地名一般不能注册商标；营业执照全称前面的地区不算，Logo 里只写字号更稳"))
    if slogan:
        for m in dict.fromkeys(x.group(0) for x in R.ABSOLUTE.finditer(slogan)):
            out.append(("提醒", f"标语里有「{m}」", "广告法第九条的绝对化用语，印在招牌、包装上可能被罚；换成具体的说法"))
    if len(name) > 6:
        out.append(("提醒", f"名称 {len(name)} 个字", "缩到头像、图标那么小时看不清；多准备一个图标版（make 出的每个方案都有）"))
    if en and len(en) > 24:
        out.append(("提醒", f"英文 {len(en)} 个字母偏长", "小尺寸时糊成一条线，可以只用缩写"))
    return out


def font_issues(p):
    out = []
    f = fonts()[p["role"]]
    miss = [c for c in p["name"] + p["slogan"] if c.strip() and not f.has(c)]
    if miss:
        out.append(("✘", f"字体 {f.name} 里没有「{''.join(dict.fromkeys(miss))}」", "用 --font 换一个字全的字体"))
    for role in dict.fromkeys((p["role"], "黑")):
        g = fonts()[role]
        if g.free is False:
            out.append(("提醒", f"用的字体 {g.name} 是系统字体，用在商标、招牌上要买授权",
                        "装一个能免费商用的字体再出一次（" + R.FREE_TIP + "），或者 --font 指定"))
        elif g.free is None:
            out.append(("提醒", f"不知道字体 {g.name} 能不能商用", "去字体官网看授权；不确定就换" + R.FREE_TIP))
    return out


def show_issues(issues):
    bad = 0
    for lv, msg, tip in issues:
        bad += lv == "✘"
        print(("✘ " if lv == "✘" else "△ ") + msg)
        if tip:
            print("  → " + tip)
    if not issues:
        print("✔ 名称、字体没发现问题")
    return 1 if bad else 0


def class_tip(industry, name):
    for text in (industry or "", name):
        for k in sorted(R.CLASSES, key=len, reverse=True):
            if k in text:
                return f"注册商标常选：{R.CLASSES[k]}（按「{k}」估的，以《类似商品和服务区分表》为准）"
    return ""


# ---------------------------------------------------------------- 出图

def safe_name(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s)[:20] or "Logo"


def fit_png(items, cm, box_w, box_h, bg=None, pad=0.06, square=False):
    x0, y0, x1, y1 = frame(items, pad, square)
    w, h = x1 - x0, y1 - y0
    if w / h >= box_w / box_h:
        return to_png(items, cm, box_w, bg, pad, square, "w")
    return to_png(items, cm, box_h, bg, pad, square, "h")


def paste_center(canvas, img, cx, cy):
    canvas.alpha_composite(img, (int(cx - img.width / 2), int(cy - img.height / 2)))


def draw_text(img, xy, s, px, fill, anchor="la", role="黑"):
    from PIL import ImageDraw
    ImageDraw.Draw(img).text(xy, s, font=pil_font(role, px), fill=fill, anchor=anchor)


def overview(p, cm, path):
    """8 个方案排成一张总览图（2 列 × 4 行），每格右下角放图标版"""
    from PIL import Image, ImageDraw
    CW, CH, M, TOP = 1000, 560, 40, 170
    img = Image.new("RGBA", (2 * CW + 3 * M, TOP + 4 * CH + 5 * M), (242, 242, 240, 255))
    d = ImageDraw.Draw(img)
    draw_text(img, (M, 46), f"{p['name']} · Logo 方案（{p['style']}）", 54, (30, 30, 30, 255))
    x = M
    for k in ("P", "S", "K"):
        d.rounded_rectangle((x, 118, x + 34, 152), 6, fill=hexrgb(cm[k]) + (255,))
        draw_text(img, (x + 44, 135), {"P": "主色", "S": "辅色", "K": "字色"}[k] + " " + cm[k], 24, (90, 90, 90, 255), "lm")
        x += 250
    for i, (label, fn) in enumerate(VARIANTS):
        cx0 = M + (i % 2) * (CW + M)
        cy0 = TOP + M + (i // 2) * (CH + M)
        d.rounded_rectangle((cx0, cy0, cx0 + CW, cy0 + CH), 18, fill=(255, 255, 255, 255))
        logo = fit_png(fn(p), cm, 640, 330)
        paste_center(img, logo, cx0 + CW / 2, cy0 + 40 + 190)
        icon = fit_png(fn(p, True), cm, 72, 72, square=True)
        paste_center(img, icon, cx0 + CW - 70, cy0 + CH - 62)
        draw_text(img, (cx0 + 28, cy0 + CH - 62), f"{i + 1}  {label}", 30, (60, 60, 60, 255), "lm")
        draw_text(img, (cx0 + CW - 120, cy0 + CH - 62), "图标", 22, (150, 150, 150, 255), "rm")
    img.convert("RGB").save(path)


def cmd_make(a):
    d = {k: getattr(a, k, None) for k in ("name", "en", "slogan", "industry", "style", "color", "color2", "font", "mono")}
    p, cm = profile(d)
    issues = name_issues(p["name"], p["en"], p["slogan"]) + font_issues(p)
    out = Path(a.out or f"{safe_name(p['name'])}_Logo").expanduser()
    out.mkdir(parents=True, exist_ok=True)
    print(f"名称：{p['name']}" + (f" / {p['en']}" if p["en"] else "") + (f"，标语：{p['slogan']}" if p["slogan"] else ""))
    why = guess_style(d.get("industry"), p["name"])[1]
    print(f"风格：{p['style']}（{R.STYLES[p['style']][4]}）" + (f"，按「{why}」选的" if why and not a.style else ""))
    print(f"配色：主色 {cm['P']}、辅色 {cm['S']}、字色 {cm['K']}；字体：{fonts()[p['role']].name}；缩写：{p['mono']}")
    for i, (label, fn) in enumerate(VARIANTS, 1):
        stem = f"方案{i}_{label.replace('·', '')}"
        (out / f"{stem}.svg").write_text(to_svg(fn(p), cm), encoding="utf-8")
        to_png(fn(p), cm, 1200).save(out / f"{stem}.png")
    overview(p, cm, out / "方案总览.png")
    d.update(style=p["style"], mono=p["mono"], color=cm["P"], color2=cm["S"])
    (out / "方案.json").write_text(json.dumps({k: v for k, v in d.items() if v}, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"\n已出 8 个方案：{out}/")
    print("  方案总览.png（先看这张）、方案1~8 的 SVG（矢量）和 PNG（透明底，宽 1200）")
    print("\n核对：")
    rc = show_issues(issues)
    tip = class_tip(d.get("industry"), p["name"])
    if tip:
        print("△ " + tip)
    print("△ 撞名要自己查：商标在「中国商标网」商标查询，公司字号在当地市场监管局的名称自主申报系统")
    print(f"\n选好后：kit {out} 编号  出全套（彩色 / 黑色 / 反白、图标、头像、标志规范、应用预览）")
    return rc


# ---------------------------------------------------------------- 全套文件

ICON_SIZES = (16, 32, 48, 64, 128, 180, 192, 256, 512, 1024)


def color_maps(cm):
    dark = cm["P"] if contrast(hexrgb(cm["P"]), (255, 255, 255)) >= 4.5 else "#1A1A1A"
    black = {"P": "#1A1A1A", "S": "#1A1A1A", "K": "#1A1A1A", "T": "#1A1A1A", "W": "#FFFFFF"}
    rev = {"P": "#FFFFFF", "S": "#FFFFFF", "K": "#FFFFFF", "T": "#FFFFFF", "W": dark}
    return {"彩色": cm, "黑色": black, "反白": rev}, dark


def sizes_of(items, p):
    """名称字高约 0.85 个字号：屏幕上字高要 ≥ 12 像素、印刷 ≥ 2.5 毫米才看得清；副标题（英文、标语）同样算"""
    x0, y0, x1, y1 = frame(items, 0.06)
    w = x1 - x0
    px = math.ceil(12 * w / (0.85 * U) / 10) * 10
    mm = math.ceil(2.5 * w / (0.85 * U))
    sub = 0.30 * U if p["en"] else 0.26 * U if p["slogan"] else 0
    sub_px = math.ceil(9 * w / (0.85 * sub) / 10) * 10 if sub else 0
    return px, mm, sub_px


def dashed_rect(d, box, color, dash=16, width=3):
    x0, y0, x1, y1 = box
    for (a, b), horiz in (((x0, x1), True), ((y0, y1), False)):
        v = a
        while v < b:
            e = min(v + dash, b)
            if horiz:
                d.line((v, y0, e, y0), fill=color, width=width)
                d.line((v, y1, e, y1), fill=color, width=width)
            else:
                d.line((x0, v, x0, e), fill=color, width=width)
                d.line((x1, v, x1, e), fill=color, width=width)
            v += dash * 2


def spec_sheet(p, cm, fn, path_png):
    from PIL import Image, ImageDraw
    W, H = 2480, 1754
    img = Image.new("RGBA", (W, H), (255, 255, 255, 255))
    d = ImageDraw.Draw(img)
    grey, dk = (120, 120, 120, 255), (30, 30, 30, 255)
    d.rectangle((0, 0, W, 150), fill=hexrgb(cm["P"]) + (255,))
    maps, dark = color_maps(cm)
    draw_text(img, (90, 75), f"{p['name']} 标志规范", 64, (255, 255, 255, 255), "lm")
    items = fn(p)
    # 主标志 + 留白区
    d.rounded_rectangle((90, 210, 1460, 1030), 20, fill=(246, 246, 244, 255))
    logo = fit_png(items, cm, 980, 520, pad=0)
    cx, cy = 775, 600
    paste_center(img, logo, cx, cy)
    k = logo.width / (frame(items, 0)[2] - frame(items, 0)[0])
    m = 0.85 * U * k
    dashed_rect(d, (cx - logo.width / 2 - m, cy - logo.height / 2 - m, cx + logo.width / 2 + m, cy + logo.height / 2 + m),
                hexrgb(cm["P"]) + (255,))
    draw_text(img, (120, 990), "虚线以内是留白区：四周至少留一个字高，别的文字、图案不要放进来", 28, grey, "lm")
    # 反白、黑色
    d.rounded_rectangle((1520, 210, 2390, 600), 20, fill=hexrgb(dark) + (255,))
    paste_center(img, fit_png(items, maps["反白"], 640, 260, pad=0), 1955, 395)
    draw_text(img, (1545, 570), "反白（深色底）", 26, (230, 230, 230, 255), "lm")
    d.rounded_rectangle((1520, 640, 2390, 1030), 20, outline=(220, 220, 220, 255), width=3)
    paste_center(img, fit_png(items, maps["黑色"], 640, 260, pad=0), 1955, 825)
    draw_text(img, (1545, 1000), "黑色（单色印刷、盖章、传真）", 26, grey, "lm")
    # 颜色
    y = 1110
    draw_text(img, (90, y), "标准色", 40, dk, "lm")
    for i, (kname, k_) in enumerate((("主色", "P"), ("辅色", "S"), ("字色", "K"))):
        x = 90 + i * 470
        rgb = hexrgb(cm[k_])
        d.rounded_rectangle((x, y + 50, x + 420, y + 230), 16, fill=rgb + (255,),
                            outline=(220, 220, 220, 255) if lum(rgb) > 0.85 else None, width=2)
        c_, m_, y_, k2 = cmyk(rgb)
        for j, s in enumerate((f"{kname}  {cm[k_]}", f"RGB {rgb[0]} {rgb[1]} {rgb[2]}", f"CMYK {c_} {m_} {y_} {k2}")):
            draw_text(img, (x, y + 270 + j * 42), s, 28 if j else 32, dk if not j else grey, "lm")
    draw_text(img, (90, y + 420), "CMYK 是按屏幕颜色换算的近似值，批量印刷前让印厂打样对色", 26, grey, "lm")
    # 字体、最小尺寸、图标
    px, mm, sub_px = sizes_of(items, p)
    f = fonts()[p["role"]]
    lines = [f"字体：{f.name}" + ("（能免费商用）" if f.free else "（商用要买授权）" if f.free is False else "（授权自己核实）"),
             f"最小尺寸：屏幕上宽不小于 {px} 像素，印刷宽不小于 {mm} 毫米",
             (f"宽小于 {sub_px} 像素时副标题看不清，用不带副标题的版本或图标" if sub_px else "更小的地方用图标版"),
             "不要：拉伸变形、换颜色、加描边阴影、改字距、放在花哨的图片上"]
    draw_text(img, (1520, y), "使用要求", 40, dk, "lm")
    for j, s in enumerate(lines):
        draw_text(img, (1520, y + 70 + j * 52), s, 28, dk if j < 2 else grey, "lm")
    icon_items = fn(p, True)
    x = 1520
    for s in (128, 64, 32, 16):
        ic = to_png(icon_items, cm, s, pad=0.04, square=True)
        img.alpha_composite(ic, (x, int(y + 330 + (128 - s))))
        draw_text(img, (x + s / 2, y + 490), f"{s}", 24, grey, "mm")
        x += s + 60
    draw_text(img, (x + 10, y + 430), "图标版（头像、App、网站小图标）", 26, grey, "lm")
    img = img.convert("RGB")
    img.save(path_png)
    img.save(Path(path_png).with_suffix(".pdf"), resolution=300)


def mockups(p, cm, fn, path):
    from PIL import Image, ImageDraw
    W, H = 2400, 1500
    img = Image.new("RGBA", (W, H), (236, 236, 232, 255))
    d = ImageDraw.Draw(img)
    maps, dark = color_maps(cm)
    items, icon = fn(p), fn(p, True)
    grey = (120, 120, 120, 255)
    # 1 名片（90 × 54）
    x0, y0, cw, ch = 110, 110, 990, 594
    d.rounded_rectangle((x0 + 12, y0 + 16, x0 + cw + 12, y0 + ch + 16), 18, fill=(205, 205, 200, 255))
    d.rounded_rectangle((x0, y0, x0 + cw, y0 + ch), 18, fill=(255, 255, 255, 255))
    paste_center(img, fit_png(items, cm, 420, 250, pad=0), x0 + 250, y0 + ch / 2)
    for j, (bw, c) in enumerate(((220, (60, 60, 60)), (160, (150, 150, 150)), (300, (190, 190, 190)), (260, (190, 190, 190)))):
        yy = y0 + 170 + j * 70 + (40 if j > 1 else 0)
        d.rounded_rectangle((x0 + 560, yy, x0 + 560 + bw, yy + (26 if j == 0 else 18)), 8, fill=c + (255,))
    d.rectangle((x0, y0 + ch - 26, x0 + cw, y0 + ch), fill=hexrgb(cm["P"]) + (255,))
    draw_text(img, (x0, y0 + ch + 60), "名片", 30, grey, "lm")
    # 2 门头（深色招牌、反白）
    x0, y0 = 1300, 110
    d.rectangle((x0, y0, x0 + 990, y0 + 594), fill=(188, 182, 172, 255))
    d.rectangle((x0 + 40, y0 + 40, x0 + 950, y0 + 290), fill=hexrgb(dark) + (255,))
    paste_center(img, fit_png(items, maps["反白"], 780, 200, pad=0), x0 + 495, y0 + 165)
    d.rectangle((x0 + 120, y0 + 330, x0 + 870, y0 + 594), fill=(70, 80, 88, 255))
    for i in range(1, 4):
        d.line((x0 + 120 + i * 187, y0 + 330, x0 + 120 + i * 187, y0 + 594), fill=(150, 160, 168, 255), width=6)
    draw_text(img, (x0, y0 + 654), "门头招牌（反白）", 30, grey, "lm")
    # 3 手机头像（圆形裁切）
    x0, y0 = 110, 840
    d.rounded_rectangle((x0, y0, x0 + 990, y0 + 560), 30, fill=(255, 255, 255, 255))
    av = avatar(p, cm, fn, 220)
    mask = Image.new("L", av.size, 0)
    ImageDraw.Draw(mask).ellipse((0, 0, av.width - 1, av.height - 1), fill=255)
    av.putalpha(mask)
    img.alpha_composite(av, (x0 + 70, y0 + 70))
    draw_text(img, (x0 + 330, y0 + 140), p["name"], 52, (30, 30, 30, 255), "lm", p["role"])
    d.rounded_rectangle((x0 + 330, y0 + 210, x0 + 700, y0 + 236), 10, fill=(210, 210, 210, 255))
    for j in range(3):
        d.rounded_rectangle((x0 + 70, y0 + 350 + j * 55, x0 + 920 - j * 160, y0 + 372 + j * 55), 10, fill=(232, 232, 232, 255))
    draw_text(img, (x0, y0 + 600), "头像（圆形裁切后）", 30, grey, "lm")
    # 4 小尺寸实际大小
    x0, y0 = 1300, 840
    d.rounded_rectangle((x0, y0, x0 + 990, y0 + 560), 30, fill=(255, 255, 255, 255))
    small = to_png(items, cm, 200, pad=0)
    img.alpha_composite(small, (x0 + 60, int(y0 + 120 - small.height / 2)))
    draw_text(img, (x0 + 60, y0 + 230), "Logo 宽 200 像素", 24, grey, "lm")
    x = x0 + 60
    for s in (64, 32, 16):
        img.alpha_composite(to_png(icon, cm, s, pad=0.04, square=True), (x, int(y0 + 300 + 64 - s)))
        draw_text(img, (x + s / 2, y0 + 400), f"{s}", 22, grey, "mm")
        x += s + 50
    d.rounded_rectangle((x0 + 420, y0 + 290, x0 + 930, y0 + 380), 14, fill=(240, 240, 240, 255))
    img.alpha_composite(to_png(icon, cm, 32, pad=0.04, square=True), (x0 + 440, y0 + 319))
    draw_text(img, (x0 + 490, y0 + 335), p["name"], 26, (60, 60, 60, 255), "lm")
    draw_text(img, (x0 + 420, y0 + 400), "浏览器标签页", 22, grey, "lm")
    draw_text(img, (x0, y0 + 600), "实际大小（看小了还清不清楚）", 30, grey, "lm")
    img.convert("RGB").save(path)


def avatar(p, cm, fn, size):
    """方形头像：白底，图标占中间 62%，圆形裁切也不会切到"""
    from PIL import Image
    img = Image.new("RGBA", (size, size), (255, 255, 255, 255))
    ic = fit_png(fn(p, True), cm, int(size * 0.62), int(size * 0.62), pad=0, square=True)
    paste_center(img, ic, size / 2, size / 2)
    return img


def load_plan(folder):
    f = Path(folder).expanduser()
    if f.is_file() and f.name == "方案.json":
        f = f.parent
    j = f / "方案.json"
    if not j.is_file():
        raise hk.UserError(f"{f} 里没有 方案.json：先用 make 出方案，再把那个文件夹给 kit")
    try:
        return f, json.loads(j.read_text(encoding="utf-8"))
    except ValueError:
        raise hk.UserError(f"{j} 坏了：重新 make 一次")


def cmd_kit(a):
    folder, d = load_plan(a.folder)
    for k in ("color", "color2", "font", "slogan", "en"):
        v = getattr(a, k, None)
        if v is not None:
            d[k] = v
    if not 1 <= a.no <= len(VARIANTS):
        raise hk.UserError(f"编号写 1~{len(VARIANTS)}")
    p, cm = profile(d)
    label, fn = VARIANTS[a.no - 1]
    out = Path(a.out).expanduser() if a.out else folder / f"方案{a.no}_全套"
    (out / "图标").mkdir(parents=True, exist_ok=True)
    maps, dark = color_maps(cm)
    items, icon = fn(p), fn(p, True)
    for kname, m in maps.items():
        (out / f"Logo_{kname}.svg").write_text(to_svg(items, m), encoding="utf-8")
        to_png(items, m, 2000).save(out / f"Logo_{kname}.png")
        to_pdf(items, m, out / f"Logo_{kname}.pdf", bg=dark if kname == "反白" else None)
    to_png(items, maps["反白"], 2000, bg=dark).convert("RGB").save(out / "Logo_反白_深底.jpg", quality=95)
    to_png(items, cm, 2000, bg="#FFFFFF").convert("RGB").save(out / "Logo_彩色_白底.jpg", quality=95)
    (out / "图标" / "图标.svg").write_text(to_svg(icon, cm, pad=0.04, square=True), encoding="utf-8")
    big = to_png(icon, cm, 1024, pad=0.04, square=True)
    for s in ICON_SIZES:
        (big if s == 1024 else to_png(icon, cm, s, pad=0.04, square=True)).save(out / "图标" / f"图标_{s}.png")
    big.save(out / "图标" / "favicon.ico", sizes=[(16, 16), (32, 32), (48, 48)])
    avatar(p, cm, fn, 800).convert("RGB").save(out / "头像_800.png")
    spec_sheet(p, cm, fn, out / "标志规范.png")
    mockups(p, cm, fn, out / "应用预览.png")
    px, mm, sub_px = sizes_of(items, p)
    print(f"方案 {a.no}「{label}」全套已出：{out}/")
    print("  Logo_彩色 / 黑色 / 反白 .svg（矢量，给印厂、设计师）.pdf .png（透明底，宽 2000）")
    print("  Logo_彩色_白底.jpg、Logo_反白_深底.jpg（发微信、贴文档用）")
    print(f"  图标/：{'、'.join(str(s) for s in ICON_SIZES)} 像素 PNG、图标.svg、favicon.ico（网站小图标）")
    print("  头像_800.png（微信、抖音、小红书头像，圆形裁切也不切到）")
    print("  标志规范.png / .pdf（颜色值、字体、最小尺寸、留白、禁用做法）、应用预览.png（名片、门头、头像、小尺寸）")
    print(f"\n最小尺寸：屏幕宽 ≥ {px} 像素，印刷宽 ≥ {mm} 毫米" + (f"；宽小于 {sub_px} 像素时副标题看不清" if sub_px else ""))
    print(f"CMYK 是按屏幕颜色换算的近似值：主色 {cm['P']} → C{cmyk(hexrgb(cm['P']))[0]} M{cmyk(hexrgb(cm['P']))[1]} "
          f"Y{cmyk(hexrgb(cm['P']))[2]} K{cmyk(hexrgb(cm['P']))[3]}，大批量印刷先让印厂打样")
    return show_issues(font_issues(p))


# ---------------------------------------------------------------- 核对现成的 Logo 图片

IMG_EXT = (".png", ".jpg", ".jpeg", ".webp", ".bmp")


def load_rgba(path):
    from PIL import Image, ImageOps
    im = Image.open(path)
    im = ImageOps.exif_transpose(im)
    return im.convert("RGBA")


def content_box(im):
    """去掉透明或纯白（近白）的边，返回内容框"""
    import numpy as np
    a = np.asarray(im)
    if a[..., 3].min() < 250:
        ink = a[..., 3] > 20
    else:
        ink = a[..., :3].min(axis=2) <= 245
    ys, xs = np.nonzero(ink)
    if not len(xs):
        return None
    return int(xs.min()), int(ys.min()), int(xs.max()) + 1, int(ys.max()) + 1


def on_white(im):
    from PIL import Image
    bg = Image.new("RGBA", im.size, (255, 255, 255, 255))
    bg.alpha_composite(im)
    return bg.convert("RGB")


def blur_loss(im, w):
    """缩到 w 宽再放大回来，和原图比差多少（0~1，越大越糊）"""
    import numpy as np
    from PIL import Image
    g = on_white(im).convert("L")
    base_w = min(512, g.width)
    g = g.resize((base_w, max(1, round(g.height * base_w / g.width))), Image.LANCZOS)
    small = g.resize((w, max(1, round(g.height * w / g.width))), Image.LANCZOS).resize(g.size, Image.BILINEAR)
    a, b = np.asarray(g, float), np.asarray(small, float)
    ink = np.abs(a - 255) > 30
    if ink.sum() == 0:
        return 0.0
    return float(np.abs(a - b)[ink].mean() / 255)


def main_colors(im, n=12):
    import numpy as np
    from PIL import Image
    a = np.asarray(im)
    px = a[a[..., 3] > 128][:, :3]
    if not len(px):
        return []
    q = Image.fromarray(px.reshape(1, -1, 3).astype("uint8")).quantize(n, method=Image.MEDIANCUT)
    pal = q.getpalette()[: n * 3]
    cnt = sorted(q.getcolors(), reverse=True)
    out = []
    for c, i in cnt:
        if c / len(px) < 0.01:
            continue
        rgb = tuple(pal[i * 3: i * 3 + 3])
        if any(sum(abs(x - y) for x, y in zip(rgb, o)) < 60 for o, _ in out):
            continue
        out.append((rgb, c / len(px)))
    return out


def drop_bg(im):
    """不透明的图：和四边颜色接近的像素当背景去掉（只用来数颜色）"""
    import numpy as np
    from PIL import Image
    a = np.asarray(im).copy()
    rgb = a[..., :3].astype(int)
    border = np.concatenate([rgb[0], rgb[-1], rgb[:, 0], rgb[:, -1]])
    bg = np.median(border, axis=0)
    a[np.abs(rgb - bg).sum(axis=2) < 60, 3] = 0
    return Image.fromarray(a, "RGBA")


def small_preview(im, path):
    from PIL import Image, ImageDraw
    sizes = (256, 128, 64, 32, 16)
    W = sum(max(s, 60) for s in sizes) + 60 * len(sizes) + 60
    canvas = Image.new("RGBA", (W, 480), (255, 255, 255, 255))
    d = ImageDraw.Draw(canvas)
    x = 60
    for s in sizes:
        k = s / max(im.width, im.height)
        sm = im.resize((max(1, round(im.width * k)), max(1, round(im.height * k))), Image.LANCZOS)
        canvas.alpha_composite(sm, (x, 40 + (256 - sm.height) // 2))
        big = sm.resize((sm.width * 4, sm.height * 4), Image.NEAREST) if s <= 32 else None
        if big is not None and big.width <= 140:
            canvas.alpha_composite(big, (x, 330 - big.height // 2))
        draw_text(canvas, (x + max(s, 60) / 2, 310 if s > 32 else 420), f"{s}", 22, (120, 120, 120, 255), "mm")
        x += max(s, 60) + 60
    draw_text(canvas, (60, 455), "上排是实际大小；16、32 下面是放大 4 倍看糊成什么样", 22, (120, 120, 120, 255), "lm")
    canvas.convert("RGB").save(path)


def cmd_check(a):
    f = hk.need_file(a.image, *IMG_EXT, ".svg")
    issues = []
    if f.suffix.lower() == ".svg":
        t = f.read_text(encoding="utf-8", errors="ignore")
        if "<text" in t:
            issues.append(("提醒", "SVG 里有 <text> 文字（没转曲）", "别的电脑没这个字体就会变样；用设计软件「转换为轮廓 / 创建轮廓」再给印厂"))
        if "<image" in t:
            issues.append(("提醒", "SVG 里嵌着位图", "放大会糊，不是真正的矢量；可以用 trace 转成矢量"))
        if not issues:
            print("✔ SVG 没有未转曲的文字、没有嵌位图")
        rc = show_issues(issues + (name_issues(a.name, a.en or "", a.slogan or "") if a.name else []))
        return rc
    im = load_rgba(f)
    W, H = im.size
    print(f"{f.name}：{W} × {H} 像素")
    alpha = im.getchannel("A")
    transparent = alpha.getextrema()[0] < 250
    if max(W, H) < 500:
        issues.append(("✘", f"图太小（最长边 {max(W, H)} 像素）", "印名片、门头都会糊；要原图、矢量文件（SVG、AI、PDF），或者用 trace 转矢量"))
    elif max(W, H) < 1000:
        issues.append(("提醒", f"最长边 {max(W, H)} 像素", "线上用够；印刷（门头、横幅）要矢量文件"))
    if not transparent:
        c = on_white(im).getpixel((0, 0))
        issues.append(("提醒", "不是透明底" + ("（白底）" if min(c) > 240 else ""),
                       "放到彩色背景、照片上会有一块底；用 trace 转矢量，或者 make 重新出透明底的"))
    box = content_box(im)
    if box:
        bw, bh = box[2] - box[0], box[3] - box[1]
        margin = min(box[0], box[1], W - box[2], H - box[3])
        if margin <= 1:
            issues.append(("提醒", "图案贴着图片边", "四周没留白，做头像、放进圆框时会被切"))
        if max(bw, bh) / max(1, min(bw, bh)) > 5:
            issues.append(("提醒", f"很扁（{bw}:{bh} 约 {max(bw, bh) / max(1, min(bw, bh)):.0f}:1）",
                           "做方形头像、App 图标时会很小，准备一个只有首字或图形的图标版"))
        im = im.crop(box)
    cs = main_colors(im if transparent else drop_bg(im))
    print("主要颜色：" + "、".join(f"#{r:02X}{g:02X}{b:02X}（{p * 100:.0f}%）" for (r, g, b), p in cs[:6]))
    if len(cs) > 4:
        issues.append(("提醒", f"颜色有 {len(cs)} 种", "刺绣、丝印、烫金按颜色收钱，颜色多不好做；准备一个单色版"))
    loss64, loss32 = blur_loss(im, 64), blur_loss(im, 32)
    print(f"缩小后的模糊程度：64 像素宽 {loss64:.2f}，32 像素宽 {loss32:.2f}（0 是完全一样，超过 0.25 就看不清了）")
    if loss64 > 0.25:
        issues.append(("提醒", "缩到 64 像素宽就糊了", "细节、细线、小字太多；头像和图标用简化过的图标版"))
    elif loss32 > 0.3:
        issues.append(("提醒", "缩到 32 像素宽看不清", "网站小图标、通知栏放不下，准备只有首字或图形的图标版"))
    prev = hk.new_path(f.with_name(f.stem + "_小尺寸预览.png"))
    small_preview(im, prev)
    print(f"小尺寸预览：{prev}（打开看最小的几个还认不认得出）")
    if a.name:
        issues += name_issues(a.name, a.en or "", a.slogan or "")
        tip = class_tip(a.industry, a.name)
        if tip:
            print("△ " + tip)
    print()
    return show_issues(issues)


def cmd_name(a):
    name = re.sub(r"\s+", "", a.name)
    issues = name_issues(name, a.en or "", a.slogan or "")
    style, why = guess_style(a.industry, name)
    print(f"名称：{name}" + (f" / {a.en}" if a.en else "") + (f"，标语：{a.slogan}" if a.slogan else ""))
    print(f"建议风格：{style}（{R.STYLES[style][4]}）" + (f"，按「{why}」" if why else ""))
    rc = show_issues(issues)
    tip = class_tip(a.industry, name)
    if tip:
        print("△ " + tip)
    print("△ 撞名要自己查：商标在「中国商标网」商标查询（同类别里一样或很像的都算），公司字号在名称自主申报系统")
    print("△ 这里只能查出明显的问题，不代表一定能注册下来")
    return rc


# ---------------------------------------------------------------- 图片转矢量

def cmd_trace(a):
    import cv2
    import numpy as np
    from PIL import Image
    f = hk.need_file(a.image, *IMG_EXT)
    im = load_rgba(f)
    box = content_box(im)
    if box is None:
        raise hk.UserError("图里没东西（全透明或全白）")
    im = im.crop(box)
    k = 1600 / max(im.size)
    if k < 1 or max(im.size) < 1000:
        im = im.resize((max(1, round(im.width * k)), max(1, round(im.height * k))), Image.LANCZOS)
    arr = np.asarray(im)
    rgb = cv2.medianBlur(np.ascontiguousarray(arr[..., :3]), 3)
    alpha = arr[..., 3]
    if alpha.min() < 250:
        fg = alpha > 128
    else:
        border = np.concatenate([rgb[0], rgb[-1], rgb[:, 0], rgb[:, -1]]).astype(int)
        bg = np.median(border, axis=0)
        fg = np.abs(rgb.astype(int) - bg).sum(axis=2) > 60
    if fg.sum() < 50:
        raise hk.UserError("分不出图案和背景：背景要是纯色或透明的")
    n = a.colors or max(1, min(6, len(main_colors(Image.fromarray(np.dstack([rgb, fg.astype("uint8") * 255]), "RGBA")))))
    lab = cv2.cvtColor(rgb, cv2.COLOR_RGB2LAB)[fg].astype(np.float32)
    crit = (cv2.TERM_CRITERIA_EPS + cv2.TERM_CRITERIA_MAX_ITER, 30, 0.5)
    cv2.setRNGSeed(7)
    _, lab_idx, _ = cv2.kmeans(lab, n, None, crit, 3, cv2.KMEANS_PP_CENTERS)
    label = np.full(fg.shape, -1, np.int32)
    label[fg] = lab_idx.ravel()
    H, W = fg.shape
    sx, sy = box[2] - box[0], box[3] - box[1]
    sc = sx / W
    min_area = max(12, W * H * 0.00002)
    eps = {"细": 0.6, "中": 1.2, "粗": 2.2}[a.detail]
    layers, total_pts = [], 0
    render = np.full((H, W, 3), 255, np.uint8)
    for i in range(n):
        m = (label == i).astype(np.uint8) * 255
        m = cv2.morphologyEx(m, cv2.MORPH_OPEN, np.ones((2, 2), np.uint8))
        if m.sum() == 0:
            continue
        color = tuple(int(v) for v in rgb[label == i].mean(axis=0))
        cs, _ = cv2.findContours(m, cv2.RETR_CCOMP, cv2.CHAIN_APPROX_NONE)
        polys = []
        for c in cs:
            if abs(cv2.contourArea(c)) < min_area:
                continue
            ap = cv2.approxPolyDP(c, eps, True)
            if len(ap) >= 3:
                polys.append(ap.reshape(-1, 2))
        if not polys:
            continue
        acc = np.zeros((H, W), np.uint8)
        for pts in polys:
            one = np.zeros((H, W), np.uint8)
            cv2.fillPoly(one, [pts.astype(np.int32)], 1)
            acc ^= one
        render[acc > 0] = color
        total_pts += sum(len(x) for x in polys)
        layers.append((int((label == i).sum()), color, polys))
    layers.sort(key=lambda x: -x[0])
    fmt = lambda v: f"{v * sc:.1f}".rstrip("0").rstrip(".")
    out_svg = [f'<svg xmlns="{SVG_NS}" viewBox="0 0 {sx} {sy}" width="{sx}" height="{sy}">']
    for _, color, polys in layers:
        hx = "#%02X%02X%02X" % color
        d = "".join("M" + " ".join(f"{fmt(x)},{fmt(y)}" for x, y in pts) + "Z" for pts in polys)
        out_svg.append(f'<path d="{d}" fill="{hx}" fill-rule="evenodd" stroke="{hx}" stroke-width="{0.6 * sc:.2f}"/>')
    out_svg.append("</svg>")
    svg = hk.new_path(Path(a.out).expanduser() if a.out else f.with_name(f.stem + "_矢量.svg"))
    svg.write_text("\n".join(out_svg) + "\n", encoding="utf-8")
    orig = np.asarray(on_white(Image.fromarray(arr, "RGBA")))
    diff = np.abs(orig.astype(int) - render.astype(int)).sum(axis=2) > 90
    match = 1 - diff.mean()
    cmp_img = np.full((H, W * 2 + 40, 3), 255, np.uint8)
    cmp_img[:, :W] = orig
    cmp_img[:, W + 40:] = render
    cmp_path = hk.new_path(svg.with_name(svg.stem + "_对比.png"))
    Image.fromarray(cmp_img).save(cmp_path)
    print(f"已转成矢量：{svg}（{len(layers)} 种颜色，{total_pts} 个节点）")
    print(f"对比图：{cmp_path}（左边原图，右边矢量重画的，看细节、字有没有变形）")
    print(f"和原图一样的像素约 {match * 100:.1f}%")
    for _, color, _ in layers:
        print(f"  颜色 #{color[0]:02X}{color[1]:02X}{color[2]:02X}")
    if match < 0.95:
        print("△ 差得比较多：有渐变、阴影、照片质感的图不适合转矢量；可以试 --colors 加颜色数，或者 --detail 细")
    if total_pts > 6000:
        print("△ 节点很多，文件偏大；--detail 粗 能减少")
    print("△ 转出来是多边形，曲线不如设计师手画的顺；字要转得好，最好用原来的字体重排（make）")
    return 0


# ---------------------------------------------------------------- 示例、环境

def cmd_sample(a):
    out = a.out or "Logo示例"
    print("示例：轻食店「青禾轻食」，英文 Qinghe Salad，标语「好好吃饭」\n")
    ns = argparse.Namespace(name="青禾轻食", en="Qinghe Salad", slogan="好好吃饭", industry="轻食", style=None,
                            color=None, color2=None, font=None, mono=None, out=out)
    cmd_make(ns)
    print(f"\n照着改：make 你的名称 --en 英文 --slogan 标语 --industry 行业")
    return 0


def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    try:
        import cv2
        import fontTools
        import reportlab
        print(f"依赖：fontTools {fontTools.version}、OpenCV {cv2.__version__}、reportlab {reportlab.Version}")
    except ImportError as e:
        print(f"✘ 缺依赖：{e}")
        return 1
    try:
        for role, f in fonts().items():
            print(f"{role}体：{f.name}（{Path(f.path).name}）" +
                  ("，能免费商用" if f.free else "，商用要买授权" if f.free is False else "，授权不明"))
    except hk.UserError as e:
        print(f"✘ {e}")
        return 1
    if any(f.free is False for f in fonts().values()):
        print("△ 建议装能免费商用的字体：" + R.FREE_TIP + "（装好后重新出图就会自动用）")
    print("风格：" + "；".join(f"{k}（{v[4].split('，')[0]}）" for k, v in R.STYLES.items()))
    print("方案：" + "、".join(f"{i}{l}" for i, (l, _) in enumerate(VARIANTS, 1)))
    print("本机运行，免费，不用注册、不用 Key，不联网。\n结论：可以用。")
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(prog="logo.py", description=__doc__)
    s = ap.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("make", help="按名称出 8 个文字 Logo 方案和总览图")
    c.add_argument("name", help="名称（字号、店名、品牌名，不要带「有限公司」）")
    c.add_argument("--en", help="英文名或拼音")
    c.add_argument("--slogan", help="标语（短一点，8 个字以内）")
    c.add_argument("--industry", help="行业，用来选风格和配色，比如 轻食、律所、宠物")
    c.add_argument("--style", choices=list(R.STYLES), help="风格（不写就按行业选）")
    c.add_argument("--color", help="主色：" + "、".join(R.COLORS) + "，或 #RRGGBB")
    c.add_argument("--color2", help="辅色")
    c.add_argument("--mono", help="圆形里的字母（默认取英文或拼音首字母）")
    c.add_argument("--font", help="字体文件 .ttf / .otf / .ttc")
    c.add_argument("--out", help="输出文件夹")
    c = s.add_parser("kit", help="选定一个方案，出全套文件")
    c.add_argument("folder", help="make 出的文件夹")
    c.add_argument("no", type=int, help="方案编号 1~8")
    c.add_argument("--color")
    c.add_argument("--color2")
    c.add_argument("--en")
    c.add_argument("--slogan", help="改标语；写空字符串就去掉")
    c.add_argument("--font")
    c.add_argument("--out")
    c = s.add_parser("check", help="核对现成的 Logo 图片：大小、透明底、颜色、小尺寸看不看得清")
    c.add_argument("image")
    c.add_argument("--name", help="顺便核对名称")
    c.add_argument("--en")
    c.add_argument("--slogan")
    c.add_argument("--industry")
    c = s.add_parser("name", help="只核对名称和标语：品牌名、地名、禁用字样、广告法用语")
    c.add_argument("name")
    c.add_argument("--en")
    c.add_argument("--slogan")
    c.add_argument("--industry")
    c = s.add_parser("trace", help="Logo 图片转 SVG 矢量（适合扁平图案、文字，不适合照片和渐变）")
    c.add_argument("image")
    c.add_argument("--colors", type=int, help="颜色数（不写自动）")
    c.add_argument("--detail", default="中", choices=["细", "中", "粗"])
    c.add_argument("--out")
    c = s.add_parser("sample", help="出一个示例")
    c.add_argument("--out")
    return hk.run(ap, {"make": cmd_make, "kit": cmd_kit, "check": cmd_check, "name": cmd_name,
                       "trace": cmd_trace, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
