"""手抄报·黑板报：按主题和纸张出一张手抄报线稿（大标题空心字、分好的版块、花边、小标题框、写字横线、画画区、小图标），
打印出来描、写、涂色；黑板报按黑板大小出排版图，标好每块多宽多高、离边多远、能写多少字。主题素材（由来、习俗、古诗、
安全知识）另存一份，照着抄。不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import math
import os
import re
import sys
import zlib
from pathlib import Path

import hb_rules as R
import hk_route as hk

# ---------- 字体 ----------
WIN = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts") + os.sep
FONTS = {
    "bold": [("/System/Library/Fonts/Hiragino Sans GB.ttc", 2), ("/System/Library/Fonts/STHeiti Medium.ttc", 1),
             (WIN + "msyhbd.ttc", 0), (WIN + "msyhbd.ttf", 0), (WIN + "simhei.ttf", 0),
             ("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc", 2), ("/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc", 2),
             ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 2), ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0)],
    "regular": [("/System/Library/Fonts/Hiragino Sans GB.ttc", 0), ("/System/Library/Fonts/STHeiti Light.ttc", 1),
                (WIN + "msyh.ttc", 0), (WIN + "msyh.ttf", 0), (WIN + "simhei.ttf", 0),
                ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 2),
                ("/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc", 2), ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0)],
    "kai": [("/System/Library/AssetsV2/com_apple_MobileAsset_Font7/*/AssetData/Kaiti.ttc", 0),
            ("/System/Library/Fonts/Supplemental/Kaiti.ttc", 0), (WIN + "simkai.ttf", 0), (WIN + "STKAITI.TTF", 0),
            ("/usr/share/fonts/truetype/arphic/ukai.ttc", 0)],
}
_fcache = {}
CUSTOM = {}


def font_path(kind):
    if CUSTOM.get("all"):
        return CUSTOM["all"]
    import glob
    for p, i in FONTS.get(kind, []) + FONTS["bold"] + FONTS["regular"]:
        hits = sorted(glob.glob(p)) if "*" in p else ([p] if os.path.exists(p) else [])
        if hits:
            return hits[0], i
    raise hk.UserError("电脑上没找到中文字体，用 --font 指定一个 .ttf / .ttc / .otf 字体文件")


def set_font(path):
    if not path:
        return
    f = Path(path).expanduser()
    if not f.exists():
        raise hk.UserError(f"字体文件不存在：{f}")
    CUSTOM["all"] = (str(f), 0)


def pil_font(kind, px):
    from PIL import ImageFont
    key = (kind, max(6, int(round(px))))
    if key not in _fcache:
        p, i = font_path(kind)
        try:
            _fcache[key] = ImageFont.truetype(p, key[1], index=i)
        except OSError:
            _fcache[key] = ImageFont.truetype(p, key[1], index=0)
    return _fcache[key]


def rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def mix(a, b, t):
    return tuple(int(round(a[i] * (1 - t) + b[i] * t)) for i in range(3))


# ---------- 画布：坐标都是毫米，u 是装饰的放大倍数（黑板用） ----------
class Canvas:
    def __init__(self, w_mm, h_mm, k, mode="line", u=1.0):
        from PIL import Image, ImageDraw
        self.w, self.h, self.k, self.mode, self.u = w_mm, h_mm, k, mode, u
        if mode == "board":
            self.paper, self.ink = rgb("#23483A"), rgb("#F4F3EA")
            self.guide, self.note = rgb("#6F9483"), rgb("#FFE27A")
        else:
            self.paper, self.ink = (255, 255, 255), (30, 30, 30)
            self.guide, self.note = rgb("#B4B4B4"), rgb("#9A9A9A")
        self.im = Image.new("RGB", (max(1, int(round(w_mm * k))), max(1, int(round(h_mm * k)))), self.paper)
        self.d = ImageDraw.Draw(self.im)
        self.lw = 0.55 * u

    def px(self, v):
        return v * self.k

    def P(self, x, y):
        return (x * self.k, y * self.k)

    def W(self, w=None):
        return max(1, int(round((w if w is not None else self.lw) * self.k)))

    def fill_of(self, c):
        """线稿一律填白；上色参考填颜色；黑板填黑板色"""
        if self.mode == "color" and c:
            return rgb(c) if isinstance(c, str) else c
        return self.paper

    # 基本形状
    def line(self, pts, w=None, color=None, dash=None):
        color = color or self.ink
        pts = [self.P(*p) for p in pts]
        if not dash:
            self.d.line(pts, fill=color, width=self.W(w), joint="curve")
            return
        on, off = dash[0] * self.k, dash[1] * self.k
        for (x0, y0), (x1, y1) in zip(pts, pts[1:]):
            L = math.hypot(x1 - x0, y1 - y0)
            if L == 0:
                continue
            ux, uy = (x1 - x0) / L, (y1 - y0) / L
            s = 0.0
            while s < L:
                e = min(L, s + on)
                self.d.line([(x0 + ux * s, y0 + uy * s), (x0 + ux * e, y0 + uy * e)], fill=color, width=self.W(w))
                s = e + off

    def poly(self, pts, fill=None, w=None, outline=True, color=None):
        p = [self.P(*q) for q in pts]
        self.d.polygon(p, fill=self.fill_of(fill) if fill is not False else None)
        if outline:
            self.d.line(p + [p[0]], fill=color or self.ink, width=self.W(w), joint="curve")

    def rect(self, x, y, w, h, fill=None, lw=None, color=None, radius=0):
        box = [self.P(x, y), self.P(x + w, y + h)]
        f = self.fill_of(fill) if fill is not False else None
        if radius:
            self.d.rounded_rectangle(box, radius=radius * self.k, fill=f, outline=color or self.ink, width=self.W(lw))
        else:
            self.d.rectangle(box, fill=f, outline=color or self.ink, width=self.W(lw))

    def circle(self, cx, cy, r, fill=None, lw=None, color=None, solid=False):
        box = [self.P(cx - r, cy - r), self.P(cx + r, cy + r)]
        if solid:
            self.d.ellipse(box, fill=color or self.ink)
            return
        self.d.ellipse(box, fill=self.fill_of(fill) if fill is not False else None, outline=color or self.ink,
                       width=self.W(lw))

    def ellipse(self, cx, cy, rx, ry, fill=None, lw=None):
        box = [self.P(cx - rx, cy - ry), self.P(cx + rx, cy + ry)]
        self.d.ellipse(box, fill=self.fill_of(fill) if fill is not False else None, outline=self.ink, width=self.W(lw))

    def arc(self, box, a0, a1, w=None, color=None):
        self.d.arc([self.P(box[0], box[1]), self.P(box[2], box[3])], a0, a1, fill=color or self.ink, width=self.W(w))

    # 文字
    def text_w(self, s, size_mm, kind="bold"):
        f = pil_font(kind, size_mm * self.k)
        b = self.d.textbbox((0, 0), s, font=f)
        return (b[2] - b[0]) / self.k

    def text(self, x, y, s, size_mm, kind="bold", anchor="mm", color=None, hollow=False, fill=None, stroke=None):
        f = pil_font(kind, size_mm * self.k)
        if hollow:
            sw = max(2, int(round(size_mm * self.k * (stroke or 0.05))))
            self.d.text(self.P(x, y), s, font=f, anchor=anchor, fill=self.fill_of(fill), stroke_width=sw,
                        stroke_fill=color or self.ink)
        else:
            self.d.text(self.P(x, y), s, font=f, anchor=anchor, fill=color or self.ink)


# ---------- 小图标（单位坐标 -1～1，y 向下） ----------
def rot(pts, deg):
    a = math.radians(deg)
    c, s = math.cos(a), math.sin(a)
    return [(x * c - y * s, x * s + y * c) for x, y in pts]


def icon(cv, name, cx, cy, r, fill=None):
    T = lambda pts: [(cx + x * r, cy + y * r) for x, y in pts]
    lw = cv.lw
    fill = fill or "#FFE9B8"
    f = getattr(sys.modules[__name__], "ic_" + name, None)
    if f is None:
        f = ic_star
    f(cv, T, cx, cy, r, fill, lw)


def ring(n, r0, r1=None, a0=-90.0):
    r1 = r0 if r1 is None else r1
    out = []
    for i in range(n):
        a = math.radians(a0 + 360.0 * i / n)
        rr = r0 if i % 2 == 0 else r1
        out.append((rr * math.cos(a), rr * math.sin(a)))
    return out


def ic_star(cv, T, cx, cy, r, fill, lw):
    cv.poly(T(ring(10, 1.0, 0.44)), fill=fill)


def ic_heart(cv, T, cx, cy, r, fill, lw):
    pts = []
    for i in range(60):
        t = 2 * math.pi * i / 60
        x = 16 * math.sin(t) ** 3
        y = 13 * math.cos(t) - 5 * math.cos(2 * t) - 2 * math.cos(3 * t) - math.cos(4 * t)
        pts.append((x / 17, -y / 17 + 0.1))
    cv.poly(T(pts), fill=fill)


def ic_flower(cv, T, cx, cy, r, fill, lw):
    for x, y in ring(5, 0.52):
        cv.circle(cx + x * r, cy + y * r, 0.45 * r, fill=fill)
    cv.circle(cx, cy, 0.3 * r, fill="#FFE9B8")


def ic_mum(cv, T, cx, cy, r, fill, lw):
    petal = [(0.18 * math.sin(math.pi * s / 10), -0.25 - 0.75 * s / 10) for s in range(11)]
    petal += [(-x, y) for x, y in reversed(petal)]
    for i in range(14):
        cv.poly(T(rot(petal, i * 360 / 14)), fill=fill)
    cv.circle(cx, cy, 0.3 * r, fill="#FFE9B8")


def ic_sun(cv, T, cx, cy, r, fill, lw):
    for x, y in ring(8, 1.0):
        cv.line(T([(x * 0.66, y * 0.66), (x * 0.98, y * 0.98)]))
    cv.circle(cx, cy, 0.5 * r, fill=fill or "#FFE9B8")


def ic_cloud(cv, T, cx, cy, r, fill, lw):
    cs = [(-0.5, 0.15, 0.38), (-0.08, -0.18, 0.5), (0.45, 0.05, 0.42), (0.05, 0.3, 0.38)]
    for x, y, rr in cs:
        cv.circle(cx + x * r, cy + y * r, rr * r + lw / 2, color=cv.ink, solid=True)
    for x, y, rr in cs:
        cv.circle(cx + x * r, cy + y * r, rr * r - lw / 2, fill=fill, lw=0.001, color=cv.fill_of(fill))


def ic_leaf(cv, T, cx, cy, r, fill, lw):
    pts = [(0.42 * math.sin(math.pi * s / 16), 0.9 - 1.8 * s / 16) for s in range(17)]
    pts += [(-x, y) for x, y in reversed(pts)]
    cv.poly(T(rot(pts, 35)), fill=fill)
    cv.line(T(rot([(0, 1.05), (0, -0.7)], 35)))


def ic_snowflake(cv, T, cx, cy, r, fill, lw):
    for i in range(6):
        a = i * 60
        cv.line(T(rot([(0, 0), (0, -1)], a)))
        for side in (-1, 1):
            cv.line(T(rot([(0, -0.55), (0.28 * side, -0.82)], a)))
            cv.line(T(rot([(0, -0.3), (0.18 * side, -0.48)], a)))


def ic_lantern(cv, T, cx, cy, r, fill, lw):
    cv.line(T([(0, -1), (0, -0.72)]))
    for i in (-1, 0, 1):
        cv.line(T([(i * 0.12, 0.7), (i * 0.18, 1.0)]))
    cv.ellipse(cx, cy, 0.78 * r, 0.6 * r, fill=fill)
    cv.ellipse(cx, cy, 0.38 * r, 0.6 * r, fill=False)
    cv.line(T([(0, -0.6), (0, 0.6)]))
    cv.rect(cx - 0.28 * r, cy - 0.76 * r, 0.56 * r, 0.18 * r, fill="#FFE9B8")
    cv.rect(cx - 0.28 * r, cy + 0.58 * r, 0.56 * r, 0.16 * r, fill="#FFE9B8")


def ic_moon(cv, T, cx, cy, r, fill, lw):
    d, r2 = 0.45, 0.85
    xi = (1 - r2 * r2 + d * d) / (2 * d)
    yi = math.sqrt(max(0.0, 1 - xi * xi))
    a1 = math.degrees(math.atan2(yi, xi))
    b1 = math.degrees(math.atan2(yi, xi - d))
    pts = []
    for i in range(41):
        a = math.radians(a1 + (360 - 2 * a1) * i / 40)
        pts.append((math.cos(a), -math.sin(a)))
    for i in range(41):
        b = math.radians(360 - b1 - (360 - 2 * b1) * i / 40)
        pts.append((d + r2 * math.cos(b), -r2 * math.sin(b)))
    cv.poly(T(rot(pts, -25)), fill=fill or "#FFE9B8")


def ic_book(cv, T, cx, cy, r, fill, lw):
    left = [(-1, -0.55), (0, -0.4), (0, 0.72), (-1, 0.57)]
    cv.poly(T(left), fill=fill)
    cv.poly(T([(-x, y) for x, y in left]), fill=fill)
    for i in range(3):
        y = -0.2 + i * 0.25
        cv.line(T([(-0.8, y), (-0.2, y + 0.1)]), w=lw * 0.7)
        cv.line(T([(0.8, y), (0.2, y + 0.1)]), w=lw * 0.7)


def ic_pencil(cv, T, cx, cy, r, fill, lw):
    body = [(-1, -0.18), (0.55, -0.18), (0.55, 0.18), (-1, 0.18)]
    cv.poly(T(rot(body, -35)), fill=fill)
    cv.poly(T(rot([(0.55, -0.18), (1.0, 0), (0.55, 0.18)], -35)), fill="#FFE9B8")
    cv.poly(T(rot([(-1, -0.18), (-0.78, -0.18), (-0.78, 0.18), (-1, 0.18)], -35)), fill="#FFD6D6")
    cv.poly(T(rot([(0.85, -0.06), (1.0, 0), (0.85, 0.06)], -35)), fill=False)


def ic_balloon(cv, T, cx, cy, r, fill, lw):
    pts = [(0, 0.45)]
    for i in range(12):
        t = i / 11
        pts.append((0.08 * math.sin(t * 9), 0.45 + 0.55 * t))
    cv.line(T(pts), w=lw * 0.8)
    cv.poly(T([(-0.1, 0.48), (0.1, 0.48), (0, 0.36)]), fill=fill)
    cv.ellipse(cx, cy - 0.22 * r, 0.52 * r, 0.62 * r, fill=fill)
    cv.arc((cx - 0.32 * r, cy - 0.65 * r, cx + 0.12 * r, cy - 0.1 * r), 200, 250, w=lw * 0.8)


def ic_tree(cv, T, cx, cy, r, fill, lw):
    cv.rect(cx - 0.12 * r, cy + 0.5 * r, 0.24 * r, 0.5 * r, fill="#FFE9B8")
    for top, bot, half in ((-0.2, 0.55, 0.75), (-0.6, 0.15, 0.6), (-1.0, -0.25, 0.42)):
        cv.poly(T([(0, top), (half, bot), (-half, bot)]), fill=fill or "#D8F0C8")


def ic_drop(cv, T, cx, cy, r, fill, lw):
    pts = [(0.72 * math.sin(t) * math.sin(t / 2), -0.95 * math.cos(t)) for t in (2 * math.pi * i / 50 for i in range(50))]
    cv.poly(T(pts), fill=fill)
    cv.arc((cx - 0.4 * r, cy - 0.05 * r, cx + 0.2 * r, cy + 0.6 * r), 120, 190, w=lw * 0.8)


def ic_rocket(cv, T, cx, cy, r, fill, lw):
    cv.poly(T([(-0.15, 0.68), (0, 1.0), (0.15, 0.68)]), fill="#FFE9B8")
    for s in (-1, 1):
        cv.poly(T([(0.28 * s, 0.1), (0.58 * s, 0.68), (0.28 * s, 0.55)]), fill=fill)
    body = [(0, -1)]
    for i in range(1, 9):
        t = i / 8
        body.append((0.3 * math.sin(t * math.pi / 2), -1 + 0.5 * t))
    body += [(0.3, 0.6), (0.2, 0.7), (-0.2, 0.7), (-0.3, 0.6)]
    body += [(-x, y) for x, y in reversed(body[1:9])]
    cv.poly(T(body), fill="#FFFFFF" if cv.mode == "color" else None)
    cv.circle(cx, cy - 0.28 * r, 0.14 * r, fill="#CDE7FF")


def ic_burst(cv, T, cx, cy, r, fill, lw):
    for i, (x, y) in enumerate(ring(12, 1.0)):
        k = 0.92 if i % 2 else 0.72
        cv.line(T([(x * 0.25, y * 0.25), (x * k, y * k)]))
        cv.circle(cx + x * (k + 0.1) * r, cy + y * (k + 0.1) * r, 0.06 * r, solid=True)
    cv.circle(cx, cy, 0.14 * r, fill=fill)


def ic_kite(cv, T, cx, cy, r, fill, lw):
    cv.line(T([(0, 0.55), (0.15, 0.7), (0.05, 0.85), (0.25, 1.0)]), w=lw * 0.8)
    for x, y in ((0.15, 0.7), (0.05, 0.85)):
        cv.poly(T([(x - 0.1, y - 0.06), (x + 0.1, y + 0.06), (x + 0.1, y - 0.06), (x - 0.1, y + 0.06)]), fill=fill)
    cv.poly(T([(0, -1), (0.62, -0.25), (0, 0.55), (-0.62, -0.25)]), fill=fill)
    cv.line(T([(0, -1), (0, 0.55)]), w=lw * 0.8)
    cv.line(T([(-0.62, -0.25), (0.62, -0.25)]), w=lw * 0.8)


def ic_zongzi(cv, T, cx, cy, r, fill, lw):
    cv.poly(T([(0, -0.9), (0.15, -0.8), (0.9, 0.55), (0.82, 0.7), (-0.82, 0.7), (-0.9, 0.55), (-0.15, -0.8)]),
            fill=fill or "#D8F0C8")
    cv.line(T([(-0.55, 0.05), (0.55, 0.05)]), w=lw * 1.2)
    cv.line(T([(-0.3, -0.35), (0.6, 0.7)]), w=lw * 0.7)


def ic_boat(cv, T, cx, cy, r, fill, lw):
    cv.line(T([(-1, 0.78), (-0.6, 0.68), (-0.2, 0.78), (0.2, 0.68), (0.6, 0.78), (1, 0.68)]))
    cv.line(T([(-0.3, -0.1), (-0.6, 0.5)]), w=lw * 0.8)
    cv.line(T([(0.25, -0.1), (-0.05, 0.5)]), w=lw * 0.8)
    cv.poly(T([(-1, 0.05), (0.8, 0.05), (1.0, -0.4), (0.82, -0.48), (0.68, 0.05), (0.62, 0.5), (-0.75, 0.5)]),
            fill=fill)
    cv.circle(cx + 0.88 * r, cy - 0.38 * r, 0.04 * r, solid=True)


def ic_mountain(cv, T, cx, cy, r, fill, lw):
    cv.poly(T([(-0.1, 0.7), (0.45, -0.3), (1, 0.7)]), fill="#D8F0C8")
    cv.poly(T([(-1, 0.7), (-0.35, -0.65), (0.3, 0.7)]), fill=fill or "#D8F0C8")
    cv.line(T([(-0.55, -0.24), (-0.42, -0.32), (-0.3, -0.2), (-0.16, -0.27)]), w=lw * 0.8)


def ic_earth(cv, T, cx, cy, r, fill, lw):
    cv.circle(cx, cy, r, fill="#CDE7FF")
    cv.poly(T([(-0.7, -0.4), (-0.3, -0.62), (0.05, -0.4), (-0.1, -0.1), (-0.45, 0.1), (-0.72, -0.05)]), fill="#D8F0C8")
    cv.poly(T([(0.2, 0.05), (0.62, -0.18), (0.8, 0.2), (0.5, 0.6), (0.2, 0.5)]), fill="#D8F0C8")


def ic_bin(cv, T, cx, cy, r, fill, lw):
    cv.poly(T([(-0.58, -0.45), (0.58, -0.45), (0.46, 1.0), (-0.46, 1.0)]), fill=fill or "#D8F0C8")
    cv.rect(cx - 0.72 * r, cy - 0.68 * r, 1.44 * r, 0.23 * r, fill=fill or "#D8F0C8")
    cv.rect(cx - 0.2 * r, cy - 0.85 * r, 0.4 * r, 0.17 * r, fill=False)
    for x in (-0.22, 0, 0.22):
        cv.line(T([(x, -0.25), (x * 0.9, 0.8)]), w=lw * 0.8)


def ic_light(cv, T, cx, cy, r, fill, lw):
    cv.rect(cx - 0.42 * r, cy - r, 0.84 * r, 2 * r, fill="#FFFFFF" if cv.mode == "color" else None, radius=0.2 * r)
    for y, c in ((-0.62, "#FFB3B3"), (0, "#FFE9B8"), (0.62, "#C8EBB8")):
        cv.circle(cx, cy + y * r, 0.26 * r, fill=c)


def ic_planet(cv, T, cx, cy, r, fill, lw):
    ringp = [(math.cos(t), 0.3 * math.sin(t)) for t in (2 * math.pi * i / 60 for i in range(61))]
    ringp = rot(ringp, -20)
    back = [p for i, p in enumerate(ringp) if i >= 30]
    front = [p for i, p in enumerate(ringp) if i <= 30]
    cv.line(T(back))
    cv.circle(cx, cy, 0.58 * r, fill=fill or "#E6D9FF")
    cv.line(T(front))


def ic_eye(cv, T, cx, cy, r, fill, lw):
    up = [(x / 10, -0.55 * math.sin(math.pi * (x + 10) / 20)) for x in range(-10, 11)]
    lo = [(x / 10, 0.45 * math.sin(math.pi * (x + 10) / 20)) for x in range(10, -11, -1)]
    cv.poly(T(up + lo), fill="#FFFFFF" if cv.mode == "color" else None)
    cv.circle(cx, cy - 0.03 * r, 0.36 * r, fill=fill or "#CDE7FF")
    cv.circle(cx, cy - 0.03 * r, 0.15 * r, solid=True)
    for x in (-0.45, 0, 0.45):
        y0 = -0.55 * math.sin(math.pi * (x + 1) / 2)
        cv.line(T([(x, y0), (x * 1.25, y0 - 0.25)]), w=lw * 0.8)


def ic_shield(cv, T, cx, cy, r, fill, lw):
    cv.poly(T([(0, -1), (0.8, -0.7), (0.75, 0.15), (0, 1), (-0.75, 0.15), (-0.8, -0.7)]), fill=fill or "#CDE7FF")
    cv.line(T([(-0.35, 0), (-0.08, 0.3), (0.4, -0.3)]), w=lw * 1.4)


# ---------- 花边 ----------
def border(cv, style, x, y, w, h):
    u = cv.u
    if style == "double":
        cv.rect(x, y, w, h, fill=False)
        cv.rect(x + 1.6 * u, y + 1.6 * u, w - 3.2 * u, h - 3.2 * u, fill=False, lw=cv.lw * 0.6)
    elif style == "round":
        cv.rect(x, y, w, h, fill=False, radius=min(6 * u, w / 6, h / 6), lw=cv.lw * 1.3)
    elif style == "dash":
        pts = [(x, y), (x + w, y), (x + w, y + h), (x, y + h), (x, y)]
        cv.line(pts, dash=(3 * u, 1.8 * u), w=cv.lw * 1.2)
    elif style == "dots":
        cv.rect(x + 1.4 * u, y + 1.4 * u, w - 2.8 * u, h - 2.8 * u, fill=False, lw=cv.lw * 0.6)
        for px_, py_ in perimeter(x, y, w, h, 3.2 * u):
            cv.circle(px_, py_, 0.55 * u, solid=True)
    elif style == "wave":
        cv.line(wave_path(x + 1.2 * u, y + 1.2 * u, w - 2.4 * u, h - 2.4 * u, 1.1 * u, 8 * u), w=cv.lw * 1.1)
    elif style == "scallop":
        s = 7 * u
        x0, y0, w0, h0 = x + s / 2, y + s / 2, w - s, h - s
        nx, ny = max(1, round(w0 / s)), max(1, round(h0 / s))
        sx, sy = w0 / nx, h0 / ny
        for i in range(nx):
            cv.arc((x0 + i * sx, y0 - sx / 2, x0 + (i + 1) * sx, y0 + sx / 2), 180, 360)
            cv.arc((x0 + i * sx, y0 + h0 - sx / 2, x0 + (i + 1) * sx, y0 + h0 + sx / 2), 0, 180)
        for j in range(ny):
            cv.arc((x0 - sy / 2, y0 + j * sy, x0 + sy / 2, y0 + (j + 1) * sy), 90, 270)
            cv.arc((x0 + w0 - sy / 2, y0 + j * sy, x0 + w0 + sy / 2, y0 + (j + 1) * sy), 270, 450)
        cv.rect(x0 + 1.2 * u, y0 + 1.2 * u, w0 - 2.4 * u, h0 - 2.4 * u, fill=False, lw=cv.lw * 0.5)
    else:  # corner
        cv.rect(x, y, w, h, fill=False)
        L, i = min(9 * u, w / 5, h / 5), 1.8 * u
        for cx, cy, sx, sy in ((x, y, 1, 1), (x + w, y, -1, 1), (x, y + h, 1, -1), (x + w, y + h, -1, -1)):
            cv.line([(cx + sx * i, cy + sy * (i + L)), (cx + sx * i, cy + sy * i), (cx + sx * (i + L), cy + sy * i)],
                    w=cv.lw * 1.4)
            cv.circle(cx + sx * i, cy + sy * i, 1.1 * u, fill="#FFD6D6")


def perimeter(x, y, w, h, step):
    out = []
    for (x0, y0), (x1, y1) in (((x, y), (x + w, y)), ((x + w, y), (x + w, y + h)), ((x + w, y + h), (x, y + h)),
                               ((x, y + h), (x, y))):
        L = math.hypot(x1 - x0, y1 - y0)
        n = max(1, round(L / step))
        out += [(x0 + (x1 - x0) * k / n, y0 + (y1 - y0) * k / n) for k in range(n)]
    return out


def wave_path(x, y, w, h, amp, lam):
    pts = []
    for (x0, y0), (x1, y1) in (((x, y), (x + w, y)), ((x + w, y), (x + w, y + h)), ((x + w, y + h), (x, y + h)),
                               ((x, y + h), (x, y))):
        L = math.hypot(x1 - x0, y1 - y0)
        n = max(1, round(L / lam))
        ux, uy = (x1 - x0) / L, (y1 - y0) / L
        nx, ny = uy, -ux
        steps = n * 16
        for k in range(steps):
            t = k / steps
            off = amp * math.sin(2 * math.pi * n * t)
            pts.append((x0 + ux * L * t + nx * off, y0 + uy * L * t + ny * off))
    pts.append(pts[0])
    return pts


# ---------- 小标题框 ----------
def banner(cv, style, cx, top, bw, bh, text, size, fill):
    x0, x1, y0, y1 = cx - bw / 2, cx + bw / 2, top, top + bh
    if style == "ribbon":
        for s, xe in ((-1, x0), (1, x1)):
            t = bh * 0.7
            cv.poly([(xe, y0 + bh * 0.22), (xe + s * t, y0 + bh * 0.22), (xe + s * t * 0.62, y0 + bh * 0.61),
                     (xe + s * t, y1 + bh * 0.0), (xe, y1)], fill=fill)
        cv.rect(x0, y0, bw, bh * 0.86, fill=fill)
    elif style == "pill":
        cv.rect(x0, y0, bw, bh, fill=fill, radius=bh / 2)
    elif style == "tag":
        p = bh * 0.38
        cv.poly([(x0, y0), (x1, y0), (x1 + p, y0 + bh / 2), (x1, y1), (x0, y1), (x0 + p, y0 + bh / 2)], fill=fill)
    else:  # scroll
        cv.rect(x0, y0 + bh * 0.06, bw, bh * 0.88, fill=fill)
        for xe in (x0, x1):
            cv.ellipse(xe, y0 + bh / 2, bh * 0.2, bh * 0.56, fill=fill)
    ty = y0 + (bh * 0.43 if style == "ribbon" else bh / 2)
    cv.text(cx, ty, text, size, kind="bold", anchor="mm", color=cv.ink)


# ---------- 内容 ----------
def read_text_file(path):
    """自己写的内容：「标题：xxx」一行，「## 版块名」开头一块，下面每行一句"""
    p = hk.need_file(path, ".txt", ".md")
    title, blocks = None, []
    for raw in hk.read_text(p).splitlines():
        s = raw.strip()
        if not s:
            continue
        m = re.match(r"^(大标题|标题)\s*[:：]\s*(.+)$", s)
        if m and not blocks:
            title = m.group(2).strip()
            continue
        if s.startswith("#"):
            blocks.append([s.lstrip("#").strip() or "版块", [], ""])
            continue
        if not blocks:
            blocks.append(["版块", [], ""])
        if re.match(r"^(提示|写作提示)\s*[:：]", s):
            blocks[-1][2] = re.sub(r"^(提示|写作提示)\s*[:：]\s*", "", s)
        else:
            blocks[-1][1].append(re.sub(r"^[-*·•]\s*", "", s))
    if not blocks:
        raise hk.UserError(f"{p.name} 里没读到内容：每块用「## 版块名」开头，下面一行一句")
    return title, [tuple(b) for b in blocks]


def gather(a):
    """定主题、大标题、版块列表"""
    key = R.find_theme(a.theme) if a.theme else None
    if a.theme and not key and not a.text and not a.blocks:
        raise hk.UserError(f"没有「{a.theme}」这个主题的素材。可以：themes 命令看有哪些；或者用 --blocks 自己写版块名"
                           "（比如 --blocks \"由来,习俗,我的感想\"），或者 --text 文件 把内容写好给我")
    th = R.THEMES.get(key, {})
    title = a.title
    blocks = [tuple(b) for b in th.get("blocks", [])]
    if a.text:
        t2, blocks = read_text_file(a.text)
        title = title or t2
    if a.blocks:
        names = [x.strip() for x in re.split(r"[,，、;；/]", a.blocks) if x.strip()]
        old = {b[0]: b for b in blocks}
        blocks = [old.get(n, (n, [], "")) for n in names]
    if not title:
        title = th.get("titles", [None])[0] or (a.theme or "我的手抄报")
    if not blocks:
        blocks = list(R.FILLER[:3])
    return key, th, title.strip(), blocks


def pick_layout(group, n, want):
    lays = R.LAYOUTS[group]
    if want:
        if not 1 <= want <= len(lays):
            raise hk.UserError(f"版式只有 1～{len(lays)}，layouts 命令看样子")
        return want - 1
    counts = [sum(1 for s in L[1] if s[0] == "B") for L in lays]
    for i, c in enumerate(counts):
        if c == n:
            return i
    more = [(c, i) for i, c in enumerate(counts) if c > n]
    if more:
        return min(more)[1]
    return counts.index(max(counts))


def place(group, idx, x0, y0, W, H, gap):
    """版式换成毫米坐标：返回 (标题框, [版块框])"""
    name, slots = R.LAYOUTS[group][idx]
    T, B, D = None, [], []
    ex, ey, EW, EH = x0 - gap / 2, y0 - gap / 2, W + gap, H + gap
    for kind, sx, sy, sw, sh in slots:
        r = (ex + EW * sx / 100 + gap / 2, ey + EH * sy / 100 + gap / 2, EW * sw / 100 - gap, EH * sh / 100 - gap)
        if kind == "T":
            T = r
        elif kind == "D":
            D.append(r)
        else:
            B.append(r)
    return name, T, B, D


def fit_blocks(blocks, slots):
    """版块数对上格子数：多了的去掉（素材里还有），少了的补「我的感想」这类"""
    used = {b[0] for b in blocks}
    out = list(blocks[:slots])
    dropped = [b[0] for b in blocks[slots:]]
    for f in R.FILLER:
        if len(out) >= slots:
            break
        if f[0] not in used:
            out.append(f)
    return out, dropped


def wants_pic(b):
    return ("画" in (b[2] or "") or "画" in b[0]) and not b[1]


# ---------- 排一页 ----------
class Page:
    """一张手抄报或黑板报的排法（和画成线稿还是上色参考无关）"""

    def __init__(self, w, h, group, layout_idx, title, blocks, seed, u=1.0, board=False):
        self.w, self.h, self.u, self.board = w, h, u, board
        M, G = R.MARGIN * u, R.GAP * u
        self.layout_name, self.T, rects, self.deco = place(group, layout_idx, M, M, w - 2 * M, h - 2 * M, G)
        self.title = title
        self.blocks, self.dropped = fit_blocks(blocks, len(rects))
        self.rects = rects
        self.seed = seed
        self.styles = []
        area = lambda i: rects[i][2] * rects[i][3]
        free = [i for i in range(len(rects)) if not self.blocks[i][1]]
        big = max(free or range(len(rects)), key=area)
        if free and area(big) < 0.6 * max(area(i) for i in range(len(rects))):
            big = max(range(len(rects)), key=area)
        any_pic = any(wants_pic(b) for b in self.blocks)
        for i in range(len(rects)):
            bd = R.BORDERS[(seed + i * 3) % len(R.BORDERS)]
            bn = R.BANNERS[(seed // 7 + i) % len(R.BANNERS)]
            col = R.PALETTE[(seed + i) % len(R.PALETTE)]
            pic = "full" if wants_pic(self.blocks[i]) else ("side" if (i == big and not any_pic) else "")
            self.styles.append((bd, bn, col, pic))


def draw_title(cv, pg, icons, name_line=True):
    x, y, w, h = pg.T
    u = cv.u
    iz = min(h * 0.6, w * 0.15)
    tw = w - 2 * iz
    th = h * (0.64 if name_line else 0.8)
    t = pg.title
    cands = [[t]]
    if " " in t or "　" in t:
        parts = [p for p in re.split(r"[ 　]+", t) if p]
        if len(parts) >= 2:
            k = max(1, len(parts) // 2)
            cands.append(["".join(parts[:k]), "".join(parts[k:])] if len(parts) > 2 else parts[:2])
    elif len(t) >= 6:
        k = (len(t) + 1) // 2
        cands.append([t[:k], t[k:]])
    best = None
    for lines in cands:
        size = th / (len(lines) * 1.18)
        for ln in lines:
            size = min(size, tw / max(0.1, cv.text_w(ln, 10) / 10) * 0.96)
        if best is None or size > best[0] * 1.12:
            best = (size, lines)
    size, lines = best
    cy = y + (h - (5.5 * u if name_line else 0)) / 2
    col = R.PALETTE[pg.seed % len(R.PALETTE)]
    for i, ln in enumerate(lines):
        ly = cy + (i - (len(lines) - 1) / 2) * size * 1.18
        cv.text(x + w / 2, ly, ln, size, kind="bold", anchor="mm", hollow=True, fill=col, stroke=0.045)
    r = min(iz * 0.36, h * 0.3)
    if r > 2.5 * u:
        icon(cv, icons[0], x + iz * 0.5, cy, r, R.PALETTE[(pg.seed + 2) % 7])
        icon(cv, icons[1 % len(icons)], x + w - iz * 0.5, cy, r, R.PALETTE[(pg.seed + 4) % 7])
    if name_line:
        cv.text(x + w - 1 * u, y + h - 0.6 * u, "班级：__________   姓名：__________", 3.4 * u, kind="regular",
                anchor="rd", color=cv.note if cv.mode == "board" else cv.ink)


def is_center_line(s):
    """古诗、出处这类短句居中写"""
    return len(s) <= 20 and (s.startswith("《") or ("，" in s and s.endswith(("。", "？", "！")) and len(s) <= 16))


def wrap(cv, s, size, width, kind):
    out, cur = [], ""
    for ch in s:
        if cv.text_w(cur + ch, size, kind) > width and cur:
            if ch in "，。、；：？！”）》":
                cur += ch
                continue
            out.append(cur)
            cur = ch
        else:
            cur += ch
    if cur:
        out.append(cur)
    return out


def draw_block(cv, pg, i, spacing, fill_text):
    """画一个版块；返回 (横线行数, 每行大约几个字, 写不下的)"""
    x, y, w, h = pg.rects[i]
    name, facts, tip = pg.blocks[i]
    bd, bn, col, pic = pg.styles[i]
    u = cv.u
    if cv.mode == "color":
        cv.rect(x, y, w, h, fill=mix((255, 255, 255), rgb(col), 0.22), lw=0.001, color=mix((255, 255, 255), rgb(col), 0.22))
    border(cv, bd, x, y, w, h)
    bh = max(8 * u, min(13 * u, h * 0.16))
    size = bh * 0.5
    tw = cv.text_w(name, size)
    room = w * 0.8 - bh * 1.4
    if tw > room:
        size *= room / tw
        tw = room
    bw = tw + bh * 1.2
    top = y - bh * 0.3
    banner(cv, bn, x + w / 2, top, bw, bh, name, size, col)
    r = 4.2 * u
    if (w - bw) / 2 > 2 * r + 4 * u + bh * 0.8:
        icon(cv, ICONS_NOW[i % len(ICONS_NOW)], x + w - r * 0.6, y + r * 0.4, r, R.PALETTE[(pg.seed + i + 3) % 7])
    inset = 4 * u + (2.5 * u if bd in ("scallop", "wave", "dots") else 0)
    L, Rr = x + inset, x + w - inset
    Tt, Bb = top + bh + 2.5 * u, y + h - inset + 1 * u
    if pic == "full":
        pb = max(Tt + 10 * u, Bb - 2 * spacing - 2 * u)
        cv.line([(L, Tt), (Rr, Tt), (Rr, pb), (L, pb), (L, Tt)], dash=(2.5 * u, 1.6 * u), w=0.3 * u, color=cv.guide)
        cv.text(L + 2 * u, Tt + 2 * u, "画画区", 3 * u, kind="regular", anchor="lt", color=cv.guide)
        Tt = pb
    elif pic == "side":
        if w >= h * 1.3:
            px0 = L + (Rr - L) * 0.58
            cv.line([(px0, Tt), (Rr, Tt), (Rr, Bb), (px0, Bb), (px0, Tt)], dash=(2.5 * u, 1.6 * u), w=0.3 * u,
                    color=cv.guide)
            cv.text(px0 + 2 * u, Tt + 2 * u, "画画区", 3 * u, kind="regular", anchor="lt", color=cv.guide)
            Rr = px0 - 3 * u
        else:
            py0 = Tt + (Bb - Tt) * 0.56
            cv.line([(L, py0), (Rr, py0), (Rr, Bb), (L, Bb), (L, py0)], dash=(2.5 * u, 1.6 * u), w=0.3 * u,
                    color=cv.guide)
            cv.text(L + 2 * u, py0 + 2 * u, "画画区", 3 * u, kind="regular", anchor="lt", color=cv.guide)
            Bb = py0 - 2 * u
    n = max(0, int((Bb - Tt) // spacing))
    for k in range(1, n + 1):
        yy = Tt + k * spacing
        cv.line([(L, yy), (Rr, yy)], w=0.28 * u, color=cv.guide)
    per = max(0, int((Rr - L) // (spacing * 0.8)))
    lost = False
    if fill_text and facts and n:
        fs = spacing * 0.6
        rows = []
        for f in facts:
            if is_center_line(f) and cv.text_w(f, fs, "kai") <= Rr - L:
                rows.append(("c", f))
            else:
                rows += [("l", s) for s in wrap(cv, "　　" + f, fs, Rr - L, "kai")]
        if len(rows) > n:
            rows, lost = rows[:n], True
        tc = rgb("#A6A6A6")
        for k, (al, s) in enumerate(rows, 1):
            yy = Tt + k * spacing - spacing * 0.16
            if al == "c":
                cv.text((L + Rr) / 2, yy, s, fs, kind="kai", anchor="ms", color=tc)
            else:
                cv.text(L, yy, s, fs, kind="kai", anchor="ls", color=tc)
    return n, per, lost


ICONS_NOW = ["star"]


def render(pg, mode, icons, spacing, fill_text, name_line, k, title=True):
    global ICONS_NOW
    ICONS_NOW = icons
    cv = Canvas(pg.w, pg.h, k, mode=mode, u=pg.u)
    info = []
    for i in range(len(pg.rects)):
        info.append(draw_block(cv, pg, i, spacing, fill_text))
    for j, (x, y, w, h) in enumerate(pg.deco):
        icon(cv, icons[(j + 2) % len(icons)], x + w / 2, y + h / 2, min(w, h) * 0.36, R.PALETTE[(pg.seed + j + 5) % 7])
    if title:
        draw_title(cv, pg, icons, name_line)
    else:
        x, y, w, h = pg.T
        cv.line([(x, y), (x + w, y), (x + w, y + h), (x, y + h), (x, y)], dash=(3 * pg.u, 2 * pg.u), w=0.4 * pg.u,
                color=cv.guide)
    return cv, info


# ---------- 尺寸图 ----------
def num(v):
    """厘米数：取到 0.5"""
    r = round(v * 2) / 2
    return str(int(r)) if r == int(r) else f"{r:.1f}"


def annotate(cv, pg, div, unit_name="厘米"):
    """每块标上离左、离上、宽、高（div=10 时毫米换成厘米）"""
    u = cv.u
    sz = 3.3 * u
    col = cv.note if cv.mode == "board" else rgb("#C0392B")
    boxes = [("大标题", pg.T)] + [(b[0], r) for b, r in zip(pg.blocks, pg.rects)]
    for name, (x, y, w, h) in boxes:
        lines = [name, f"离左 {num(x / div)}  离上 {num(y / div)}", f"宽 {num(w / div)} × 高 {num(h / div)}"]
        bw = max(cv.text_w(s, sz, "regular") for s in lines) + 3 * u
        bh = len(lines) * sz * 1.35 + 2 * u
        cx, cy = x + w / 2, y + h / 2
        cv.rect(cx - bw / 2, cy - bh / 2, bw, bh, fill=False, lw=0.3 * u, color=col)
        cv.d.rectangle([cv.P(cx - bw / 2 + 0.2 * u, cy - bh / 2 + 0.2 * u), cv.P(cx + bw / 2 - 0.2 * u, cy + bh / 2 - 0.2 * u)],
                       fill=cv.paper)
        for i, s in enumerate(lines):
            cv.text(cx, cy - bh / 2 + 1 * u + (i + 0.5) * sz * 1.35, s, sz, kind="bold" if i == 0 else "regular",
                    anchor="mm", color=col)
    cv.text(pg.w / 2, pg.h - R.MARGIN * u / 2, f"单位：{unit_name}，都从左上角量起；先用铅笔轻轻画框，画好再描边",
            3 * u, kind="regular", anchor="mm", color=col)


# ---------- 存文件 ----------
def to_pt(mm):
    return mm * 72 / 25.4


def write_pdf(pages, path, title):
    """pages: [(图片, 页宽 mm, 页高 mm)]，图片按页面缩放居中"""
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas
    c = canvas.Canvas(str(path))
    c.setTitle(title)
    for im, w, h in pages:
        pw, ph = to_pt(w), to_pt(h)
        c.setPageSize((pw, ph))
        iw, ih = im.size
        s = min(pw / iw, ph / ih)
        dw, dh = iw * s, ih * s
        c.drawImage(ImageReader(im), (pw - dw) / 2, (ph - dh) / 2, dw, dh)
        c.showPage()
    c.save()


def out_dir(a, default):
    out = Path(a.out).expanduser() if a.out else Path(default)
    if out.exists() and any(out.iterdir()):
        out = hk.new_path(out)
    out.mkdir(parents=True, exist_ok=True)
    return out


def fact_chars(facts):
    return sum(len(f) for f in facts)


def materials(path, head, pg, info, th, extra):
    """素材.txt：每块的素材原文、写作提示、大约能写多少"""
    L = list(head)
    if th.get("titles"):
        L.append("大标题还可以用：" + "、".join(t for t in th["titles"] if t != pg.title))
    L.append("")
    for i, ((name, facts, tip), (n, per, _)) in enumerate(zip(pg.blocks, info), 1):
        L.append(f"【{i}. {name}】大约 {n} 行，每行 {per} 个字左右")
        L += facts
        if tip:
            L.append(f"（自己写：{tip}）")
        if facts and fact_chars(facts) > n * per:
            L.append("（素材比格子多，挑一两句抄）")
        L.append("")
    if pg.dropped:
        L.append("版块比格子多，下面这些没排进去，想用可以换掉上面的：")
        for b in th.get("blocks", []):
            if b[0] in pg.dropped:
                L.append(f"【{b[0]}】")
                L += b[1]
                if b[2]:
                    L.append(f"（自己写：{b[2]}）")
                L.append("")
    L += extra
    L.append("素材是常识和古诗原文，抄之前可以对一下课本；「自己写」的地方用自己的话写。")
    Path(path).write_text("\n".join(L) + "\n", encoding="utf-8")


def seed_of(a, title):
    if a.style:
        return a.style * 5
    return zlib.crc32(title.encode("utf-8")) % 97


def paper_size(name, orient):
    key = R.PAPER_ALIAS.get(name.strip().lower(), R.PAPER_ALIAS.get(name.strip(), name.strip().upper()))
    if key not in R.PAPERS:
        key = name.strip() if name.strip() in R.PAPERS else None
    if not key:
        raise hk.UserError(f"不认识纸张「{name}」，可以用：{'、'.join(R.PAPERS)}")
    w, h = R.PAPERS[key]
    return key, ((w, h) if orient == "横" else (h, w))


def report_blocks(pg, info, unit="字"):
    out = []
    for i, ((name, facts, tip), (n, per, _)) in enumerate(zip(pg.blocks, info), 1):
        s = f"  {i}. {name}：{n} 行，每行约 {per} {unit}"
        if facts:
            c = fact_chars(facts)
            s += f"（素材约 {c} 字，" + ("放得下）" if c <= n * per else "比格子多，挑着抄）")
        elif tip:
            s += f"（自己写：{tip}）"
        if pg.styles[i - 1][3]:
            s += "，带画画区"
        out.append(s)
    return out


# ---------- 命令 ----------
def cmd_make(a):
    set_font(a.font)
    key, th, title, blocks = gather(a)
    if not (key or a.text or a.blocks or a.title):
        raise hk.UserError("说一个主题，比如 --theme 中秋节（themes 命令看有哪些）；或者 --title 加 --blocks 自己定")
    paper, (w, h) = paper_size(a.paper, a.dir)
    grade = a.grade
    spacing = a.line or R.GRADE_LINE[grade]
    if not 5 <= spacing <= 20:
        raise hk.UserError("横线间距在 5～20 毫米之间")
    group = "横" if a.dir == "横" else "竖"
    idx = pick_layout(group, len(blocks), a.layout)
    seed = seed_of(a, title)
    pg = Page(w, h, group, idx, title, blocks, seed)
    icons = th.get("icons") or ["star", "flower", "heart", "sun"]
    k = min(200 / 25.4, 4200 / max(w, h))
    line, info = render(pg, "line", icons, spacing, False, not a.no_name, k)
    color, _ = render(pg, "color", icons, spacing, True, not a.no_name, k)
    size_cv, _ = render(pg, "line", icons, spacing, False, False, k, title=False)
    annotate(size_cv, pg, 10)
    pages = [(line.im, w, h), (color.im, w, h), (size_cv.im, w, h)]
    names = ["线稿", "上色参考", "尺寸图"]
    if a.trace:
        tr, _ = render(pg, "line", icons, spacing, True, not a.no_name, k)
        pages.insert(1, (tr.im, w, h))
        names.insert(1, "描字版")
    out = out_dir(a, f"手抄报-{title.replace(' ', '')[:12]}")
    pdf = out / "手抄报.pdf"
    write_pdf(pages, pdf, title)
    prev = out / "预览.png"
    color.im.resize((max(1, int(color.im.width * 1400 / max(color.im.size))),
                     max(1, int(color.im.height * 1400 / max(color.im.size))))).save(str(prev))
    lay = f"版式 {idx + 1}「{pg.layout_name}」"
    head = [f"手抄报：{title}" + (f"（主题：{key}）" if key else ""),
            f"纸：{paper} {a.dir}放（{w}×{h} 毫米），{lay}，横线间距 {spacing} 毫米"]
    materials(out / "素材.txt", head, pg, info, th, [])
    print(f"手抄报「{title}」：{paper} {a.dir}放，{lay}，{len(pg.blocks)} 个版块，横线间距 {spacing} 毫米"
          + ("" if a.line else f"（{grade}年级）"))
    print("\n".join(report_blocks(pg, info)))
    if pg.dropped:
        print(f"△ 版块比格子多，没排进去：{'、'.join(pg.dropped)}（素材.txt 里有；--blocks 自己挑，或 --layout 换格子多的版式）")
    if not key and a.theme:
        print(f"△ 没有「{a.theme}」的现成素材，版块内容要自己写")
    print(f"\n文件夹：{out}")
    print(f"  手抄报.pdf（{len(pages)} 页：{' / '.join(names)}；按 {paper} 原尺寸）")
    print("  预览.png（上色参考的小图）")
    print("  素材.txt（每块的素材和写作提示，照着抄）")
    if paper != "A4":
        print(f"\n打印：家里只有 A4 打印机就在打印时选「适合纸张 / 缩放到纸张」，缩小打在 A4 上；要 {paper} 原大到打印店打。"
              f"直接在 {paper} 纸上手画的，照「尺寸图」那页量着画框。")
    else:
        print("\n打印：选「实际大小」或「100%」，横线间距才准。")
    print("换个样子：--style 2、3、4… 换花边和小标题框；--layout 换版式（layouts 命令看有哪些）")
    return 0


def cmd_board(a):
    set_font(a.font)
    key, th, title, blocks = gather(a)
    if not (key or a.text or a.blocks or a.title):
        raise hk.UserError("说一个主题，比如 --theme 国庆节（themes 命令看有哪些）；或者 --title 加 --blocks 自己定")
    w, h = a.width, a.height
    if not (100 <= w <= 1200 and 60 <= h <= 400):
        raise hk.UserError("黑板宽 100～1200 厘米、高 60～400 厘米（先用卷尺量一下要出板报的那块地方）")
    if w < h:
        raise hk.UserError("黑板报是横的，宽要比高大")
    char = a.char
    spacing = char * 1.4
    idx = pick_layout("黑板", len(blocks), a.layout)
    seed = seed_of(a, title)
    pg = Page(w, h, "黑板", idx, title, blocks, seed, u=1.4, board=True)
    icons = th.get("icons") or ["star", "flower", "heart", "sun"]
    k = min(12.0, 4200 / w)
    bd, info = render(pg, "board", icons, spacing, False, False, k)
    color, _ = render(pg, "color", icons, spacing, True, False, k)
    size_cv, _ = render(pg, "line", icons, spacing, False, False, k, title=False)
    annotate(size_cv, pg, 1)
    pw, ph = 297, 210
    pages = [(bd.im, pw, ph), (size_cv.im, pw, ph), (color.im, pw, ph)]
    out = out_dir(a, f"黑板报-{title.replace(' ', '')[:12]}")
    pdf = out / "黑板报排版.pdf"
    write_pdf(pages, pdf, title)
    prev = out / "预览.png"
    sc = 1800 / bd.im.width
    bd.im.resize((1800, max(1, int(bd.im.height * sc)))).save(str(prev))
    lay = f"版式 {idx + 1}「{pg.layout_name}」"
    rows = [f"大标题：离左 {num(pg.T[0])}  离上 {num(pg.T[1])}  宽 {num(pg.T[2])} × 高 {num(pg.T[3])} 厘米"]
    for i, (b, r, (n, per, _)) in enumerate(zip(pg.blocks, pg.rects, info), 1):
        rows.append(f"{i}. {b[0]}：离左 {num(r[0])}  离上 {num(r[1])}  宽 {num(r[2])} × 高 {num(r[3])} 厘米，"
                    f"约 {n} 行 × {per} 字")
    head = [f"黑板报：{title}" + (f"（主题：{key}）" if key else ""),
            f"黑板：宽 {num(w)} × 高 {num(h)} 厘米，{lay}，正文字高约 {num(char)} 厘米、行距 {num(spacing)} 厘米", "",
            "每块的位置（从黑板左上角量）："] + rows + [""]
    extra = ["分工建议：一人写大标题，每个版块一人；先用粉笔头轻轻点出框的四个角，拉直线画框，再写字、画画。",
             "写字前先在框里用尺子和粉笔轻轻打横线，写完擦掉。"]
    materials(out / "素材.txt", head, pg, info, th, extra)
    print(f"黑板报「{title}」：黑板 {num(w)}×{num(h)} 厘米，{lay}，{len(pg.blocks)} 个版块，正文字高约 {num(char)} 厘米")
    print("\n".join(rows))
    if pg.dropped:
        print(f"△ 版块比格子多，没排进去：{'、'.join(pg.dropped)}（素材.txt 里有）")
    print(f"\n文件夹：{out}")
    print("  黑板报排版.pdf（3 页：黑板效果 / 尺寸图 / 上色参考）")
    print("  预览.png（黑板效果小图）")
    print("  素材.txt（每块的位置、能写多少字、素材原文、分工建议）")
    print("换个样子：--style 2、3… 换花边；--layout 换版式；黑板大小不是 360×120 的用 --width --height 改")
    return 0


def cmd_themes(a):
    if a.name:
        key = R.find_theme(a.name)
        if not key:
            raise hk.UserError(f"没有「{a.name}」的现成素材；不带名字运行 themes 看全部")
        th = R.THEMES[key]
        print(f"{key}（也叫：{'、'.join(th['alias'])}）")
        print("大标题可选：" + "、".join(th["titles"]))
        for name, facts, tip in th["blocks"]:
            print(f"\n【{name}】")
            for f in facts:
                print("  " + f)
            if tip:
                print(f"  （自己写：{tip}）")
        return 0
    for k, th in R.THEMES.items():
        print(f"{k}（{'、'.join(th['alias'][:4])}）：{'、'.join(b[0] for b in th['blocks'])}")
    print(f"\n共 {len(R.THEMES)} 个主题。themes 主题名 看某个主题的全部素材；没有的主题用 --title 加 --blocks 自己定版块。")
    return 0


def cmd_layouts(a):
    from PIL import Image, ImageDraw
    set_font(a.font)
    cell, pad = 300, 30
    groups = [("横", "手抄报 横放", (297, 210)), ("竖", "手抄报 竖放", (210, 297)), ("黑板", "黑板报", (360, 120))]
    rows = []
    for g, label, (pw, ph) in groups:
        rows.append((label, [(i, n, sl, pw, ph) for i, (n, sl) in enumerate(R.LAYOUTS[g])]))
    ncol = max(len(r[1]) for r in rows)
    W = pad + ncol * (cell + pad)
    H = pad + sum(cell + 90 for _ in rows)
    im = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(im)
    fb, fr = pil_font("bold", 26), pil_font("regular", 22)
    y = pad
    for label, items in rows:
        d.text((pad, y), label, font=fb, fill=(30, 30, 30))
        y += 40
        for j, (i, n, sl, pw, ph) in enumerate(items):
            s = (cell - 40) / max(pw, ph)
            bw, bh = pw * s, ph * s
            x0 = pad + j * (cell + pad) + (cell - bw) / 2
            y0 = y
            d.rectangle([x0, y0, x0 + bw, y0 + bh], outline=(120, 120, 120), width=2)
            nb = 0
            for kind, sx, sy, sw, sh in sl:
                bx0, by0 = x0 + bw * sx / 100 + 3, y0 + bh * sy / 100 + 3
                bx1, by1 = x0 + bw * (sx + sw) / 100 - 3, y0 + bh * (sy + sh) / 100 - 3
                if kind == "T":
                    d.rectangle([bx0, by0, bx1, by1], fill=(255, 214, 214), outline=(200, 80, 80), width=2)
                    d.text(((bx0 + bx1) / 2, (by0 + by1) / 2), "标题", font=fr, fill=(160, 40, 40), anchor="mm")
                elif kind == "D":
                    d.rectangle([bx0, by0, bx1, by1], outline=(180, 180, 180), width=1)
                    d.text(((bx0 + bx1) / 2, (by0 + by1) / 2), "图", font=fr, fill=(150, 150, 150), anchor="mm")
                else:
                    nb += 1
                    d.rectangle([bx0, by0, bx1, by1], fill=(205, 231, 255), outline=(70, 120, 180), width=2)
                    d.text(((bx0 + bx1) / 2, (by0 + by1) / 2), str(nb), font=fr, fill=(40, 80, 140), anchor="mm")
            d.text((pad + j * (cell + pad) + cell / 2, y0 + bh + 8), f"{i + 1}. {n}（{nb} 块）", font=fr,
                   fill=(30, 30, 30), anchor="ma")
        y += cell + 50
        print(f"{label}：" + "　".join(f"{i + 1}.{n}（{sum(1 for s in sl if s[0] == 'B')} 块）" for i, n, sl, _, _ in items))
    f = hk.new_path(Path(a.out or "版式一览.png").expanduser())
    im.crop((0, 0, W, y)).save(str(f))
    print(f"\n版式图：{f}")
    print("make / board 加 --layout 数字 选版式；不选就按版块数自动挑。")
    return 0


SAMPLE_TEXT = """标题：我爱我的家乡
## 家乡在哪里
我的家乡在（写上省、市、县）。
提示：写一写家乡在哪里，离你现在住的地方多远
## 家乡的美食
提示：写一样家乡的好吃的，是什么味道
## 家乡的风景
提示：画一画家乡最美的地方
## 家乡的名人
提示：查一位家乡出过的名人，写他（她）的故事
## 我想对家乡说
提示：写一句想对家乡说的话
"""


def cmd_sample(a):
    folder = Path(a.out or "手抄报示例").expanduser()
    folder.mkdir(parents=True, exist_ok=True)
    f = folder / "我的内容.txt"
    f.write_text(SAMPLE_TEXT, encoding="utf-8")
    print(f"示例内容：{f}（第一行写大标题，「## 版块名」开头一块，「提示：」后面是写作提示）")
    print("试一下：")
    print(f'  make --theme 中秋节 --out "{folder / "中秋节"}"')
    print(f'  make --text "{f}" --paper A3 --grade 低 --out "{folder / "家乡"}"')
    print(f'  board --theme 国庆节 --out "{folder / "国庆黑板报"}"')
    return 0


def doctor():
    import PIL
    print(f"Python {sys.version.split()[0]}，Pillow {PIL.__version__}")
    try:
        import reportlab
        print(f"reportlab {reportlab.Version}")
    except ImportError:
        print("reportlab 没装（存不了 PDF）")
    ok = True
    for kind, label in (("bold", "标题字体"), ("regular", "正文字体"), ("kai", "楷体（素材淡字用）")):
        try:
            p, _ = font_path(kind)
            print(f"{label}：{p}")
        except hk.UserError:
            print(f"{label}：没找到（用 --font 指定）")
            ok = False
    print(f"主题素材 {len(R.THEMES)} 个，纸张 {'、'.join(R.PAPERS)}，版式 横 {len(R.LAYOUTS['横'])} 种、"
          f"竖 {len(R.LAYOUTS['竖'])} 种、黑板 {len(R.LAYOUTS['黑板'])} 种")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。" if ok else "结论：先装中文字体或用 --font。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="hb.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c):
        c.add_argument("--theme", help="主题，比如 中秋节、垃圾分类、防溺水")
        c.add_argument("--title", help="大标题（不写就用主题自带的）")
        c.add_argument("--blocks", help="版块名，逗号隔开，按顺序排")
        c.add_argument("--text", help="自己写好的内容 .txt / .md")
        c.add_argument("--layout", type=int, help="版式编号（layouts 命令看）")
        c.add_argument("--style", type=int, help="换花边、小标题框、颜色：1、2、3…")
        c.add_argument("--font", help="字体文件")
        c.add_argument("--out", help="输出文件夹")

    c = s.add_parser("make", help="出一张手抄报线稿")
    common(c)
    c.add_argument("--paper", default="A4", help="A4、A3、8开、4开、16开，默认 A4")
    c.add_argument("--dir", choices=["横", "竖"], default="横", help="横放还是竖放，默认横")
    c.add_argument("--grade", choices=list(R.GRADE_LINE), default="中", help="低 / 中 / 高年级，定横线间距")
    c.add_argument("--line", type=float, help="横线间距（毫米），写了就不按年级")
    c.add_argument("--trace", action="store_true", help="多一页：素材用淡字印在横线上，照着描")
    c.add_argument("--no-name", action="store_true", help="不要「班级、姓名」那一行")
    c = s.add_parser("board", help="出一张黑板报排版图")
    common(c)
    c.add_argument("--width", type=float, default=R.BOARD_SIZE[0], help="黑板宽（厘米），默认 360")
    c.add_argument("--height", type=float, default=R.BOARD_SIZE[1], help="黑板高（厘米），默认 120")
    c.add_argument("--char", type=float, default=R.BOARD_CHAR, help="正文字高（厘米），默认 5")
    c = s.add_parser("themes", help="有哪些主题、某个主题的素材")
    c.add_argument("name", nargs="?")
    c = s.add_parser("layouts", help="出版式一览图")
    c.add_argument("--out")
    c.add_argument("--font")
    c = s.add_parser("sample", help="出一份示例内容")
    c.add_argument("--out")
    return hk.run(p, {"make": cmd_make, "board": cmd_board, "themes": cmd_themes, "layouts": cmd_layouts,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
