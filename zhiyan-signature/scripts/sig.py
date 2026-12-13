"""签名设计·艺术签名：用电脑上的书法、手写字体把名字排成多款签名（斜签、大姓、叠字、飞线、回勾、竖签），
中文名同时出拼音英文签名；挑中一款后出透明底 PNG（黑、蓝黑）、矢量 SVG、小图和照着练的字帖 PDF。
只用本机字体，不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import glob
import math
import os
import re
import sys
from pathlib import Path

import logging

import hk_route as hk
import sig_rules as R

logging.getLogger("fontTools").setLevel(logging.ERROR)

FONT_EXT = (".ttf", ".ttc", ".otf")
UI_FONTS = ["/System/Library/Fonts/Hiragino Sans GB.ttc", "/System/Library/Fonts/STHeiti Light.ttc",
            os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "msyh.ttc"),
            os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "simhei.ttf"),
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc"]
COMPOUND = ["欧阳", "司马", "诸葛", "上官", "东方", "皇甫", "尉迟", "公孙", "慕容", "令狐", "司徒", "夏侯", "长孙",
            "宇文", "轩辕", "端木", "独孤", "南宫", "万俟", "闻人", "呼延", "百里", "西门", "澹台", "公冶", "申屠"]
SURNAME_PY = {"单": "shan", "曾": "zeng", "解": "xie", "仇": "qiu", "朴": "piao", "查": "zha", "区": "ou", "乐": "yue",
              "盖": "ge", "覃": "qin", "缪": "miao", "翟": "zhai", "任": "ren", "华": "hua", "柏": "bai", "宁": "ning",
              "纪": "ji", "冼": "xian", "那": "na", "尉迟": "yuchi", "万俟": "moqi", "长孙": "zhangsun", "秘": "bi"}
H = 400   # 排版时一个字的基准高度（像素）
SVG_NS = "http:" + "//www.w3.org/2000/svg"  # SVG 文件规定要写的命名空间标识，只是一个名字，不会去联网


def is_cjk(s):
    return any("㐀" <= c <= "鿿" for c in s)


# ---------- 字体 ----------
def font_dirs():
    home = Path.home()
    if sys.platform == "darwin":
        return ["/System/Library/Fonts", "/Library/Fonts", str(home / "Library" / "Fonts")] + \
            sorted(glob.glob("/System/Library/AssetsV2/com_apple_MobileAsset_Font*"))
    if os.name == "nt":
        out = [os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")]
        if os.environ.get("LOCALAPPDATA"):
            out.append(os.path.join(os.environ["LOCALAPPDATA"], "Microsoft", "Windows", "Fonts"))
        return out
    return ["/usr/share/fonts", "/usr/local/share/fonts", str(home / ".fonts"), str(home / ".local" / "share" / "fonts")]


def walk_fonts(d):
    for root, _, files in os.walk(d):
        for f in files:
            if f.lower().endswith(FONT_EXT):
                yield os.path.join(root, f)


def pick_index(path):
    """.ttc 里挑简体那一个"""
    if not path.lower().endswith(".ttc"):
        return 0
    try:
        from fontTools.ttLib import TTCollection
        c = TTCollection(path, lazy=True)
        names = [(f["name"].getDebugName(4) or "") for f in c.fonts]
    except Exception:  # noqa: BLE001
        return 0
    for i, n in enumerate(names):
        if re.search(r"\bSC\b|GB|简", n) and not re.search(r"Bold|W[6-9]", n):
            return i
    for i, n in enumerate(names):
        if re.search(r"\bSC\b|GB|简", n):
            return i
    return 0


class Font:
    def __init__(self, path, index, label, kind):
        self.path, self.index, self.label, self.kind = path, index, label, kind
        self._tt = None
        self._pil = {}

    @property
    def tt(self):
        if self._tt is None:
            from fontTools.ttLib import TTFont
            self._tt = TTFont(self.path, fontNumber=self.index, lazy=True)
        return self._tt

    def covers(self, text):
        try:
            cm = self.tt.getBestCmap() or {}
        except Exception:  # noqa: BLE001
            return False
        return all(ord(c) in cm for c in text if not c.isspace())

    def pil(self, px):
        from PIL import ImageFont
        px = max(4, int(round(px)))
        if px not in self._pil:
            self._pil[px] = ImageFont.truetype(self.path, px, index=self.index)
        return self._pil[px]

    def upem(self):
        return self.tt["head"].unitsPerEm

    def advance(self, ch):
        gn = (self.tt.getBestCmap() or {}).get(ord(ch))
        if gn is None:
            return self.upem() * 0.5
        return self.tt["hmtx"][gn][0]


def find_fonts(extra_dirs=(), extra_files=()):
    seen, out = set(), []
    paths = []
    for d in font_dirs():
        if os.path.isdir(d):
            paths += list(walk_fonts(d))
    for p in paths:
        low = os.path.basename(p).lower()
        for key, label, kind in R.KNOWN:
            if key in low and label not in seen:
                seen.add(label)
                out.append(Font(p, pick_index(p), label, kind))
                break
    own = []
    for d in extra_dirs:
        d = Path(d).expanduser()
        if not d.is_dir():
            raise hk.UserError(f"找不到字体文件夹：{d}")
        own += sorted(walk_fonts(str(d)))
    for f in extra_files:
        f = Path(f).expanduser()
        if not f.is_file():
            raise hk.UserError(f"找不到字体文件：{f}")
        own.append(str(f))
    for p in own:
        label = Path(p).stem[:16]
        if label in seen:
            continue
        seen.add(label)
        f = Font(p, pick_index(p), label, "自己装的")
        try:
            f.covers("a")
        except Exception:  # noqa: BLE001
            continue
        out.append(f)
    out.sort(key=lambda f: R.ORDER.index(f.kind))
    return out


def ui_font(px):
    from PIL import ImageFont
    for p in UI_FONTS:
        if os.path.exists(p):
            return ImageFont.truetype(p, int(px))
    return ImageFont.load_default()


# ---------- 名字 ----------
def clean_name(name):
    n = re.sub(r"\s+", "", name or "")
    if not n:
        raise hk.UserError("先告诉我名字：--name 张三")
    if is_cjk(n):
        n = n.replace(".", "·").replace("•", "·")
        if len(n) > 12:
            raise hk.UserError("名字太长了，签名一般 2～4 个字")
        return n
    n = " ".join((name or "").split())
    if len(n) > 30:
        raise hk.UserError("英文名太长了，可以只签名字和姓")
    return n


def surname_len(n):
    return 2 if n[:2] in COMPOUND and len(n) > 2 else 1


def pinyin_name(n):
    """张三 → Zhang San（护照写法：ü 写成 yu）"""
    try:
        from pypinyin import lazy_pinyin
    except ImportError:
        return None
    if not is_cjk(n) or "·" in n:
        return None
    k = surname_len(n)
    sur, given = n[:k], n[k:]
    sp = SURNAME_PY.get(sur) or "".join(lazy_pinyin(sur))
    gp = "".join(lazy_pinyin(given))
    fix = lambda s: re.sub(r"([ln])v", r"\1yu", s)
    return (fix(sp).capitalize() + " " + fix(gp).capitalize()).strip()


# ---------- 排版 ----------
def stroke_width(font, px):
    """估一下这个字体笔画多粗（像素），飞线照这个粗细画"""
    import numpy as np
    from PIL import Image, ImageDraw
    im = Image.new("L", (int(px * 2), int(px * 1.6)), 0)
    ImageDraw.Draw(im).text((px * 0.2, px * 1.2), "永" if font.covers("永") else "Ml", font=font.pil(px), fill=255, anchor="ls")
    a = np.array(im) > 128
    if a.sum() < 10:
        return px * 0.05
    er = a.copy()
    er[1:, :] &= a[:-1, :]
    er[:-1, :] &= a[1:, :]
    er[:, 1:] &= a[:, :-1]
    er[:, :-1] &= a[:, 1:]
    edge = (a & ~er).sum()
    return max(px * 0.02, min(px * 0.09, 2.0 * a.sum() / max(edge, 1)))


def layout(text, font, st):
    """每个字放哪：[(字, x, 基线 y, 字号)]，单位是像素（基准字高 H）"""
    cjk = is_cjk(text)
    units = list(text) if cjk else [text]
    if st.get("initial") and not cjk:
        parts = text.split()
        units = [parts[0][0] + ". " + " ".join(parts[1:])] if len(parts) > 1 else [text]
    n = len(units)
    sz = []
    k = surname_len(text) if cjk else 1
    for i in range(n):
        s = st["s"]
        if len(s) == 1:
            v = s[0]
        elif i < k:
            v = s[0]
        elif i == n - 1:
            v = s[-1]
        else:
            v = s[1] if len(s) > 1 else s[0]
        sz.append(H * v)
    out, x, y = [], 0.0, 0.0
    if st.get("vertical"):
        for u, px in zip(units, sz):
            adv = font.advance(u) * px / font.upem()
            out.append((u, -adv / 2, y + px * 0.88, px))
            y += px * (1 + st["gap"])
        return out
    for i, (u, px) in enumerate(zip(units, sz)):
        adv = sum(font.advance(c) for c in u) * px / font.upem() if not cjk else font.advance(u) * px / font.upem()
        out.append((u, x, y, px))
        x += adv + st["gap"] * H
        y -= st["rise"] * H
    return out


def bezier(pts, n=160):
    (x0, y0), (x1, y1), (x2, y2), (x3, y3) = pts
    out = []
    for i in range(n + 1):
        t = i / n
        a, b, c, d = (1 - t) ** 3, 3 * t * (1 - t) ** 2, 3 * t * t * (1 - t), t ** 3
        out.append((a * x0 + b * x1 + c * x2 + d * x3, a * y0 + b * y1 + c * y2 + d * y3))
    return out


def catmull(pts, n=40):
    out = []
    p = [pts[0]] + pts + [pts[-1]]
    for i in range(1, len(p) - 2):
        p0, p1, p2, p3 = p[i - 1], p[i], p[i + 1], p[i + 2]
        for j in range(n):
            t = j / n
            t2, t3 = t * t, t * t * t
            out.append(tuple(0.5 * (2 * p1[k] + (-p0[k] + p2[k]) * t + (2 * p0[k] - 5 * p1[k] + 4 * p2[k] - p3[k]) * t2
                                    + (-p0[k] + 3 * p1[k] - 3 * p2[k] + p3[k]) * t3) for k in range(2)))
    out.append(pts[-1])
    return out


def swoosh_path(kind, items, font):
    """收笔飞线：返回 [(x, y, 半宽)]"""
    if not kind:
        return []
    x0 = min(x for _, x, _, _ in items)
    u, xl, yl, pl = items[-1]
    adv = sum(font.advance(c) for c in u) * pl / font.upem()
    xe, base = xl + adv, yl
    w = xe - x0
    if kind == "under":
        pts = bezier([(xe - 0.15 * pl, base - 0.05 * pl), (xe + 0.35 * pl, base + 0.30 * pl),
                      (x0 + 0.45 * w, base + 0.42 * H), (x0 - 0.20 * H, base + 0.16 * H)])
    else:
        pts = catmull([(xe - 0.1 * pl, base - 0.1 * pl), (xe + 0.25 * pl, base - 0.45 * pl), (xe + 0.05 * pl, base - 0.7 * pl),
                       (xe - 0.12 * pl, base - 0.3 * pl), (xe + 0.15 * pl, base + 0.22 * H),
                       (x0 + 0.5 * w, base + 0.34 * H), (x0 - 0.15 * H, base + 0.12 * H)])
    sw = stroke_width(font, H)
    n = len(pts)
    out = []
    for i, (x, y) in enumerate(pts):
        t = i / max(n - 1, 1)
        r = sw * 0.5 * (0.35 + 0.65 * math.sin(math.pi * min(1.0, t * 1.15)) ** 0.6) * (1 - 0.85 * t ** 2)
        out.append((x, y, max(r, sw * 0.06)))
    return out


class Sig:
    """一款签名：字体 + 签法 + 文字"""
    def __init__(self, text, font, st):
        self.text, self.font, self.st = text, font, st
        self.items = layout(text, font, st)
        self.sw = swoosh_path(st.get("swoosh"), self.items, font) if not st.get("vertical") else []

    def label(self):
        return f"{self.font.label}·{self.st['name']}"

    def render(self, scale=1.0, ink=(20, 20, 22)):
        """透明底的图（RGBA）"""
        from PIL import Image, ImageDraw
        k = scale
        xs = [x for _, x, _, _ in self.items]
        ys = [y for _, _, y, _ in self.items]
        mx = max(p for *_, p in self.items)
        pad = H * 1.2
        sh = self.st.get("shear", 0)
        x_min = min(xs) - pad - sh * H * 2
        y_min = min(ys) - mx * 1.3 - pad * 0.3
        widths = [sum(self.font.advance(c) for c in u) * p / self.font.upem() for u, _, _, p in self.items]
        x_max = max(x + w for (_, x, _, _), w in zip(self.items, widths)) + pad + sh * H
        y_max = max(ys) + mx * 0.6 + pad * 0.6
        if self.sw:
            x_min = min(x_min, min(x - r for x, _, r in self.sw) - 20)
            x_max = max(x_max, max(x + r for x, _, r in self.sw) + 20)
            y_max = max(y_max, max(y + r for _, y, r in self.sw) + 20)
        W, Hh = int((x_max - x_min) * k), int((y_max - y_min) * k)
        im = Image.new("L", (W, Hh), 0)
        d = ImageDraw.Draw(im)
        for u, x, y, p in self.items:
            d.text(((x - x_min) * k, (y - y_min) * k), u, font=self.font.pil(p * k), fill=255, anchor="ls")
        prev = None
        for x, y, r in self.sw:
            cx, cy, rr = (x - x_min) * k, (y - y_min) * k, r * k
            if prev:   # 两个点之间补几个，线不断
                px_, py_, pr = prev
                steps = int(math.hypot(cx - px_, cy - py_) / max(rr * 0.4, 0.8))
                for j in range(1, steps):
                    t = j / steps
                    ix, iy, ir = px_ + (cx - px_) * t, py_ + (cy - py_) * t, pr + (rr - pr) * t
                    d.ellipse([ix - ir, iy - ir, ix + ir, iy + ir], fill=255)
            d.ellipse([cx - rr, cy - rr, cx + rr, cy + rr], fill=255)
            prev = (cx, cy, rr)
        y0 = (max(ys) - y_min) * k
        if sh:
            im = im.transform(im.size, Image.AFFINE, (1, sh, -sh * y0, 0, 1, 0), resample=Image.BICUBIC)
        self.geom = (x_min, y_min, k, sh, y0)
        box = im.getbbox()
        if not box:
            raise hk.UserError(f"{self.font.label} 画不出「{self.text}」")
        m = int(H * 0.08 * k)
        box = (max(0, box[0] - m), max(0, box[1] - m), min(W, box[2] + m), min(Hh, box[3] + m))
        self.crop = box
        a = im.crop(box)
        out = Image.new("RGBA", a.size, ink + (0,))
        out.putalpha(a)
        return out

    def svg(self, ink="#141416"):
        """矢量版：字形轮廓 + 飞线，和 PNG 同一套位置"""
        from fontTools.pens.svgPathPen import SVGPathPen
        if not hasattr(self, "crop"):
            self.render()
        x_min, y_min, k, sh, y0 = self.geom
        gs = self.font.tt.getGlyphSet()
        cm = self.font.tt.getBestCmap() or {}
        up = self.font.upem()
        parts = []
        for u, x, y, p in self.items:
            cx = (x - x_min)
            for c in u:
                gn = cm.get(ord(c))
                if gn is None:
                    continue
                pen = SVGPathPen(gs)
                gs[gn].draw(pen)
                s = p / up
                parts.append(f'<path transform="translate({cx:.2f},{(y - y_min):.2f}) scale({s:.5f},{-s:.5f})" d="{pen.getCommands()}"/>')
                cx += self.font.advance(c) * s
        segs = []
        for (xa, ya, ra), (xb, yb, rb) in zip(self.sw, self.sw[1:]):
            segs.append(f'<line x1="{xa - x_min:.1f}" y1="{ya - y_min:.1f}" x2="{xb - x_min:.1f}" y2="{yb - y_min:.1f}" '
                        f'stroke-width="{ra + rb:.2f}"/>')
        b = self.crop
        vb = f"{b[0] / k:.1f} {b[1] / k:.1f} {(b[2] - b[0]) / k:.1f} {(b[3] - b[1]) / k:.1f}"
        g = f'matrix(1 0 {-sh:.4f} 1 {sh * y0 / k:.2f} 0)'
        return (f'<svg xmlns="{SVG_NS}" viewBox="{vb}" width="{(b[2] - b[0]) / k:.0f}" '
                f'height="{(b[3] - b[1]) / k:.0f}">\n<g transform="{g}" fill="{ink}">\n' + "\n".join(parts) +
                f'\n<g stroke="{ink}" stroke-linecap="round" fill="none">' + "".join(segs) + "</g>\n</g>\n</svg>\n")


# ---------- 方案 ----------
def options(name, fonts, en=None, only_font=None, only_style=None, cn_max=30, en_max=9):
    """列出所有方案：[(编号, Sig)]，同样的字体和参数每次编号一样"""
    out = []
    cjk = is_cjk(name)
    if cjk:
        usable = [f for f in fonts if f.kind != "英文" and not (only_font and only_font not in f.label)
                  and f.covers(name)]
        styles = [st for st in R.STYLES if not (only_style and only_style not in st["name"])
                  and not (st.get("vertical") and len(name) > 4)]
        if only_font or only_style or not usable:
            for f in usable:
                for st in styles:
                    if len(out) < cn_max:
                        out.append(Sig(name, f, st))
        else:
            # 每个字体都要露面：按字体个数分名额，签法轮着取，免得前几个字体占满
            k = max(2, min(len(styles), cn_max // len(usable)))
            prio = [st for st in styles if st["name"] != "端正" and not st.get("vertical")]
            rest = [st for st in styles if st not in prio]
            for i, f in enumerate(usable):
                if len(out) >= cn_max:
                    break
                if k >= len(styles):
                    pick = styles
                else:
                    rot = prio[i % len(prio):] + prio[:i % len(prio)] if prio else []
                    pick = (rot + rest)[:k]
                    pick = [st for st in styles if st in pick]   # 按原顺序排
                for st in pick:
                    if len(out) < cn_max:
                        out.append(Sig(name, f, st))
    en = en if en is not None else (pinyin_name(name) if cjk else name)
    if en:
        n0 = len(out)
        for f in fonts:
            if (f.kind not in ("英文", "自己装的")) or (only_font and only_font not in f.label) or not f.covers(en):
                continue
            for st in R.EN_STYLES:
                if only_style and only_style not in st["name"]:
                    continue
                if len(out) - n0 < (en_max if cjk else 30):
                    out.append(Sig(en, f, st))
    return list(enumerate(out, 1))


def fit(im, w, h):
    from PIL import Image
    r = min(w / im.width, h / im.height, 1.0)
    return im.resize((max(1, int(im.width * r)), max(1, int(im.height * r))), Image.LANCZOS)


def contact_sheet(opts, title, out):
    from PIL import Image, ImageDraw
    cols = 3
    cw, ch, lab = 520, 230, 46
    rows = math.ceil(len(opts) / cols)
    W, Hh = cols * cw + 40, rows * (ch + lab) + 110
    sheet = Image.new("RGB", (W, Hh), (252, 251, 247))
    d = ImageDraw.Draw(sheet)
    d.text((24, 30), title, font=ui_font(34), fill=(40, 40, 40))
    for i, (no, sg) in enumerate(opts):
        r, c = divmod(i, cols)
        x0, y0 = 20 + c * cw, 100 + r * (ch + lab)
        d.rectangle([x0 + 6, y0, x0 + cw - 6, y0 + ch + lab - 8], outline=(225, 222, 214), width=2)
        im = fit(sg.render(scale=0.6), cw - 40, ch - 20)
        sheet.paste(im, (x0 + (cw - im.width) // 2, y0 + (ch - im.height) // 2 + 4), im)
        d.text((x0 + 18, y0 + ch + 4), f"{no}  {sg.label()}", font=ui_font(24), fill=(120, 90, 60))
    sheet.save(out, quality=92)
    return out


def practice_pdf(sg, name, out):
    """练字帖：每行第一格黑字示范，后面淡字照着描，最后留空自己写"""
    from PIL import Image, ImageDraw
    dpi = 200
    W, Hh = int(210 / 25.4 * dpi), int(297 / 25.4 * dpi)
    page = Image.new("RGB", (W, Hh), "white")
    d = ImageDraw.Draw(page)
    mg = int(12 / 25.4 * dpi)
    d.text((mg, mg), f"{name} 签名练习", font=ui_font(54), fill=(40, 40, 40))
    d.text((mg, mg + 76), "第一格看着写，灰字照着描（越往后越淡），空格自己写；一行写完对比一下第一格。真签名大约 3～5 厘米宽。",
           font=ui_font(24), fill=(120, 120, 120))
    top = mg + 140
    rows = R.PRACTICE_ROWS
    rh = (Hh - top - mg) // rows
    cols = 5
    cw = (W - 2 * mg) // cols
    base = sg.render(scale=1.0)
    for r in range(rows):
        y = top + r * rh
        size = 1.0 if r < 4 else 0.72   # 后半页练小一点的
        for c in range(cols):
            x = mg + c * cw
            d.rectangle([x, y, x + cw, y + rh], outline=(215, 215, 215), width=2)
            d.line([x + 10, y + int(rh * 0.68), x + cw - 10, y + int(rh * 0.68)], fill=(232, 226, 226), width=2)
            if c >= 4 or (c == 3 and r % 2 == 1):
                continue
            im = fit(base, int((cw - 24) * size), int((rh - 20) * size))
            alpha = {0: 255, 1: 90, 2: 60, 3: 38}[c]
            a = im.getchannel("A").point(lambda v, al=alpha: v * al // 255)
            ink = (20, 20, 22) if c == 0 else (150, 150, 150)
            tile = Image.new("RGBA", im.size, ink + (0,))
            tile.putalpha(a)
            page.paste(tile, (x + (cw - im.width) // 2, y + (rh - im.height) // 2), tile)
    page.save(out, "PDF", resolution=dpi)
    return out


# ---------- 命令 ----------
def load_fonts(a):
    fonts = find_fonts(a.font_dir or [], a.font or [])
    if not fonts:
        raise hk.UserError("电脑上没找到能用的书法、手写字体。可以下载授权清楚的免费字体放进一个文件夹，用 --font-dir 文件夹 指定")
    return fonts


def out_dir(a, name):
    d = Path(a.out).expanduser() if a.out else Path.cwd() / f"签名-{re.sub(r'[^0-9A-Za-z一-鿿]+', '', name)[:12]}"
    d.mkdir(parents=True, exist_ok=True)
    return d


def cmd_make(a):
    name = clean_name(a.name)
    fonts = load_fonts(a)
    opts = options(name, fonts, a.en, a.only_font, a.style)
    if not opts:
        raise hk.UserError("没有能写出这个名字的字体：可能有生僻字。用 --font-dir 加一个字多的字体，或者 fonts 看看有哪些")
    d = out_dir(a, name)
    sheet = contact_sheet(opts, f"{name} 的签名方案（共 {len(opts)} 款，按编号挑）", hk.new_path(d / "签名方案.jpg"))
    miss = [f.label for f in fonts if f.kind != "英文" and is_cjk(name) and not f.covers(name)]
    print(f"✔ {len(opts)} 款签名方案：{sheet}")
    for no, sg in opts:
        print(f"  {no:>2}. {sg.label()}（{sg.text}）")
    if miss:
        print(f"这些字体缺「{name}」里的字，没用上：{'、'.join(miss)}")
    print(f"\n挑中了运行：pick --name {name} --no 编号" + (f" --en \"{a.en}\"" if a.en else ""))
    return 0


def cmd_pick(a):
    name = clean_name(a.name)
    fonts = load_fonts(a)
    opts = dict(options(name, fonts, a.en, a.only_font, a.style))
    if a.no not in opts:
        raise hk.UserError(f"没有编号 {a.no}，这次一共 {len(opts)} 款（参数要和 make 时一样）")
    sg = opts[a.no]
    d = out_dir(a, name)
    stem = f"签名{a.no}"
    big = None
    files = []
    for ink_name in (a.ink or ["黑", "蓝黑"]):
        if ink_name not in R.INK:
            raise hk.UserError(f"墨色只有：{'、'.join(R.INK)}")
        im = sg.render(scale=2.4, ink=R.INK[ink_name])
        big = big or im
        f = hk.new_path(d / f"{stem}-{ink_name}.png")
        im.save(f)
        files.append(f)
    f = hk.new_path(d / f"{stem}-小图.png")
    fit(big, 600, 240).save(f)
    files.append(f)
    svg = hk.new_path(d / f"{stem}.svg")
    svg.write_text(sg.svg(), encoding="utf-8")
    files.append(svg)
    files.append(practice_pdf(sg, sg.text, hk.new_path(d / f"{stem}-练字帖.pdf")))
    print(f"✔ {sg.label()}（{sg.text}）")
    for f in files:
        print(f"  {f}")
    print("透明底 PNG 直接插进 Word、PPT（环绕方式选「浮于文字上方」）；SVG 是矢量的，放大不糊，可以给印刷；"
          "小图用在邮件落款；练字帖打印出来照着练。")
    print("提醒：签名图片别发给不认识的人；正式合同的电子签名要用正规电子签平台。")
    return 0


def cmd_fonts(a):
    fonts = load_fonts(a)
    name = clean_name(a.name) if a.name else None
    last = None
    for f in fonts:
        if f.kind != last:
            last = f.kind
            print(f"\n## {f.kind}")
        cov = ""
        if name:
            cov = "  能写" if f.covers(name if f.kind != "英文" or not is_cjk(name) else (pinyin_name(name) or "")) else "  缺字"
        print(f"- {f.label}{cov}  {f.path}")
    print(f"\n共 {len(fonts)} 个。想要更多样子：下载授权清楚的免费字体放进一个文件夹，加 --font-dir 文件夹。")
    return 0


def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    for m in ("PIL", "fontTools", "pypinyin"):
        try:
            __import__(m)
            print(f"  {m} 可以用")
        except ImportError:
            print(f"  ✘ 缺 {m}，运行环境没装好")
    fonts = find_fonts()
    kinds = {}
    for f in fonts:
        kinds.setdefault(f.kind, []).append(f.label)
    for k in R.ORDER:
        if k in kinds:
            print(f"  {k}：{'、'.join(kinds[k])}")
    cn = [f for f in fonts if f.kind != "英文"]
    if not cn:
        print("没找到中文书法、手写字体：Mac 可以在「字体册」里下载「行楷」「手札体」「翩翩体」；"
              "Windows 装了 Office 一般会有华文行楷、方正舒体。也可以用 --font-dir 指定自己下载的字体。")
    print("本技能不联网、不用 Key。")
    print("结论：可以用。" if fonts else "结论：先装字体。")
    return 0


def add_common(c):
    c.add_argument("--name", required=True, help="名字，中文或英文")
    c.add_argument("--en", help="英文签名写什么（中文名默认用拼音，比如 Zhang San）")
    c.add_argument("--only-font", help="只用某个字体，比如 行楷")
    c.add_argument("--style", help="只要某种签法：端正、斜签、大姓、叠字、飞线、回勾、竖签、首字母")
    c.add_argument("--font-dir", action="append", help="自己下载的字体放在哪个文件夹（可以写几次）")
    c.add_argument("--font", action="append", help="单个字体文件")
    c.add_argument("--out", help="存到哪个文件夹")


def main(argv=None):
    p = argparse.ArgumentParser(prog="sig.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("make", help="出所有签名方案的一览图")
    add_common(c)
    c = s.add_parser("pick", help="挑中一款，出 PNG、SVG、小图和练字帖")
    add_common(c)
    c.add_argument("--no", type=int, required=True, help="方案编号")
    c.add_argument("--ink", action="append", help="墨色：黑、蓝黑、深灰（默认黑和蓝黑）")
    c = s.add_parser("fonts", help="电脑上有哪些能签名的字体")
    c.add_argument("--name")
    c.add_argument("--font-dir", action="append")
    c.add_argument("--font", action="append")
    return hk.run(p, {"make": cmd_make, "pick": cmd_pick, "fonts": cmd_fonts}, argv)


if __name__ == "__main__":
    sys.exit(main())
