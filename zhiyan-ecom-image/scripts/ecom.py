"""电商主图·白底图：商品照片抠掉背景，出淘宝、拼多多、京东、抖店要的白底图和带卖点的主图（1:1、3:4）；
检查尺寸、大小、背景是不是纯白、商品占比、清不清楚，查卖点文字里的极限词和功效用语。"""
from __future__ import annotations

import argparse
import glob
import os
import re
from pathlib import Path

import hk_route as hk
import ecom_rules as R


# ---------- 字体 ----------
def find_font(key, file=None):
    from PIL import ImageFont
    if file:
        p = Path(file).expanduser()
        if not p.exists():
            raise hk.UserError(f"找不到字体文件：{file}")
        return str(p), 0, p.stem
    key = R.FONT_ALIAS.get(key, key)
    if key not in R.FONTS:
        raise hk.UserError(f"不认识字体「{key}」，写 {'、'.join(R.FONT_CN.values())}")
    win = os.environ.get("WINDIR", "C:" + "\\Windows")
    for k in [key] + [x for x in R.FONTS if x != key]:
        for pat, want in R.FONTS[k]:
            pat = win + pat if pat.startswith("\\") else pat
            for f in sorted(glob.glob(pat)):
                idx = 0
                if f.lower().endswith(".ttc") and want:
                    for i in range(40):
                        try:
                            fam, sty = ImageFont.truetype(f, 20, index=i).getname()
                        except Exception:  # noqa: BLE001
                            break
                        if want in f"{fam} {sty}":
                            idx = i
                            break
                return f, idx, R.FONT_CN[k]
    raise hk.UserError("电脑上没找到中文字体，用 --font-file 指定一个 .ttf / .ttc / .otf 文件")


_FC = {}


def font(spec, size):
    from PIL import ImageFont
    k = (spec[0], spec[1], size)
    if k not in _FC:
        _FC[k] = ImageFont.truetype(spec[0], size, index=spec[1])
    return _FC[k]


# ---------- 读图 ----------
def load(p):
    from PIL import Image, ImageOps
    p = Path(p)
    if p.suffix.lower() == ".heic":
        raise hk.UserError(f"{p.name} 是 HEIC：先在相册里导出成 JPG")
    try:
        im = Image.open(p)
        im = ImageOps.exif_transpose(im)
        im.load()
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"打不开图片 {p.name}：{e}")
    return im.convert("RGBA")


def inputs(p):
    f = Path(p).expanduser()
    if f.is_dir():
        fs = sorted(x for x in f.iterdir() if x.suffix.lower() in R.IMAGE and not x.name.startswith(".")
                    and not x.name.startswith(("一览", "抠图")))
        if not fs:
            raise hk.UserError(f"{f} 里没有图片（能读 {'、'.join(k[1:] for k in R.IMAGE)}）")
        return fs
    if not f.is_file():
        raise hk.UserError(f"找不到：{p}")
    return [f]


def has_alpha(im):
    h = im.getchannel("A").histogram()
    return sum(h[:250]) > 0.03 * im.width * im.height


def kbs(p):
    return Path(p).stat().st_size / 1024


# ---------- 抠图 ----------
def border_key(rgb):
    W, H = rgb.size
    edge = [rgb.getpixel((x, y)) for x in range(0, W, max(1, W // 80)) for y in (0, H - 1)]
    edge += [rgb.getpixel((x, y)) for y in range(0, H, max(1, H // 80)) for x in (0, W - 1)]
    key = tuple(sorted(c[i] for c in edge)[len(edge) // 2] for i in range(3))
    return key, edge


def plain_cut(rgb, tol=26):
    """纯色背景：从四边往里找跟边上颜色接近的一片。抠不了返回 None"""
    import numpy as np
    import cv2
    key, edge = border_key(rgb)
    near = sum(max(abs(c[i] - key[i]) for i in range(3)) <= tol for c in edge) / len(edge)
    if near < 0.85:
        return None
    a = np.asarray(rgb).astype(np.int16)
    like = (np.abs(a - np.array(key)).max(axis=2) <= tol).astype(np.uint8)
    H, W = like.shape
    pad = np.ones((H + 2, W + 2), np.uint8)
    pad[1:-1, 1:-1] = like
    ff = pad.copy()
    mask = np.zeros((H + 4, W + 4), np.uint8)
    cv2.floodFill(ff, mask, (0, 0), 2)
    bg = (ff[1:-1, 1:-1] == 2)
    share = bg.mean()
    if share < 0.08 or share > 0.97:
        return None
    return (~bg).astype(np.uint8) * 255


def grab_cut(rgb):
    """复杂一点的背景：边上当背景、中间当商品，按颜色分开（OpenCV GrabCut）"""
    import numpy as np
    import cv2
    a = np.asarray(rgb)[:, :, ::-1].copy()
    H, W = a.shape[:2]
    s = min(1.0, 640 / max(H, W))
    sm = cv2.resize(a, (max(1, int(W * s)), max(1, int(H * s))), interpolation=cv2.INTER_AREA) if s < 1 else a
    h, w = sm.shape[:2]
    m = np.full((h, w), cv2.GC_PR_FGD, np.uint8)
    b = max(3, int(min(h, w) * 0.025))
    m[:b, :] = m[-b:, :] = cv2.GC_BGD
    m[:, :b] = m[:, -b:] = cv2.GC_BGD
    key, _ = border_key(rgb)
    near = np.abs(sm[:, :, ::-1].astype(np.int16) - np.array(key)).max(axis=2) <= 12
    m[(m == cv2.GC_PR_FGD) & near] = cv2.GC_PR_BGD
    bgd, fgd = np.zeros((1, 65), np.float64), np.zeros((1, 65), np.float64)
    try:
        cv2.grabCut(sm, m, None, bgd, fgd, 6, cv2.GC_INIT_WITH_MASK)
    except cv2.error:
        return None
    fg = ((m == cv2.GC_FGD) | (m == cv2.GC_PR_FGD)).astype(np.uint8) * 255
    if s < 1:
        fg = cv2.resize(fg, (W, H), interpolation=cv2.INTER_LINEAR)
        fg = (fg > 127).astype(np.uint8) * 255
    return fg


def deshadow(rgb, fg):
    """去影子：和背景同色系、只是暗一些、又连着外面背景的一片当影子去掉。去掉太多（白色商品）就不去"""
    import numpy as np
    import cv2
    a = np.asarray(rgb).astype(np.float32)
    key, _ = border_key(rgb)
    k = np.array(key, np.float32)
    s = a.sum(2) + 1
    ks = k.sum() + 1
    chroma = np.abs(a / s[..., None] - k / ks).max(2)
    ratio = s / ks
    lim = np.where(ratio < 0.3, 0.045, 0.035)
    sh = ((fg > 127) & (chroma < lim) & (ratio > 0.12) & (ratio < 0.97)).astype(np.uint8)
    area = (fg > 127).sum()
    if sh.sum() < area * 0.01:
        return fg, "无"
    H, W = fg.shape
    k3 = max(3, int(min(H, W) / 250) | 1)
    sh = cv2.morphologyEx(sh, cv2.MORPH_OPEN, np.ones((k3, k3), np.uint8))
    bg = (fg <= 127)
    n, lab = cv2.connectedComponents((sh.astype(bool) | bg).astype(np.uint8), connectivity=8)
    touch = np.unique(lab[bg])
    gone_px = sh.astype(bool) & np.isin(lab, touch[touch > 0])
    out = ((fg > 127) & ~gone_px).astype(np.uint8) * 255
    gone = gone_px.sum() / max(1, area)
    if gone > 0.4:
        return fg, "留着"
    return out, "去了" if gone > 0.02 else "无"


def clean_mask(fg):
    """去掉零碎的小块、补上商品中间的小洞，边缘稍微柔一点"""
    import numpy as np
    import cv2
    H, W = fg.shape
    k = max(3, int(min(H, W) / 300) | 1)
    fg = cv2.morphologyEx(fg, cv2.MORPH_OPEN, np.ones((k, k), np.uint8))
    fg = cv2.morphologyEx(fg, cv2.MORPH_CLOSE, np.ones((k, k), np.uint8))
    n, lab, st, _ = cv2.connectedComponentsWithStats(fg, 8)
    if n <= 1:
        return None
    big = st[1:, cv2.CC_STAT_AREA].max()
    keep = np.zeros_like(fg)
    for i in range(1, n):
        if st[i, cv2.CC_STAT_AREA] >= big * 0.08:
            keep[lab == i] = 255
    # 补小洞（大洞留着，比如杯子把手中间）
    inv = cv2.bitwise_not(keep)
    n2, lab2, st2, _ = cv2.connectedComponentsWithStats(inv, 4)
    for i in range(1, n2):
        x, y, w, h, area = st2[i]
        if x > 0 and y > 0 and x + w < W and y + h < H and area < H * W * 0.002:
            keep[lab2 == i] = 255
    keep = cv2.GaussianBlur(keep, (0, 0), max(0.6, min(H, W) / 900))
    return keep


def cutout(im, how="自动"):
    """返回 (RGBA 商品图，说明)。how：自动、纯色、不抠"""
    from PIL import Image
    import numpy as np
    if how == "不抠":
        return im, "没抠（原图直接用）"
    if has_alpha(im):
        return im, "原图已经是透明底"
    rgb = im.convert("RGB")
    fg, note = plain_cut(rgb), "纯色背景"
    if fg is None:
        if how == "纯色":
            raise hk.UserError("背景不是纯色，抠不了：换「自动」，或者先用 AI 抠图")
        fg, note = grab_cut(rgb), "背景不是纯色，按颜色估着抠的，边缘要看一眼"
    if fg is None:
        raise hk.UserError("没抠出商品：换一张背景干净点的照片，或者用 --cut 不抠")
    fg, ds = deshadow(rgb, fg)
    if ds == "去了":
        note += "，去掉了影子（边上可能还有一点）"
    elif ds == "留着":
        note += "，商品是浅色的、影子没敢去，看一眼底下有没有带着影子"
    fg = clean_mask(fg)
    share = (fg > 127).mean() if fg is not None else 0
    if fg is None or share < 0.02 or share > 0.97:
        raise hk.UserError("没抠出商品（商品太小，或者和背景颜色太像）：换一张背景干净点的照片，或者用 --cut 不抠")
    out = rgb.convert("RGBA")
    out.putalpha(Image.fromarray(fg))
    return out, note


def bbox(im, thr=24):
    return im.getchannel("A").point(lambda v: 255 if v > thr else 0).getbbox() or (0, 0, im.width, im.height)


def sharp(im):
    """清晰度：商品范围里的拉普拉斯方差，统一缩到长边 800 再算"""
    import numpy as np
    import cv2
    g = np.asarray(im.convert("L")).astype(np.float32)
    s = 800 / max(g.shape)
    g = cv2.resize(g, (max(1, int(g.shape[1] * s)), max(1, int(g.shape[0] * s))), interpolation=cv2.INTER_AREA)
    a = np.asarray(im.getchannel("A")) if im.mode == "RGBA" else None
    v = cv2.Laplacian(g, cv2.CV_32F)
    if a is not None:
        a = cv2.resize(a, (g.shape[1], g.shape[0])) > 200
        a = cv2.erode(a.astype(np.uint8), np.ones((5, 5), np.uint8)) > 0
        if a.sum() > 500:
            return float(v[a].var())
    return float(v.var())


# ---------- 颜色 ----------
def mix(c, w=(255, 255, 255), t=0.5):
    return tuple(int(c[i] * t + w[i] * (1 - t)) for i in range(3))


def accent_of(prod):
    """从商品上挑一个主色当强调色；商品是黑白灰的返回 None"""
    import colorsys
    sm = prod.copy()
    sm.thumbnail((80, 80))
    import numpy as np
    arr = np.asarray(sm).reshape(-1, 4)
    px = [tuple(int(v) for v in p[:3]) for p in arr if p[3] > 200]
    sat = []
    for r, g, b in px:
        h, s, v = colorsys.rgb_to_hsv(r / 255, g / 255, b / 255)
        if s > 0.35 and v > 0.3:
            sat.append((h, s, v))
    if len(sat) < max(20, len(px) * 0.08):
        return None
    hs = sorted(x[0] for x in sat)
    h = hs[len(hs) // 2]
    r, g, b = colorsys.hsv_to_rgb(h, 0.78, 0.82)
    return int(r * 255), int(g * 255), int(b * 255)


def parse_color(s, prod):
    if not s or s == "自动":
        return accent_of(prod) or R.ACCENTS["红"]
    if s in R.ACCENTS:
        return R.ACCENTS[s]
    m = re.fullmatch(r"#?([0-9a-fA-F]{6})", s.strip())
    if not m:
        raise hk.UserError(f"不认识颜色「{s}」，写 自动、{'、'.join(R.ACCENTS)}，或 #e2231a 这样的色号")
    return tuple(int(m[1][i:i + 2], 16) for i in (0, 2, 4))


# ---------- 摆放 ----------
def place(canvas, prod, box, shadow=False):
    """商品按比例放进 box（左、上、右、下），居中；返回放进去的大小"""
    from PIL import Image, ImageDraw, ImageFilter
    sub = prod.crop(bbox(prod))
    x0, y0, x1, y1 = [int(v) for v in box]
    s = min((x1 - x0) / sub.width, (y1 - y0) / sub.height)
    w, h = max(1, round(sub.width * s)), max(1, round(sub.height * s))
    sub = sub.resize((w, h), Image.LANCZOS)
    x = x0 + (x1 - x0 - w) // 2
    y = y0 + (y1 - y0 - h) // 2
    if shadow:
        sh = Image.new("RGBA", canvas.size, (0, 0, 0, 0))
        d = ImageDraw.Draw(sh)
        ew, eh = w * 0.42, max(6, h * 0.035)
        cx, cy = x + w / 2, y + h - eh * 0.4
        d.ellipse([cx - ew, cy - eh, cx + ew, cy + eh], fill=(0, 0, 0, 70))
        canvas.alpha_composite(sh.filter(ImageFilter.GaussianBlur(max(4, w / 40))))
    canvas.alpha_composite(sub, (x, y))
    return w, h, s


def white_image(prod, size, fill):
    from PIL import Image
    W, H = size
    c = Image.new("RGBA", size, (255, 255, 255, 255))
    mw, mh = W * (1 - fill) / 2, H * (1 - fill) / 2
    w, h, s = place(c, prod, (mw, mh, W - mw, H - mh))
    return c.convert("RGB"), s


def gradient(size, top, bottom):
    from PIL import Image
    W, H = size
    col = Image.new("RGB", (1, H))
    for y in range(H):
        t = y / max(1, H - 1)
        col.putpixel((0, y), tuple(int(top[i] * (1 - t) + bottom[i] * t) for i in range(3)))
    return col.resize(size).convert("RGBA")


def fit_font(d, spec, text, start, max_w, min_size):
    size = start
    while size > min_size and d.textbbox((0, 0), text, font=font(spec, size))[2] > max_w:
        size -= 2
    return size


def draw_title(d, spec, title, W, y, color, max_w, stroke=None):
    """标题：放不下就缩字，再放不下拆两行。返回占的高度"""
    start = int(W * 0.085)
    size = fit_font(d, spec, title, start, max_w, int(W * 0.055))
    lines = [title]
    if d.textbbox((0, 0), title, font=font(spec, size))[2] > max_w and len(title) > 6:
        cut = len(title) // 2
        sp = [i for i, ch in enumerate(title) if ch in " ，,·|｜"]
        if sp:
            cut = min(sp, key=lambda i: abs(i - len(title) / 2)) + 1
        lines = [title[:cut].strip(" ，,|｜"), title[cut:].strip(" ，,|｜")]
        size = min(fit_font(d, spec, ln, start, max_w, int(W * 0.045)) for ln in lines)
    f = font(spec, size)
    yy = y
    for ln in lines:
        bb = d.textbbox((0, 0), ln, font=f)
        x = (W - (bb[2] - bb[0])) // 2 - bb[0]
        kw = {"stroke_width": max(2, size // 18), "stroke_fill": stroke} if stroke else {}
        d.text((x, yy - bb[1]), ln, font=f, fill=color, **kw)
        yy += int(size * 1.22)
    return yy - y


def pill(d, spec, text, x, y, size, fill, fg, max_w, align="left"):
    size = fit_font(d, spec, text, size, max_w - size, max(16, int(size * 0.62)))
    f = font(spec, size)
    bb = d.textbbox((0, 0), text, font=f)
    w, h = bb[2] - bb[0] + size, int(size * 1.6)
    if align == "center":
        x -= w // 2
    d.rounded_rectangle([x, y, x + w, y + h], radius=h // 2, fill=fill)
    d.text((x + size // 2 - bb[0], y + (h - (bb[3] - bb[1])) // 2 - bb[1]), text, font=f, fill=fg)
    return w, h


def price_badge(d, spec, price, cx, cy, r, fill, label="到手价"):
    d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=fill, outline=(255, 255, 255), width=max(3, r // 18))
    f1 = font(spec, max(14, int(r * 0.3)))
    bb = d.textbbox((0, 0), label, font=f1)
    d.text((cx - (bb[2] - bb[0]) / 2 - bb[0], cy - r * 0.52 - bb[1]), label, font=f1, fill=(255, 255, 255))
    t = "¥" + price
    size = fit_font(d, spec, t, int(r * 0.62), r * 1.6, int(r * 0.3))
    f2 = font(spec, size)
    bb = d.textbbox((0, 0), t, font=f2)
    d.text((cx - (bb[2] - bb[0]) / 2 - bb[0], cy - r * 0.12 - bb[1]), t, font=f2, fill=(255, 236, 120))


def main_image(prod, size, title, points, price, style, accent, spec):
    """带卖点的主图。1:1：标题在上，卖点在左，商品在右，价格在左下；3:4：标题在上，商品居中，卖点在下"""
    from PIL import Image, ImageDraw
    W, H = size
    tall = H > W * 1.1
    dark = mix(accent, (0, 0, 0), 0.62)
    if style == "白":
        c = Image.new("RGBA", size, (255, 255, 255, 255))
    elif style == "渐变":
        c = gradient(size, mix(accent, t=0.5), mix(accent, t=0.06))
    elif style == "色块":
        c = Image.new("RGBA", size, (255, 255, 255, 255))
    else:
        c = gradient(size, mix(accent, t=0.16), mix(accent, t=0.04))
    d = ImageDraw.Draw(c)
    band = style == "色块" and (points or price)
    band_y = int(H * (0.82 if tall else 0.8))
    if band:
        d.rectangle([0, band_y, W, H], fill=accent)
    top = int(H * 0.045)
    th = 0
    if title:
        color, stroke = (dark, None) if style != "渐变" else ((255, 255, 255), dark)
        th = draw_title(d, spec, title, W, top, color, W * 0.88, stroke)
    y0 = top + th + int(H * 0.03) if title else int(H * 0.07)
    bottom = band_y - int(H * 0.02) if band else int(H * 0.94)
    left_col = points and not tall and not band
    if tall and points and not band:
        bottom = int(H * 0.76)
    box = (W * (0.36 if left_col else 0.08), y0, W * 0.95 if left_col else W * 0.92, bottom)
    place(c, prod, box, shadow=True)
    d = ImageDraw.Draw(c)
    ps = points[:4]
    psz = int(W * (0.042 if not tall else 0.044))
    if band:
        f = font(spec, psz)
        text = "  |  ".join(ps)
        pw = W * (0.62 if price else 0.92)
        size_ = fit_font(d, spec, text, psz, pw, 16)
        f = font(spec, size_)
        bb = d.textbbox((0, 0), text, font=f)
        d.text((W * 0.05 - bb[0], band_y + (H - band_y - (bb[3] - bb[1])) / 2 - bb[1]), text, font=f, fill=(255, 255, 255))
        if price:
            t = "¥" + price
            sz = fit_font(d, spec, t, int((H - band_y) * 0.62), W * 0.28, 20)
            f2 = font(spec, sz)
            bb = d.textbbox((0, 0), t, font=f2)
            d.text((W * 0.95 - bb[2], band_y + (H - band_y - (bb[3] - bb[1])) / 2 - bb[1]), t, font=f2, fill=(255, 236, 120))
    elif left_col:
        y = y0 + int(H * 0.05)
        for p in ps:
            w, h = pill(d, spec, p, int(W * 0.05), y, psz, accent, (255, 255, 255), int(W * 0.31))
            y += int(h * 1.45)
        if price:
            r = int(W * 0.105)
            price_badge(d, spec, price, int(W * 0.05) + r, min(int(H * 0.95) - r, max(y + r + 10, int(H * 0.8))), r, accent)
    else:
        if ps:
            rows = [ps[:2], ps[2:4]] if len(ps) > 2 else [ps]
            y = int(H * 0.78)
            for row in rows:
                n = len(row)
                for i, p in enumerate(row):
                    cx = int(W * (i + 0.5) / n)
                    pill(d, spec, p, cx, y, psz, accent, (255, 255, 255), int(W * 0.9 / n), align="center")
                y += int(psz * 1.6 * 1.35)
        if price:
            r = int(W * (0.12 if tall else 0.11))
            cy = int(H * (0.66 if tall else 0.8)) if ps or tall else int(H * 0.8)
            price_badge(d, spec, price, int(W * 0.94) - r, min(cy, int(H * 0.95) - r), r, accent)
    return c.convert("RGB")


def save_jpg(im, path, kb):
    q = 92
    while True:
        im.save(path, quality=q, optimize=True)
        if kbs(path) <= kb or q <= 50:
            return kbs(path)
        q -= 6


def sheet(files, path, title=""):
    from PIL import Image, ImageDraw
    th = 260
    tiles = []
    for f in files:
        im = Image.open(f).convert("RGBA")
        bg = Image.new("RGBA", im.size, (230, 230, 230, 255))
        bg.alpha_composite(im)
        bg.thumbnail((th * 2, th))
        tiles.append((bg.convert("RGB"), Path(f).parent.name + "/" + Path(f).name if Path(f).parent != Path(path).parent else Path(f).name))
    gap = 16
    rows, row, x = [], [], 0
    for t in tiles:
        if row and x + t[0].width > 1400:
            rows.append(row)
            row, x = [], 0
        row.append(t)
        x += t[0].width + gap
    if row:
        rows.append(row)
    try:
        spec = find_font("hei")
        f = font(spec, 18)
    except hk.UserError:
        f = None
    Wd = max(sum(t[0].width + gap for t in r) for r in rows) + gap
    Hd = 50 + len(rows) * (th + 40)
    s = Image.new("RGB", (Wd, Hd), (250, 250, 250))
    d = ImageDraw.Draw(s)
    if f:
        d.text((gap, 14), title, font=font(spec, 22), fill=(40, 40, 40))
    y = 50
    for r in rows:
        x = gap
        for im, name in r:
            s.paste(im, (x, y))
            if f:
                d.text((x, y + im.height + 6), name[:30], font=f, fill=(90, 90, 90))
            x += im.width + gap
        y += th + 40
    s.save(path, quality=88)
    return path


# ---------- 文字检查 ----------
def word_hits(t):
    out = []
    spans = sorted((m.start(), m.end()) for pat in R.EXTREME for m in re.finditer(pat, t, re.I))
    merged = []
    for a, b in spans:
        if merged and a < merged[-1][1]:
            merged[-1][1] = max(merged[-1][1], b)
        else:
            merged.append([a, b])
    ext = list(dict.fromkeys(t[a:b] for a, b in merged))
    if ext:
        out.append(("✘", "极限词", ext, "广告法不许说最、第一、顶级、国家级、全网最低；换成具体数字，比如「续航 12 小时」"))
    for name, pat, why in (("功效用语", R.MEDICAL, "治病、减肥、美白、生发这类说法普通商品不能写，特殊化妆品、保健食品要有批文，只写批文上的功能"),
                           ("引导站外", R.DIVERT, "图上留微信、二维码、让人私下交易，平台会判违规"),
                           ("虚假促销", R.FAKE, "仅剩几件、错过等一年、万人好评这类没法证明的话会被判虚假宣传"),
                           ("仿冒", R.COPY, "大牌同款、原单、高仿会被判售假或侵权")):
        hit = list(dict.fromkeys(m[0] for m in pat.finditer(t)))
        if hit:
            out.append(("✘", name, hit, why))
    return out


def warn_words(title, points):
    t = " ".join([title or ""] + list(points))
    hits = word_hits(t)
    for m, name, hit, why in hits:
        print(f"{m} {name}：{'、'.join(hit[:6])}。{why}")
    if title and len(re.sub(r"\s", "", title)) > 14:
        print(f"⚠ 标题 {len(title)} 个字，手机上一眼看不完，主图标题 6–12 个字最好")
    for p in points:
        if len(re.sub(r"\s", "", p)) > 8:
            print(f"⚠ 卖点「{p}」偏长，每条 2–8 个字最好")
    return hits


def texts(s):
    if not s:
        return []
    f = Path(s).expanduser()
    if len(s) < 260 and f.suffix.lower() in (".txt", ".md") and f.is_file():
        return [x.strip() for x in hk.read_text(f).splitlines() if x.strip()]
    return [x.strip() for x in re.split(r"[|｜\n]", s) if x.strip()]


def platforms(s):
    if not s or s in ("全部", "都要", "all"):
        return list(R.PLATFORMS)
    out = []
    for x in re.split(r"[,，、\s]+", s.strip()):
        if not x:
            continue
        k = next((k for k, v in R.PLATFORMS.items() if x.lower() in v["alias"] or x == k), None)
        if not k:
            raise hk.UserError(f"不认识平台「{x}」，写 {'、'.join(R.PLATFORMS)}（天猫算淘宝、抖音算抖店）")
        if k not in out:
            out.append(k)
    return out


def price_str(p):
    if not p:
        return ""
    m = re.fullmatch(r"\s*[¥￥]?\s*(\d+(?:\.\d{1,2})?)\s*(元)?\s*", str(p))
    if not m:
        raise hk.UserError(f"价格写数字就行，比如 --price 59 或 --price 19.9（现在是「{p}」）")
    return m[1]


def outdir(a, stem):
    o = Path(a.out).expanduser() if a.out else Path.cwd() / f"电商图-{stem}"
    o.mkdir(parents=True, exist_ok=True)
    return o


def get_prod(f, a):
    im = load(f)
    prod, note = cutout(im, a.cut)
    bw, bh = [v2 - v1 for v1, v2 in zip(bbox(prod)[:2], bbox(prod)[2:])]
    sh = sharp(prod)
    return im, prod, note, max(bw, bh), sh


def src_warn(f, long, sh, need):
    msgs = []
    if long < need * 0.7:
        msgs.append(f"⚠ {f.name} 里商品只有 {long} 像素，放大到 {need} 会发虚：用原相机拍、别截图、别用压缩过的图")
    if sh < 25:
        msgs.append(f"⚠ {f.name} 看着比较糊（清晰度 {sh:.0f}）：重拍时对准焦、光线亮一点、手别抖")
    elif sh < 60:
        msgs.append(f"⚠ {f.name} 清晰度一般（{sh:.0f}）：能重拍更好")
    return msgs


def need_cv():
    try:
        import cv2  # noqa: F401
        import numpy  # noqa: F401
    except Exception:  # noqa: BLE001
        raise hk.UserError("抠图组件没装好，请运行 doctor")


# ---------- 命令 ----------
def cmd_white(a):
    need_cv()
    fs = inputs(a.input)
    if len(fs) > 30:
        raise hk.UserError(f"一次 {len(fs)} 张太多了，分几次做（一次 30 张以内）")
    if not 0.5 <= a.fill <= 0.95:
        raise hk.UserError("--fill 要在 0.5 到 0.95 之间（商品占画面多少，默认 0.82）")
    out = outdir(a, Path(a.input).stem)
    made, warns = [], []
    for f in fs:
        im, prod, note, long, sh = get_prod(f, a)
        img, s = white_image(prod, (a.px, a.px), a.fill)
        p = hk.new_path(out / f"白底图-{f.stem}.jpg")
        size = save_jpg(img, p, 1000)
        t = hk.new_path(out / f"透明底-{f.stem}.png")
        prod.crop(bbox(prod)).save(t)
        made += [p, t]
        print(f"  {p.name}  {a.px}×{a.px}  {size:.0f} KB  {note}")
        warns += src_warn(f, long, sh, int(a.px * a.fill))
    sh_ = sheet(made, hk.new_path(out / "一览.jpg"), f"{len(fs)} 张白底图（灰底是透明部分）")
    for w in warns:
        print(w)
    print(f"\n✔ 存在 {out}（白底图 JPG、透明底 PNG，一览图 {sh_.name}）")
    print("看一眼一览图：边缘有没有残留的背景、商品有没有被抠掉一块。抠得不好就换背景干净的照片重拍，或者用 AI 抠图")
    return 0


def cmd_main(a):
    need_cv()
    f = inputs(a.input)[0]
    spec = find_font(a.font, a.font_file)
    points = texts(a.points)
    price = price_str(a.price)
    warn_words(a.title, points)
    im, prod, note, long, sh = get_prod(f, a)
    accent = parse_color(a.color, prod)
    styles = list(R.STYLES) if a.style == "全部" else [a.style]
    for s in styles:
        if s not in R.STYLES:
            raise hk.UserError(f"不认识样式「{s}」，写 {'、'.join(R.STYLES)}，或 全部")
    sizes = {"1:1": [(800, 800)], "3:4": [(750, 1000)], "都要": [(800, 800), (750, 1000)]}[a.ratio]
    out = outdir(a, f.stem)
    made = []
    for s in styles:
        for size in sizes:
            img = main_image(prod, size, a.title, points, price, s, accent, spec)
            p = hk.new_path(out / f"主图-{s}-{size[0]}x{size[1]}.jpg")
            kb = save_jpg(img, p, 1000)
            made.append(p)
            print(f"  {p.name}  {kb:.0f} KB")
    sh_ = sheet(made, hk.new_path(out / "一览.jpg"), f"主图 {len(made)} 张")
    print(f"抠图：{note}；强调色 RGB{accent}")
    for w in src_warn(f, long, sh, 640):
        print(w)
    print(f"\n✔ 存在 {out}（一览图 {sh_.name}）")
    return 0


def cmd_make(a):
    import shutil
    need_cv()
    f = inputs(a.input)[0]
    pf = platforms(a.platform)
    spec = find_font(a.font, a.font_file)
    points = texts(a.points)
    price = price_str(a.price)
    hits = warn_words(a.title, points)
    im, prod, note, long, sh = get_prod(f, a)
    accent = parse_color(a.color, prod)
    if a.style not in R.STYLES:
        raise hk.UserError(f"不认识样式「{a.style}」，写 {'、'.join(R.STYLES)}")
    out = outdir(a, f.stem)
    cache = {}
    made = []
    rows = [f"商品图：{f.name}（{note}）", ""]
    for k in pf:
        P = R.PLATFORMS[k]
        d = out / k
        d.mkdir(exist_ok=True)
        jobs = [("白底图", P["white"], "white")]
        for i, size in enumerate(P["main"], 1):
            jobs.append((f"主图{i}-{'1比1' if size[0] == size[1] else '3比4'}", size, "main"))
        rows.append(f"【{k}】{P['note']}")
        for name, size, kind in jobs:
            key = (kind, size)
            if key not in cache:
                tmp = out / f".{kind}-{size[0]}x{size[1]}.jpg"
                if kind == "white":
                    img, _ = white_image(prod, size, a.fill)
                else:
                    img = main_image(prod, size, a.title, points, price, a.style, accent, spec)
                save_jpg(img, tmp, 1000)
                cache[key] = tmp
            p = hk.new_path(d / f"{name}.jpg")
            shutil.copyfile(cache[key], p)
            made.append(p)
            rows.append(f"  {name}.jpg  {size[0]}×{size[1]}  {kbs(p):.0f} KB")
        rows.append("")
    for t in cache.values():
        t.unlink()
    tp = out / "商品-透明底.png"
    prod.crop(bbox(prod)).save(tp)
    shown = [p for p in made if p.parent.name == pf[0]]
    sh_ = sheet(shown, out / "一览.jpg", f"{pf[0]}：{len(shown)} 张（其他平台尺寸一样的图相同）")
    warns = src_warn(f, long, sh, 640)
    rows += ["检查："] + ([f"{m} {n}：{'、'.join(h[:6])}" for m, n, h, _ in hits] + warns or ["✔ 文字没查到违禁说法，商品图清楚"])
    rows += ["", R.WHITE_RULE + "。",
             "主图第一张最影响点击：商品要大、要清楚；字少一点，一张图只说 2–4 个卖点。",
             "规格按各平台常见要求整理，上传前以商家后台当时的说明为准；类目有特殊要求（比如服装要模特图）的另外准备。"]
    (out / "说明.txt").write_text("\n".join(rows) + "\n", encoding="utf-8")
    print("\n".join(rows))
    print(f"\n✔ 存在 {out}（{'、'.join(pf)} 各一个文件夹，商品-透明底.png，一览图 {sh_.name}，说明.txt）")
    return 0


def white_like(rgb):
    import numpy as np
    a = np.asarray(rgb)
    H, W = a.shape[:2]
    b = max(2, int(min(H, W) * 0.03))
    ring = np.concatenate([a[:b].reshape(-1, 3), a[-b:].reshape(-1, 3), a[:, :b].reshape(-1, 3), a[:, -b:].reshape(-1, 3)])
    return ring


def cmd_check(a):
    from PIL import Image
    import numpy as np
    need_cv()
    fs = inputs(a.input)
    pf = platforms(a.platform)
    bad = warn = 0
    print(f"按 {'、'.join(pf)} 的要求看 {len(fs)} 张：")
    for f in fs:
        msgs = []
        im = Image.open(f)
        W, H = im.size
        size = kbs(f)
        rgb = load(f).convert("RGB")
        r = W / H
        if abs(r - 1) > 0.01 and abs(r - 0.75) > 0.01:
            msgs.append(("✘", f"{W}×{H} 不是 1:1 也不是 3:4，平台会裁掉一块：用 main 或 make 重出"))
        tall = abs(r - 0.75) <= 0.01
        use = [k for k in pf if not tall or len(R.PLATFORMS[k]["main"]) > 1]
        if tall and not use:
            msgs.append(("⚠", f"3:4 的图只有{'、'.join(k for k in R.PLATFORMS if len(R.PLATFORMS[k]['main']) > 1)}收，这几个平台用 1:1"))
        for k in use:
            P = R.PLATFORMS[k]
            if min(W, H) < (min(P["main"][1]) if tall else P["min"]):
                msgs.append(("✘", f"{k}：短边 {min(W, H)}，要 {min(P['main'][1]) if tall else P['min']} 以上"))
            if size > P["kb"]:
                msgs.append(("✘", f"{k}：{size:.0f} KB，超过 {P['kb'] // 1000} MB"))
        if f.suffix.lower() not in (".jpg", ".jpeg", ".png"):
            msgs.append(("⚠", "平台一般收 JPG、PNG：另存成 JPG"))
        ring = white_like(rgb)
        kind = a.kind
        if kind == "自动":
            kind = "白底" if ("白底" in f.stem or (ring.min(axis=1) >= 235).mean() > 0.9) else "主图"
        a_ = np.asarray(rgb)
        if kind == "白底":
            pure = (ring.min(axis=1) >= 250).mean()
            if pure < 0.98:
                avg = tuple(int(v) for v in ring.mean(axis=0))
                msgs.append(("✘", f"背景不是纯白（边上平均 RGB{avg}）：用 white 重新抠一遍出纯白底"))
            obj = a_.min(axis=2) < 245
            ys, xs = np.nonzero(obj)
            if len(xs) < W * H * 0.01:
                msgs.append(("✘", "几乎全是白的，没看到商品"))
            else:
                bw, bh = xs.max() - xs.min(), ys.max() - ys.min()
                occ = max(bw / W, bh / H)
                if occ < 0.55:
                    msgs.append(("⚠", f"商品只占画面 {occ:.0%}，太小了，七八成最好"))
                edge = min(xs.min(), ys.min(), W - 1 - xs.max(), H - 1 - ys.max())
                if edge <= max(2, W * 0.01):
                    msgs.append(("⚠", "商品贴边或被裁掉了一块，四周要留白"))
            m = Image.fromarray((obj * 255).astype(np.uint8))
            s = sharp(Image.merge("RGBA", (*rgb.split(), m)))
        else:
            s = sharp(rgb)
        if s < 25:
            msgs.append(("✘", f"图比较糊（清晰度 {s:.0f}）：换清楚的原图"))
        elif s < 60:
            msgs.append(("⚠", f"清晰度一般（{s:.0f}）"))
        head = f"{f.name}：{W}×{H}，{size:.0f} KB，按{kind}看，清晰度 {s:.0f}" + ("（3:4 只给" + "、".join(use) + "）" if tall and use else "")
        print(("  " if msgs else "  ✔ ") + head)
        for m, t in msgs:
            print(f"    {m} {t}")
        bad += sum(m == "✘" for m, _ in msgs)
        warn += sum(m == "⚠" for m, _ in msgs)
    print(f"\n结论：{'有 %d 处要改' % bad if bad else ('可以用' + ('，%d 处可以看情况改' % warn if warn else ''))}")
    print("看不出来的要自己看：白底图上不能有字、标志、水印；主图上的字别盖住商品。清晰度 60 以上算清楚。")
    return 1 if bad else 0


def cmd_words(a):
    t = a.text or ""
    if a.input:
        t += "\n" + hk.read_text(hk.need_file(a.input))
    if not t.strip():
        raise hk.UserError("用 --text 给要查的文字，或者 --in 一个 txt")
    hits = word_hits(t)
    if not hits:
        print("✔ 没查到极限词、功效用语、引导站外、虚假促销、仿冒的说法")
        print("程序只认常见的词，换个说法的看不出来；资质、检测报告要自己备好。")
        return 0
    for m, name, hit, why in hits:
        print(f"{m} {name}：{'、'.join(hit[:10])}\n    {why}")
    print(f"\n结论：有 {len(hits)} 类说法要改")
    return 1


def cmd_spec(a):
    for k, v in R.PLATFORMS.items():
        mains = "、".join(f"{w}×{h}" for w, h in v["main"])
        print(f"{k}：主图 {mains}，白底图 {v['white'][0]}×{v['white'][1]}，短边至少 {v['min']}，{v['kb'] // 1000} MB 以内。{v['note']}")
    print(R.WHITE_RULE)
    print("主图样式（--style）：" + "；".join(f"{k}：{v}" for k, v in R.STYLES.items()))
    print("强调色（--color）：自动（从商品上取）、" + "、".join(R.ACCENTS) + "，或 #e2231a")
    print("规格按各平台常见要求整理，上传前以商家后台当时的说明为准。")
    return 0


def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    try:
        import PIL
        print(f"  图片处理 Pillow {PIL.__version__}")
    except Exception:  # noqa: BLE001
        print("  ✘ 没有 Pillow")
        ok = False
    try:
        import cv2
        print(f"  抠图 OpenCV {cv2.__version__}")
    except Exception:  # noqa: BLE001
        print("  ✘ 抠图组件 OpenCV 没装好")
        ok = False
    for k in R.FONTS:
        try:
            p, i, n = find_font(k)
            print(f"  字体 {R.FONT_CN[k]}：{'有' if n == R.FONT_CN[k] else '没有，用' + n + '代替'}")
        except hk.UserError as e:
            print(f"  ✘ {e}")
            ok = False
    print("本技能不联网、不用 Key。")
    print("结论：" + ("可以用。" if ok else "有问题，按上面的提示处理。"))
    return 0 if ok else 1


def common(p, text=True):
    p.add_argument("--in", dest="input", required=True)
    p.add_argument("--cut", default="自动", choices=["自动", "纯色", "不抠"])
    p.add_argument("--out")
    if text:
        p.add_argument("--title")
        p.add_argument("--points")
        p.add_argument("--price")
        p.add_argument("--color", default="自动")
        p.add_argument("--font", default="hei")
        p.add_argument("--font-file")


def main(argv=None):
    ap = argparse.ArgumentParser(description="电商主图·白底图：抠图、白底图、带卖点的主图、规格和违禁词检查")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("make", help="一张商品图出各平台的白底图和主图")
    common(p)
    p.add_argument("--platform", default="全部")
    p.add_argument("--style", default="浅色")
    p.add_argument("--fill", type=float, default=0.82)
    p = sub.add_parser("white", help="白底图")
    common(p, text=False)
    p.add_argument("--px", type=int, default=800)
    p.add_argument("--fill", type=float, default=0.82)
    p = sub.add_parser("main", help="带卖点的主图")
    common(p)
    p.add_argument("--style", default="浅色")
    p.add_argument("--ratio", default="都要", choices=["1:1", "3:4", "都要"])
    p = sub.add_parser("check", help="检查尺寸、大小、白底、清晰度")
    p.add_argument("--in", dest="input", required=True)
    p.add_argument("--platform", default="全部")
    p.add_argument("--kind", default="自动", choices=["自动", "白底", "主图"])
    p = sub.add_parser("words", help="查极限词、功效用语")
    p.add_argument("--text")
    p.add_argument("--in", dest="input")
    sub.add_parser("spec", help="各平台规格")
    hk.add_parsers(sub)
    hk.cmd_doctor = doctor
    return hk.run(ap, {"make": cmd_make, "white": cmd_white, "main": cmd_main, "check": cmd_check,
                       "words": cmd_words, "spec": cmd_spec}, argv)


if __name__ == "__main__":
    raise SystemExit(main())
