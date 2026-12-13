"""班服·文化衫设计：把图案或文字放到 T 恤正面、背面，出效果图、带尺寸标注的印刷规格图和 300 dpi 印刷稿，
按名单给每人出背面名字号码；按身高体重推荐尺码、统计每个尺码几件；核对图案清不清楚、底色方块、颜色太近、
颜色多少（丝印还是数码印）、可能侵权的品牌和动漫形象。本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import csv
import os
import re
import sys
from pathlib import Path

import hk_route as hk
import tshirt_rules as R

FILL = "FCE4D6"
IMG_EXT = (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif", ".tif", ".tiff")
WIN = os.environ.get("WINDIR", r"C:\Windows") + "\\Fonts\\"
FONTS = [("/System/Library/Fonts/STHeiti Medium.ttc", 0), ("/System/Library/Fonts/Hiragino Sans GB.ttc", 1),
         (WIN + "msyhbd.ttc", 0), (WIN + "msyh.ttc", 0), (WIN + "simhei.ttf", 0),
         ("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc", 2), ("/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc", 2),
         ("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", 0), ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0)]
DPI = 300
_font = {}


def font(size, custom=None):
    from PIL import ImageFont
    key = (int(size), custom)
    if key not in _font:
        if custom:
            if not os.path.exists(custom):
                raise hk.UserError(f"字体文件不存在：{custom}")
            path, idx = custom, 0
        else:
            hit = [(p, i) for p, i in FONTS if os.path.exists(p)]
            if not hit:
                raise hk.UserError("电脑上没找到中文字体，用 --font 指定一个 .ttf / .ttc / .otf 字体文件")
            path, idx = hit[0]
        _font[key] = ImageFont.truetype(path, max(8, int(size)), index=idx)
    return _font[key]


def hexrgb(s):
    s = s.lstrip("#")
    return tuple(int(s[i:i + 2], 16) for i in (0, 2, 4))


def color_of(s, what="颜色"):
    s = str(s or "").strip()
    if not s:
        return None
    if re.match(r"^#?[0-9a-fA-F]{6}$", s):
        return hexrgb(s)
    for k, v in R.COLORS.items():
        if s.rstrip("色") == k or s.rstrip("色").endswith(k):
            return hexrgb(v)
    raise hk.UserError(f"{what} 写 {'、'.join(R.COLORS)}，或者写 #RRGGBB（不认识「{s}」）")


def color_name(rgb):
    best = min(R.COLORS.items(), key=lambda kv: sum((a - b) ** 2 for a, b in zip(hexrgb(kv[1]), rgb)))
    return best[0]


def lum(rgb):
    def ch(c):
        c = c / 255
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = (ch(x) for x in rgb[:3])
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast(a, b):
    la, lb = sorted((lum(a), lum(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


def auto_ink(shirt):
    return (255, 255, 255) if lum(shirt) < 0.35 else (28, 28, 28)


def shade(rgb, k):
    return tuple(max(0, min(255, int(c * k))) for c in rgb)


# ---------------------------------------------------------------- 画 T 恤

BODY = [(0.38, 0.04), (0.20, 0.09), (0.02, 0.30), (0.12, 0.41), (0.22, 0.34), (0.22, 0.84),
        (0.78, 0.84), (0.78, 0.34), (0.88, 0.41), (0.98, 0.30), (0.80, 0.09), (0.62, 0.04)]
CHEST_CM = 52          # 画出来的衣服按 L 码，胸宽 52 cm
BODY_W = 0.56          # 衣身宽占画布宽


def neck(back):
    import math
    dip = 0.035 if back else 0.10
    return [(0.5 + 0.12 * math.cos(math.pi * t / 20), 0.04 + dip * math.sin(math.pi * t / 20)) for t in range(21)]


def neck_y(y0, w, back):
    return y0 + (0.04 + (0.035 if back else 0.10)) * w


def draw_shirt(img, x0, y0, w, rgb, back=False):
    from PIL import ImageDraw
    d = ImageDraw.Draw(img)
    pts = [(x0 + x * w, y0 + y * w) for x, y in BODY + neck(back)]
    line = shade(rgb, 0.75) if lum(rgb) > 0.05 else (90, 90, 90)
    d.polygon(pts, fill=rgb, outline=line)
    d.line(pts + [pts[0]], fill=line, width=max(2, int(w / 300)))
    collar = [(x0 + x * w, y0 + (y + 0.012) * w) for x, y in neck(back)]
    d.line(collar, fill=shade(rgb, 0.85) if lum(rgb) > 0.05 else (60, 60, 60), width=max(3, int(w / 90)))


def place(img, art, x0, y0, w, back, top_cm, size_cm, chest_cm=CHEST_CM, dx_cm=0):
    """把印刷稿按实际尺寸贴到衣服上；返回贴上去的框 (x, y, 宽, 高)。"""
    pxcm = w * BODY_W / chest_cm
    aw, ah = size_cm[0] * pxcm, size_cm[1] * pxcm
    small = art.resize((max(1, int(aw)), max(1, int(ah))))
    x = int(x0 + w / 2 - aw / 2 + dx_cm * pxcm)
    y = int(neck_y(y0, w, back) + top_cm * pxcm)
    img.alpha_composite(small, (x, y))
    return x, y, aw, ah


# ---------------------------------------------------------------- 图案

def is_image(s):
    return bool(s) and Path(str(s)).suffix.lower() in IMG_EXT


def load_art(path, knockout=False):
    from PIL import Image
    f = hk.need_file(path, *IMG_EXT)
    try:
        im = Image.open(f)
        im.load()
    except Exception as e:
        raise hk.UserError(f"{f.name} 打不开：{e}")
    had_alpha = im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info)
    im = im.convert("RGBA")
    bg = border_color(im) if not had_alpha or opaque_ratio(im) > 0.995 else None
    if knockout and bg:
        im = knock(im, bg)
    return im, had_alpha, bg


def pixels(im):
    return list(getattr(im, "get_flattened_data", im.getdata)())


def opaque_ratio(im):
    a = im.getchannel("A").resize((100, 100))
    return sum(1 for v in pixels(a) if v > 200) / 10000


def border_color(im):
    """四条边几乎是同一种颜色，就当它是底色。"""
    w, h = im.size
    px = im.convert("RGB")
    pts = [(x, y) for x in range(0, w, max(1, w // 60)) for y in (0, h - 1)] + \
          [(x, y) for y in range(0, h, max(1, h // 60)) for x in (0, w - 1)]
    cols = [px.getpixel(p) for p in pts]
    ref = max(set(cols), key=cols.count)
    near = sum(1 for c in cols if sum(abs(a - b) for a, b in zip(c, ref)) < 45)
    return ref if near / len(cols) >= 0.9 else None


def knock(im, bg):
    """从四周往里把底色抠成透明，图案中间的同色部分保留。"""
    from PIL import ImageChops, ImageDraw
    rgb = im.convert("RGB")
    key = (255, 0, 254) if bg != (255, 0, 254) else (0, 255, 1)
    w, h = rgb.size
    seeds = [(x, y) for x in range(0, w, max(1, w // 40)) for y in (0, h - 1)] + \
            [(x, y) for y in range(0, h, max(1, h // 40)) for x in (0, w - 1)]
    for p in seeds:
        c = rgb.getpixel(p)
        if c != key and sum(abs(a - b) for a, b in zip(c, bg)) < 45:
            ImageDraw.floodfill(rgb, p, key, thresh=40)
    r, g, b = rgb.split()
    m = r.point(lambda v: 255 if v == key[0] else 0)
    m = ImageChops.multiply(m, g.point(lambda v: 255 if v == key[1] else 0))
    m = ImageChops.multiply(m, b.point(lambda v: 255 if v == key[2] else 0))
    out = im.copy()
    out.putalpha(ImageChops.subtract(out.getchannel("A"), m))
    return out


def text_art(text, ink, max_cm, custom_font=None, number=False, big=300):
    """文字画成 300 dpi 透明图：第一行最大，后面的行小一号；宽不超过 max_cm。"""
    from PIL import Image, ImageDraw
    lines = [x.strip() for x in str(text).replace("\\n", "\n").split("\n") if x.strip()]
    if not lines:
        return None
    maxw = max_cm / 2.54 * DPI
    rows = []
    for i, ln in enumerate(lines):
        base = big if number or i == 0 else int(big * 0.57)
        f = font(base, custom_font)
        tw = f.getlength(ln)
        if tw > maxw:
            f = font(base * maxw / tw, custom_font)
        b = f.getbbox(ln)
        rows.append((ln, f, b))
    gap = 40
    W = int(max(b[2] - b[0] for _, _, b in rows)) + 20
    H = int(sum(b[3] - b[1] for _, _, b in rows) + gap * (len(rows) - 1)) + 20
    im = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    y = 10
    for ln, f, b in rows:
        x = (W - (b[2] - b[0])) / 2 - b[0]
        d.text((x, y - b[1]), ln, font=f, fill=ink + (255,))
        y += b[3] - b[1] + gap
    return im


def stack(parts, gap_px=80):
    from PIL import Image
    parts = [p for p in parts if p is not None]
    if not parts:
        return None
    W = max(p.size[0] for p in parts)
    H = sum(p.size[1] for p in parts) + gap_px * (len(parts) - 1)
    im = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    y = 0
    for p in parts:
        im.alpha_composite(p, ((W - p.size[0]) // 2, y))
        y += p.size[1] + gap_px
    return im


def art_size(art, box_cm, width=None, native=False):
    """印出来的实际尺寸 (宽 cm, 高 cm)：指定了宽度按宽度；文字按 300 dpi 原大（放不下再缩）；图片撑满印花区域。"""
    bw, bh = box_cm
    w, h = art.size
    if width:
        k = float(width) / w
    elif native and w * 2.54 / DPI <= bw and h * 2.54 / DPI <= bh:
        k = 2.54 / DPI
    else:
        k = min(bw / w, bh / h)
    return w * k, h * k


def to_print(art, size_cm):
    """按实际尺寸重采样成 300 dpi。"""
    from PIL import Image
    px = (max(1, round(size_cm[0] / 2.54 * DPI)), max(1, round(size_cm[1] / 2.54 * DPI)))
    return art if art.size == px else art.resize(px, Image.LANCZOS)


# ---------------------------------------------------------------- 核对

def palette(im):
    """主要颜色：[(rgb, 占比)]，以及这些颜色一共占了多少。"""
    from collections import Counter
    small = im.copy()
    small.thumbnail((200, 200))
    px = [p for p in pixels(small) if p[3] > 128]
    if not px:
        return [], 0
    cnt = Counter((r // 24, g // 24, b // 24) for r, g, b, _ in px)
    groups = []
    for key, n in cnt.most_common():
        c = tuple(k * 24 + 12 for k in key)
        for g in groups:
            if sum(abs(x - y) for x, y in zip(g[0], c)) < 70:
                g[1] += n
                break
        else:
            groups.append([c, n])
    major = [(tuple(c), n / len(px)) for c, n in groups if n / len(px) >= 0.02]
    return major, sum(x for _, x in major)


def craft(major, cover, shirt):
    """颜色数 → 工艺建议。"""
    dark = lum(shirt) < 0.35
    if major and len(major) <= 4 and cover >= 0.9:
        n = len(major) + (1 if dark and len(major) > 1 else 0)
        tip = f"丝印 {n} 个版" + ("（深色衣服多一个白色打底版）" if dark and len(major) > 1 else "")
        return len(major), tip + "；30 件以上丝印便宜，件数少用数码直喷或烫画"
    if major and len(major) <= 6 and cover >= 0.85:
        return len(major), "颜色偏多，丝印要开很多版；件数少用数码直喷（DTG）或烫画更划算"
    return 0, "有渐变或照片效果，丝印印不出来，用数码直喷（DTG）或烫画（白墨烫画 / DTF）"


def word_issues(text, where):
    out = []
    for m in sorted(set(x.group(0) for x in R.IP_WORDS.finditer(text or ""))):
        out.append(("✘", f"{where}里有「{m}」：品牌、动漫、赛事名称和形象多半有版权或商标，印了被投诉、被平台下架",
                    "换成自己画的图案和文字；确实要用的需要授权"))
    for m in sorted(set(x.group(0) for x in R.FLAG_WORDS.finditer(text or ""))):
        out.append(("✘", f"{where}里有「{m}」：国旗国徽、党徽军徽等不能随意印在衣服上", "换掉"))
    for m in sorted(set(x.group(0) for x in R.BAD_WORDS.finditer(text or ""))):
        out.append(("✘", f"{where}里有「{m}」：不文明用语，学校和单位活动穿不出去", "换掉"))
    return out


def art_issues(name, art, info, shirt, size_cm, box_cm, kind):
    """info: {"src": 原图像素宽 或 None（文字）, "bg": 底色, "alpha": 原图透明, "knocked": 抠过底}"""
    out = []
    if info.get("src"):
        dpi = info["src"] / (size_cm[0] / 2.54)
        if dpi < 150:
            out.append(("✘", f"{name}图片太小：按 {size_cm[0]:.0f} cm 宽印只有 {dpi:.0f} dpi，印出来发糊、有锯齿",
                        f"找原图或矢量图（印 {size_cm[0]:.0f} cm 宽至少要 {round(size_cm[0] / 2.54 * 200)} 像素宽），或者印小一点"))
        elif dpi < 220:
            out.append(("提醒", f"{name}图片按 {size_cm[0]:.0f} cm 宽印约 {dpi:.0f} dpi，近看有点虚", "有更大的原图就换上"))
        bg = info.get("bg")
        if bg and not info.get("knocked"):
            if contrast(bg, shirt) > 1.15 or sum(abs(a - b) for a, b in zip(bg, shirt)) > 40:
                out.append(("✘", f"{name}图片带{color_name(bg)}色底：印出来衣服上是一个{color_name(bg)}色方块",
                            "加 --knockout 把底色抠掉，或者换透明底的 PNG"))
            else:
                out.append(("提醒", f"{name}图片带底色，和衣服颜色接近", "交稿时还是要透明底，加 --knockout 抠掉"))
        elif not info.get("alpha") and not bg:
            out.append(("提醒", f"{name}图片四周不透明、也不是纯色底，会整张印成一个方形", "想要方形照片效果就没问题；不想要就换透明底的 PNG"))
    if size_cm[0] > box_cm[0] + 0.5 or size_cm[1] > box_cm[1] + 0.5:
        out.append(("提醒", f"{name}印 {size_cm[0]:.1f}×{size_cm[1]:.1f} cm，超过{kind}常见的 {box_cm[0]}×{box_cm[1]} cm",
                    "很多机器印不了这么大，先问印厂；小码衣服上会顶到腋下"))
    major, cover = palette(art)
    how = craft(major, cover, shirt)
    for c, share in (major if how[0] else []):    # 照片、渐变不逐色比
        if share < 0.08:
            continue
        k = contrast(c, shirt)
        if k < 1.3:
            out.append(("✘", f"{name}的{color_name(c)}色部分（占 {share:.0%}）和衣服颜色太近，印上去几乎看不见",
                        "换衣服颜色或图案颜色；深色衣服配白、黄，浅色衣服配黑、藏青、红"))
        elif k < 1.8:
            out.append(("提醒", f"{name}的{color_name(c)}色部分（占 {share:.0%}）和衣服颜色对比不强，远看发虚", "颜色拉开一点"))
    return out, how


def show_issues(issues):
    if not issues:
        print("✔ 没发现问题")
        return 0
    for lv, msg, tip in issues:
        print(f"{'✘' if lv == '✘' else '△'} {msg}" + (f"\n    → {tip}" if tip else ""))
    bad = sum(1 for x in issues if x[0] == "✘")
    print(f"\n{bad} 处要改，{len(issues) - bad} 处提醒")
    return 1 if bad else 0


# ---------------------------------------------------------------- 组装一块印花

SPOTS = {"front": ("正面大图", False, 7, 0, 560), "chest": ("胸前小标", False, 8, 9, 400), "back": ("背面", True, 7, 0, 560)}
WHERE = {"正面": "front", "正面大图": "front", "前面": "front", "胸前": "chest", "胸标": "chest", "左胸": "chest",
         "胸前小标": "chest", "小标": "chest", "背面": "back", "后背": "back", "后面": "back"}


def trim(art):
    box = art.getchannel("A").getbbox()
    return art.crop(box) if box else art


def make_part(kind, src, shirt, ink=None, knockout=False, kids=False, width=None, custom_font=None):
    label, back, top, dx, big = SPOTS[kind]
    box = R.AREA[label][1 if kids else 0]
    src = str(src).strip()
    if is_image(src):
        art, alpha, bg = load_art(src, knockout)
        knocked = bool(knockout and bg)
        art = trim(art) if (alpha or knocked) else art
        info = {"src": art.size[0], "bg": bg, "alpha": alpha, "knocked": knocked}
        size = art_size(art, box, width)
        words, what = Path(src).stem, "文件名"
    else:
        art = text_art(src, ink or auto_ink(shirt), box[0], custom_font, big=big)
        if art is None:
            raise hk.UserError(f"{label}的文字是空的")
        info = {}
        size = art_size(art, box, width, native=True)
        words, what = src, "文字"
    issues = word_issues(words, f"{label}{what}")
    more, (ncol, tip) = art_issues(label, art, info, shirt, size, box, label)
    return {"kind": kind, "label": label, "back": back, "top": top, "dx": dx, "art": art, "size": size, "box": box,
            "issues": issues + more, "ncol": ncol, "tip": tip, "image": bool(info)}


# ---------------------------------------------------------------- 效果图、规格图

RED = (214, 40, 40)


def dashed(d, box, color, dash=14, width=3):
    x0, y0, x1, y1 = box
    for a, b, c, e in ((x0, y0, x1, y0), (x1, y0, x1, y1), (x0, y1, x1, y1), (x0, y0, x0, y1)):
        n = max(1, int(max(abs(c - a), abs(e - b)) / dash))
        for i in range(0, n, 2):
            t0, t1 = i / n, min(1, (i + 1) / n)
            d.line((a + (c - a) * t0, b + (e - b) * t0, a + (c - a) * t1, b + (e - b) * t1), fill=color, width=width)


def label(d, xy, text, size=26, anchor="mm"):
    d.text(xy, text, font=font(size), fill=RED, anchor=anchor, stroke_width=4, stroke_fill=(255, 255, 255))


def wrap(text, n):
    out = []
    for para in text.split("\n"):
        while len(para) > n:
            out.append(para[:n])
            para = para[n:]
        out.append(para)
    return out


def render(parts, shirt, kids, spec=False, notes=()):
    from PIL import Image, ImageDraw
    W, w, y0 = 2400, 1050, 110
    chest = 40 if kids else CHEST_CM
    lines = [ln for t in notes for ln in wrap(t, 72)] if spec else []
    H = int(y0 + 0.86 * w + 40 + (len(lines) * 44 + 40 if lines else 0))
    img = Image.new("RGBA", (W, H), (246, 246, 246, 255))
    d = ImageDraw.Draw(img)
    for i, back in enumerate((False, True)):
        x0 = 75 + i * (w + 150)
        draw_shirt(img, x0, y0, w, shirt, back)
        d.text((x0 + w / 2, 55), "背面" if back else "正面", font=font(46), fill=(60, 60, 60), anchor="mm")
        for p in parts:
            if p["back"] != back:
                continue
            x, y, aw, ah = place(img, p["art"], x0, y0, w, back, p["top"], p["size"], chest, p["dx"])
            if not spec:
                continue
            small = p["kind"] == "chest"
            fs = 22 if small else 28
            dashed(d, (x, y, x + aw, y + ah), RED)
            d.line((x, y - 22, x + aw, y - 22), fill=RED, width=2)
            for xx in (x, x + aw):
                d.line((xx, y - 32, xx, y - 12), fill=RED, width=2)
            label(d, (x + aw / 2, y - 46), f"{p['size'][0]:.1f} cm", fs)
            d.line((x + aw + 22, y, x + aw + 22, y + ah), fill=RED, width=2)
            for yy in (y, y + ah):
                d.line((x + aw + 12, yy, x + aw + 32, yy), fill=RED, width=2)
            label(d, (x + aw + 40, y + ah / 2), f"{p['size'][1]:.1f} cm", fs, "lm")
            ny = neck_y(y0, w, back)
            lx = x - 22
            d.line((lx, ny, lx, y + (ah / 2 if small else 0)), fill=RED, width=2)
            label(d, (lx - 10, (ny + y) / 2 + (ah / 4 if small else 0)), f"领下 {p['top']} cm", fs, "rm")
            if small:
                label(d, (x + aw / 2, y + ah + 30), f"离中线 {p['dx']} cm", fs)
    if lines:
        yy = y0 + 0.86 * w + 40
        for ln in lines:
            d.text((80, yy), ln, font=font(30), fill=(40, 40, 40))
            yy += 44
    return img.convert("RGB")


def save_print(art, size_cm, path):
    im = to_print(art, size_cm)
    im.save(path, dpi=(DPI, DPI))
    return im.size


# ---------------------------------------------------------------- design

def out_dir(a, name):
    base = Path(a.out).expanduser() if getattr(a, "out", None) else Path.cwd()
    d = hk.new_path(base / name)
    d.mkdir(parents=True)
    return d


def part_note(p):
    pos = R.AREA[p["label"]][2]
    return (f"{p['label']}：宽 {p['size'][0]:.1f} × 高 {p['size'][1]:.1f} cm，{pos}；"
            + (f"主要颜色约 {p['ncol']} 种，" if p["ncol"] else "") + p["tip"])


def cmd_design(a):
    if not (a.front or a.back or a.chest):
        raise hk.UserError("至少给一样：--front 正面、--back 背面、--chest 左胸小标（写图片路径或文字）")
    shirt = color_of(a.color, "--color")
    ink = color_of(a.ink, "--ink")
    parts = []
    for kind, src, width in (("front", a.front, a.front_width), ("chest", a.chest, a.chest_width),
                             ("back", a.back, a.back_width)):
        if src:
            parts.append(make_part(kind, src, shirt, ink, a.knockout, a.kids, width, a.font))
    if a.front and a.chest:
        f = next(p for p in parts if p["kind"] == "front")
        f["issues"].append(("提醒", "正面同时有大图和左胸小标，两块会挤在一起", "一般二选一：正面大图，或者左胸小标 + 背面大图"))
    d = out_dir(a, "班服设计")
    cname = color_name(shirt)
    render(parts, shirt, a.kids).save(d / "效果图.png")
    notes = [f"衣服：{cname}色（#{''.join(f'{c:02X}' for c in shirt)}），{'童装 130' if a.kids else '成人 L 码'}示意；"
             f"印刷稿是同文件夹的 300 dpi 透明底 PNG，按标的尺寸印"] + [part_note(p) for p in parts]
    render(parts, shirt, a.kids, spec=True, notes=notes).save(d / "印刷规格.png")
    names = {"front": "印刷稿-正面.png", "chest": "印刷稿-左胸.png", "back": "印刷稿-背面.png"}
    print(f"衣服：{cname}色")
    for p in parts:
        px = save_print(p["art"], p["size"], d / names[p["kind"]])
        print(f"{p['label']}：{p['size'][0]:.1f} × {p['size'][1]:.1f} cm（{px[0]}×{px[1]} 像素，300 dpi）→ {names[p['kind']]}")
        print(f"    {p['tip']}")
    print(f"\n效果图：{d / '效果图.png'}")
    print(f"印刷规格图：{d / '印刷规格.png'}")
    print(f"印刷稿：{d}\n")
    return show_issues([x for p in parts for x in p["issues"]])


def cmd_check(a):
    shirt = color_of(a.color, "--color")
    kind = WHERE.get((a.where or "正面").strip())
    if not kind:
        raise hk.UserError(f"--where 写 正面、胸前、背面（不认识「{a.where}」）")
    p = make_part(kind, a.art, shirt, color_of(a.ink, "--ink"), a.knockout, a.kids, a.width, a.font)
    print(f"衣服 {color_name(shirt)}色，{p['label']}：印 {p['size'][0]:.1f} × {p['size'][1]:.1f} cm")
    print(f"工艺：{p['tip']}\n")
    return show_issues(p["issues"])


# ---------------------------------------------------------------- 名单

COLS = (("name", ("姓名", "名字", "名称", "昵称")), ("num", ("号码", "背号", "球号", "编号", "学号")),
        ("h", ("身高",)), ("w", ("体重",)), ("size", ("尺码", "码数", "尺寸", "size", "Size", "SIZE")),
        ("text", ("背面文字", "背面", "印字")), ("note", ("备注", "说明")))


def read_people(path):
    f = hk.need_file(path, ".xlsx", ".csv", ".txt")
    if f.suffix.lower() == ".xlsx":
        import openpyxl
        ws = openpyxl.load_workbook(f, data_only=True).active
        rows = [[("" if c is None else (str(int(c)) if isinstance(c, float) and c == int(c) else str(c)).strip())
                 for c in r] for r in ws.iter_rows(values_only=True)]
    elif f.suffix.lower() == ".csv":
        with open(f, encoding="utf-8-sig", newline="") as fh:
            rows = [[c.strip() for c in r] for r in csv.reader(fh)]
    else:
        rows = [re.split(r"[,，\t ]+", x.strip()) for x in hk.read_text(f).splitlines() if x.strip()]
    rows = [r for r in rows if any(r)]
    if not rows:
        raise hk.UserError(f"{f.name} 是空的")
    col = {}
    for i, h in enumerate(rows[0]):
        for key, words in COLS:
            if key not in col and any(w in h for w in words):
                col[key] = i
    if "name" not in col:
        raise hk.UserError(f"{f.name} 第一行要有表头：姓名、号码、身高、体重、尺码（照 sample 出的示例填）")
    out = []
    for r in rows[1:]:
        g = lambda k: (r[col[k]].strip() if k in col and col[k] < len(r) else "")
        if g("name"):
            out.append({k: g(k) for k, _ in COLS})
    if not out:
        raise hk.UserError(f"{f.name} 里没有人名")
    return out


def num(v):
    m = re.search(r"\d+(?:\.\d+)?", str(v or ""))
    return float(m[0]) if m else None


def norm_size(s):
    s = str(s or "").strip()
    if not s:
        return ""
    t = s.upper().replace(" ", "").replace("码", "").replace("号", "")
    t = R.SIZE_ALIAS.get(t, R.SIZE_ALIAS.get(s, t))
    m = re.match(r"^(\d{3})(?:CM)?(?:/\d+[A-Z]?)?$", t)
    if m and m[1] in R.ORDER:
        return m[1]
    if m and int(m[1]) in R.CN_SIZE:
        return R.CN_SIZE[int(m[1])]
    return t if t in R.ORDER else None


def body(h, w):
    """身高统一成 cm、体重统一成 kg（写成 1.72 米、写的是斤都能认）。"""
    if h and h < 30:
        h = h * 100 if h < 3 else None
    if w and (w > 150 or (h and w / (h / 100) ** 2 > 38)):
        w = w / 2
    return h, w


def recommend(h, w, kids=None, loose=False):
    """按身高体重推荐尺码：返回 (尺码, 说明)。"""
    h, w = body(h, w)
    if not h and not w:
        return "", "没填身高体重"
    use_kids = kids if kids is not None else bool(h and h <= 150 and (not w or w <= 45))
    table = R.KIDS if use_kids else R.ADULT
    ih = next((i for i, r in enumerate(table) if h <= r[1]), len(table) - 1) if h else 0
    iw = next((i for i, r in enumerate(table) if w <= r[2]), len(table) - 1) if w else 0
    i = max(ih, iw)
    note = ""
    if h and w and iw - ih >= 2:
        note = "按体重选的，衣长会偏长"
    elif h and w and ih - iw >= 2:
        note = "偏瘦，按身高选的，嫌宽可以小一码"
    if loose and i < len(table) - 1:
        i += 1
        note = (note + "；" if note else "") + "宽松穿大一码"
    return table[i][0], note


def cmd_sizes(a):
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    people = read_people(a.list)
    kids = True if a.kids else None
    rows, issues = [], []
    for i, p in enumerate(people, 2):
        own = norm_size(p["size"])
        if own is None:
            issues.append(("✘", f"{p['name']} 的尺码「{p['size']}」认不出", "写 S、M、L、XL、2XL…或童装 110~150"))
            own = ""
        h, w = body(num(p["h"]), num(p["w"]))
        rec, note = recommend(h, w, kids, a.fit == "宽松")
        if own and not rec:
            note = ""
        if own and rec and abs(R.ORDER.index(own) - R.ORDER.index(rec)) >= 2:
            issues.append(("提醒", f"{p['name']} 自己填了 {own}，按身高体重该穿 {rec}", "问一下是不是填错了"))
        if not own and not rec:
            issues.append(("✘", f"{p['name']} 没填尺码，也没填身高体重", "补上，不然定不了码"))
        rows.append((p["name"], p["num"], h, w, own, rec, note))
    f = hk.new_path((Path(a.out).expanduser() if a.out else Path.cwd()) / "班服尺码统计.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "名单"
    ws.append(["姓名", "号码", "身高 cm", "体重 kg", "自己填的尺码", "推荐尺码", "最终尺码", "说明"])
    for i, r in enumerate(rows, 2):
        ws.append(list(r[:6]) + [f'=IF(E{i}<>"",E{i},IF(F{i}<>"",F{i},""))', r[6]])
    n = len(rows) + 1
    st = wb.create_sheet("尺码统计")
    st.append(["尺码", "衣长 cm", "半胸围 cm", "件数"])
    used = [k for k in R.ORDER if any(k in (r[4], r[5]) for r in rows)] or [k for k, *_ in R.ADULT]
    spec = {k: (l, c) for k, _, _, l, c in R.KIDS + R.ADULT}
    for j, k in enumerate(used, 2):
        st.append([k, spec[k][0], spec[k][1], f"=COUNTIF('名单'!$G$2:$G${n},A{j})"])
    m = len(used) + 1
    st.append(["合计", None, None, f"=SUM(D2:D{m})"])
    st.append(["没定码", None, None, f"=COUNTA('名单'!$A$2:$A${n})-D{m + 1}"])
    tb = wb.create_sheet("尺码表")
    tb.append(["尺码", "适合身高 (到) cm", "适合体重 (到) kg", "衣长 cm", "半胸围 cm"])
    prev = (0, 0)
    for r in R.KIDS + R.ADULT:
        tb.append([r[0], r[1] if r[1] < 999 else f"{prev[0]} 以上", r[2] if r[2] < 999 else f"{prev[1]} 以上", r[3], r[4]])
        prev = r[1:3]
    tb.append(["说明：常见圆领短袖的大致尺寸，各家版型差 1~2 cm，下单前问店家要他们的尺码表；身高体重落在两个码之间选大的。"])
    for sh, widths in ((ws, (10, 8, 9, 9, 13, 10, 10, 30)), (st, (10, 10, 11, 8)), (tb, (8, 16, 16, 9, 10))):
        for c in sh[1]:
            c.fill = PatternFill("solid", fgColor=FILL)
            c.font = Font(bold=True)
            c.alignment = Alignment(horizontal="center")
        for col, wd in zip("ABCDEFGH", widths):
            sh.column_dimensions[col].width = wd
        sh.freeze_panes = "A2"
    wb.save(f)
    final = [r[4] or r[5] for r in rows]
    print(f"{len(rows)} 人，尺码统计：")
    for k in R.ORDER:
        c = final.count(k)
        if c:
            print(f"  {k:>4}：{c} 件")
    miss = final.count("")
    if miss:
        print(f"  没定码：{miss} 人")
    print(f"\nExcel：{f}（「名单」里改自己填的尺码，「尺码统计」的件数会跟着变）\n")
    return show_issues(issues)


def back_art(p, top, ink, box, custom_font):
    parts = [top]
    parts.append(text_art(p["text"] or p["name"], ink, box[0], custom_font, big=760))
    if p["num"]:
        parts.append(text_art(p["num"], ink, box[0], custom_font, number=True, big=2400))
    return stack(parts)


def cmd_names(a):
    from PIL import Image, ImageDraw
    people = read_people(a.list)
    shirt = color_of(a.color, "--color")
    ink = color_of(a.ink, "--ink") or auto_ink(shirt)
    box = R.AREA["背面"][1 if a.kids else 0]
    issues = []
    top = None
    if a.back:
        tp = make_part("back", a.back, shirt, ink, a.knockout, a.kids, None, a.font)
        issues += [x for x in tp["issues"] if "超过" not in x[1]]
        top = tp["art"]
        if tp["image"]:   # 图片缩到和名字差不多宽
            k = min(1, 2400 / top.size[0])
            top = top.resize((max(1, int(top.size[0] * k)), max(1, int(top.size[1] * k))))
        else:             # 班级名比名字小一号
            top = text_art(a.back, ink, box[0], a.font, big=380)
    seen = {}
    for p in people:
        issues += word_issues(p["name"] + " " + p["text"], f"{p['name']} 的名字")
        n = len(p["text"] or p["name"])
        if n > 5:
            issues.append(("提醒", f"「{p['text'] or p['name']}」{n} 个字，印出来字会小一些", "背面一般印 2~4 个字的名字或昵称"))
        if p["num"]:
            if not re.fullmatch(r"\d{1,3}", p["num"]):
                issues.append(("提醒", f"{p['name']} 的号码「{p['num']}」不是 1~3 位数字", "确认一下"))
            seen.setdefault(p["num"], []).append(p["name"])
    for k, v in seen.items():
        if len(v) > 1:
            issues.append(("✘", f"号码 {k} 重复：{'、'.join(v)}", "改成不同的号码；确实要一样就不用管"))
    if any(p["num"] for p in people) and not all(p["num"] for p in people):
        issues.append(("提醒", "有的人有号码、有的人没有：" + "、".join(p["name"] for p in people if not p["num"]), "补上或统一不印号码"))
    d = out_dir(a, "背面名字号码")
    chest = 40 if a.kids else CHEST_CM
    cols, w = 5, 440
    ch = int(0.86 * w + 70)
    sheet = Image.new("RGBA", (cols * (w + 30) + 30, ((len(people) + cols - 1) // cols) * ch + 40), (246, 246, 246, 255))
    dr = ImageDraw.Draw(sheet)
    sizes = []
    for i, p in enumerate(people):
        art = back_art(p, top, ink, box, a.font)
        size = art_size(art, box, None, native=True)
        sizes.append(size)
        fn = re.sub(r'[\\/:*?"<>|\s]+', "_", f"{i + 1:02d}-{p['name']}" + (f"-{p['num']}号" if p["num"] else "")) + ".png"
        save_print(art, size, d / fn)
        x0, y0 = 30 + (i % cols) * (w + 30), 20 + (i // cols) * ch
        draw_shirt(sheet, x0, y0, w, shirt, True)
        place(sheet, art, x0, y0, w, True, 7, size, chest)
        dr.text((x0 + w / 2, y0 + 0.86 * w + 20), f"{i + 1}. {p['name']}" + (f"  {p['num']}号" if p["num"] else ""),
                font=font(28), fill=(50, 50, 50), anchor="mm")
    sheet.convert("RGB").save(d / "总览.png")
    hmax = max(s[1] for s in sizes)
    print(f"{len(people)} 人，每人一张 300 dpi 透明底 PNG（宽不超过 {box[0]} cm，最高 {hmax:.1f} cm，后领下 7 cm 居中）")
    print(f"文件夹：{d}")
    print(f"总览图：{d / '总览.png'}（发给大家核对名字和号码）")
    print("每个人背面不一样，丝印做不了，跟印厂说「数码直喷」或「烫名字号码」\n")
    return show_issues(issues)


# ---------------------------------------------------------------- sample、doctor

def cmd_sample(a):
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    out.mkdir(parents=True, exist_ok=True)
    f = hk.new_path(out / "示例-班服名单.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "名单"
    ws.append(["姓名", "号码", "身高 cm", "体重 kg", "尺码（自己选的，可空）", "背面文字（不填就印姓名）", "备注"])
    for r in [("张一鸣", 1, 172, 60, "", "", ""), ("李思琪", 2, 160, 48, "", "", ""), ("王浩", 3, 181, 78, "", "浩子", ""),
              ("赵雨桐", 4, 165, 52, "M", "", ""), ("陈子轩", 5, 176, 90, "", "", ""), ("刘佳怡", 6, 158, 45, "", "", ""),
              ("孙博文", 7, 185, 70, "", "", "篮球队"), ("周可欣", 8, 163, 55, "", "", ""), ("吴天宇", 9, 168, 66, "", "", ""),
              ("郑晓", 10, "", "", "XL", "", "请假没量"), ("林老师", 0, 170, 75, "", "班主任", "")]:
        ws.append(list(r))
    for c in ws[1]:
        c.fill = PatternFill("solid", fgColor=FILL)
        c.font = Font(bold=True)
    for col, wd in zip("ABCDEFG", (10, 7, 9, 9, 20, 22, 12)):
        ws.column_dimensions[col].width = wd
    wb.save(f)
    print(f"示例名单：{f}")
    print("一行一个人：号码不印就空着；身高体重用来推荐尺码，自己选了尺码以自己选的为准；体重写斤也行（超过 150 当斤算）。")
    return 0


def doctor():
    import openpyxl
    import PIL
    print(f"Python {sys.version.split()[0]}，Pillow {PIL.__version__}，openpyxl {openpyxl.__version__}")
    hit = [p for p, _ in FONTS if os.path.exists(p)]
    print(f"中文字体：{hit[0] if hit else '没找到（用 --font 指定）'}")
    print(f"衣服颜色 {len(R.COLORS)} 种：{'、'.join(R.COLORS)}；也可以写 #RRGGBB")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。" if hit else "结论：能用，但要用 --font 指定一个中文字体文件。")
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(prog="tshirt.py", description=__doc__)
    s = ap.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c, knock=True):
        c.add_argument("--color", default="白", help="衣服颜色：" + "、".join(R.COLORS) + "，或 #RRGGBB")
        c.add_argument("--ink", help="文字颜色，默认深色衣服用白字、浅色衣服用黑字")
        c.add_argument("--kids", action="store_true", help="童装（印花区域小一号）")
        c.add_argument("--font", help="字体文件 .ttf / .ttc / .otf")
        if knock:
            c.add_argument("--knockout", action="store_true", help="把图片四周的纯色底抠成透明")
        c.add_argument("--out")
    c = s.add_parser("design", help="出效果图、印刷规格图、300 dpi 印刷稿")
    c.add_argument("--front", help="正面大图：图片路径或文字（换行写 \\n）")
    c.add_argument("--chest", help="左胸小标：图片路径或文字")
    c.add_argument("--back", help="背面：图片路径或文字")
    for k in ("front", "chest", "back"):
        c.add_argument(f"--{k}-width", type=float, help="印多宽（cm），默认按印花区域")
    common(c)
    c = s.add_parser("check", help="核对一个图案或一段文字能不能印")
    c.add_argument("art", help="图片路径或文字")
    c.add_argument("--where", default="正面", help="正面 / 胸前 / 背面")
    c.add_argument("--width", type=float, help="打算印多宽（cm）")
    common(c)
    c.set_defaults(out=None)
    c = s.add_parser("names", help="按名单出每人背面的名字号码")
    c.add_argument("list", help="名单 xlsx / csv / txt")
    c.add_argument("--back", help="每人背面都印的图或文字（印在名字上面），比如班级名")
    common(c)
    c = s.add_parser("sizes", help="按身高体重推荐尺码、统计每个尺码几件")
    c.add_argument("list", help="名单 xlsx / csv / txt")
    c.add_argument("--kids", action="store_true", help="全部按童装算")
    c.add_argument("--fit", default="标准", choices=["标准", "宽松"], help="宽松穿就大一码")
    c.add_argument("--out")
    c = s.add_parser("sample", help="出示例名单")
    c.add_argument("--out")
    return hk.run(ap, {"design": cmd_design, "check": cmd_check, "names": cmd_names, "sizes": cmd_sizes,
                       "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
