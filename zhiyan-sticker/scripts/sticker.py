"""表情包：照片、截图、视频变成微信表情（静图 PNG、动图 GIF），加字、抠背景、八种动效；
按微信表情开放平台的规格出封面、图标、缩略图、横幅，检查尺寸、大小、张数。"""
from __future__ import annotations

import argparse
import glob
import math
import os
import re
import subprocess
import sys
import tempfile
from pathlib import Path

import hk_route as hk
import sticker_rules as R

CJK = re.compile(r"[一-鿿㐀-䶿　-〿＀-￯]")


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
        raise hk.UserError(f"不认识字体「{key}」，写 {'、'.join(R.FONT_CN.values())}（或 hei、yuan、wawa、kai）")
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


# ---------- 读图、抠图、裁切 ----------
def load(p):
    from PIL import Image, ImageOps
    p = Path(p)
    if p.suffix.lower() == ".heic":
        raise hk.UserError(f"{p.name} 是 HEIC：先在相册里导出成 JPG，或用截图")
    try:
        im = Image.open(p)
        im = ImageOps.exif_transpose(im)
        im.load()
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"打不开图片 {p.name}：{e}")
    return im.convert("RGBA")


def has_alpha(im):
    a = im.getchannel("A")
    h = a.histogram()
    return sum(h[:250]) > 0.03 * im.width * im.height


def plain_cut(im, tol=28):
    """纯色背景：从四边往里找跟边上颜色接近的一片当背景。抠不了返回 None"""
    from PIL import Image, ImageChops, ImageDraw, ImageFilter
    rgb = im.convert("RGB")
    W, H = rgb.size
    edge = [rgb.getpixel((x, y)) for x in range(0, W, max(1, W // 60)) for y in (0, H - 1)]
    edge += [rgb.getpixel((x, y)) for y in range(0, H, max(1, H // 60)) for x in (0, W - 1)]
    key = tuple(sorted(c[i] for c in edge)[len(edge) // 2] for i in range(3))
    near = sum(max(abs(c[i] - key[i]) for i in range(3)) <= tol for c in edge) / len(edge)
    if near < 0.8:
        return None
    diff = ImageChops.difference(rgb, Image.new("RGB", rgb.size, key))
    r, g, b = diff.split()
    like = ImageChops.lighter(ImageChops.lighter(r, g), b).point(lambda v: 255 if v <= tol else 0)
    pad = Image.new("L", (W + 2, H + 2), 255)
    pad.paste(like, (1, 1))
    ImageDraw.floodfill(pad, (0, 0), 128)
    bg = pad.crop((1, 1, W + 1, H + 1)).point(lambda v: 255 if v == 128 else 0)
    share = bg.histogram()[255] / (W * H)
    if share < 0.08 or share > 0.95:
        return None
    alpha = ImageChops.invert(bg).filter(ImageFilter.MinFilter(3)).filter(ImageFilter.GaussianBlur(0.7))
    out = rgb.convert("RGBA")
    out.putalpha(alpha)
    return out


def find_face(im):
    """最大的一张正脸 (x, y, w, h)；没装 opencv 或找不到返回 None"""
    try:
        import cv2
        import numpy as np
    except Exception:  # noqa: BLE001
        return None
    g = np.asarray(im.convert("L"))
    s = 600 / max(g.shape)
    if s < 1:
        g = cv2.resize(g, (int(g.shape[1] * s), int(g.shape[0] * s)))
    else:
        s = 1
    det = cv2.CascadeClassifier(os.path.join(cv2.data.haarcascades, "haarcascade_frontalface_default.xml"))
    fs = det.detectMultiScale(g, 1.1, 5, minSize=(int(40 * min(1, s * 2)), int(40 * min(1, s * 2))))
    if len(fs) == 0:
        return None
    x, y, w, h = max(fs, key=lambda f: f[2] * f[3])
    return int(x / s), int(y / s), int(w / s), int(h / s)


def square_box(im, crop):
    W, H = im.size
    side = min(W, H)
    cx, cy = W / 2, H / 2
    how = "中间"
    if crop in ("脸", "自动"):
        f = find_face(im)
        if f:
            x, y, w, h = f
            side = min(side, max(w * 2.4, side * 0.35))
            cx, cy = x + w / 2, y + h * 0.62
            how = "按人脸"
    side = int(side)
    l = int(min(max(cx - side / 2, 0), W - side))
    t = int(min(max(cy - side / 2, 0), H - side))
    return (l, t, l + side, t + side), how


def prepare(im, cut, crop, px, text_room, text_top=False):
    """返回 (主体图层 RGBA px×px, 抠了没有, 说明)。抠了的主体缩在上面，给字留出 text_room 的高度"""
    from PIL import Image
    cutim, how = None, ""
    if cut in ("自动", "纯色"):
        if has_alpha(im):
            cutim, how = im, "原图带透明背景"
        else:
            cutim = plain_cut(im)
            how = "纯色背景已抠掉" if cutim is not None else ""
        if cutim is None and cut == "纯色":
            raise hk.UserError("背景不是纯色，本机抠不干净：换 --cut 不抠，或者先用 hopkit-image-edit 抠好再来")
    layer = Image.new("RGBA", (px, px), (0, 0, 0, 0))
    if cutim is not None:
        box = cutim.getchannel("A").point(lambda v: 255 if v > 20 else 0).getbbox()
        if not box:
            raise hk.UserError("抠完什么都没剩下：换 --cut 不抠")
        sub = cutim.crop(box)
        bw, bh = px * 0.94, px * (0.94 - text_room)
        s = min(bw / sub.width, bh / sub.height)
        sub = sub.resize((max(1, round(sub.width * s)), max(1, round(sub.height * s))), Image.LANCZOS)
        top = round(px * 0.03 + (bh - sub.height) / 2) if text_room else round((px - sub.height) / 2)
        if text_room and text_top:
            top += round(px * text_room)
        layer.alpha_composite(sub, ((px - sub.width) // 2, max(0, top)))
        return layer, True, how
    if crop == "全图":
        s = px / max(im.size)
        sub = im.resize((max(1, round(im.width * s)), max(1, round(im.height * s))), Image.LANCZOS)
        layer = Image.new("RGBA", (px, px), (255, 255, 255, 255))
        layer.alpha_composite(sub, ((px - sub.width) // 2, (px - sub.height) // 2))
        return layer, False, "整张图缩小放进方框"
    b, how = square_box(im, crop)
    sub = im.crop(b).resize((px, px), Image.LANCZOS)
    bgw = Image.new("RGBA", (px, px), (255, 255, 255, 255))
    bgw.alpha_composite(sub)
    return bgw, False, f"{how}裁成正方形"


# ---------- 字 ----------
def vis_len(s):
    return sum(1 if CJK.match(c) else 0.55 for c in s)


def split_text(t):
    t = t.strip()
    if "/" in t or "\n" in t:
        return [x.strip() for x in re.split(r"[/\n]", t) if x.strip()][:3]
    if vis_len(t) <= 6:
        return [t]
    # 两行：优先在标点、空格处断
    best, cut = None, len(t) // 2
    for i in range(1, len(t)):
        d = abs(vis_len(t[:i]) - vis_len(t[i:])) + (0 if t[i - 1] in "，,。！!？? 、～~" else 1.5)
        if best is None or d < best:
            best, cut = d, i
    return [t[:cut].rstrip("，, "), t[cut:].lstrip(" ")]


class Caption:
    """把一句字排好：字号、行、位置。draw 时可以只画前 n 个字、换颜色、缩放"""

    def __init__(self, text, spec, px, color, pos):
        from PIL import Image, ImageDraw
        self.lines = split_text(text) if text else []
        self.px, self.spec, self.pos = px, spec, pos
        self.fill, self.edge = R.COLORS[color]
        self.size = 0
        if not self.lines:
            return
        d = ImageDraw.Draw(Image.new("L", (8, 8)))
        size = int(px * (0.21 if max(vis_len(x) for x in self.lines) <= 4 else 0.17))
        while size > 10:
            f = font(spec, size)
            sw = max(2, size // 7)
            ws = [d.textbbox((0, 0), x, font=f, stroke_width=sw)[2] for x in self.lines]
            if max(ws) <= px * 0.94 and size * 1.12 * len(self.lines) <= px * 0.42:
                break
            size -= 1
        self.size, self.sw = size, max(2, size // 7)
        self.lh = int(size * 1.12)
        self.h = self.lh * len(self.lines) + self.sw

    def room(self):
        return 0 if not self.lines else (self.h + self.px * 0.04) / self.px

    def draw(self, canvas, n=None, scale=1.0, fill=None, dy=0):
        from PIL import Image, ImageDraw
        if not self.lines or scale <= 0.05:
            return
        px = self.px
        layer = Image.new("RGBA", (px, px), (0, 0, 0, 0))
        d = ImageDraw.Draw(layer)
        f = font(self.spec, self.size)
        y0 = px - self.h - int(px * 0.03) if self.pos == "下" else int(px * 0.03)
        left = n if n is not None else 10 ** 6
        for i, ln in enumerate(self.lines):
            show = ln[:max(0, left)]
            left -= len(ln)
            if not show:
                break
            w = d.textbbox((0, 0), ln, font=f, stroke_width=self.sw)[2]
            d.text(((px - w) / 2, y0 + i * self.lh), show, font=f, fill=fill or self.fill,
                   stroke_width=self.sw, stroke_fill=self.edge)
        if abs(scale - 1) > 0.01:
            cy = y0 + self.h / 2
            big = layer.resize((max(1, int(px * scale)), max(1, int(px * scale))), Image.LANCZOS)
            layer = Image.new("RGBA", (px, px), (0, 0, 0, 0))
            ox = int(px / 2 - big.width / 2)
            oy = int(cy - cy * scale)
            layer.alpha_composite(big.crop((max(0, -ox), max(0, -oy), big.width, big.height)), (max(0, ox), max(0, oy)))
        canvas.alpha_composite(layer, (0, int(dy)))


# ---------- 动效 ----------
def move(subj, px, cut, s=1.0, dx=0, dy=0, rot=0.0):
    """把主体图层缩放、平移、旋转后放回 px×px；没抠的照片先放大一点，免得露边"""
    from PIL import Image
    base = 1.0 if cut else 1.0 + (0.14 if (dx or dy or rot) else 0)
    k = s * base
    im = subj
    if abs(k - 1) > 0.001:
        im = subj.resize((max(1, round(px * k)), max(1, round(px * k))), Image.LANCZOS)
    if rot:
        im = im.rotate(rot, resample=Image.BICUBIC, expand=False,
                       fillcolor=(0, 0, 0, 0) if cut else (255, 255, 255, 255))
    out = Image.new("RGBA", (px, px), (0, 0, 0, 0) if cut else (255, 255, 255, 255))
    ox, oy = round((px - im.width) / 2 + dx), round((px - im.height) / 2 + dy)
    src = (max(0, -ox), max(0, -oy), min(im.width, px - ox), min(im.height, px - oy))
    if src[2] > src[0] and src[3] > src[1]:
        out.alpha_composite(im.crop(src), (max(0, ox), max(0, oy)))
    return out


def effect_frames(subj, cap, px, cut, effect):
    """返回 [(帧 RGBA, 毫秒)]"""
    import random
    rnd = random.Random(7)
    fr = []

    def add(layer, ms, **kw):
        c = layer.copy()
        cap.draw(c, **kw)
        fr.append((c, ms))

    if effect == "抖动":
        for _ in range(10):
            add(move(subj, px, cut, dx=rnd.uniform(-1, 1) * px * 0.025, dy=rnd.uniform(-1, 1) * px * 0.025,
                     rot=rnd.uniform(-2.5, 2.5)), 50)
    elif effect == "放大":
        for i in range(12):
            add(move(subj, px, cut, s=1 + 0.09 * math.sin(i / 12 * 2 * math.pi) ** 2), 70)
    elif effect == "跳":
        for i in range(10):
            add(move(subj, px, cut, dy=-abs(math.sin(i / 10 * math.pi)) * px * 0.08), 60)
    elif effect == "晃":
        for i in range(12):
            add(move(subj, px, cut, rot=9 * math.sin(i / 12 * 2 * math.pi)), 70)
    elif effect == "转圈":
        for i in range(16):
            add(move(subj, px, cut, rot=-360 * i / 16, s=0.92 if cut else 1.0), 55)
    elif effect == "弹字":
        for sc, ms in ((0.2, 60), (0.6, 60), (1.18, 70), (0.94, 70), (1.0, 900)):
            add(subj, ms, scale=sc)
    elif effect == "闪字":
        alts = [c for c, _ in R.COLORS.values() if sum(abs(x - y) for x, y in zip(c, cap.fill)) > 150]
        cols = [None, alts[0], None, None, None, alts[-1], None, None]
        for i in range(8):
            if i % 4 == 3:
                add(subj, 220, n=0)
            else:
                add(subj, 220, fill=cols[i % 4])
    elif effect == "打字":
        total = sum(len(x) for x in cap.lines)
        for n in range(1, total + 1):
            add(subj, 160, n=n)
        fr[-1] = (fr[-1][0], 1200)
    else:
        raise hk.UserError(f"不认识动效「{effect}」，写 {'、'.join(R.EFFECTS)}")
    return fr


# ---------- 存图 ----------
def to_p(frames, colors, transparent):
    """RGBA 帧 → 共用一套调色板的 P 模式帧"""
    from PIL import Image
    import numpy as np
    n = len(frames)
    px = frames[0].width
    cols = min(n, 8)
    pick = frames[:: max(1, n // cols)][:cols]
    mont = Image.new("RGB", (px * len(pick), px), (255, 255, 255))
    for i, f in enumerate(pick):
        bg = Image.new("RGBA", f.size, (255, 255, 255, 255))
        bg.alpha_composite(f)
        mont.paste(bg.convert("RGB"), (i * px, 0))
    k = colors - 1 if transparent else colors
    pal = mont.quantize(k, method=Image.Quantize.MEDIANCUT)
    out = []
    for f in frames:
        bg = Image.new("RGBA", f.size, (255, 255, 255, 255))
        bg.alpha_composite(f)
        q = bg.convert("RGB").quantize(palette=pal, dither=Image.Dither.NONE)
        if transparent:
            a = np.asarray(f.getchannel("A"))
            arr = np.asarray(q).copy()
            arr[a < 128] = k
            q2 = Image.fromarray(arr.astype("uint8"), "P")
            p = pal.getpalette()[: 3 * k] + [255, 0, 255]
            q2.putpalette(p)
            q2.info["transparency"] = k
            q = q2
        out.append(q)
    return out


def save_gif(frames, path, kb, transparent):
    """帧 [(RGBA, 毫秒)] 存 GIF，超过 kb 就减颜色、隔帧"""
    import io
    fr = list(frames)
    tried = []
    for drop in (1, 2, 3):
        seq = fr[::drop]
        ms = [sum(m for _, m in fr[i:i + drop]) for i in range(0, len(fr), drop)]
        for colors in (256, 128, 64, 32):
            ps = to_p([f for f, _ in seq], colors, transparent)
            buf = io.BytesIO()
            kw = dict(save_all=True, append_images=ps[1:], duration=ms, loop=0, optimize=False,
                      disposal=2 if transparent else 1)
            if transparent:
                kw["transparency"] = ps[0].info["transparency"]
            ps[0].save(buf, "GIF", **kw)
            size = buf.tell()
            tried.append((size, colors, drop))
            if size <= kb * 1024:
                Path(path).write_bytes(buf.getvalue())
                return size, colors, len(seq)
    size, colors, drop = min(tried)
    raise hk.UserError(f"压到 {colors} 色、隔 {drop} 帧取一帧还有 {size // 1024} KB，超过 {kb} KB：把视频剪短（--len）、"
                       f"或 --fps 调小")


def save_png(im, path, kb):
    from PIL import Image
    im.save(path, optimize=True)
    size = Path(path).stat().st_size
    if size > kb * 1024:
        q = im.quantize(255, method=Image.Quantize.FASTOCTREE) if im.mode == "RGBA" else im.convert("P")
        q.save(path, optimize=True)
        size = Path(path).stat().st_size
    return size


# ---------- 输入 ----------
def inputs(p, kinds=R.IMAGE):
    f = Path(p).expanduser()
    if f.is_dir():
        skip = ("封面", "图标", "横幅", "一览", "缩略图")
        fs = sorted(x for x in f.iterdir() if x.suffix.lower() in kinds and not x.name.startswith(skip)
                    and not x.name.startswith("."))
        if not fs:
            raise hk.UserError(f"{f} 里没有图片（能读 {'、'.join(k[1:] for k in kinds)}）")
        return fs
    if not f.is_file():
        raise hk.UserError(f"找不到：{p}")
    return [f]


def texts(s):
    if not s:
        return []
    f = Path(s).expanduser()
    if len(s) < 260 and f.suffix.lower() in (".txt", ".md") and f.is_file():
        return [x.strip() for x in hk.read_text(f).splitlines() if x.strip()]
    return [x.strip() for x in re.split(r"[|｜]", s) if x.strip()]


def pairs(imgs, ts):
    if not ts:
        return [(f, "") for f in imgs]
    if len(imgs) == 1:
        return [(imgs[0], t) for t in ts]
    if len(ts) == 1:
        return [(f, ts[0]) for f in imgs]
    if len(ts) != len(imgs):
        raise hk.UserError(f"{len(imgs)} 张图、{len(ts)} 句字对不上：句数要和图数一样（按文件名顺序配），"
                           f"或者只给一张图配多句字")
    return list(zip(imgs, ts))


def safe(t):
    return re.sub(r'[\\/:*?"<>|\s，,。！!？?、~～]+', "", t)[:10]


def outdir(a, stem):
    o = Path(a.out).expanduser() if a.out else Path.cwd() / f"表情包-{stem}"
    o.mkdir(parents=True, exist_ok=True)
    return o


def checker(w, h, n=12):
    from PIL import Image, ImageDraw
    im = Image.new("RGB", (w, h), (255, 255, 255))
    d = ImageDraw.Draw(im)
    for y in range(0, h, n):
        for x in range(0, w, n):
            if (x // n + y // n) % 2:
                d.rectangle([x, y, x + n - 1, y + n - 1], fill=(228, 228, 228))
    return im


def first_frame(p):
    from PIL import Image
    im = Image.open(p)
    n = getattr(im, "n_frames", 1)
    if n > 2:
        im.seek(n // 3)
    return im.convert("RGBA")


def sheet(files, path, title=""):
    """一览图：透明的地方显示灰白格子"""
    from PIL import Image, ImageDraw
    cols = min(6, max(1, len(files)))
    rows = math.ceil(len(files) / cols)
    cell, cap = 200, 34
    top = 50 if title else 10
    W, H = cols * (cell + 16) + 16, top + rows * (cell + cap + 12) + 10
    im = Image.new("RGB", (W, H), (246, 246, 246))
    d = ImageDraw.Draw(im)
    spec = find_font("hei")
    if title:
        d.text((16, 12), title, font=font(spec, 24), fill=(40, 40, 40))
    for i, f in enumerate(files):
        x, y = 16 + (i % cols) * (cell + 16), top + (i // cols) * (cell + cap + 12)
        bg = checker(cell, cell)
        fr = first_frame(f).resize((cell, cell))
        bg.paste(fr, (0, 0), fr)
        im.paste(bg, (x, y))
        d.text((x, y + cell + 6), Path(f).name[:18], font=font(spec, 16), fill=(90, 90, 90))
    im.save(path, quality=88)
    return path


def kbs(p):
    return Path(p).stat().st_size / 1024


# ---------- 命令 ----------
def style(a):
    spec = find_font(a.font, a.font_file)
    if a.color not in R.COLORS:
        raise hk.UserError(f"不认识颜色「{a.color}」，写 {'、'.join(R.COLORS)}")
    if not 120 <= a.px <= 1000:
        raise hk.UserError("--px 要在 120 到 1000 之间（微信表情主图是 240）")
    return spec


def compose(f_or_im, t, a, spec, cut):
    im = load(f_or_im) if not hasattr(f_or_im, "size") else f_or_im
    cap = Caption(t, spec, a.px, a.color, a.pos)
    subj, did_cut, how = prepare(im, cut, a.crop, a.px, cap.room(), a.pos == "上")
    return subj, cap, did_cut, how


def warn_text(ts):
    long = [t for t in ts if vis_len(t.replace("/", "")) > 6]
    if long:
        print(f"⚠ 这几句字偏长，手机上看不清，表情最好 2–4 个字：{'、'.join(long[:5])}")


def cmd_make(a):
    from PIL import Image
    spec = style(a)
    ps = pairs(inputs(a.input), texts(a.text))
    if len(ps) > 48:
        raise hk.UserError(f"一次 {len(ps)} 张太多了，分几次做（一套最多 24 张）")
    out = outdir(a, Path(a.input).stem)
    warn_text([t for _, t in ps])
    made = []
    for i, (f, t) in enumerate(ps, 1):
        subj, cap, did_cut, how = compose(f, t, a, spec, a.cut)
        bg = a.bg or "透明"
        if bg != "透明" or not did_cut:
            base = Image.new("RGBA", subj.size, (255, 255, 255, 255) if bg in ("透明", "白") else color(bg))
            base.alpha_composite(subj)
            subj = base
        cap.draw(subj)
        name = f"{i:02d}-{safe(t) or safe(Path(f).stem) or '表情'}.png"
        p = hk.new_path(out / name)
        size = save_png(subj if did_cut and bg == "透明" else subj.convert("RGB"), p, R.SPEC["主图"]["kb"])
        made.append(p)
        print(f"  {p.name}  {a.px}×{a.px}  {size / 1024:.0f} KB  {how}" + (f"，字 {cap.size} 像素" if t else ""))
    sh = sheet(made, hk.new_path(out / "一览.jpg"), f"{len(made)} 张静态表情")
    print(f"\n✔ 存在 {out}（{len(made)} 张 PNG，一览图 {sh.name}）")
    tips(len(made))
    return 0


def tips(n):
    if n in R.COUNTS:
        print(f"凑够 {n} 张了，要上架就跑 pack --in 这个文件夹，出封面、图标、横幅和提交清单")
    else:
        print(f"自己聊天用：发到手机上，长按图片「添加到表情」。上架一套要 {'、'.join(map(str, R.COUNTS))} 张")


def color(s):
    m = re.fullmatch(r"#?([0-9a-fA-F]{6})", s.strip())
    named = {"白": "ffffff", "黑": "111111", "黄": "ffe14d", "粉": "ffd1e0", "蓝": "cfe6ff", "绿": "d6f5d6"}
    if not m and s in named:
        m = re.fullmatch(r"(.*)", named[s])
    if not m:
        raise hk.UserError(f"不认识背景「{s}」，写 透明、白、黄、粉、蓝、绿，或 #ffcc00 这样的颜色")
    h = m[1]
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4)) + (255,)


def ffmpeg():
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"内置的视频工具没有准备好（{e}），请运行 doctor")


def video_frames(p, start, length, fps):
    from PIL import Image
    if not 0.3 <= length <= 6:
        raise hk.UserError("--len 要在 0.3 到 6 秒之间，表情动图一般 1–3 秒")
    td = tempfile.mkdtemp()
    r = subprocess.run([ffmpeg(), "-hide_banner", "-loglevel", "error", "-y", "-ss", f"{start:.2f}", "-t", f"{length:.2f}",
                        "-i", str(p), "-vf", f"fps={fps},scale='min(720,iw)':-2", str(Path(td) / "%03d.png")],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    fs = sorted(Path(td).glob("*.png"))
    if not fs:
        raise hk.UserError(f"从 {p.name} 第 {start} 秒起取不到画面：时间超过视频长度了？{r.stderr.strip()[:120]}")
    ims = []
    for f in fs:
        im = Image.open(f)
        im.load()
        ims.append(im.convert("RGBA"))
    return ims


def tsec(s):
    s = str(s).strip()
    if ":" in s:
        m, x = s.rsplit(":", 1)
        return int(m) * 60 + float(x)
    return float(s)


def bg_of(subj, did_cut, a):
    """动图的底：默认白底；--bg 透明 且抠了图才透明"""
    from PIL import Image
    want = a.bg or "白"
    if want == "透明" and did_cut:
        return subj, True
    base = Image.new("RGBA", subj.size, (255, 255, 255, 255) if want in ("白", "透明") else color(want))
    base.alpha_composite(subj)
    return base, False


def cmd_gif(a):
    spec = style(a)
    src = Path(a.input).expanduser()
    ts = texts(a.text) or [""]
    out = outdir(a, src.stem)
    warn_text(ts)
    fps = a.fps or 10
    if not 2 <= fps <= 20:
        raise hk.UserError("--fps 要在 2 到 20 之间")
    jobs = []  # (名字, [(帧, 毫秒)], 透明)
    if src.is_file() and src.suffix.lower() in R.VIDEO:
        ims = video_frames(src, tsec(a.start or 0), tsec(a.len or 2), fps)
        box, how = square_box(ims[len(ims) // 2], a.crop if a.crop != "全图" else "中间")
        for t in ts:
            cap = Caption(t, spec, a.px, a.color, a.pos)
            fr = []
            for im in ims:
                c = im.crop(box).resize((a.px, a.px))
                cap.draw(c)
                fr.append((c, round(1000 / fps)))
            jobs.append((f"{safe(t) or src.stem}", fr, False, f"视频 {len(ims)} 帧，{how}裁成正方形"))
        if a.effect:
            print("提醒：视频做动图时 --effect 不起作用，动作就是视频本身")
    elif src.is_dir():
        fs = inputs(src)
        if len(fs) < 2:
            raise hk.UserError("文件夹里只有一张图：一张图做动图用 --effect")
        for t in ts:
            fr, did = [], True
            for f in fs:
                subj, cap, did_cut, how = compose(f, t, a, spec, a.cut)
                did = did and did_cut
                fr.append((subj, cap))
            frames = []
            trans = False
            for subj, cap in fr:
                c, trans = bg_of(subj, did, a)
                c = c.copy()
                cap.draw(c)
                frames.append((c, round(1000 / (a.fps or 4))))
            jobs.append((f"{safe(t) or src.name}", frames, trans, f"{len(fs)} 张图轮流放"))
    else:
        f = inputs(src)[0]
        eff = a.effect or ("弹字" if ts[0] else "抖动")
        for t in ts:
            subj, cap, did_cut, how = compose(f, t, a, spec, a.cut)
            trans = (a.bg == "透明") and did_cut
            fr = effect_frames(subj, cap, a.px, did_cut, eff)
            fixed = []
            for c, ms in fr:
                c2, _ = bg_of(c, did_cut, a)
                fixed.append((c2, ms))
            jobs.append((f"{safe(t) or f.stem}-{eff}", fixed, trans, f"{how}，动效「{eff}」" if how else f"动效「{eff}」"))
    made = []
    for i, (name, fr, trans, how) in enumerate(jobs, 1):
        p = hk.new_path(out / f"{len(list(out.glob('*.gif'))) + 1:02d}-{name}.gif")
        size, colors, n = save_gif(fr, p, a.kb, trans)
        made.append(p)
        dur = sum(m for _, m in fr) / 1000
        print(f"  {p.name}  {a.px}×{a.px}  {n} 帧  {dur:.1f} 秒  {size / 1024:.0f} KB（{colors} 色）  {how}"
              + ("，透明底" if trans else ""))
    sh = sheet(made, hk.new_path(out / "一览.jpg"), f"{len(made)} 张动图（一览只显示一帧）")
    print(f"\n✔ 存在 {out}（{len(made)} 张 GIF，一览图 {sh.name}）")
    if any(t for t in ts):
        print("提醒：透明底的动图边缘在深色模式下可能有白边，默认白底更稳")
    tips(len(list(out.glob("*.gif"))))
    return 0


def main_files(folder):
    return [f for f in inputs(folder, (".png", ".gif", ".jpg", ".jpeg", ".webp"))]


def word_of(f):
    m = re.match(r"\d+-(.+)$", re.sub(r"_\d+$", "", f.stem))
    w = m[1] if m else ""
    for e in R.EFFECTS:
        w = w.removesuffix("-" + e)
    return w


def fit_square(im, px):
    from PIL import Image
    box = im.getchannel("A").point(lambda v: 255 if v > 20 else 0).getbbox() or (0, 0, im.width, im.height)
    sub = im.crop(box)
    s = px * 0.92 / max(sub.size)
    sub = sub.resize((max(1, round(sub.width * s)), max(1, round(sub.height * s))), Image.LANCZOS)
    o = Image.new("RGBA", (px, px), (0, 0, 0, 0))
    o.alpha_composite(sub, ((px - sub.width) // 2, (px - sub.height) // 2))
    return o


def cmd_pack(a):
    import shutil
    from PIL import Image, ImageDraw, ImageFilter
    src = Path(a.input).expanduser()
    fs = main_files(src)
    out = Path(a.out).expanduser() if a.out else src / "上架素材"
    (out / "主图").mkdir(parents=True, exist_ok=True)
    (out / "缩略图").mkdir(exist_ok=True)
    ws = texts(a.words)
    if ws and len(ws) != len(fs):
        raise hk.UserError(f"{len(fs)} 张主图、{len(ws)} 个含义词对不上")
    ws = ws or [word_of(f) for f in fs]
    lines, bad = [], 0
    n = len(fs)
    if n not in R.COUNTS:
        lines.append(f"✘ 主图 {n} 张：一套要 8、16 或 24 张")
        bad += 1
    kinds = {f.suffix.lower() for f in fs}
    if ".gif" in kinds and len(kinds) > 1:
        lines.append("⚠ 动图、静图混在一起：一套表情最好全是动图或全是静图")
    for i, (f, w) in enumerate(zip(fs, ws), 1):
        ext = ".gif" if f.suffix.lower() == ".gif" else ".png"
        dst = out / "主图" / f"{i:02d}{ext}"
        im = Image.open(f)
        if ext == ".gif":
            if im.size != (240, 240):
                lines.append(f"✘ {f.name} 是 {im.width}×{im.height}，动图主图要 240×240：用 gif --px 240 重做")
                bad += 1
            shutil.copyfile(f, dst)
        else:
            im = im.convert("RGBA")
            if im.size != (240, 240):
                im = im.resize((240, 240), Image.LANCZOS)
            save_png(im, dst, 500)
        if kbs(dst) > 500:
            lines.append(f"✘ {f.name} {kbs(dst):.0f} KB，超过 500 KB")
            bad += 1
        th = first_frame(dst).resize((120, 120), Image.LANCZOS)
        save_png(th, out / "缩略图" / f"{i:02d}.png", 50)
        if not w:
            lines.append(f"⚠ 第 {i} 张没有含义词：用 --words 按顺序给，一张一个")
        elif vis_len(w) > 4:
            lines.append(f"⚠ 第 {i} 张含义词「{w}」超过 4 个字")
    # 封面、图标
    if a.cover:
        c = load(hk.need_file(a.cover))
        cut = c if has_alpha(c) else (plain_cut(c) or c)
        cover_src = cut
    else:
        cover_src = first_frame(fs[0])
        lines.append("⚠ 封面用的是第 1 张主图（带着字）：封面最好不带字，用 --cover 给一张没字的原图")
    cover = fit_square(cover_src, 240)
    save_png(cover, out / "封面.png", 500)
    icon = fit_square(cover_src, 50)
    save_png(icon, out / "图标.png", 100)
    if not has_alpha(cover):
        lines.append("⚠ 封面、图标不是透明底：给一张纯色背景或透明底的原图更好")
    # 横幅
    spec = find_font(a.font, a.font_file)
    small = cover_src.convert("RGB").resize((8, 8))
    avg = tuple(sum(small.getpixel((x, y))[k] for x in range(8) for y in range(8)) // 64 for k in range(3))
    soft = tuple(int(v * 0.25 + 255 * 0.75) for v in avg)
    ban = Image.new("RGBA", (750, 400), soft + (255,))
    d = ImageDraw.Draw(ban)
    for k in range(6):
        r = 60 + k * 38
        d.ellipse([560 - r, 210 - r, 560 + r, 210 + r], outline=tuple(max(0, v - 12) for v in soft), width=3)
    big = fit_square(cover_src, 360)
    sh = Image.new("RGBA", big.size, (0, 0, 0, 0))
    sh.putalpha(big.getchannel("A").point(lambda v: int(v * 0.25)))
    ban.alpha_composite(sh.filter(ImageFilter.GaussianBlur(8)), (388, 32))
    ban.alpha_composite(big, (380, 20))
    name = a.name or src.name.removeprefix("表情包-")
    size = 64
    while size > 24 and d.textbbox((0, 0), name, font=font(spec, size))[2] > 340:
        size -= 2
    d.text((40, 150), name, font=font(spec, size), fill=(40, 40, 40))
    if ws and any(ws):
        d.text((42, 160 + size), "  ".join(w for w in ws[:4] if w), font=font(spec, 22), fill=(110, 110, 110))
    ban.convert("RGB").save(out / "横幅.jpg", quality=90)
    sheet(sorted((out / "主图").iterdir()), out / "一览.jpg", f"{name}  {n} 张")
    # 清单
    rows = [f"表情名称：{name}", f"主图 {n} 张（{'动态 GIF' if '.gif' in kinds else '静态 PNG'}，240×240）", ""]
    for i, w in enumerate(ws, 1):
        mf = next((out / "主图").glob(f"{i:02d}.*"))
        rows.append(f"  {mf.name:<8} {kbs(mf):>4.0f} KB  含义词：{w or '（没写）'}")
    rows += ["", "其他素材："]
    for k, fn in (("封面", "封面.png"), ("图标", "图标.png"), ("横幅", "横幅.jpg")):
        sp = R.SPEC[k]
        rows.append(f"  {fn:<8} {sp['size'][0]}×{sp['size'][1]}  {kbs(out / fn):.0f} KB  {sp['note']}")
    rows.append(f"  缩略图/  120×120 × {n}  {R.SPEC['缩略图']['note']}")
    rows += ["", "检查："] + (lines or ["✔ 张数、尺寸、大小都符合"])
    rows += ["", "提交前：规格按微信表情开放平台常见要求整理，以平台当时的说明为准；形象要原创或有授权，",
             "明星、动漫、影视截图、别人的照片不能上架；赞赏引导图、致谢图是选填，要的话另做。"]
    (out / "提交清单.txt").write_text("\n".join(rows) + "\n", encoding="utf-8")
    print("\n".join(rows))
    print(f"\n✔ 存在 {out}（主图、缩略图、封面.png、图标.png、横幅.jpg、一览.jpg、提交清单.txt）")
    return 1 if bad else 0


def ahash(im):
    g = im.convert("L").resize((9, 8))
    px = list(g.tobytes())
    return tuple(px[r * 9 + c] > px[r * 9 + c + 1] for r in range(8) for c in range(8))


def cmd_check(a):
    from PIL import Image
    fs = main_files(a.input)
    up = a.for_ == "上架"
    bad = warn = 0
    seen, same = {}, []
    print(f"按{'微信表情开放平台主图' if up else '自己聊天用'}的要求看 {len(fs)} 张：")
    for f in fs:
        msgs = []
        im = Image.open(f)
        nfr = getattr(im, "n_frames", 1)
        size = kbs(f)
        if up:
            if im.size != (240, 240):
                msgs.append(("✘", f"{im.width}×{im.height}，要 240×240"))
            if f.suffix.lower() not in (".gif", ".png"):
                msgs.append(("✘", "要 GIF（动态）或 PNG（静态）"))
            if size > 500:
                msgs.append(("✘", f"{size:.0f} KB，超过 500 KB"))
        else:
            if im.width != im.height:
                msgs.append(("⚠", f"{im.width}×{im.height} 不是正方形，发出去两边会留白"))
            if max(im.size) > 1000:
                msgs.append(("⚠", f"{im.width}×{im.height} 太大了，240–480 就够"))
            if size > R.CHAT["kb"]:
                msgs.append(("⚠", f"{size:.0f} KB，超过 1 MB，加表情可能失败，用 gif --kb 500 重做"))
        if nfr > 1:
            durs = []
            for k in range(nfr):
                im.seek(k)
                durs.append(im.info.get("duration", 100) or 100)
            tot = sum(durs) / 1000
            if tot > 5:
                msgs.append(("⚠", f"{nfr} 帧共 {tot:.1f} 秒，偏长，表情 1–3 秒最好"))
            if im.info.get("loop", None) not in (0,):
                msgs.append(("⚠", "动图不是循环播放"))
            im.seek(0)
        fr = first_frame(f)
        cover = fr.getchannel("A").point(lambda v: 255 if v > 20 else 0).histogram()[255] / (fr.width * fr.height)
        if cover < 0.06:
            msgs.append(("✘" if up else "⚠", "画面几乎是空的"))
        h = ahash(fr.crop((0, 0, fr.width, int(fr.height * 0.66))))
        dup = next((n for n, x in seen.items() if sum(p != q for p, q in zip(h, x)) <= 3), None)
        if dup:
            same.append(f.name)
        seen[f.name] = h
        kind = f"GIF {nfr} 帧" if nfr > 1 else f.suffix[1:].upper()
        head = f"{f.name}：{im.width}×{im.height}，{kind}，{size:.0f} KB"
        if msgs:
            print(f"  {head}")
            for m, t in msgs:
                print(f"    {m} {t}")
        else:
            print(f"  ✔ {head}")
        bad += sum(m == "✘" for m, _ in msgs)
        warn += sum(m == "⚠" for m, _ in msgs)
    if same and up:
        print(f"  ⚠ 有 {len(same) + 1} 张画面差不多、只是字不同：上架审核会嫌单调，最好换换动作和表情")
        warn += 1
    elif same:
        print(f"  （{len(same) + 1} 张用的是同一个画面，自己聊天用没关系）")
    if up and len(fs) not in R.COUNTS:
        print(f"  ✘ 一共 {len(fs)} 张，一套要 8、16 或 24 张")
        bad += 1
    print(f"\n结论：{'有 %d 处要改' % bad if bad else ('可以用' + ('，%d 处可以看情况改' % warn if warn else ''))}")
    if up:
        print("另外要准备：封面 240×240、图标 50×50、横幅 750×400（pack 一次出齐）。形象要原创或有授权。")
    return 1 if bad else 0


def cmd_effects(a):
    print("动效（gif --in 一张图 --effect 名字）：")
    for k, v in R.EFFECTS.items():
        print(f"  {k}：{v}")
    print("字色（--color）：" + "、".join(R.COLORS))
    print("字体（--font）：" + "、".join(f"{v}（{k}）" for k, v in R.FONT_CN.items()))
    print("微信表情开放平台要交的图：")
    for k, v in R.SPEC.items():
        print(f"  {k}：{v['size'][0]}×{v['size'][1]}，{'/'.join(v['fmt']).upper()}，{v['kb']} KB 以内。{v['note']}")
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
        import cv2  # noqa: F401
        print("  能找人脸（照片按脸裁）")
    except Exception:  # noqa: BLE001
        print("  ⚠ 找人脸的组件没装好，照片只能从中间裁")
    try:
        ffmpeg()
        print("  能从视频截动图")
    except hk.UserError:
        print("  ⚠ 视频工具没装好，视频做不了动图（图片照常）")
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


def common(p):
    p.add_argument("--font", default="hei", help="粗黑体、圆体、手写体、楷体")
    p.add_argument("--font-file")
    p.add_argument("--color", default="白字黑边")
    p.add_argument("--pos", default="下", choices=["下", "上"])
    p.add_argument("--px", type=int, default=240)
    p.add_argument("--bg", help="透明、白、黄、粉、蓝、绿，或 #ffcc00")
    p.add_argument("--cut", default="自动", choices=["自动", "纯色", "不抠"])
    p.add_argument("--crop", default="脸", choices=["脸", "中间", "全图"])
    p.add_argument("--text")
    p.add_argument("--out")


def main(argv=None):
    ap = argparse.ArgumentParser(description="表情包：照片变微信表情，加字、动效、上架素材")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("make", help="静态表情 PNG")
    p.add_argument("--in", dest="input", required=True)
    common(p)
    p = sub.add_parser("gif", help="动态表情 GIF")
    p.add_argument("--in", dest="input", required=True)
    p.add_argument("--effect")
    p.add_argument("--start")
    p.add_argument("--len")
    p.add_argument("--fps", type=int)
    p.add_argument("--kb", type=int, default=500)
    common(p)
    p = sub.add_parser("pack", help="出上架素材")
    p.add_argument("--in", dest="input", required=True)
    p.add_argument("--name")
    p.add_argument("--words")
    p.add_argument("--cover")
    p.add_argument("--font", default="hei")
    p.add_argument("--font-file")
    p.add_argument("--out")
    p = sub.add_parser("check", help="检查尺寸、大小、张数")
    p.add_argument("--in", dest="input", required=True)
    p.add_argument("--for", dest="for_", default="上架", choices=["上架", "聊天"])
    sub.add_parser("effects", help="动效、字色、字体、上架规格")
    hk.add_parsers(sub)
    hk.cmd_doctor = doctor
    return hk.run(ap, {"make": cmd_make, "gif": cmd_gif, "pack": cmd_pack, "check": cmd_check,
                       "effects": cmd_effects}, argv)


if __name__ == "__main__":
    sys.exit(main())
