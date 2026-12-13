"""视频封面：大标题排版，B站、抖音、快手、视频号、小红书、YouTube 各平台尺寸一次出齐；从视频里挑清楚的帧当底图；检查字有没有被播放量、时长、按钮挡住，主页裁切后还在不在。"""
from __future__ import annotations

import argparse
import glob
import os
import re
import subprocess
import sys
import tempfile
from pathlib import Path

import hk_route as hk
import cover_rules as R

CJK = re.compile(r"[一-鿿㐀-䶿　-〿＀-￯]")


# ---------- 视频取帧 ----------
def ffmpeg():
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"内置的视频工具没有准备好（{e}），请运行 doctor")


def duration(p):
    r = subprocess.run([ffmpeg(), "-hide_banner", "-i", str(p)], capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    m = re.search(r"Duration:\s*(\d+):(\d+):(\d+(?:\.\d+)?)", r.stderr)
    if not m or not re.search(r"Stream #.*Video:", r.stderr):
        raise hk.UserError(f"读不出 {p.name} 的画面：文件可能坏了，或者不是视频")
    return int(m[1]) * 3600 + int(m[2]) * 60 + float(m[3])


def grab(p, t):
    from PIL import Image
    with tempfile.TemporaryDirectory() as td:
        out = Path(td) / "f.png"
        subprocess.run([ffmpeg(), "-hide_banner", "-loglevel", "error", "-y", "-ss", f"{t:.2f}", "-i", str(p),
                        "-frames:v", "1", str(out)], capture_output=True)
        if not out.exists():
            raise hk.UserError(f"第 {t:.1f} 秒取不到画面（超过视频长度了？）")
        im = Image.open(out)
        im.load()
        return im.convert("RGB")


def score(im):
    """清楚程度：缩小后看边缘多不多；太黑、太亮扣分"""
    import numpy as np
    g = np.asarray(im.convert("L").resize((320, int(320 * im.height / im.width))), dtype=np.float32)
    lap = g[1:-1, 1:-1] * 4 - g[:-2, 1:-1] - g[2:, 1:-1] - g[1:-1, :-2] - g[1:-1, 2:]
    sharp = float(lap.var())
    mean = float(g.mean())
    light = 1.0 if 50 < mean < 210 else 0.4
    return sharp * light, mean


def sample_frames(p, n):
    dur = duration(p)
    if dur < 0.5:
        raise hk.UserError("视频太短，取不了帧")
    a, b = dur * 0.03, dur * 0.97
    ts = [a + (b - a) * (i + 0.5) / n for i in range(n)]
    out = []
    for t in ts:
        im = grab(p, t)
        s, mean = score(im)
        out.append((t, im, s, mean))
    return out, dur


def fmt_t(t):
    return f"{int(t // 60)}:{t % 60:04.1f}" if t >= 60 else f"{t:.1f}秒"


# ---------- 背景 ----------
def load_bg(a):
    """返回 (图片 or None, 说明)"""
    from PIL import Image, ImageOps
    if not a.bg:
        return None, "没给背景图，用渐变底色"
    p = hk.need_file(a.bg)
    ext = p.suffix.lower()
    if ext in R.VIDEO:
        if a.at is not None:
            return grab(p, a.at), f"视频第 {fmt_t(a.at)} 的画面"
        frames, _ = sample_frames(p, 16)
        t, im, s, _ = max(frames, key=lambda x: x[2])
        return im, f"视频里自动挑的最清楚的一帧（第 {fmt_t(t)}；想换就先跑 frames 挑，再用 --at 秒数）"
    if ext == ".heic":
        raise hk.UserError("HEIC 照片读不了：在手机相册里分享成 JPG，或者截个图再用")
    try:
        im = Image.open(p)
        im = ImageOps.exif_transpose(im)
        return im.convert("RGB"), f"图片 {p.name}（{im.width}×{im.height}）"
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"打不开图片 {p.name}：{e}")


def gradient(W, H, top, bottom):
    from PIL import Image
    col = Image.new("RGB", (1, 256))
    for y in range(256):
        k = y / 255
        col.putpixel((0, y), tuple(int(top[i] * (1 - k) + bottom[i] * k) for i in range(3)))
    return col.resize((W, H))


def fit_bg(src, W, H, mode, focus):
    """把背景放进 W×H：裁切（铺满）或模糊铺底（原图完整放中间）"""
    from PIL import Image, ImageFilter
    sr, tr = src.width / src.height, W / H
    if mode == "auto":
        mode = "模糊" if max(sr / tr, tr / sr) > 1.9 else "裁切"
    fx, fy = focus

    def cover(im):
        k = max(W / im.width, H / im.height)
        r = im.resize((max(W, round(im.width * k)), max(H, round(im.height * k))), Image.LANCZOS)
        x = min(max(0, round(r.width * fx - W / 2)), r.width - W)
        y = min(max(0, round(r.height * fy - H / 2)), r.height - H)
        return r.crop((x, y, x + W, y + H))
    if mode == "裁切":
        return cover(src), "裁切铺满"
    base = cover(src).filter(ImageFilter.GaussianBlur(max(W, H) // 40))
    base = Image.blend(base, Image.new("RGB", (W, H), (0, 0, 0)), 0.25)
    k = min(W / src.width, H / src.height)
    fg = src.resize((round(src.width * k), round(src.height * k)), Image.LANCZOS)
    base.paste(fg, ((W - fg.width) // 2, (H - fg.height) // 2))
    return base, "原图完整放中间、上下（或左右）用模糊铺满"


# ---------- 字体 ----------
def find_font(key, file=None):
    """返回 (路径, index, 名字)"""
    from PIL import ImageFont
    if file:
        p = Path(file).expanduser()
        if not p.exists():
            raise hk.UserError(f"找不到字体文件：{file}")
        return str(p), 0, p.stem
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


def get_platforms(s):
    out = []
    for x in re.split(r"[,，、\s]+", (s or "").strip()):
        if not x:
            continue
        k = x.lower().replace("：", ":")
        if x in R.GROUPS or k in R.GROUPS:
            out += R.GROUPS.get(x) or R.GROUPS[k]
        elif x in R.PLATFORMS:
            out.append(x)
        elif k in R.ALIAS:
            out.append(R.ALIAS[k])
        else:
            raise hk.UserError(f"不认识平台「{x}」，写 {'、'.join(R.PLATFORMS)}，或者 全部、竖屏、横屏、B站两张")
    return list(dict.fromkeys(out))


# ---------- 断行 ----------
PUNCT_END = "，。！？、；：,.!?;:)）】」』》…~～"


def vis_len(s):
    return sum(1 if CJK.match(c) else 0.55 for c in s)


def tokens(s):
    toks = re.findall(r"[A-Za-z0-9][A-Za-z0-9.+#%'/-]*|\s+|.", s)
    out = []
    for t in toks:
        if out and (t in PUNCT_END or (len(t) == 1 and t in PUNCT_END)):
            out[-1] += t
        else:
            out.append(t)
    return out


def break_lines(title, maxc):
    """按字数均匀分行，优先在标点、空格处断；行尾的逗号顿号去掉"""
    title = title.strip()
    if re.search(r"[|\n]|\\n", title):
        lines = [x.strip() for x in re.split(r"\s*(?:\||\n|\\n)\s*", title) if x.strip()]
    else:
        toks = tokens(title)
        ws = [vis_len(t) for t in toks]
        total = sum(ws)
        if total <= maxc:
            lines = [title]
        else:
            k = int(-(-total // maxc))
            lines = None
            while lines is None and k <= len(toks):
                lines = split_k(toks, ws, k, maxc, total / k)
                k += 1
            lines = lines or [title]
    return [re.sub(r"[，、；：,;:]+$", "", x).strip() or x for x in lines]


def split_k(toks, ws, k, maxc, target):
    n = len(toks)
    pre = [0.0]
    for w in ws:
        pre.append(pre[-1] + w)
    INF = float("inf")
    best = [[(INF, None)] * (k + 1) for _ in range(n + 1)]
    best[0][0] = (0.0, None)
    for i in range(1, n + 1):
        for j in range(1, k + 1):
            for h in range(j - 1, i):
                c0 = best[h][j - 1][0]
                if c0 == INF:
                    continue
                seg = "".join(toks[h:i]).strip()
                w = vis_len(seg.rstrip("，、；：,;: "))
                if not seg or w > maxc + 0.3:
                    continue
                cost = (w - target) ** 2
                if i < n and (toks[i - 1][-1] in PUNCT_END or toks[i - 1].isspace() or toks[i].isspace()):
                    cost -= 6
                if re.search(r"[，。！？、；：,!?;:]", seg[:-1]):
                    cost += 4
                if re.match(r"[了的地得着过们吗呢吧啊]", seg) and h > 0:
                    cost += 3
                if best[i][j][0] > c0 + cost:
                    best[i][j] = (c0 + cost, h)
    if best[n][k][0] == INF:
        return None
    out, i, j = [], n, k
    while j > 0:
        h = best[i][j][1]
        out.append("".join(toks[h:i]).strip())
        i, j = h, j - 1
    return out[::-1]


# ---------- 排版 ----------
def rect_overlap(a, b):
    return not (a[2] <= b[0] or b[2] <= a[0] or a[3] <= b[1] or b[3] <= a[1])


def zones_px(spec, W, H):
    return [(name, (z[0] * W, z[1] * H, z[2] * W, z[3] * H)) for name, z in spec["zones"]]


def usable(spec, W, H, m):
    l, t, r, b = m, m, W - m, H - m
    if spec.get("crop"):
        c = spec["crop"]
        l, t, r, b = max(l, c[0] * W + m), max(t, c[1] * H + m), min(r, c[2] * W - m), min(b, c[3] * H - m)
    for _, z in zones_px(spec, W, H):
        if z[2] - z[0] >= W * 0.6:
            if z[1] > H / 2:
                b = min(b, z[1] - m * 0.4)
            else:
                t = max(t, z[3] + m * 0.4)
    return l, t, r, b


class Fonts:
    def __init__(self, path, idx):
        self.path, self.idx, self.cache = path, idx, {}

    def get(self, size):
        from PIL import ImageFont
        size = max(8, int(size))
        if size not in self.cache:
            self.cache[size] = ImageFont.truetype(self.path, size, index=self.idx)
        return self.cache[size]


def measure(fonts, text, size):
    return fonts.get(size).getlength(text)


def plan_block(fonts, lines, sub, size, style):
    """标题块的尺寸：(宽, 高, 每行 [(文字, 字号, 行高, 宽)])"""
    lh = 1.34 if style == "色块" else 1.16
    rows = [(x, size, size * lh, measure(fonts, x, size)) for x in lines]
    if sub:
        ss = size * 0.42
        rows.append(("", 0, size * 0.25, 0))
        rows += [(x, ss, ss * (1.5 if style == "色块" else 1.3), measure(fonts, x, ss)) for x in sub]
    pad = size * 0.3 if style == "色块" else size * 0.08
    w = max(r[3] for r in rows) + pad * 2
    h = sum(r[2] for r in rows)
    return w, h, rows


def layout(spec, W, H, fonts, title, sub, tag, a, bg_gray):
    """找字号和位置：放得下、不压在被挡的区域上"""
    m = min(W, H) * 0.05
    l, t, r, b = usable(spec, W, H, m)
    tag_box = None
    if tag:
        ts = min(W, H) * 0.052
        tw, th = measure(fonts, tag, ts) + ts * 1.0, ts * 1.6
        zs = [z for _, z in zones_px(spec, W, H)]
        for x0 in (l, r - tw):
            box = (x0, t, x0 + tw, t + th)
            if not any(rect_overlap(box, z) for z in zs):
                tag_box = (box, ts)
                break
        if not tag_box:
            tag_box = ((l, t + th * 0.9, l + tw, t + th * 1.9), ts)
        t = tag_box[0][3] + ts * 0.5
    portrait = H > W
    area_w = r - l
    maxc = 7 if portrait else 9
    if spec["ratio"] == "4:3":
        maxc = 8
    lines = break_lines(title, maxc)
    sub_lines = break_lines(sub, maxc * 2) if sub else []
    style = a.style
    align = a.align if a.align != "auto" else ("靠左" if style == "杂志" else "居中")
    order = {"上": ["上"], "中": ["中"], "下": ["下"]}.get(a.pos) or (
        ["下", "中", "上"] if style == "底条" else ["上", "中", "下"] if style == "杂志" else ["中", "下", "上"])
    zs = zones_px(spec, W, H)
    cap = min(W, H) * (0.2 if not portrait else 0.16)
    size = cap
    best = None
    while size >= min(W, H) * 0.035:
        bw, bh, rows = plan_block(fonts, lines, sub_lines, size, style)
        extra = size * 0.25 if style == "杂志" else 0
        if bw + extra <= area_w and bh <= (b - t) * (0.6 if style == "底条" else 0.8 if len(lines) < 3 else 0.95):
            cands = []
            x0 = l + extra if align == "靠左" else (l + r - bw) / 2

            def place(y0):
                boxes, y = [], y0
                for text, fs, lh, w in rows:
                    if text:
                        xx = x0 + (bw - w) / 2 if align == "居中" else x0 + (size * 0.3 if style == "色块" else 0)
                        boxes.append((text, fs, (xx, y + (lh - fs * 1.08) / 2, xx + w, y + (lh - fs * 1.08) / 2 + fs * 1.08)))
                    y += lh
                return boxes, [(n, z) for n, z in zs if any(rect_overlap(bx[2], z) for bx in boxes)]
            for pos in order:
                y0 = {"上": t, "中": (t + b - bh) / 2, "下": b - bh}[pos]
                boxes, hit = place(y0)
                if hit:
                    # 被角上的东西挡住：往上（或往下）让开一点再试
                    gap = size * 0.2
                    up = min(z[1] for _, z in hit) - bh - gap
                    down = max(z[3] for _, z in hit) + gap
                    for y1 in ((up, down) if pos != "上" else (down, up)):
                        if t <= y1 <= b - bh:
                            bx2, hit2 = place(y1)
                            if not hit2:
                                y0, boxes, hit = y1, bx2, hit2
                                break
                busy = 0.0
                if bg_gray is not None:
                    import numpy as np
                    g = bg_gray[int(max(0, y0)):int(min(H, y0 + bh)), int(max(0, x0)):int(min(W, x0 + bw))]
                    busy = float(np.std(g)) if g.size else 0.0
                cands.append((len(hit), busy * (1.0 if a.pos == "auto" else 0) + order.index(pos) * 4, pos, x0, y0, bw, bh,
                              boxes, hit))
            c = min(cands, key=lambda x: (x[0], x[1]))
            if c[0] == 0:
                best = (size, c)
                break
            if best is None:
                best = (size, c)
        size *= 0.93
    if best is None:
        raise hk.UserError("标题太长，放不下：删短一点（封面字 12 个以内最好），或者用 | 自己分行")
    size, c = best
    return {"size": size, "pos": c[2], "x": c[3], "y": c[4], "w": c[5], "h": c[6], "boxes": c[7], "hit": c[8],
            "lines": lines, "sub": sub_lines, "tag": tag_box, "align": align, "area": (l, t, r, b)}


# ---------- 画 ----------
def lum(c):
    return 0.299 * c[0] + 0.587 * c[1] + 0.114 * c[2]


def runs(text, hl):
    """按强调词把一行拆成 [(文字, 是否强调)]"""
    if not hl:
        return [(text, False)]
    pat = "|".join(re.escape(x) for x in sorted(hl, key=len, reverse=True))
    out, pos = [], 0
    for mm in re.finditer(pat, text):
        if mm.start() > pos:
            out.append((text[pos:mm.start()], False))
        out.append((mm.group(), True))
        pos = mm.end()
    if pos < len(text):
        out.append((text[pos:], False))
    return out


def draw_line(d, fonts, xy, text, size, fill, acc, hl, stroke=0, stroke_fill=None):
    x, y = xy
    f = fonts.get(size)
    for seg, on in runs(text, hl):
        d.text((x, y), seg, font=f, fill=acc if on else fill, stroke_width=int(stroke),
               stroke_fill=stroke_fill)
        x += f.getlength(seg)


def render(bg, W, H, spec, L, fonts, a):
    from PIL import Image, ImageDraw, ImageFilter
    fill, edge, acc = R.COLORS[a.color]
    hl = [x for x in re.split(r"[,，、\s]+", a.hl or "") if x]
    im = bg.convert("RGBA")
    if a.dim:
        im = Image.alpha_composite(im, Image.new("RGBA", (W, H), (0, 0, 0, int(255 * a.dim / 100))))
    size, style = L["size"], a.style
    top = L["y"]
    # 底条、杂志：先铺一层渐暗
    if style == "底条":
        ov = Image.new("L", (1, H), 0)
        y0 = max(0, int(top - size * 1.2))
        for y in range(y0, H):
            ov.putpixel((0, y), int(200 * min(1, (y - y0) / max(1, size * 1.6))))
        im = Image.composite(Image.new("RGBA", (W, H), (0, 0, 0, 255)), im, ov.resize((W, H)))
    elif style == "杂志":
        ov = Image.new("L", (W, 1), 0)
        x1 = int(L["x"] + L["w"] + size * 1.5)
        for x in range(0, min(W, x1)):
            ov.putpixel((x, 0), int(170 * max(0.0, 1 - x / max(1, x1))))
        im = Image.composite(Image.new("RGBA", (W, H), (0, 0, 0, 255)), im, ov.resize((W, H)))
    # 阴影
    shadow = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    sd = ImageDraw.Draw(shadow)
    layer = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(layer)
    main_n = len(L["lines"])
    for i, (text, fs, box) in enumerate(L["boxes"]):
        is_sub = i >= main_n
        x, y = box[0], box[1]
        f = fonts.get(fs)
        bb = f.getbbox(text)
        y_draw = y - bb[1] + (fs * 1.08 - (bb[3] - bb[1])) / 2
        if style == "描边":
            sw = fs * (0.09 if not is_sub else 0.07)
            off = fs * 0.05
            sd.text((x + off, y_draw + off), text, font=f, fill=(0, 0, 0, 150), stroke_width=int(sw),
                    stroke_fill=(0, 0, 0, 150))
            draw_line(d, fonts, (x, y_draw), text, fs, fill, acc, hl, sw, edge)
        elif style == "色块":
            pad = fs * 0.22
            blk = acc if is_sub else edge
            d.rectangle([x - pad, y - pad * 0.55, x + measure(fonts, text, fs) + pad, y + fs * 1.08 + pad * 0.55],
                        fill=blk)
            tf = fill if not is_sub else ((20, 20, 20) if lum(acc) > 140 else (255, 255, 255))
            ac = acc if not is_sub else tf
            if lum(ac) and abs(lum(ac) - lum(blk)) < 60:
                ac = (255, 255, 255) if lum(blk) < 128 else (20, 20, 20)
            draw_line(d, fonts, (x, y_draw), text, fs, tf, ac, hl)
        else:
            tf = fill if lum(fill) > 128 else (255, 255, 255)
            sd.text((x + fs * 0.03, y_draw + fs * 0.03), text, font=f, fill=(0, 0, 0, 170))
            draw_line(d, fonts, (x, y_draw), text, fs, tf if not is_sub else (235, 235, 235), acc, hl,
                      fs * 0.02, (0, 0, 0))
    if style == "杂志":
        bx = L["x"] - size * 0.25
        d.rectangle([bx, L["y"] + size * 0.1, bx + size * 0.1, L["y"] + size * 1.15 * main_n], fill=acc)
    if L["tag"]:
        (tx0, ty0, tx1, ty1), ts = L["tag"]
        d.rounded_rectangle([tx0, ty0, tx1, ty1], radius=ts * 0.3, fill=acc)
        f = fonts.get(ts)
        bb = f.getbbox(a.tag)
        d.text(((tx0 + tx1) / 2 - (bb[0] + bb[2]) / 2, (ty0 + ty1) / 2 - (bb[1] + bb[3]) / 2), a.tag, font=f,
               fill=(20, 20, 20) if lum(acc) > 140 else (255, 255, 255))
    shadow = shadow.filter(ImageFilter.GaussianBlur(max(2, size * 0.04)))
    im = Image.alpha_composite(im, shadow)
    im = Image.alpha_composite(im, layer)
    return im.convert("RGB")


def preview(im, spec, L, fonts, name):
    """标出会被挡住、裁掉的地方，旁边放一张手机上看到的大小"""
    from PIL import Image, ImageDraw
    W, H = im.size
    k = 900 / H
    pv = im.resize((round(W * k), 900)).convert("RGBA")
    ov = Image.new("RGBA", pv.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(ov)
    lf = fonts.get(22)
    if spec.get("crop"):
        c = spec["crop"]
        cx0, cy0, cx1, cy1 = c[0] * pv.width, c[1] * pv.height, c[2] * pv.width, c[3] * pv.height
        for r in ((0, 0, pv.width, cy0), (0, cy1, pv.width, pv.height)):
            if r[3] - r[1] > 1:
                d.rectangle(r, fill=(0, 0, 0, 150))
                d.text((r[0] + 12, r[1] + 8), "主页、搜索里裁掉", font=lf, fill=(255, 255, 255, 230))
        d.rectangle([cx0, cy0, cx1 - 1, cy1 - 1], outline=(255, 255, 255, 220), width=2)
    for zname, z in spec["zones"]:
        r = (z[0] * pv.width, z[1] * pv.height, z[2] * pv.width, z[3] * pv.height)
        d.rectangle(r, fill=(230, 30, 30, 90), outline=(255, 60, 60, 230), width=2)
        d.text((r[0] + 6, r[1] + 4), zname, font=lf, fill=(255, 255, 255, 240), stroke_width=2,
               stroke_fill=(150, 0, 0, 255))
    if L:
        for _, _, b in L["boxes"]:
            d.rectangle([b[0] * k, b[1] * k, b[2] * k, b[3] * k], outline=(40, 220, 90, 230), width=2)
    pv = Image.alpha_composite(pv, ov).convert("RGB")
    # 手机上的大小：横图约 360 宽，竖图看裁切后的 3:4，约 230 宽
    if spec.get("crop"):
        c = spec["crop"]
        th = im.crop((int(c[0] * W), int(c[1] * H), int(c[2] * W), int(c[3] * H)))
    else:
        th = im
    tw = 360 if th.width > th.height else 230
    th = th.resize((tw, round(th.height * tw / th.width)))
    canvas = Image.new("RGB", (pv.width + tw + 90, max(900, th.height + 120) + 60), (48, 50, 56))
    canvas.paste(pv, (20, 50))
    canvas.paste(th, (pv.width + 60, 110))
    cd = ImageDraw.Draw(canvas)
    hf = fonts.get(26)
    cd.text((20, 12), f"{name}（{W}×{H}）红框会被挡住" + ("，暗的地方主页里看不到" if spec.get("crop") else ""), font=hf,
            fill=(240, 240, 240))
    cd.text((pv.width + 60, 70), "手机上大概这么大", font=hf, fill=(240, 240, 240))
    return canvas


# ---------- 命令 ----------
def safe_name(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s)[:16] or "封面"


def parse_focus(s):
    try:
        x, y = (float(v) for v in re.split(r"[,，\s]+", s.strip()))
    except Exception:  # noqa: BLE001
        raise hk.UserError("--focus 写成 0.5,0.3 这样：左右位置,上下位置（0 到 1，0.5 是正中）")
    return min(1, max(0, x)), min(1, max(0, y))


def cmd_make(a):
    import numpy as np
    title = (a.title or "").strip()
    if not title:
        raise hk.UserError("要写封面大标题：--title \"三天学会剪辑\"（想自己分行就用 | 隔开）")
    if a.color not in R.COLORS:
        raise hk.UserError(f"--color 写 {'、'.join(R.COLORS)} 之一")
    if a.style not in R.STYLES:
        raise hk.UserError(f"--style 写 {'、'.join(R.STYLES)} 之一")
    plats = get_platforms(a.platform)
    if not plats:
        raise hk.UserError("--platform 至少写一个平台")
    a.dim = max(0, min(80, a.dim))
    focus = parse_focus(a.focus)
    src, bg_note = load_bg(a)
    fpath, fidx, fname = find_font(a.font, a.font_file)
    fonts = Fonts(fpath, fidx)
    d = Path(a.out).expanduser() if a.out else Path.cwd() / f"封面-{safe_name(title.replace('|', ''))}"
    d.mkdir(parents=True, exist_ok=True)
    report = [f"封面标题：{title}" + (f"；副标题：{a.sub}" if a.sub else "") + (f"；角标：{a.tag}" if a.tag else ""),
              f"背景：{bg_note}；风格：{a.style}（{R.STYLE_NOTE[a.style]}）；配色：{a.color}；字体：{fname}", ""]
    n_bad = n_warn = 0
    print(f"背景：{bg_note}")
    plain = re.sub(r"\s*\|\s*", "", title)
    if vis_len(plain) > 16:
        msg = f"⚠ 标题 {len(plain)} 个字偏长：封面字最好 12 个以内，完整的话写在视频标题里"
        report.append(msg)
        print(msg)
        n_warn += 1
    for name in plats:
        spec = R.PLATFORMS[name]
        W, H = spec["size"]
        if src is not None:
            bg, fit_note = fit_bg(src, W, H, a.fit, focus)
        else:
            g = R.GRADS[a.color]
            bg, fit_note = gradient(W, H, g[0], g[1]), "渐变底"
        gray = np.asarray(bg.convert("L"), dtype=np.float32)
        L = layout(spec, W, H, fonts, title, (a.sub or "").strip(), (a.tag or "").strip(), a, gray)
        im = render(bg, W, H, spec, L, fonts, a)
        ext = "png" if a.format == "png" else "jpg"
        out = hk.new_path(d / f"{name}-{W}x{H}.{ext}")
        if ext == "jpg":
            im.save(out, quality=92, optimize=True)
        else:
            im.save(out)
        pv = hk.new_path(d / f"预览-{name}.png")
        preview(im, spec, L, fonts, name).save(pv)
        mb = out.stat().st_size / 1024 / 1024
        lines = [f"【{name}】{W}×{H}（{spec['ratio']}）{out.name}，{mb:.1f} MB；背景{fit_note}"]
        lines.append(f"  标题分 {len(L['lines'])} 行：{' / '.join(L['lines'])}；字高 {int(L['size'])} 像素，放在{L['pos']}")
        if L["hit"]:
            for zn, _ in L["hit"]:
                lines.append(f"  ✘ 字压在「{zn}」上，会被挡住：标题删短、换 --pos，或者去掉副标题")
                n_bad += 1
        else:
            lines.append("  ✔ 字没压在播放量、时长、按钮这些地方" + ("，主页裁切后也完整" if spec.get("crop") else ""))
        if L["size"] < min(W, H) * 0.06:
            lines.append("  ⚠ 字偏小，手机上缩略图看不清：标题删短一点")
            n_warn += 1
        if mb > 5:
            lines.append("  ⚠ 文件超过 5 MB，有的平台传不上去：加 --format jpg")
            n_warn += 1
        lines.append(f"  提示：{spec['note']}")
        report += lines + [""]
        print("\n".join(lines))
        print(f"  预览：{pv}")
    rp = hk.new_path(d / "检查.txt")
    rp.write_text("\n".join(report) + "\n", encoding="utf-8")
    print(f"\n✔ 存在 {d}（{len(plats)} 张封面、{len(plats)} 张预览、检查.txt）")
    print("结论：" + (f"有 {n_bad} 处 ✘ 要改" if n_bad else "可以用" + (f"（{n_warn} 处 ⚠ 看情况改）" if n_warn else "")))
    return 1 if n_bad else 0


def cmd_frames(a):
    from PIL import Image, ImageDraw
    p = hk.need_file(a.inp)
    if p.suffix.lower() not in R.VIDEO:
        raise hk.UserError(f"{p.name} 不是视频（支持 {'、'.join(R.VIDEO)}）")
    n = max(4, min(36, a.n))
    frames, dur = sample_frames(p, n)
    d = Path(a.out).expanduser() if a.out else Path.cwd() / f"封面帧-{safe_name(p.stem)}"
    d.mkdir(parents=True, exist_ok=True)
    rank = sorted(range(len(frames)), key=lambda i: -frames[i][2])
    top = set(rank[:3])
    fpath, fidx, _ = find_font("hei")
    fonts = Fonts(fpath, fidx)
    tw = 360
    th = round(tw * frames[0][1].height / frames[0][1].width)
    cols = 4 if th < tw else 6
    rows = -(-len(frames) // cols)
    sheet = Image.new("RGB", (cols * (tw + 12) + 12, rows * (th + 44) + 12), (40, 42, 48))
    sd = ImageDraw.Draw(sheet)
    print(f"视频 {fmt_t(dur)}，均匀取了 {len(frames)} 帧：")
    for i, (t, im, s, mean) in enumerate(frames):
        fp = hk.new_path(d / f"帧{i + 1:02d}-{t:.1f}秒.jpg")
        im.save(fp, quality=92)
        x, y = 12 + (i % cols) * (tw + 12), 12 + (i // cols) * (th + 44)
        sheet.paste(im.resize((tw, th)), (x, y + 32))
        lab = f"#{i + 1}  {fmt_t(t)}" + ("  ★推荐" if i in top else "") + ("  偏暗" if mean <= 50 else "  偏亮" if mean >= 210 else "")
        sd.text((x, y + 2), lab, font=fonts.get(22), fill=(255, 215, 0) if i in top else (230, 230, 230))
    sp = hk.new_path(d / "全部帧一览.jpg")
    sheet.save(sp, quality=90)
    for i in rank[:3]:
        t = frames[i][0]
        print(f"  ★ #{i + 1} 第 {fmt_t(t)}（画面最清楚的几张之一）→ --at {t:.1f}")
    print(f"一览图：{sp}\n单张：{d}")
    print("挑好以后：make --bg 视频 --at 秒数，或者 --bg 帧xx.jpg。人脸清楚、表情明显、背景干净的帧做封面最好。")
    return 0


def cmd_check(a):
    from PIL import Image, ImageOps
    p = hk.need_file(a.inp)
    try:
        im = ImageOps.exif_transpose(Image.open(p)).convert("RGB")
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"打不开图片 {p.name}：{e}")
    plats = get_platforms(a.platform)
    fpath, fidx, _ = find_font("hei")
    fonts = Fonts(fpath, fidx)
    d = Path(a.out).expanduser() if a.out else p.parent
    mb = p.stat().st_size / 1024 / 1024
    print(f"{p.name}：{im.width}×{im.height}，{mb:.1f} MB")
    for name in plats:
        spec = R.PLATFORMS[name]
        W, H = spec["size"]
        r0, r1 = im.width / im.height, W / H
        print(f"【{name}】要 {W}×{H}（{spec['ratio']}）")
        if abs(r0 / r1 - 1) > 0.03:
            cut = "左右" if r0 > r1 else "上下"
            print(f"  ⚠ 比例不对，平台会裁掉{cut}，或者两边留黑边：用 make --bg {p.name} 重新排一张")
        else:
            print("  ✔ 比例对")
        if im.width < W * 0.6:
            print(f"  ⚠ 分辨率低（宽 {im.width}，建议 {W}），手机上会糊")
        fit, _ = fit_bg(im, W, H, "裁切", (0.5, 0.5))
        pv = hk.new_path(d / f"预览-{name}-{safe_name(p.stem)}.png")
        preview(fit, spec, None, fonts, name).save(pv)
        print(f"  看预览：{pv}（字别落在红框里" + ("、也别在暗的地方" if spec.get("crop") else "") + "）")
    return 0


def cmd_platforms(a):
    print("平台         尺寸          比例   会挡住 / 裁掉的地方")
    for k, s in R.PLATFORMS.items():
        z = "、".join(n for n, _ in s["zones"]) + ("；主页只显示中间 3:4" if s.get("crop") else "")
        print(f"{k:<8}  {s['size'][0]}×{s['size'][1]:<6}  {s['ratio']:<5}  {z}")
        print(f"          {s['note']}")
    print("\n一组写法：全部、竖屏（" + "、".join(R.GROUPS['竖屏']) + "）、横屏（" + "、".join(R.GROUPS['横屏']) + "）、B站两张")
    print("尺寸是常用的推荐值，平台改版时以上传页为准。")
    return 0


def doctor():
    import platform
    import PIL
    print(f"Python {platform.python_version()}（{platform.system()}），Pillow {PIL.__version__}")
    try:
        import numpy
        print(f"  numpy {numpy.__version__}")
    except ImportError:
        print("  ✘ 缺 numpy")
    try:
        print(f"  视频取帧工具：{'有' if Path(ffmpeg()).exists() else '没有'}")
    except hk.UserError as e:
        print(f"  ✘ {e}")
    for k in R.FONTS:
        try:
            p, i, n = find_font(k)
            print(f"  {R.FONT_CN[k]}（--font {k}）：" + ("有" if n == R.FONT_CN[k] else f"没有，会用{n}代替"))
        except hk.UserError:
            print(f"  {R.FONT_CN[k]}（--font {k}）：没有")
    print("本技能不联网、不用 Key。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="cover.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("make", help="排大标题，出各平台封面和预览")
    c.add_argument("--title", required=True, help="封面大标题，用 | 自己分行")
    c.add_argument("--sub", help="副标题（小一号）")
    c.add_argument("--tag", help="角标，比如 第3期、保姆级、合集")
    c.add_argument("--hl", help="要换颜色强调的词，几个用逗号隔开")
    c.add_argument("--bg", help="背景：图片或视频（视频自动挑最清楚的一帧）")
    c.add_argument("--at", type=float, help="背景是视频时，取第几秒")
    c.add_argument("--platform", default="B站,抖音,小红书", help="B站、B站4比3、抖音、快手、视频号、小红书、YouTube、西瓜；全部、竖屏、横屏、B站两张")
    c.add_argument("--style", default="描边", help="、".join(R.STYLES))
    c.add_argument("--color", default="黄黑", help="、".join(R.COLORS))
    c.add_argument("--pos", default="auto", choices=["auto", "上", "中", "下"])
    c.add_argument("--align", default="auto", choices=["auto", "居中", "靠左"])
    c.add_argument("--fit", default="auto", choices=["auto", "裁切", "模糊"], help="背景比例和封面不一样时：裁切铺满，或者原图放中间、四周模糊")
    c.add_argument("--focus", default="0.5,0.5", help="裁切时保留哪里：左右,上下（0 到 1），人在左边就写 0.3,0.5")
    c.add_argument("--dim", type=int, default=0, help="背景压暗 0 到 80（%%）")
    c.add_argument("--font", default="hei", choices=tuple(R.FONTS))
    c.add_argument("--font-file")
    c.add_argument("--format", default="jpg", choices=["jpg", "png"])
    c.add_argument("--out")
    c = s.add_parser("frames", help="从视频里均匀取帧，标出最清楚的几张")
    c.add_argument("--in", dest="inp", required=True)
    c.add_argument("--n", type=int, default=12)
    c.add_argument("--out")
    c = s.add_parser("check", help="检查做好的封面：比例、清晰度，出遮挡预览")
    c.add_argument("--in", dest="inp", required=True)
    c.add_argument("--platform", default="B站,抖音,小红书")
    c.add_argument("--out")
    s.add_parser("platforms", help="各平台尺寸和会被挡住的地方")
    return hk.run(p, {"make": cmd_make, "frames": cmd_frames, "check": cmd_check, "platforms": cmd_platforms}, argv)


if __name__ == "__main__":
    sys.exit(main())
