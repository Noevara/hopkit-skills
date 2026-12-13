"""四格漫画·条漫排版：按分镜脚本把图片排成四格、宫格或条漫，自动加对话气泡（说、想、喊、小声）、旁白框、音效字，
气泡自动避开人脸和画面上复杂的地方；出 PNG、PDF，条漫另出切片；没图的格子出分镜草稿，另出给 AI 画图的提示词；
核对每格字数、气泡数、气泡挡脸、图太小、裁掉多少、角色名写错、卡通形象。本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import csv
import math
import os
import re
import sys
from pathlib import Path

import hk_route as hk
import comic_rules as R

IMG_EXT = (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif", ".tif", ".tiff")
INK = (25, 25, 25)
CUSTOM = {"font": None}
_font, _path = {}, {}


# ---------------------------------------------------------------- 字体

def font_dirs():
    home = Path.home()
    win = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    local = Path(os.environ.get("LOCALAPPDATA", str(home))) / "Microsoft" / "Windows" / "Fonts"
    return [Path("/System/Library/Fonts"), Path("/Library/Fonts"), home / "Library" / "Fonts", win, local,
            Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), home / ".local" / "share" / "fonts", home / ".fonts"]


def find_font():
    if "f" in _path:
        return _path["f"]
    if CUSTOM["font"]:
        f = Path(CUSTOM["font"]).expanduser()
        if not f.exists():
            raise hk.UserError(f"字体文件不存在：{f}")
        _path["f"] = (str(f), 0)
        return _path["f"]
    files = []
    for d in font_dirs():
        if d.is_dir():
            try:
                files += [p for p in d.rglob("*") if p.suffix.lower() in (".ttf", ".ttc", ".otf")]
            except OSError:
                pass
    for pat in R.FONTS:
        for p in sorted(files, key=lambda x: x.name):
            if re.search(pat, p.name):
                idx = 2 if ("NotoSansCJK" in p.name and p.suffix.lower() == ".ttc") else 0
                _path["f"] = (str(p), idx)
                return _path["f"]
    _path["f"] = None
    return None


def font(px):
    from PIL import ImageFont
    key = max(8, int(px))
    if key not in _font:
        hit = find_font()
        if not hit:
            raise hk.UserError("电脑上没找到中文字体，用 --font 指定一个 .ttf / .ttc / .otf 字体文件")
        _font[key] = ImageFont.truetype(hit[0], key, index=hit[1])
    return _font[key]


# ---------------------------------------------------------------- 读脚本

def fmt_of(s):
    s = str(s or "四格").strip()
    s = R.FORMAT_ALIAS.get(s, s)
    if s not in R.FORMATS:
        raise hk.UserError(f"格式写 {'、'.join(R.FORMATS)}（不认识「{s}」）")
    return s


def natural(p):
    return [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", Path(p).name)]


def folder_images(d):
    d = Path(d).expanduser()
    if not d.is_dir():
        raise hk.UserError(f"找不到图片文件夹：{d}")
    return sorted((p for p in d.iterdir() if p.suffix.lower() in IMG_EXT and not p.name.startswith(".")), key=natural)


def parse_cast(s):
    """角色：小明=戴眼镜的男孩；妈妈=短发、围裙  →  {名字: 样子}"""
    cast, s = {}, s or ""
    if not re.search(r"[=＝]", s):
        return {n: "" for n in re.split(r"[，,、；;\s]+", s) if n}
    for part in re.split(r"[；;]", s):
        m = re.match(r"^\s*([^=＝]+?)\s*[=＝](.*)$", part)
        if m:
            cast[m[1]] = m[2].strip()
        else:
            for n in re.split(r"[，,、\s]+", part):
                if n:
                    cast.setdefault(n, "")
    return cast


def parse_tag(tag):
    """（左，喊）→ side, place, kind"""
    side = place = None
    kind = "say"
    for t in re.split(r"[，,、\s/]+", tag or ""):
        if not t:
            continue
        if t in R.SIDES:
            side = t
        elif t in R.PLACES:
            place = R.PLACES[t]
        elif t in R.KINDS:
            kind = R.KINDS[t]
        elif len(t) == 2 and t[0] in R.PLACES and t[1] in R.SIDES:
            place, side = R.PLACES[t[0]], t[1]
        elif len(t) == 2 and t[0] in R.SIDES and t[1] in R.PLACES:
            side, place = t[0], R.PLACES[t[1]]
    return side, place, kind


LINE = re.compile(r"^([^\s：:（(）)]{1,10})\s*(?:[（(]([^）)]*)[）)])?\s*[：:]\s*(.*)$")


def parse_panel(lines):
    pn = {"img": "", "desc": "", "narr": [], "sfx": [], "lines": [], "order": len(lines)}
    keys = "|".join(sorted(R.PANEL_KEYS, key=len, reverse=True))
    for x in lines:
        x = x.strip()
        if not x or re.match(r"^#+\s", x):
            continue
        m = re.match(rf"^({keys})\s*(?:[（(]([^）)]*)[）)])?\s*[：:]\s*(.*)$", x)
        if m:
            k, val = R.PANEL_KEYS[m[1]], m[3].strip()
            if k in ("img", "desc"):
                pn[k] = val
            elif val:
                side, place, _ = parse_tag(m[2])
                pn[k].append({"text": val, "place": place or ("bottom" if k == "narr" and pn["lines"] else "top"),
                              "side": side})
            continue
        m = LINE.match(x)
        if m and m[3].strip():
            side, place, kind = parse_tag(m[2])
            pn["lines"].append({"who": m[1], "text": m[3].strip(), "kind": kind, "side": side, "place": place})
        elif m:
            continue
        else:
            pn["narr"].append({"text": x, "place": "top" if not pn["lines"] else "bottom", "side": None})
    return pn


def split_chunks(body):
    sep = re.compile(r"^\s*(-{3,}|={3,}|第\s*[0-9一二三四五六七八九十百]+\s*[格页话幕]\s*[：:]?\s*)$")
    if any(sep.match(x) for x in body):
        chunks, cur = [], []
        for x in body:
            if sep.match(x):
                chunks.append(cur)
                cur = []
            else:
                cur.append(x)
        chunks.append(cur)
    else:
        chunks, cur = [], []
        for x in body:
            if x.strip():
                cur.append(x)
            elif cur:
                chunks.append(cur)
                cur = []
        chunks.append(cur)
    return [c for c in chunks if any(x.strip() for x in c)]


def parse_txt(text):
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    meta, i = {}, 0
    keys = "|".join(sorted(R.META, key=len, reverse=True))
    while i < len(lines):
        ln = lines[i].strip()
        m = re.match(rf"^({keys})\s*[：:]\s*(.*)$", ln)
        if m and R.META[m[1]] not in meta:
            meta[R.META[m[1]]] = m[2].strip()
        elif ln.startswith("# ") and "title" not in meta:
            meta["title"] = ln[2:].strip()
        elif ln:
            break
        i += 1
    panels = [parse_panel(c) for c in split_chunks(lines[i:])]
    return meta, [p for p in panels if p["img"] or p["desc"] or p["lines"] or p["narr"] or p["sfx"]]


def parse_table(f):
    if f.suffix.lower() == ".xlsx":
        import openpyxl
        ws = openpyxl.load_workbook(f, data_only=True).active
        rows = [[("" if c is None else str(c).strip()) for c in r] for r in ws.iter_rows(values_only=True)]
    else:
        with open(f, encoding="utf-8-sig", newline="") as fh:
            rows = [[c.strip() for c in r] for r in csv.reader(fh)]
    rows = [r for r in rows if any(r)]
    if not rows:
        raise hk.UserError(f"{f.name} 是空的")
    col = {}
    for i, h in enumerate(rows[0]):
        for key, words in (("img", ("图片", "图")), ("desc", ("画面", "描述")), ("narr", ("旁白", "字幕")),
                           ("lines", ("台词", "对话", "对白")), ("sfx", ("音效", "拟声"))):
            if key not in col and any(w in h for w in words):
                col[key] = i
    if "lines" not in col and "img" not in col:
        raise hk.UserError(f"{f.name} 第一行要有表头：图片、画面、旁白、台词、音效（台词一格写多行：小明：……）")
    panels = []
    for r in rows[1:]:
        g = lambda k: (r[col[k]].replace("\\n", "\n").strip() if k in col and col[k] < len(r) else "")
        src = []
        if g("img"):
            src.append("图：" + g("img"))
        if g("desc"):
            src.append("画面：" + g("desc").replace("\n", " "))
        src += ["旁白：" + x for x in g("narr").split("\n") if x.strip()]
        src += [x for x in g("lines").split("\n") if x.strip()]
        src += ["音效：" + x for x in g("sfx").split("\n") if x.strip()]
        if src:
            panels.append(parse_panel(src))
    return {}, panels


def resolve(p, base):
    if not p:
        return None
    q = Path(p).expanduser()
    return q if q.is_absolute() else (base / q)


def load(a):
    meta, panels, base = {}, [], Path.cwd()
    if a.script:
        f = hk.need_file(a.script, ".txt", ".md", ".docx", ".xlsx", ".csv")
        base = f.parent
        meta, panels = parse_table(f) if f.suffix.lower() in (".xlsx", ".csv") else parse_txt(hk.read_text(f))
    imgs = folder_images(a.images) if getattr(a, "images", None) else []
    if imgs:
        if not panels:
            panels = [parse_panel(["图：" + str(p)]) for p in imgs]
        elif not any(p["img"] for p in panels):
            for pn, p in zip(panels, imgs):
                pn["img"] = str(p)
    if not panels:
        raise hk.UserError("没有内容：给一个分镜脚本（照 sample 的写法），或者用 --images 给一个图片文件夹")
    for k in ("title", "author"):
        if getattr(a, k, None):
            meta[k] = getattr(a, k)
    if getattr(a, "format", None):
        meta["format"] = a.format
    meta["format"] = fmt_of(meta.get("format"))
    meta["cast_map"] = parse_cast(meta.get("cast", ""))
    for pn in panels:
        pn["img_path"] = resolve(pn["img"], base)
    return meta, panels


# ---------------------------------------------------------------- 排字

def clean(s):
    return re.sub(r"\s+", " ", str(s or "")).strip()


def count(s):
    return len(re.sub(r"[\s，。！？、；：“”‘’（）《》…—,.!?;:'\"()~～-]", "", s or ""))


def wrap(text, px, max_w):
    """按字宽断行；英文单词不拆，句号逗号不放行首。"""
    f = font(px)
    toks = re.findall(r"[A-Za-z0-9][A-Za-z0-9'’.%-]*|\s+|.", clean(text))
    lines, cur = [], ""
    for t in toks:
        if t.isspace():
            t = " "
        if cur and f.getlength(cur + t) > max_w and not t.isspace():
            if t in R.NO_LINE_START and len(cur) > 1:
                lines.append(cur[:-1])
                cur = cur[-1] + t
            else:
                lines.append(cur.rstrip())
                cur = t
        else:
            cur += t
    if cur.strip():
        lines.append(cur.strip())
    return lines or [""]


def block_size(lines, px, lh=1.3):
    f = font(px)
    return max(f.getlength(x) for x in lines), px * lh * len(lines)


def bubble_lines(text, px, max_w):
    """气泡里的字排成接近 1.6:1 的块。"""
    f = font(px)
    total = f.getlength(clean(text))
    best = None
    for k in range(1, 12):
        w = min(max_w, max(px * 2.2, total / k + px))
        lines = wrap(text, px, w)
        bw, bh = block_size(lines, px)
        score = abs(math.log(max(bw, 1) / max(bh, 1) / 1.6)) + (0 if bw <= max_w else 9)
        if len(lines) > 1 and count(lines[-1]) < 3:
            score += 1.5
        if len(lines) == 1 and total <= px * 10:
            score -= 1
        if best is None or score < best[0]:
            best = (score, lines)
        if len(lines) >= 8:
            break
    return best[1]


def draw_lines(d, lines, px, cx, top, color=INK, lh=1.3, align="center", left=None, stroke=0, stroke_fill=None):
    f = font(px)
    for i, ln in enumerate(lines):
        y = top + i * px * lh + px * lh / 2
        if align == "center":
            d.text((cx, y), ln, font=f, fill=color, anchor="mm", stroke_width=stroke, stroke_fill=stroke_fill)
        else:
            d.text((left, y), ln, font=f, fill=color, anchor="lm", stroke_width=stroke, stroke_fill=stroke_fill)


# ---------------------------------------------------------------- 一格

SS = 2  # 先按 2 倍画再缩小，边缘不起锯齿


class Lay:
    def __init__(self, fmt, bw=False):
        self.fmt = fmt
        c = R.FORMATS[fmt]
        self.page_w, self.per, self.cols, self.ratio = c["page_w"], c["per_page"], c["cols"], c["ratio"]
        self.margin, self.gap, self.title_h = c["margin"], c["gap"], c["title"]
        self.pw = (self.page_w - 2 * self.margin - (self.cols - 1) * self.gap) // self.cols
        self.px = round(self.page_w * (0.03 if fmt == "条漫" else 0.028))
        self.lw = 4 if fmt != "条漫" else 3
        self.bw = bw


def open_img(p):
    from PIL import Image, ImageOps
    im = Image.open(p)
    im = ImageOps.exif_transpose(im)
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        bg = Image.new("RGBA", im.size, (255, 255, 255, 255))
        bg.alpha_composite(im)
        im = bg
    return im.convert("RGB")


def panel_h(lay, pn):
    if lay.fmt != "条漫":
        return round(lay.pw * lay.ratio)
    p = pn.get("img_path")
    if p and Path(p).exists():
        try:
            from PIL import Image
            with Image.open(p) as im:
                w, h = im.size
            return round(lay.pw * min(2.2, max(0.45, h / w)))
        except OSError:
            pass
    return round(lay.pw * lay.ratio)


def faces_of(img):
    """返回人脸框（含头发留的边）；没装 OpenCV 就空。"""
    try:
        import cv2
        import numpy as np
    except ImportError:
        return []
    g = cv2.cvtColor(np.asarray(img), cv2.COLOR_RGB2GRAY)
    k = 640 / max(g.shape)
    small = cv2.resize(g, None, fx=k, fy=k) if k < 1 else g
    k = min(k, 1)
    out = []
    for name in ("haarcascade_frontalface_default.xml", "haarcascade_profileface.xml"):
        cas = cv2.CascadeClassifier(os.path.join(cv2.data.haarcascades, name))
        if cas.empty():
            continue
        mn = max(18, int(min(small.shape) * 0.07))
        for (x, y, w, h) in cas.detectMultiScale(small, 1.1, 6, minSize=(mn, mn)):
            out.append((x / k - w / k * 0.15, y / k - h / k * 0.3, (x + w) / k + w / k * 0.15, (y + h) / k + h / k * 0.1))
    keep = []
    for f in sorted(out, key=lambda r: -(r[2] - r[0])):
        if all(inter(f, g2) < 0.4 * area(f) for g2 in keep):
            keep.append(f)
    return keep


def area(r):
    return max(0, r[2] - r[0]) * max(0, r[3] - r[1])


def inter(a, b):
    return max(0, min(a[2], b[2]) - max(a[0], b[0])) * max(0, min(a[3], b[3]) - max(a[1], b[1]))


class Busy:
    """画面哪里复杂：边缘多的地方不放气泡。"""

    def __init__(self, img):
        import numpy as np
        from PIL import ImageFilter
        self.W, self.H = img.size
        g = img.convert("L").resize((max(1, self.W // 4), max(1, self.H // 4))).filter(ImageFilter.FIND_EDGES)
        a = (np.asarray(g, dtype="float64") > 40).astype("float64")
        self.ii = np.pad(a.cumsum(0).cumsum(1), ((1, 0), (1, 0)))

    def at(self, r):
        x0, y0 = max(0, int(r[0] / 4)), max(0, int(r[1] / 4))
        x1, y1 = min(self.ii.shape[1] - 1, int(r[2] / 4)), min(self.ii.shape[0] - 1, int(r[3] / 4))
        if x1 <= x0 or y1 <= y0:
            return 0.0
        s = self.ii[y1, x1] - self.ii[y0, x1] - self.ii[y1, x0] + self.ii[y0, x0]
        return float(s) / ((x1 - x0) * (y1 - y0))


def base_image(lay, pn, idx, W, H, info):
    from PIL import Image, ImageDraw
    p = pn.get("img_path")
    if p and Path(p).exists():
        try:
            im = open_img(p)
        except OSError:
            info["missing"] = f"{Path(p).name} 打不开"
            im = None
        if im is not None:
            iw, ih = im.size
            info["src"] = (iw, ih)
            k = max(W / iw, H / ih)
            info["up"] = k
            info["crop"] = 1 - (W * H) / (iw * k * ih * k)
            cw, ch = W / k, H / k
            x0, y0 = (iw - cw) / 2, (ih - ch) / 2
            if info["crop"] > 0.02:
                fs = faces_of(im)
                if fs:  # 有脸就按脸裁：横向以脸为中心，竖向把头顶留在上面
                    fx = sum((f[0] + f[2]) / 2 for f in fs) / len(fs)
                    x0 = fx - cw / 2
                    y0 = min(f[1] for f in fs) - ch * 0.12
            x0, y0 = min(max(0, x0), iw - cw), min(max(0, y0), ih - ch)
            box = (max(0, x0), max(0, y0), min(iw, x0 + cw), min(ih, y0 + ch))
            im = im.resize((W * SS, H * SS), Image.LANCZOS, box=box)
            if lay.bw:
                im = im.convert("L").convert("RGB")
            return im, True
    elif p:
        info["missing"] = pn["img"]
    im = Image.new("RGB", (W * SS, H * SS), (246, 246, 244))
    d = ImageDraw.Draw(im)
    px = lay.px * SS
    d.text((W * SS / 2, H * SS * 0.6), f"第 {idx} 格", font=font(px * 1.1), fill=(170, 170, 170), anchor="mm")
    if pn["desc"]:
        lines = wrap("画面：" + pn["desc"], px * 0.85, W * SS * 0.8)
        draw_lines(d, lines[:4], px * 0.85, W * SS / 2, H * SS * 0.68, color=(150, 150, 150))
    return im, False


def side_x(line, order):
    if line["side"]:
        return R.SIDES[line["side"]]
    n = order.get(line["who"], 0)
    return (0.24, 0.76, 0.5)[n % 3]


def bubble_geom(lay, text, kind, W, H):
    px = lay.px * (1.08 if kind == "shout" else 1)
    for k in (1, 0.88, 0.76, 0.66):
        p = px * k
        lines = bubble_lines(text, p, max(lay.pw * 0.44, p * 9))
        tw, th = block_size(lines, p)
        rx, ry = tw / 2 * 1.2 + p * 0.75, th / 2 * 1.25 + p * 0.65
        if kind == "shout":
            rx, ry = rx * 1.14, ry * 1.2
        if kind == "think":
            rx, ry = rx * 1.08, ry * 1.12
        if 2 * rx <= W * 0.92 and 2 * ry <= H * 0.8:
            return p, lines, rx, ry, False
    return p, lines, min(rx, W * 0.46), min(ry, H * 0.42), True


def place(W, H, w, h, busy, faces, taken, pref_x, pref_y, prev, order_pen=True):
    best = None
    pad = max(10, W * 0.02)
    xs = [pad + (W - w - 2 * pad) * i / 14 for i in range(15)] if W - w > 2 * pad else [(W - w) / 2]
    ys = [pad + (H - h - 2 * pad) * i / 12 for i in range(13)] if H - h > 2 * pad else [(H - h) / 2]
    for x in xs:
        for y in ys:
            r = (x, y, x + w, y + h)
            face = sum(inter(r, f) / max(1, area(f)) for f in faces)
            over = sum(inter(r, t) for t in taken) / max(1, area(r))
            cx, cy = x + w / 2, y + h / 2
            c = 5000 * face + 4000 * over + (500 * busy.at(r) if busy else 0)
            c += 260 * abs(cx / W - pref_x) + 300 * abs(cy / H - pref_y)
            if prev and order_pen and cx < prev[0] - 0.1 * W and cy < prev[1] + 0.12 * H:
                c += 450
            if best is None or c < best[0]:
                best = (c, r, face, over)
    return best


def tail_tip(r, target, H):
    cx, cy = (r[0] + r[2]) / 2, (r[1] + r[3]) / 2
    dx, dy = target[0] - cx, target[1] - cy
    dist = math.hypot(dx, dy) or 1
    rx, ry = (r[2] - r[0]) / 2, (r[3] - r[1]) / 2
    edge = 1 / math.sqrt((dx / dist / rx) ** 2 + (dy / dist / ry) ** 2)
    ln = max(H * 0.045, min(dist - edge - H * 0.05, H * 0.1))
    return cx + dx / dist * (edge + ln), cy + dy / dist * (edge + ln)


def ell_pt(cx, cy, rx, ry, th, k=1.0):
    return cx + rx * k * math.cos(th), cy + ry * k * math.sin(th)


def draw_bubble(d, r, tip, kind, lw):
    """r、tip 是 2 倍坐标。"""
    cx, cy = (r[0] + r[2]) / 2, (r[1] + r[3]) / 2
    rx, ry = (r[2] - r[0]) / 2, (r[3] - r[1]) / 2
    th = math.atan2((tip[1] - cy) / ry, (tip[0] - cx) / rx)
    B, Wt = INK, (255, 255, 255)
    if kind == "think":
        n = 14
        bumps = []
        for i in range(n):
            a = 2 * math.pi * i / n
            bx, by = ell_pt(cx, cy, rx * 0.86, ry * 0.8, a)
            rr = min(rx, ry) * 0.36
            bumps.append((bx, by, rr))
        for bx, by, rr in bumps:
            d.ellipse((bx - rr - lw, by - rr - lw, bx + rr + lw, by + rr + lw), fill=B)
        d.ellipse((cx - rx * 0.86 - lw, cy - ry * 0.8 - lw, cx + rx * 0.86 + lw, cy + ry * 0.8 + lw), fill=B)
        for bx, by, rr in bumps:
            d.ellipse((bx - rr, by - rr, bx + rr, by + rr), fill=Wt)
        d.ellipse((cx - rx * 0.86, cy - ry * 0.8, cx + rx * 0.86, cy + ry * 0.8), fill=Wt)
        ex, ey = ell_pt(cx, cy, rx, ry, th, 1.02)
        for j, k in enumerate((0.25, 0.55, 0.85)):
            x, y = ex + (tip[0] - ex) * k, ey + (tip[1] - ey) * k
            rr = min(rx, ry) * (0.16 - j * 0.04)
            d.ellipse((x - rr - lw, y - rr - lw, x + rr + lw, y + rr + lw), fill=B)
            d.ellipse((x - rr, y - rr, x + rr, y + rr), fill=Wt)
        return
    if kind == "shout":
        n = 22
        outer = []
        for i in range(2 * n):
            a = math.pi * i / n
            k = 1.0 if i % 2 == 0 else 0.82
            outer.append((a, k))
        poly = [ell_pt(cx, cy, rx, ry, a, k) for a, k in outer]
        big = [ell_pt(cx, cy, rx + lw * 1.4, ry + lw * 1.4, a, k) for a, k in outer]
        d.polygon(big, fill=B)
        b1, b2 = ell_pt(cx, cy, rx, ry, th - 0.2, 0.72), ell_pt(cx, cy, rx, ry, th + 0.2, 0.72)
        d.line([b1, tip, b2], fill=B, width=int(lw * 2.4), joint="curve")
        d.polygon(poly, fill=Wt)
        d.polygon([b1, tip, b2], fill=Wt)
        return
    wl = lw if kind != "whisper" else max(2, lw // 2)
    b1, b2 = ell_pt(cx, cy, rx, ry, th - 0.2, 0.8), ell_pt(cx, cy, rx, ry, th + 0.2, 0.8)
    if kind != "whisper":
        d.ellipse((r[0] - wl, r[1] - wl, r[2] + wl, r[3] + wl), fill=B)
    d.line([b1, tip, b2], fill=B, width=int(wl * 2.2), joint="curve")
    d.ellipse(r, fill=Wt)
    d.polygon([b1, tip, b2], fill=Wt)
    if kind == "whisper":
        for i in range(0, 360, 10):
            d.arc(r, i, i + 6, fill=B, width=wl)


def draw_sfx(img, text, r, px):
    from PIL import Image, ImageDraw
    f = font(px)
    w = int(f.getlength(text) + px)
    lay = Image.new("RGBA", (w, int(px * 1.6)), (0, 0, 0, 0))
    ImageDraw.Draw(lay).text((w / 2, px * 0.8), text, font=f, fill=(232, 68, 40, 255), anchor="mm",
                             stroke_width=max(3, int(px * 0.12)), stroke_fill=(255, 255, 255, 255))
    lay = lay.rotate(8, expand=True, resample=Image.BICUBIC)
    x = int((r[0] + r[2]) / 2 - lay.width / 2)
    y = int((r[1] + r[3]) / 2 - lay.height / 2)
    img.paste(lay, (x, y), lay)


def render_panel(lay, pn, idx, W, H, order, faces_map):
    from PIL import Image, ImageDraw
    info = {"bubbles": [], "face_hits": 0, "faces": 0}
    big, has_img = base_image(lay, pn, idx, W, H, info)
    small = big.resize((W, H), Image.BILINEAR)
    faces = faces_of(small) if has_img else []
    info["faces"] = len(faces)
    busy = Busy(small)
    d = ImageDraw.Draw(big)
    taken, prev, lw = [], None, lay.lw * SS
    # 旁白：上面的贴左上角，下面的贴右下角
    for where in ("top", "bottom"):
        items = [n for n in pn["narr"] if n["place"] == where]
        if not items:
            continue
        p = lay.px * 0.86
        lines = []
        for n in items:
            lines += wrap(n["text"], p, W * 0.66)
        tw, th = block_size(lines, p, 1.35)
        bw_, bh_ = tw + p * 1.2, th + p * 0.6
        x = 0 if where == "top" else W - bw_
        y = 0 if where == "top" else H - bh_
        rr = (x, y, x + bw_, y + bh_)
        taken.append(rr)
        d.rectangle([v * SS for v in rr], fill=(255, 244, 196), outline=INK, width=lw)
        draw_lines(d, lines, p * SS, 0, (y + p * 0.3) * SS, lh=1.35, align="left", left=(x + p * 0.6) * SS)
    # 说话人对应人脸：从左到右
    fx = sorted(faces, key=lambda f: f[0])
    for k, ln in enumerate(pn["lines"]):
        p, lines, rx, ry, over = bubble_geom(lay, ln["text"], ln["kind"], W, H)
        sx = side_x(ln, order)
        pref_y = 0.75 if ln["place"] == "bottom" else 0.12 + 0.1 * k
        best = place(W, H, 2 * rx, 2 * ry, busy, faces, taken, sx, pref_y, prev)
        _, r, face, ov = best
        taken.append(r)
        prev = ((r[0] + r[2]) / 2, (r[1] + r[3]) / 2)
        if fx:
            f = min(fx, key=lambda q: abs((q[0] + q[2]) / 2 / W - sx))
            target = ((f[0] + f[2]) / 2, f[1] + (f[3] - f[1]) * 0.55)
            if (r[1] + r[3]) / 2 > target[1]:
                target = ((f[0] + f[2]) / 2, f[3])
        else:
            target = (sx * W, H * (0.92 if ln["place"] != "bottom" else 0.35))
        tip = tail_tip(r, target, H)
        draw_bubble(d, [v * SS for v in r], (tip[0] * SS, tip[1] * SS), ln["kind"], lw)
        color = (90, 90, 90) if ln["kind"] == "whisper" else INK
        th = p * 1.3 * len(lines)
        draw_lines(d, lines, p * SS, (r[0] + r[2]) / 2 * SS, ((r[1] + r[3]) / 2 - th / 2) * SS, color=color,
                   stroke=1 if ln["kind"] == "shout" else 0, stroke_fill=color)
        info["bubbles"].append({"who": ln["who"], "text": ln["text"], "face": face, "over": ov, "overflow": over,
                                "px": p, "rect": r})
        if face > 0.2:
            info["face_hits"] += 1
    for s in pn["sfx"]:
        p = lay.px * 1.9
        w = font(p).getlength(s["text"]) + p
        h = p * 1.6
        best = place(W, H, w, h, busy, faces, taken, R.SIDES.get(s["side"] or "", 0.8), 0.55, None, False)
        taken.append(best[1])
        draw_sfx(big, s["text"], [v * SS for v in best[1]], p * SS)
    img = big.resize((W, H), Image.LANCZOS)
    return img, info


# ---------------------------------------------------------------- 整页

def speak_order(panels):
    order = {}
    for pn in panels:
        for ln in pn["lines"]:
            order.setdefault(ln["who"], len(order))
    return order


def title_block(d, lay, meta, y0, h, suffix=""):
    t = (meta.get("title") or "我的漫画") + suffix
    px = lay.page_w * (0.05 if lay.fmt == "条漫" else 0.042)
    while font(px).getlength(t) > lay.page_w * 0.9 and px > 20:
        px *= 0.92
    d.text((lay.page_w / 2, y0 + h * (0.45 if lay.fmt == "条漫" else 0.5)), t, font=font(px), fill=INK, anchor="mm")
    if lay.fmt == "条漫" and meta.get("author"):
        d.text((lay.page_w / 2, y0 + h * 0.78), meta["author"], font=font(lay.px * 0.9), fill=(120, 120, 120), anchor="mm")


def build(lay, meta, panels):
    """返回 [(页面图, [每格 info])]，条漫另返回格子之间的空白位置。"""
    from PIL import Image, ImageDraw
    order = speak_order(panels)
    pages, cuts = [], []
    if lay.fmt == "条漫":
        hs = [panel_h(lay, pn) for pn in panels]
        foot = 220
        H = lay.title_h + sum(hs) + lay.gap * (len(hs) - 1) + foot
        page = Image.new("RGB", (lay.page_w, H), (255, 255, 255))
        d = ImageDraw.Draw(page)
        title_block(d, lay, meta, 0, lay.title_h)
        y, infos = lay.title_h, []
        for i, (pn, h) in enumerate(zip(panels, hs), 1):
            img, info = render_panel(lay, pn, i, lay.pw, h, order, None)
            page.paste(img, (0, y))
            infos.append(info)
            cuts.append(y - lay.gap / 2 if i > 1 else lay.title_h)
            y += h + lay.gap
        cuts.append(y - lay.gap + foot * 0.3)
        d.text((lay.page_w / 2, H - foot / 2), "— 完 —", font=font(lay.px), fill=(150, 150, 150), anchor="mm")
        return [(page, infos)], cuts
    ph = round(lay.pw * lay.ratio)
    per = lay.per
    chunks = [panels[i:i + per] for i in range(0, len(panels), per)]
    foot = 80
    for pi, ch in enumerate(chunks):
        rows = (len(ch) + lay.cols - 1) // lay.cols
        H = lay.title_h + rows * ph + (rows - 1) * lay.gap + lay.margin + foot
        page = Image.new("RGB", (lay.page_w, H), (255, 255, 255))
        d = ImageDraw.Draw(page)
        title_block(d, lay, meta, 0, lay.title_h, f"（{pi + 1}）" if len(chunks) > 1 else "")
        infos = []
        for j, pn in enumerate(ch):
            n = pi * per + j + 1
            x = lay.margin + (j % lay.cols) * (lay.pw + lay.gap)
            y = lay.title_h + (j // lay.cols) * (ph + lay.gap)
            img, info = render_panel(lay, pn, n, lay.pw, ph, order, None)
            page.paste(img, (x, y))
            d.rectangle((x - 2, y - 2, x + lay.pw + 1, y + ph + 1), outline=INK, width=lay.lw + 1)
            infos.append(info)
        fy = H - foot / 2 - lay.margin / 3
        if meta.get("author"):
            d.text((lay.margin, fy), "作者：" + meta["author"], font=font(lay.px * 0.72), fill=(130, 130, 130), anchor="lm")
        if len(chunks) > 1:
            d.text((lay.page_w - lay.margin, fy), f"{pi + 1} / {len(chunks)}", font=font(lay.px * 0.72),
                   fill=(130, 130, 130), anchor="rm")
        pages.append((page, infos))
    return pages, cuts


def slice_strip(img, cuts, max_h):
    """条漫切成小图：尽量在格子之间的空白处切。"""
    H = img.height
    out, top = [], 0
    while H - top > max_h * 1.15:
        ok = [c for c in cuts if top + max_h * 0.45 < c <= top + max_h]
        cut = int(max(ok)) if ok else top + max_h
        out.append((top, cut))
        top = cut
    out.append((top, H))
    return [img.crop((0, a, img.width, b)) for a, b in out]


def write_pdf(imgs, path, dpi=150):
    from reportlab.pdfgen import canvas
    from reportlab.lib.utils import ImageReader
    c = canvas.Canvas(str(path))
    c.setTitle(path.stem)
    for im in imgs:
        w, h = im.width * 72 / dpi, im.height * 72 / dpi
        c.setPageSize((w, h))
        c.drawImage(ImageReader(im), 0, 0, w, h)
        c.showPage()
    c.save()


# ---------------------------------------------------------------- 核对

def collect(lay, meta, panels, infos):
    out = []
    if not meta.get("title"):
        out.append(("提醒", "没写标题，用了「我的漫画」", "脚本第一行写「标题：……」，或者加 --title"))
    n = len(panels)
    if lay.fmt in ("四格", "宫格") and n % 4:
        out.append(("提醒", f"{lay.fmt}一页 4 格，现在 {n} 格，最后一页只有 {n % 4} 格", "补齐或删到 4 的倍数；四格讲究起、承、转、合"))
    cast = meta.get("cast_map") or {}
    if cast:
        odd = sorted({ln["who"] for pn in panels for ln in pn["lines"]} - set(cast))
        if odd:
            out.append(("提醒", f"这些说话人不在「角色」里：{'、'.join(odd)}", "是不是名字写错了；是新角色就加到「角色：」那行"))
    placeholder, small, soft, crop, many, longb, longp, faces, over = [], [], [], [], [], [], [], [], []
    for i, (pn, info) in enumerate(zip(panels, infos), 1):
        if "missing" in info:
            out.append(("✘", f"第 {i} 格缺图：{info['missing']}", "检查文件名和路径（相对脚本所在的文件夹）"))
        elif "src" not in info:
            placeholder.append(str(i))
        up = info.get("up", 0)
        if up > 2.5:
            small.append(f"第 {i} 格（原图 {info['src'][0]}×{info['src'][1]}）")
        elif up > 1.6:
            soft.append(str(i))
        if info.get("crop", 0) > 0.3:
            crop.append(f"第 {i} 格 {info['crop']:.0%}")
        if len(pn["lines"]) > R.MAX_BUBBLES:
            many.append(f"第 {i} 格 {len(pn['lines'])} 个")
        tot = sum(count(x["text"]) for x in pn["lines"]) + sum(count(x["text"]) for x in pn["narr"])
        if tot > R.MAX_PANEL[lay.fmt]:
            longp.append(f"第 {i} 格 {tot} 字")
        for b in info["bubbles"]:
            c = count(b["text"])
            if c > R.MAX_BUBBLE:
                longb.append(f"第 {i} 格{b['who']}「{b['text'][:8]}…」{c} 字")
            if b["overflow"]:
                out.append(("✘", f"第 {i} 格{b['who']}的话太长，气泡缩到最小也放不下", "拆成两句、两个气泡，或者分到下一格"))
            if b["face"] > 0.2:
                faces.append(f"第 {i} 格{b['who']}")
            if b["over"] > 0.15:
                over.append(f"第 {i} 格")
    if placeholder:
        out.append(("提醒", f"第 {'、'.join(placeholder)} 格没图，排的是分镜草稿（灰底写着画面）",
                    "用 prompts 出画图提示词，转 hopkit-image-edit 画好，存成 图/01.png 这样再排"))
    if small:
        out.append(("✘", f"这些图太小，放大后发糊：{'；'.join(small)}", f"换大一点的图，宽至少 {lay.pw} 像素"))
    if soft:
        out.append(("提醒", f"第 {'、'.join(soft)} 格的图放大了 1.6 倍以上，近看有点虚", "有更大的原图就换上"))
    if crop:
        out.append(("提醒", f"这些图和格子比例差得多，裁掉了不少：{'；'.join(crop)}",
                    f"打开出来的图看看重要的东西还在不在；按 {R.RATIO[lay.fmt]} 画图最合适"))
    if many:
        out.append(("提醒", f"一格气泡太多：{'；'.join(many)}", f"一格 {R.MAX_BUBBLES} 个以内读着不累，多的分到下一格"))
    if longb:
        out.append(("提醒", f"这些气泡字多：{'；'.join(longb[:8])}", f"一个气泡 {R.MAX_BUBBLE} 字以内，漫画的话要短"))
    if longp:
        out.append(("提醒", f"这些格子字多：{'；'.join(longp[:8])}", f"一格 {R.MAX_PANEL[lay.fmt]} 字以内，多了就拆格"))
    if faces:
        out.append(("提醒", f"这些气泡挡到了脸：{'、'.join(faces)}",
                    "画面太满没地方放：图上方留点空、把话改短，或者在名字后写位置，比如 小明（下）："))
    if over:
        out.append(("提醒", f"这些格子气泡挤在一起：{'、'.join(over)}", "话改短或者分格"))
    words = " ".join([meta.get("title", ""), meta.get("cast", "")] +
                     [pn["desc"] + " " + " ".join(x["text"] + x["who"] for x in pn["lines"]) for pn in panels])
    found = sorted(set(m.group(0) for m in R.CHARACTERS.finditer(words)))
    if found:
        out.append(("提醒", f"脚本里有「{'、'.join(found)}」：这些卡通形象有版权",
                    "自己看、发给朋友没关系；要发平台、接广告、拿去卖，换成自己的角色"))
    return out


def show_issues(issues):
    if not issues:
        print("✔ 没发现问题")
        return 0
    for lv, msg, tip in issues:
        print(f"{'✘' if lv == '✘' else '△'} {msg}" + (f"\n    → {tip}" if tip else ""))
    bad = sum(1 for x in issues if x[0] == "✘")
    print(f"\n{bad} 处要改，{len(issues) - bad} 处提醒")
    return 1 if bad else 0


# ---------------------------------------------------------------- 命令

def prepare(a):
    CUSTOM["font"] = a.font
    meta, panels = load(a)
    return Lay(meta["format"], a.bw), meta, panels


def cmd_make(a):
    lay, meta, panels = prepare(a)
    name = re.sub(r'[\\/:*?"<>|\s]+', "_", meta.get("title") or "我的漫画")
    base = Path(a.out).expanduser() if a.out else Path.cwd()
    d = hk.new_path(base / f"漫画-{name}")
    d.mkdir(parents=True)
    pages, cuts = build(lay, meta, panels)
    infos = [i for _, inf in pages for i in inf]
    print(f"《{meta.get('title') or '我的漫画'}》{lay.fmt}，{len(panels)} 格" + ("，黑白" if lay.bw else ""))
    if lay.fmt == "条漫":
        img = pages[0][0]
        long = d / "条漫长图.png"
        img.save(long, optimize=True)
        sl = slice_strip(img, cuts, a.slice)
        (d / "切片").mkdir()
        for i, s in enumerate(sl, 1):
            s.save(d / "切片" / f"{i:02d}.png", optimize=True)
        write_pdf(sl, d / f"{name}.pdf")
        print(f"长图：{long}（{img.width}×{img.height}）")
        print(f"切片：{d / '切片'}（{len(sl)} 张，每张高不超过约 {a.slice} 像素，尽量在格子之间切开；发小红书、朋友圈按顺序传）")
    else:
        for i, (img, _) in enumerate(pages, 1):
            img.save(d / f"第{i}页.png", optimize=True)
        write_pdf([p for p, _ in pages], d / f"{name}.pdf")
        w, h = pages[0][0].size
        print(f"图片：{d}（第1页.png… 共 {len(pages)} 页，每页 {w}×{h}）")
    print(f"PDF：{d / (name + '.pdf')}\n")
    faces = sum(i["faces"] for i in infos)
    if faces:
        print(f"认出 {faces} 张脸，气泡已尽量避开；尾巴指向说话的人（从左到右按说话人位置对应）。\n")
    return show_issues(collect(lay, meta, panels, infos))


def cmd_check(a):
    lay, meta, panels = prepare(a)
    pages, _ = build(lay, meta, panels)
    infos = [i for _, inf in pages for i in inf]
    talk = sum(len(p["lines"]) for p in panels)
    print(f"《{meta.get('title') or '（没写标题）'}》{lay.fmt}，{len(panels)} 格，"
          f"有图 {sum(1 for i in infos if 'src' in i)} 格，对话 {talk} 句\n")
    return show_issues(collect(lay, meta, panels, infos))


def who_in(pn, cast):
    names = [ln["who"] for ln in pn["lines"]]
    names += [n for n in cast if n in pn["desc"] and n not in names]
    return names


def cmd_prompts(a):
    CUSTOM["font"] = None
    meta, panels = load(a)
    fmt = meta["format"]
    art = a.art or ("黑白" if a.bw else "Q版")
    if art not in R.ART:
        raise hk.UserError(f"--art 写 {'、'.join(R.ART)}")
    cast = meta.get("cast_map") or {}
    out = []
    if cast:
        out.append("【人物设定，每格都带上，画出来才像同一个人】")
        out += [f"{k}：{v or '（没写样子，最好补上：年龄、发型、衣服颜色）'}" for k, v in cast.items()]
        out.append("")
    for i, pn in enumerate(panels, 1):
        who = who_in(pn, cast)
        scene = pn["desc"] or "；".join(f"{x['who']}{'在想' if x['kind'] == 'think' else '在说'}「{x['text']}」"
                                       for x in pn["lines"]) or "（没写画面，补一句「画面：……」）"
        people = "、".join(f"{n}（{cast[n]}）" if cast.get(n) else n for n in who)
        mood = [x["who"] + ("大喊、表情激动" if x["kind"] == "shout" else "若有所思" if x["kind"] == "think" else "")
                for x in pn["lines"] if x["kind"] in ("shout", "think")]
        out.append(f"第 {i} 格（比例 {R.RATIO[fmt]}）")
        out.append(f"{R.ART[art]}。画面：{scene}。" + (f"出场人物：{people}。" if people else "")
                   + (f"表情：{'；'.join(mood)}。" if mood else "")
                   + "构图：上方留出约三分之一的空白放对话气泡，人物脸不要贴着画面上边；画面里不要出现任何文字、对话框。")
        out.append("")
    base = Path(a.out).expanduser() if a.out else (Path(a.script).expanduser().parent if a.script else Path.cwd())
    f = hk.new_path(base / "画图提示词.txt")
    f.write_text("\n".join(out), encoding="utf-8")
    print("\n".join(out))
    print(f"已存：{f}")
    print("画好的图按格子顺序存成 图/01.png、图/02.png…，脚本里写「图：图/01.png」，再 make。")
    return 0


# ---------------------------------------------------------------- 示例

SCRIPT = """标题：周一的早晨
作者：豆豆
格式：四格
角色：小明=圆脸短发的小男孩，蓝色睡衣；妈妈=扎马尾的妈妈，系着橙色围裙

---
图：图/01.png
画面：小明蒙着被子睡觉，床头的闹钟在响
旁白：早上七点
音效：叮铃铃
小明（想）：再睡五分钟……
---
图：图/02.png
画面：妈妈站在门口叉着腰，小明还躺在床上
妈妈（右，喊）：小明！再不起床就迟到啦！
小明（左，小声）：知道了知道了……
---
图：图/03.png
画面：小明背好书包站得笔直，很得意
旁白：三分钟后
小明（左）：我穿好啦！书包也背好啦！
---
图：图/04.png
画面：妈妈指着墙上的日历，小明愣住了
妈妈（右）：等等……今天是星期六。
小明（左，喊）：那你刚才喊我干嘛！
"""


def person(d, x, y, s, shirt, hair, ponytail=False, mouth="smile"):
    skin = (250, 220, 190)
    d.rounded_rectangle((x - 70 * s, y, x + 70 * s, y + 230 * s), radius=int(40 * s), fill=shirt)
    d.ellipse((x - 75 * s, y - 150 * s, x + 75 * s, y + 10 * s), fill=skin)
    d.chord((x - 78 * s, y - 158 * s, x + 78 * s, y - 20 * s), 180, 360, fill=hair)
    if ponytail:
        d.ellipse((x + 60 * s, y - 120 * s, x + 120 * s, y - 20 * s), fill=hair)
    for ex in (-28, 28):
        d.ellipse((x + (ex - 8) * s, y - 70 * s, x + (ex + 8) * s, y - 52 * s), fill=(40, 30, 30))
    if mouth == "open":
        d.ellipse((x - 16 * s, y - 35 * s, x + 16 * s, y - 8 * s), fill=(170, 60, 60))
    elif mouth == "o":
        d.ellipse((x - 9 * s, y - 32 * s, x + 9 * s, y - 14 * s), fill=(170, 60, 60))
    else:
        d.arc((x - 25 * s, y - 50 * s, x + 25 * s, y - 15 * s), 20, 160, fill=(120, 50, 50), width=max(3, int(5 * s)))


def draw_scene(k, w=1500, h=1000):
    from PIL import Image, ImageDraw
    img = Image.new("RGB", (w, h), (236, 228, 214))
    d = ImageDraw.Draw(img)
    d.rectangle((0, h * 0.78, w, h), fill=(196, 160, 120))
    d.rectangle((w * 0.06, h * 0.36, w * 0.24, h * 0.62), fill=(190, 225, 245), outline=(150, 120, 90), width=10)
    blue, orange = (80, 130, 210), (240, 140, 60)
    hair_b, hair_m = (50, 40, 35), (90, 55, 40)
    if k in (1, 2):
        bx = w * 0.12 if k == 2 else w * 0.32
        d.rounded_rectangle((bx, h * 0.55, bx + w * 0.55, h * 0.86), radius=30, fill=(150, 110, 80))
        d.rounded_rectangle((bx + 20, h * 0.5, bx + w * 0.55 - 20, h * 0.75), radius=40, fill=(120, 170, 230))
        if k == 1:
            d.ellipse((bx + w * 0.38, h * 0.42, bx + w * 0.52, h * 0.58), fill=(120, 170, 230))
            d.ellipse((w * 0.14, h * 0.55, w * 0.24, h * 0.7), fill=(230, 80, 70))
            d.ellipse((w * 0.155, h * 0.57, w * 0.225, h * 0.68), fill=(255, 255, 255))
        else:
            person(d, bx + w * 0.12, h * 0.56, 0.7, blue, hair_b, mouth="o")
            d.rounded_rectangle((bx + w * 0.02, h * 0.53, bx + w * 0.5, h * 0.75), radius=40, fill=(120, 170, 230))
            d.rectangle((w * 0.7, h * 0.3, w * 0.92, h * 0.8), fill=(170, 130, 95))
            person(d, w * 0.8, h * 0.56, 1.0, orange, hair_m, ponytail=True, mouth="open")
    elif k == 3:
        person(d, w * 0.3, h * 0.55, 1.0, blue, hair_b)
        d.rounded_rectangle((w * 0.3 + 60, h * 0.58, w * 0.3 + 130, h * 0.72), radius=18, fill=(230, 90, 70))
    else:
        d.rectangle((w * 0.44, h * 0.4, w * 0.58, h * 0.68), fill=(255, 255, 255), outline=(120, 120, 120), width=6)
        d.rectangle((w * 0.44, h * 0.4, w * 0.58, h * 0.46), fill=(220, 70, 60))
        d.text((w * 0.51, h * 0.575), "6", font=font(130), fill=(220, 70, 60), anchor="mm")
        person(d, w * 0.25, h * 0.56, 1.0, blue, hair_b, mouth="open")
        person(d, w * 0.78, h * 0.55, 1.05, orange, hair_m, ponytail=True)
    return img


def cmd_sample(a):
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    d = hk.new_path(out / "示例漫画")
    (d / "图").mkdir(parents=True)
    (d / "脚本.txt").write_text(SCRIPT, encoding="utf-8")
    for i in range(1, 5):
        draw_scene(i).save(d / "图" / f"{i:02d}.png")
    print(f"示例：{d}（脚本.txt + 图/ 里 4 张图）")
    print("写法：开头写标题、作者、格式、角色；每格用 --- 隔开，「图：」写图片，「旁白：」「音效：」，"
          "对话写成 名字（位置，说法）：台词。")
    print(f"试一下：make \"{d / '脚本.txt'}\"；换成条漫：加 --format 条漫")
    return 0


def doctor():
    import PIL
    print(f"Python {sys.version.split()[0]}，Pillow {PIL.__version__}")
    try:
        import cv2
        print(f"OpenCV {cv2.__version__}（认人脸，气泡避开脸）")
    except ImportError:
        print("没装 OpenCV：气泡照样能排，但不会避开人脸")
    try:
        import reportlab
        print(f"reportlab {reportlab.Version}（出 PDF）")
    except ImportError:
        print("没装 reportlab：出不了 PDF")
    hit = find_font()
    print(f"中文字体：{hit[0] if hit else '没找到（用 --font 指定）'}")
    print("格式：四格（一页 4 格竖排）、宫格（2×2，接近 3:4，适合小红书）、条漫（手机竖着往下滑）")
    print("气泡：说（圆）、想（云朵）、喊（爆炸）、小声（虚线）；位置：左、中、右、上、下")
    print("画风（prompts 用）：" + "、".join(R.ART))
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。" if hit else "结论：能用，但要用 --font 指定一个中文字体文件。")
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(prog="comic.py", description=__doc__)
    s = ap.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c):
        c.add_argument("script", nargs="?", help="分镜脚本 txt / md / docx，或 xlsx / csv（列：图片、画面、旁白、台词、音效）")
        c.add_argument("--images", help="图片文件夹：按文件名顺序一格一张")
        c.add_argument("--title", help="标题")
        c.add_argument("--author", help="作者")
        c.add_argument("--format", help="四格、宫格、条漫（默认 四格，脚本里写了「格式：」就按脚本）")
        c.add_argument("--bw", action="store_true", help="图转成黑白")
        c.add_argument("--font", help="字体文件 .ttf / .ttc / .otf")
    c = s.add_parser("make", help="排成漫画 PNG + PDF（条漫另出切片）")
    common(c)
    c.add_argument("--slice", type=int, default=1440, help="条漫切片每张最高多少像素，默认 1440（1080 宽时是 3:4）")
    c.add_argument("--out")
    c = s.add_parser("check", help="只核对，不出文件")
    common(c)
    c = s.add_parser("prompts", help="按脚本出每格的 AI 画图提示词")
    common(c)
    c.add_argument("--art", help="画风：" + "、".join(R.ART) + "（默认 Q版）")
    c.add_argument("--out")
    c = s.add_parser("sample", help="出示例脚本和图片")
    c.add_argument("--out")
    return hk.run(ap, {"make": cmd_make, "check": cmd_check, "prompts": cmd_prompts, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
