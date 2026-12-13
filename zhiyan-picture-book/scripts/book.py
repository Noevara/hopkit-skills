"""绘本排版：把图片和文字排成能打印的绘本 PDF（封面、扉页、内页、封底、页码），可加拼音、出血；
另出 A4 双面打印对折就能装订的拼版 PDF 和预览图；核对图片清不清楚、会被裁掉多少、每页字数、多音字、卡通形象版权。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import csv
import os
import re
import sys
import tempfile
from pathlib import Path

import hk_route as hk
import book_rules as R

FILL = "FCE4D6"
IMG_EXT = (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif", ".tif", ".tiff")
WIN = os.environ.get("WINDIR", r"C:\Windows") + "\\Fonts\\"
FONTS = [("/System/Library/Fonts/STHeiti Medium.ttc", 0), ("/System/Library/Fonts/Hiragino Sans GB.ttc", 0),
         (WIN + "msyhbd.ttc", 0), (WIN + "msyh.ttc", 0), (WIN + "simhei.ttf", 0),
         ("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc", 2), ("/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc", 2),
         ("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", 0), ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0)]
INK = (51, 45, 40)
_font = {}
CUSTOM = {"font": None}


def font(px):
    from PIL import ImageFont
    key = int(px)
    if key not in _font:
        if CUSTOM["font"]:
            if not os.path.exists(CUSTOM["font"]):
                raise hk.UserError(f"字体文件不存在：{CUSTOM['font']}")
            path, idx = CUSTOM["font"], 0
        else:
            hit = [(p, i) for p, i in FONTS if os.path.exists(p)]
            if not hit:
                raise hk.UserError("电脑上没找到中文字体，用 --font 指定一个 .ttf / .ttc / .otf 字体文件")
            path, idx = hit[0]
        _font[key] = ImageFont.truetype(path, max(6, key), index=idx)
    return _font[key]


def hexrgb(s):
    s = s.lstrip("#")
    return tuple(int(s[i:i + 2], 16) for i in (0, 2, 4))


def paper_of(s):
    s = str(s or "米白").strip()
    if re.match(r"^#?[0-9a-fA-F]{6}$", s):
        return hexrgb(s)
    if s.rstrip("色") in R.PAPER:
        return hexrgb(R.PAPER[s.rstrip("色")])
    raise hk.UserError(f"--paper 写 {'、'.join(R.PAPER)}，或者 #RRGGBB（不认识「{s}」）")


def lum(rgb):
    return (0.299 * rgb[0] + 0.587 * rgb[1] + 0.114 * rgb[2]) / 255


def size_of(s):
    s = str(s or "方20").strip().replace(" ", "")
    s = R.SIZE_ALIAS.get(s, s)
    if s in R.SIZES:
        return s, R.SIZES[s][:2]
    m = re.match(r"^(\d+(?:\.\d+)?)[x×*](\d+(?:\.\d+)?)$", s)
    if m:
        w, h = float(m[1]), float(m[2])
        if not (8 <= w <= 60 and 8 <= h <= 60):
            raise hk.UserError("自定义尺寸写 宽x高（cm），8~60 之间")
        return f"{w:g}×{h:g}cm", (w, h)
    raise hk.UserError(f"--size 写 {'、'.join(R.SIZES)}，或者 宽x高（cm），比如 18x24（不认识「{s}」）")


def layout_of(s, where="版式"):
    s = str(s or "").strip()
    if not s:
        return None
    s = R.LAYOUT_ALIAS.get(s, s)
    if s not in R.LAYOUTS:
        raise hk.UserError(f"{where}写 {'、'.join(R.LAYOUTS)}（不认识「{s}」）")
    return s


def age_row(age):
    return next(r for r in R.AGE if age <= r[0])


# ---------------------------------------------------------------- 读故事

def natural(p):
    return [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", Path(p).name)]


def folder_images(d):
    d = Path(d).expanduser()
    if not d.is_dir():
        raise hk.UserError(f"找不到图片文件夹：{d}")
    return sorted((p for p in d.iterdir() if p.suffix.lower() in IMG_EXT and not p.name.startswith(".")), key=natural)


def parse_txt(text):
    """返回 (meta, pages)；pages: [{"text","img","layout"}]"""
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
    body = lines[i:]
    if any(re.match(r"^\s*(-{3,}|={3,})\s*$", x) for x in body):
        chunks, cur = [], []
        for x in body:
            if re.match(r"^\s*(-{3,}|={3,})\s*$", x):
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
    pages = []
    pk = "|".join(sorted(R.PAGE_KEYS, key=len, reverse=True))
    for ch in chunks:
        pg, txt = {"text": "", "img": "", "layout": ""}, []
        for x in ch:
            m = re.match(rf"^\s*({pk})\s*[：:]\s*(.*)$", x)
            if m and not txt:
                pg[R.PAGE_KEYS[m[1]]] = m[2].strip()
            elif re.match(r"^\s*##+\s", x) and not txt:
                continue
            else:
                txt.append(x.strip())
        pg["text"] = "\n".join(txt).strip()
        if pg["text"] or pg["img"]:
            pages.append(pg)
    return meta, pages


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
        for key, words in (("img", ("图片", "插图", "图")), ("text", ("文字", "内容", "故事", "正文")), ("layout", ("版式",))):
            if key not in col and any(w in h for w in words):
                col[key] = i
    if "text" not in col and "img" not in col:
        raise hk.UserError(f"{f.name} 第一行要有表头：图片、文字、版式（版式可以不要）")
    pages = []
    for r in rows[1:]:
        g = lambda k: (r[col[k]].replace("\\n", "\n").strip() if k in col and col[k] < len(r) else "")
        if g("img") or g("text"):
            pages.append({"img": g("img"), "text": g("text"), "layout": g("layout")})
    return {}, pages


def load_book(a):
    meta, pages, base = {}, [], Path.cwd()
    if a.story:
        f = hk.need_file(a.story, ".txt", ".md", ".docx", ".xlsx", ".csv")
        base = f.parent
        if f.suffix.lower() in (".xlsx", ".csv"):
            meta, pages = parse_table(f)
        else:
            meta, pages = parse_txt(hk.read_text(f))
    imgs = folder_images(a.images) if a.images else []
    if imgs:
        cov = [p for p in imgs if re.match(r"^(封面|cover)", p.stem, re.I)]
        back = [p for p in imgs if re.match(r"^(封底|back)", p.stem, re.I)]
        rest = [p for p in imgs if p not in cov + back]
        if cov and not meta.get("cover"):
            meta["cover"] = str(cov[0])
        if back and not meta.get("back_img"):
            meta["back_img"] = str(back[0])
        if not pages:
            pages = [{"img": str(p), "text": "", "layout": ""} for p in rest]
        elif not any(p["img"] for p in pages):
            for pg, p in zip(pages, rest):
                pg["img"] = str(p)
    if not pages:
        raise hk.UserError("没有内容：给一个故事文件（照 sample 的写法），或者用 --images 给一个图片文件夹")
    for k in ("title", "author", "illus"):
        if getattr(a, k, None):
            meta[k] = getattr(a, k)
    for pg in pages:
        pg["img_path"] = resolve(pg["img"], base)
    meta["cover_path"] = resolve(meta.get("cover", ""), base)
    meta["back_path"] = resolve(meta.get("back_img", ""), base)
    return meta, pages


def resolve(p, base):
    if not p:
        return None
    q = Path(p).expanduser()
    return q if q.is_absolute() else (base / q)


# ---------------------------------------------------------------- 排字（可带拼音）

HAN = re.compile(r"[㐀-鿿]")
PY_FIX = re.compile(r"([㐀-鿿])[(（]([a-zA-Zāáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜüê]+)[)）]")


def tokens(text, with_py):
    """拆成 [(字或词, 拼音或 "")]；「长(zhǎng)」这样写可以改注音。"""
    fixes = {}
    plain = []
    for m in re.finditer(PY_FIX.pattern + r"|.", text, re.S):
        if m.group(1):
            fixes[len(plain)] = m.group(2)
            plain.append(m.group(1))
        else:
            plain.append(m.group(0))
    s = "".join(plain)
    pys = [""] * len(s)
    if with_py:
        from pypinyin import Style, pinyin
        got = pinyin(s, style=Style.TONE, errors=lambda x: [""] * len(x))
        pys = [g[0] if g else "" for g in got]
        pys = (pys + [""] * len(s))[:len(s)]
        for i, v in fixes.items():
            pys[i] = v
        pys = [p if HAN.match(c) else "" for c, p in zip(s, pys)]
    out, i = [], 0
    while i < len(s):
        m = re.match(r"[A-Za-z0-9']+", s[i:])
        if m:
            out.append((m[0], ""))
            i += len(m[0])
        else:
            out.append((s[i], pys[i]))
            i += 1
    return out


def clean(text):
    return PY_FIX.sub(r"\1", text)


def typeset(text, width, px, with_py):
    """按宽度断行：返回 (行列表 [[(字, 拼音, 宽)]], 行高, 总高)。"""
    f = font(px)
    pf = font(px * 0.46)
    lines = []
    for para in text.split("\n"):
        cur, w = [], 0
        for t, py in tokens(para, with_py):
            cw = f.getlength(t)
            if py:
                cw = max(cw * 1.1, pf.getlength(py) + px * 0.22)
            if cur and w + cw > width and t not in R.NO_HEAD:
                carry = []
                while cur and cur[-1][0] in R.NO_TAIL:
                    carry.insert(0, cur.pop())
                lines.append(cur)
                cur, w = carry, sum(x[2] for x in carry)
            if not cur and t == " ":
                continue
            cur.append((t, py, cw))
            w += cw
        lines.append(cur)
    lh = px * (1.95 if with_py else 1.55)
    return lines, lh, lh * len(lines) - px * 0.3


def fit_text(text, box_w, box_h, max_pt, min_pt, with_py, dpi):
    """从大到小试字号，返回 (像素字号, 排好的行, 行高, 总高, 放得下)。"""
    pt = max_pt
    while True:
        px = pt * dpi / 72
        lines, lh, th = typeset(text, box_w, px, with_py)
        widest = max([sum(x[2] for x in ln) for ln in lines] + [0])
        if (th <= box_h and widest <= box_w * 1.04) or pt <= min_pt:
            return px, lines, lh, th, th <= box_h and widest <= box_w * 1.04
        pt -= 1


def draw_lines(d, lines, lh, px, x0, y0, box_w, align, color=INK, with_py=False):
    f = font(px)
    pf = font(px * 0.46)
    y = y0 + (px * 0.62 if with_py else 0)
    for ln in lines:
        lw = sum(x[2] for x in ln)
        x = x0 + (box_w - lw) / 2 if align == "中" else x0
        for t, py, cw in ln:
            if py:
                d.text((x + cw / 2, y - px * 0.08), py, font=pf, fill=color, anchor="ms")
            d.text((x + cw / 2, y + px * 0.88), t, font=f, fill=color, anchor="ms")
            x += cw
        y += lh


# ---------------------------------------------------------------- 画页面

class Book:
    def __init__(self, a, meta):
        self.size_name, (self.wcm, self.hcm) = size_of(a.size)
        self.dpi = a.dpi
        self.bleed = float(a.bleed or 0)
        if not 0 <= self.bleed <= 10:
            raise hk.UserError("--bleed 写 0~10（毫米），印厂一般要 3")
        k = self.dpi / 2.54
        self.tw, self.th = round(self.wcm * k), round(self.hcm * k)
        self.bp = round(self.bleed / 10 * k)
        self.W, self.H = self.tw + 2 * self.bp, self.th + 2 * self.bp
        self.m = 0.07 * min(self.tw, self.th)
        self.paper = paper_of(a.paper)
        self.age = age_row(a.age)
        self.py = a.pinyin
        self.align = a.align
        self.layout = layout_of(a.layout, "--layout") or "下文"
        self.meta = meta
        self.numbers = not a.no_num

    def pt(self, v):
        return v * self.dpi / 72

    def canvas(self):
        from PIL import Image
        return Image.new("RGB", (self.W, self.H), self.paper)

    def trim(self):
        return (self.bp, self.bp, self.bp + self.tw, self.bp + self.th)

    def grow(self, r):
        """贴着成品边的图片延伸到出血边。"""
        x0, y0, x1, y1 = r
        t = self.trim()
        return (0 if x0 <= t[0] else x0, 0 if y0 <= t[1] else y0,
                self.W if x1 >= t[2] else x1, self.H if y1 >= t[3] else y1)


def open_img(p):
    from PIL import Image, ImageOps
    try:
        im = Image.open(p)
        im = ImageOps.exif_transpose(im)
        if im.mode in ("RGBA", "LA", "P"):
            im = im.convert("RGBA")
            bg = Image.new("RGBA", im.size, (255, 255, 255, 255))
            bg.alpha_composite(im)
            im = bg
        return im.convert("RGB")
    except Exception as e:
        raise hk.UserError(f"{Path(p).name} 打不开：{e}")


def paste_fill(bk, img, path, rect, info, contain=False):
    """把图片裁成区域的比例贴上去；记下裁掉多少、实际 dpi。"""
    from PIL import Image, ImageDraw
    r = bk.grow(rect) if not contain else rect
    rw, rh = int(r[2] - r[0]), int(r[3] - r[1])
    if rw < 2 or rh < 2:
        return
    if not path or not Path(path).is_file():
        d = ImageDraw.Draw(img)
        d.rectangle(r, fill=(222, 222, 222))
        d.text(((r[0] + r[2]) / 2, (r[1] + r[3]) / 2), f"缺图：{Path(path).name if path else '没写图片'}",
               font=font(bk.pt(14)), fill=(120, 120, 120), anchor="mm")
        info["missing"] = str(path or "")
        return
    src = open_img(path)
    sw, sh = src.size
    if contain:
        k = min(rw / sw, rh / sh)
        nw, nh = max(1, int(sw * k)), max(1, int(sh * k))
        img.paste(src.resize((nw, nh), Image.LANCZOS), (int(r[0] + (rw - nw) / 2), int(r[1] + (rh - nh) / 2)))
        info.update(crop=0, dpi=sw / (nw / bk.dpi), src=(sw, sh))
        return
    k = max(rw / sw, rh / sh)
    cw, ch = rw / k, rh / k
    box = (max(0, (sw - cw) / 2), max(0, (sh - ch) / 2), min(sw, (sw + cw) / 2), min(sh, (sh + ch) / 2))
    img.paste(src.resize((rw, rh), Image.LANCZOS, box=box), (int(r[0]), int(r[1])))
    tr = rect
    vis = ((tr[2] - tr[0]) / k, (tr[3] - tr[1]) / k)       # 成品范围内用到的原图像素
    info.update(crop=1 - (vis[0] * vis[1]) / (sw * sh), dpi=vis[0] / ((tr[2] - tr[0]) / bk.dpi), src=(sw, sh))


def page_no(bk, d, n, on_image):
    if not bk.numbers:
        return
    x, y = bk.bp + bk.tw / 2, bk.bp + bk.th - bk.m * 0.42
    kw = {"stroke_width": int(bk.pt(1.6)), "stroke_fill": (255, 255, 255)} if on_image else {}
    d.text((x, y), str(n), font=font(bk.pt(10)), fill=INK, anchor="mm", **kw)


def text_block(bk, d, text, box, info, max_pt=None, color=INK, valign="mid"):
    x0, y0, x1, y1 = box
    max_pt = max_pt or bk.age[1]
    px, lines, lh, th, ok = fit_text(text, x1 - x0, y1 - y0, max_pt, bk.age[2], bk.py, bk.dpi)
    if not ok:
        info["overflow"] = True
    top = y0 + ((y1 - y0) - th) / 2 if valign == "mid" else y0
    draw_lines(d, lines, lh, px, x0, top, x1 - x0, bk.align, color, bk.py)
    info["pt"] = round(px * 72 / bk.dpi)


def need_h(bk, text, width, max_h):
    px, lines, lh, th, ok = fit_text(text, width, max_h, bk.age[1], bk.age[2], bk.py, bk.dpi)
    return min(th, max_h)


def render_page(bk, pg, n):
    """内页：返回 (图, info)。"""
    from PIL import Image, ImageDraw
    img = bk.canvas()
    d = ImageDraw.Draw(img)
    info = {}
    lay = layout_of(pg.get("layout"), f"第 {n} 页的版式") or bk.layout
    text = clean(pg["text"]) if not bk.py else pg["text"]
    if not pg["text"] and lay in ("下文", "上文", "满版", "左右"):
        lay = "纯图"
    if not pg["img"] and lay != "纯文":
        lay = "纯文" if pg["text"] else lay
    info["layout"] = lay
    if lay == "纯图" and pg["text"]:
        info["dropped"] = True
    L, T, Rr, B = bk.trim()
    m = bk.m
    if lay in ("下文", "上文"):
        tw = bk.tw - 2 * m
        h = need_h(bk, text, tw, bk.th * 0.42 - m)
        band = max(bk.th * 0.24, min(bk.th * 0.45, h + m * 1.6))
        if lay == "下文":
            paste_fill(bk, img, pg["img_path"], (L, T, Rr, B - band), info)
            text_block(bk, d, text, (L + m, B - band + m * 0.55, Rr - m, B - m * 0.95), info)
        else:
            paste_fill(bk, img, pg["img_path"], (L, T + band, Rr, B), info)
            text_block(bk, d, text, (L + m, T + m * 0.9, Rr - m, T + band - m * 0.55), info)
        page_no(bk, d, n, lay == "上文")
    elif lay == "满版":
        paste_fill(bk, img, pg["img_path"], (L, T, Rr, B), info)
        tw = bk.tw - 2 * m - 2 * m * 0.5
        h = need_h(bk, text, tw, bk.th * 0.36)
        ov = Image.new("RGBA", img.size, (0, 0, 0, 0))
        od = ImageDraw.Draw(ov)
        y1 = B - m * 0.9
        y0 = y1 - h - m
        od.rounded_rectangle((L + m, y0, Rr - m, y1), radius=m * 0.4, fill=(255, 255, 255, 222))
        img = Image.alpha_composite(img.convert("RGBA"), ov).convert("RGB")
        d = ImageDraw.Draw(img)
        text_block(bk, d, text, (L + m * 1.5, y0 + m * 0.5, Rr - m * 1.5, y1 - m * 0.5), info)
        page_no(bk, d, n, True)
    elif lay == "左右":
        split = L + bk.tw * 0.56
        paste_fill(bk, img, pg["img_path"], (L, T, split, B), info)
        text_block(bk, d, text, (split + m * 0.8, T + m, Rr - m, B - m * 1.2), info)
        page_no(bk, d, n, False)
    elif lay == "纯图":
        paste_fill(bk, img, pg["img_path"], (L, T, Rr, B), info)
        page_no(bk, d, n, True)
    else:
        text_block(bk, d, text, (L + m * 1.3, T + m * 1.3, Rr - m * 1.3, B - m * 1.6), info, bk.age[1] + 4)
        page_no(bk, d, n, False)
    return img, info


def title_lines(bk, text, width, max_px):
    px = max_px
    while px > bk.pt(14):
        f = font(px)
        lines = [x for x in text.split("\n") if x.strip()]
        if all(f.getlength(x) <= width for x in lines):
            return px, lines
        if len(lines) == 1 and len(text) >= 6 and px < max_px * 0.75:
            half = (len(text) + 1) // 2
            return title_lines(bk, text[:half] + "\n" + text[half:], width, max_px)
        px *= 0.94
    return px, text.split("\n")


def credit(meta):
    a, i = meta.get("author", ""), meta.get("illus", "")
    if a and i and a != i:
        return f"文 / {a}    图 / {i}"
    return f"{a or i}  著" if (a or i) else ""


def render_cover(bk, pages):
    from PIL import ImageDraw, ImageStat
    img = bk.canvas()
    info = {}
    path = bk.meta.get("cover_path") or next((p["img_path"] for p in pages if p["img_path"]), None)
    if not bk.meta.get("cover_path"):
        info["cover_from_page"] = bool(path)
    L, T, Rr, B = bk.trim()
    m = bk.m
    if path:
        paste_fill(bk, img, path, (L, T, Rr, B), info)
    d = ImageDraw.Draw(img)
    title = bk.meta.get("title") or "我的绘本"
    px, lines = title_lines(bk, title, bk.tw - 2.4 * m, min(bk.th * 0.13, bk.tw * 0.12))
    top_area = img.crop((int(L), int(T), int(Rr), int(T + bk.th * 0.3)))
    light = lum(ImageStat.Stat(top_area).mean) > 0.55
    fill, stroke = ((60, 40, 30), (255, 255, 255)) if light else ((255, 255, 255), (60, 40, 30))
    y = T + m * 1.2
    for ln in lines:
        d.text((L + bk.tw / 2, y), ln, font=font(px), fill=fill, anchor="mt", stroke_width=max(2, int(px * 0.07)),
               stroke_fill=stroke)
        y += px * 1.2
    c = credit(bk.meta)
    if c:
        d.text((L + bk.tw / 2, B - m * 1.1), c, font=font(bk.pt(13)), fill=fill, anchor="mb",
               stroke_width=max(2, int(bk.pt(1.5))), stroke_fill=stroke)
    return img, info


def render_title_page(bk):
    from PIL import ImageDraw
    img = bk.canvas()
    d = ImageDraw.Draw(img)
    L, T, Rr, B = bk.trim()
    title = bk.meta.get("title") or "我的绘本"
    px, lines = title_lines(bk, title, bk.tw - 3 * bk.m, bk.pt(34))
    y = T + bk.th * 0.34
    for ln in lines:
        d.text((L + bk.tw / 2, y), ln, font=font(px), fill=INK, anchor="mm")
        y += px * 1.3
    c = credit(bk.meta)
    if c:
        d.text((L + bk.tw / 2, y + bk.pt(10)), c, font=font(bk.pt(13)), fill=INK, anchor="mm")
    ded = bk.meta.get("dedication", "")
    if ded:
        info = {}
        text_block(bk, d, ded, (L + bk.m * 2, T + bk.th * 0.62, Rr - bk.m * 2, B - bk.m * 1.5), info,
                   min(16, bk.age[1]), (110, 100, 90))
    return img, {}


def render_back(bk):
    from PIL import ImageDraw
    img = bk.canvas()
    info = {}
    L, T, Rr, B = bk.trim()
    m = bk.m
    text = bk.meta.get("back", "")
    pic = bk.meta.get("back_path")
    if pic:
        bottom = T + bk.th * (0.5 if text else 0.75)
        paste_fill(bk, img, pic, (L + m * 2, T + m * 1.5, Rr - m * 2, bottom), info, contain=True)
    d = ImageDraw.Draw(img)
    if text:
        top = T + bk.th * (0.55 if pic else 0.2)
        text_block(bk, d, text.replace("\\n", "\n"), (L + m * 1.8, top, Rr - m * 1.8, B - m * 2.2), info, min(18, bk.age[1]))
    d.text((L + bk.tw / 2, B - m), bk.meta.get("title") or "", font=font(bk.pt(11)), fill=(130, 120, 110), anchor="mb")
    return img, info


# ---------------------------------------------------------------- 输出

def build(bk, pages, title_page, pad_to=1):
    """依次产出 (标签, 图, info)。"""
    yield "封面", *render_cover(bk, pages)
    if title_page:
        yield "扉页", *render_title_page(bk)
    for i, pg in enumerate(pages, 1):
        yield str(i), *render_page(bk, pg, i)
    total = 1 + bool(title_page) + len(pages) + 1
    for _ in range((-total) % pad_to):
        yield "空白", bk.canvas(), {}
    yield "封底", *render_back(bk)


def write_pdf(jpgs, path, w_pt, h_pt):
    from reportlab.pdfgen import canvas
    c = canvas.Canvas(str(path), pagesize=(w_pt, h_pt))
    c.setTitle(path.stem)
    for j in jpgs:
        c.drawImage(str(j), 0, 0, w_pt, h_pt)
        c.showPage()
    c.save()


def write_booklet(jpgs, path, page_w, page_h):
    """A4 横放双面打印、短边翻转，对折后从中间钉起来就是一本。"""
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.pdfgen import canvas
    n = len(jpgs)
    SW, SH = landscape(A4)
    half = SW / 2
    k = min((half - 18) / page_w, (SH - 36) / page_h)
    w, h = page_w * k, page_h * k
    c = canvas.Canvas(str(path), pagesize=(SW, SH))
    c.setTitle(path.stem)
    for i in range(n // 4):
        for left, right in ((n - 1 - 2 * i, 2 * i), (2 * i + 1, n - 2 - 2 * i)):
            c.drawImage(str(jpgs[left]), half - w, (SH - h) / 2, w, h)
            c.drawImage(str(jpgs[right]), half, (SH - h) / 2, w, h)
            c.setDash(2, 3)
            c.setStrokeGray(0.75)
            c.line(half, 4, half, 14)
            c.line(half, SH - 14, half, SH - 4)
            c.showPage()
    c.save()
    return n // 4


def contact(thumbs, path):
    from PIL import Image, ImageDraw
    cols = 6
    tw, th = thumbs[0][1].size
    cw, chh = tw + 40, th + 70
    rows = (len(thumbs) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * cw + 40, rows * chh + 40), (238, 238, 238))
    d = ImageDraw.Draw(sheet)
    for i, (lab, t) in enumerate(thumbs):
        x, y = 40 + (i % cols) * cw, 30 + (i // cols) * chh
        sheet.paste(t, (x, y))
        d.rectangle((x - 1, y - 1, x + tw, y + th), outline=(190, 190, 190))
        d.text((x + tw / 2, y + th + 30), lab if lab in ("封面", "封底", "扉页", "空白") else f"第 {lab} 页",
               font=font(26), fill=(70, 70, 70), anchor="mm")
    sheet.save(path)


# ---------------------------------------------------------------- 核对

def collect(bk, meta, pages, infos):
    out = []
    age = bk.age
    if not meta.get("title"):
        out.append(("提醒", "没写书名，封面用了「我的绘本」", "故事文件第一行写「书名：……」，或者加 --title"))
    if infos.get("封面", {}).get("cover_from_page"):
        out.append(("提醒", "没指定封面图，用了第 1 页的图", "单独画一张封面效果更好：故事文件写「封面：图/封面.png」"))
    used = {}
    for i, pg in enumerate(pages, 1):
        if pg["img_path"]:
            used.setdefault(str(pg["img_path"]), []).append(i)
    for p, ns in used.items():
        if len(ns) > 1:
            out.append(("提醒", f"{Path(p).name} 用在了第 {'、'.join(map(str, ns))} 页", "确认是不是写错了"))
    soft, cut = [], []
    for lab, info in infos.items():
        where = lab if lab in ("封面", "封底", "扉页") else f"第 {lab} 页"
        if "missing" in info:
            out.append(("✘", f"{where}缺图：{info['missing'] or '没写图片'}", "检查文件名和路径（相对故事文件所在的文件夹）"))
            continue
        dpi = info.get("dpi")
        if dpi and dpi < 150:
            out.append(("✘", f"{where}的图只有 {dpi:.0f} dpi（原图 {info['src'][0]}×{info['src'][1]}），印出来发糊",
                        "换更大的原图，至少 200 dpi；AI 画的图可以先放大"))
        elif dpi and dpi < 220:
            soft.append(f"{where} {dpi:.0f}")
        if info.get("crop", 0) > 0.25:
            cut.append(f"{where} {info['crop']:.0%}")
        if info.get("dropped"):
            out.append(("提醒", f"{where}的版式是「纯图」，这一页的字没排上", "要字就把版式改成 下文、满版 等"))
        if info.get("overflow"):
            out.append(("✘", f"{where}字太多，最小字号也放不下", "拆成两页，或者换「纯文」「左右」版式"))
    if cut:
        out.append(("提醒", f"这些图比例和版面不一样，四边会裁掉一些：{'；'.join(cut)}",
                    "看一下预览图，重要的东西别被裁掉；换个版式（满版、左右）或者按版面比例画图"))
    if soft:
        out.append(("提醒", f"这些图打印近看有点虚（dpi）：{'；'.join(soft)}", "有更大的原图就换上；只在屏幕上看不用管"))
    for i, pg in enumerate(pages, 1):
        n = len(re.sub(r"\s", "", clean(pg["text"])))
        if n > age[3]:
            out.append(("提醒", f"第 {i} 页 {n} 个字，{age[0] if age[0] < 99 else 8}岁{'以下' if age[0] < 99 else '以上'}的孩子一页 {age[3]} 字以内更合适",
                        "删短一点或拆成两页"))
    if bk.py:
        hits = {}
        for i, pg in enumerate(pages, 1):
            for t, py in tokens(pg["text"], True):
                if t in R.POLY and py and not re.search(re.escape(t) + r"[(（]", pg["text"]):
                    if i not in hits.setdefault(f"{t} {py}", []):
                        hits[f"{t} {py}"].append(i)
        if hits:
            out.append(("提醒", "这些多音字是自动注音的，看一眼对不对：" +
                        "；".join(f"{k}（第 {'、'.join(map(str, v[:4]))} 页）" for k, v in list(hits.items())[:15]),
                        "不对就在故事里写成 长(zhǎng) 这样"))
    words = " ".join([meta.get("title", ""), meta.get("back", "")] + [p["text"] for p in pages])
    found = sorted(set(m.group(0) for m in R.CHARACTERS.finditer(words)))
    if found:
        out.append(("提醒", f"故事里有「{'、'.join(found)}」：这些卡通形象有版权",
                    "自己打印给孩子看没关系；要拿去卖、投稿、发到网上，换成自己的角色"))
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
    if a.age < 1 or a.age > 99:
        raise hk.UserError("--age 写 1~99")
    meta, pages = load_book(a)
    bk = Book(a, meta)
    title_page = bool(a.title_page or meta.get("dedication"))
    return bk, meta, pages, title_page


def cmd_make(a):
    from PIL import Image
    bk, meta, pages, title_page = prepare(a)
    name = re.sub(r'[\\/:*?"<>|\s]+', "_", meta.get("title") or "我的绘本")
    base = Path(a.out).expanduser() if a.out else Path.cwd()
    d = hk.new_path(base / f"绘本-{name}")
    d.mkdir(parents=True)
    infos, thumbs = {}, []
    w_pt, h_pt = bk.W / bk.dpi * 72, bk.H / bk.dpi * 72
    with tempfile.TemporaryDirectory() as tmp:
        jpgs = []
        for i, (lab, img, info) in enumerate(build(bk, pages, title_page, 4 if a.booklet else 1)):
            infos[lab] = info
            j = Path(tmp) / f"{i:03d}.jpg"
            img.save(j, "JPEG", quality=92, dpi=(bk.dpi, bk.dpi))
            t = img.crop((bk.bp, bk.bp, bk.bp + bk.tw, bk.bp + bk.th))
            t.thumbnail((360, 360), Image.LANCZOS)
            thumbs.append((lab, t))
            jpgs.append(j)
        pdf = d / f"{name}.pdf"
        write_pdf(jpgs, pdf, w_pt, h_pt)
        sheets = 0
        if a.booklet:
            bl = d / f"{name}-A4双面打印拼版.pdf"
            sheets = write_booklet(jpgs, bl, bk.tw / bk.dpi * 72, bk.th / bk.dpi * 72)
    contact(thumbs, d / "预览.png")
    n = len(jpgs)
    print(f"《{meta.get('title') or '我的绘本'}》{bk.size_name}（{bk.wcm:g}×{bk.hcm:g} cm），共 {n} 页："
          f"封面{'、扉页' if title_page else ''}、内页 {len(pages)} 页、封底"
          + (f"，补了 {n - len(pages) - 2 - title_page} 页空白凑 4 的倍数" if n - len(pages) - 2 - title_page else ""))
    print(f"版式：{bk.layout}；正文字号最大 {bk.age[1]} pt（按 {a.age} 岁）" + ("；带拼音" if bk.py else "")
          + (f"；出血 {bk.bleed:g} mm" if bk.bleed else ""))
    print(f"\nPDF：{pdf}")
    if a.booklet:
        print(f"拼版：{bl}（{sheets} 张 A4，双面打印选「短边翻转」，整叠对折，在折线上钉两个钉）")
    print(f"预览：{d / '预览.png'}\n")
    if not a.booklet and n % 4:
        print(f"拿去印厂骑马钉要 4 的倍数页（现在 {n} 页），加 --booklet 会自动补空白页；胶装不用管。")
    if not bk.bleed:
        print("拿去印厂印的话加 --bleed 3（四周各多 3 mm 出血）；家里打印不用加。\n")
    return show_issues(collect(bk, meta, pages, infos))


def cmd_check(a):
    a.dpi = 100
    bk, meta, pages, title_page = prepare(a)
    infos = {lab: info for lab, _, info in build(bk, pages, title_page)}
    print(f"《{meta.get('title') or '（没写书名）'}》{bk.size_name}，内页 {len(pages)} 页，"
          f"有图 {sum(1 for p in pages if p['img'])} 页、有字 {sum(1 for p in pages if p['text'])} 页\n")
    return show_issues(collect(bk, meta, pages, infos))


STORY = """书名：小熊去看海
作者：豆豆和妈妈
封面：图/封面.png
扉页：献给第一次看到大海的你
封底：小熊从来没有见过海。\\n它背(bēi)上小书包，一步一步走到了海边。
版式：下文

---
图：图/01.png
小熊住在大森林里。
它从来没有见过海。
---
图：图/02.png
“海是什么样子的呢？”
小熊背(bēi)上小书包，出发了。
---
图：图/03.png
它走过长(cháng)长的小路，
翻过一座又一座山。
---
图：图/04.png
版式：满版
哗——哗——
小熊听见了海浪的声音。
---
图：图/05.png
海好大好大，
比整个森林还要大。
---
图：图/06.png
天黑了，小熊躺在沙滩上，
数(shǔ)着天上的星星，慢慢睡着了。
"""


def draw_scene(kind, w=2400, h=1800):
    from PIL import Image, ImageDraw
    img = Image.new("RGB", (w, h))
    d = ImageDraw.Draw(img)
    night = kind == 6
    top, bot = ((25, 35, 80), (70, 80, 140)) if night else ((150, 205, 240), (225, 242, 252))
    for y in range(h):
        t = y / h
        d.line((0, y, w, y), fill=tuple(int(a + (b - a) * t) for a, b in zip(top, bot)))
    if night:
        for i in range(40):
            x, y = (i * 397) % w, (i * 211) % int(h * 0.5)
            d.ellipse((x, y, x + 8, y + 8), fill=(255, 245, 200))
        d.ellipse((w * 0.75, h * 0.08, w * 0.75 + 120, h * 0.08 + 120), fill=(255, 240, 190))
    else:
        d.ellipse((w * 0.78, h * 0.08, w * 0.78 + 170, h * 0.08 + 170), fill=(255, 205, 80))
    ground = h * 0.68
    if kind in (1, 2, 3, 0):
        d.rectangle((0, ground, w, h), fill=(140, 195, 110))
        for i in range(7 if kind != 3 else 3):
            x = 60 + i * 230
            d.rectangle((x + 45, ground - 120, x + 75, ground + 10), fill=(120, 85, 55))
            d.ellipse((x, ground - 320, x + 120, ground - 90), fill=(60, 140, 75))
        if kind == 3:
            d.polygon([(w * 0.35, ground), (w * 0.62, h * 0.25), (w * 0.9, ground)], fill=(110, 160, 120))
            d.polygon([(w * 0.55, ground), (w * 0.8, h * 0.35), (w * 1.05, ground)], fill=(90, 145, 105))
            d.line([(w * 0.1, h), (w * 0.3, ground + 60), (w * 0.6, ground + 20)], fill=(225, 200, 150), width=40)
    else:
        d.rectangle((0, h * 0.5, w, ground), fill=(40, 110, 180) if not night else (30, 50, 100))
        for i in range(0, w, 160):
            d.arc((i, h * 0.5 + 40, i + 160, h * 0.5 + 120), 200, 340, fill=(230, 245, 255), width=8)
        d.rectangle((0, ground, w, h), fill=(240, 215, 160) if not night else (150, 130, 100))
    bx = {0: 0.45, 1: 0.3, 2: 0.55, 3: 0.2, 4: 0.4, 5: 0.6, 6: 0.4}[kind]
    x, y, s = w * bx, ground - 40, 1.0
    if kind == 6:
        d.ellipse((x - 140, y + 20, x + 220, y + 150), fill=(150, 100, 60))
        d.ellipse((x - 230, y - 10, x - 90, y + 130), fill=(150, 100, 60))
        return img
    d.ellipse((x - 110 * s, y - 180 * s, x + 110 * s, y + 60 * s), fill=(150, 100, 60))
    d.ellipse((x - 90 * s, y - 330 * s, x + 90 * s, y - 150 * s), fill=(150, 100, 60))
    for ex in (-75, 75):
        d.ellipse((x + ex * s - 35, y - 365 * s, x + ex * s + 35, y - 295 * s), fill=(150, 100, 60))
    for ex in (-35, 35):
        d.ellipse((x + ex - 12, y - 270, x + ex + 12, y - 246), fill=(40, 30, 25))
    d.ellipse((x - 40, y - 225, x + 40, y - 175), fill=(225, 190, 150))
    if kind == 2:
        d.rounded_rectangle((x + 70, y - 150, x + 150, y - 30), radius=20, fill=(230, 90, 70))
    return img


def cmd_sample(a):
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    d = hk.new_path(out / "示例绘本")
    (d / "图").mkdir(parents=True)
    (d / "故事.txt").write_text(STORY, encoding="utf-8")
    draw_scene(0, 2400, 2400).save(d / "图" / "封面.png")
    for i in range(1, 7):
        draw_scene(i).save(d / "图" / f"{i:02d}.png")
    print(f"示例：{d}（故事.txt + 图/ 里 7 张图）")
    print("写法：开头几行写书名、作者、封面、扉页、封底、版式；下面每页用 --- 隔开，「图：」写图片路径，其余是这一页的字。")
    print(f"试一下：make \"{d / '故事.txt'}\" --pinyin --booklet")
    return 0


def doctor():
    import PIL
    import reportlab
    print(f"Python {sys.version.split()[0]}，Pillow {PIL.__version__}，reportlab {reportlab.Version}")
    try:
        import pypinyin
        print(f"pypinyin {pypinyin.__version__}（加拼音用）")
    except ImportError:
        print("没装 pypinyin：--pinyin 用不了")
    hit = [p for p, _ in FONTS if os.path.exists(p)]
    print(f"中文字体：{hit[0] if hit else '没找到（用 --font 指定）'}")
    print("开本：" + "；".join(f"{k}（{v[2]}）" for k, v in R.SIZES.items()))
    print("版式：" + "；".join(f"{k}（{v}）" for k, v in R.LAYOUTS.items()))
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。" if hit else "结论：能用，但要用 --font 指定一个中文字体文件。")
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(prog="book.py", description=__doc__)
    s = ap.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c):
        c.add_argument("story", nargs="?", help="故事文件 txt / md / docx，或 xlsx / csv（列：图片、文字、版式）")
        c.add_argument("--images", help="图片文件夹：按文件名顺序一页一张；封面.png、封底.png 自动认")
        c.add_argument("--title", help="书名")
        c.add_argument("--author", help="作者")
        c.add_argument("--illus", help="画画的人")
        c.add_argument("--size", default="方20", help="开本：" + "、".join(R.SIZES) + "，或 宽x高（cm）")
        c.add_argument("--layout", help="默认版式：" + "、".join(R.LAYOUTS) + "（默认 下文）")
        c.add_argument("--age", type=int, default=5, help="给几岁的孩子看，定字号，默认 5")
        c.add_argument("--pinyin", action="store_true", help="字上面加拼音")
        c.add_argument("--paper", default="米白", help="纸色：" + "、".join(R.PAPER) + "，或 #RRGGBB")
        c.add_argument("--align", default="中", choices=["中", "左"], help="文字居中还是靠左")
        c.add_argument("--title-page", action="store_true", help="加扉页（写了「扉页：」会自动加）")
        c.add_argument("--no-num", action="store_true", help="不印页码")
        c.add_argument("--bleed", type=float, default=0, help="出血（毫米），印厂一般要 3；家里打印不加")
        c.add_argument("--font", help="字体文件 .ttf / .ttc / .otf")
    c = s.add_parser("make", help="排成绘本 PDF + 预览图（可加 A4 双面打印拼版）")
    common(c)
    c.add_argument("--booklet", action="store_true", help="另出 A4 双面打印、对折装订的拼版 PDF（自动补成 4 的倍数页）")
    c.add_argument("--dpi", type=int, default=300, choices=[150, 200, 300])
    c.add_argument("--out")
    c = s.add_parser("check", help="只核对，不出文件")
    common(c)
    c = s.add_parser("sample", help="出示例故事和图片")
    c.add_argument("--out")
    return hk.run(ap, {"make": cmd_make, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
