"""涂色卡：照片、图片转成涂色线稿；数字填色（按数字涂色，带色号对照）；方格临摹；几张图排成 A4 打印页
（本机免费）；按主题让模型画儿童涂色卡、成人曼陀罗涂色（要 Key）。

出的东西默认放在「涂色卡」文件夹：每张图一个 PNG，另有排好的 A4 PDF，直接打印。
"""
from __future__ import annotations

import argparse
import hashlib
import sys
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import hk_paid as pay
import hk_route as hk

OUT = "涂色卡"
MODEL = "seedream-5.0"
MODELS = {"seedream-5.0": ("1728x2304", 0.25), "gpt-image-2-count": ("1024x1536", 0.2)}
IMG_EXT = (".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff", ".heic")
DPI = 200
A4 = (1654, 2339)                     # 200dpi 的 A4
MARGIN = 110
AGES = {
    "3-5": "给 3～5 岁小朋友：线条很粗（像粗马克笔），形状大而简单、圆润，画面只有 1～3 个主要东西，没有细碎背景，每块区域都很大，方便小手涂",
    "6-8": "给 6～8 岁小朋友：线条较粗，主体清楚，可以有简单的背景（草地、云朵、太阳、房子），细节适中，每块区域不要太小",
    "9-12": "给 9～12 岁孩子：线条中等粗细，细节较多，有完整的场景，可以有花纹和装饰",
    "成人": "给成人解压涂色：曼陀罗、禅绕画风格，细线，图案对称、密集、精细，有大量可以涂的小区域",
}
AGE_ALIAS = {"3": "3-5", "4": "3-5", "5": "3-5", "幼儿": "3-5", "幼儿园": "3-5", "小班": "3-5", "中班": "3-5", "大班": "3-5",
             "6": "6-8", "7": "6-8", "8": "6-8", "低年级": "6-8", "9": "9-12", "10": "9-12", "11": "9-12", "12": "9-12",
             "高年级": "9-12", "大人": "成人", "成年": "成人", "曼陀罗": "成人", "adult": "成人"}
FONTS = ["/System/Library/Fonts/PingFang.ttc", "/System/Library/Fonts/Hiragino Sans GB.ttc", "/System/Library/Fonts/STHeiti Medium.ttc",
         "C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/simhei.ttf", "C:/Windows/Fonts/simsun.ttc"]
LINUX = ["NotoSansCJK", "NotoSansSC", "SourceHanSans", "wqy-microhei", "wqy-zenhei", "DroidSansFallback", "DejaVuSans."]
_font_cache: dict = {}


# ---------------------------------------------------------------- 通用

def need_pil():
    try:
        import numpy  # noqa: F401
        from PIL import Image  # noqa: F401
    except ImportError:
        raise hk.UserError("缺少 Pillow 或 numpy，先运行 doctor") from None


def font_file() -> str:
    for p in FONTS:
        if Path(p).is_file():
            return p
    for d in ("/usr/share/fonts", "/usr/local/share/fonts", str(Path.home() / ".fonts"), str(Path.home() / ".local/share/fonts")):
        if Path(d).is_dir():
            for key in LINUX:
                hit = [h for h in sorted(Path(d).rglob(f"*{key}*")) if h.suffix.lower() in (".ttf", ".ttc", ".otf")]
                if hit:
                    return str(hit[0])
    return ""


def font(size: int):
    from PIL import ImageFont
    if size not in _font_cache:
        f = font_file()
        _font_cache[size] = ImageFont.truetype(f, size) if f else ImageFont.load_default()
    return _font_cache[size]


def open_image(p: Path):
    from PIL import Image, ImageOps
    if p.suffix.lower() == ".heic":
        try:
            import pillow_heif  # type: ignore
            pillow_heif.register_heif_opener()
        except ImportError:
            raise hk.UserError("HEIC 照片请先在手机或电脑上另存为 JPG 再用") from None
    try:
        im = ImageOps.exif_transpose(Image.open(p))
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"{p.name} 打不开：{e}") from None
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        bg = Image.new("RGBA", im.size, "white")
        bg.alpha_composite(im)
        im = bg
    return im.convert("RGB")


def fit(im, side: int):
    from PIL import Image
    s = side / max(im.size)
    return im.resize((max(1, round(im.width * s)), max(1, round(im.height * s))), Image.LANCZOS)


def images_of(items: list[str]) -> list[Path]:
    out = []
    for x in items:
        p = Path(x).expanduser()
        if p.is_dir():
            out += sorted(f for f in p.iterdir() if f.suffix.lower() in IMG_EXT and not f.name.startswith("."))
        elif p.is_file():
            if p.suffix.lower() not in IMG_EXT:
                raise hk.UserError(f"{p.name} 不是图片（jpg、png、webp、bmp、tif）")
            out.append(p)
        else:
            raise hk.UserError(f"找不到：{x}")
    if not out:
        raise hk.UserError("没有找到图片")
    return out


def out_root(a) -> Path:
    return Path(getattr(a, "out", None) or OUT).expanduser()


# ---------------------------------------------------------------- 连通区域（不用 scipy）

def label_runs(arr, skip=None, eight=False):
    """同值相连的区域编号（按行的游程合并）。返回 (编号图, 区域数)；skip 的值编号为 -1"""
    import numpy as np
    h, w = arr.shape
    chg = np.ones((h, w), bool)
    chg[:, 1:] = arr[:, 1:] != arr[:, :-1]
    rr, ss = np.nonzero(chg)
    ee = np.empty_like(ss)
    ee[:-1] = ss[1:]
    ee[-1] = w
    last = np.ones(len(rr), bool)
    last[:-1] = rr[1:] != rr[:-1]
    ee[last] = w
    vv = arr[rr, ss]
    if skip is not None:
        keep = vv != skip
        rr, ss, ee, vv = rr[keep], ss[keep], ee[keep], vv[keep]
    n = len(rr)
    if n == 0:
        return np.full((h, w), -1, np.int32), 0
    parent = list(range(n))

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x
    bounds = np.searchsorted(rr, np.arange(h + 1)).tolist()
    ex = 1 if eight else 0
    S, E, V = ss.tolist(), ee.tolist(), vv.tolist()
    for row in range(1, h):
        a, b, pa, pb = bounds[row], bounds[row + 1], bounds[row - 1], bounds[row]
        if a == b or pa == pb:
            continue
        j = pa
        for i in range(a, b):
            s, e, v = S[i], E[i], V[i]
            while j < pb and E[j] + ex <= s:
                j += 1
            k = j
            while k < pb and S[k] < e + ex:
                if V[k] == v:
                    x, y = find(i), find(k)
                    if x != y:
                        parent[max(x, y)] = min(x, y)
                k += 1
    roots = np.array([find(i) for i in range(n)], np.int64)
    uniq, lab_of_run = np.unique(roots, return_inverse=True)
    lens = ee - ss
    lab = np.full(h * w, -1, np.int32)
    starts = rr.astype(np.int64) * w + ss
    off = np.repeat(starts - np.concatenate([[0], np.cumsum(lens)[:-1]]), lens) + np.arange(int(lens.sum()))
    lab[off] = np.repeat(lab_of_run, lens)
    return lab.reshape(h, w), len(uniq)


def drop_specks(mask, min_px: int):
    """去掉小于 min_px 的零碎线头"""
    import numpy as np
    lab, n = label_runs(mask.astype(np.uint8), skip=0, eight=True)
    if n == 0:
        return mask
    sz = np.bincount(lab[lab >= 0], minlength=n)
    keep = np.zeros(n + 1, bool)
    keep[:n] = sz >= min_px
    return keep[lab]


def fill_small(a, min_area: float):
    """面积太小的色块并进周围的色块"""
    import numpy as np
    lab, n = label_runs(a)
    sz = np.bincount(lab.ravel(), minlength=n)
    unk = sz[lab] < min_area
    a = a.copy()
    while unk.any():
        before = int(unk.sum())
        for dy, dx in ((0, 1), (0, -1), (1, 0), (-1, 0)):
            src = np.roll(a, (dy, dx), (0, 1))
            sk = np.roll(unk, (dy, dx), (0, 1))
            if dy:                                    # 卷到对边的那一行、列不算邻居
                sk[0 if dy > 0 else -1, :] = True
            else:
                sk[:, 0 if dx > 0 else -1] = True
            take = unk & ~sk
            a[take] = src[take]
            unk &= ~take
        if int(unk.sum()) == before:
            break
    return a


def boundary(q):
    import numpy as np
    b = np.zeros(q.shape, bool)
    b[:, 1:] |= q[:, 1:] != q[:, :-1]
    b[1:, :] |= q[1:, :] != q[:-1, :]
    return b


def smooth_mask(mask, size, blur: float = 1.5, cut: int = 60):
    """低分辨率的线放大到 size，抹平锯齿"""
    import numpy as np
    from PIL import Image, ImageFilter
    img = Image.fromarray(np.where(mask, 255, 0).astype(np.uint8)).resize(size, Image.BICUBIC)
    return np.asarray(img.filter(ImageFilter.GaussianBlur(blur))) > cut


def ink(mask, thick: int, gray: int = 0):
    """线 → 白底图（带一点抗锯齿）"""
    import numpy as np
    from PIL import Image, ImageFilter
    img = Image.fromarray(np.where(mask, 0, 255).astype(np.uint8))
    if thick > 1:
        img = img.filter(ImageFilter.MinFilter(2 * (thick // 2) + 1))
    img = img.filter(ImageFilter.GaussianBlur(1.1))
    a = np.asarray(img, np.float32)
    a = np.clip((a - 90) * 255 / 110, 0, 255)
    if gray:
        a = gray + a * (255 - gray) / 255
    return Image.fromarray(a.astype(np.uint8))


# ---------------------------------------------------------------- 照片 → 线稿 / 色块

DETAIL = {1: (6, 0.004, 0, 24), 2: (8, 0.0025, 14, 18), 3: (10, 0.0015, 10, 14), 4: (12, 0.0009, 8, 10), 5: (14, 0.0005, 6, 6)}


def lab_of(pal):
    """RGB → CIELAB（D65），算颜色差"""
    import numpy as np
    c = np.array(pal, np.float64) / 255
    c = np.where(c > 0.04045, ((c + 0.055) / 1.055) ** 2.4, c / 12.92)
    xyz = c @ np.array([[0.4124, 0.2126, 0.0193], [0.3576, 0.7152, 0.1192], [0.1805, 0.0722, 0.9505]])
    xyz /= np.array([0.95047, 1.0, 1.08883])
    f = np.where(xyz > 0.008856, np.cbrt(xyz), 7.787 * xyz + 16 / 116)
    return np.stack([116 * f[:, 1] - 16, 500 * (f[:, 0] - f[:, 1]), 200 * (f[:, 1] - f[:, 2])], 1)


def merge_close(q, pal, de: float):
    """颜色很接近的色合成一个（天空渐变那种一圈一圈的线就没了）"""
    import numpy as np
    if de <= 0:
        return q
    L = lab_of(pal)
    par = list(range(len(pal)))

    def find(x):
        while par[x] != x:
            x = par[x]
        return x
    pairs = sorted((float(np.linalg.norm(L[i] - L[j])), i, j) for i in range(len(pal)) for j in range(i + 1, len(pal)))
    for d, i, j in pairs:
        if d < de:
            par[find(j)] = find(i)
    m = np.array([find(i) for i in range(len(pal))])
    return m[q]


def regions(im, colors: int, min_frac: float, work: int = 640):
    """缩小、去噪、减色、并掉小色块。返回 (色号图, 调色板[(r,g,b)])"""
    import numpy as np
    from PIL import Image, ImageFilter
    sm = fit(im, work)
    for _ in range(2):
        sm = sm.filter(ImageFilter.MedianFilter(5))
    qi = sm.quantize(colors=colors, kmeans=3)
    pal = qi.getpalette()[:colors * 3]
    q = np.asarray(Image.fromarray(np.asarray(qi, np.uint8)).filter(ImageFilter.ModeFilter(5)))
    q = fill_small(q, min_frac * q.size)
    return q, [tuple(pal[i * 3:i * 3 + 3]) for i in range(len(pal) // 3)]


def dog_lines(im, t: float):
    """亮度上的轮廓（眼睛、嘴、羽毛这类细节）"""
    import numpy as np
    from PIL import ImageFilter
    g = im.convert("L")
    for _ in range(2):
        g = g.filter(ImageFilter.MedianFilter(5))
    s1 = max(im.size) / 700
    a = np.asarray(g.filter(ImageFilter.GaussianBlur(s1)), np.float32)
    b = np.asarray(g.filter(ImageFilter.GaussianBlur(s1 * 2.5)), np.float32)
    return (a - b) < -t


def to_line(im, detail: int, thick: int, trace: bool):
    im = fit(im, 1400)
    colors, frac, t, de = DETAIL[detail]
    q, pal = regions(im, colors, frac)
    q = fill_small(merge_close(q, pal, de), frac * q.size)
    m = smooth_mask(boundary(q), im.size)
    if t:
        m |= drop_specks(dog_lines(im, t), 150)
    m = drop_specks(m, 50)
    return ink(m, thick, 170 if trace else 0)


# ---------------------------------------------------------------- 数字填色

def lum(c) -> float:
    return 0.299 * c[0] + 0.587 * c[1] + 0.114 * c[2]


def color_name(c) -> str:
    import colorsys
    r, g, b = (x / 255 for x in c)
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    if s < 0.18 or l < 0.08 or l > 0.94:
        return "白" if l > 0.85 else "浅灰" if l > 0.6 else "灰" if l > 0.3 else "深灰" if l > 0.12 else "黑"
    hue = h * 360
    names = [(15, "红"), (40, "橙"), (55, "黄"), (70, "黄"), (160, "绿"), (195, "青"), (255, "蓝"), (290, "紫"), (335, "粉"), (361, "红")]
    base = next(n for lim, n in names if hue < lim)
    if base == "橙" and l < 0.35:
        base = "棕"
    if base == "红" and l > 0.7:
        base = "粉"
    return ("浅" if l > 0.7 else "深" if l < 0.3 else "") + base


def paint_by_number(im, colors: int, detail: int):
    """返回 (数字填色图, 参考色图)，都带底部色号表"""
    import numpy as np
    from PIL import Image, ImageDraw
    frac = {1: 0.004, 2: 0.0025, 3: 0.0015, 4: 0.001, 5: 0.0006}[detail]
    q, pal = regions(im, colors, frac, work=720)
    used = sorted({int(v) for v in np.unique(q)}, key=lambda i: -lum(pal[i]))
    remap = np.zeros(256, np.int32)
    for n, i in enumerate(used):
        remap[i] = n
    q = remap[q]
    pal = [pal[i] for i in used]

    # 每块的标号位置：离边最远的点
    lab, n = label_runs(q)
    inside = ~boundary(q)
    inside[0, :] = inside[-1, :] = inside[:, 0] = inside[:, -1] = False
    dist = np.zeros(q.shape, np.int32)
    cur = inside.copy()
    for _ in range(150):
        if not cur.any():
            break
        dist += cur
        nxt = cur.copy()
        nxt[1:, :] &= cur[:-1, :]
        nxt[:-1, :] &= cur[1:, :]
        nxt[:, 1:] &= cur[:, :-1]
        nxt[:, :-1] &= cur[:, 1:]
        cur = nxt
    key = lab.astype(np.int64) * 1000 + dist
    best = np.full(n, -1, np.int64)
    np.maximum.at(best, lab.ravel(), key.ravel())
    hit = np.nonzero(key.ravel() == best[lab.ravel()])[0]
    _, first = np.unique(lab.ravel()[hit], return_index=True)
    pts = hit[first]

    out = fit(im, 2000).size
    sc = out[0] / q.shape[1]
    big = smooth_mask(boundary(q), out, 1.2, 70)
    line = ink(big, 2, 110).convert("RGB")
    ref = Image.fromarray(np.array(pal, np.uint8)[np.asarray(Image.fromarray(q.astype(np.uint8)).resize(out, Image.NEAREST))])
    ref.paste((90, 90, 90), mask=Image.fromarray(np.where(big, 255, 0).astype(np.uint8)))
    d = ImageDraw.Draw(line)
    W = q.shape[1]
    for p in pts:
        y, x = divmod(int(p), W)
        r = dist[y, x] * sc
        fs = int(max(15, min(46, r * 1.1)))
        num = str(int(q[y, x]) + 1)
        d.text((x * sc, y * sc), num, fill=(70, 70, 70), font=font(fs), anchor="mm")
    return legend(line, pal), legend(ref, pal)


def legend(img, pal):
    from PIL import Image, ImageDraw
    rows = (len(pal) + 7) // 8
    per = (len(pal) + rows - 1) // rows
    cell = img.width // per
    sw = min(90, cell - 30)
    h = rows * (sw + 70) + 30
    out = Image.new("RGB", (img.width, img.height + h), "white")
    out.paste(img, (0, 0))
    d = ImageDraw.Draw(out)
    for i, c in enumerate(pal):
        r, k = divmod(i, per)
        x = k * cell + cell // 2
        y = img.height + 30 + r * (sw + 70)
        d.rounded_rectangle((x - sw // 2, y, x + sw // 2, y + sw), 12, fill=c, outline=(120, 120, 120), width=2)
        d.text((x, y + sw // 2), str(i + 1), fill=(0, 0, 0) if lum(c) > 110 else (255, 255, 255), font=font(34), anchor="mm")
        d.text((x, y + sw + 26), color_name(c), fill=(60, 60, 60), font=font(24), anchor="mm")
    return out


# ---------------------------------------------------------------- 方格临摹

def grid_pair(im, n: int):
    from PIL import Image, ImageDraw
    im = fit(im, 1600)
    cell = im.width / n if im.width >= im.height else im.height / n
    cols, rows = round(im.width / cell), round(im.height / cell)
    cell = int(min(im.width / cols, im.height / rows))
    im = im.crop((0, 0, cols * cell, rows * cell))
    pad = 50
    pics = []
    for blank in (False, True):
        base = Image.new("RGB", (cols * cell + pad, rows * cell + pad), "white")
        if not blank:
            base.paste(im, (pad, pad))
        d = ImageDraw.Draw(base)
        col = (190, 190, 190) if blank else (230, 60, 60)
        for i in range(cols + 1):
            d.line((pad + i * cell, pad, pad + i * cell, pad + rows * cell), fill=col, width=3)
        for j in range(rows + 1):
            d.line((pad, pad + j * cell, pad + cols * cell, pad + j * cell), fill=col, width=3)
        for i in range(cols):
            d.text((pad + i * cell + cell // 2, pad // 2), chr(65 + i) if i < 26 else str(i + 1), fill=(90, 90, 90), font=font(32), anchor="mm")
        for j in range(rows):
            d.text((pad // 2, pad + j * cell + cell // 2), str(j + 1), fill=(90, 90, 90), font=font(32), anchor="mm")
        pics.append(base)
    return pics


# ---------------------------------------------------------------- 排 A4

def pages(pics, per: int = 1, title: str = "", name: bool = True, captions: list[str] | None = None):
    """把图排进 A4 竖版：每页 per 张（1/2/4/6），顶上可以有标题和「姓名、日期」"""
    from PIL import Image, ImageDraw
    cols, rows = {1: (1, 1), 2: (1, 2), 4: (2, 2), 6: (2, 3)}.get(per, (1, 1))
    out = []
    for start in range(0, len(pics), cols * rows):
        pg = Image.new("RGB", A4, "white")
        d = ImageDraw.Draw(pg)
        top = MARGIN
        if title:
            d.text((A4[0] // 2, top + 30), title, fill=(0, 0, 0), font=font(64), anchor="mm")
            top += 90
        if name:
            d.text((A4[0] - MARGIN, top + 18), "姓名：__________    日期：__________", fill=(60, 60, 60), font=font(34), anchor="rm")
            top += 70
        cw = (A4[0] - 2 * MARGIN - (cols - 1) * 40) // cols
        ch = (A4[1] - top - MARGIN - (rows - 1) * 40) // rows
        for k, im in enumerate(pics[start:start + cols * rows]):
            r, c = divmod(k, cols)
            cap = captions[start + k] if captions else ""
            box_h = ch - (50 if cap else 0)
            s = min(cw / im.width, box_h / im.height)
            img = im.resize((max(1, int(im.width * s)), max(1, int(im.height * s))), Image.LANCZOS)
            x = MARGIN + c * (cw + 40) + (cw - img.width) // 2
            y = top + r * (ch + 40) + (box_h - img.height) // 2
            pg.paste(img, (x, y))
            if per > 1 or cap:
                d.rectangle((MARGIN + c * (cw + 40) - 4, top + r * (ch + 40) - 4, MARGIN + c * (cw + 40) + cw + 4,
                             top + r * (ch + 40) + ch + 4), outline=(200, 200, 200), width=2)
            if cap:
                d.text((MARGIN + c * (cw + 40) + cw // 2, top + r * (ch + 40) + ch - 24), cap, fill=(80, 80, 80), font=font(30), anchor="mm")
        out.append(pg)
    return out


def save_pdf(pgs, path: Path) -> Path:
    path = hk.new_path(path)
    pgs[0].save(path, save_all=True, append_images=pgs[1:], resolution=DPI)
    return path


def save_png(img, path: Path) -> Path:
    path = hk.new_path(path)
    img.save(path)
    return path


# ---------------------------------------------------------------- 本机命令

def cmd_line(a):
    need_pil()
    files, root = images_of(a.images), out_root(a)
    if not 1 <= a.detail <= 5:
        raise hk.UserError("--detail 写 1～5：1 线最少最干净，5 细节最多")
    pics = []
    for f in files:
        img = to_line(open_image(f), a.detail, a.thick, a.trace)
        p = save_png(img, root / f"{f.stem}_{'描线' if a.trace else '线稿'}.png")
        print(f"{f.name} → {p}")
        pics.append(img)
    pdf = save_pdf(pages(pics, a.per, a.title or "", not a.no_name), root / f"{a.title or files[0].stem}_{'描线' if a.trace else '涂色卡'}.pdf")
    print(f"打印用 A4：{pdf}（{len(pics)} 张）")
    print("照片背景乱、光线复杂的，线会碎：可以 --detail 1 或 2 再试，或者先把主体抠出来、换成白底。请打开看一眼再打印。")
    return 0


def cmd_number(a):
    need_pil()
    files, root = images_of(a.images), out_root(a)
    if not 3 <= a.colors <= 24:
        raise hk.UserError("--colors 写 3～24")
    pics, refs = [], []
    for f in files:
        pic, ref = paint_by_number(open_image(f), a.colors, a.detail)
        p1 = save_png(pic, root / f"{f.stem}_数字填色.png")
        p2 = save_png(ref, root / f"{f.stem}_参考色.png")
        print(f"{f.name} → {p1}\n{' ' * len(f.name)}   {p2}（涂好后大概的样子）")
        pics.append(pic)
        refs.append(ref)
    pdf = save_pdf(pages(pics, 1, a.title or "", not a.no_name) + pages(refs, 4 if len(refs) > 1 else 1, "参考色", False),
                   root / f"{a.title or files[0].stem}_数字填色.pdf")
    print(f"打印用 A4：{pdf}（前面是数字填色，最后是参考色）")
    print("每块写着色号，按底下的色号表涂；色块太碎就把 --colors 调小或 --detail 调小。")
    return 0


def cmd_grid(a):
    need_pil()
    files, root = images_of(a.images), out_root(a)
    if not 2 <= a.n <= 26:
        raise hk.UserError("-n 写 2～26（长边分几格）")
    allp = []
    for f in files:
        src, blank = grid_pair(open_image(f), a.n)
        p1 = save_png(src, root / f"{f.stem}_方格原图.png")
        p2 = save_png(blank, root / f"{f.stem}_空白方格.png")
        print(f"{f.name} → {p1}\n{' ' * len(f.name)}   {p2}")
        allp += [src, blank]
    pdf = save_pdf(pages(allp, 2, a.title or "", not a.no_name), root / f"{a.title or files[0].stem}_方格临摹.pdf")
    print(f"打印用 A4：{pdf}（上面原图、下面空白方格，按格子对着画）")
    return 0


def cmd_sheet(a):
    need_pil()
    files, root = images_of(a.images), out_root(a)
    pics = [open_image(f) for f in files]
    caps = [f.stem for f in files] if a.caption else None
    pdf = save_pdf(pages(pics, a.per, a.title or "", not a.no_name, caps), root / f"{a.title or '涂色卡'}_打印.pdf")
    print(f"{len(pics)} 张排成 {(len(pics) + a.per - 1) // a.per} 页 A4：{pdf}")
    return 0


# ---------------------------------------------------------------- 要 Key：按主题画涂色卡

def age_of(x: str) -> str:
    x = (x or "6-8").strip().replace("岁", "").replace("～", "-").replace("~", "-")
    if x in AGES:
        return x
    if x in AGE_ALIAS:
        return AGE_ALIAS[x]
    raise hk.UserError(f"--age 写 3-5、6-8、9-12 或 成人（现在是「{x}」）")


def draw_prompt(topic: str, age: str) -> str:
    return (f"一张黑白涂色卡线稿，画的是：{topic}。{AGES[age]}。"
            "纯白背景，只有干净的黑色轮廓线，线条闭合、粗细均匀；不要任何填色、灰色、阴影、渐变、网点、素描排线；"
            "不要文字、字母、数字、水印、签名、边框。主体完整居中，四周留白。")


def clean_drawing(raw: bytes):
    """生成的图 → 纯黑白线稿：去灰、去杂点"""
    import io

    import numpy as np
    from PIL import Image, ImageFilter
    im = Image.open(io.BytesIO(raw)).convert("L")
    a = np.asarray(im, np.float32)
    dark = a < 150
    keep = drop_specks(dark, max(20, a.size // 200000))
    near = np.asarray(Image.fromarray(np.where(keep, 0, 255).astype(np.uint8)).filter(ImageFilter.MinFilter(5))) < 128
    a = np.where(near, a, 255)
    a = np.clip((a - 70) * 255 / (215 - 70), 0, 255)
    return Image.fromarray(a.astype(np.uint8))


def topics_of(a) -> list[str]:
    ts = [t.strip() for t in a.topics if t.strip()]
    if a.list:
        f = hk.need_file(a.list, ".txt", ".md", ".docx")
        ts += [ln.strip().lstrip("-*0123456789.、） ").strip() for ln in hk.read_text(f).splitlines()]
    ts = [t for t in ts if t and not t.startswith("#")]
    if not ts:
        raise hk.UserError("写要画什么，比如 draw \"小恐龙在草地上踢球\"；多个主题用 --list 主题.txt（一行一个）")
    return ts


def cmd_draw(a):
    need_pil()
    ts, age = topics_of(a), age_of(a.age)
    if a.model not in MODELS:
        raise hk.UserError(f"--model 写 {'、'.join(MODELS)}")
    if not 1 <= a.n <= 6:
        raise hk.UserError("-n 每个主题画几张，1～6")
    size, fallback = MODELS[a.model]
    unit = pay.unit_price(a.model, fallback)
    jobs = [(t, i) for t in ts for i in range(a.n)]
    print(f"{len(ts)} 个主题 × 每个 {a.n} 张 = {len(jobs)} 张；年龄：{age}；模型 {a.model}，每张约 {pay.money(unit)}")
    for t in ts[:12]:
        print(f"  - {t}")
    if len(ts) > 12:
        print(f"  …… 一共 {len(ts)} 个")
    sends = f"每张一段文字提示（主题 + 涂色卡要求），例如：{draw_prompt(ts[0], age)[:90]}……；不发图片"
    if not pay.quote(f"按主题画 {len(jobs)} 张涂色卡线稿", unit * len(jobs), sends, a.yes,
                     "上游偶尔一次多给一张，也按张扣，多的会一起存下"):
        return 0
    key, before = pay.begin(unit * len(jobs))
    root = out_root(a)
    raw_dir = root / ".原图"
    raw_dir.mkdir(parents=True, exist_ok=True)

    def one(job):
        t, i = job
        try:
            return job, pay.image(a.model, draw_prompt(t, age), size, key), ""
        except pay.Unsure as e:
            return job, [], f"{e}（可能已经扣费）"
        except hk.UserError as e:
            return job, [], str(e)

    done, pics, caps, bad = 0, [], [], []
    with ThreadPoolExecutor(3) as ex:
        for (t, i), outs, err in ex.map(one, jobs):
            if err:
                bad.append(f"{t}：{err}")
                print(f"× {t}：{err}")
                continue
            for k, raw in enumerate(outs):
                tag = hashlib.sha1(raw).hexdigest()[:6]
                (raw_dir / f"{t[:20]}_{tag}.png").write_bytes(raw)
                img = clean_drawing(raw)
                p = save_png(img, root / f"{t[:20]}_{i + 1}{'' if not k else f'_{k + 1}'}.png")
                print(f"✓ {t} → {p}")
                pics.append(img)
                caps.append(t if a.caption else "")
                done += 1
    if pics:
        pdf = save_pdf(pages(pics, a.per, a.title or "", not a.no_name, caps if a.caption else None),
                       root / f"{a.title or ts[0][:20]}_涂色卡.pdf")
        print(f"\n画好 {done} 张；打印用 A4：{pdf}")
    if bad:
        print(f"没画成 {len(bad)} 张，见上面")
    pay.finish(key, before)
    print("模型画的偶尔有多余的手指、断线、没闭合的地方，请打开每张看一眼再打印；不满意的那张可以单独再画（会再收一次钱）。")
    return 0 if pics else 1


# ---------------------------------------------------------------- 检查

def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    for mod, why in (("PIL", "出图"), ("numpy", "线稿、数字填色")):
        try:
            __import__(mod)
            print(f"  {mod}：有（{why}）")
        except ImportError:
            print(f"  {mod}：没有（{why}用不了）")
    f = font_file()
    print(f"  中文字体：{f or '没找到（页面上的「姓名」「标题」会显示成方块；Linux 可以装 fonts-noto-cjk）'}")
    print("Key：" + ("已配置" if pay.get_key() else "还没配（只有按主题画涂色卡这一步要）"))
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="cl.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c, per=1):
        c.add_argument("--title", help="打印页顶上的标题")
        c.add_argument("--no-name", action="store_true", help="页面上不要「姓名、日期」")
        c.add_argument("--per", type=int, default=per, choices=[1, 2, 4, 6], help="每页几张")
        c.add_argument("--out", help=f"放在哪个文件夹（默认「{OUT}」）")

    c = s.add_parser("line", help="照片、图片 → 涂色线稿（本机）")
    c.add_argument("images", nargs="+")
    c.add_argument("--detail", type=int, default=2, help="1～5，越大线越多")
    c.add_argument("--thick", type=int, default=3, help="线粗 1～7")
    c.add_argument("--trace", action="store_true", help="浅灰线，给小朋友描")
    common(c)
    c = s.add_parser("number", help="数字填色：按色号涂（本机）")
    c.add_argument("images", nargs="+")
    c.add_argument("--colors", type=int, default=10)
    c.add_argument("--detail", type=int, default=2, help="1～5，越大色块越碎")
    common(c)
    c = s.add_parser("grid", help="方格临摹：原图加格子 + 空白格子（本机）")
    c.add_argument("images", nargs="+")
    c.add_argument("-n", type=int, default=6, help="长边分几格")
    common(c, 2)
    c = s.add_parser("sheet", help="几张图排成 A4 打印页（本机）")
    c.add_argument("images", nargs="+")
    c.add_argument("--caption", action="store_true", help="每张下面写文件名")
    common(c)
    c = s.add_parser("draw", help="按主题画涂色卡（要 Key）")
    c.add_argument("topics", nargs="*")
    c.add_argument("--list", help="主题文件，一行一个")
    c.add_argument("--age", default="6-8", help="3-5 / 6-8 / 9-12 / 成人")
    c.add_argument("-n", type=int, default=1, help="每个主题画几张")
    c.add_argument("--model", default=MODEL)
    c.add_argument("--caption", action="store_true", help="每张下面写主题")
    c.add_argument("--yes", action="store_true")
    common(c)
    return hk.run(p, {"line": cmd_line, "number": cmd_number, "grid": cmd_grid, "sheet": cmd_sheet, "draw": cmd_draw}, argv)


if __name__ == "__main__":
    sys.exit(main())
