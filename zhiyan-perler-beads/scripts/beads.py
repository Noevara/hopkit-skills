"""拼豆图纸·十字绣图纸：照片或像素画变成带格子和色号的图纸。按色卡配色、限制颜色数，
出效果预览、分块打印的图纸 PDF（拼豆一块板一页）、用料表 Excel（每种颜色几颗 / 几针、要几支线）。
全部在本机做，免费、不用 Key。"""
from __future__ import annotations

import argparse
import csv
import math
import os
import re
import sys
from collections import Counter, deque
from pathlib import Path

import beads_rules as R
import hk_route as hk

FONTS = [r"AlibabaPuHuiTi.*-(85-Bold|75-SemiBold|65-Medium)", r"(SourceHanSans|NotoSansCJK|NotoSansSC).*(Bold|Medium)",
         r"HarmonyOS_Sans_SC_(Bold|Medium)", r"MiSans-(Bold|Semibold|Medium)", r"wqy-(zenhei|microhei)", r"STHeiti Medium",
         r"Hiragino Sans GB", r"msyhbd", r"msyh\.", r"simhei", r"PingFang"]
IMG = (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif")
DPI = 200
_path, _font = {}, {}


def font_dirs():
    home = Path.home()
    win = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    local = Path(os.environ.get("LOCALAPPDATA", str(home))) / "Microsoft" / "Windows" / "Fonts"
    return [Path("/System/Library/Fonts"), Path("/Library/Fonts"), home / "Library" / "Fonts", win, local,
            Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), home / ".local" / "share" / "fonts", home / ".fonts"]


def find_font(custom=None):
    if "f" in _path:
        return _path["f"]
    if custom:
        f = Path(custom).expanduser()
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
    for pat in FONTS:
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


# ---------- 色卡 ----------
def hex_rgb(h):
    h = h.strip().lstrip("#")
    if not re.fullmatch(r"[0-9a-fA-F]{6}", h):
        raise ValueError(f"颜色要写成 #RRGGBB：{h}")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def load_palette(path=None, only=None):
    if path:
        f = hk.need_file(path, ".csv", ".txt")
        rows = []
        raw = f.read_bytes()
        text = None
        for enc in ("utf-8-sig", "gbk"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        for i, row in enumerate(csv.reader((text or "").splitlines())):
            row = [c.strip() for c in row if c.strip()]
            if len(row) < 2 or row[0] in ("色号", "code"):
                continue
            hx = next((c for c in row[1:] if re.fullmatch(r"#?[0-9a-fA-F]{6}", c)), None)
            if not hx:
                raise hk.UserError(f"色卡第 {i + 1} 行没有 #RRGGBB 颜色：{','.join(row)}")
            name = next((c for c in row[1:] if c != hx), row[0])
            rows.append((row[0], name, "#" + hx.lstrip("#")))
        if len(rows) < 2:
            raise hk.UserError("色卡里至少要两种颜色，每行写：色号,名称,#RRGGBB")
    else:
        rows = list(R.PALETTE)
    if only:
        want = {x.strip().upper() for x in re.split(r"[,，、\s]+", only) if x.strip()}
        rows = [r for r in rows if r[0].upper() in want or r[1] in want]
        if len(rows) < 2:
            raise hk.UserError("--only 里认出的颜色不到两种，写色号或名称，用逗号隔开")
    return [(c, n, hex_rgb(h)) for c, n, h in rows]


def to_lab(rgb):
    import numpy as np
    a = np.asarray(rgb, dtype=float) / 255.0
    a = np.where(a > 0.04045, ((a + 0.055) / 1.055) ** 2.4, a / 12.92)
    m = np.array([[0.4124, 0.3576, 0.1805], [0.2126, 0.7152, 0.0722], [0.0193, 0.1192, 0.9505]])
    xyz = a @ m.T / np.array([0.95047, 1.0, 1.08883])
    f = np.where(xyz > 0.008856, np.cbrt(xyz), 7.787 * xyz + 16 / 116)
    return np.stack([116 * f[..., 1] - 16, 500 * (f[..., 0] - f[..., 1]), 200 * (f[..., 1] - f[..., 2])], axis=-1)


# ---------- 图片变格子 ----------
def pixel_grid(im):
    """像素画（含放大过的）：颜色少、色块边界都在 k 的整数倍上，返回原来的格子大小 k；不是像素画返回 0"""
    import numpy as np
    small = im.convert("RGBA")
    if small.width * small.height > 4_000_000:
        return 0
    a = np.asarray(small)
    flat = a.reshape(-1, 4)
    if len(np.unique(flat[:: max(1, len(flat) // 200000)], axis=0)) > 64:
        return 0
    g = 0
    for arr in (a, a.transpose(1, 0, 2)):
        diff = np.any(arr[:, 1:] != arr[:, :-1], axis=(0, 2))
        for i in np.nonzero(diff)[0]:
            g = math.gcd(g, int(i) + 1)
            if g == 1:
                return 1
    return g or 0


def grid_from_image(im, width, pixel):
    from PIL import Image, ImageOps
    im = ImageOps.exif_transpose(im).convert("RGBA")
    box = im.getchannel("A").point(lambda v: 255 if v >= 128 else 0).getbbox()
    if box and box != (0, 0, im.width, im.height):
        im = im.crop(box)
    if pixel:
        w, h = im.width // pixel, im.height // pixel
        if not width or width == w:
            return im.resize((w, h), Image.NEAREST), True
    h = max(1, round(width * im.height / im.width))
    return im.resize((width, h), Image.BOX), False


def edge_background(rgb, alpha, tol=28.0):
    """从四周往里找和四角颜色相近、连成片的格子当背景"""
    import numpy as np
    h, w = alpha.shape
    corners = [rgb[0, 0], rgb[0, -1], rgb[-1, 0], rgb[-1, -1]]
    ref = Counter(tuple(int(x) for x in c) for c in corners).most_common(1)[0][0]
    lab = to_lab(rgb)
    d = np.linalg.norm(lab - to_lab(np.array(ref)), axis=-1)
    near = (d < tol) | (alpha < 128)
    bg = np.zeros((h, w), bool)
    q = deque((y, x) for y in range(h) for x in (0, w - 1)) + deque((y, x) for x in range(w) for y in (0, h - 1))
    while q:
        y, x = q.popleft()
        if bg[y, x] or not near[y, x]:
            continue
        bg[y, x] = True
        for dy, dx in ((1, 0), (-1, 0), (0, 1), (0, -1)):
            ny, nx = y + dy, x + dx
            if 0 <= ny < h and 0 <= nx < w and not bg[ny, nx]:
                q.append((ny, nx))
    return bg


def quantize(rgb, mask, pal, ncolors):
    """每格配最近的色卡颜色（Lab 距离），颜色多了就把用得最少的并到最近的颜色里。-1 是空格"""
    import numpy as np
    plab = to_lab(np.array([p[2] for p in pal]))
    lab = to_lab(rgb)
    d = np.stack([np.linalg.norm(lab - c, axis=-1) for c in plab], axis=-1)
    idx = d.argmin(-1)
    idx[mask] = -1
    while True:
        used = Counter(idx[idx >= 0].ravel().tolist())
        if len(used) <= ncolors:
            break
        drop = min(used, key=lambda k: used[k])
        keep = [k for k in used if k != drop]
        sel = idx == drop
        idx[sel] = np.array(keep)[d[sel][:, keep].argmin(-1)]
    return idx


def neighbours(idx, y, x):
    h, w = idx.shape
    for dy in (-1, 0, 1):
        for dx in (-1, 0, 1):
            if (dy or dx) and 0 <= y + dy < h and 0 <= x + dx < w:
                yield idx[y + dy, x + dx]


def lonely(idx):
    """四周 8 格都不是同色的单颗（拼的时候最麻烦）"""
    out = []
    h, w = idx.shape
    for y in range(h):
        for x in range(w):
            c = idx[y, x]
            if c >= 0 and all(n != c for n in neighbours(idx, y, x)):
                out.append((y, x))
    return out


def clean(idx):
    n = 0
    for y, x in lonely(idx):
        cnt = Counter(v for v in neighbours(idx, y, x) if v >= 0)
        if cnt:
            idx[y, x] = cnt.most_common(1)[0][0]
            n += 1
    return n


# ---------- 画图 ----------
def luma(c):
    return 0.299 * c[0] + 0.587 * c[1] + 0.114 * c[2]


def preview(idx, pal, mode):
    from PIL import Image, ImageDraw
    h, w = idx.shape
    s = max(8, min(24, 1600 // max(w, h)))
    bead = mode == "拼豆"
    bg = (236, 236, 236) if bead else (247, 244, 236)
    img = Image.new("RGB", (w * s, h * s), bg)
    d = ImageDraw.Draw(img)
    for y in range(h):
        for x in range(w):
            x0, y0, c = x * s, y * s, idx[y, x]
            if c < 0:
                if bead:
                    r = max(1, s // 8)
                    d.ellipse([x0 + s / 2 - r, y0 + s / 2 - r, x0 + s / 2 + r, y0 + s / 2 + r], fill=(210, 210, 210))
                else:
                    d.point([(x0, y0)], fill=(220, 214, 200))
                continue
            col = pal[c][2]
            if bead:
                edge = tuple(max(0, int(v * 0.8)) for v in col)
                d.ellipse([x0 + 0.5, y0 + 0.5, x0 + s - 1, y0 + s - 1], fill=col, outline=edge)
                r = s * 0.17
                hole = tuple(int(v * 0.55 + b * 0.45) for v, b in zip(col, (255, 255, 255) if luma(col) < 128 else (90, 90, 90)))
                d.ellipse([x0 + s / 2 - r, y0 + s / 2 - r, x0 + s / 2 + r, y0 + s / 2 + r], fill=hole)
            else:
                lw = max(2, s // 4)
                d.line([(x0 + 1, y0 + 1), (x0 + s - 2, y0 + s - 2)], fill=col, width=lw)
                d.line([(x0 + s - 2, y0 + 1), (x0 + 1, y0 + s - 2)], fill=col, width=lw)
    return img


def blocks(h, w, mode, board):
    """拼豆一块板一页；十字绣每页 40×50 格"""
    if mode == "拼豆" and board <= 40:
        bw = bh = board
    else:
        bw, bh = 40, 50
    out = []
    for y in range(0, h, bh):
        for x in range(0, w, bw):
            out.append((y, x, min(bh, h - y), min(bw, w - x)))
    return out, bw, bh


A4 = (1654, 2339)
MARGIN = 90


def chart_page(idx, labels, pal, blk, cell_wh, mode, bw_only, title, page_no):
    from PIL import Image, ImageDraw
    y0b, x0b, bh, bw = blk
    W, H = A4
    img = Image.new("RGB", A4, "white")
    d = ImageDraw.Draw(img)
    d.text((MARGIN, 60), title, font=font(40), fill=(40, 40, 40))
    sub = f"第 {page_no} 页 · 行 {y0b + 1}–{y0b + bh}，列 {x0b + 1}–{x0b + bw}"
    d.text((MARGIN, 112), sub, font=font(28), fill=(110, 110, 110))
    gut = 54
    top = 190
    cbw, cbh = cell_wh
    cs = int(min((W - 2 * MARGIN - gut) / cbw, (H - top - gut - 140) / cbh, 60))
    gx, gy = MARGIN + gut, top + gut
    f_num = font(max(10, int(cs * (0.42 if max(labels.values()) >= 10 else 0.55))))
    for yy in range(bh):
        for xx in range(bw):
            c = idx[y0b + yy, x0b + xx]
            x, y = gx + xx * cs, gy + yy * cs
            if c < 0:
                d.rectangle([x, y, x + cs, y + cs], fill=(250, 250, 250))
                continue
            col = (255, 255, 255) if bw_only else pal[c][2]
            d.rectangle([x, y, x + cs, y + cs], fill=col)
            t = str(labels[c])
            tc = (255, 255, 255) if (not bw_only and luma(col) < 120) else (20, 20, 20)
            tw = f_num.getlength(t)
            d.text((x + (cs - tw) / 2, y + cs / 2), t, font=f_num, fill=tc, anchor="lm")
    for xx in range(bw + 1):
        gxn = x0b + xx
        thick = gxn % 10 == 0 or xx in (0, bw)
        d.line([(gx + xx * cs, gy), (gx + xx * cs, gy + bh * cs)], fill=(0, 0, 0) if thick else (170, 170, 170),
               width=3 if thick else 1)
    for yy in range(bh + 1):
        gyn = y0b + yy
        thick = gyn % 10 == 0 or yy in (0, bh)
        d.line([(gx, gy + yy * cs), (gx + bw * cs, gy + yy * cs)], fill=(0, 0, 0) if thick else (170, 170, 170),
               width=3 if thick else 1)
    f_ax = font(max(14, min(24, int(cs * 0.5))))
    for xx in range(bw):
        n = x0b + xx + 1
        if n == 1 or n % 5 == 0:
            t = str(n)
            d.text((gx + xx * cs + (cs - f_ax.getlength(t)) / 2, gy - 34), t, font=f_ax, fill=(90, 90, 90))
    for yy in range(bh):
        n = y0b + yy + 1
        if n == 1 or n % 5 == 0:
            t = str(n)
            d.text((gx - 10 - f_ax.getlength(t), gy + yy * cs + cs / 2), t, font=f_ax, fill=(90, 90, 90), anchor="lm")
    h, w = idx.shape
    cy, cx = h // 2, w // 2
    if x0b <= cx < x0b + bw:
        x = gx + (cx - x0b) * cs
        d.polygon([(x - 10, gy - 52), (x + 10, gy - 52), (x, gy - 38)], fill=(220, 60, 60))
    if y0b <= cy < y0b + bh:
        y = gy + (cy - y0b) * cs
        d.polygon([(gx - 64, y - 10), (gx - 64, y + 10), (gx - 50, y)], fill=(220, 60, 60))
    # 本页用到的颜色
    here = Counter(int(v) for v in idx[y0b:y0b + bh, x0b:x0b + bw].ravel() if v >= 0)
    y = gy + bh * cs + 30
    x = MARGIN
    f_lg = font(24)
    for c, n in sorted(here.items(), key=lambda kv: labels[kv[0]]):
        t = f"{labels[c]} {pal[c][0]} {pal[c][1]}×{n}"
        tw = f_lg.getlength(t) + 50
        if x + tw > W - MARGIN:
            x = MARGIN
            y += 38
        if y > H - 60:
            break
        d.rectangle([x, y + 4, x + 26, y + 30], fill=pal[c][2], outline=(120, 120, 120))
        d.text((x + 34, y + 2), t, font=f_lg, fill=(60, 60, 60))
        x += tw
    return img


def cover_page(idx, labels, pal, info, prev, blks, unit):
    from PIL import Image, ImageDraw
    W, H = A4
    img = Image.new("RGB", A4, "white")
    d = ImageDraw.Draw(img)
    y = 70
    d.text((MARGIN, y), info["title"], font=font(48), fill=(30, 30, 30))
    y += 80
    for ln in info["lines"]:
        d.text((MARGIN, y), ln, font=font(28), fill=(70, 70, 70))
        y += 42
    y += 10
    maxw, maxh = W - 2 * MARGIN, 900
    k = min(maxw / prev.width, maxh / prev.height, 3)
    pv = prev.resize((int(prev.width * k), int(prev.height * k)))
    px, py = MARGIN + (maxw - pv.width) // 2, y
    img.paste(pv, (px, py))
    h, w = idx.shape
    if len(blks) > 1:
        sx, sy = pv.width / w, pv.height / h
        for i, (by, bx, bh, bw) in enumerate(blks):
            d.rectangle([px + bx * sx, py + by * sy, px + (bx + bw) * sx, py + (by + bh) * sy], outline=(220, 40, 40), width=3)
            d.text((px + bx * sx + 8, py + by * sy + 4), f"P{i + 2}", font=font(30), fill=(220, 40, 40),
                   stroke_width=3, stroke_fill=(255, 255, 255))
    y = py + pv.height + 40
    d.text((MARGIN, y), "颜色和用量（格子里写的是左边的序号）", font=font(30), fill=(30, 30, 30))
    y += 52
    used = sorted(labels, key=lambda c: labels[c])
    cnt = Counter(int(v) for v in idx.ravel() if v >= 0)
    colw = (W - 2 * MARGIN) // 2
    rows_left = max(1, (H - 60 - y) // 40)
    rest = []
    for i, c in enumerate(used):
        col, row = divmod(i, rows_left)
        if col >= 2:
            rest.append(c)
            continue
        x, yy = MARGIN + col * colw, y + row * 40
        d.rectangle([x, yy + 4, x + 28, yy + 32], fill=pal[c][2], outline=(120, 120, 120))
        d.text((x + 40, yy + 2), f"{labels[c]:>2}  {pal[c][0]}  {pal[c][1]}  {cnt[c]} {unit}", font=font(26),
               fill=(50, 50, 50))
    return img, rest


def legend_page(rest, labels, pal, cnt, unit):
    from PIL import Image, ImageDraw
    img = Image.new("RGB", A4, "white")
    d = ImageDraw.Draw(img)
    d.text((MARGIN, 70), "颜色和用量（接上页）", font=font(36), fill=(30, 30, 30))
    for i, c in enumerate(rest):
        col, row = divmod(i, 50)
        x, y = MARGIN + col * 740, 140 + row * 42
        d.rectangle([x, y + 4, x + 28, y + 32], fill=pal[c][2], outline=(120, 120, 120))
        d.text((x + 40, y + 2), f"{labels[c]:>2}  {pal[c][0]}  {pal[c][1]}  {cnt[c]} {unit}", font=font(26), fill=(50, 50, 50))
    return img


def write_pdf(pages, path):
    from reportlab.lib.pagesizes import A4 as RA4
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas
    c = canvas.Canvas(str(path), pagesize=RA4)
    c.setTitle(path.stem)
    for p in pages:
        c.drawImage(ImageReader(p), 0, 0, RA4[0], RA4[1])
        c.showPage()
    c.save()


def write_xlsx(path, idx, labels, pal, mode, info):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    wb = Workbook()
    ws = wb.active
    ws.title = "用料表"
    unit = R.MODES[mode]["unit"]
    head = ["序号", "色号", "名称", "颜色", f"{unit}数", "多备一成"] + (["估算用线（支）"] if mode == "十字绣" else [])
    ws.append(head)
    cnt = Counter(int(v) for v in idx.ravel() if v >= 0)
    order = sorted(labels, key=lambda c: labels[c])
    spp = info.get("spp", R.STITCH_PER_SKEIN_14)
    for i, c in enumerate(order, start=2):
        hx = "%02X%02X%02X" % pal[c][2]
        row = [labels[c], pal[c][0], pal[c][1], "#" + hx, cnt[c], f"=ROUNDUP(E{i}*1.1,0)"]
        if mode == "十字绣":
            row.append(f"=MAX(1,ROUNDUP(E{i}/{spp},0))")
        ws.append(row)
        ws.cell(i, 4).fill = PatternFill("solid", fgColor=hx)
        ws.cell(i, 4).font = Font(color="FFFFFF" if luma(pal[c][2]) < 120 else "000000")
    n = len(order) + 1
    tot = ["合计", "", "", "", f"=SUM(E2:E{n})", f"=SUM(F2:F{n})"] + ([f"=SUM(G2:G{n})"] if mode == "十字绣" else [])
    ws.append(tot)
    for c in ws[1] + ws[n + 1]:
        c.font = Font(bold=True)
    for col, wdt in zip("ABCDEFG", (6, 9, 10, 10, 9, 10, 14)):
        ws.column_dimensions[col].width = wdt
    r = n + 3
    for ln in info["lines"]:
        ws.cell(r, 1, ln)
        r += 1
    # 整张图纸
    g = wb.create_sheet("图纸")
    h, w = idx.shape
    thin = Side(style="thin", color="BBBBBB")
    bold = Side(style="medium", color="000000")
    for y in range(h):
        g.row_dimensions[y + 2].height = 15
        for x in range(w):
            cell = g.cell(y + 2, x + 2)
            c = idx[y, x]
            if c >= 0:
                hx = "%02X%02X%02X" % pal[c][2]
                cell.value = labels[c]
                cell.fill = PatternFill("solid", fgColor=hx)
                cell.font = Font(size=7, color="FFFFFF" if luma(pal[c][2]) < 120 else "000000")
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = Border(left=bold if x % 10 == 0 else thin, top=bold if y % 10 == 0 else thin,
                                 right=bold if x == w - 1 else thin, bottom=bold if y == h - 1 else thin)
    from openpyxl.utils import get_column_letter
    for x in range(w):
        g.column_dimensions[get_column_letter(x + 2)].width = 2.6
        if x == 0 or (x + 1) % 5 == 0:
            g.cell(1, x + 2, x + 1).font = Font(size=7, color="888888")
    for y in range(h):
        if y == 0 or (y + 1) % 5 == 0:
            g.cell(y + 2, 1, y + 1).font = Font(size=7, color="888888")
    g.column_dimensions["A"].width = 4
    g.freeze_panes = "B2"
    wb.save(str(path))


# ---------- 命令 ----------
def cm(n, mm):
    return f"{n * mm / 10:.1f}"


def cmd_make(a):
    import numpy as np
    from PIL import Image
    src = hk.need_file(a.image, *IMG)
    find_font(a.font)
    mode = a.mode
    conf = R.MODES[mode]
    pal = load_palette(a.palette, a.only)
    ncol = max(2, min(a.colors or conf["colors"], len(pal)))
    im = Image.open(src)
    if getattr(im, "n_frames", 1) > 1:
        im.seek(0)
    notes = []
    k = 0 if a.photo else pixel_grid(im)
    pixel = k if k >= 1 and im.width // max(k, 1) <= R.MAX_W else 0
    width = a.width
    if width and not (4 <= width <= R.MAX_W):
        raise hk.UserError(f"--width 写 4 到 {R.MAX_W} 之间的格数")
    if not width and not pixel:
        width = min(conf["width"], im.width)
    grid, native = grid_from_image(im, width, pixel)
    if native:
        notes.append(f"认出是像素画，按原来的格子出（{grid.width}×{grid.height}），颜色不会糊；想换大小加 --width")
    elif im.width < grid.width * 2:
        notes.append(f"原图只有 {im.width} 像素宽，做 {grid.width} 格会有点糊，换张清楚的图或把 --width 调小")
    arr = np.asarray(grid)
    rgb, alpha = arr[..., :3].astype(float), arr[..., 3]
    mask = alpha < 128
    if not a.keep_bg:
        bg = edge_background(rgb, alpha)
        nb = int(bg.sum() - mask.sum())
        mask = mask | bg
        if nb > 0:
            notes.append(f"四周连成片的背景 {nb} 格当成空着{'不拼' if mode == '拼豆' else '不绣'}；要{'拼' if mode == '拼豆' else '绣'}满加 --keep-bg")
    if mask.all():
        raise hk.UserError("整张图都被当成背景了，加 --keep-bg 再试")
    # 透明处给个白底，方便配色
    rgb[mask] = 255
    idx = quantize(rgb, mask, pal, ncol)
    if a.clean:
        n = clean(idx)
        if n:
            notes.append(f"去掉了 {n} 个单颗杂点（换成周围最多的颜色）")
    h, w = idx.shape
    cnt = Counter(int(v) for v in idx.ravel() if v >= 0)
    order = [c for c, _ in cnt.most_common()]
    labels = {c: i + 1 for i, c in enumerate(order)}
    total = sum(cnt.values())
    unit = conf["unit"]
    lines = [f"{mode}图纸：{w} 格宽 × {h} 格高，{len(order)} 种颜色，共 {total} {unit}"]
    spp = None
    if mode == "拼豆":
        mm = R.BEAD_MM[a.bead]
        nb = math.ceil(w / a.board) * math.ceil(h / a.board)
        lines.append(f"做出来约 {cm(w, mm)} × {cm(h, mm)} 厘米（{a.bead} mm 豆）；{a.board}×{a.board} 的豆板要 {nb} 块"
                     + ("，按板分页" if a.board <= 40 else ""))
    else:
        mm = 25.4 / a.count
        spp = max(200, int(R.STITCH_PER_SKEIN_14 * a.count / 14))
        lines.append(f"{a.count}CT 布上绣出来约 {cm(w, mm)} × {cm(h, mm)} 厘米；布至少裁 "
                     f"{float(cm(w, mm)) + 10:.0f} × {float(cm(h, mm)) + 10:.0f} 厘米（四边各留 5 厘米）")
        lines.append(f"用线按 2 股、一支线约 {spp} 针估，偏保守")
    if a.palette:
        lines.append(f"色卡：{Path(a.palette).name}")
    else:
        lines.append("色号是本技能自编的 C01…，照颜色到你的色卡里找最接近的；按自家色卡出图用 --palette")
    # 检查
    warn = []
    few = [c for c in order if cnt[c] < 5]
    if few:
        warn.append(f"有 {len(few)} 种颜色不到 5 {unit}（{'、'.join(pal[c][1] for c in few[:6])}），"
                    f"嫌麻烦就把 --colors 调到 {max(2, len(order) - len(few))}")
    lone = lonely(idx)
    if len(lone) > max(5, total // 50):
        warn.append(f"单颗杂点 {len(lone)} 个（四周没有同色的），拼起来费事，加 --clean 去掉")
    if mode == "拼豆" and total > 5000:
        warn.append(f"一共 {total} 颗，算大件了；做小一点把 --width 调小")
    if mode == "拼豆":
        bx, by = math.ceil(w / a.board), math.ceil(h / a.board)
        over = [(n, (n - 1) * a.board) for n in (w, h) if 0 < n % a.board <= 3 and n > a.board]
        if over:
            fw = (bx - (w % a.board <= 3 and w > a.board)) * a.board
            fh = (by - (h % a.board <= 3 and h > a.board)) * a.board
            k = min(fw / w, fh / h)
            nw = max(4, int(w * k))
            saved = bx * by - math.ceil(nw / a.board) * math.ceil(max(1, round(nw * h / w)) / a.board)
            if saved > 0:
                warn.append(f"只比整块板多出几格，--width {nw} 就能少用 {saved} 块板")
    if w < 20 and not native:
        warn.append("不到 20 格宽，细节会丢，人脸、文字基本认不出")
    # 输出
    out = Path(a.out).expanduser() if a.out else Path(f"{mode}图纸-{src.stem}")
    if out.exists() and any(out.iterdir()):
        out = hk.new_path(out)
    out.mkdir(parents=True, exist_ok=True)
    prev = preview(idx, pal, mode)
    p_prev = out / "效果预览.png"
    prev.save(str(p_prev))
    blks, bw, bh = blocks(h, w, mode, a.board)
    title = f"{src.stem} · {mode}图纸"
    info = {"title": title, "lines": lines, "spp": spp or R.STITCH_PER_SKEIN_14}
    cover, rest = cover_page(idx, labels, pal, info, prev, blks, unit)
    pages = [cover]
    if rest:
        pages.append(legend_page(rest, labels, pal, cnt, unit))
    for i, blk in enumerate(blks):
        pages.append(chart_page(idx, labels, pal, blk, (bw, bh), mode, a.bw, title, len(pages) + 1))
    p_pdf = out / "图纸.pdf"
    write_pdf(pages, p_pdf)
    p_xlsx = out / "用料表.xlsx"
    write_xlsx(p_xlsx, idx, labels, pal, mode, info)
    print("\n".join(lines))
    print()
    print("用量最多的：" + "、".join(f"{labels[c]}号 {pal[c][0]} {pal[c][1]} {cnt[c]}" for c in order[:6]))
    for n in notes:
        print("· " + n)
    for wv in warn:
        print("△ " + wv)
    print(f"\n效果预览：{p_prev}")
    print(f"图纸 PDF：{p_pdf}（{len(pages)} 页：第 1 页总览和用量，后面{'一块板一页' if mode == '拼豆' and a.board <= 40 else '分块'}，"
          "粗线每 10 格，红三角是正中间）")
    print(f"用料表：{p_xlsx}（带公式；另一页是整张图纸，电脑上放大看）")
    return 0


def cmd_palette(a):
    if a.template:
        f = hk.new_path(Path(a.template).expanduser())
        with f.open("w", encoding="utf-8-sig", newline="") as fh:
            wr = csv.writer(fh)
            wr.writerow(["色号", "名称", "颜色"])
            for c, n, h in R.PALETTE[:8]:
                wr.writerow([c, n, h])
        print(f"色卡模板：{f}")
        print("照你买的色卡改：一行一种，色号、名称、颜色（#RRGGBB，可以用取色器在色卡照片上取）；然后 make 加 --palette。")
        return 0
    pal = load_palette(a.palette)
    for i in range(0, len(pal), 4):
        print("　".join(f"{c} {n} #{'%02X%02X%02X' % rgb}" for c, n, rgb in pal[i:i + 4]))
    print(f"\n共 {len(pal)} 种。" + ("" if a.palette else "色号是本技能自编的；按自家色卡出图：palette --template 色卡.csv 改好后 make 加 --palette。"))
    return 0


def cmd_sample(a):
    from PIL import Image, ImageDraw
    folder = Path(a.out or "拼豆示例").expanduser()
    folder.mkdir(parents=True, exist_ok=True)
    art = ["................",
           "..KK........KK..",
           ".KOOK......KOOK.",
           ".KOOOKKKKKKOOOK.",
           ".KOOOOOOOOOOOOK.",
           "KOOOOOOOOOOOOOOK",
           "KOOKKOOOOOOKKOOK",
           "KOOKWOOOOOOKWOOK",
           "KOOOOOOPPOOOOOOK",
           "KPPOOOOKKOOOOPPK",
           "KOOOOOKOOKOOOOOK",
           ".KOOOOOOOOOOOOK.",
           "..KKOOOOOOOOKK..",
           "....KKKKKKKK....",
           "................"]
    col = {".": (255, 255, 255), "K": (40, 30, 30), "O": (245, 160, 70), "W": (255, 255, 255), "P": (245, 140, 170)}
    s = 20
    im = Image.new("RGB", (len(art[0]) * s, len(art) * s), "white")
    d = ImageDraw.Draw(im)
    for y, row in enumerate(art):
        for x, ch in enumerate(row):
            d.rectangle([x * s, y * s, x * s + s - 1, y * s + s - 1], fill=col[ch])
    p1 = folder / "像素小猫.png"
    im.save(str(p1))
    im2 = Image.new("RGB", (600, 600), (250, 250, 248))
    d = ImageDraw.Draw(im2)
    pts = []
    for i in range(361):
        t = math.radians(i)
        pts.append((300 + 15 * 16 * math.sin(t) ** 3,
                    290 - 15 * (13 * math.cos(t) - 5 * math.cos(2 * t) - 2 * math.cos(3 * t) - math.cos(4 * t))))
    d.polygon(pts, fill=(214, 40, 60))
    for r in range(70, 0, -2):
        k = r / 70
        d.ellipse([200 - r, 200 - r * 0.7, 200 + r, 200 + r * 0.7], fill=(214 + int(41 * (1 - k)), 40 + int(150 * (1 - k)),
                                                                          60 + int(140 * (1 - k))))
    p2 = folder / "爱心.png"
    im2.save(str(p2))
    print(f"示例图：{p1}（像素画）、{p2}（普通图片）")
    print(f'试一下：make "{p1}"　｜　make "{p2}" --mode 十字绣 --width 40 --colors 8')
    return 0


def doctor():
    import PIL
    print(f"Python {sys.version.split()[0]}，Pillow {PIL.__version__}")
    hit = find_font()
    print("中文字体：" + (hit[0] if hit else "没找到（要 --font 指定字体）"))
    print(f"自带色卡 {len(R.PALETTE)} 色；拼豆默认 {R.MODES['拼豆']['width']} 格宽 {R.MODES['拼豆']['colors']} 色，"
          f"十字绣默认 {R.MODES['十字绣']['width']} 格宽 {R.MODES['十字绣']['colors']} 色")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。" if hit else "结论：先装中文字体或用 --font。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="beads.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("make", help="图片变图纸")
    c.add_argument("image")
    c.add_argument("--mode", choices=list(R.MODES), default="拼豆")
    c.add_argument("--width", type=int, help="多少格宽，高按比例")
    c.add_argument("--colors", type=int, help="最多几种颜色")
    c.add_argument("--palette", help="自己的色卡 csv：色号,名称,#RRGGBB")
    c.add_argument("--only", help="只用这些颜色（色号或名称，逗号隔开）")
    c.add_argument("--keep-bg", action="store_true", help="背景也拼上")
    c.add_argument("--clean", action="store_true", help="去掉单颗杂点")
    c.add_argument("--photo", action="store_true", help="当普通图片处理（不按像素画认）")
    c.add_argument("--bead", choices=list(R.BEAD_MM), default="5", help="豆子大小 mm")
    c.add_argument("--board", type=int, default=29, help="豆板多少格，默认 29")
    c.add_argument("--count", type=int, default=14, help="十字绣布 CT 数，默认 14")
    c.add_argument("--bw", action="store_true", help="图纸不填颜色、只写序号（省墨）")
    c.add_argument("--font")
    c.add_argument("--out", help="输出文件夹")
    c = s.add_parser("palette", help="看色卡 / 出自己的色卡模板")
    c.add_argument("--palette")
    c.add_argument("--template", help="出色卡模板 csv 到这个路径")
    c = s.add_parser("sample", help="出示例图片")
    c.add_argument("--out")
    return hk.run(p, {"make": cmd_make, "palette": cmd_palette, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
