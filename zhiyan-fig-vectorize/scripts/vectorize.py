#!/usr/bin/env python3
"""科研图转可编辑矢量图 —— 命令行入口。

用法：
  vectorize.py init 原图.png [--out 目录] [--preset 规格] [--width-mm 宽]   看图前的准备：带毫米网格的原图、主要颜色、作图方案骨架
  vectorize.py zoom 作图方案.json x y w h                                    放大原图某一块（带 1 mm 网格），看清小字和细节
  vectorize.py pick 作图方案.json x,y [x,y ...]                               按毫米坐标从原图取色
  vectorize.py draw 作图方案.json [--name 文件名]                              出 PPT / SVG / PDF / PNG，并和原图比对
  vectorize.py compare 作图方案.json                                          只比对，不重新导出
  vectorize.py trace 图片.png [--detail 低|中|高] [--width-mm 宽]             整张图直接描成矢量（图标、Logo、简单线稿）

坐标系：毫米，原点在左上角，y 向下。原图整张铺满 source_width_mm 宽，所以原图上的位置和画布上的位置一一对应。
"""

import argparse
import json
import os
import re
import shutil
import sys
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import matplotlib
matplotlib.use("Agg")
# 导出的 SVG / PDF 里文字保持是文字，不转成曲线，才能在 Illustrator / Inkscape 里改字
matplotlib.rcParams["svg.fonttype"] = "none"
matplotlib.rcParams["pdf.fonttype"] = 42

import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont

import schematic_lib as lib
import vec_trace
from zy_tmp import make_tmp

lib.DRAWERS["image"] = vec_trace.draw_image


def _draw_box_shadow(ax, e, spec, checks):
    """柔和阴影：一圈圈往外扩、越外越淡的圆角框叠出来，画在方框下面。"""
    from matplotlib.patches import FancyBboxPatch
    sh = vec_trace.shadow_of(e)
    if sh:
        x, y, w, h = e["xywh"]
        r = max(e.get("round", 1.2) or 0, 0.05)
        n = 8
        for k in range(n, 0, -1):
            pad = r + sh["blur"] * k / n
            ax.add_patch(FancyBboxPatch((x + sh["dx"] + r, y + sh["dy"] + r), max(w - 2 * r, 0.1), max(h - 2 * r, 0.1),
                                        boxstyle=f"round,pad={pad},rounding_size={pad}", fc=sh["color"], ec="none",
                                        alpha=sh["alpha"] / n, zorder=e.get("z", 2) - 0.5))
    _draw_box(ax, e, spec, checks)


_draw_box = lib.DRAWERS["box"]
lib.DRAWERS["box"] = _draw_box_shadow

SPEC_NAME = "作图方案.json"
IMG_EXT = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp")


# ---------------------------------------------------------------- 公用


def _font(size):
    """网格标注用的字体：只写数字，系统里随便一个能用的就行。"""
    for p in ("/System/Library/Fonts/Helvetica.ttc", "/System/Library/Fonts/Supplemental/Arial.ttf",
              "C:\\Windows\\Fonts\\arial.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"):
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, size)
            except OSError:
                pass
    return ImageFont.load_default()


def _load_source(path):
    if not os.path.exists(path):
        raise lib.SpecError(f"找不到图片 {path}")
    if path.lower().endswith(".pdf"):
        raise lib.SpecError("这是 PDF。请先把要还原的那张图截图或导出成 PNG（分辨率越高越好）再来")
    img = Image.open(path)
    img.load()
    return img


def prepare(spec, base_dir):
    """解析期刊规格、字体、配色，补齐 schematic_lib 画图时要的字段，返回新的 spec。"""
    from presets import PRESETS, PALETTES

    name = spec.get("preset", "自定义")
    if name not in PRESETS:
        raise lib.SpecError(f"preset 写的是「{name}」，可选：{'、'.join(PRESETS)}")
    preset = PRESETS[name]
    pal = spec.get("palette", "okabe-ito")
    if pal not in PALETTES:
        raise lib.SpecError(f"palette 写的是「{pal}」，可选：{'、'.join(PALETTES)}")
    W = spec.get("width_mm") or preset["widths"].get(spec.get("layout", "single"), preset["widths"]["single"])
    H = spec.get("height_mm") or 60
    want_latin = spec.get("font_latin") or preset["latin"]
    want_cjk = spec.get("font") or preset["cjk"]
    font = lib.resolve_font(want_cjk)
    font_latin = lib.resolve_font(want_latin)
    out = dict(spec)
    out.update({"_palette": PALETTES[pal], "_preset": preset, "_font": font, "_font_cjk": font,
                "_font_latin": font_latin, "_font_cjk_want": want_cjk, "_font_latin_want": want_latin,
                "_size": spec.get("font_size", preset["size"]), "_lw": spec.get("line_width", preset["line_width"]),
                "_base": base_dir, "width_mm": W, "height_mm": H})
    out["elements"] = [dict(e) for e in spec.get("elements", [])]
    lib.preprocess(out)
    return out


def _render_raster(spec, px_w, px_h, base_dir):
    """按原图的像素尺寸渲染重画的图，用来逐像素比对。"""
    tmp = make_tmp("zhiyan_vec_")
    try:
        s = dict(spec)
        s["formats"] = ["png"]
        s["dpi"] = px_w / (s["width_mm"] / 25.4)
        lib.render_spec(s, str(tmp), base_dir=base_dir, stem="cmp", overwrite=True)
        img = Image.open(os.path.join(tmp, "cmp.png")).convert("RGB")
        img.load()
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    if img.size != (px_w, px_h):
        img = img.resize((px_w, px_h), Image.LANCZOS)
    return img


def main_colors(img):
    """原图的主要颜色（去掉背景），给作图方案的 fill / edge / color 用。

    和描边用同一套找色办法（高档）：细线、小字的颜色也能找出来，抗锯齿和渐变的过渡色不算。
    按占比从多到少排；占比是每个像素归到最近颜色后数的。"""
    rgb = img.convert("RGB")
    rgb.thumbnail((600, 600))
    pal = vec_trace.palette(rgb, "高")
    px = np.asarray(rgb).reshape(-1, 3)
    idx = vec_trace._dist(px, np.array(pal)).argmin(axis=1)
    share = np.bincount(idx, minlength=len(pal)) / len(px)
    out = sorted(((vec_trace._hex(pal[i]), float(share[i])) for i in range(1, len(pal))), key=lambda t: -t[1])
    return vec_trace._hex(pal[0]), out


def grid_image(img, width_mm, origin=(0.0, 0.0), minor=5, major=10, long_side=1500, label_every=None):
    """在原图上叠毫米网格，四周标刻度，给模型读坐标用。origin 是这块图左上角在画布上的毫米坐标。"""
    img = img.convert("RGB")
    w, h = img.size
    scale = long_side / max(w, h)
    if scale < 1 or scale > 1.05:
        img = img.resize((max(1, round(w * scale)), max(1, round(h * scale))), Image.LANCZOS)
    W, H = img.size
    k = W / width_mm                               # 像素 / 毫米
    height_mm = H / k
    m = 60
    canvas = Image.new("RGB", (W + 2 * m, H + 2 * m), "white")
    canvas.paste(img, (m, m))
    ov = Image.new("RGBA", canvas.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(ov)
    f = _font(24)
    ox, oy = origin
    label_every = label_every or major

    def ticks(start, length):
        first = int(np.ceil(start / minor - 1e-9)) * minor
        v = first
        while v <= start + length + 1e-9:
            yield v
            v = round(v + minor, 6)

    for v in ticks(ox, width_mm):
        x = m + (v - ox) * k
        is_major = abs(v / major - round(v / major)) < 1e-6
        d.line([(x, m), (x, m + H)], fill=(220, 30, 30, 120 if is_major else 55), width=2 if is_major else 1)
        if abs(v / label_every - round(v / label_every)) < 1e-6:
            s = f"{v:g}"
            d.text((x, m - 6), s, fill=(200, 0, 0, 255), font=f, anchor="ms")
            d.text((x, m + H + 6), s, fill=(200, 0, 0, 255), font=f, anchor="mt")
    for v in ticks(oy, height_mm):
        y = m + (v - oy) * k
        is_major = abs(v / major - round(v / major)) < 1e-6
        d.line([(m, y), (m + W, y)], fill=(30, 30, 220, 120 if is_major else 55), width=2 if is_major else 1)
        if abs(v / label_every - round(v / label_every)) < 1e-6:
            s = f"{v:g}"
            d.text((m - 6, y), s, fill=(0, 0, 200, 255), font=f, anchor="rm")
            d.text((m + W + 6, y), s, fill=(0, 0, 200, 255), font=f, anchor="lm")
    return Image.alpha_composite(canvas.convert("RGBA"), ov).convert("RGB")


# ---------------------------------------------------------------- init


def cmd_init(args):
    from presets import PRESETS
    try:
        img = _load_source(args.image)
    except lib.SpecError as e:
        print(f"错误：{e}")
        return 1
    px_w, px_h = img.size
    preset = PRESETS.get(args.preset)
    if not preset:
        print(f"错误：没有「{args.preset}」这个规格，可选：{'、'.join(PRESETS)}")
        return 1
    aspect = px_h / px_w
    if args.width_mm:
        W = float(args.width_mm)
    elif args.preset == "自定义":
        W = 180.0 if aspect < 0.9 else 120.0
    else:
        W = float(preset["widths"]["double" if aspect < 0.75 else "single"])
    H = round(W * aspect, 1)
    if H > preset["max_height"]:
        W = round(preset["max_height"] / aspect, 1)
        H = round(W * aspect, 1)

    stem = os.path.splitext(os.path.basename(args.image))[0]
    out = args.out or os.path.join(os.path.dirname(os.path.abspath(args.image)), f"矢量图_{stem}")
    os.makedirs(out, exist_ok=True)
    ext = os.path.splitext(args.image)[1].lower() or ".png"
    src_copy = os.path.join(out, "原图" + (ext if ext in IMG_EXT else ".png"))
    if os.path.abspath(src_copy) != os.path.abspath(args.image):
        shutil.copy2(args.image, src_copy)

    grid = grid_image(img, W)
    grid_path = os.path.join(out, "原图_网格.png")
    grid.save(grid_path)

    spec_path = os.path.join(out, SPEC_NAME)
    if os.path.exists(spec_path) and not args.force:
        print(f"提示：{spec_path} 已经有了，没有覆盖（要重来加 --force）")
    else:
        spec = {
            "title": stem, "preset": args.preset, "width_mm": W, "height_mm": H,
            "source": os.path.basename(src_copy), "source_width_mm": W,
            "palette": "okabe-ito", "elements": [],
        }
        with open(spec_path, "w", encoding="utf-8") as f:
            json.dump(spec, f, ensure_ascii=False, indent=2)

    bg, colors = main_colors(img)
    dpi_equiv = px_w / (W / 25.4)
    print(f"原图 {px_w}×{px_h} 像素，按 {W:g}×{H:g} mm 的画布还原（相当于 {dpi_equiv:.0f} dpi）")
    if dpi_equiv < 150:
        print("  ! 原图分辨率偏低，小字可能看不清。有更清楚的版本（原 PDF 放大截图、导出的高清 PNG）请换那张")
    print(f"背景色 {bg}")
    print("主要颜色（作图方案里的 fill / edge / color 直接用这些色号，颜色才和原图一致）：")
    for c, share in colors:
        print(f"  {c}  {share * 100:.1f}%" if share >= 0.001 else f"  {c}  <0.1%（细线或小字）")
    print()
    print(f"输出目录：{out}")
    print(f"  原图_网格.png   ← 先看这张：红线是 x、蓝线是 y，粗线每 10 mm、细线每 5 mm")
    print(f"  {SPEC_NAME}    ← 照着原图往 elements 里填元素")
    print("小字、密集的地方用 zoom 放大看。填好后运行 draw。")
    return 0


# ---------------------------------------------------------------- zoom


def cmd_zoom(args):
    try:
        spec = lib.load_spec(args.spec)
    except lib.SpecError as e:
        print(f"错误：{e}")
        return 1
    base = os.path.dirname(os.path.abspath(args.spec))
    spec["_base"] = base
    try:
        src = vec_trace.source_of(spec)
    except FileNotFoundError as e:
        print(f"错误：{e}")
        return 1
    if src is None:
        print("错误：作图方案里没有 source（原图）")
        return 1
    x, y, w, h = args.x, args.y, args.w, args.h
    try:
        crop = src.crop_mm((x, y, w, h))
    except ValueError as e:
        print(f"错误：{e}")
        return 1
    minor = 1 if max(w, h) <= 40 else 2 if max(w, h) <= 80 else 5
    major = minor * 5
    img = grid_image(crop, w, origin=(x, y), minor=minor, major=major, long_side=1400, label_every=minor * 5)
    name = f"放大_{x:g}_{y:g}_{w:g}x{h:g}.png"
    p = os.path.join(base, name)
    img.save(p)
    print(f"已生成 {p}")
    print(f"范围 x {x:g}–{x + w:g} mm、y {y:g}–{y + h:g} mm；细线每 {minor} mm，粗线每 {major} mm，刻度就是画布坐标")
    return 0


# ---------------------------------------------------------------- pick


def cmd_pick(args):
    """按毫米坐标从原图取色：取周围一小块的中位数，避开抗锯齿和 JPEG 噪点。"""
    try:
        spec = lib.load_spec(args.spec)
    except lib.SpecError as e:
        print(f"错误：{e}")
        return 1
    spec["_base"] = os.path.dirname(os.path.abspath(args.spec))
    try:
        src = vec_trace.source_of(spec)
    except FileNotFoundError as e:
        print(f"错误：{e}")
        return 1
    if src is None:
        print("错误：作图方案里没有 source（原图）")
        return 1
    a = np.asarray(src.img.convert("RGB"))
    r = max(1, round(0.4 * src.px_per_mm))
    for raw in args.points:
        try:
            x, y = (float(v) for v in raw.split(","))
        except ValueError:
            print(f"  {raw}：写成 x,y（毫米），比如 20,14")
            continue
        px, py = round(x * src.px_per_mm), round(y * src.px_per_mm)
        blk = a[max(0, py - r):py + r + 1, max(0, px - r):px + r + 1].reshape(-1, 3)
        if not blk.size:
            print(f"  {x:g},{y:g}：在原图外面")
            continue
        c = np.median(blk, axis=0).astype(int)
        print(f"  {x:g},{y:g}  #{c[0]:02X}{c[1]:02X}{c[2]:02X}")
    return 0


# ---------------------------------------------------------------- compare


def ink_mask(img, bg, tol=48):
    a = np.asarray(img.convert("RGB")).astype(np.int16)
    return np.abs(a - np.array(bg, dtype=np.int16)).sum(axis=2) > tol


def _dilate(mask, px):
    if px < 1:
        return mask
    im = Image.fromarray((mask * 255).astype(np.uint8))
    size = int(px) * 2 + 1
    return np.asarray(im.filter(ImageFilter.MaxFilter(min(size, 31)))) > 0


def _erode(mask, px):
    im = Image.fromarray((mask * 255).astype(np.uint8))
    size = int(px) * 2 + 1
    return np.asarray(im.filter(ImageFilter.MinFilter(min(size, 31)))) > 0


def _smooth(a, px):
    im = Image.fromarray(a.astype(np.uint8))
    return np.asarray(im.filter(ImageFilter.BoxBlur(px))).astype(np.int16)


def _regions(flag, cell_mm, max_n=12):
    """把被标记的格子连成块，返回 [(x, y, w, h, 格子数)]，单位毫米，按面积从大到小。"""
    rows, cols = flag.shape
    seen = np.zeros_like(flag, dtype=bool)
    out = []
    for r in range(rows):
        for c in range(cols):
            if not flag[r, c] or seen[r, c]:
                continue
            stack = [(r, c)]
            seen[r, c] = True
            cells = []
            while stack:
                i, j = stack.pop()
                cells.append((i, j))
                for di in (-1, 0, 1):
                    for dj in (-1, 0, 1):
                        ni, nj = i + di, j + dj
                        if 0 <= ni < rows and 0 <= nj < cols and flag[ni, nj] and not seen[ni, nj]:
                            seen[ni, nj] = True
                            stack.append((ni, nj))
            rs = [p[0] for p in cells]
            cs = [p[1] for p in cells]
            out.append((min(cs) * cell_mm, min(rs) * cell_mm, (max(cs) - min(cs) + 1) * cell_mm,
                        (max(rs) - min(rs) + 1) * cell_mm, len(cells)))
    out.sort(key=lambda t: -t[4])
    return out[:max_n]


def compare(spec, base_dir, out_dir, stem):
    """把重画的图和原图叠在一起比。返回 (比对图路径, 报告行, 相似度)。"""
    src = vec_trace.source_of(spec)
    if src is None:
        return None, ["作图方案里没有 source（原图），没法比对"], None
    ref = src.img.convert("RGB")
    # 太大的原图先缩，比对用不着那么细
    if ref.size[0] > 2000:
        k = 2000 / ref.size[0]
        ref = ref.resize((2000, max(1, round(ref.size[1] * k))), Image.LANCZOS)
    pw, ph = ref.size
    redraw = _render_raster(spec, pw, ph, base_dir)
    px_mm = pw / spec["width_mm"]
    bg = vec_trace.background_rgb(ref)
    a = ink_mask(ref, bg)
    b = ink_mask(redraw, (255, 255, 255) if spec.get("background", "white") == "white" else bg)
    tol = max(1, round(0.8 * px_mm))           # 0.8 mm 以内的偏差不算
    missing = a & ~_dilate(b, tol)
    extra = b & ~_dilate(a, tol)

    # 颜色差：只比两边都是成片色块的地方（填充色）。文字和细线的笔画字体一换就错开，比颜色只会误报
    ra = np.asarray(ref).astype(np.int16)
    rb = np.asarray(redraw).astype(np.int16)
    body = max(1, round(0.5 * px_mm))
    solid = _erode(a, body) & _erode(b, body)
    color_off = solid & (np.abs(_smooth(ra, body) - _smooth(rb, body)).sum(axis=2) > 90)

    inter = (a & _dilate(b, tol)).sum() + (b & _dilate(a, tol)).sum()
    score = inter / max(1, a.sum() + b.sum())

    cell = 3.0
    cpx = max(2, round(cell * px_mm))
    rows, cols = int(np.ceil(ph / cpx)), int(np.ceil(pw / cpx))

    def cells(mask, frac):
        f = np.zeros((rows, cols), dtype=bool)
        for r in range(rows):
            for c in range(cols):
                blk = mask[r * cpx:(r + 1) * cpx, c * cpx:(c + 1) * cpx]
                f[r, c] = blk.mean() > frac if blk.size else False
        return f

    lines = []
    for label, mask, frac, hint in (
            ("原图有、重画的图里没有（漏画或位置不对）", missing, 0.06, "漏"),
            ("重画的图里多出来的（原图这里是空的，可能画多了或位置偏了）", extra, 0.06, "多"),
            ("颜色和原图差得比较多", color_off, 0.15, "色")):
        regs = _regions(cells(mask, frac), cell)
        if regs:
            lines.append(f"{label}：")
            for x, y, w, h, n in regs:
                lines.append(f"  [{hint}] x {x:.0f}–{x + w:.0f} mm，y {y:.0f}–{y + h:.0f} mm")

    # 三栏比对图：原图 | 重画 | 差异（红 = 漏，蓝 = 多，橙 = 颜色不对）
    diff = np.full((ph, pw, 3), 255, dtype=np.uint8)
    gray = (np.asarray(ref.convert("L")) * 0.25 + 191).astype(np.uint8)
    diff[...] = gray[..., None]
    diff[color_off] = (245, 160, 40)
    diff[missing] = (220, 30, 30)
    diff[extra] = (30, 90, 230)
    gap = 24
    head = 40
    sheet = Image.new("RGB", (pw * 3 + gap * 2, ph + head), "white")
    for i, im in enumerate((ref, redraw, Image.fromarray(diff))):
        sheet.paste(im, (i * (pw + gap), head))
    d = ImageDraw.Draw(sheet)
    f = _font(max(16, min(30, pw // 40)))
    for i, t in enumerate(("original", "redraw", "diff: red=missing  blue=extra  orange=color")):
        d.text((i * (pw + gap) + 4, 6), t, fill=(60, 60, 60), font=f)
    if sheet.size[0] > 3600:
        k = 3600 / sheet.size[0]
        sheet = sheet.resize((3600, round(sheet.size[1] * k)), Image.LANCZOS)
    p = os.path.join(out_dir, f"{stem}_比对.png")
    sheet.save(p)

    # 叠图：原图淡红，重画的线条深蓝，对齐的地方发紫
    ov = Image.blend(ref.convert("RGB"), redraw, 0.5)
    ov.save(os.path.join(out_dir, f"{stem}_叠图.png"))
    return p, lines, score


def _print_compare(path, lines, score):
    if score is not None:
        print(f"和原图的重合度 {score * 100:.0f}%（只看形状和位置；字体不同、线宽不同都会扣一点，90% 以上一般就对齐了）")
    if lines:
        print("比对发现这些地方和原图不一样，逐处对照比对图看：")
        for ln in lines:
            print("  " + ln)
    elif score is not None:
        print("比对没有发现明显的漏画、多画、颜色不对。")
    if path:
        print(f"比对图：{path}")


def cmd_compare(args):
    try:
        spec0 = lib.load_spec(args.spec)
        base = os.path.dirname(os.path.abspath(args.spec))
        spec = prepare(spec0, base)
        path, lines, score = compare(spec, base, base, _stem(spec0, None))
    except (lib.SpecError, FileNotFoundError) as e:
        print(f"错误：{e}")
        return 1
    _print_compare(path, lines, score)
    return 0


# ---------------------------------------------------------------- draw


def _stem(spec, given):
    s = given or spec.get("title") or "矢量图"
    return re.sub(r"[\\/:*?\"<>|]", "_", str(s))


SVG_FALLBACK = {
    "黑体": "'SimHei', 'Heiti SC', 'Microsoft YaHei', 'PingFang SC', sans-serif",
    "宋体": "'SimSun', 'Songti SC', 'STSong', serif",
    "微软雅黑": "'Microsoft YaHei', 'PingFang SC', 'Heiti SC', sans-serif",
}


def _svg_font_fallback(path, spec):
    """matplotlib 只写本机实际用的字体名（Mac 上是 Heiti SC），换到 Windows 的 Illustrator 里会被换掉。补上各平台的字体名。"""
    tail = SVG_FALLBACK.get(spec.get("_font_cjk_want"), SVG_FALLBACK["黑体"])
    latin = spec.get("_font_latin_want", "Arial")
    with open(path, encoding="utf-8") as f:
        s = f.read()
    # 西文字体放前面：西文字体里没有的汉字会自动往后找中文字体
    s = re.sub(r"font-family: '[^']+'", f"font-family: '{latin}', {tail}", s)
    with open(path, "w", encoding="utf-8") as f:
        f.write(s)


def cmd_draw(args):
    import vec_pptx
    try:
        spec0 = lib.load_spec(args.spec)
    except lib.SpecError as e:
        print(f"错误：{e}")
        return 1
    base = os.path.dirname(os.path.abspath(args.spec))
    out = base
    stem = _stem(spec0, args.name)
    if not spec0.get("elements"):
        print("错误：作图方案的 elements 是空的。先照着「原图_网格.png」把元素填进去")
        return 1
    try:
        spec = prepare(spec0, base)
    except lib.SpecError as e:
        print(f"错误：{e}")
        return 1

    s = dict(spec0)
    s.setdefault("preset", "自定义")
    s["formats"] = ["svg", "pdf", "png"]
    try:
        written, checks, stem, size, font = lib.render_spec(s, out, base_dir=base, stem=stem, overwrite=True)
    except lib.SpecError as e:
        print(f"错误：{e}")
        return 1

    pptx_path = os.path.join(out, f"{stem}.pptx")
    try:
        n, bitmaps, pproblems = vec_pptx.export_pptx(spec, pptx_path)
    except PermissionError:
        print(f"错误：{pptx_path} 写不进去，多半是 PPT 里正开着这个文件。关掉再运行")
        return 1
    checks["problems"] += pproblems
    # 重画的图照原图叠放（图标放在框里、框叠在底板上），重叠是原图本来的样子，位置对不对看比对
    checks["warnings"] = [m for m in checks["warnings"] if "有重叠" not in m]
    for f in written:
        if f.endswith(".svg"):
            _svg_font_fallback(f, spec)

    W, H = size
    print(f"画布 {W:g}×{H:g} mm　中文字体 {font}")
    if checks["problems"]:
        print(f"\n问题（{len(checks['problems'])} 个，必须改）：")
        for m in checks["problems"]:
            print(f"  ✗ {m}")
    if checks["warnings"]:
        print(f"\n提醒（{len(checks['warnings'])} 条，确认一下）：")
        for m in checks["warnings"]:
            print(f"  ! {m}")
    print()
    cmp_path, lines, score = compare(spec, base, out, stem)
    _print_compare(cmp_path, lines, score)

    print()
    print(f"输出目录：{out}")
    print(f"  {stem}.pptx   ← 可编辑：{n} 个形状，每个都能单独改字、改颜色、挪位置")
    for f in written:
        print(f"  {os.path.basename(f)}")
    if bitmaps:
        print(f"  其中 {len(bitmaps)} 个是从原图裁下来的位图（{'、'.join(map(str, bitmaps[:6]))}{'…' if len(bitmaps) > 6 else ''}），"
              f"改不了里面的颜色和形状；想改就在作图方案里给它加 \"trace\": true 描成矢量")
    _write_record(out, spec0, checks, stem, size, font, n, bitmaps, lines, score)
    if checks["problems"]:
        return 2
    return 0


def _write_record(out, spec, checks, stem, size, font, n, bitmaps, lines, score):
    p = os.path.join(out, "还原记录.md")
    now = datetime.now()
    rows = [f"## {now:%Y-%m-%d %H:%M} {stem}", "",
            f"- 画布 {size[0]:g} × {size[1]:g} mm，规格 {spec.get('preset')}，中文字体 {font}",
            f"- PPT 里 {n} 个形状；从原图裁的位图 {len(bitmaps)} 个",
            f"- 和原图的重合度 {score * 100:.0f}%" if score is not None else "- 没有比对（缺原图）"]
    if checks["problems"]:
        rows += ["- 未解决的问题："] + [f"  - {m}" for m in checks["problems"]]
    if lines:
        rows += ["- 比对发现的差异："] + [f"  - {ln.strip()}" for ln in lines]
    rows.append("")
    new = not os.path.exists(p)
    with open(p, "a", encoding="utf-8") as f:
        if new:
            f.write("# 还原记录\n\n重画的图来自别人的论文时，用在自己的文章或 PPT 里要注明出处（如「改绘自某某等，期刊，年份」）。\n\n")
        f.write("\n".join(rows) + "\n")


# ---------------------------------------------------------------- trace


def cmd_trace(args):
    import vec_pptx
    try:
        img = _load_source(args.image)
    except lib.SpecError as e:
        print(f"错误：{e}")
        return 1
    px_w, px_h = img.size
    W = float(args.width_mm or 120)
    H = round(W * px_h / px_w, 2)
    stem = os.path.splitext(os.path.basename(args.image))[0] + "_描边"
    out = args.out or os.path.dirname(os.path.abspath(args.image))
    os.makedirs(out, exist_ok=True)
    spec0 = {"title": stem, "preset": "自定义", "width_mm": W, "height_mm": H,
             "source": os.path.abspath(args.image), "source_width_mm": W,
             "elements": [{"id": "traced", "type": "image", "xywh": [0, 0, W, H], "trace": True,
                           "detail": args.detail, "mono": args.mono}]}
    spec = prepare(spec0, out)
    s = dict(spec0)
    s["formats"] = ["svg", "pdf"]
    written, checks, stem, size, font = lib.render_spec(s, out, base_dir=out, stem=stem, overwrite=True)
    os.remove(os.path.join(out, f"{stem}_预览.png"))
    pptx_path = os.path.join(out, f"{stem}.pptx")
    n, _, problems = vec_pptx.export_pptx(spec, pptx_path)
    paths, _ = vec_trace.trace_element(spec["elements"][0], spec)
    for m in checks["problems"] + checks["warnings"] + problems:
        print(f"  ! {m}")
    _, lines, score = compare(spec, out, out, stem)
    print(f"已描成 {len(paths)} 条矢量路径（{W:g}×{H:g} mm），和原图的重合度 {score * 100:.0f}%")
    print(f"  {stem}.svg / .pdf   矢量图，放大不糊")
    print(f"  {stem}.pptx         PPT 里是一个组合，取消组合后每块颜色都能单独改")
    print(f"  {stem}_比对.png     原图、描边结果、差异并排")
    print("整张描边只适合图标、Logo、简单线稿。图里有文字、方框、箭头时，文字会变成曲线、改不了字，请走 init → draw 重画")
    return 0


# ---------------------------------------------------------------- 入口


def main():
    from presets import PRESETS
    ap = argparse.ArgumentParser(prog="vectorize.py", description="科研图转可编辑矢量图")
    sub = ap.add_subparsers(dest="cmd")

    i = sub.add_parser("init", help="准备：带毫米网格的原图、主要颜色、作图方案骨架")
    i.add_argument("image")
    i.add_argument("--out", help="输出目录（默认在原图旁边新建「矢量图_文件名」）")
    i.add_argument("--preset", default="自定义", help=f"期刊规格：{'、'.join(PRESETS)}")
    i.add_argument("--width-mm", type=float, help="画布宽度（毫米），不写按规格的栏宽")
    i.add_argument("--force", action="store_true", help="覆盖已有的作图方案")

    z = sub.add_parser("zoom", help="放大原图的一块，带 1 mm 网格")
    z.add_argument("spec")
    for k in ("x", "y", "w", "h"):
        z.add_argument(k, type=float)

    p = sub.add_parser("pick", help="按毫米坐标从原图取色")
    p.add_argument("spec")
    p.add_argument("points", nargs="+", help="x,y（毫米），可以写多个")

    d = sub.add_parser("draw", help="出 PPT / SVG / PDF / PNG，并和原图比对")
    d.add_argument("spec")
    d.add_argument("--name", help="输出文件名（不含扩展名）")

    c = sub.add_parser("compare", help="只和原图比对")
    c.add_argument("spec")

    t = sub.add_parser("trace", help="整张图描成矢量（图标、Logo、简单线稿）")
    t.add_argument("image")
    t.add_argument("--detail", default="中", choices=["低", "中", "高", "low", "medium", "high"])
    t.add_argument("--mono", action="store_true", help="黑白线稿，只描一种颜色")
    t.add_argument("--width-mm", type=float)
    t.add_argument("--out")

    args = ap.parse_args()
    if not args.cmd:
        ap.print_help()
        return 0
    return {"init": cmd_init, "zoom": cmd_zoom, "pick": cmd_pick, "draw": cmd_draw, "compare": cmd_compare,
            "trace": cmd_trace}[args.cmd](args) or 0


if __name__ == "__main__":
    sys.exit(main())
