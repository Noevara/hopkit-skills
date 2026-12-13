"""照片修复·上色·放大：扫描或翻拍的照片先在本机处理——自动裁掉白边、去噪、轻度锐化和提亮、
按打印尺寸放大，出修复后的图和前后对比图；判断一张照片适不适合上色（是不是黑白、清不清晰、
偏不偏色），列出上色时该定哪些颜色；出一份可以照着填的上色说明。不上传照片、不联网。
真正把黑白变彩色、把糊脸变清楚要 AI 模型，转到 hopkit-imagegen / hopkit-old-photo-alive（收费）。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

IMG = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff", ".heic", ".heif"}
SIZES = {"原尺寸": None, "4寸": (413, 531), "5寸": (1050, 1500), "6寸": (1200, 1800),
         "A4": (2480, 3508), "1000px": (1000, None), "2000px": (2000, None), "3000px": (3000, None)}


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:24] or "照片"


def out_dir(p):
    d = Path(p).expanduser() if p else Path.cwd() / "修复结果"
    d.mkdir(parents=True, exist_ok=True)
    return d


def paths(a):
    p = Path(a.input).expanduser()
    if p.is_dir():
        fs = sorted(x for x in p.iterdir() if x.suffix.lower() in IMG)
        if not fs:
            raise hk.UserError(f"{p} 里没有图片（认 {'、'.join(sorted(IMG))}）")
        return fs
    if not p.is_file():
        raise hk.UserError(f"找不到文件或文件夹：{a.input}")
    if p.suffix.lower() not in IMG:
        raise hk.UserError(f"{p.name} 不是图片")
    return [p]


def open_img(f):
    from PIL import Image, ImageOps
    try:
        im = ImageOps.exif_transpose(Image.open(f)).convert("RGB")
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"打不开 {f.name}（{type(e).__name__}）") from None
    return im


def gray_stats(im):
    g = im.convert("L")
    small = g.resize((min(im.width, 480), max(1, round(min(im.width, 480) * im.height / im.width))), 1)
    px = list(getattr(small, "get_flattened_data", None) and small.get_flattened_data() or small.getdata())
    mean = sum(px) / len(px)
    return g, mean


def is_mono(im):
    """相邻像素的色差很小 → 黑白或近似黑白"""
    small = im.resize((min(im.width, 256), max(1, round(min(im.width, 256) * im.height / im.width))), 1)
    px = list(small.get_flattened_data()) if hasattr(small, "get_flattened_data") else list(small.getdata())
    n = max(1, len(px))
    sat = sum(max(p) - min(p) for p in px) / n
    return sat < 6, sat


def sharpness(im):
    from PIL import ImageFilter
    g = im.convert("L")
    small = g.resize((min(im.width, 480), max(1, round(min(im.width, 480) * im.height / im.width))), 1)
    e = small.filter(ImageFilter.FIND_EDGES)
    px = list(getattr(e, "get_flattened_data", None) and e.get_flattened_data() or e.getdata())
    m = sum(px) / len(px)
    return sum((x - m) ** 2 for x in px) / len(px), m


def trim(im, tol=28):
    """裁掉四周接近纯白／纯黑的相纸边。找不到内容边界就原样返回。"""
    from PIL import Image as PILImage, ImageChops
    g = im.convert("L")
    w, h = g.size
    # 用四角的中位色当背景色
    corners = [g.getpixel((0, 0)), g.getpixel((w - 1, 0)), g.getpixel((0, h - 1)), g.getpixel((w - 1, h - 1))]
    bg = sorted(corners)[len(corners) // 2]
    diff = ImageChops.difference(g, PILImage.new("L", g.size, bg))
    diff = diff.point(lambda x: 255 if x > tol else 0)
    box = diff.getbbox()
    if not box:
        return im, (0, 0, 0, 0)
    x0, y0, x1, y1 = box
    # 留一点边，别切到内容
    pad = max(2, min(w, h) // 100)
    x0, y0 = max(0, x0 - pad), max(0, y0 - pad)
    x1, y1 = min(w, x1 + pad), min(h, y1 + pad)
    if (x1 - x0) * (y1 - y0) < w * h * 0.5:   # 框出来还不到一半，多半不是相纸边，别裁
        return im, (0, 0, 0, 0)
    return im.crop((x0, y0, x1, y1)), (x0, y0, w - x1, h - y1)


def fix(im, up=1.0, denoise=True, sharpen=True, bright=False):
    from PIL import Image, ImageEnhance, ImageFilter
    out = im
    if up != 1.0:
        out = out.resize((max(1, round(im.width * up)), max(1, round(im.height * up))), Image.LANCZOS)
    if denoise:
        out = out.filter(ImageFilter.MedianFilter(3))
    if bright:
        out = ImageEnhance.Brightness(out).enhance(1.08)
        out = ImageEnhance.Contrast(out).enhance(1.06)
    if sharpen:
        out = out.filter(ImageFilter.UnsharpMask(radius=1.6, percent=110, threshold=3))
    return out


def quality(im):
    mono, sat = is_mono(im)
    sharp, _ = sharpness(im)
    _, mean = gray_stats(im)
    w, h = im.size
    score, says = 100, []
    if mono:
        says.append("黑白／接近黑白，想变彩色要 AI 上色")
    if sharp < 60:
        score -= 35
        says.append("很糊：能放大和锐化，但不会凭空长出细节")
    elif sharp < 100:
        score -= 15
        says.append("偏糊：放大到 6 寸以内还行")
    if min(w, h) < 600:
        score -= 30
        says.append(f"原图只有 {w}×{h}，放大后会糊")
    if mean < 40:
        score -= 15
        says.append("太暗，先提亮")
    elif mean > 225:
        score -= 10
        says.append("过亮，可能已经曝了")
    if max(w, h) / max(1, min(w, h)) > 2.2:
        says.append("很长的条幅，注意打印裁切")
    return {"mono": mono, "sat": sat, "sharp": sharp, "mean": mean, "size": (w, h), "score": max(0, score), "says": says}


def print_one(f, q):
    print(f"· {f.name}：{q['size'][0]}×{q['size'][1]}，清晰度 {q['sharp']:.0f}，亮度 {q['mean']:.0f}"
          + ("，黑白" if q["mono"] else "，彩色"))
    for s in q["says"]:
        print(f"    - {s}")
    lv = "可以修" if q["score"] >= 60 else ("勉强" if q["score"] >= 35 else "建议换原图")
    print(f"    评估：{q['score']}/100（{lv}）")


def cmd_check(a):
    fs = paths(a)
    bad = 0
    for f in fs:
        q = quality(open_img(f))
        print_one(f, q)
        if q["score"] < 35:
            bad += 1
    print(f"\n共 {len(fs)} 张，{bad} 张建议换原图。")
    print("上色、把脸变清楚要 AI 模型：hopkit-imagegen（收费，先报价）。只是去噪、放大、锐化，本机 prep 就够了。")
    return 0


def cmd_prep(a):
    size = a.size or "原尺寸"
    if size not in SIZES:
        raise hk.UserError(f"--size 写：{'、'.join(SIZES)}")
    fs = paths(a)
    d = out_dir(a.out)
    made = 0
    for f in fs:
        im = open_img(f)
        im, cut = trim(im)
        w, h = SIZES[size] if SIZES[size] else (im.width, im.height)
        if SIZES[size]:
            up = max(w / im.width, h / im.height) if h else w / im.width
        else:
            up = a.up
        im = fix(im, up=max(0.2, min(up, 8)), denoise=not a.no_denoise, sharpen=not a.no_sharpen, bright=a.bright)
        out = hk.new_path(d / f"{f.stem}_修复.png")
        im.save(out, "PNG")
        print(f"✔ {f.name} → {out.name}（{im.width}×{im.height}"
              + (f"，裁掉边 {cut[0]}/{cut[1]}/{cut[2]}/{cut[3]}" if any(cut) else "") + "）")
        made += 1
    print(f"\n共 {made} 张，都在 {d}。")
    if a.compare:
        for f in fs:
            out = d / f"{f.stem}_修复.png"
            if out.exists():
                make_compare(open_img(f), open_img(out), d / f"{f.stem}_对比.jpg")
        print("前后对比图也出了（_对比.jpg）。")
    print("想变成彩色、把脸修清楚：hopkit-imagegen（收费，先报价）；只想让老照片动起来：hopkit-old-photo-alive。")
    return 0


def make_compare(a, b, out):
    from PIL import Image, ImageDraw
    h = 900
    a2 = a.resize((round(a.width * h / a.height), h), Image.LANCZOS)
    b2 = b.resize((round(b.width * h / b.height), h), Image.LANCZOS)
    gap = 12
    im = Image.new("RGB", (a2.width + b2.width + gap, h + 34), (250, 250, 248))
    im.paste(a2, (0, 34))
    im.paste(b2, (a2.width + gap, 34))
    d = ImageDraw.Draw(im)
    d.text((8, 8), "修复前", fill=(90, 90, 90))
    d.text((a2.width + gap + 8, 8), "修复后", fill=(46, 107, 79))
    im.save(out, "JPEG", quality=90)
    return out


def cmd_prompt(a):
    fs = paths(a)
    for f in fs:
        im = open_img(f)
        q = quality(im)
        print(f"【{f.name}】" + ("黑白" if q["mono"] else "彩色") + f"，{q['size'][0]}×{q['size'][1]}")
        if not q["mono"]:
            print("  这张已经是彩色：上色工具多半用不上；要修清晰度、去划痕就行。")
            continue
        print("  上色前先定这几样（照着填，交给 AI 或修图师）：")
        for x in ("衣服：什么颜色（深蓝／藏青／灰）", "皮肤：偏白、偏黄还是偏红", "头发：黑、棕还是花白",
                  "背景：墙、树、天空分别什么颜色", "年代感：颜色别太鲜艳，旧照片的彩照也偏灰"):
            print(f"    □ {x}")
        print("  可以直接用的一段说明：")
        print('    「把这张黑白老照片上色，颜色自然、偏旧、不鲜艳；皮肤自然肤色，衣服深色，背景低调；'
              '保留原照片的颗粒和划痕，不改变人物长相和五官。」')
    print("\n上色、修复：hopkit-imagegen（收费，先报价）；本机先裁边去噪放大：prep。")
    return 0


def cmd_sample(a):
    from PIL import Image, ImageDraw, ImageFilter
    d = out_dir(a.out)
    im = Image.new("RGB", (1400, 1800), (245, 243, 238))
    dr = ImageDraw.Draw(im)
    dr.rectangle((120, 120, 1280, 1680), fill=(228, 224, 216))   # 相纸内的画面
    dr.ellipse((480, 520, 920, 1040), fill=(200, 196, 188))
    dr.rectangle((420, 1100, 980, 1680), fill=(96, 96, 100))
    im = im.filter(ImageFilter.GaussianBlur(1.2))
    f1 = d / "示例_带白边.jpg"
    im.save(f1, "JPEG", quality=88)
    # 一张黑白版
    f2 = d / "示例_黑白.jpg"
    im.convert("L").convert("RGB").save(f2, "JPEG", quality=88)
    print(f"已出两张示例图：{f1.name}（带白边、偏糊）、{f2.name}（黑白）")
    print(f"跑 check 看评估：\n  pr.py check {f1}")
    print(f"跑 prep 看修复：\n  pr.py prep {f1} --size 6寸 --compare")
    return 0


def doctor():
    from PIL import Image
    print(f"Python {sys.version.split()[0]}，Pillow {getattr(Image, '__version__', '?')}")
    try:
        import numpy  # noqa: F401
        print("numpy 可用")
    except ImportError:
        print("numpy 没装（不影响本机处理）")
    print("这个技能在本机运行，不联网、不上传照片、不用 Key。")
    print("上色、把脸修清楚要调模型（hopkit-imagegen，收费，先报价）。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="pr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("check", help="评估照片：能不能修、适不适合上色")
    c.add_argument("input", help="一张照片或一个文件夹")
    c = s.add_parser("prep", help="本机修：裁白边、去噪、锐化、放大")
    c.add_argument("input")
    c.add_argument("--size", default="原尺寸", help="原尺寸、4寸、5寸、6寸、A4、1000px、2000px、3000px")
    c.add_argument("--up", type=float, default=1.0, help="放大倍数（不写 --size 时用），如 2")
    c.add_argument("--out", help="输出文件夹，默认 ./修复结果")
    c.add_argument("--compare", action="store_true", help="同时出前后对比图")
    c.add_argument("--bright", action="store_true", help="同时提亮和加一点对比")
    c.add_argument("--no-denoise", action="store_true")
    c.add_argument("--no-sharpen", action="store_true")
    c = s.add_parser("prompt", help="出上色说明（该定哪些颜色）")
    c.add_argument("input")
    c = s.add_parser("sample", help="生成两张示例图（不联网）")
    c.add_argument("--out")
    return hk.run(p, {"check": cmd_check, "prep": cmd_prep, "prompt": cmd_prompt,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
