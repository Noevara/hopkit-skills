"""壁纸：把照片裁成各种手机、平板、电脑的壁纸尺寸（铺满、留边模糊），锁屏预览看时间会不会挡住脸；文字壁纸、渐变壁纸；头像；朋友圈九宫格切图。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import os
import re
import sys
from pathlib import Path

import hk_route as hk

# 名字: (宽, 高, 类别)；类别决定锁屏预览画哪些区域
DEVICES = {
    "iPhone 17 Pro Max": (1320, 2868, "iphone"), "iPhone 17 Pro": (1206, 2622, "iphone"), "iPhone 17": (1206, 2622, "iphone"),
    "iPhone Air": (1260, 2736, "iphone"),
    "iPhone 16 Pro Max": (1320, 2868, "iphone"), "iPhone 16 Pro": (1206, 2622, "iphone"), "iPhone 16 Plus": (1290, 2796, "iphone"),
    "iPhone 16": (1179, 2556, "iphone"), "iPhone 15 Pro Max": (1290, 2796, "iphone"), "iPhone 15 Pro": (1179, 2556, "iphone"),
    "iPhone 15": (1179, 2556, "iphone"), "iPhone 14": (1170, 2532, "iphone"), "iPhone 13": (1170, 2532, "iphone"),
    "iPhone 12": (1170, 2532, "iphone"), "iPhone 11": (828, 1792, "iphone"), "iPhone SE": (750, 1334, "iphone-se"),
    "安卓 1080P": (1080, 2400, "android"), "安卓 1.5K": (1220, 2712, "android"), "安卓 2K": (1440, 3200, "android"),
    "折叠屏内屏": (2156, 2344, "tablet"),
    "iPad Pro 13": (2064, 2752, "tablet"), "iPad Pro 11": (1668, 2420, "tablet"), "iPad Air 11": (1640, 2360, "tablet"),
    "iPad": (1640, 2360, "tablet"), "iPad mini": (1488, 2266, "tablet"),
    "电脑 1080P": (1920, 1080, "pc"), "电脑 2K": (2560, 1440, "pc"), "电脑 4K": (3840, 2160, "pc"), "带鱼屏": (3440, 1440, "pc"),
    "MacBook Air 13": (2560, 1664, "mac"), "MacBook Air 15": (2880, 1864, "mac"), "MacBook Pro 14": (3024, 1964, "mac"),
    "MacBook Pro 16": (3456, 2234, "mac"),
}
GROUPS = {
    "手机": ["iPhone 17 Pro Max", "iPhone 16", "安卓 1080P", "安卓 1.5K"],
    "苹果": ["iPhone 17 Pro Max", "iPhone 17 Pro", "iPhone 16", "iPhone 16 Plus", "iPhone 14", "iPhone SE"],
    "安卓": ["安卓 1080P", "安卓 1.5K", "安卓 2K"],
    "平板": ["iPad Pro 13", "iPad", "iPad mini"],
    "电脑": ["电脑 1080P", "电脑 2K", "电脑 4K", "MacBook Air 13", "MacBook Pro 14"],
    "全套": ["iPhone 17 Pro Max", "iPhone 16", "安卓 1.5K", "iPad", "电脑 2K", "电脑 4K", "MacBook Pro 14"],
}
PALETTES = {
    "雾蓝": ("#DCE6F0", "#9DB4CC", "#2B3A4A"), "奶油": ("#FFF6E8", "#F3D9B8", "#5A4330"), "樱粉": ("#FFE9EE", "#F6B8C8", "#7A2E45"),
    "薄荷": ("#E6F6EF", "#A8D8C2", "#245443"), "暮紫": ("#3B2C5A", "#1A1430", "#EDE3FF"), "夜空": ("#16223A", "#05070F", "#E8EEF8"),
    "落日": ("#FFB385", "#E0607E", "#FFFFFF"), "森林": ("#2F5D46", "#12281D", "#EAF2E6"), "黑白": ("#FFFFFF", "#FFFFFF", "#1A1A1A"),
    "纯黑": ("#111111", "#000000", "#EDEDED"),
}
NO_HEAD = set("，。、；：！？）」』》,.;:!?)")
WIN = os.environ.get("WINDIR", r"C:\Windows") + "\\Fonts\\"
FONTS = {
    "serif": [("/System/Library/Fonts/Supplemental/Songti.ttc", 6), (WIN + "simsun.ttc", 0), (WIN + "STSONG.TTF", 0),
              ("/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc", 2), ("/usr/share/fonts/noto-cjk/NotoSerifCJK-Regular.ttc", 2)],
    "sans": [("/System/Library/Fonts/STHeiti Medium.ttc", 1), ("/System/Library/Fonts/Hiragino Sans GB.ttc", 0),
             (WIN + "msyh.ttc", 0), (WIN + "simhei.ttf", 0),
             ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 2), ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0)],
}
_cache = {}


# ---------------------------------------------------------------- 基础

def font_path(kind, custom=None):
    if custom:
        if not os.path.exists(custom):
            raise hk.UserError(f"字体文件不存在：{custom}")
        return custom, 0
    for p, i in FONTS[kind] + FONTS["serif"] + FONTS["sans"]:
        if os.path.exists(p):
            return p, i
    raise hk.UserError("电脑上没找到中文字体，用 --font 指定一个 .ttf / .ttc / .otf 字体文件")


def F(kind, size, custom=None):
    from PIL import ImageFont
    key = (kind, int(size), custom)
    if key not in _cache:
        p, i = font_path(kind, custom)
        _cache[key] = ImageFont.truetype(p, max(8, int(size)), index=i)
    return _cache[key]


def norm_key(s):
    return re.sub(r"[\s_·-]+", "", s or "").lower()


def devices(spec):
    """「iPhone 16,电脑 2K」「手机」「1080x2400」→ [(名字, 宽, 高, 类别)]"""
    out = []
    for part in [x.strip() for x in re.split(r"[,，、;；]+", spec or "") if x.strip()]:
        m = re.fullmatch(r"(\d{3,5})\s*[x×*]\s*(\d{3,5})", part)
        if m:
            w, h = int(m[1]), int(m[2])
            out.append((f"{w}x{h}", w, h, "phone" if h > w * 1.6 else "tablet" if h > w else "pc"))
            continue
        if part in GROUPS:
            out += [(n,) + DEVICES[n] for n in GROUPS[part]]
            continue
        k = norm_key(part)
        hit = [n for n in DEVICES if norm_key(n) == k] or [n for n in DEVICES if k in norm_key(n)]
        if not hit:
            raise hk.UserError(f"不认识「{part}」：devices 命令看有哪些；也可以直接写分辨率，比如 1080x2400")
        n = hit[0]
        out.append((n,) + DEVICES[n])
    if not out:
        raise hk.UserError("写设备：--device \"iPhone 16\"，或者 手机 / 电脑 / 全套，或者分辨率 1080x2400")
    seen, uniq = set(), []
    for x in out:
        if (x[1], x[2]) not in seen:
            seen.add((x[1], x[2]))
            uniq.append(x)
    return uniq


def open_img(p):
    from PIL import Image, ImageOps
    f = hk.need_file(p, ".jpg", ".jpeg", ".png", ".webp", ".bmp", ".heic", ".heif", ".tif", ".tiff")
    if f.suffix.lower() in (".heic", ".heif"):
        try:
            import pillow_heif
            pillow_heif.register_heif_opener()
        except Exception:  # noqa: BLE001
            raise hk.UserError("这是 iPhone 的 HEIC 照片，先在相册里「导出」成 JPG，或者微信发给自己再存下来（会变成 JPG）")
    try:
        im = Image.open(f)
        im = ImageOps.exif_transpose(im)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"打不开这张图：{f.name}（{e}）")
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        bg = Image.new("RGB", im.size, "#FFFFFF")
        bg.paste(im, mask=im.split()[-1])
        return f, bg
    return f, im.convert("RGB")


def focus_point(im, focus):
    """返回主体中心（0–1）：center / top / bottom / left / right / auto / 「x,y」百分比"""
    f = (focus or "auto").strip().lower()
    fixed = {"center": (.5, .5), "中间": (.5, .5), "top": (.5, .25), "上": (.5, .25), "bottom": (.5, .75), "下": (.5, .75),
             "left": (.25, .5), "左": (.25, .5), "right": (.75, .5), "右": (.75, .5)}
    if f in fixed:
        return fixed[f]
    m = re.fullmatch(r"(\d{1,3})\s*%?\s*[,，]\s*(\d{1,3})\s*%?", f)
    if m:
        return min(int(m[1]), 100) / 100, min(int(m[2]), 100) / 100
    if f not in ("auto", "自动"):
        raise hk.UserError("--focus 写 auto、center、top、bottom、left、right，或者「横向%,纵向%」比如 50,30")
    face = find_face(im)
    if face:
        return face
    from PIL import ImageFilter, ImageStat
    sm = im.convert("L").resize((96, max(8, int(96 * im.height / im.width))))
    e = sm.filter(ImageFilter.FIND_EDGES)
    w, h = e.size
    px = e.load()
    tot = sx = sy = 0
    for y in range(1, h - 1):
        for x in range(1, w - 1):
            v = px[x, y] ** 2
            tot += v
            sx += v * x
            sy += v * y
    if not tot or ImageStat.Stat(e).mean[0] < 3:
        return .5, .5
    cx, cy = sx / tot / w, sy / tot / h
    return .5 + (cx - .5) * .8, .5 + (cy - .5) * .8


def find_face(im):
    try:
        import cv2
        import numpy as np
    except Exception:  # noqa: BLE001
        return None
    try:
        g = np.array(im.convert("L"))
        s = 800 / max(g.shape)
        if s < 1:
            g = cv2.resize(g, (int(g.shape[1] * s), int(g.shape[0] * s)))
        cc = cv2.CascadeClassifier(cv2.data.haarcascades + "haarcascade_frontalface_default.xml")
        fs = cc.detectMultiScale(g, 1.1, 6, minSize=(max(24, g.shape[1] // 25),) * 2)
        if len(fs) == 0:
            return None
        x0 = min(f[0] for f in fs)
        y0 = min(f[1] for f in fs)
        x1 = max(f[0] + f[2] for f in fs)
        y1 = max(f[1] + f[3] for f in fs)
        return (x0 + x1) / 2 / g.shape[1], (y0 + y1) / 2 / g.shape[0]
    except Exception:  # noqa: BLE001
        return None


def cover(im, W, H, fx, fy, zoom=1.0):
    from PIL import Image
    s = max(W / im.width, H / im.height) * zoom
    nw, nh = round(im.width * s), round(im.height * s)
    x = min(max(fx * nw - W / 2, 0), nw - W)
    y = min(max(fy * nh - H / 2, 0), nh - H)
    box = (x / s, y / s, (x + W) / s, (y + H) / s)
    return im.resize((W, H), Image.LANCZOS, box=box), s


def contain(im, W, H, bg="blur", pos=.5):
    from PIL import Image, ImageFilter
    s = min(W / im.width, H / im.height)
    nw, nh = round(im.width * s), round(im.height * s)
    small = im.resize((nw, nh), Image.LANCZOS)
    if bg == "blur":
        base, _ = cover(im, W, H, .5, .5)
        base = base.resize((max(1, W // 16), max(1, H // 16))).filter(ImageFilter.GaussianBlur(2)).resize((W, H), Image.BICUBIC)
        base = Image.blend(base, Image.new("RGB", (W, H), "#000000"), .18)
    else:
        base = Image.new("RGB", (W, H), bg)
    y = int((H - nh) * pos) if nh < H else 0
    base.paste(small, ((W - nw) // 2, y))
    return base, s, ((W - nw) / 2 / W, y / H, (W + nw) / 2 / W, (y + nh) / H)


def save(img, path, quality=94):
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.suffix.lower() in (".jpg", ".jpeg"):
        img.save(path, quality=quality, subsampling=0, optimize=True)
    else:
        img.save(path, optimize=True)
    return path


def out_dir(a):
    return Path(a.out).expanduser() if a.out else Path(".")


def safe(s):
    return re.sub(r'[\\/:*?"<>|#,，\s]+', "-", s).strip("-")


# ---------------------------------------------------------------- 锁屏、桌面遮挡区域

def zones(kind, W, H):
    """返回 [(名字, x0, y0, x1, y1)]，坐标是 0–1"""
    if kind in ("iphone", "phone"):
        return [("灵动岛", .36, .012, .64, .045), ("日期", .3, .075, .7, .1), ("时间", .12, .1, .88, .2),
                ("小组件", .15, .21, .85, .26), ("手电筒", .06, .89, .2, .95), ("相机", .8, .89, .94, .95)]
    if kind == "iphone-se":
        return [("状态栏", 0, 0, 1, .035), ("时间", .2, .08, .8, .2), ("提示", .2, .9, .8, .96)]
    if kind == "android":
        return [("状态栏", 0, 0, 1, .035), ("时间", .08, .08, .92, .2), ("日期", .25, .2, .75, .23),
                ("解锁", .35, .88, .65, .95)]
    if kind == "tablet":
        return [("时间", .2, .08, .8, .2), ("程序坞", .15, .9, .85, .97)]
    if kind == "mac":
        return [("菜单栏", 0, 0, 1, .03), ("程序坞", .2, .9, .8, .985)]
    return [("任务栏", 0, .955, 1, 1), ("桌面图标", 0, 0, .1, .6)]


def overlap(face, z):
    fx0, fy0, fx1, fy1 = face
    _, x0, y0, x1, y1 = z
    ix = max(0, min(fx1, x1) - max(fx0, x0))
    iy = max(0, min(fy1, y1) - max(fy0, y0))
    a = (fx1 - fx0) * (fy1 - fy0)
    return ix * iy / a if a else 0


def face_box(img):
    """壁纸成品上找脸，返回 0–1 的框；没有 OpenCV 或者没脸返回 None"""
    try:
        import cv2
        import numpy as np
    except Exception:  # noqa: BLE001
        return None
    try:
        g = np.array(img.convert("L"))
        s = 900 / max(g.shape)
        g2 = cv2.resize(g, (int(g.shape[1] * s), int(g.shape[0] * s))) if s < 1 else g
        cc = cv2.CascadeClassifier(cv2.data.haarcascades + "haarcascade_frontalface_default.xml")
        fs = cc.detectMultiScale(g2, 1.1, 6, minSize=(max(24, g2.shape[1] // 20),) * 2)
        if len(fs) == 0:
            return None
        h, w = g2.shape
        return [(x / w, y / h, (x + fw) / w, (y + fh) / h) for x, y, fw, fh in fs]
    except Exception:  # noqa: BLE001
        return None


def preview(img, kind):
    from PIL import Image, ImageDraw
    W, H = img.size
    lay = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(lay)
    m = min(W, H)
    for name, x0, y0, x1, y1 in zones(kind, W, H):
        box = [x0 * W, y0 * H, x1 * W, y1 * H]
        d.rounded_rectangle(box, radius=int(m * .02), fill=(255, 40, 40, 55), outline=(255, 60, 60, 220), width=max(2, int(m / 300)))
        f = F("sans", max(16, min((y1 - y0) * H * .45, m * .06)))
        tw = f.getlength(name)
        d.text(((box[0] + box[2] - tw) / 2, (box[1] + box[3]) / 2 - f.size * .6), name, font=f, fill=(255, 255, 255, 235),
               stroke_width=max(1, int(f.size / 14)), stroke_fill=(120, 0, 0, 200))
    return Image.alpha_composite(img.convert("RGBA"), lay).convert("RGB")


def report(img, kind, scale, cut, name, region=None):
    out = []
    if scale > 2:
        out.append(("提醒", f"{name}：原图放大了 {scale:.1f} 倍，会糊", "换一张更大的原图（相册里选「原图」）"))
    elif scale > 1.35:
        out.append(("提醒", f"{name}：原图放大了 {scale:.1f} 倍，近看会有点软", ""))
    if cut > .45:
        out.append(("提醒", f"{name}：裁掉了 {cut:.0%} 的画面", "横图做手机壁纸会裁掉很多，主体偏了用 --focus 调，或者 --mode blur 整张放进去、上下补模糊背景"))
    fs = face_box(img)
    if fs and region:
        fs = [f for f in fs if f[0] >= region[0] - .01 and f[1] >= region[1] - .01 and f[2] <= region[2] + .01 and f[3] <= region[3] + .01]
    if fs:
        for z in zones(kind, *img.size):
            if z[0] in ("时间", "日期", "灵动岛", "程序坞", "任务栏", "菜单栏") and any(overlap(f, z) > .25 for f in fs):
                if region:
                    tip = "--pos 改大一点（比如 0.8）把照片往下放"
                else:
                    tip = "照片里脸太靠上：加 --zoom 1.3（放大后脸往下移），或者 --mode blur 整张放进去、补模糊背景"
                if kind == "iphone":
                    tip += "；iPhone 锁屏也可以打开「景深效果」让人盖在时间前面"
                out.append(("提醒", f"{name}：脸被「{z[0]}」挡住了", tip))
                break
    return out


# ---------------------------------------------------------------- 命令

def cmd_devices(a):
    print("设备和分辨率（--device 写名字、分组或者「宽x高」）：\n")
    last = None
    for n, (w, h, k) in DEVICES.items():
        cat = {"iphone": "iPhone", "iphone-se": "iPhone", "android": "安卓手机", "tablet": "平板、折叠屏", "pc": "电脑", "mac": "Mac"}[k]
        if cat != last:
            print(f"  {cat}")
            last = cat
        print(f"    {n:<18} {w}×{h}")
    print("\n分组：" + "；".join(f"{g} = {'、'.join(v)}" for g, v in GROUPS.items()))
    print("\n安卓机型太多，按屏幕分辨率选；不知道就在手机「设置 → 关于手机」或者截一张屏看图片大小。")
    return 0


def cmd_fit(a):
    f, im = open_img(a.image)
    devs = devices(a.device)
    fx, fy = focus_point(im, a.focus)
    od = out_dir(a)
    issues = []
    print(f"原图 {f.name}：{im.width}×{im.height}，主体中心约在 横 {fx:.0%}、纵 {fy:.0%}" + ("（按 --focus）" if a.focus not in (None, "auto", "自动") else "（自动找的）"))
    for n, W, H, k in devs:
        region = None
        if a.mode in ("blur", "color"):
            img, s, region = contain(im, W, H, "blur" if a.mode == "blur" else a.bg, pos=a.pos)
            cut = 0
        else:
            img, s = cover(im, W, H, fx, fy, a.zoom)
            cut = 1 - (W * H) / (im.width * s * im.height * s)
        out = hk.new_path(od / f"{f.stem}-{safe(n)}.{a.format}")
        save(img, out)
        line = f"  {n:<18} {W}×{H} → {out}"
        if a.preview:
            pv = hk.new_path(od / f"{f.stem}-{safe(n)}-预览.jpg")
            save(preview(img, k), pv, 85)
            line += f"（预览 {pv.name}）"
        print(line)
        issues += report(img, k, s, cut, n, region)
    if issues:
        print("")
        for lv, msg, tip in issues:
            print(f"  {lv} {msg}" + (f"：{tip}" if tip else ""))
    print("\niPhone 设壁纸时关掉「透视缩放」，不然会再放大一点；电脑壁纸选「填充」。")
    return 0


def cmd_preview(a):
    f, im = open_img(a.image)
    n, W, H, k = devices(a.device)[0]
    if (im.width, im.height) != (W, H):
        img, s = cover(im, W, H, *focus_point(im, a.focus))
    else:
        img, s = im, 1
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path(f"{f.stem}-{safe(n)}-预览.jpg"))
    save(preview(img, k), out, 85)
    print(f"预览：{out}（红框是{n}锁屏、桌面会被盖住的地方，位置是大概的）")
    for lv, msg, tip in report(img, k, s, 0, n):
        print(f"  {lv} {msg}" + (f"：{tip}" if tip else ""))
    return 0


def wrap(font, s, width):
    out = []
    for para in s.split("\n"):
        line = ""
        for ch in para:
            if line and font.getlength(line + ch) > width and ch not in NO_HEAD:
                out.append(line)
                line = ch
            else:
                line += ch
        out.append(line)
    return out


def background(W, H, pal, image=None, blur=0):
    from PIL import Image, ImageFilter
    c1, c2, _ = pal
    if image:
        _, im = open_img(image)
        bg, _ = cover(im, W, H, .5, .5)
        if blur:
            bg = bg.filter(ImageFilter.GaussianBlur(blur * min(W, H) / 1000))
        return Image.blend(bg, Image.new("RGB", (W, H), "#000000"), .25)
    top = Image.new("RGB", (W, H), c1)
    bot = Image.new("RGB", (W, H), c2)
    return Image.composite(bot, top, Image.linear_gradient("L").resize((W, H)))


def palette(name):
    if not name:
        return PALETTES["雾蓝"]
    if name in PALETTES:
        return PALETTES[name]
    cs = re.findall(r"#?[0-9A-Fa-f]{6}\b", name)
    if len(cs) >= 2:
        cs = ["#" + c.lstrip("#") for c in cs]
        light = sum(int(cs[0][i:i + 2], 16) * w for i, w in ((1, .299), (3, .587), (5, .114))) > 140
        return cs[0], cs[1], cs[2] if len(cs) > 2 else ("#222222" if light else "#F5F5F5")
    raise hk.UserError(f"配色写：{'、'.join(PALETTES)}；或者两三个颜色「#FFE9EE,#F6B8C8,#7A2E45」（上、下、字）")


def text_wall(W, H, kind, text, sub, pal, font_kind, custom, vertical, image=None, blur=0):
    from PIL import ImageDraw
    img = background(W, H, pal, image, blur)
    d = ImageDraw.Draw(img)
    fg = pal[2] if not image else "#FFFFFF"
    m = min(W, H)
    portrait = H > W
    zs = [z for z in zones(kind, W, H) if z[1] < .5 < z[3]]
    top_block = max([z[4] for z in zs if z[2] < .3] + [0])
    bot_block = min([z[2] for z in zs if z[2] > .7] + [1])
    y0, y1 = (top_block + .04) * H, (bot_block - .04) * H
    width = W * (.78 if portrait else .6)
    text = text.strip()
    if vertical:
        cols = [c for c in text.split("\n") if c.strip()]
        for sz in [m * x / 100 for x in range(11, 3, -1)]:
            fnt = F(font_kind, sz, custom)
            colh = max(len(c) for c in cols) * sz * 1.25
            if colh <= (y1 - y0) * .8 and len(cols) * sz * 1.9 <= width:
                break
        tot_w = len(cols) * sz * 1.9
        x = W / 2 + tot_w / 2 - sz * 1.45
        ys = y0 + ((y1 - y0) - colh) / 2
        for c in cols:
            y = ys
            for ch in c:
                if ch in "，。、；：！？":
                    d.text((x + sz * .55, y - sz * .35), ch, font=fnt, fill=fg)
                else:
                    d.text((x, y), ch, font=fnt, fill=fg)
                y += sz * 1.25
            x -= sz * 1.9
        blk_bottom = ys + colh
    else:
        for sz in [m * x / 100 for x in range(10, 3, -1)]:
            fnt = F(font_kind, sz, custom)
            lines = wrap(fnt, text, width)
            th = len(lines) * sz * 1.6
            if th <= (y1 - y0) * .7 and len(lines) <= 8:
                break
        ys = y0 + ((y1 - y0) - th) / 2 + (H * .03 if portrait else 0)
        y = ys
        for ln in lines:
            tw = fnt.getlength(ln)
            d.text(((W - tw) / 2, y), ln, font=fnt, fill=fg)
            y += sz * 1.6
        blk_bottom = y
    if sub:
        sf = F("sans", m * .032, custom)
        for ln in wrap(sf, sub, width):
            tw = sf.getlength(ln)
            d.text(((W - tw) / 2, blk_bottom + m * .05), ln, font=sf, fill=fg)
            blk_bottom += m * .05
    return img


def cmd_text(a):
    text = a.text.replace("\\n", "\n")
    if len(re.sub(r"\s", "", text)) > 80:
        raise hk.UserError("字太多了，壁纸放一两句话（80 字以内）")
    pal = palette(a.theme)
    kind = "serif" if a.serif else "sans"
    od = out_dir(a)
    for n, W, H, k in devices(a.device):
        img = text_wall(W, H, k, text, a.sub, pal, kind, a.font, a.vertical, a.image, a.blur)
        out = hk.new_path(od / f"文字壁纸-{safe(text[:8])}-{safe(n)}.png")
        save(img, out)
        line = f"  {n:<18} {W}×{H} → {out}"
        if a.preview:
            pv = hk.new_path(od / f"文字壁纸-{safe(text[:8])}-{safe(n)}-预览.jpg")
            save(preview(img, k), pv, 85)
            line += f"（预览 {pv.name}）"
        print(line)
    print("文字放在时间和底部按钮之间，锁屏不会被挡。")
    return 0


def cmd_gradient(a):
    from PIL import Image, ImageDraw, ImageFilter
    pal = palette(a.theme)
    od = out_dir(a)
    for n, W, H, k in devices(a.device):
        if a.style == "光斑":
            img = background(W, H, pal)
            lay = Image.new("RGB", (W, H), pal[1])
            d = ImageDraw.Draw(lay)
            import random
            rng = random.Random(a.theme or "x")
            for _ in range(7):
                r = rng.uniform(.18, .42) * max(W, H)
                x, y = rng.uniform(0, W), rng.uniform(0, H)
                c = rng.choice([pal[0], pal[1], pal[2]])
                d.ellipse([x - r, y - r, x + r, y + r], fill=c)
            lay = lay.filter(ImageFilter.GaussianBlur(max(W, H) * .09))
            img = Image.blend(img, lay, .55)
        else:
            img = background(W, H, pal)
        out = hk.new_path(od / f"渐变壁纸-{safe(a.theme or '雾蓝')}-{safe(n)}.png")
        save(img, out)
        print(f"  {n:<18} {W}×{H} → {out}")
    return 0


def cmd_avatar(a):
    from PIL import Image, ImageDraw
    f, im = open_img(a.image)
    fx, fy = focus_point(im, a.focus)
    S = a.px
    img, s = cover(im, S, S, fx, fy, a.zoom)
    od = out_dir(a)
    out = hk.new_path(od / f"{f.stem}-头像-{S}.png")
    if a.border:
        d = ImageDraw.Draw(img)
        w = max(4, S // 40)
        d.rectangle([w / 2, w / 2, S - w / 2, S - w / 2], outline=a.border, width=w) if not a.round else None
    if a.round:
        mask = Image.new("L", (S * 4, S * 4), 0)
        ImageDraw.Draw(mask).ellipse([0, 0, S * 4 - 1, S * 4 - 1], fill=255)
        mask = mask.resize((S, S), Image.LANCZOS)
        rgba = img.convert("RGBA")
        if a.border:
            d = ImageDraw.Draw(rgba)
            w = max(4, S // 40)
            d.ellipse([w / 2, w / 2, S - w / 2, S - w / 2], outline=a.border, width=w)
        rgba.putalpha(mask)
        rgba.save(out)
    else:
        save(img, out)
    print(f"头像：{out}（{S}×{S}{'，圆形透明底' if a.round else ''}）")
    if s > 1.5:
        print(f"  提醒 原图放大了 {s:.1f} 倍，会糊：换更大的原图")
    print("微信、QQ、小红书上传时还会再让你框一次，头像都是方图，显示时会裁成圆形或圆角；主体放中间。")
    return 0


GRID = {4: (2, 2), 6: (3, 2), 9: (3, 3), 3: (3, 1), 2: (2, 1)}


def cmd_grid(a):
    f, im = open_img(a.image)
    if a.n not in GRID:
        raise hk.UserError("宫格写 2、3、4、6、9")
    cols, rows = GRID[a.n]
    cell = a.px
    gap = a.gap
    W, H = cols * cell + (cols - 1) * gap, rows * cell + (rows - 1) * gap
    img, s = cover(im, W, H, *focus_point(im, a.focus))
    od = out_dir(a) / f"{f.stem}-{a.n}宫格"
    od.mkdir(parents=True, exist_ok=True)
    i = 0
    for r in range(rows):
        for c in range(cols):
            i += 1
            x, y = c * (cell + gap), r * (cell + gap)
            save(img.crop((x, y, x + cell, y + cell)), od / f"{i:02d}.jpg", 95)
    print(f"{a.n} 宫格：{od}（{i} 张 {cell}×{cell}，按 01、02… 的顺序从左到右、从上到下选图）")
    if s > 1.5:
        print(f"  提醒 原图放大了 {s:.1f} 倍，会糊：换更大的原图")
    if gap:
        print(f"格子之间按 {gap} 像素的缝留空了，拼起来不错位。")
    else:
        print("朋友圈小图之间有缝，想让拼起来的线条不错位，加 --gap 30 左右。")
    return 0


def cmd_check(a):
    f, im = open_img(a.image)
    print(f"{f.name}：{im.width}×{im.height}，{f.stat().st_size / 1024 / 1024:.1f} MB")
    for n, W, H, k in devices(a.device):
        s = max(W / im.width, H / im.height)
        cut = 1 - min(W / H, im.width / im.height) / max(W / H, im.width / im.height)
        tag = "够大" if s <= 1.05 else f"要放大 {s:.1f} 倍" + ("，会糊" if s > 2 else "，近看有点软" if s > 1.35 else "")
        print(f"  {n:<18} {W}×{H}：{tag}；比例差 {cut:.0%}" + ("，裁掉很多，考虑 --mode blur" if cut > .45 else ""))
    return 0


def doctor():
    import PIL
    print(f"Python {sys.version.split()[0]}，Pillow {PIL.__version__}")
    try:
        p, _ = font_path("sans")
        print(f"中文字体：{p}")
    except hk.UserError as e:
        print(f"✘ {e}")
        return 1
    try:
        import cv2
        print(f"OpenCV {cv2.__version__}：能找脸，裁剪时自动把脸放好、预览时查时间挡没挡脸")
    except Exception:  # noqa: BLE001
        print("没有 OpenCV：自动找主体按画面细节估，不找脸（不影响使用）")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="wp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("devices", help="设备和分辨率")
    c = s.add_parser("fit", help="照片裁成壁纸")
    c.add_argument("image")
    c.add_argument("--device", default="手机")
    c.add_argument("--mode", default="fill", choices=["fill", "blur", "color"], help="fill 铺满裁剪；blur 整张放进去、补模糊背景；color 补纯色")
    c.add_argument("--bg", default="#000000", help="--mode color 的颜色")
    c.add_argument("--pos", type=float, default=.55, help="整张放进去时上下位置，0 顶、1 底")
    c.add_argument("--focus", default="auto")
    c.add_argument("--zoom", type=float, default=1.0, help="再放大一点，比如 1.2")
    c.add_argument("--format", default="jpg", choices=["jpg", "png"])
    c.add_argument("--preview", action="store_true", help="另出一张画了锁屏遮挡区域的预览")
    c.add_argument("--out")
    c = s.add_parser("preview", help="看壁纸哪里会被时间、按钮挡住")
    c.add_argument("image")
    c.add_argument("--device", default="iPhone 16")
    c.add_argument("--focus", default="auto")
    c.add_argument("--out")
    c = s.add_parser("text", help="文字壁纸")
    c.add_argument("text")
    c.add_argument("--sub", help="小字，比如出处、署名")
    c.add_argument("--device", default="iPhone 16")
    c.add_argument("--theme", help="、".join(PALETTES) + "；或者「#上,#下,#字」")
    c.add_argument("--serif", action="store_true", help="宋体（默认黑体）")
    c.add_argument("--vertical", action="store_true", help="竖排，从右往左，每行一列")
    c.add_argument("--image", help="用照片当背景（会压暗）")
    c.add_argument("--blur", type=float, default=0, help="背景照片模糊，比如 20")
    c.add_argument("--font")
    c.add_argument("--preview", action="store_true")
    c.add_argument("--out")
    c = s.add_parser("gradient", help="渐变、光斑壁纸")
    c.add_argument("--theme")
    c.add_argument("--style", default="渐变", choices=["渐变", "光斑"])
    c.add_argument("--device", default="手机")
    c.add_argument("--out")
    c = s.add_parser("avatar", help="头像")
    c.add_argument("image")
    c.add_argument("--px", type=int, default=1080)
    c.add_argument("--round", action="store_true", help="圆形、透明底 PNG")
    c.add_argument("--border", help="描边颜色，比如 #FFFFFF")
    c.add_argument("--focus", default="auto")
    c.add_argument("--zoom", type=float, default=1.0)
    c.add_argument("--out")
    c = s.add_parser("grid", help="朋友圈九宫格切图")
    c.add_argument("image")
    c.add_argument("--n", type=int, default=9)
    c.add_argument("--px", type=int, default=1080, help="每格边长")
    c.add_argument("--gap", type=int, default=0, help="格子之间留多少像素，模拟朋友圈的缝")
    c.add_argument("--focus", default="auto")
    c.add_argument("--out")
    c = s.add_parser("check", help="看一张图够不够做某个设备的壁纸")
    c.add_argument("image")
    c.add_argument("--device", default="全套")
    return hk.run(p, {"devices": cmd_devices, "fit": cmd_fit, "preview": cmd_preview, "text": cmd_text, "gradient": cmd_gradient,
                      "avatar": cmd_avatar, "grid": cmd_grid, "check": cmd_check}, argv)


if __name__ == "__main__":
    sys.exit(main())
