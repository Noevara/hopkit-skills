"""改图：本机裁剪、缩放、压缩、加文字、拼图、打码、纯色背景抠图换底（不联网、不要 Key）；
换背景、换衣服、消除路人等要调模型的一步单独一个命令 ai：先报价，加 --yes 才发图、才扣费。
写出来的都是新文件，原图不动、不覆盖。"""
from __future__ import annotations

import argparse
import base64
import io
import json
import math
import os
import re
import sys
import time
import urllib.error
import urllib.request
from pathlib import Path

import hk_route as hk

KINDS = (".jpg", ".jpeg", ".png", ".webp", ".bmp")
BASE_URL = os.environ.get("ZHIYAN_BASE_URL", "https://hopkit.ai/v1").rstrip("/")
UA = "zhiyan-skill/1.0"
MODELS = {  # 名字: (默认单价, 说明)；单价以平台公开价格表为准，查得到就用查到的
    "seedream-5.0": (0.25, "默认，约 30 秒，高清"),
    "dola-seedream-5-5-261028": (0.35, "新版，中文字更准"),
    "nano-banana-2": (0.4, "约 40 秒"),
    "nano-banana-pro": (0.5, "细节最好"),
}
KEEP = "只改上面说的地方，人物的长相、表情、姿势、身材、构图、光线方向和画面里的文字都保持原样，不要加水印、边框和文字。"
DO = {
    "换背景": "把这张照片的背景换成：{want}。主体的边缘、头发丝要自然，光线和影子跟新背景协调。",
    "换衣服": "把照片里人物身上的衣服换成：{want}。衣服的褶皱、遮挡关系要自然，衣着完整得体。",
    "去路人": "把这张照片里除主体以外的路人去掉，用周围的背景自然补上。{want}",
    "去杂物": "把这张照片里的这些东西去掉，用周围的背景自然补上：{want}。",
    "纯色背景": "把这张照片的背景整个换成均匀的纯色 {want}，不要渐变、不要影子，主体边缘清楚。",
    "变清晰": "把这张照片变清晰：去掉模糊、噪点和压缩痕迹，不改变人物长相和任何内容。{want}",
    "调色": "调整这张照片的色调和光线：{want}。不增加、不去掉任何东西。",
    "换风格": "把这张照片改成这种画风：{want}，人物和构图保持能认出来。",
    "自己写": "{want}",
}
NEED_WANT = {"换背景", "换衣服", "去杂物", "调色", "换风格", "自己写"}
REFUSE = [
    (re.compile(r"裸|脱光|脱掉|脱衣|不穿|没穿|透视装|情趣|色情|性感内衣|undress|nude|naked", re.I), "不做裸露、色情的改图"),
    (re.compile(r"身份证|护照|驾驶证|驾照|户口本|结婚证|毕业证|学位证|营业执照|公章|印章|发票|收据|病历|诊断证明|成绩单|流水|"
                r"转账(记录|截图|凭证)|聊天记录|聊天截图|付款截图|余额截图"), "不改证件、公章、票据、证明、转账和聊天截图"),
    (re.compile(r"(去|消|抹|除|擦).{0,4}(水印|版权|署名|logo)", re.I), "不去别人的水印和署名；自己的图，请用没加水印的原图"),
]


# ---------------------------------------------------------------- 读写

def load(p):
    from PIL import Image, ImageOps
    f = hk.need_file(p)
    if f.suffix.lower() in (".heic", ".heif"):
        raise hk.UserError(f"{f.name} 是 HEIC，请先在手机或电脑上另存为 JPG")
    if f.suffix.lower() not in KINDS:
        raise hk.UserError(f"{f.name} 不是 {'、'.join(KINDS)} 图片")
    try:
        im = Image.open(f)
        im.load()
    except Image.DecompressionBombError:
        raise hk.UserError(f"{f.name} 太大了，读不了")
    except Exception:  # noqa: BLE001
        raise hk.UserError(f"{f.name} 打不开，可能坏了，或者后缀和内容对不上")
    icc = im.info.get("icc_profile") if im.mode in ("RGB", "RGBA") else None  # 灰度、CMYK 转成 RGB 后原来的配置就不对了
    im = ImageOps.exif_transpose(im)
    if im.mode not in ("RGB", "RGBA") or "transparency" in im.info:
        im = im.convert("RGBA" if im.mode in ("LA", "PA") or "transparency" in im.info else "RGB")
    im.info = {}  # 注释、XMP、EXIF 不带进新文件
    return f, im, icc


def flat(im, color=(255, 255, 255)):
    from PIL import Image
    if im.mode != "RGBA":
        return im.convert("RGB")
    bg = Image.new("RGB", im.size, color)
    bg.paste(im, mask=im.getchannel("A"))
    return bg


def target(f, a, tag, ext=None):
    if getattr(a, "out", None):
        o = Path(a.out).expanduser()
        if o.suffix.lower() not in KINDS:
            raise hk.UserError(f"--out 要以 {'、'.join(KINDS)} 结尾")
        return hk.new_path(o)
    e = ext or (f.suffix.lower() if f.suffix.lower() in (".jpg", ".jpeg", ".png", ".webp") else ".png")
    return hk.new_path(f.with_name(f"{f.stem}-{tag}{e}"))


def save(im, o, icc=None, quality=92):
    kw = {"icc_profile": icc} if icc else {}
    e = o.suffix.lower()
    if e in (".jpg", ".jpeg"):
        if im.mode == "RGBA":
            print("提醒：JPG 没有透明，透明的地方填了白色；要透明请 --out 一个 .png")
        flat(im).save(o, "JPEG", quality=quality, subsampling=0 if quality >= 90 else 2, optimize=True, **kw)
    elif e == ".webp":
        im.save(o, "WEBP", quality=quality, **kw)
    elif e == ".bmp":
        flat(im).save(o, "BMP")
    else:
        im.save(o, "PNG", optimize=True, **kw)
    print(f"写好了：{o}（{im.width}×{im.height}，{o.stat().st_size / 1024:.0f} KB）")
    return o


def color_of(s):
    from PIL import ImageColor
    names = {"白": "#ffffff", "白色": "#ffffff", "黑": "#000000", "黑色": "#000000", "红": "#d81e06", "红色": "#d81e06",
             "蓝": "#438edb", "蓝色": "#438edb", "黄": "#ffd400", "黄色": "#ffd400", "绿": "#00a651", "绿色": "#00a651", "灰": "#f2f2f2", "灰色": "#f2f2f2"}
    try:
        return ImageColor.getrgb(names.get(s, s))[:3]
    except ValueError:
        raise hk.UserError(f"认不出颜色「{s}」：写 白、黑、红、蓝、黄、绿、灰，或者 #438edb 这样的色号")


def box_of(s, im):
    """x,y,宽,高；带 % 的按图的百分比"""
    parts = [x.strip() for x in re.split(r"[,，]", s)]
    try:
        v = [float(x.rstrip("%")) / 100 * (im.width if i % 2 == 0 else im.height) if x.endswith("%") else float(x)
             for i, x in enumerate(parts)]
        if len(v) != 4 or not all(math.isfinite(x) for x in v):
            raise ValueError
    except ValueError:
        raise hk.UserError("位置写成 左,上,宽,高，像素或百分比都行，例如 10%,20%,30%,15%")
    x, y, w, h = (round(t) for t in v)
    x0, y0, x1, y1 = max(0, x), max(0, y), min(im.width, x + w), min(im.height, y + h)
    if x1 - x0 < 1 or y1 - y0 < 1:
        raise hk.UserError(f"这个位置不在图里（图是 {im.width}×{im.height}）")
    return x0, y0, x1, y1


def font_of(size):
    from PIL import ImageFont
    win = os.environ.get("WINDIR", r"C:\Windows")
    # (文件, 第几个字形)：要简体的，繁体字形的逗号会在中间
    for f, i in (("/System/Library/Fonts/Hiragino Sans GB.ttc", 2), ("/System/Library/Fonts/STHeiti Medium.ttc", 1),
                 (os.path.join(win, "Fonts", "msyhbd.ttc"), 0), (os.path.join(win, "Fonts", "msyh.ttc"), 0), (os.path.join(win, "Fonts", "simhei.ttf"), 0),
                 ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 2), ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0)):
        try:
            if os.path.exists(f):
                return ImageFont.truetype(f, size, index=i)
        except OSError:
            continue
    raise hk.UserError("这台电脑上没找到中文字体，加不了文字")


# ---------------------------------------------------------------- 本机功能

def cmd_info(a):
    f, im, _ = load(a.file)
    from PIL import Image
    ex = Image.open(f).getexif()
    print(f"{f.name}：{im.width}×{im.height}，{f.stat().st_size / 1024:.0f} KB，{'有' if im.mode == 'RGBA' else '没有'}透明通道")
    if 0x8825 in ex and ex.get_ifd(0x8825):
        print("⚠ 照片里带着拍摄地点（GPS）。发给别人之前用 clean 去掉")
    if ex.get(0x0132) or ex.get(0x0110):
        print("照片里带着拍摄时间或手机型号")


def cmd_grid(a):
    """在预览上画百分比格子，方便说位置"""
    from PIL import ImageDraw
    f, im, _ = load(a.file)
    im = flat(im)
    im.thumbnail((1400, 1400))
    d = ImageDraw.Draw(im)
    fo = font_of(max(12, min(im.size) // 45))
    for i in range(1, 10):
        x, y = im.width * i // 10, im.height * i // 10
        for c, o in (((0, 0, 0), 1), ((255, 255, 255), 0)):
            d.line([(x + o, 0), (x + o, im.height)], fill=c)
            d.line([(0, y + o), (im.width, y + o)], fill=c)
        d.text((x + 3, 2), f"{i}0%", font=fo, fill=(255, 255, 255), stroke_width=2, stroke_fill=(0, 0, 0))
        d.text((3, y + 2), f"{i}0%", font=fo, fill=(255, 255, 255), stroke_width=2, stroke_fill=(0, 0, 0))
    save(im, target(f, a, "格子", ".jpg"), quality=85)


def cmd_crop(a):
    f, im, icc = load(a.file)
    if a.box:
        b = box_of(a.box, im)
    else:
        m = re.match(r"^(\d+(?:\.\d+)?)[:：xX×](\d+(?:\.\d+)?)$", a.ratio or "")
        if not m or not float(m[1]) or not float(m[2]):
            raise hk.UserError("写 --ratio 3:4（按比例）或 --box 左,上,宽,高")
        r = float(m[1]) / float(m[2])
        w, h = (im.width, round(im.width / r)) if im.width / im.height < r else (round(im.height * r), im.height)
        w, h = max(1, w), max(1, h)
        ax = {"左": 0, "右": 1}.get(a.keep, 0.5)
        ay = {"上": 0, "下": 1}.get(a.keep, 0.5)
        x, y = round((im.width - w) * ax), round((im.height - h) * ay)
        b = (x, y, x + w, y + h)
        print(f"裁掉了 {100 - w * h * 100 / (im.width * im.height):.0f}% 的画面，保留{'中间' if a.keep == '中' else a.keep + '边'}，看一下主体在不在")
    save(im.crop(b), target(f, a, "裁剪"), icc)


def cmd_resize(a):
    from PIL import Image
    f, im, icc = load(a.file)
    if not (a.width or a.height or a.edge):
        raise hk.UserError("写 --width、--height 或 --edge（长边）其中一个")
    if any(v is not None and not 1 <= v <= 20000 for v in (a.width, a.height, a.edge)):
        raise hk.UserError("尺寸要在 1 到 20000 之间")
    if a.width and a.height:
        size = (a.width, a.height)
        if abs(a.width / a.height - im.width / im.height) > 0.02 * im.width / im.height:
            raise hk.UserError(f"图是 {im.width}×{im.height}，缩成 {a.width}×{a.height} 会变形：先 crop --ratio {a.width}:{a.height}")
    else:
        k = a.width / im.width if a.width else a.height / im.height if a.height else a.edge / max(im.size)
        size = (max(1, round(im.width * k)), max(1, round(im.height * k)))
    if size[0] * size[1] > 100_000_000:
        raise hk.UserError("放得太大了")
    if size[0] > im.width * 1.05:
        print("提醒：放大不会变清晰，要变清晰用 ai --do 变清晰")
    save(im.resize(size, Image.LANCZOS), target(f, a, f"{size[0]}x{size[1]}"), icc)


def cmd_compress(a):
    from PIL import Image
    f, im, icc = load(a.file)
    if not 5 <= a.kb <= 100000:
        raise hk.UserError("--kb 要在 5 到 100000 之间")
    if f.stat().st_size <= a.kb * 1024:
        print(f"已经是 {f.stat().st_size / 1024:.0f} KB，不用压")
        return 0
    im = flat(im)
    o = target(f, a, f"{a.kb}KB", ".jpg")
    if o.suffix.lower() not in (".jpg", ".jpeg"):
        raise hk.UserError("压到指定大小只能出 .jpg")
    cur = im
    for _ in range(14):
        lo, hi, best = 30, 92, None
        while lo <= hi:
            q = (lo + hi) // 2
            buf = io.BytesIO()
            cur.save(buf, "JPEG", quality=q, optimize=True)
            if buf.tell() <= a.kb * 1024:
                best, lo = (q, buf.getvalue()), q + 1
            else:
                hi = q - 1
        if best and (best[0] >= 60 or max(cur.size) <= 600):
            o.write_bytes(best[1])
            print(f"写好了：{o}（{cur.width}×{cur.height}，{len(best[1]) / 1024:.0f} KB，质量 {best[0]}）")
            return 0
        if min(cur.size) < 60:
            break
        cur = im.resize((max(1, int(cur.width * .8)), max(1, int(cur.height * .8))), Image.LANCZOS)
    raise hk.UserError(f"压不到 {a.kb} KB")


def cmd_turn(a):
    from PIL import Image
    f, im, icc = load(a.file)
    if not a.flip and not a.angle:
        raise hk.UserError("写 --angle 90（顺时针）或 --flip 左右")
    if not math.isfinite(a.angle):
        raise hk.UserError("--angle 写个数字")
    if a.flip:
        im = im.transpose(Image.FLIP_LEFT_RIGHT if a.flip == "左右" else Image.FLIP_TOP_BOTTOM)
    if a.angle:
        im = im.rotate(-a.angle, expand=True, resample=Image.BICUBIC, fillcolor=(255, 255, 255, 0)[:len(im.getbands())])
    save(im, target(f, a, "转"), icc)


def cmd_clean(a):
    f, im, icc = load(a.file)
    print("拍摄地点、时间、手机型号都不会留在新文件里")
    save(im, target(f, a, "无信息"), icc, quality=95)


def wrap(d, text, fo, width):
    out = []
    for para in text.replace("\\n", "\n").split("\n"):
        line = ""
        for c in para:
            if line and d.textlength(line + c, font=fo) > width:
                out.append(line)
                line = c
            else:
                line += c
        out.append(line)
    return out


def cmd_text(a):
    from PIL import Image, ImageDraw
    f, im, icc = load(a.file)
    if not a.text.strip():
        raise hk.UserError("没有文字")
    size = a.size or max(14, min(im.size) // 14)
    if not 6 <= size <= 2000:
        raise hk.UserError("--size 要在 6 到 2000 之间")
    fo = font_of(size)
    base = im.convert("RGBA")
    lay = Image.new("RGBA", im.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(lay)
    pad = max(6, min(im.size) // 30)
    lines = wrap(d, a.text, fo, im.width - 2 * pad)
    lh = round(size * 1.35)
    h, w = lh * len(lines), max(d.textlength(x, font=fo) for x in lines)
    if h + 2 * pad > im.height or w > im.width:
        raise hk.UserError(f"字太多或太大，放不下：减字，或把 --size 调到 {max(6, size * 2 // 3)} 以下")
    col, stroke = color_of(a.color), color_of(a.stroke) if a.stroke != "无" else None
    y = {"上": pad, "下": im.height - pad - h}.get(a.at[0], (im.height - h) // 2)
    side = a.at[-1] if a.at[-1] in "左右" else "中"
    if a.bar:
        m = pad // 2
        x0 = {"左": pad, "右": im.width - pad - w}.get(side, (im.width - w) / 2)
        d.rounded_rectangle([max(0, x0 - m), max(0, y - m // 2), min(im.width, x0 + w + m), min(im.height, y + h + m // 2)], radius=m, fill=color_of(a.bar) + (200,))
    for i, x in enumerate(lines):
        tw = d.textlength(x, font=fo)
        px = {"左": pad, "右": im.width - pad - tw}.get(side, (im.width - tw) / 2)
        d.text((px, y + i * lh), x, font=fo, fill=col + (255,),
               stroke_width=max(1, size // 16) if stroke else 0, stroke_fill=(stroke or (0, 0, 0)) + (255,))
    out = Image.alpha_composite(base, lay)
    save(out if im.mode == "RGBA" else out.convert("RGB"), target(f, a, "文字"), icc)


def cmd_collage(a):
    from PIL import Image, ImageOps
    if not 2 <= len(a.files) <= 30:
        raise hk.UserError("拼图要 2 到 30 张")
    got = [load(x) for x in a.files]
    f, ims = got[0][0], [flat(g[1]) for g in got]
    gap, bg = max(0, min(a.gap, 200)), color_of(a.bg)
    if a.mode in ("竖", "横"):
        W = min(max(i.width if a.mode == "竖" else i.height for i in ims), a.edge)
        ims = [i.resize((W, max(1, round(i.height * W / i.width))), Image.LANCZOS) if a.mode == "竖"
               else i.resize((max(1, round(i.width * W / i.height)), W), Image.LANCZOS) for i in ims]
        total = sum(i.height if a.mode == "竖" else i.width for i in ims) + gap * (len(ims) + 1)
        if total > 60000:
            raise hk.UserError("拼出来太长，分两次拼，或把 --edge 调小")
        o = Image.new("RGB", (W + 2 * gap, total) if a.mode == "竖" else (total, W + 2 * gap), bg)
        p = gap
        for i in ims:
            o.paste(i, (gap, p) if a.mode == "竖" else (p, gap))
            p += (i.height if a.mode == "竖" else i.width) + gap
    else:
        n = len(ims)
        cols = a.cols or math.ceil(math.sqrt(n))
        if not 1 <= cols <= n:
            raise hk.UserError(f"--cols 要在 1 到 {n} 之间")
        rows, cell = math.ceil(n / cols), min(1000, a.edge)
        o = Image.new("RGB", (cols * cell + gap * (cols + 1), rows * cell + gap * (rows + 1)), bg)
        for k, i in enumerate(ims):
            i = ImageOps.fit(i, (cell, cell), Image.LANCZOS) if a.fill else ImageOps.pad(i, (cell, cell), Image.LANCZOS, color=bg)
            o.paste(i, (gap + (k % cols) * (cell + gap), gap + (k // cols) * (cell + gap)))
        if n % cols:
            print(f"最后一行空了 {cols - n % cols} 格，可以用 --cols 改列数")
    save(o, target(f, a, "拼图", ".jpg"))


def cmd_mask(a):
    from PIL import Image, ImageDraw
    f, im, icc = load(a.file)
    for s in a.box:
        b = box_of(s, im)
        if a.how == "涂黑":
            ImageDraw.Draw(im).rectangle([b[0], b[1], b[2] - 1, b[3] - 1], fill=(0, 0, 0) if im.mode == "RGB" else (0, 0, 0, 255))
        else:
            part = im.crop(b)
            n = max(8, min(part.size) // 5)
            small = part.resize((max(1, part.width // n), max(1, part.height // n)), Image.BOX)
            im.paste(small.resize(part.size, Image.NEAREST), b)
    if a.how != "涂黑":
        print("提醒：证件号、手机号、银行卡号请用 --how 涂黑，马赛克有可能被还原")
    save(im, target(f, a, "打码"), icc)


def cmd_cutout(a):
    """纯色背景：从四边往里找跟边上颜色接近的一片，当背景"""
    from PIL import Image, ImageChops, ImageDraw, ImageFilter
    f, im, icc = load(a.file)
    if a.bg and not re.search(r"\.(jpe?g|png|webp|bmp)$", a.bg, re.I):
        color_of(a.bg)
    if not a.bg and a.out and Path(a.out).suffix.lower() not in (".png", ".webp"):
        raise hk.UserError("要透明背景，--out 请用 .png")
    if not 1 <= a.tol <= 120:
        raise hk.UserError("--tol 要在 1 到 120 之间")
    rgb = flat(im)
    W, H = rgb.size
    # 取上边和左右两边的上三分之二：半身照的身体常常挨着下边
    edge = [rgb.getpixel((x, 0)) for x in range(0, W, max(1, W // 60))]
    edge += [rgb.getpixel((x, y)) for y in range(0, max(1, H * 2 // 3), max(1, H // 60)) for x in (0, W - 1)]
    key = tuple(sorted(c[i] for c in edge)[len(edge) // 2] for i in range(3))
    near = sum(max(abs(c[i] - key[i]) for i in range(3)) <= a.tol for c in edge) / len(edge)
    if near < 0.7:
        raise hk.UserError(f"背景不是纯色（边上只有 {near:.0%} 颜色一致），本机抠不干净。可以先用 ai --do 纯色背景（要 Key）再抠，或者调大 --tol 试试")
    diff = ImageChops.difference(rgb, Image.new("RGB", rgb.size, key))
    r, g, b = diff.split()
    like = ImageChops.lighter(ImageChops.lighter(r, g), b).point(lambda v: 255 if v <= a.tol else 0)
    pad = Image.new("L", (W + 2, H + 2), 255)
    pad.paste(like, (1, 1))
    ImageDraw.floodfill(pad, (0, 0), 128)
    bg = pad.crop((1, 1, W + 1, H + 1)).point(lambda v: 255 if v == 128 else 0)
    share = bg.histogram()[255] / (W * H)
    alpha = ImageChops.invert(bg).filter(ImageFilter.MinFilter(3)).filter(ImageFilter.GaussianBlur(0.8))
    if im.mode == "RGBA":
        alpha = ImageChops.darker(alpha, im.getchannel("A"))
    print(f"背景色 #{key[0]:02x}{key[1]:02x}{key[2]:02x}，去掉了 {share:.0%} 的画面")
    if share < 0.05 or share > 0.97:
        raise hk.UserError("去掉的太少或太多，说明没抠对：换 --tol 再试")
    print("提醒：头发丝、半透明的地方抠不细；主体颜色和背景接近的地方可能被抠掉，放大看一下")
    out = rgb.convert("RGBA")
    out.putalpha(alpha)
    if a.bg:
        if re.search(r"\.(jpe?g|png|webp|bmp)$", a.bg, re.I):
            _, b2, _ = load(a.bg)
            from PIL import ImageOps
            back = ImageOps.fit(flat(b2), out.size, Image.LANCZOS)
        else:
            back = Image.new("RGB", out.size, color_of(a.bg))
        back.paste(out, mask=out.getchannel("A"))
        save(back, target(f, a, "换底", ".jpg"), icc)
    else:
        save(out, target(f, a, "抠图", ".png"), icc)


def side_by_side(a_im, b_im):
    from PIL import Image
    h = 900
    xs = [flat(i).resize((max(1, round(i.width * h / i.height)), h), Image.LANCZOS) for i in (a_im, b_im)]
    o = Image.new("RGB", (xs[0].width + xs[1].width + 20, h), (255, 255, 255))
    o.paste(xs[0], (0, 0))
    o.paste(xs[1], (xs[0].width + 20, 0))
    return o


def cmd_compare(a):
    f, x, _ = load(a.file)
    _, y, _ = load(a.other)
    save(side_by_side(x, y), target(f, a, "对比", ".jpg"), quality=88)


# ---------------------------------------------------------------- 要 Key 的一步

def get_key():
    for env in ("HOPKIT_API_KEY", "ZHIYAN_API_KEY"):
        if os.environ.get(env, "").strip():
            return os.environ[env].strip()
    try:
        return (Path.home() / ".hopkit" / "api_key").read_text(encoding="utf-8").strip()
    except OSError:
        return ""


def price(model):
    try:
        req = urllib.request.Request(BASE_URL.removesuffix("/v1") + "/api/pricing", headers={"User-Agent": UA})
        with urllib.request.urlopen(req, timeout=8) as r:
            for m in json.load(r)["data"]:
                if m["model_name"] == model and m.get("quota_type") == 1 and 0 < float(m["model_price"]) < 20:
                    return float(m["model_price"]), "现查的价格"
    except Exception:  # noqa: BLE001
        pass
    return MODELS[model][0], "没查到现价，按平时的价格算"


def out_size(im, model):
    """尽量贴近原图比例；各模型收的尺寸不同"""
    r = im.width / im.height
    if "seedream" in model:
        opts = [(2048, 2048), (2304, 1728), (1728, 2304), (2560, 1440), (1440, 2560), (2496, 1664), (1664, 2496)]
    elif model == "nano-banana-pro":
        opts = [(1024, 1024), (1536, 1024), (1024, 1536), (1792, 1024), (1024, 1792)]
    else:
        opts = [(1024, 1024), (1536, 1024), (1024, 1536)]
    return min(opts, key=lambda s: abs(math.log(s[0] / s[1] / r)))


def ask(key, body):
    req = urllib.request.Request(BASE_URL + "/images/generations", data=json.dumps(body).encode(),
                                 headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json", "User-Agent": UA})
    try:
        with urllib.request.urlopen(req, timeout=300) as r:
            d = json.load(r)
    except urllib.error.HTTPError as e:
        t = e.read().decode("utf-8", "replace")[:300]
        why = {401: "Key 无效或已删除，请本人重新复制后用 set-key 保存", 403: "余额不够或这把 Key 没有权限，请本人到 https://hopkit.ai 看余额",
               429: "请求太密，等一分钟再试"}.get(e.code, f"接口返回 {e.code}：{t}")
        raise hk.UserError(why + "（这次没有出图）")
    except (urllib.error.URLError, TimeoutError, OSError, ValueError) as e:
        raise hk.UserError(f"连不上接口或等太久：{e}。有没有扣费请到控制台的「使用日志」看，不要马上重试")
    items = [x for x in d.get("data") or [] if isinstance(x, dict)]
    out = []
    for x in items[:4]:
        if x.get("b64_json"):
            out.append(base64.b64decode(x["b64_json"].split(";base64,", 1)[-1]))
        elif x.get("url"):
            try:
                with urllib.request.urlopen(urllib.request.Request(x["url"], headers={"User-Agent": UA}), timeout=120) as r:
                    out.append(r.read())
            except OSError:
                print(f"图出来了但没下载成功，请用浏览器打开保存：{x['url']}")
    if not out:
        raise hk.UserError(f"接口没有给图：{json.dumps(d, ensure_ascii=False)[:200]}")
    return out


def keep(data, f, im, a):
    from PIL import Image
    try:
        res = Image.open(io.BytesIO(data))
        res.load()
    except Exception:  # noqa: BLE001
        o = hk.new_path(f.with_name(f"{f.stem}-{a.do}.bin"))
        o.write_bytes(data)
        print(f"给回来的不是图片，原样存到 {o}")
        return
    ext = {"JPEG": ".jpg", "WEBP": ".webp"}.get(res.format, ".png")
    o = target(f, a, a.do, ext)
    if a.out and o.suffix.lower() != ext:
        save(res if res.mode in ("RGB", "RGBA") else res.convert("RGB"), o)
    else:
        o.write_bytes(data)
        print(f"写好了：{o}（{res.width}×{res.height}）")
    save(side_by_side(im, res if res.mode in ("RGB", "RGBA") else res.convert("RGB")), hk.new_path(f.with_name(o.stem + "-对比.jpg")), quality=88)


def cmd_ai(a):
    f, im, _ = load(a.file)
    want = (a.want or "").strip()
    if a.do in NEED_WANT and not want:
        raise hk.UserError(f"{a.do}要用 --want 说清楚改成什么样")
    if a.do == "纯色背景":
        want = "#%02x%02x%02x" % color_of(want or "绿")
    for pat, why in REFUSE:
        if pat.search(want):
            raise hk.UserError(why)
    if a.do in ("去杂物", "去路人", "变清晰") and re.search(r"水印|版权|署名|logo|台标|角标", want, re.I):
        raise hk.UserError(REFUSE[2][1])
    if a.model not in MODELS:
        raise hk.UserError("可选的模型：" + "、".join(MODELS))
    if not 1 <= a.n <= 4:
        raise hk.UserError("--n 一次 1 到 4 张")
    prompt = DO[a.do].format(want=want).strip() + ("" if a.do in ("换风格", "自己写") else KEEP)
    unit, src = price(a.model)
    w, h = out_size(im, a.model)
    print(f"要做：{a.do}，模型 {a.model}，{a.n} 张，出图 {w}×{h}")
    print(f"费用：{a.n} 张 × ¥{unit:g} = 约 ¥{a.n * unit:.2f}（{src}，实际以扣费为准）")
    print(f"会发给 Hopkit 接口的：这张图（{f.name}，长边压到 2048，不带拍摄地点等信息）和下面这段话")
    print(f"  {prompt}")
    if not a.yes:
        print("\n还没有发图，也没有扣费。把上面的费用和要发的内容告诉用户，同意后在原命令后面加 --yes 再运行。")
        if not get_key():
            print(f"还没有 Key：先到 {hk.SIGNUP} 免费注册 Hopkit（新用户送 ¥1 试用），再按 SKILL.md「首次使用」保存。")
        return 0
    key = get_key()
    if not key:
        raise hk.UserError(f"这一步要 Hopkit 的 Key：到 {hk.SIGNUP} 免费注册（新用户送 ¥1 试用），再按 SKILL.md「首次使用」保存")
    import zhiyan_cost
    from PIL import Image
    before = zhiyan_cost.account(BASE_URL, key)
    if before and before["balance"] < a.n * unit:
        raise hk.UserError(f"余额约 ¥{before['balance']:.2f}，不够这次的 ¥{a.n * unit:.2f}，请本人到 https://hopkit.ai 充值。没有扣费")
    small = flat(im)
    small.thumbnail((2048, 2048), Image.LANCZOS)
    buf = io.BytesIO()
    small.save(buf, "JPEG", quality=92)
    body = {"model": a.model, "prompt": prompt, "n": 1, "size": f"{w}x{h}", "response_format": "b64_json",
            "image": ["data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode("ascii")]}
    if "seedream" in a.model:
        body.update(watermark=False, sequential_image_generation="disabled")
    got = 0
    for i in range(a.n):
        t = time.time()
        print(f"第 {i + 1} 张，等 30 秒到 2 分钟……", flush=True)
        try:
            res = ask(key, body)
        except hk.UserError as e:
            print(f"✘ 第 {i + 1} 张没出来：{e}")
            break
        print(f"出来了，{time.time() - t:.0f} 秒")
        for data in res:  # 出一张存一张，后面的断了也不丢
            got += 1
            keep(data, f, im, a)
    if not got:
        return 2
    if got > a.n:
        print(f"模型多给了 {got - a.n} 张，按张扣费，都存下了")
    used = zhiyan_cost.spent(BASE_URL, key, before)
    print(f"实际花费约 ¥{used:.2f}" if used else "实际花费请到控制台的「使用日志」看（记账有延迟）")
    print("打开对比图看：脸变了没有、手和文字对不对、有没有多东西。不满意先改说法，别直接重跑。")
    if abs(math.log(w / h / (im.width / im.height))) > 0.03:
        print(f"出图比例和原图不一样（原图 {im.width}×{im.height}），边上会有变化，可以用 crop 裁回原比例")


def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    try:
        font_of(20)
        print("中文字体：有")
    except hk.UserError as e:
        print(f"中文字体：没有（{e}）")
    print("Key：" + ("有，ai 可以用" if get_key() else "没有。只有 ai 要 Key，别的都不用"))
    print("结论：可以用。")
    return 0


hk.cmd_doctor = doctor


def main(argv=None):
    p = argparse.ArgumentParser(prog="img.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)

    def add(name, help_, *files):
        c = s.add_parser(name, help=help_)
        for x in files or ("file",):
            c.add_argument(x)
        c.add_argument("--out")
        return c
    add("info", "尺寸、大小、带不带拍摄地点")
    add("grid", "画百分比格子，方便说位置")
    c = add("crop", "裁剪"); c.add_argument("--ratio"); c.add_argument("--box"); c.add_argument("--keep", default="中", choices=["中", "上", "下", "左", "右"])
    c = add("resize", "改尺寸"); [c.add_argument(x, type=int) for x in ("--width", "--height", "--edge")]
    c = add("compress", "压到多少 KB 以内"); c.add_argument("--kb", type=int, required=True)
    c = add("turn", "旋转、翻转"); c.add_argument("--angle", type=float, default=0); c.add_argument("--flip", choices=["左右", "上下"])
    add("clean", "去掉拍摄地点等信息")
    c = add("text", "加文字", "file", "text"); c.add_argument("--at", default="下", choices=["上", "中", "下", "上左", "上右", "中左", "中右", "下左", "下右"])
    c.add_argument("--size", type=int); c.add_argument("--color", default="白"); c.add_argument("--stroke", default="黑"); c.add_argument("--bar")
    c = s.add_parser("collage", help="拼图"); c.add_argument("files", nargs="+"); c.add_argument("--out"); c.add_argument("--mode", default="格", choices=["格", "竖", "横"])
    c.add_argument("--cols", type=int); c.add_argument("--gap", type=int, default=12); c.add_argument("--bg", default="白")
    c.add_argument("--edge", type=int, default=1600); c.add_argument("--fill", action="store_true")
    c = add("mask", "打码"); c.add_argument("--box", action="append", required=True); c.add_argument("--how", default="涂黑", choices=["涂黑", "马赛克"])
    c = add("cutout", "纯色背景抠图、换底"); c.add_argument("--bg"); c.add_argument("--tol", type=int, default=28)
    add("compare", "两张并排对比", "file", "other")
    c = add("ai", "要 Key：换背景、换衣服、去路人等"); c.add_argument("--do", required=True, choices=list(DO)); c.add_argument("--want")
    c.add_argument("--model", default="seedream-5.0"); c.add_argument("--n", type=int, default=1); c.add_argument("--yes", action="store_true")
    H = {k[4:]: v for k, v in globals().items() if k.startswith("cmd_")}
    return hk.run(p, H, argv)


if __name__ == "__main__":
    sys.exit(main())
