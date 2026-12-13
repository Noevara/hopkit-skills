"""证件照·形象照：本机找人脸，按规格裁剪（头部大小、头顶留白），换纯色底，排版打印（6 寸相纸），
压到报名网站要求的 KB，核对已有的证件照合不合规格。免费，照片不上传。"""
from __future__ import annotations

import argparse
import io
import re
import sys
from pathlib import Path

import hk_route as hk

# 名称: (宽mm, 高mm, 宽px, 高px, 头高占比范围, 头顶留白占比范围, 默认底色, 说明)
SPECS = {
    "一寸": (25, 35, 295, 413, (0.55, 0.70), (0.05, 0.12), "白", "简历、报名表、学生证常用"),
    "小一寸": (22, 32, 260, 378, (0.55, 0.70), (0.05, 0.12), "白", "驾驶证"),
    "大一寸": (33, 48, 390, 567, (0.58, 0.69), (0.06, 0.11), "白", "和护照尺寸一样"),
    "二寸": (35, 49, 413, 579, (0.52, 0.68), (0.05, 0.12), "白", "部分证书、报名"),
    "小二寸": (35, 45, 413, 531, (0.55, 0.70), (0.05, 0.12), "白", "部分签证、报名"),
    "身份证": (26, 32, 358, 441, (0.58, 0.70), (0.03, 0.10), "白", "多数地方要到派出所现场拍或拿照相馆的回执，自己做的多半不收"),
    "社保卡": (26, 32, 358, 441, (0.58, 0.70), (0.03, 0.10), "白", "各地要求不一，以当地社保要求为准"),
    "驾驶证": (22, 32, 260, 378, (0.55, 0.70), (0.05, 0.12), "白", "体检和办证点多数现场拍"),
    "护照": (33, 48, 390, 567, (0.58, 0.69), (0.06, 0.11), "白", "出入境窗口一般现场免费拍，网上预约有时要上传"),
    "港澳通行证": (33, 48, 390, 567, (0.58, 0.69), (0.06, 0.11), "白", "同护照"),
    "美国签证": (51, 51, 600, 600, (0.50, 0.69), (0.08, 0.15), "白", "DS-160 上传：600×600 到 1200×1200，不超过 240KB，不能戴眼镜"),
    "日本签证": (45, 45, 531, 531, (0.55, 0.70), (0.06, 0.14), "白", "以送签旅行社的要求为准"),
    "申根签证": (35, 45, 413, 531, (0.71, 0.80), (0.04, 0.09), "白", "头高 32～36 毫米，浅色底"),
    "英国签证": (35, 45, 413, 531, (0.64, 0.76), (0.04, 0.10), "白", "头高 29～34 毫米，浅灰或奶油色底也行"),
    "加拿大签证": (35, 45, 413, 531, (0.69, 0.80), (0.04, 0.10), "白", "头高 31～36 毫米"),
    "形象照": (90, 120, 1200, 1600, (0.30, 0.40), (0.08, 0.16), "渐变灰", "简历、领英、工牌用的半身照（3:4）"),
    "头像": (60, 60, 1080, 1080, (0.40, 0.52), (0.08, 0.16), "渐变蓝", "社交头像（1:1）"),
}
ALIAS = {"1寸": "一寸", "2寸": "二寸", "小1寸": "小一寸", "大1寸": "大一寸", "小2寸": "小二寸", "驾照": "驾驶证",
         "通行证": "港澳通行证", "美签": "美国签证", "日签": "日本签证", "申根": "申根签证", "英签": "英国签证",
         "简历": "一寸", "考试报名": "一寸", "职业照": "形象照", "半身照": "形象照"}
COLORS = {"白": (255, 255, 255), "蓝": (67, 142, 219), "红": (217, 0, 27), "灰": (200, 200, 200),
          "浅灰": (230, 230, 230), "浅蓝": (120, 170, 230), "渐变灰": ((236, 236, 236), (150, 155, 162)),
          "渐变蓝": ((200, 222, 245), (60, 110, 175))}
PAPER = {"6寸": (152, 102), "5寸": (127, 89), "7寸": (178, 127), "A4": (297, 210)}
DPI = 300


def spec_of(name):
    k = ALIAS.get(name, name)
    if k not in SPECS:
        raise hk.UserError(f"没有「{name}」这个规格。可选：{'、'.join(SPECS)}；别的尺寸用 --px 宽x高 和 --mm 宽x高")
    return k, SPECS[k]


def custom_spec(a):
    """--px / --mm 覆盖规格尺寸，头部比例沿用 --spec（默认一寸）"""
    name, sp = spec_of(a.spec or "一寸")
    sp = list(sp)
    if a.mm:
        w, h = pair(a.mm, "--mm")
        sp[0], sp[1] = w, h
        name = f"{w:g}x{h:g}毫米"
        if not a.px:
            sp[2], sp[3] = round(w / 25.4 * DPI), round(h / 25.4 * DPI)
    if a.px:
        sp[2], sp[3] = (int(v) for v in pair(a.px, "--px"))
        if not a.mm:
            sp[0], sp[1] = round(sp[2] / DPI * 25.4, 1), round(sp[3] / DPI * 25.4, 1)
        name = f"{sp[2]}x{sp[3]}"
    return name, tuple(sp)


def pair(s, flag):
    m = re.fullmatch(r"\s*(\d+(?:\.\d+)?)\s*[x×*,，]\s*(\d+(?:\.\d+)?)\s*", s or "")
    if not m:
        raise hk.UserError(f"{flag} 写成 宽x高，比如 295x413")
    w, h = float(m[1]), float(m[2])
    if not (10 <= w <= 6000 and 10 <= h <= 6000):
        raise hk.UserError(f"{flag} 的数不对：{s}")
    return w, h


def color_of(s):
    if s in COLORS:
        return COLORS[s]
    m = re.fullmatch(r"#?([0-9a-fA-F]{6})", s or "")
    if m:
        h = m[1]
        return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))
    raise hk.UserError(f"底色写 {'、'.join(COLORS)}、原（不换），或者 #438EDB 这样的颜色")


def load(p):
    from PIL import Image, ImageOps
    f = hk.need_file(p, ".jpg", ".jpeg", ".png", ".webp", ".bmp", ".heic", ".tif", ".tiff")
    if f.suffix.lower() == ".heic":
        raise hk.UserError("HEIC 照片先在手机或电脑上另存成 JPG 再用（iPhone：设置 → 相机 → 格式 → 兼容性最佳）")
    im = Image.open(f)
    im = ImageOps.exif_transpose(im)
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        bg = Image.new("RGB", im.size, (255, 255, 255))
        bg.paste(im, mask=im.split()[3])
        im = bg
    return f, im.convert("RGB")


def faces(im):
    import cv2
    import numpy as np
    s = min(1.0, 1000 / max(im.size))
    small = im.resize((max(1, round(im.width * s)), max(1, round(im.height * s)))) if s < 1 else im
    g = cv2.equalizeHist(cv2.cvtColor(np.asarray(small), cv2.COLOR_RGB2GRAY))
    mn = max(30, int(min(small.size) * 0.08))
    found = []
    for xml, n in (("haarcascade_frontalface_default.xml", 5), ("haarcascade_frontalface_alt2.xml", 4)):
        c = cv2.CascadeClassifier(cv2.data.haarcascades + xml)
        r = c.detectMultiScale(g, 1.08, n, minSize=(mn, mn))
        if len(r):
            found = [tuple(int(v / s) for v in b) for b in r]
            break
    found.sort(key=lambda b: -b[2] * b[3])
    big = [b for b in found if b[2] >= found[0][2] * 0.45] if found else []
    return big


def box_of(s, im):
    v = [float(x) for x in re.split(r"[,，\s]+", s.strip()) if x]
    if len(v) != 4:
        raise hk.UserError("--box 写脸的位置 x,y,宽,高（像素，从眉毛到下巴），比如 180,70,95,95")
    if all(x <= 100 for x in v) and s.count("%"):
        v = [v[0] * im.width / 100, v[1] * im.height / 100, v[2] * im.width / 100, v[3] * im.height / 100]
    x, y, w, h = (int(round(t)) for t in v)
    if w < 10 or h < 10 or x < 0 or y < 0 or x + w > im.width or y + h > im.height:
        raise hk.UserError(f"--box 超出照片范围（照片 {im.width}×{im.height}）")
    return x, y, w, h


def person_mask(im, face):
    """grabCut 分出人和背景，返回 0～255 的灰度图（人 255）"""
    import cv2
    import numpy as np
    s = min(1.0, 700 / max(im.size))
    w, h = max(1, round(im.width * s)), max(1, round(im.height * s))
    a = np.asarray(im.resize((w, h)))[:, :, ::-1].copy()
    fx, fy, fw, fh = (v * s for v in face)
    m = np.full((h, w), cv2.GC_BGD, np.uint8)
    crown = fy - 0.6 * fh
    x0, x1 = int(max(1, fx - 1.7 * fw)), int(min(w - 1, fx + fw + 1.7 * fw))
    y0 = int(max(1, crown - 0.15 * fh))
    m[y0:h, x0:x1] = cv2.GC_PR_BGD
    hx0, hx1 = int(max(0, fx - 0.35 * fw)), int(min(w, fx + 1.35 * fw))
    m[y0:int(fy + 1.3 * fh), hx0:hx1] = cv2.GC_PR_FGD
    m[int(fy + fh):h, int(max(0, fx - 1.1 * fw)):int(min(w, fx + 2.1 * fw))] = cv2.GC_PR_FGD
    m[int(fy + 0.1 * fh):int(fy + 0.95 * fh), int(fx + 0.15 * fw):int(fx + 0.85 * fw)] = cv2.GC_FGD
    m[int(fy + 1.3 * fh):h, int(fx + 0.2 * fw):int(fx + 0.8 * fw)] = cv2.GC_FGD
    m[0, :] = m[:, 0] = m[:, -1] = cv2.GC_BGD
    m[0:y0, :] = cv2.GC_BGD
    bg, fg = np.zeros((1, 65), np.float64), np.zeros((1, 65), np.float64)
    cv2.grabCut(a, m, None, bg, fg, 6, cv2.GC_INIT_WITH_MASK)
    out = np.where((m == cv2.GC_FGD) | (m == cv2.GC_PR_FGD), 255, 0).astype(np.uint8)
    n, lab, st, _ = cv2.connectedComponentsWithStats(out, 8)
    if n > 1:
        cx, cy = int(fx + fw / 2), int(min(h - 1, fy + fh / 2))
        keep = lab[cy, cx] if lab[cy, cx] else 1 + int(np.argmax(st[1:, cv2.CC_STAT_AREA]))
        out = np.where(lab == keep, 255, 0).astype(np.uint8)
    inv = 255 - out
    n, lab, st, _ = cv2.connectedComponentsWithStats(inv, 4)
    for i in range(1, n):
        x, y, ww, hh, area = st[i]
        if x > 0 and y > 0 and x + ww < w and area < 0.02 * w * h:
            out[lab == i] = 255
    out = cv2.morphologyEx(out, cv2.MORPH_OPEN, np.ones((3, 3), np.uint8))
    from PIL import Image, ImageFilter
    big = Image.fromarray(out).resize(im.size, Image.BILINEAR)
    r = max(1.0, max(im.size) / 900)
    return big.filter(ImageFilter.GaussianBlur(r))


def solid_bg(im, tol=24):
    """背景本来就是纯色时，返回 (颜色, 边上一致的比例)"""
    px = im.load()
    w, h = im.size
    edge = [px[x, 0] for x in range(0, w, max(1, w // 80))]
    edge += [px[0, y] for y in range(0, h * 2 // 3, max(1, h // 60))]
    edge += [px[w - 1, y] for y in range(0, h * 2 // 3, max(1, h // 60))]
    key = tuple(sorted(c[i] for c in edge)[len(edge) // 2] for i in range(3))
    near = sum(max(abs(c[i] - key[i]) for i in range(3)) <= tol for c in edge) / len(edge)
    return key, near


def crown_of(mask, face):
    """按人像轮廓找头顶；找不到就按脸框估"""
    fx, fy, fw, fh = face
    guess = fy - 0.47 * fh
    xs = range(int(fx + 0.2 * fw), int(fx + 0.8 * fw), max(1, fw // 20))
    top = []
    px = mask.load()
    for x in xs:
        for y in range(max(0, int(fy - 1.0 * fh)), int(fy)):
            if px[x, y] > 128:
                top.append(y)
                break
    if top:
        top.sort()
        y = top[len(top) // 4]
        if fy - 0.85 * fh <= y <= fy - 0.25 * fh:
            return y, True
    return guess, False


def background(size, bg):
    from PIL import Image
    if isinstance(bg[0], tuple):
        a, b = bg
        w, h = size
        import numpy as np
        yy, xx = np.mgrid[0:h, 0:w]
        t = np.minimum(1.0, np.hypot(xx - w / 2, yy - h * 0.35) / ((w * w + h * h) ** 0.5 * 0.62))[..., None]
        arr = np.array(a, float) + (np.array(b, float) - np.array(a, float)) * t
        return Image.fromarray(arr.round().astype(np.uint8))
    return Image.new("RGB", size, bg)


def save_jpg(im, f, kb=None, min_kb=None):
    from PIL import Image  # noqa: F401
    q = 95
    while True:
        b = io.BytesIO()
        im.save(b, "JPEG", quality=q, dpi=(DPI, DPI), subsampling=0 if q >= 90 else 2, optimize=True)
        if not kb or b.tell() <= kb * 1024 or q <= 30:
            break
        q -= 5 if q > 60 else 3
    if kb and b.tell() > kb * 1024:
        raise hk.UserError(f"压到最低画质也有 {b.tell() / 1024:.0f}KB，超过 {kb}KB：规格的像素太大，或者要求写错了")
    if min_kb and b.tell() < min_kb * 1024:
        q = 100
        b = io.BytesIO()
        im.save(b, "JPEG", quality=q, dpi=(DPI, DPI), subsampling=0)
    Path(f).write_bytes(b.getvalue())
    return b.tell() / 1024, q


def out_dir(a, src):
    d = Path(a.out).expanduser() if a.out else src.parent
    d.mkdir(parents=True, exist_ok=True)
    return d


def cmd_specs(a):
    print(f"{'规格':<6}  {'毫米':>7}  {'像素(300dpi)':>11}  头高占比   默认底色  说明")
    for k, (mw, mh, pw, ph, hr, tr, bg, note) in SPECS.items():
        print(f"{k + '　' * (5 - len(k))}  {mw:>3}×{mh:<3}  {pw:>5}×{ph:<5}  {hr[0]:.0%}～{hr[1]:.0%}   {bg:<4}  {note}")
    print(f"\n别名：{'、'.join(f'{k}={v}' for k, v in ALIAS.items())}")
    print(f"底色：{'、'.join(COLORS)}，或 #RRGGBB；原 = 不换底")
    print("报名网站要求的像素、KB 和这里不一样时，以网站为准：make 加 --px 宽x高 --kb 上限")
    return 0


def cmd_make(a):
    from PIL import Image
    src, im = load(a.file)
    name, sp = custom_spec(a)
    mw, mh, W, H, hr, tr, dbg, note = sp
    bg_name = a.bg or dbg
    if a.box:
        face = box_of(a.box, im)
        fs = [face]
    else:
        fs = faces(im)
        if not fs:
            raise hk.UserError("没找到正脸。照片是横着、倒着的先转正；或者换一张正对镜头、光线均匀、不戴帽子墨镜的照片；或者用 --box x,y,宽,高 手动告诉脸的位置（从眉毛到下巴）")
        face = fs[0]
    fx, fy, fw, fh = face
    warn = []
    if len(fs) > 1:
        warn.append(f"照片里有 {len(fs)} 张脸，用了最大的那张；证件照要单人")
    keep_bg = bg_name == "原"
    mask = None
    if not keep_bg:
        bg = color_of(bg_name)
        mask = person_mask(im, face)
    crown, by_mask = crown_of(mask, face) if mask is not None else (fy - 0.47 * fh, False)
    chin = fy + 1.0 * fh
    head = chin - crown
    target = sum(hr) / 2 if a.head is None else a.head
    if not 0.2 <= target <= 0.9:
        raise hk.UserError("--head 是头高占照片高度的比例，写 0.2～0.9")
    scale = target * H / head
    top = sum(tr) / 2 * H / scale
    cw, ch = W / scale, H / scale
    cx = fx + fw / 2
    x0, y0 = cx - cw / 2, crown - top
    if scale > 1.6:
        warn.append(f"原图的脸太小，放大了 {scale:.1f} 倍，可能发糊；换一张近一点、像素高的")
    if y0 + ch > im.height + 2:
        warn.append("照片下边不够，肩膀露得少：拍的时候要拍到胸口")
    if x0 < -2 or x0 + cw > im.width + 2:
        warn.append("照片左右不够宽，两边用底色补了" if not keep_bg else "照片左右不够宽，两边补了白边：换一张宽一点的，或者换底色")
    ix, iy = int(x0 // 1), int(y0 // 1)
    box = (x0 - ix, y0 - iy, x0 - ix + cw, y0 - iy + ch)
    size = (int(cw + 2), int(ch + 2))
    person = Image.new("RGB", size, (255, 255, 255))
    person.paste(im, (-ix, -iy))
    person = person.resize((W, H), Image.LANCZOS, box=box)
    if keep_bg:
        crop = person
    else:
        m2 = Image.new("L", size, 0)
        m2.paste(mask, (-ix, -iy))
        m2 = m2.resize((W, H), Image.LANCZOS, box=box)
        crop = Image.composite(person, background((W, H), bg), m2)
    lum = brightness(im, face)
    if lum < 85:
        warn.append("脸偏暗，正式用途建议在光线均匀的地方重拍")
    elif lum > 215:
        warn.append("脸偏亮（过曝），正式用途建议重拍")
    if mask is not None:
        ok = mask_ok(mask, face)
        if ok:
            warn.append(ok)
    d = out_dir(a, src)
    tag = f"{name}_{bg_name}".replace("#", "")
    f = hk.new_path(d / f"{src.stem}_{tag}.jpg")
    kb, q = save_jpg(crop, f, a.kb, a.min_kb)
    print(f"✔ {f}")
    print(f"  {name}：{W}×{H} 像素，{mw}×{mh} 毫米（{DPI}dpi），{kb:.0f}KB" + (f"（画质 {q}）" if a.kb else ""))
    print(f"  底色：{bg_name}；头高约占 {target:.0%}（规格 {hr[0]:.0%}～{hr[1]:.0%}），头顶按{'轮廓' if by_mask else '脸框估算'}定位")
    print(f"  说明：{note}")
    for w in warn:
        print(f"  ⚠ {w}")
    if not keep_bg:
        print("  换底是本机自动分割的：看一眼头发边、肩膀边有没有残留原背景或者缺一块；不满意可以换 --bg 原，或者在纯色墙前重拍")
    if a.sheet:
        g = make_sheet(crop, (mw, mh), a.sheet, d, f.stem)
        print(f"✔ 排版：{g}")
    return 0


def brightness(im, face):
    fx, fy, fw, fh = face
    c = im.crop((fx + fw // 4, fy + fh // 4, fx + 3 * fw // 4, fy + 3 * fh // 4)).convert("L")
    h = c.histogram()
    n = sum(h)
    return sum(i * v for i, v in enumerate(h)) / max(1, n)


def mask_ok(mask, face):
    fx, fy, fw, fh = face
    c = mask.crop((fx + fw // 4, fy + fh // 4, fx + 3 * fw // 4, fy + 3 * fh // 4))
    h = c.histogram()
    if sum(h[128:]) < 0.9 * sum(h):
        return "自动分割没分好（脸上有被当成背景的地方），换底效果可能不对：换背景简单的照片再试"
    w = mask.width
    row = mask.crop((0, min(mask.height - 1, fy + 2 * fh), w, min(mask.height, fy + 2 * fh + 1)))
    s = sum(row.histogram()[129:]) / w
    if s > 0.97:
        return "肩膀那一行几乎全是人，可能把背景也当成人了：看一眼两边"
    return ""


def make_sheet(photo, mm, paper, d, stem):
    from PIL import Image, ImageDraw
    if paper not in PAPER:
        raise hk.UserError(f"相纸写 {'、'.join(PAPER)}")
    pw, ph = PAPER[paper]
    gap, margin = 2.5, 3.0
    best = None
    for W, H in ((pw, ph), (ph, pw)):
        cols = int((W - 2 * margin + gap) // (mm[0] + gap))
        rows = int((H - 2 * margin + gap) // (mm[1] + gap))
        if cols * rows and (not best or cols * rows > best[0]):
            best = (cols * rows, W, H, cols, rows)
    if not best:
        raise hk.UserError(f"{paper} 相纸放不下这个尺寸")
    n, W, H, cols, rows = best
    k = DPI / 25.4
    sheet = Image.new("RGB", (round(W * k), round(H * k)), (255, 255, 255))
    one = photo.resize((round(mm[0] * k), round(mm[1] * k)), Image.LANCZOS)
    dr = ImageDraw.Draw(sheet)
    bw, bh = cols * mm[0] + (cols - 1) * gap, rows * mm[1] + (rows - 1) * gap
    ox, oy = (W - bw) / 2, (H - bh) / 2
    for r in range(rows):
        for c in range(cols):
            x, y = round((ox + c * (mm[0] + gap)) * k), round((oy + r * (mm[1] + gap)) * k)
            sheet.paste(one, (x, y))
            dr.rectangle([x - 1, y - 1, x + one.width, y + one.height], outline=(200, 200, 200))
    f = hk.new_path(d / f"{stem}_{paper}排版{n}张.jpg")
    sheet.save(f, "JPEG", quality=95, dpi=(DPI, DPI))
    return f"{f}（{paper} {W}×{H} 毫米，{n} 张；冲印时选「原尺寸 / 不裁剪」）"


def cmd_sheet(a):
    src, im = load(a.file)
    name, sp = custom_spec(a)
    if a.spec is None and not (a.px or a.mm):
        name, sp = guess_spec(im)
        print(f"按照片比例当成 {name}（不对就加 --spec）")
    print("✔ " + make_sheet(im, sp[:2], a.paper, out_dir(a, src), src.stem))
    return 0


def guess_spec(im):
    r = im.width / im.height
    best = min(SPECS.items(), key=lambda kv: abs(kv[1][2] / kv[1][3] - r) + (0 if kv[0] in ("一寸", "二寸", "护照", "身份证") else 0.01))
    return best


def cmd_compress(a):
    from PIL import Image
    src, im = load(a.file)
    if a.px:
        W, H = (int(v) for v in pair(a.px, "--px"))
        r0, r1 = im.width / im.height, W / H
        if abs(r0 - r1) / r1 > 0.02:
            if r0 > r1:
                nw = im.height * r1
                im = im.crop((round((im.width - nw) / 2), 0, round((im.width + nw) / 2), im.height))
            else:
                nh = im.width / r1
                im = im.crop((0, 0, im.width, round(nh)))
            print(f"比例不一样，{'左右居中' if r0 > r1 else '从上往下'}裁成 {W}:{H}")
        im = im.resize((W, H), Image.LANCZOS)
    f = hk.new_path(out_dir(a, src) / f"{src.stem}_{im.width}x{im.height}.jpg")
    kb, q = save_jpg(im, f, a.kb, a.min_kb)
    print(f"✔ {f}")
    print(f"  {im.width}×{im.height} 像素，{kb:.0f}KB，画质 {q}")
    if a.min_kb and kb < a.min_kb:
        print(f"  ⚠ 最高画质也只有 {kb:.0f}KB，不到 {a.min_kb}KB：网站要求的下限比这个大时，用像素大一点的规格")
    return 0


def cmd_check(a):
    src, im = load(a.file)
    name, sp = custom_spec(a) if (a.spec or a.px or a.mm) else guess_spec(im)
    mw, mh, W, H, hr, tr, dbg, note = sp
    kb = src.stat().st_size / 1024
    bad, ok = [], []
    (ok if (im.width, im.height) == (W, H) else bad).append(f"像素 {im.width}×{im.height}（{name} 要 {W}×{H}）")
    if abs(im.width / im.height - W / H) / (W / H) > 0.02:
        bad.append(f"宽高比 {im.width / im.height:.3f}，{name} 是 {W / H:.3f}")
    if a.kb:
        (ok if kb <= a.kb else bad).append(f"文件 {kb:.0f}KB（上限 {a.kb}KB）")
    if a.min_kb:
        (ok if kb >= a.min_kb else bad).append(f"文件 {kb:.0f}KB（下限 {a.min_kb}KB）")
    fs = faces(im)
    if not fs:
        bad.append("没找到正脸：侧脸、低头、戴墨镜帽子、脸太小都会这样")
    else:
        if len(fs) > 1:
            bad.append(f"有 {len(fs)} 张脸")
        face = fs[0]
        key, near = solid_bg(im)
        if near >= 0.8:
            ok.append(f"背景是纯色（{nearest(key)}，RGB {key}）")
            crown = crown_by_color(im, face, key)
        else:
            bad.append(f"背景不是纯色（边上只有 {near:.0%} 颜色一致）")
            crown = face[1] - 0.47 * face[3]
        fx, fy, fw, fh = face
        head = (fy + fh - crown) / im.height
        topm = crown / im.height
        (ok if hr[0] - 0.02 <= head <= hr[1] + 0.02 else bad).append(f"头高约占 {head:.0%}（{name} 要 {hr[0]:.0%}～{hr[1]:.0%}）")
        (ok if tr[0] - 0.02 <= topm <= tr[1] + 0.03 else bad).append(f"头顶留白约 {topm:.0%}（{name} 要 {tr[0]:.0%}～{tr[1]:.0%}）")
        off = (fx + fw / 2) / im.width - 0.5
        (ok if abs(off) <= 0.05 else bad).append(f"脸偏{'右' if off > 0 else '左'} {abs(off):.0%}" if abs(off) > 0.01 else "脸在正中")
        lum = brightness(im, face)
        (ok if 85 <= lum <= 215 else bad).append(f"脸的亮度 {lum:.0f}（85～215 比较合适）")
    print(f"{src.name}：按 {name} 核对（{note}）")
    for t in ok:
        print(f"  ✔ {t}")
    for t in bad:
        print(f"  ✘ {t}")
    print("结论：" + ("基本合规格" if not bad else f"有 {len(bad)} 处不合，可以用 make 重新做"))
    print("自动核对只看尺寸、头部位置、背景、亮度；表情、眼镜反光、头发遮眉、衣服颜色和底色撞色要自己看")
    return 0


def crown_by_color(im, face, key, tol=40):
    fx, fy, fw, fh = face
    px = im.load()
    top = []
    for x in range(int(fx + 0.2 * fw), int(fx + 0.8 * fw), max(1, fw // 20)):
        for y in range(0, int(fy)):
            c = px[x, y]
            if max(abs(c[i] - key[i]) for i in range(3)) > tol:
                top.append(y)
                break
    if not top:
        return fy - 0.47 * fh
    top.sort()
    return top[len(top) // 4]


def nearest(c):
    flat = {k: v for k, v in COLORS.items() if not isinstance(v[0], tuple)}
    return min(flat, key=lambda k: sum((flat[k][i] - c[i]) ** 2 for i in range(3)))


def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    import cv2
    import numpy  # noqa: F401
    from PIL import Image  # noqa: F401
    ok = hasattr(cv2, "CascadeClassifier")
    print(f"图像组件：OpenCV {cv2.__version__}{'，找人脸可以用' if ok else '，没有找人脸的模块'}；Pillow 有")
    print("这个技能不联网、不用 Key，照片不上传。")
    print("结论：" + ("可以用。" if ok else "找人脸不能用，make 要加 --box"))
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="photo.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("specs", help="列出规格")

    def sizes(c):
        c.add_argument("--spec", help="一寸、二寸、护照、美国签证…（specs 看全部）")
        c.add_argument("--px", help="自定义像素 宽x高")
        c.add_argument("--mm", help="自定义毫米 宽x高")
        c.add_argument("--out", help="输出文件夹，默认和原图同一个")
    c = s.add_parser("make", help="做证件照：找脸、按规格裁、换底")
    c.add_argument("file")
    sizes(c)
    c.add_argument("--bg", help="白 / 蓝 / 红 / 灰 / 渐变灰 / #RRGGBB / 原（不换）")
    c.add_argument("--head", type=float, help="头高占照片高度的比例，不写按规格中间值")
    c.add_argument("--box", help="手动指定脸 x,y,宽,高（从眉毛到下巴）")
    c.add_argument("--kb", type=int, help="文件不超过多少 KB")
    c.add_argument("--min-kb", type=int, help="文件不小于多少 KB")
    c.add_argument("--sheet", help="同时出排版：6寸 / 5寸 / 7寸 / A4")
    c = s.add_parser("sheet", help="已做好的证件照排版到相纸上")
    c.add_argument("file")
    sizes(c)
    c.add_argument("--paper", default="6寸")
    c = s.add_parser("compress", help="改像素、压到多少 KB（报名网站）")
    c.add_argument("file")
    c.add_argument("--px")
    c.add_argument("--kb", type=int)
    c.add_argument("--min-kb", type=int)
    c.add_argument("--out")
    c = s.add_parser("check", help="核对一张证件照合不合规格")
    c.add_argument("file")
    sizes(c)
    c.add_argument("--kb", type=int)
    c.add_argument("--min-kb", type=int)
    H = {"specs": cmd_specs, "make": cmd_make, "sheet": cmd_sheet, "compress": cmd_compress, "check": cmd_check}
    return hk.run(p, H, argv)


if __name__ == "__main__":
    sys.exit(main())
