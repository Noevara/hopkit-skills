"""老照片修复（本机）：裁白边、褪色和偏色校正、去斑点划痕、降噪、提亮暗部、锐化。只用 OpenCV，不用模型。"""
from __future__ import annotations

from pathlib import Path

import cv2
import numpy as np

import hk_route as hk

LEVEL = {"关": 0, "轻": 1, "中": 2, "强": 3}
TONES = ("自动", "黑白", "暖棕", "保持")


def load(path: Path) -> np.ndarray:
    """读成 RGB uint8；按 EXIF 转正；heic 也认。"""
    from PIL import Image, ImageOps
    try:
        import pillow_heif
        pillow_heif.register_heif_opener()
    except Exception:  # noqa: BLE001
        pass
    try:
        im = Image.open(path)
        im = ImageOps.exif_transpose(im).convert("RGB")
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"打不开这张图（{type(e).__name__}）：换成 jpg / png 再试") from None
    a = np.asarray(im)
    if min(a.shape[:2]) < 160:
        raise hk.UserError(f"照片太小（{a.shape[1]}×{a.shape[0]}），扫描或翻拍时清楚一点，至少 600 像素宽")
    return a


def save(rgb: np.ndarray, path: Path, quality: int = 93) -> Path:
    from PIL import Image
    path.parent.mkdir(parents=True, exist_ok=True)
    Image.fromarray(rgb).save(path, quality=quality)
    return path


def crop_border(rgb: np.ndarray) -> tuple[np.ndarray, tuple[int, int, int, int] | None]:
    """扫描、翻拍带进来的白边、黑边、相纸边：从四边往里找，颜色和边框不一样的地方算照片。"""
    g = cv2.cvtColor(rgb, cv2.COLOR_RGB2GRAY).astype(np.int16)
    h, w = g.shape
    ring = np.concatenate([g[:3].ravel(), g[-3:].ravel(), g[:, :3].ravel(), g[:, -3:].ravel()])
    if ring.std() > 18:          # 边上本来就是画面
        return rgb, None
    diff = np.abs(g - int(np.median(ring))) > 22
    rows = np.nonzero(diff.mean(1) > 0.35)[0]
    cols = np.nonzero(diff.mean(0) > 0.35)[0]
    if not len(rows) or not len(cols):
        return rgb, None
    y0, y1, x0, x1 = rows[0], rows[-1] + 1, cols[0], cols[-1] + 1
    m = max(2, round(min(h, w) * 0.006))       # 再往里收一点，去掉边缘的毛边
    y0, y1, x0, x1 = y0 + m, y1 - m, x0 + m, x1 - m
    if (y1 - y0) * (x1 - x0) < 0.5 * h * w or (y0 + h - y1 + x0 + w - x1) < 0.02 * (h + w):
        return rgb, None
    return rgb[y0:y1, x0:x1].copy(), (int(x0), int(y0), int(x1 - x0), int(y1 - y0))


def is_mono(rgb: np.ndarray) -> bool:
    """黑白照片（包括泛黄、泛棕的黑白照）：颜色只有一个色调，a、b 通道几乎不变。"""
    small = cv2.resize(rgb, (256, round(256 * rgb.shape[0] / rgb.shape[1])), interpolation=cv2.INTER_AREA)
    lab = cv2.cvtColor(small, cv2.COLOR_RGB2LAB).astype(np.float32)
    return float(lab[..., 1].std() + lab[..., 2].std()) < 7.5


def stretch(ch: np.ndarray, lo_p=0.4, hi_p=99.6, keep=0.0) -> np.ndarray:
    lo, hi = np.percentile(ch, [lo_p, hi_p])
    if hi - lo < 10:
        return ch
    out = (ch.astype(np.float32) - lo) / (hi - lo) * 255
    out = out * (1 - keep) + ch.astype(np.float32) * keep
    return np.clip(out, 0, 255).astype(np.uint8)


def fix_color(rgb: np.ndarray, mono: bool, tone: str) -> np.ndarray:
    if mono:
        g = stretch(cv2.cvtColor(rgb, cv2.COLOR_RGB2GRAY))
        if tone == "保持":
            # 保留原来的色调，只把明暗拉开
            lab = cv2.cvtColor(rgb, cv2.COLOR_RGB2LAB)
            lab[..., 0] = stretch(lab[..., 0])
            return cv2.cvtColor(lab, cv2.COLOR_LAB2RGB)
        out = np.dstack([g, g, g])
        if tone == "暖棕":
            f = g.astype(np.float32) / 255
            out = np.dstack([f * 255, f * 232 + 6, f * 196 + 14]).clip(0, 255).astype(np.uint8)
        return out
    if tone == "保持":
        lab = cv2.cvtColor(rgb, cv2.COLOR_RGB2LAB)
        lab[..., 0] = stretch(lab[..., 0])
        return cv2.cvtColor(lab, cv2.COLOR_LAB2RGB)
    # 彩色：每个通道各自拉开（褪色、泛黄泛红一起校正），再往灰世界靠一点
    out = np.dstack([stretch(rgb[..., i], 0.6, 99.4, keep=0.25) for i in range(3)]).astype(np.float32)
    mean = out.reshape(-1, 3).mean(0)
    out *= np.clip(1 + 0.35 * (mean.mean() / np.maximum(mean, 1) - 1), 0.9, 1.1)
    return np.clip(out, 0, 255).astype(np.uint8)


def spot_mask(rgb: np.ndarray, level: int) -> np.ndarray:
    """斑点（灰尘、霉点）和细划痕：和周围差得多、又小又细的点和线。大块的、眼睛里的高光不动。"""
    g = cv2.cvtColor(rgb, cv2.COLOR_RGB2GRAY)
    h, w = g.shape
    scale = min(h, w) / 1000
    k = max(5, round(9 * scale) | 1)          # 中值窗口要比斑点、划痕宽，斑点中间才会被找出来
    med = cv2.medianBlur(g, k)
    diff = cv2.absdiff(g, med)
    thr = {1: 40, 2: 30, 3: 22}[level]
    # 羽毛、头发、草地这类本来就很碎的地方，门槛跟着抬高，免得把细节当斑点抹掉
    busy = cv2.blur(diff.astype(np.float32), (max(15, round(31 * scale) | 1),) * 2)
    ratio = {1: 7, 2: 6, 3: 5}[level]
    m = ((diff > thr) & (diff > busy * ratio)).astype(np.uint8)
    m = cv2.morphologyEx(m, cv2.MORPH_CLOSE, cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (5, 5)))
    n, lab, st, _ = cv2.connectedComponentsWithStats(m, 8)
    keep = np.zeros(n, bool)
    dust_max = max(8, round({1: 30, 2: 60, 3: 100}[level] * scale * scale))
    line_min = max(12, round(30 * scale))
    for i in range(1, n):
        x, y, bw, bh, area = st[i]
        long = max(bw, bh)
        if area <= dust_max:
            keep[i] = True
        elif long >= line_min and area / long <= 4.5 * max(1, scale):   # 细长：划痕、折痕
            keep[i] = True
    mask = keep[lab].astype(np.uint8)
    # 划痕常常一段深一段浅：从找到的点和线往外，把相连的淡的部分也带上（只带细的、小的）
    weak = ((diff > thr * 0.5) & (diff > busy * ratio * 0.6)).astype(np.uint8)
    weak = cv2.morphologyEx(weak | mask, cv2.MORPH_CLOSE, cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (5, 5)))
    n2, lab2, st2, _ = cv2.connectedComponentsWithStats(weak, 8)
    seed = np.zeros(n2, bool)
    seed[np.unique(lab2[mask > 0])] = True
    for i in np.nonzero(seed)[0]:
        if i == 0:
            seed[i] = False
            continue
        x, y, bw, bh, area = st2[i]
        long = max(bw, bh)
        if area > dust_max * 2 and area / long > 6 * max(1, scale):
            seed[i] = False
    mask = (mask | seed[lab2].astype(np.uint8)) * 255
    return cv2.dilate(mask, cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3)), iterations=2 + (level >= 3))


def fix(rgb: np.ndarray, *, crop=True, spots="中", denoise="中", tone="自动", sharpen=True, upscale=True, log=print):
    steps = []
    if crop:
        rgb, box = crop_border(rgb)
        if box:
            steps.append(f"裁掉了照片四周的边框（留下 {box[2]}×{box[3]}）")
    if upscale and max(rgb.shape[:2]) < 1200:
        s = 1200 / max(rgb.shape[:2])
        rgb = cv2.resize(rgb, None, fx=s, fy=s, interpolation=cv2.INTER_CUBIC)
        steps.append(f"照片比较小，放大到 {rgb.shape[1]}×{rgb.shape[0]}（只是放大，细节不会凭空变多）")
    mono = is_mono(rgb)
    lv = LEVEL[spots]
    if lv:
        mask = spot_mask(rgb, lv)
        cnt = cv2.connectedComponents((mask > 0).astype(np.uint8))[0] - 1
        if cnt:
            r = max(3, round(min(rgb.shape[:2]) / 400))
            rgb = cv2.inpaint(rgb, mask, r, cv2.INPAINT_TELEA)
            steps.append(f"补掉了约 {cnt} 处斑点、划痕")
    dn = LEVEL[denoise]
    if dn:
        hh = {1: 3, 2: 5, 3: 8}[dn]
        if mono:
            g = cv2.fastNlMeansDenoising(cv2.cvtColor(rgb, cv2.COLOR_RGB2GRAY), None, hh, 7, 21)
            lab = cv2.cvtColor(rgb, cv2.COLOR_RGB2LAB)
            lab[..., 0] = cv2.cvtColor(cv2.cvtColor(g, cv2.COLOR_GRAY2RGB), cv2.COLOR_RGB2LAB)[..., 0]
            rgb = cv2.cvtColor(lab, cv2.COLOR_LAB2RGB)
        else:
            rgb = cv2.fastNlMeansDenoisingColored(rgb, None, hh, hh, 7, 21)
        steps.append("去掉了颗粒和噪点")
    t = tone if tone != "自动" else ("黑白" if mono else "彩色")
    rgb = fix_color(rgb, mono, t if t != "彩色" else "自动")
    steps.append({"黑白": "认出是黑白照片：去掉泛黄、拉开明暗", "暖棕": "调成暖棕色", "保持": "保留原来的色调，只拉开明暗"}.get(
        t, "校正了褪色和偏色"))
    lab = cv2.cvtColor(rgb, cv2.COLOR_RGB2LAB)
    lab[..., 0] = cv2.createCLAHE(clipLimit=1.6, tileGridSize=(8, 8)).apply(lab[..., 0])
    rgb = cv2.cvtColor(lab, cv2.COLOR_LAB2RGB)
    steps.append("提亮暗部、加强层次")
    if sharpen:
        sig = max(1.0, min(rgb.shape[:2]) / 900)
        blur = cv2.GaussianBlur(rgb, (0, 0), sig)
        rgb = cv2.addWeighted(rgb, 1.45, blur, -0.45, 0)
        steps.append("轻微锐化")
    return rgb, steps, mono


def compare(before: np.ndarray, after: np.ndarray, path: Path, font) -> Path:
    """前后对比：左右并排（竖图）或上下（横图），标上修复前、修复后。"""
    from PIL import Image, ImageDraw
    hgt = 900
    a = cv2.resize(before, (round(before.shape[1] * hgt / before.shape[0]), hgt), interpolation=cv2.INTER_AREA)
    b = cv2.resize(after, (round(after.shape[1] * hgt / after.shape[0]), hgt), interpolation=cv2.INTER_AREA)
    gap, pad = 24, 24
    W = a.shape[1] + b.shape[1] + gap + 2 * pad
    H = hgt + 2 * pad + 70
    img = Image.new("RGB", (W, H), (250, 248, 244))
    img.paste(Image.fromarray(a), (pad, pad + 70))
    img.paste(Image.fromarray(b), (pad + a.shape[1] + gap, pad + 70))
    d = ImageDraw.Draw(img)
    for x0, wid, s in ((pad, a.shape[1], "修复前"), (pad + a.shape[1] + gap, b.shape[1], "修复后")):
        tw = d.textlength(s, font=font)
        d.text((x0 + (wid - tw) / 2, pad + 8), s, font=font, fill=(60, 50, 40))
    img.save(path, quality=90)
    return path
