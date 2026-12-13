"""一张照片 → 镜头缓慢运动的视频：深度视差 + 缓动 + 可选粒子。

每个输出像素 p 反向找原图位置（f 是焦点，d 是近处程度，d_f 是焦点处的 d）：
    q = f + (p - f - shift(d)) / scale(d)
    scale(d) = zoom * (1 + tz * (d - d_f))     推拉：近处放大得更快
    shift(d) = (tx, ty) * W * (d - d_f)         平移：近处移得更远
焦点所在的那一层不动，前后景相对它移动。没有深度图时 d 全取 1、d_f 取 0，退成整张图平移 / 推拉。
"""
from __future__ import annotations

import math
import subprocess
from pathlib import Path

import cv2
import numpy as np

from pm_particles import Particles

SS = 1.25                         # 画布比输出大 1.25 倍再采样，画面更细
ENCODE = ["-c:v", "libx264", "-preset", "medium", "-crf", "18", "-pix_fmt", "yuv420p"]

# 运动 → (起始放大, 结束放大, 起始位移, 结束位移)，位移 (tx, ty, tz) 以 parallax 为单位
MOVES = {
    "push_in": (0.0, 1.0, (0, 0, 0), (0, 0, 1)),
    "pull_out": (1.0, 0.0, (0, 0, 1), (0, 0, 0)),
    "orbit_left": (0.3, 0.6, (-1, 0, 0), (1, 0, 0)),
    "orbit_right": (0.3, 0.6, (1, 0, 0), (-1, 0, 0)),
    "rise": (0.3, 0.6, (0, 1, 0), (0, -1, 0)),
    "sink": (0.3, 0.6, (0, -1, 0), (0, 1, 0)),
}


class RenderError(Exception):
    pass


def _ease(t: float) -> float:
    return 0.5 * t + 0.5 * (0.5 - 0.5 * math.cos(math.pi * t))


def auto_focus(depth: np.ndarray | None) -> tuple[float, float]:
    """焦点默认放在主体（近处那一块）的上部，人像大致落在脸上。"""
    if depth is None:
        return 0.5, 0.4
    h, w = depth.shape
    small = cv2.resize(depth, (max(1, w // 8), max(1, h // 8)), interpolation=cv2.INTER_AREA)
    lo, hi = np.percentile(small, [5, 95])
    if hi - lo < 0.15:
        return 0.5, 0.4
    ys, xs = np.nonzero(small >= lo + 0.6 * (hi - lo))
    if not len(xs):
        return 0.5, 0.4
    sh, sw = small.shape
    fx = float(np.clip(xs.mean() / sw, 0.2, 0.8))
    top, bottom = np.percentile(ys, [2, 98]) / sh
    fy = float(np.clip(top + 0.3 * (bottom - top), 0.2, 0.8))
    return round(fx, 2), round(fy, 2)


def _cover(img: np.ndarray, w: int, h: int, fx: float, fy: float, zoom: float = 1.0) -> tuple[slice, slice]:
    """取最大的 w:h 窗口（再按 zoom 缩小），尽量以焦点为中心。"""
    ih, iw = img.shape[:2]
    cw, ch = (iw, round(iw * h / w)) if iw * h <= ih * w else (round(ih * w / h), ih)
    cw, ch = round(cw / zoom), round(ch / zoom)
    x = min(max(round(fx * iw - cw / 2), 0), iw - cw)
    y = min(max(round(fy * ih - ch / 2), 0), ih - ch)
    return slice(y, y + ch), slice(x, x + cw)


def render(rgb: np.ndarray, depth: np.ndarray | None, out: Path, *, ffmpeg: str, seconds: float, move: str,
           amount: float, parallax: float, focus: tuple[float, float], crop_zoom: float, particles: str | None,
           seed: int, w: int, h: int, fps: int = 30, preview: Path | None = None, log=print) -> dict:
    fx, fy = focus
    ys, xs = _cover(rgb, w, h, fx, fy, crop_zoom)
    cw, ch = round(w * SS), round(h * SS)
    crop = rgb[ys, xs]
    interp = cv2.INTER_AREA if crop.shape[1] > cw else cv2.INTER_CUBIC
    canvas = cv2.resize(crop, (cw, ch), interpolation=interp)
    if depth is None:
        d = np.ones((ch, cw), np.float32)
        d_f = 0.0
    else:
        d = cv2.resize(depth[ys, xs], (cw, ch), interpolation=cv2.INTER_LINEAR)
        # 前景稍微外扩再柔化：人物轮廓处拉伸的是背景，人物本身不撕裂
        d = cv2.dilate(d, cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (17, 17)))
        d = cv2.GaussianBlur(d, (0, 0), 7)

    f = np.array([(fx * rgb.shape[1] - xs.start) / crop.shape[1] * cw,
                  (fy * rgb.shape[0] - ys.start) / crop.shape[0] * ch], np.float32)
    if depth is not None:
        fi = np.clip(f.astype(int), 0, [cw - 1, ch - 1])
        d_f = float(np.median(d[max(0, fi[1] - 20):fi[1] + 20, max(0, fi[0] - 20):fi[0] + 20]))

    gx, gy = np.meshgrid((np.arange(w, dtype=np.float32) + 0.5) * SS - 0.5,
                         (np.arange(h, dtype=np.float32) + 0.5) * SS - 0.5)
    base = 1 + 2.2 * parallax + 0.01            # 留出余量，视差不会把画布边缘拉进来
    z0, z1, t0, t1 = MOVES[move]
    t0, t1 = np.array(t0, np.float32) * parallax, np.array(t1, np.float32) * parallax
    layer = Particles(particles, w, h, seed=seed) if particles else None

    n = max(2, round(seconds * fps))
    keep = {0, n // 4, n // 2, 3 * n // 4, n - 1} if preview else set()
    shots = []
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.with_name(out.stem + ".part.mp4")
    enc = subprocess.Popen([ffmpeg, "-y", "-v", "error", "-f", "rawvideo", "-pix_fmt", "rgb24", "-s", f"{w}x{h}",
                            "-r", str(fps), "-i", "-", *ENCODE, "-r", str(fps), "-movflags", "+faststart", str(tmp)],
                           stdin=subprocess.PIPE, stderr=subprocess.PIPE)
    try:
        for i in range(n):
            e = _ease(i / (n - 1))
            zoom = base * (1 + amount * (z0 + (z1 - z0) * e))
            tx, ty, tz = t0 + (t1 - t0) * e
            px, py = gx - f[0], gy - f[1]
            qx, qy = f[0] + px / zoom, f[1] + py / zoom
            for _ in range(2):   # 用像素来源处的深度再算一遍
                dd = cv2.remap(d, qx, qy, cv2.INTER_LINEAR, borderMode=cv2.BORDER_REPLICATE) - d_f
                s = zoom * (1 + tz * dd)
                qx = f[0] + (px - tx * cw * dd) / s
                qy = f[1] + (py - ty * cw * dd) / s
            frame = cv2.remap(canvas, qx, qy, cv2.INTER_CUBIC, borderMode=cv2.BORDER_REFLECT101)
            if layer:
                frame = layer.apply(frame, i / fps)
            if i in keep:
                shots.append(frame)
            enc.stdin.write(frame.tobytes())
            if n >= 60 and (i + 1) in (n // 4, n // 2, 3 * n // 4):
                log(f"  已渲染 {round((i + 1) / n * 100)}%")
        enc.stdin.close()
        err = enc.stderr.read().decode("utf-8", "replace").strip()
        if enc.wait() != 0:
            raise RenderError(f"视频编码失败：{err[-300:] or '没有报错信息'}")
    except BrokenPipeError:
        err = enc.stderr.read().decode("utf-8", "replace").strip()
        enc.kill()
        tmp.unlink(missing_ok=True)
        raise RenderError(f"视频编码失败：{err[-300:] or '编码程序提前退出'}") from None
    except BaseException:
        enc.kill()
        tmp.unlink(missing_ok=True)
        raise
    tmp.replace(out)
    if preview and shots:
        save_strip(shots, preview)
    return {"frames": n, "focus_depth": round(d_f, 3) if depth is not None else None,
            "crop": [xs.start, ys.start, crop.shape[1], crop.shape[0]]}


def save_strip(frames: list[np.ndarray], path: Path, height: int = 480) -> None:
    from PIL import Image
    tiles = [cv2.resize(fr, (round(fr.shape[1] * height / fr.shape[0]), height), interpolation=cv2.INTER_AREA)
             for fr in frames]
    gap = np.full((height, 8, 3), 255, np.uint8)
    row = [tiles[0]]
    for t in tiles[1:]:
        row += [gap, t]
    Image.fromarray(np.concatenate(row, 1)).save(path, quality=85)
