"""粒子层：花瓣、落叶、雪、光斑，逐帧画，同一个 seed 结果一样。

尺寸和速度按 1080 宽的画面定，别的分辨率按短边等比缩放。
"""
from __future__ import annotations

from dataclasses import dataclass

import cv2
import numpy as np

SHIFT = 4                      # cv2 亚像素位数，慢速粒子不会一格一格跳
SUB = 1 << SHIFT


@dataclass(frozen=True)
class Kind:
    count: int
    color: tuple[int, int, int]
    size: tuple[float, float]  # 最近一层的像素
    fall: tuple[float, float]  # 像素 / 秒，负数是上飘
    sway: float
    alpha: float
    shape: str                 # petal | dot
    additive: bool = False


KINDS = {
    "petals": Kind(28, (255, 196, 214), (16, 32), (70, 150), 40, 0.9, "petal"),
    "leaves": Kind(14, (236, 186, 60), (20, 40), (80, 160), 60, 0.95, "petal"),
    "snow": Kind(110, (255, 255, 255), (3, 10), (45, 120), 30, 0.9, "dot"),
    "light": Kind(14, (255, 222, 170), (24, 70), (-26, -8), 25, 0.22, "dot", additive=True),
}


class Particles:
    def __init__(self, kind: str, w: int, h: int, seed: int = 0) -> None:
        k = KINDS[kind]
        self.k, self.w, self.h = k, w, h
        u = min(w, h) / 1080
        self.color = np.array(k.color, np.float32)
        n = round(k.count * max(w, h) / 1920)
        r = np.random.default_rng(seed)
        self.z = r.uniform(0.35, 1.0, n)                     # 远近：近的更大、更快、更虚
        self.x0 = r.uniform(0, w, n)
        self.y0 = r.uniform(0, h, n)
        self.vy = r.uniform(*k.fall, n) * self.z * u
        self.vx = r.uniform(-0.3, 0.3, n) * abs(k.fall[1]) * self.z * u
        self.size = r.uniform(*k.size, n) * self.z * u
        self.sway = k.sway * u
        self.sway_f = r.uniform(0.2, 0.6, n)
        self.phase = r.uniform(0, 2 * np.pi, n)
        self.spin = r.uniform(-120, 120, n)
        self.angle0 = r.uniform(0, 360, n)
        self.flip_f = r.uniform(0.3, 1.0, n)
        self.tint = r.uniform(0.88, 1.0, n)
        self.margin = k.size[1] * 3 * u
        self.blur_u = u

    def _positions(self, t: float) -> tuple[np.ndarray, np.ndarray]:
        m = self.margin
        x = self.x0 + self.vx * t + self.sway * self.z * np.sin(2 * np.pi * self.sway_f * t + self.phase)
        y = self.y0 + self.vy * t
        return (x + m) % (self.w + 2 * m) - m, (y + m) % (self.h + 2 * m) - m

    def _draw(self, idx: np.ndarray, t: float, scale: float) -> tuple[np.ndarray, np.ndarray]:
        h, w = int(self.h * scale), int(self.w * scale)
        col = np.zeros((h, w, 3), np.uint8)
        alpha = np.zeros((h, w), np.uint8)
        x, y = self._positions(t)
        for i in idx:
            a = self.k.alpha * (0.6 + 0.4 * self.z[i])
            if self.k.additive:   # 闪烁
                a *= 0.6 + 0.4 * np.sin(2 * np.pi * self.flip_f[i] * t + self.phase[i])
            # 预乘：抗锯齿边缘和模糊对颜色、透明度一起生效
            c = tuple(int(v) for v in self.color * self.tint[i] * a)
            a = int(255 * a)
            center = (int(x[i] * scale * SUB), int(y[i] * scale * SUB))
            s = self.size[i] * scale
            if self.k.shape == "petal":
                flip = 0.2 + 0.8 * abs(np.cos(2 * np.pi * self.flip_f[i] * t + self.phase[i]))
                axes = (max(1, int(s * SUB)), max(1, int(s * 0.55 * flip * SUB)))
                angle = self.angle0[i] + self.spin[i] * t
                cv2.ellipse(col, center, axes, angle, 0, 360, c, -1, cv2.LINE_AA, SHIFT)
                cv2.ellipse(alpha, center, axes, angle, 0, 360, a, -1, cv2.LINE_AA, SHIFT)
            else:
                rad = max(1, int(s * SUB))
                cv2.circle(col, center, rad, c, -1, cv2.LINE_AA, SHIFT)
                cv2.circle(alpha, center, rad, a, -1, cv2.LINE_AA, SHIFT)
        return col, alpha

    def apply(self, frame: np.ndarray, t: float) -> np.ndarray:
        """叠到 RGB uint8 帧上。"""
        out = frame.astype(np.float32)
        near = self.z > 0.75 if not self.k.additive else np.ones_like(self.z, bool)
        for sel, blur in ((np.flatnonzero(~near), False), (np.flatnonzero(near), True)):
            if not len(sel):
                continue
            if blur:   # 最近一层画小、模糊再放大，相当于景深
                col, a = self._draw(sel, t, 0.5)
                sigma = (2.5 if not self.k.additive else 6) * self.blur_u
                col = cv2.resize(cv2.GaussianBlur(col, (0, 0), sigma), (self.w, self.h))
                a = cv2.resize(cv2.GaussianBlur(a, (0, 0), sigma), (self.w, self.h))
            else:
                col, a = self._draw(sel, t, 1.0)
            af = a.astype(np.float32)[..., None] / 255
            if not self.k.additive:
                out *= 1 - af
            out += col.astype(np.float32)
        return np.clip(out, 0, 255).astype(np.uint8)
