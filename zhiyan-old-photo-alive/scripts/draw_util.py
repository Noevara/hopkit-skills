"""字体、配色、换行、贝塞尔线这些画图小工具。"""
from __future__ import annotations

import os

from PIL import ImageFont

import hk_route as hk

WIN = os.environ.get("WINDIR", r"C:\Windows") + "\\Fonts\\"
FONTS = {
    "sans": [("/System/Library/Fonts/Hiragino Sans GB.ttc", 0), ("/System/Library/Fonts/STHeiti Light.ttc", 1),
             (WIN + "msyh.ttc", 0), (WIN + "simhei.ttf", 0), ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 2),
             ("/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc", 2), ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0)],
    "bold": [("/System/Library/Fonts/Hiragino Sans GB.ttc", 2), ("/System/Library/Fonts/STHeiti Medium.ttc", 1),
             (WIN + "msyhbd.ttc", 0), (WIN + "simhei.ttf", 0), ("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc", 2),
             ("/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc", 2), ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0)],
}
COLORS = {
    "蓝": ("#1F4E79", "#2E75B6", "#DEEBF7"),
    "绿": ("#1E5631", "#3A8A4F", "#E2F0E5"),
    "橙": ("#8A3B12", "#D9661F", "#FBE5D6"),
    "紫": ("#4B2C7A", "#7E57C2", "#EDE7F6"),
    "红": ("#8B1A1A", "#C0392B", "#FADBD8"),
    "灰": ("#262626", "#595959", "#EDEDED"),
}
BRANCH = ["#E0533D", "#F0A202", "#3C9D4E", "#2E86C1", "#8E44AD", "#16A085", "#D35400", "#C2185B", "#5D6D7E"]
_cache = {}
CUSTOM = {"font": None}


def font_path(kind):
    if CUSTOM["font"]:
        if not os.path.exists(CUSTOM["font"]):
            raise hk.UserError(f"字体文件不存在：{CUSTOM['font']}")
        return CUSTOM["font"], 0
    for p, i in FONTS[kind] + FONTS["sans"]:
        if os.path.exists(p):
            return p, i
    raise hk.UserError("电脑上没找到中文字体，用 --font 指定一个 .ttf / .ttc / .otf 字体文件")


def F(kind, size):
    key = (kind, max(8, int(size)), CUSTOM["font"])
    if key not in _cache:
        p, i = font_path(kind)
        _cache[key] = ImageFont.truetype(p, key[1], index=i)
    return _cache[key]


def wrap(font, s, width):
    out, line = [], ""
    for ch in s:
        if line and font.getlength(line + ch) > width and ch not in "，。、；：！？）),.;:!?":
            out.append(line)
            line = ch
        else:
            line += ch
    return out + [line] if line or not out else out


def bezier(p0, p1, p2, p3, n=24):
    pts = []
    for i in range(n + 1):
        t = i / n
        a, b, c, d = (1 - t) ** 3, 3 * (1 - t) ** 2 * t, 3 * (1 - t) * t * t, t ** 3
        pts.append((a * p0[0] + b * p1[0] + c * p2[0] + d * p3[0], a * p0[1] + b * p1[1] + c * p2[1] + d * p3[1]))
    return pts


def color(name):
    if name not in COLORS:
        raise hk.UserError(f"没有「{name}」这个配色，有：{'、'.join(COLORS)}")
    return COLORS[name]
