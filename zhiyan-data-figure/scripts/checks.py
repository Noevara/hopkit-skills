"""出图检查：尺寸、字号、缺字、坐标范围、柱状图基线、标签重叠、图例遮挡、色盲可分辨性等。"""
import re
import unicodedata
import warnings

import numpy as np
from matplotlib import colors as mcolors
from matplotlib.text import Text

from presets import BAD_CMAPS

# Machado 等（2009）色觉模拟矩阵，严重程度 1.0，作用于线性 RGB
CVD = {
    "红色盲": np.array([[0.152286, 1.052583, -0.204868], [0.114503, 0.786281, 0.099216],
                     [-0.003882, -0.048116, 1.051998]]),
    "绿色盲": np.array([[0.367322, 0.860646, -0.227968], [0.280085, 0.672501, 0.047413],
                     [-0.011820, 0.042940, 0.968881]]),
    "蓝黄色盲": np.array([[1.255528, -0.076749, -0.178779], [-0.078411, 0.930809, 0.147602],
                      [0.004733, 0.691367, 0.303900]]),
}
DE_MIN = 12.0
CJK = re.compile(r"[一-鿿]")


def _lin(c):
    c = np.asarray(c, float)
    return np.where(c <= 0.04045, c / 12.92, ((c + 0.055) / 1.055) ** 2.4)


def _lab(lin):
    M = np.array([[0.4124, 0.3576, 0.1805], [0.2126, 0.7152, 0.0722], [0.0193, 0.1192, 0.9505]])
    xyz = lin @ M.T / np.array([0.95047, 1.0, 1.08883])
    f = np.where(xyz > 216 / 24389, np.cbrt(xyz), (24389 / 27 * xyz + 16) / 116)
    return np.stack([116 * f[..., 1] - 16, 500 * (f[..., 0] - f[..., 1]), 200 * (f[..., 1] - f[..., 2])], -1)


def min_delta_e(hexes, matrix=None):
    rgb = _lin(np.array([mcolors.to_rgb(h) for h in hexes]))
    if matrix is not None:
        rgb = np.clip(rgb @ matrix.T, 0, 1)
    lab = _lab(rgb)
    best = (np.inf, None, None)
    for i in range(len(hexes)):
        for j in range(i + 1, len(hexes)):
            d = float(np.linalg.norm(lab[i] - lab[j]))
            if d < best[0]:
                best = (d, hexes[i], hexes[j])
    return best


def colorblind(hexes):
    """返回分不清的颜色对：[(视觉类型, 色1, 色2, ΔE)]。"""
    hexes = list(dict.fromkeys(mcolors.to_hex(h) for h in hexes))
    if len(hexes) < 2:
        return []
    out = []
    for name, m in [("正常视觉", None)] + list(CVD.items()):
        d, a, b = min_delta_e(hexes, m)
        if d < DE_MIN:
            out.append((name, a, b, d))
    return out


def run(fig, axd, rec, R, F, warns):
    """返回 [(级别, 子图, 说明)]；级别：问题 / 提醒。"""
    P = R["preset"]
    res = []

    def add(level, pid, msg):
        res.append((level, pid, msg))

    w, h = fig.get_size_inches() * 25.4
    widths = P["widths"]
    if not any(abs(w - v) < 0.6 for v in widths.values()):
        add("提醒", "整图", f"宽 {w:.0f} mm，不是 {P['name']} 的标准栏宽（" +
            "、".join(f"{k} {v} mm" for k, v in widths.items()) + "），排版时会被缩放，字号随之变化")
    if h > P["max_height"] + 0.5:
        add("问题", "整图", f"高 {h:.0f} mm，超过 {P['name']} 的最大高度 {P['max_height']} mm")
    if R["dpi"] < P["dpi"]:
        add("问题", "整图", f"分辨率 {R['dpi']} dpi，低于 {P['name']} 要求的 {P['dpi']} dpi")

    missing = []
    for m in warns:
        s = str(m.message)
        if "missing from font" in s or "Glyph" in s or "does not have a glyph" in s:
            u = re.search(r"\[U\+([0-9a-fA-F]+)\]", s)
            ch = re.search(r"\((.)\)|\\N\{([^}]*)\}", s)
            if u:
                what = chr(int(u.group(1), 16))
            elif ch and ch.group(2):
                try:
                    what = unicodedata.lookup(ch.group(2))
                except KeyError:
                    what = ch.group(2)
            else:
                what = ch.group(1) if ch else "?"
            if what not in missing:
                missing.append(what)
        elif "constrained" in s.lower() or "tight" in s.lower():
            add("提醒", "整图", "子图放不下，自动排版没能生效：加大 height，或减少子图、缩短坐标轴标题")
    if missing:
        add("问题", "整图", f"有 {len(missing)} 个字符本机字体里没有，图上会显示成方框（{'、'.join(missing[:10])}）："
            "换一个含这些字符的字体（font 里的 latin / cjk），或把这些字改掉")
    seen = set()

    fig.canvas.draw()
    r = fig.canvas.get_renderer()
    small = {}
    for t in fig.findobj(Text):
        if not t.get_visible() or not t.get_text().strip():
            continue
        if t.get_fontsize() < P["min_size"] - 0.01:
            small.setdefault(round(t.get_fontsize(), 1), []).append(t.get_text().strip()[:12])
    for sz, txts in small.items():
        add("问题", "整图", f"有 {len(txts)} 处文字 {sz:g} 磅，小于 {P['name']} 的最小字号 {P['min_size']:g} 磅"
            f"（如「{txts[0]}」）：把字号调大（作图方案里是 font 的 size，绘图脚本里是 FONT 的 size）")

    if R["lang"] == "en":
        cn = sorted({t.get_text().strip() for t in fig.findobj(Text)
                     if t.get_visible() and CJK.search(t.get_text())})
        if cn:
            add("问题", "整图", "英文期刊的图里有中文：" + "、".join(f"「{c}」" for c in cn[:8]) +
                "。组名、图例用 rename 改成英文，坐标轴标题用 xlabel / ylabel 改")

    for pid, ax in axd.items():
        p = rec["panels"].get(pid, {})
        lab = p.get("label", pid)
        x0, x1 = sorted(ax.get_xlim())
        y0, y1 = sorted(ax.get_ylim())
        out_y = out_x = 0
        for xs, ys in p.get("xy", []):
            xs, ys = np.asarray(xs, float), np.asarray(ys, float)
            ok = ~(np.isnan(xs) | np.isnan(ys))
            in_x = (xs >= x0 - 1e-9) & (xs <= x1 + 1e-9)
            out_y += int(np.sum(ok & in_x & ((ys < y0 - 1e-9) | (ys > y1 + 1e-9))))
            out_x += int(np.sum(ok & ~in_x))
        if out_y:
            add("问题", lab, f"有 {out_y} 个数据点超出纵轴范围，图上看不到：检查 ylim")
        if out_x:
            add("提醒", lab, f"横轴范围（xlim）之外有 {out_x} 个数据点没画出来；如果是有意只看其中一段，可以忽略")
        if p.get("type") == "bar" and ax.get_yscale() == "linear" and abs(min(ax.get_ylim())) > 1e-9:
            add("问题", lab, f"柱状图纵轴从 {min(ax.get_ylim()):g} 开始而不是 0，柱子高度的比例会误导读者："
                "去掉 ylim 的下限，或改用箱线图 / 点图")
        for k, st in (p.get("groups") or {}).items():
            if p.get("type") == "bar" and p.get("error") in ("sd", "sem", "ci95") and 0 < st["n"] < 3:
                add("提醒", lab, f"「{k}」只有 n = {st['n']}，样本太少，误差线意义不大；建议直接画出每个数据点")
            if st.get("n") == 0:
                add("问题", lab, f"「{k}」没有可用的数据（全部空白或被剔除）")
        ticks = [t for t in ax.get_xticklabels() if t.get_visible() and t.get_text()]
        boxes = [t.get_window_extent(r) for t in ticks]
        rot = abs(ticks[0].get_rotation()) % 180 if ticks else 0
        if rot > 1 and len(ticks) > 1:
            gap = [abs(boxes[i + 1].x1 - boxes[i].x1) * np.sin(np.radians(min(rot, 180 - rot)))
                   for i in range(len(boxes) - 1)]
            crowded = min(gap) < ticks[0].get_fontsize() * r.points_to_pixels(1) * 1.05
        else:
            crowded = any(boxes[i].x1 > boxes[i + 1].x0 + 0.5 for i in range(len(boxes) - 1))
        if crowded:
            add("问题", lab, "横轴刻度文字挤在一起、互相重叠：用 rename 改短，或写 \"xticks_rotation\": 30")
        for t in ax.texts:
            if t.get_gid() != "zy_stats":
                continue
            tb = t.get_window_extent(r)
            hit = 0
            for xs, ys in p.get("xy", []):
                pts = ax.transData.transform(np.column_stack([xs, ys])[~(np.isnan(xs) | np.isnan(ys))])
                hit += int(np.sum((pts[:, 0] > tb.x0) & (pts[:, 0] < tb.x1) & (pts[:, 1] > tb.y0) & (pts[:, 1] < tb.y1)))
            if hit:
                add("提醒", lab, f"图上的 R² 文字压住了 {hit} 个数据点：用 ylim 在上方或下方留出空间，"
                    "或写 \"show_stats\": false（R² 和 n 在作图记录和图注草稿里都有）")
        leg = ax.get_legend()
        if leg is not None:
            lb = leg.get_window_extent(r)
            hit = 0
            for xs, ys in p.get("xy", []):
                pts = ax.transData.transform(np.column_stack([xs, ys])[~(np.isnan(xs) | np.isnan(ys))])
                hit += int(np.sum((pts[:, 0] > lb.x0) & (pts[:, 0] < lb.x1) & (pts[:, 1] > lb.y0) & (pts[:, 1] < lb.y1)))
            from matplotlib.patches import Rectangle
            bars = sum(1 for pa in ax.patches if isinstance(pa, Rectangle) and pa.get_height() and
                       pa.get_window_extent(r).overlaps(lb))
            if bars:
                add("提醒", lab, f"图例压住了 {bars} 根柱子：写 \"legend\": \"上方\"（或左上、外侧、无）换个位置，或用 ylim 留出空间")
            elif hit:
                add("提醒", lab, f"图例压住了 {hit} 个数据点：写 \"legend\": \"左上\"（或右下、外侧、无）换个位置")
        cols = list((p.get("colors") or {}).values())
        if len(cols) >= 2 and p.get("type") != "heatmap":
            key = tuple(sorted(set(cols)))
            if key not in seen:
                seen.add(key)
                for vis, a, b, d in colorblind(cols):
                    names = {v: k for k, v in p["colors"].items()}
                    add("提醒", lab, f"{vis}读者难以区分「{names.get(a, a)}」和「{names.get(b, b)}」的颜色"
                        f"（色差 {d:.0f}，建议 ≥ {DE_MIN:.0f}）：换 okabe-ito 配色，或加不同的点形 / 线型")
        if p.get("cmap") in BAD_CMAPS:
            add("问题", lab, f"热图用了彩虹色「{p['cmap']}」，色盲读者分不清：换 viridis 或 cividis")
        for k, s in (p.get("series") or {}).items():
            if s.get("offset") and "a.u." not in (p.get("ylabel") or "") and "任意单位" not in (p.get("ylabel") or ""):
                add("提醒", lab, "曲线做了纵向平移，纵轴数值已没有意义：纵轴标题建议写「Intensity (a.u.)」或「强度（任意单位）」")
                break
    return res
