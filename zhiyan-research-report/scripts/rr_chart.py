"""问卷图表：单选饼图 / 条形图，多选条形图，打分题堆叠条形图，矩阵题均值图，数值题直方图，交叉表分组条形图。"""
from __future__ import annotations

import logging
import os
import textwrap

CJK = [
    (os.environ.get("WINDIR", r"C:\Windows") + r"\Fonts\msyh.ttc", "Microsoft YaHei"),
    (os.environ.get("WINDIR", r"C:\Windows") + r"\Fonts\simhei.ttf", "SimHei"),
    ("/System/Library/Fonts/PingFang.ttc", "PingFang SC"), ("/System/Library/Fonts/Hiragino Sans GB.ttc", "Hiragino Sans GB"),
    ("/System/Library/Fonts/STHeiti Medium.ttc", "Heiti SC"),
    ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "Noto Sans CJK SC"),
    ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", "WenQuanYi Micro Hei"),
]
THEMES = {
    "green": ["#1f5f3f", "#3f8f62", "#7cb98f", "#b7d9bf", "#e0efe3", "#c9a227", "#8c6d1f", "#5b7c99"],
    "blue": ["#1f4e79", "#2e75b6", "#6fa8dc", "#9dc3e6", "#deebf7", "#f4b183", "#c55a11", "#7f7f7f"],
    "warm": ["#9c2f2f", "#c8553d", "#f28f3b", "#ffd5c2", "#588b8b", "#2d6a6a", "#93a8ac", "#5c5c5c"],
    "gray": ["#262626", "#595959", "#8c8c8c", "#bfbfbf", "#d9d9d9", "#4472c4", "#a5a5a5", "#7f7f7f"],
}
LIKERT5 = ["#c0392b", "#e59866", "#d5d8dc", "#7fb3d5", "#1f618d"]
_plt = None
_font = None


def plt_setup():
    global _plt, _font
    if _plt:
        return _plt
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import font_manager
    logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)
    fam = []
    for p, name in CJK:
        if os.path.exists(p):
            try:
                font_manager.fontManager.addfont(p)
                fam.append(font_manager.FontProperties(fname=p).get_name() or name)
                _font = name
                break
            except Exception:  # noqa: BLE001
                continue
    plt.rcParams["font.family"] = fam + ["DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    plt.rcParams["axes.spines.top"] = False
    plt.rcParams["axes.spines.right"] = False
    _plt = plt
    return plt


def font_name():
    return next((n for p, n in CJK if os.path.exists(p)), None)


def wrap(s, w=14):
    s = str(s)
    return "\n".join(textwrap.wrap(s, w)) if len(s) > w else s


def _title(ax, t):
    ax.set_title(wrap(t, 30), fontsize=11, loc="left", pad=10)


def _save(fig, path):
    fig.tight_layout()
    fig.savefig(path, dpi=200, bbox_inches="tight")
    _plt.close(fig)
    return path


def bar_h(path, title, labels, values, theme, note="", xmax=100):
    """横向条形图，values 是百分比"""
    plt = plt_setup()
    col = THEMES[theme][0]
    h = max(2.2, .42 * len(labels) + 1)
    fig, ax = plt.subplots(figsize=(6.4, h))
    y = range(len(labels))[::-1]
    ax.barh(list(y), values, color=col, height=.6)
    ax.set_yticks(list(y))
    ax.set_yticklabels([wrap(x, 16) for x in labels], fontsize=9)
    ax.set_xlim(0, min(xmax, max(values) * 1.18 + 1))
    ax.xaxis.set_visible(False)
    ax.spines["bottom"].set_visible(False)
    for yy, v in zip(y, values):
        ax.text(v + .5, yy, f"{v:.1f}%", va="center", fontsize=8.5)
    _title(ax, title)
    if note:
        fig.text(.01, .005, note, fontsize=7.5, color="#666")
    return _save(fig, path)


def pie(path, title, labels, values, theme):
    plt = plt_setup()
    cols = THEMES[theme]
    fig, ax = plt.subplots(figsize=(6.0, 3.6))
    wedges, _ = ax.pie(values, colors=[cols[i % len(cols)] for i in range(len(values))], startangle=90,
                       counterclock=False, wedgeprops={"width": .45, "edgecolor": "white"})
    tot = sum(values)
    ax.legend(wedges, [f"{wrap(l, 12)}  {v / tot * 100:.1f}%" for l, v in zip(labels, values)],
              loc="center left", bbox_to_anchor=(1, .5), frameon=False, fontsize=9)
    ax.set_aspect("equal")
    _title(ax, title)
    return _save(fig, path)


def stacked(path, title, items, dists, levels, note=""):
    """打分题 / 矩阵题：每个小题一行，从低分到高分堆叠。dists[i] 是各等级百分比"""
    plt = plt_setup()
    k = len(levels)
    cols = LIKERT5 if k == 5 else [plt.cm.RdBu(i / max(1, k - 1)) for i in range(k)]
    h = max(1.8, .45 * len(items) + 1.3)
    fig, ax = plt.subplots(figsize=(7.0, h))
    y = list(range(len(items)))[::-1]
    left = [0.0] * len(items)
    for j in range(k):
        vals = [d[j] for d in dists]
        ax.barh(y, vals, left=left, color=cols[j], height=.62, label=wrap(levels[j], 8), edgecolor="white", linewidth=.5)
        for yy, l, v in zip(y, left, vals):
            if v >= 6:
                ax.text(l + v / 2, yy, f"{v:.0f}", ha="center", va="center", fontsize=7.5,
                        color="white" if j in (0, k - 1) else "#222")
        left = [a + b for a, b in zip(left, vals)]
    ax.set_yticks(y)
    ax.set_yticklabels([wrap(x, 16) for x in items], fontsize=9)
    ax.set_xlim(0, 100)
    ax.xaxis.set_visible(False)
    ax.spines["bottom"].set_visible(False)
    ax.legend(loc="lower center", bbox_to_anchor=(.5, 1.0), ncol=min(k, 6), frameon=False, fontsize=8,
              handlelength=1, columnspacing=1)
    ax.set_title(wrap(title, 30), fontsize=11, loc="left", pad=28)
    if note:
        fig.text(.01, .005, note, fontsize=7.5, color="#666")
    return _save(fig, path)


def means(path, title, items, ms, theme, top):
    plt = plt_setup()
    col = THEMES[theme][1]
    h = max(2.0, .42 * len(items) + 1)
    fig, ax = plt.subplots(figsize=(6.4, h))
    y = list(range(len(items)))[::-1]
    ax.barh(y, ms, color=col, height=.6)
    ax.set_yticks(y)
    ax.set_yticklabels([wrap(x, 16) for x in items], fontsize=9)
    ax.set_xlim(0, top * 1.08)
    for yy, v in zip(y, ms):
        ax.text(v + top * .01, yy, f"{v:.2f}", va="center", fontsize=8.5)
    ax.set_xlabel(f"平均分（满分 {top:g}）", fontsize=9)
    _title(ax, title)
    return _save(fig, path)


def hist(path, title, xs, theme):
    plt = plt_setup()
    fig, ax = plt.subplots(figsize=(6.2, 3.2))
    bins = min(20, max(5, int(len(xs) ** .5)))
    ax.hist(xs, bins=bins, color=THEMES[theme][1], edgecolor="white")
    ax.set_ylabel("人数", fontsize=9)
    _title(ax, title)
    return _save(fig, path)


def grouped(path, title, rows, groups, table, theme, note=""):
    """交叉表：每个选项一组柱子，每个分组一种颜色；table[行][列] 是百分比"""
    plt = plt_setup()
    cols = THEMES[theme]
    n, g = len(rows), len(groups)
    h = max(2.4, n * (.22 * g + .35) + 1.2)
    fig, ax = plt.subplots(figsize=(7.0, h))
    bw = .8 / g
    for j, grp in enumerate(groups):
        ys = [n - 1 - i + .4 - bw * (j + .5) for i in range(n)]
        vals = [table[i][j] for i in range(n)]
        ax.barh(ys, vals, height=bw * .92, color=cols[j % len(cols)], label=wrap(grp, 10))
        for yy, v in zip(ys, vals):
            if v > 0:
                ax.text(v + .5, yy, f"{v:.0f}%", va="center", fontsize=7)
    ax.set_yticks([n - 1 - i for i in range(n)])
    ax.set_yticklabels([wrap(r, 14) for r in rows], fontsize=9)
    ax.set_xlim(0, min(100, max(max(r) for r in table) * 1.2 + 2))
    ax.xaxis.set_visible(False)
    ax.spines["bottom"].set_visible(False)
    ax.legend(loc="lower center", bbox_to_anchor=(.5, 1.0), ncol=min(g, 5), frameon=False, fontsize=8)
    ax.set_title(wrap(title, 30), fontsize=11, loc="left", pad=26)
    if note:
        fig.text(.01, .005, note, fontsize=7.5, color="#666")
    return _save(fig, path)
