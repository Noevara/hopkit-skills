"""Meta 分析的森林图、漏斗图。"""
from __future__ import annotations

import logging
import math
import os

CJK = [
    (os.environ.get("WINDIR", r"C:\Windows") + r"\Fonts\msyh.ttc", "Microsoft YaHei"),
    (os.environ.get("WINDIR", r"C:\Windows") + r"\Fonts\simhei.ttf", "SimHei"),
    ("/System/Library/Fonts/PingFang.ttc", "PingFang SC"), ("/System/Library/Fonts/Hiragino Sans GB.ttc", "Hiragino Sans GB"),
    ("/System/Library/Fonts/STHeiti Medium.ttc", "Heiti SC"),
    ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "Noto Sans CJK SC"),
    ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", "WenQuanYi Micro Hei"),
]
GREEN, RED, GREY = "#1f5f3f", "#c0392b", "#888888"


def plt_setup():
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
                break
            except Exception:  # noqa: BLE001
                continue
    plt.rcParams["font.family"] = fam + ["DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    return plt


def log_ticks(ax, lo, hi):
    from matplotlib.ticker import FixedLocator, FuncFormatter, NullLocator
    cand = [0.01, 0.02, 0.05, 0.1, 0.2, 0.5, 1, 2, 5, 10, 20, 50, 100]
    ticks = [c for c in cand if lo <= c <= hi]
    if len(ticks) < 3:
        cand = [0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7, 0.8, 0.9, 1, 1.2, 1.5, 2, 3, 4, 5, 10]
        ticks = [c for c in cand if lo <= c <= hi]
    ax.xaxis.set_major_locator(FixedLocator(ticks))
    ax.xaxis.set_minor_locator(NullLocator())
    ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:g}"))


def font_name():
    return next((n for p, n in CJK if os.path.exists(p)), None)


def forest(path, rows, ratio, xlabel, left="", right="", title=""):
    """rows：("study", 名字, y, lo, hi, 权重%) / ("pool", 名字, y, lo, hi, 说明) / ("head", 名字) / ("note", 文字) / ("gap",)
    y、lo、hi 是原尺度（OR、RR 已经取过指数）。"""
    plt = plt_setup()
    n = len(rows)
    h = 1.2 + 0.28 * n
    fig = plt.figure(figsize=(10, h), dpi=200)
    gs = fig.add_gridspec(1, 3, width_ratios=[3.3, 3.6, 2.6], wspace=0.02)
    axl, ax, axr = fig.add_subplot(gs[0]), fig.add_subplot(gs[1]), fig.add_subplot(gs[2])
    for a in (axl, axr):
        a.set_xlim(0, 1)
        a.axis("off")
    for a in (axl, ax, axr):
        a.set_ylim(n + 0.2, -1.3)
    axl.text(0, -0.9, "研究", fontsize=9, weight="bold", va="center")
    axr.text(0.02, -0.9, f"{xlabel} [95% CI]", fontsize=9, weight="bold", va="center")
    axr.text(0.98, -0.9, "权重", fontsize=9, weight="bold", va="center", ha="right")
    vals = [v for r in rows if r[0] in ("study", "pool") for v in (r[3], r[4]) if v is not None and math.isfinite(v)]
    if ratio:
        vals = [v for v in vals if v > 0]
        lo, hi = min(vals + [1]), max(vals + [1])
        lo, hi = lo / (hi / lo) ** 0.05, hi * (hi / lo) ** 0.05
        ax.set_xscale("log")
        ref = 1
    else:
        lo, hi = min(vals + [0]), max(vals + [0])
        pad = (hi - lo) * 0.05 or 1
        lo, hi = lo - pad, hi + pad
        ref = 0
    ax.set_xlim(lo, hi)
    ax.axvline(ref, color="#444", lw=0.8)
    wmax = max([r[5] for r in rows if r[0] == "study"] + [1])
    for i, r in enumerate(rows):
        kind = r[0]
        if kind == "head":
            axl.text(0, i, r[1], fontsize=9, weight="bold", va="center")
        elif kind == "note":
            axl.text(0.02, i, r[1], fontsize=7.5, color="#444", va="center")
        elif kind == "study":
            _, name, y, l, u, w = r
            axl.text(0.02, i, name, fontsize=8.5, va="center")
            ax.plot([max(l, lo), min(u, hi)], [i, i], color="#333", lw=0.9)
            if l < lo:
                ax.annotate("", (lo, i), (lo * 1.0001 if ratio else lo + 1e-9, i), arrowprops=dict(arrowstyle="<-", lw=0.9))
            if u > hi:
                ax.annotate("", (hi, i), (hi, i), arrowprops=dict(arrowstyle="->", lw=0.9))
            s = 3 + 7 * math.sqrt(w / wmax)
            if lo <= y <= hi:
                ax.plot([y], [i], "s", color=GREEN, ms=s, mec="none")
            axr.text(0.02, i, f"{y:.2f} [{l:.2f}, {u:.2f}]", fontsize=8.5, va="center")
            axr.text(0.98, i, f"{w:.1f}%", fontsize=8.5, va="center", ha="right")
        elif kind == "pool":
            _, name, y, l, u, extra = r
            axl.text(0.02, i, name, fontsize=8.5, weight="bold", va="center")
            ax.fill([l, y, u, y], [i, i - 0.32, i, i + 0.32], color=RED if "随机" in name else "#2c3e50", lw=0)
            axr.text(0.02, i, f"{y:.2f} [{l:.2f}, {u:.2f}]", fontsize=8.5, weight="bold", va="center")
            if extra:
                axr.text(0.98, i, extra, fontsize=8.5, va="center", ha="right")
    ax.set_yticks([])
    for s in ("left", "right", "top"):
        ax.spines[s].set_visible(False)
    ax.tick_params(axis="x", labelsize=8)
    if ratio:
        log_ticks(ax, lo, hi)
    if left or right:
        ax.text(0.02, -0.1, f"← {left}", transform=ax.transAxes, fontsize=7.5, color="#555", va="top")
        ax.text(0.98, -0.1, f"{right} →", transform=ax.transAxes, fontsize=7.5, color="#555", va="top", ha="right")
    if title:
        fig.suptitle(title, fontsize=10)
    fig.subplots_adjust(left=0.02, right=0.98, top=1 - 0.35 / h, bottom=0.75 / h)
    fig.savefig(path)
    plt.close(fig)


def funnel(path, y, se, mu, ratio, xlabel, names=None, label_out=False):
    """y、mu 是分析尺度（OR、RR 是对数）；画的时候 OR、RR 换回原尺度。"""
    plt = plt_setup()
    fig, ax = plt.subplots(figsize=(6, 4.6), dpi=200)
    top = max(se) * 1.08
    import numpy as np
    s = np.linspace(0, top, 50)
    tr = (lambda v: np.exp(v)) if ratio else (lambda v: v)
    ax.fill_betweenx(s, tr(mu - 1.96 * s), tr(mu + 1.96 * s), color="#eef3ef", lw=0)
    ax.plot(tr(mu - 1.96 * s), s, color=GREY, ls="--", lw=0.8)
    ax.plot(tr(mu + 1.96 * s), s, color=GREY, ls="--", lw=0.8)
    ax.axvline(tr(mu), color=RED, lw=0.9)
    ax.plot(tr(np.asarray(y)), se, "o", color=GREEN, ms=5, mec="white", mew=0.5)
    if label_out and names:
        for yi, si, n in zip(y, se, names):
            if abs(yi - mu) > 1.96 * si:
                ax.annotate(n, (tr(yi), si), xytext=(4, 2), textcoords="offset points", fontsize=7, color="#555")
    if ratio:
        ax.set_xscale("log")
        x0, x1 = ax.get_xlim()
        log_ticks(ax, x0, x1)
    ax.set_ylim(top, 0)
    ax.set_xlabel(xlabel)
    ax.set_ylabel("标准误")
    ax.set_title("漏斗图（虚线为 95% 范围）", fontsize=10)
    ax.grid(alpha=0.2)
    fig.tight_layout()
    fig.savefig(path)
    plt.close(fig)
