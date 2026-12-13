"""条件均值图：柱状图或折线图，误差线为 95% 置信区间（被试内因素用 Cousineau-Morey 法）。"""
from __future__ import annotations

import logging
import os
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib import font_manager  # noqa: E402

logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)

_WIN = os.environ.get("WINDIR", r"C:\Windows") + r"\Fonts"
_HOME = str(Path.home())
CJK = [
    (_WIN + r"\simsun.ttc", "SimSun"), (_WIN + r"\msyh.ttc", "Microsoft YaHei"), (_WIN + r"\simhei.ttf", "SimHei"),
    ("/System/Library/Fonts/Supplemental/Songti.ttc", "Songti SC"), ("/System/Library/Fonts/Hiragino Sans GB.ttc", "Hiragino Sans GB"),
    ("/System/Library/Fonts/STHeiti Medium.ttc", "Heiti SC"), ("/System/Library/Fonts/PingFang.ttc", "PingFang SC"),
    (_HOME + "/Library/Fonts/SourceHanSerifSC-Regular.otf", "Source Han Serif SC"),
    ("/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc", "Noto Serif CJK SC"),
    ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "Noto Sans CJK SC"),
    ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", "WenQuanYi Micro Hei"),
]
LATIN = [("/System/Library/Fonts/Supplemental/Times New Roman.ttf", "Times New Roman"), (_WIN + r"\times.ttf", "Times New Roman"),
         ("/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf", "Liberation Serif")]
_FONTS = None


def fonts() -> tuple[list[str], str]:
    """返回 (字体族列表, 说明)。找不到中文字体时图里的中文会显示成方框，说明里会写出来。"""
    global _FONTS
    if _FONTS is None:
        fam, note = [], []
        for cands in (LATIN, CJK):
            for path, name in cands:
                if os.path.exists(path):
                    try:
                        font_manager.fontManager.addfont(path)
                        fam.append(font_manager.FontProperties(fname=path).get_name() or name)
                        note.append(name)
                        break
                    except Exception:
                        continue
        cjk_ok = any(n in note for _, n in CJK)
        _FONTS = (fam + ["DejaVu Sans"], "、".join(note) if cjk_ok else "本机没有找到中文字体，图里的中文可能显示成方框")
    return _FONTS


GRAYS = ["#4d4d4d", "#bfbfbf", "#8c8c8c", "#ffffff", "#262626", "#e6e6e6"]
HATCH = ["", "", "", "//", "", ".."]
MARK = ["o", "s", "^", "D", "v", "P"]


def draw(path: Path, panels: list[dict], xlab: str, ylab: str, legend_title: str | None, kind="bar",
         ylim: tuple | None = None, dpi=300):
    """panels：[{title, x: [水平], series: [{name, mean: [...], err: [...]}]}]。"""
    fam, _ = fonts()
    plt.rcParams.update({"font.family": fam, "font.size": 10, "axes.unicode_minus": False,
                         "axes.spines.top": False, "axes.spines.right": False, "pdf.fonttype": 42})
    n = len(panels)
    k = len(panels[0]["x"])
    s = len(panels[0]["series"])
    w = max(3.2, 0.55 * k * max(s, 1) + 1.4)
    fig, axes = plt.subplots(1, n, figsize=(w * n, 3.4), sharey=True, squeeze=False)
    for ax, pnl in zip(axes[0], panels):
        xs = list(range(k))
        if kind == "bar":
            bw = 0.8 / s
            for i, ser in enumerate(pnl["series"]):
                pos = [x - 0.4 + bw * (i + 0.5) for x in xs]
                ax.bar(pos, ser["mean"], bw * 0.92, yerr=ser["err"], capsize=3, color=GRAYS[i % 6], edgecolor="black",
                       linewidth=0.8, hatch=HATCH[i % 6], label=ser["name"], error_kw={"elinewidth": 0.8, "capthick": 0.8})
        else:
            off = 0.06 * (s - 1)
            for i, ser in enumerate(pnl["series"]):
                pos = [x - off / 2 + (off / max(s - 1, 1)) * i for x in xs] if s > 1 else xs
                ax.errorbar(pos, ser["mean"], yerr=ser["err"], marker=MARK[i % 6], color="black", capsize=3, linewidth=1,
                            markersize=5, markerfacecolor=("black" if i % 2 == 0 else "white"), label=ser["name"],
                            linestyle="-" if i % 2 == 0 else "--")
            ax.set_xlim(-0.5, k - 0.5)
        ax.set_xticks(xs)
        ax.set_xticklabels(pnl["x"])
        ax.set_xlabel(xlab)
        if pnl.get("title"):
            ax.set_title(pnl["title"], fontsize=10)
        if ylim:
            ax.set_ylim(*ylim)
    axes[0][0].set_ylabel(ylab)
    if s > 1:
        axes[0][-1].legend(title=legend_title, frameon=False, fontsize=9, title_fontsize=9,
                           loc="upper left", bbox_to_anchor=(1.0, 1.0))
    fig.tight_layout()
    fig.savefig(path, dpi=dpi, bbox_inches="tight")
    plt.close(fig)
