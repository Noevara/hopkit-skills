"""作图函数库：生成的绘图脚本会把这个文件的内容原样带上，脚本可以单独运行。"""
# ==== 作图函数（一般不需要改） ====
import glob
import hashlib
import io
import logging
import os
import re
import sys
from pathlib import Path

import numpy as np
import pandas as pd
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib import font_manager  # noqa: E402
from scipy import stats  # noqa: E402

logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)

RECORD = {"fonts": {}, "files": {}, "panels": {}}
_CJK_FAMILY = []
_K = [1.0]


def _lw(x):
    """线宽、点的大小随字号放大（PPT 用大字号时，误差线和点不会显得太细）。"""
    return x * _K[0]
EXCLUDE_WORDS = ("剔除", "排除", "不计入", "作废", "舍弃", "删除")
NOTE_COLS = ("备注", "说明", "remark", "note", "comment")

_WIN = os.environ.get("WINDIR", r"C:\Windows") + r"\Fonts"
_WINU = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Windows", "Fonts")
_HOME = os.path.expanduser("~")
FONT_FILES = {
    "Arial": [("/System/Library/Fonts/Supplemental/Arial.ttf", "Arial"), (_WIN + r"\arial.ttf", "Arial"),
              ("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf", "Liberation Sans"),
              ("/usr/share/fonts/truetype/msttcorefonts/Arial.ttf", "Arial")],
    "Helvetica": [("/System/Library/Fonts/Helvetica.ttc", "Helvetica"), (_WIN + r"\arial.ttf", "Arial"),
                  ("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf", "Liberation Sans")],
    "Times New Roman": [("/System/Library/Fonts/Supplemental/Times New Roman.ttf", "Times New Roman"),
                        (_WIN + r"\times.ttf", "Times New Roman"),
                        ("/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf", "Liberation Serif"),
                        ("/usr/share/fonts/truetype/msttcorefonts/Times_New_Roman.ttf", "Times New Roman")],
    "宋体": [(_WIN + r"\simsun.ttc", "SimSun"), ("/System/Library/Fonts/Supplemental/Songti.ttc", "Songti SC"),
           (_HOME + "/Library/Fonts/SourceHanSerifSC-Regular.otf", "Source Han Serif SC"),
           ("/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc", "Noto Serif CJK SC")],
    "黑体": [(_WIN + r"\simhei.ttf", "SimHei"), ("/System/Library/Fonts/Hiragino Sans GB.ttc", "Hiragino Sans GB"),
           ("/System/Library/Fonts/STHeiti Medium.ttc", "Heiti SC"),
           (_HOME + "/Library/Fonts/SourceHanSansSC-Regular.otf", "Source Han Sans SC"),
           ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "Noto Sans CJK SC")],
    "微软雅黑": [(_WIN + r"\msyh.ttc", "Microsoft YaHei"), ("/System/Library/Fonts/Hiragino Sans GB.ttc", "Hiragino Sans GB"),
             ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "Noto Sans CJK SC")],
    "楷体": [(_WIN + r"\simkai.ttf", "KaiTi"), ("/System/Library/Fonts/Supplemental/Kaiti.ttc", "Kaiti SC")],
}


def _register(name):
    """按字体名找到本机的字体文件并注册，返回 matplotlib 里的字体名。"""
    cands = FONT_FILES.get(name, [])
    for d in (_WINU, _HOME + "/Library/Fonts", "/Library/Fonts"):
        cands = cands + [(p, None) for p in glob.glob(os.path.join(d, f"*{name.replace(' ', '')}*"))]
    for path, family in cands:
        if os.path.exists(path):
            try:
                font_manager.fontManager.addfont(path)
            except Exception:
                continue
            fam = family or font_manager.FontProperties(fname=path).get_name()
            RECORD["fonts"][name] = f"{fam}（{path}）"
            return fam
    try:
        path = font_manager.findfont(font_manager.FontProperties(family=name), fallback_to_default=False)
        RECORD["fonts"][name] = f"{name}（{path}）"
        return name
    except Exception:
        RECORD["fonts"][name] = "本机没有找到"
        return None


def mm(x):
    return x / 25.4


def setup(latin="Arial", cjk="黑体", size=7, line_width=1.0, axis_width=0.6, ticks="out", frame="open", palette=None):
    plt.rcdefaults()
    lat, zh = _register(latin), _register(cjk) if cjk else None
    fams = [f for f in (lat, zh) if f]
    fams.append("DejaVu Sans")
    _CJK_FAMILY[:] = [zh, lat] if zh and lat else []
    rm = fams[0]
    _K[0] = k = min(max(size / 7, 1.0), 2.2)
    plt.rcParams.update({
        "font.family": fams, "font.size": size, "axes.titlesize": size, "axes.labelsize": size,
        "xtick.labelsize": size, "ytick.labelsize": size, "legend.fontsize": size,
        "figure.titlesize": size, "mathtext.fontset": "custom", "mathtext.rm": rm,
        "mathtext.it": f"{rm}:italic", "mathtext.bf": f"{rm}:bold", "mathtext.sf": rm, "mathtext.default": "it",
        "axes.linewidth": axis_width, "lines.linewidth": line_width, "patch.linewidth": axis_width,
        "xtick.major.width": axis_width, "ytick.major.width": axis_width,
        "xtick.minor.width": axis_width * 0.75, "ytick.minor.width": axis_width * 0.75,
        "xtick.major.size": 3 * k, "ytick.major.size": 3 * k, "xtick.minor.size": 1.8 * k, "ytick.minor.size": 1.8 * k,
        "xtick.direction": ticks, "ytick.direction": ticks,
        "axes.spines.top": frame == "box", "axes.spines.right": frame == "box",
        "xtick.top": frame == "box" and ticks == "in", "ytick.right": frame == "box" and ticks == "in",
        "legend.frameon": False, "legend.handlelength": 1.6, "legend.borderaxespad": 0.3,
        "errorbar.capsize": 2.5 * k, "axes.unicode_minus": True, "axes.titlepad": 4,
        "pdf.fonttype": 42, "ps.fonttype": 42, "svg.fonttype": "none",
        "figure.constrained_layout.h_pad": 0.03, "figure.constrained_layout.w_pad": 0.03,
    })
    if palette:
        plt.rcParams["axes.prop_cycle"] = matplotlib.cycler(color=list(palette))


# ---- 读数据 ----

def _md5(path):
    h = hashlib.md5()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _read(path, sheet=None):
    path = Path(path)
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        df = pd.read_excel(path, sheet_name=sheet or 0, dtype=object)
    else:
        df = None
        for enc in ("utf-8-sig", "gb18030"):
            try:
                df = pd.read_csv(path, dtype=object, encoding=enc, sep=None, engine="python")
                break
            except UnicodeDecodeError:
                continue
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how="all").reset_index(drop=True)
    for c in df.columns:
        df[c] = df[c].map(lambda v: v.strip() if isinstance(v, str) else v)
    df.insert(0, "_行号", range(2, len(df) + 2))
    return df


def _id_col(df):
    for c in df.columns[1:]:
        if re.search(r"编号|样品|器件|ID|id|No\.?$|Sample", c) and df[c].notna().all() and df[c].is_unique:
            return c
    return None


def row_name(df, i):
    idc = _id_col(df)
    r = df.loc[i]
    return f"第 {r['_行号']} 行" + (f"（{r[idc]}）" if idc else "")


def load(path, panel, sheet=None, keep_marked=False, where=None, exclude=None):
    """读数据；备注写了剔除的行不计入；exclude 按编号或行号手动剔除（必须写理由）。"""
    path = Path(path)
    df = df_all = _read(path, sheet)
    rec = RECORD["panels"].setdefault(panel, {})
    rec["file"] = path.name
    rec["sheet"] = sheet
    RECORD["files"][path.name] = _md5(path)
    rec["rows_read"] = len(df)
    dropped = []
    note = next((c for c in df.columns if c.lower() in NOTE_COLS or c in NOTE_COLS), None)
    if note and not keep_marked:
        for i in df.index:
            v = str(df.at[i, note] or "")
            if any(w in v for w in EXCLUDE_WORDS):
                dropped.append((row_name(df, i), f"备注「{v}」"))
        keep = ~df[note].fillna("").astype(str).map(lambda v: any(w in v for w in EXCLUDE_WORDS))
        df = df[keep]
    idc = _id_col(df)
    idc_all = _id_col(df_all)
    raw_keys = set(df_all["_行号"].astype(str)) | (set(df_all[idc_all].astype(str)) if idc_all else set())
    for item in exclude or []:
        key, reason = str(item["row"]), item["reason"]
        if key not in raw_keys:
            eg = f"编号（如 {df_all[idc_all].iloc[0]}）或" if idc_all else ""
            raise ValueError(f"exclude 里的「{key}」在数据里找不到，请写{eg} Excel 里的行号")
        hit = df[(df["_行号"].astype(str) == key) | (df[idc].astype(str) == key if idc else False)]
        for i in hit.index:
            dropped.append((row_name(df, i), f"手动剔除：{reason}"))
        df = df.drop(hit.index)
    for col, val in (where or {}).items():
        vals = val if isinstance(val, list) else [val]
        n0 = len(df)
        df = df[df[col].astype(str).isin([str(v) for v in vals])]
        rec.setdefault("where", []).append(f"只用「{col}」为 {'、'.join(map(str, vals))} 的行（{n0} → {len(df)} 行）")
    rec["dropped"] = dropped
    return df


def num(df, col, panel):
    """把一列转成数字；空白和非数字的单元格不画，并记下来。"""
    s = df[col]
    out = pd.to_numeric(s.map(lambda v: str(v).replace(",", "").strip() if isinstance(v, str) else v),
                        errors="coerce")
    rec = RECORD["panels"].setdefault(panel, {})
    for i in s.index:
        if pd.isna(out.at[i]):
            v = s.at[i]
            why = "空白" if v is None or (isinstance(v, float) and np.isnan(v)) or str(v).strip() == "" else f"不是数字「{v}」"
            rec.setdefault("missing", []).append((row_name(df, i), col, why))
    return out.astype(float)


def _cats(df, col, order):
    seen = list(dict.fromkeys(df[col].dropna().astype(str)))
    if order:
        order = [str(o) for o in order]
        return [o for o in order if o in seen]
    return seen


def _name(v, rename):
    return (rename or {}).get(str(v), str(v))


def _color(i, key, colors):
    if isinstance(colors, dict):
        if key in colors:
            return colors[key]
    elif colors:
        return colors[i % len(colors)]
    cyc = plt.rcParams["axes.prop_cycle"].by_key()["color"]
    return cyc[i % len(cyc)]


def _err(v, kind):
    v = v[~np.isnan(v)]
    n = len(v)
    m = float(np.mean(v)) if n else np.nan
    sd = float(np.std(v, ddof=1)) if n > 1 else np.nan
    sem = sd / np.sqrt(n) if n > 1 else np.nan
    ci = float(stats.t.ppf(0.975, n - 1) * sem) if n > 1 else np.nan
    e = {"sd": sd, "sem": sem, "ci95": ci, "none": 0.0}[kind]
    return {"n": n, "mean": m, "sd": sd, "sem": sem, "ci95": ci, "err": e,
            "median": float(np.median(v)) if n else np.nan, "min": float(np.min(v)) if n else np.nan,
            "max": float(np.max(v)) if n else np.nan}


def _jitter(n, width, seed):
    if n <= 1:
        return np.zeros(n)
    return np.random.default_rng(seed).uniform(-width / 2, width / 2, n)


def _points(ax, xs, v, color, size, seed):
    ax.scatter(xs, v, s=size * _K[0] ** 2, facecolor="white", edgecolor=color, linewidth=_lw(0.6), zorder=4, clip_on=False)


def _xy(rec, x, y):
    rec.setdefault("xy", []).append((np.asarray(x, float), np.asarray(y, float)))


# ---- 各类图 ----

def bar(ax, df, x, y, panel, group=None, order=None, group_order=None, error="sd", points="auto",
        colors=None, rename=None, width=0.7, err_col=None):
    """柱状图：每组画均值，误差线为 sd / sem / ci95；err_col 表示数据里已经是均值和误差。"""
    rec = RECORD["panels"].setdefault(panel, {})
    rec.update(type="bar", x=x, y=y, error=error if not err_col else f"数据列「{err_col}」")
    vals = num(df, y, panel)
    cats = _cats(df, x, order)
    hues = _cats(df, group, group_order) if group else [None]
    nh = len(hues)
    bw = width / nh
    rec["groups"], rec["positions"], rec["tops"] = {}, {}, {}
    nmax = 0
    for j, h in enumerate(hues):
        for i, c in enumerate(cats):
            m = df[x].astype(str) == c
            if h is not None:
                m &= df[group].astype(str) == h
            v = vals[m].to_numpy()
            nmax = max(nmax, int((~np.isnan(v)).sum()))
    show_pts = (points == "auto" and nmax <= 30 and not err_col) or points is True
    for j, h in enumerate(hues):
        for i, c in enumerate(cats):
            m = df[x].astype(str) == c
            if h is not None:
                m &= df[group].astype(str) == h
            v = vals[m].to_numpy()
            key = c if h is None else f"{c} | {h}"
            pos = i + (j - (nh - 1) / 2) * bw
            col = _color(j if h is not None else i, h if h is not None else c, colors)
            rec.setdefault("colors", {})[str(h if h is not None else c)] = col
            if err_col:
                e = num(df[m], err_col, panel).to_numpy()
                st = {"n": int(np.sum(~np.isnan(v))), "mean": float(np.nanmean(v)), "err": float(np.nanmean(e))}
            else:
                st = _err(v, error)
            rec["groups"][key] = st
            rec["positions"][key] = pos
            ax.bar(pos, st["mean"], width=bw * 0.9, color=col, edgecolor="black", linewidth=_lw(0.5), zorder=2,
                   label=_name(h, rename) if (h is not None and i == 0) else None)
            top = st["mean"]
            if error != "none" and not np.isnan(st["err"]):
                ax.errorbar(pos, st["mean"], yerr=st["err"], fmt="none", ecolor="black",
                            elinewidth=_lw(0.6), capthick=_lw(0.6), zorder=3)
                top += st["err"]
            if show_pts:
                vv = v[~np.isnan(v)]
                xs = pos + _jitter(len(vv), bw * 0.45, i * 31 + j)
                _points(ax, xs, vv, "black", 9, i)
                _xy(rec, xs, vv)
                if len(vv):
                    top = max(top, float(vv.max()))
            rec["tops"][key] = top
            rec.setdefault("values", {})[key] = v[~np.isnan(v)]
            _xy(rec, [pos], [st["mean"] + (st["err"] if error != "none" and not np.isnan(st["err"]) else 0)])
    rec["points_shown"] = bool(show_pts)
    ax.set_xticks(range(len(cats)), [_name(c, rename) for c in cats])
    ax.set_xlim(-0.6, len(cats) - 0.4)
    if ax.get_ylim()[0] > 0:
        ax.set_ylim(bottom=0)
    if group:
        rec["legend_items"] = nh
        rec["legend_top"] = True
    _default_labels(ax, rec, None, y)


def box(ax, df, x, y, panel, order=None, points="auto", colors=None, rename=None, kind="box", width=0.6):
    """箱线图 / 小提琴图：箱体为四分位数，须为 1.5 倍四分位距。"""
    rec = RECORD["panels"].setdefault(panel, {})
    rec.update(type=kind, x=x, y=y)
    vals = num(df, y, panel)
    cats = _cats(df, x, order)
    rec["groups"], rec["positions"], rec["tops"], rec["values"] = {}, {}, {}, {}
    data = [vals[df[x].astype(str) == c].dropna().to_numpy() for c in cats]
    nmax = max((len(d) for d in data), default=0)
    show_pts = (points == "auto" and nmax <= 50) or points is True
    for i, (c, v) in enumerate(zip(cats, data)):
        col = _color(i, c, colors)
        rec.setdefault("colors", {})[c] = col
        st = _err(v, "sd")
        q1, q3 = (np.percentile(v, [25, 75]) if len(v) else (np.nan, np.nan))
        st.update(q1=float(q1), q3=float(q3))
        rec["groups"][c] = st
        rec["positions"][c] = i
        rec["values"][c] = v
        if not len(v):
            continue
        if kind == "violin" and len(v) > 1:
            parts = ax.violinplot([v], positions=[i], widths=width, showextrema=False)
            for b in parts["bodies"]:
                b.set_facecolor(col)
                b.set_edgecolor("black")
                b.set_linewidth(0.5)
                b.set_alpha(0.75)
            ax.vlines(i, q1, q3, color="black", linewidth=_lw(2.2), zorder=3)
            ax.scatter([i], [st["median"]], s=10 * _K[0] ** 2, color="white", zorder=4)
        else:
            dark = np.dot(matplotlib.colors.to_rgb(col), [0.299, 0.587, 0.114]) < 0.35
            ax.boxplot([v], positions=[i], widths=width, patch_artist=True, showfliers=not show_pts,
                       medianprops={"color": "white" if dark else "black", "linewidth": _lw(0.9)},
                       boxprops={"facecolor": col, "edgecolor": "black", "linewidth": _lw(0.6)},
                       whiskerprops={"linewidth": _lw(0.6)}, capprops={"linewidth": _lw(0.6)},
                       flierprops={"marker": "o", "markersize": _lw(2.5), "markeredgewidth": _lw(0.5)})
        top = float(np.max(v))
        if show_pts:
            xs = i + _jitter(len(v), width * 0.5, i)
            _points(ax, xs, v, "black", 7, i)
        _xy(rec, np.full(len(v), i), v)
        rec["tops"][c] = top
    rec["points_shown"] = bool(show_pts)
    ax.set_xticks(range(len(cats)), [_name(c, rename) for c in cats])
    ax.set_xlim(-0.6, len(cats) - 0.4)
    _default_labels(ax, rec, None, y)


def scatter(ax, df, x, y, panel, group=None, order=None, fit="none", ci=True, show_stats=True,
            xerr=None, yerr=None, colors=None, rename=None, size=12):
    """散点图，可加线性 / 二次拟合；show_stats 在图上写 R² 和 n。"""
    rec = RECORD["panels"].setdefault(panel, {})
    rec.update(type="scatter", x=x, y=y)
    X, Y = num(df, x, panel), num(df, y, panel)
    XE = num(df, xerr, panel) if xerr else None
    YE = num(df, yerr, panel) if yerr else None
    keys = _cats(df, group, order) if group else [None]
    rec["fits"] = {}
    for i, k in enumerate(keys):
        m = (df[group].astype(str) == k) if group else pd.Series(True, index=df.index)
        m &= X.notna() & Y.notna()
        xv, yv = X[m].to_numpy(), Y[m].to_numpy()
        col = _color(i, k, colors)
        rec.setdefault("colors", {})[str(k)] = col
        lab = _name(k, rename) if k is not None else None
        if XE is not None or YE is not None:
            ax.errorbar(xv, yv, xerr=None if XE is None else XE[m].to_numpy(),
                        yerr=None if YE is None else YE[m].to_numpy(), fmt="none", ecolor=col,
                        elinewidth=_lw(0.5), capsize=_lw(1.5), zorder=2)
        ax.scatter(xv, yv, s=size * _K[0] ** 2, color=col, edgecolor="black", linewidth=_lw(0.3), zorder=3, label=lab)
        _xy(rec, xv, yv)
        if fit != "none" and len(xv) >= 3:
            _fit(ax, rec, xv, yv, fit, ci, col, k or "全部")
    if show_stats and rec["fits"]:
        lines = []
        for k, f in rec["fits"].items():
            head = "" if k == "全部" else f"{_name(k, rename)}: "
            lines.append(f"{head}$R^2$ = {f['r2']:.3f}, $n$ = {f['n']}")
        t = ax.text(0.03, 0.97, "\n".join(lines), transform=ax.transAxes, ha="left", va="top", gid="zy_stats")
        _quiet_corner(ax, t, rec)
    if group:
        rec["legend_items"] = len(keys)
    _default_labels(ax, rec, x, y)


def _quiet_corner(ax, t, rec):
    """把 R² 文字挪到压住数据点和拟合线最少的角上。"""
    ax.relim()
    ax.autoscale_view()
    xy = [np.column_stack(v) for v in rec.get("xy", [])] + [ln.get_xydata() for ln in ax.lines]
    pts = np.vstack(xy) if xy else np.empty((0, 2))
    pts = pts[~np.isnan(pts).any(axis=1)]
    _fix_text(t)
    r = ax.figure.canvas.get_renderer()
    best = None
    for x, y, ha, va in ((0.03, 0.97, "left", "top"), (0.97, 0.97, "right", "top"),
                         (0.03, 0.03, "left", "bottom"), (0.97, 0.03, "right", "bottom")):
        t.set_position((x, y))
        t.set_ha(ha)
        t.set_va(va)
        t.set_multialignment(ha)
        bb = t.get_window_extent(r).expanded(1.05, 1.15)
        q = ax.transData.transform(pts) if len(pts) else pts
        k = int(np.sum((q[:, 0] > bb.x0) & (q[:, 0] < bb.x1) & (q[:, 1] > bb.y0) & (q[:, 1] < bb.y1))) if len(q) else 0
        if best is None or k < best[0]:
            best = (k, x, y, ha, va)
    _, x, y, ha, va = best
    t.set_position((x, y))
    t.set_ha(ha)
    t.set_va(va)
    t.set_multialignment(ha)


def _fit(ax, rec, xv, yv, kind, ci, col, key):
    xs = np.linspace(xv.min(), xv.max(), 200)
    n = len(xv)
    if kind == "linear":
        r = stats.linregress(xv, yv)
        yh = r.intercept + r.slope * xs
        res = {"model": "线性 y = a + b·x", "a": r.intercept, "b": r.slope, "r": r.rvalue,
               "r2": r.rvalue ** 2, "p": r.pvalue, "n": n, "se_b": r.stderr}
        if ci and n > 2:
            resid = yv - (r.intercept + r.slope * xv)
            s = np.sqrt(np.sum(resid ** 2) / (n - 2))
            t = stats.t.ppf(0.975, n - 2)
            band = t * s * np.sqrt(1 / n + (xs - xv.mean()) ** 2 / np.sum((xv - xv.mean()) ** 2))
            ax.fill_between(xs, yh - band, yh + band, color=col, alpha=0.18, linewidth=0, zorder=1)
    else:
        c = np.polyfit(xv, yv, 2)
        yh = np.polyval(c, xs)
        pred = np.polyval(c, xv)
        r2 = 1 - np.sum((yv - pred) ** 2) / np.sum((yv - yv.mean()) ** 2)
        res = {"model": "二次 y = a + b·x + c·x²", "a": c[2], "b": c[1], "c": c[0], "r2": r2, "n": n}
    ax.plot(xs, yh, color=col, linewidth=_lw(1.0), zorder=2)
    rec["fits"][key] = res


def line(ax, df, x, y, panel, group=None, order=None, replicate=None, error="sd", error_style="band",
         markers=None, offset=None, normalize="none", labels="legend", colors=None, rename=None):
    """折线 / 曲线：y 可以是一列或多列；有重复测量时画均值 ± 误差（带状或误差线）。"""
    rec = RECORD["panels"].setdefault(panel, {})
    rec.update(type="line", x=x, y=y, error=error, error_style=error_style)
    ycols = y if isinstance(y, list) else [y]
    X = num(df, x, panel)
    series = []
    if group:
        for k in _cats(df, group, order):
            series.append((k, df[group].astype(str) == k, ycols[0]))
    else:
        for c in ycols:
            series.append((c, pd.Series(True, index=df.index), c))
    rec["series"] = {}
    step = None
    curves = []
    for k, m, yc in series:
        Y = num(df.loc[m], yc, panel)
        d = pd.DataFrame({"x": X[m], "y": Y}).dropna()
        reps = d.groupby("x")["y"].size()
        if (reps > 1).any():
            g = d.groupby("x")["y"]
            agg = pd.DataFrame({"mean": g.mean(), "n": g.size(), "sd": g.std(ddof=1)})
            agg["sem"] = agg["sd"] / np.sqrt(agg["n"])
            agg["ci95"] = stats.t.ppf(0.975, (agg["n"] - 1).clip(lower=1)) * agg["sem"]
            xv, yv = agg.index.to_numpy(float), agg["mean"].to_numpy()
            ev = agg[error].to_numpy() if error != "none" else None
            nrep = (int(df.loc[m, replicate].nunique()) if replicate else
                    f"{int(agg['n'].min())}–{int(agg['n'].max())}" if agg["n"].min() != agg["n"].max()
                    else int(agg["n"].iloc[0]))
        else:
            d = d.sort_values("x")
            xv, yv, ev, nrep = d["x"].to_numpy(), d["y"].to_numpy(), None, 1
        scale = 1.0
        if normalize == "max":
            scale = 1 / np.nanmax(yv)
        elif normalize == "first":
            scale = 1 / yv[0]
        curves.append([k, xv, yv * scale, None if ev is None else ev * scale, nrep, scale])
    if offset is not None and curves:
        rng_ = max(np.nanmax(c[2]) - np.nanmin(c[2]) for c in curves)
        step = rng_ * 1.08 if offset == "auto" else float(offset)
    for i, (k, xv, yv, ev, nrep, scale) in enumerate(curves):
        sh = i * step if step else 0.0
        col = _color(i, k, colors)
        rec.setdefault("colors", {})[str(k)] = col
        mk = markers if markers is not None else (len(xv) <= 25)
        lab = _name(k, rename)
        ax.plot(xv, yv + sh, color=col, marker="o" if mk else None, markersize=_lw(3), markeredgewidth=_lw(0.4),
                markerfacecolor="white" if mk else None, label=lab if labels == "legend" else None, zorder=3)
        if ev is not None:
            if error_style == "band":
                ax.fill_between(xv, yv - ev + sh, yv + ev + sh, color=col, alpha=0.2, linewidth=0, zorder=2)
            else:
                ax.errorbar(xv, yv + sh, yerr=ev, fmt="none", ecolor=col, elinewidth=_lw(0.6), zorder=2)
        if labels == "inline":
            ax.text(xv[-1], yv[-1] + sh + (step or 0) * 0.12, lab, color=col, ha="right", va="bottom")
        _xy(rec, xv, yv + sh)
        rec["series"][str(k)] = {"points": len(xv), "x_range": (float(np.min(xv)), float(np.max(xv))),
                                 "replicates": nrep, "scale": scale, "offset": sh,
                                 "y_range": (float(np.nanmin(yv / scale)), float(np.nanmax(yv / scale)))}
    rec["normalize"], rec["offset_step"] = normalize, step
    if step:
        ax.set_yticks([])
    if labels == "legend" and len(curves) > 1:
        rec["legend_items"] = len(curves)
    _default_labels(ax, rec, x, None if len(ycols) > 1 and not group else ycols[0])


def heatmap(ax, df, panel, index=None, columns=None, x=None, y=None, value=None, annot=True, decimals=1,
            cmap="viridis", center=None, vmin=None, vmax=None, colorbar_label=None, rename=None):
    """热图：宽表（第一列为行名，其余列为数值）或长表（x、y、value 三列）。"""
    rec = RECORD["panels"].setdefault(panel, {})
    rec.update(type="heatmap")
    if value:
        V = num(df, value, panel)
        d = pd.DataFrame({"x": df[x].astype(str), "y": df[y].astype(str), "v": V}).dropna()
        dup = d.groupby(["y", "x"]).size()
        if (dup > 1).any():
            rec["note"] = "同一格有多个值，取均值"
        M = d.pivot_table(index="y", columns="x", values="v", aggfunc="mean", sort=False)
        rec["x"], rec["y"] = x, y
    else:
        index = index or df.columns[1]
        cols = columns or [c for c in df.columns if c not in ("_行号", index)]
        M = pd.DataFrame({c: num(df, c, panel).to_numpy() for c in cols}, index=df[index].astype(str))
        rec["x"], rec["y"] = "列名", index
    A = M.to_numpy(float)
    if center is not None:
        lim = np.nanmax(np.abs(A - center))
        vmin, vmax = (center - lim if vmin is None else vmin), (center + lim if vmax is None else vmax)
    im = ax.imshow(A, cmap=cmap, aspect="auto", vmin=vmin, vmax=vmax, interpolation="nearest")
    ax.set_xticks(range(A.shape[1]), [_name(c, rename) for c in M.columns])
    ax.set_yticks(range(A.shape[0]), [_name(r, rename) for r in M.index])
    ax.tick_params(length=0)
    for s in ax.spines.values():
        s.set_visible(False)
    if annot:
        norm = im.norm
        cm = im.cmap
        for i in range(A.shape[0]):
            for j in range(A.shape[1]):
                if np.isnan(A[i, j]):
                    continue
                r, g, b, _ = cm(norm(A[i, j]))
                lum = 0.2126 * r + 0.7152 * g + 0.0722 * b
                ax.text(j, i, f"{A[i, j]:.{decimals}f}", ha="center", va="center",
                        color="black" if lum > 0.5 else "white")
    cb = ax.figure.colorbar(im, ax=ax, fraction=0.06, pad=0.03)
    cb.outline.set_linewidth(plt.rcParams["axes.linewidth"])
    cb.ax.tick_params(width=plt.rcParams["axes.linewidth"])
    if colorbar_label:
        cb.set_label(colorbar_label)
    rec["matrix"] = M
    rec["cmap"] = cmap
    rec["colorbar"] = colorbar_label


def hist(ax, df, y, panel, group=None, order=None, bins="auto", density=False, colors=None, rename=None):
    """直方图：分组时半透明叠放。"""
    rec = RECORD["panels"].setdefault(panel, {})
    rec.update(type="hist", y=y)
    Y = num(df, y, panel)
    keys = _cats(df, group, order) if group else [None]
    allv = Y.dropna().to_numpy()
    edges = np.histogram_bin_edges(allv, bins=bins)
    rec["groups"] = {}
    for i, k in enumerate(keys):
        m = (df[group].astype(str) == k) if group else pd.Series(True, index=df.index)
        v = Y[m].dropna().to_numpy()
        rec.setdefault("colors", {})[str(k)] = _color(i, k, colors)
        ax.hist(v, bins=edges, density=density, color=_color(i, k, colors), alpha=0.6 if group else 0.9,
                edgecolor="black", linewidth=_lw(0.4), label=_name(k, rename) if k is not None else None)
        rec["groups"][k or "全部"] = _err(v, "sd")
    rec["bins"] = len(edges) - 1
    if group:
        rec["legend_items"] = len(keys)
    _default_labels(ax, rec, y, "密度" if density else "频数")


# ---- 显著性比较 ----

def compare(ax, panel, pairs, test="welch", correction="holm", show="stars"):
    """两两比较，p 值由脚本计算；只能比较图里已有的组。"""
    rec = RECORD["panels"][panel]
    res = []
    for a, b in pairs:
        va, vb = rec["values"][str(a)], rec["values"][str(b)]
        if test == "mannwhitney":
            r = stats.mannwhitneyu(va, vb, alternative="two-sided")
            stat, df_ = float(r.statistic), None
        else:
            r = stats.ttest_ind(va, vb, equal_var=(test == "t"))
            stat, df_ = float(r.statistic), float(getattr(r, "df", np.nan))
        res.append({"a": str(a), "b": str(b), "stat": stat, "df": df_, "p": float(r.pvalue),
                    "n_a": len(va), "n_b": len(vb)})
    m = len(res)
    ps = np.array([r["p"] for r in res])
    if correction == "bonferroni":
        adj = np.minimum(ps * m, 1)
    elif correction == "holm" and m > 1:
        o = np.argsort(ps)
        adj = np.empty(m)
        run = 0.0
        for k, idx in enumerate(o):
            run = max(run, min(1.0, (m - k) * ps[idx]))
            adj[idx] = run
    else:
        adj = ps
    for r, p in zip(res, adj):
        r["p_adj"] = float(p)
    lo, hi = ax.get_ylim()
    top = max(rec["tops"].values())
    base = min(lo, 0) if rec.get("type") == "bar" else min(lo, min(float(np.min(v)) for v in rec["values"].values() if len(v)))
    h = (top - base) * 0.06
    level = top + h * 0.6
    pos = rec["positions"]
    for r in sorted(res, key=lambda r: abs(pos[r["b"]] - pos[r["a"]])):
        xa, xb = pos[r["a"]], pos[r["b"]]
        between = [rec["tops"][k] for k in pos if min(xa, xb) <= pos[k] <= max(xa, xb)]
        y0 = max(level, max(between) + h * 0.6)
        ax.plot([xa, xa, xb, xb], [y0, y0 + h * 0.4, y0 + h * 0.4, y0], color="black",
                linewidth=_lw(0.6), clip_on=False)
        p = r["p_adj"]
        if show == "p":
            txt = "$P$ < 0.001" if p < 0.001 else f"$P$ = {p:.3f}" if p < 0.1 else f"$P$ = {p:.2f}"
        else:
            txt = "***" if p < 0.001 else "**" if p < 0.01 else "*" if p < 0.05 else "n.s."
        ax.text((xa + xb) / 2, y0 + h * 0.45, txt, ha="center", va="bottom")
        r["label"] = txt
        level = y0 + h * 1.6
    ax.set_ylim(lo, max(hi, level + h * 0.4))
    rec["compare"] = {"test": test, "correction": correction if m > 1 else "none", "show": show, "results": res}


# ---- 辅助线、坐标轴、子图编号 ----

def refline(ax, panel, x=None, y=None, text=None, style="--", color="0.45"):
    if x is not None:
        ax.axvline(x, linestyle=style, color=color, linewidth=_lw(0.6), zorder=1)
        if text:
            ax.text(x, 1.0, text, transform=ax.get_xaxis_transform(), ha="center", va="bottom", color=color)
    if y is not None:
        ax.axhline(y, linestyle=style, color=color, linewidth=_lw(0.6), zorder=1)
        if text:
            ax.text(1.0, y, text, transform=ax.get_yaxis_transform(), ha="right", va="bottom", color=color)
    RECORD["panels"][panel].setdefault("reflines", []).append({"x": x, "y": y, "text": text})


def _pretty(col):
    return re.sub(r"(?<=[^\s(（])([(（])", r" \1", str(col)) if col else col


def _default_labels(ax, rec, x, y):
    if x:
        ax.set_xlabel(_pretty(x))
    if y:
        ax.set_ylabel(_pretty(y))


LEGEND_LOC = {"右上": "upper right", "左上": "upper left", "右下": "lower right", "左下": "lower left",
              "上方": "upper center", "下方": "lower center", "自动": "best", "auto": "best"}


def finish(ax, panel, xlabel=None, ylabel=None, title=None, xlim=None, ylim=None, xscale=None, yscale=None,
           legend="auto", minor_ticks=False, xticks_rotation=0):
    rec = RECORD["panels"][panel]
    if xlabel is not None:
        ax.set_xlabel(xlabel)
    if ylabel is not None:
        ax.set_ylabel(ylabel)
    if title:
        ax.set_title(title)
    if xscale:
        ax.set_xscale(xscale)
    if yscale:
        ax.set_yscale(yscale)
    if xlim:
        ax.set_xlim(*xlim)
    if ylim:
        ax.set_ylim(*ylim)
    if minor_ticks:
        ax.minorticks_on()
    if xticks_rotation:
        for t in ax.get_xticklabels():
            t.set_rotation(xticks_rotation)
            t.set_ha("right")
    if legend not in ("none", "无", False) and rec.get("legend_items", 0) > 1:
        if legend == "外侧":
            ax.legend(loc="upper left", bbox_to_anchor=(1.01, 1.0))
        elif legend in ("auto", "自动") and rec.get("legend_top"):
            if not ylim:
                lo, hi = ax.get_ylim()
                ax.set_ylim(lo, max(hi, max(rec["tops"].values()) * 1.25))
            ax.legend(loc="upper center", ncol=min(rec["legend_items"], 4), columnspacing=1.0)
        else:
            ax.legend(loc=LEGEND_LOC.get(legend, legend))
    rec["xlabel"], rec["ylabel"] = ax.get_xlabel(), ax.get_ylabel()


def fix_mixed(fig):
    """同时含中文和 $公式$ 的文字：公式部分用西文字体，其余用中文字体，避免中文显示成方框。"""
    if not _CJK_FAMILY:
        return
    from matplotlib.text import Text
    for t in fig.findobj(Text):
        _fix_text(t)


def _fix_text(t):
    s = t.get_text()
    if _CJK_FAMILY and "$" in s and re.search(r"[\u4e00-\u9fff]", s):
        t.set_fontfamily(_CJK_FAMILY)


def panel_labels(fig, axes, style="a", size=None, bold=True):
    """在每个子图左上角标 a、b、c（或 A、(a) 等）。"""
    fix_mixed(fig)
    if style in ("none", "无") or len(axes) < 2:
        return
    fig.canvas.draw()
    r = fig.canvas.get_renderer()
    for k, (pid, ax) in enumerate(axes.items()):
        ch = chr(ord("a") + k)
        lab = {"a": ch, "A": ch.upper(), "(a)": f"({ch})", "(A)": f"({ch.upper()})"}.get(style, ch)
        bb = ax.get_tightbbox(r)
        axbb = ax.get_window_extent(r)
        x = (bb.x0 - axbb.x0) / axbb.width
        ax.text(x, 1.0, lab, transform=ax.transAxes, ha="left", va="bottom",
                fontsize=size or plt.rcParams["font.size"] + 1, fontweight="bold" if bold else "normal")
        RECORD["panels"][pid]["label"] = lab


def save(fig, folder, name, formats=("tiff", "pdf", "svg"), dpi=600, preview_dpi=200):
    """按期刊要求保存：TIFF 为 RGB + LZW 压缩；PDF / SVG 为矢量，文字可编辑。"""
    folder = Path(folder)
    fix_mixed(fig)
    out = []
    for f in formats:
        p = folder / f"{name}.{f}"
        if f in ("tiff", "tif"):
            buf = io.BytesIO()
            fig.savefig(buf, format="png", dpi=dpi, facecolor="white")
            from PIL import Image
            Image.open(buf).convert("RGB").save(p, format="TIFF", compression="tiff_lzw", dpi=(dpi, dpi))
        elif f in ("png", "jpg"):
            fig.savefig(p, dpi=dpi, facecolor="white")
        else:
            fig.savefig(p, facecolor="white")
        out.append(p)
    pv = folder / f"{name}_预览.png"
    fig.savefig(pv, dpi=preview_dpi, facecolor="white")
    out.append(pv)
    return out


def print_record():
    for pid, r in RECORD["panels"].items():
        print(f"[{r.get('label', pid)}] {r.get('type')}  {r.get('file')}")
        for k, st in (r.get("groups") or {}).items():
            print(f"    {k}: n = {st['n']}, 均值 = {st['mean']:.4g}" + (f", SD = {st['sd']:.4g}" if 'sd' in st else ""))
        for row, why in r.get("dropped", []):
            print(f"    不计入：{row}，{why}")
        for c in (r.get("compare") or {}).get("results", []):
            print(f"    {c['a']} vs {c['b']}: P = {c['p_adj']:.4g} {c['label'].replace('$', '')}")
# ==== 作图函数结束 ====
