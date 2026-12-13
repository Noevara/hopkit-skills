"""作图方案校验与绘图脚本生成：每张图生成一个可以单独运行的 Python 脚本。"""
import difflib
import inspect
import json
import os
import re
from datetime import date
from pathlib import Path

import matplotlib

import figlib
from presets import BAD_CMAPS, PALETTES, PRESETS, find_preset, palette_colors

HERE = Path(__file__).resolve().parent


class UserError(Exception):
    pass


TYPES = {"bar": "柱状图", "box": "箱线图", "violin": "小提琴图", "scatter": "散点图", "line": "折线 / 曲线",
         "heatmap": "热图", "hist": "直方图"}
FUNC = {"bar": figlib.bar, "box": figlib.box, "violin": figlib.box, "scatter": figlib.scatter,
        "line": figlib.line, "heatmap": figlib.heatmap, "hist": figlib.hist}
REQUIRED = {"bar": ("x", "y"), "box": ("x", "y"), "violin": ("x", "y"), "scatter": ("x", "y"),
            "line": ("x", "y"), "heatmap": (), "hist": ("y",)}
SHOWN = {"bar": {"error": "sd", "points": "auto"}, "box": {"points": "auto"}, "violin": {"points": "auto"},
         "scatter": {"fit": "none"}, "line": {}, "heatmap": {"annot": True, "decimals": 1, "cmap": "viridis"},
         "hist": {"bins": "auto"}}
COMMON = ("type", "data", "sheet", "keep_marked", "where", "exclude", "xlabel", "ylabel", "title", "xlim", "ylim",
          "xscale", "yscale", "legend", "minor_ticks", "xticks_rotation", "compare", "reflines", "palette")
FINISH_KEYS = ("xlabel", "ylabel", "title", "xlim", "ylim", "xscale", "yscale", "legend", "minor_ticks",
               "xticks_rotation")
COLUMN_KEYS = ("x", "y", "group", "replicate", "err_col", "xerr", "yerr", "index", "value")
TOP_KEYS = ("journal", "lang", "palette", "formats", "dpi", "font", "label_style", "rename", "figures")
FIG_KEYS = ("name", "width", "height", "layout", "panels", "label_style")
FONT_KEYS = ("latin", "cjk", "size", "line_width", "axis_width", "ticks", "frame")
ENUMS = {
    "error": {"sd": "sd", "sem": "sem", "ci95": "ci95", "none": "none", "标准差": "sd", "标准误": "sem",
              "95%置信区间": "ci95", "置信区间": "ci95", "无": "none"},
    "points": {"auto": "auto", True: True, False: False, "自动": "auto"},
    "fit": {"none": "none", "linear": "linear", "poly2": "poly2", "线性": "linear", "二次": "poly2", "无": "none"},
    "error_style": {"band": "band", "bar": "bar", "阴影": "band", "误差线": "bar"},
    "normalize": {"none": "none", "max": "max", "first": "first", "最大值": "max", "第一个点": "first", "无": "none"},
    "labels": {"legend": "legend", "inline": "inline", "图例": "legend", "曲线旁": "inline"},
    "xscale": {"linear": "linear", "log": "log", "线性": "linear", "对数": "log"},
    "yscale": {"linear": "linear", "log": "log", "线性": "linear", "对数": "log"},
}
CMP_ENUMS = {"test": {"welch": "welch", "t": "t", "mannwhitney": "mannwhitney", "Welch t 检验": "welch",
                      "t 检验": "t", "Mann-Whitney": "mannwhitney"},
             "correction": {"holm": "holm", "bonferroni": "bonferroni", "none": "none", "无": "none"},
             "show": {"stars": "stars", "p": "p", "星号": "stars", "P值": "p"}}
LABEL_STYLES = ("a", "A", "(a)", "(A)", "none")
FORMATS = ("tiff", "pdf", "svg", "png", "eps", "jpg")
TICKS = ("out", "in")
FRAMES = ("open", "box")


def _suggest(word, options):
    near = difflib.get_close_matches(str(word), [str(o) for o in options], n=3, cutoff=0.4)
    return f"，是不是想写「{'」或「'.join(near)}」？" if near else ""


def _norm(s):
    return re.sub(r"\s+", "", str(s)).replace("（", "(").replace("）", ")").lower()


def func_keys(t):
    params = inspect.signature(FUNC[t]).parameters
    return [p for p in params if p not in ("ax", "df", "panel", "kind")]


def load_spec(path):
    path = Path(path)
    if not path.exists():
        raise UserError(f"找不到作图方案：{path}")
    text = path.read_text(encoding="utf-8-sig")
    try:
        spec = json.loads(text)
    except json.JSONDecodeError as e:
        raise UserError(f"作图方案不是合法的 JSON：第 {e.lineno} 行第 {e.colno} 列附近（{e.msg}）。"
                        "常见原因是漏了逗号、最后一项后面多了逗号、引号不配对，或者用了中文引号")
    if not isinstance(spec, dict):
        raise UserError("作图方案最外层应该是一组 { }")
    return spec


class Checker:
    def __init__(self, base):
        self.base = Path(base)
        self.errors = []
        self.cache = {}

    def err(self, where, msg):
        self.errors.append(f"{where}：{msg}")

    def keys(self, where, d, allowed):
        for k in d:
            if str(k).startswith("_") or k in ("说明",):
                continue
            if k not in allowed:
                self.err(where, f"不认识「{k}」{_suggest(k, allowed)}")

    def data(self, where, p):
        rel = p.get("data")
        if not rel:
            self.err(where, "缺少 data（数据文件路径）")
            return None
        f = (self.base / rel)
        if not f.exists():
            ext = (".csv", ".xlsx", ".xlsm", ".xls", ".txt", ".tsv")
            pool = set()
            for d in {f.resolve().parent, self.base, self.base.parent}:
                if d.is_dir():
                    pool.update(q for q in d.glob("*") if q.suffix.lower() in ext)
                    pool.update(q for q in d.glob("*/*") if q.suffix.lower() in ext)
            absolute = Path(rel).is_absolute()
            near = [str(q) if absolute else os.path.relpath(q, self.base).replace(os.sep, "/") for q in sorted(pool)[:500]]
            self.err(where, f"找不到数据文件「{rel}」（相对作图方案所在文件夹）{_suggest(rel, near)}")
            return None
        if f.suffix.lower() == ".xls":
            self.err(where, f"「{rel}」是旧版 .xls，请用 Excel 另存为 .xlsx 后再用")
            return None
        key = (str(f), p.get("sheet"))
        if key not in self.cache:
            try:
                self.cache[key] = figlib._read(f, p.get("sheet"))
            except ValueError as e:
                if "Worksheet" in str(e):
                    import openpyxl
                    names = openpyxl.load_workbook(f, read_only=True).sheetnames
                    self.err(where, f"「{rel}」里没有工作表「{p.get('sheet')}」，现有：{'、'.join(names)}")
                else:
                    self.err(where, f"读不了「{rel}」：{e}")
                return None
        return self.cache[key]

    def col(self, where, df, name, key):
        cols = [c for c in df.columns if c != "_行号"]
        if name in cols:
            return name
        hit = [c for c in cols if _norm(c) == _norm(name)]
        if len(hit) == 1:
            return hit[0]
        self.err(where, f"{key} 写的列「{name}」在数据里没有{_suggest(name, cols)}　现有列：{'、'.join(cols)}")
        return name

    def values(self, where, df, col, vals, key):
        if col not in df.columns:
            return
        have = list(dict.fromkeys(df[col].dropna().astype(str)))
        for v in vals:
            if str(v) not in have:
                self.err(where, f"{key} 里的「{v}」不是「{col}」这一列的取值{_suggest(v, have)}　现有：{'、'.join(have[:15])}")


def _enum(ck, where, key, v, table):
    if v in table:
        return table[v]
    ck.err(where, f"{key} 不能写「{v}」，可选：{'、'.join(str(k) for k in table)}")
    return v


def _size_pt(ck, where, v):
    names = {"初号": 42, "小初": 36, "一号": 26, "小一": 24, "二号": 22, "小二": 18, "三号": 16, "小三": 15,
             "四号": 14, "小四": 12, "五号": 10.5, "小五": 9, "六号": 7.5, "小六": 6.5, "七号": 5.5, "八号": 5}
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    s = str(v).replace("磅", "").replace("pt", "").strip()
    if s in names:
        return names[s]
    try:
        return float(s)
    except ValueError:
        ck.err(where, f"字号「{v}」看不懂，写数字（磅）或「五号」「小五」这样的中文字号")
        return 7.0


def parse_layout(ck, where, layout, n):
    letters = [chr(ord("a") + i) for i in range(n)]
    if layout is None:
        if n <= 3:
            return [letters]
        cols = 2 if n == 4 else 3
        rows = -(-n // cols)
        grid = letters + ["."] * (rows * cols - n)
        return [grid[r * cols:(r + 1) * cols] for r in range(rows)]
    if isinstance(layout, list) and len(layout) == 2 and all(isinstance(v, int) for v in layout):
        rows, cols = layout
        if rows * cols < n:
            ck.err(where, f"layout {layout} 只有 {rows * cols} 格，放不下 {n} 个子图")
            return [letters]
        grid = letters + ["."] * (rows * cols - n)
        return [grid[r * cols:(r + 1) * cols] for r in range(rows)]
    if isinstance(layout, list) and all(isinstance(r, (str, list)) for r in layout):
        rows = [list(r.replace(" ", "")) if isinstance(r, str) else list(r) for r in layout]
        if len({len(r) for r in rows}) != 1:
            ck.err(where, f"layout 每一行的格数要一样：{layout}")
            return [letters]
        used = sorted({c for r in rows for c in r if c != "."})
        if used != letters:
            ck.err(where, f"layout 里用到的字母是 {'、'.join(used) or '无'}，但有 {n} 个子图，"
                          f"应该正好用 {'、'.join(letters)}（按 panels 的顺序对应，「.」表示空格）")
        return rows
    ck.err(where, "layout 写成 [行数, 列数]，如 [2, 2]；或每行一个字符串，如 [\"aab\", \"ccd\"]")
    return [letters]


def resolve(spec, spec_path):
    """校验作图方案并补全默认值；有错一次列出所有错误。"""
    base = Path(spec_path).resolve().parent
    ck = Checker(base)
    ck.keys("作图方案", spec, TOP_KEYS + ("input", "说明"))
    jkey = find_preset(spec.get("journal"))
    if not jkey:
        j = spec.get("journal")
        msg = "还没选期刊" if j in (None, "", "待定") else f"不认识期刊「{j}」"
        ck.err("journal", f"{msg}，可选：{'、'.join(PRESETS)}（运行 presets 看各自的规格）。"
                          "期刊不在列表里就选同出版社的，再在 font 里按作者指南调字号")
        jkey = "nature"
    P = dict(PRESETS[jkey])
    lang = spec.get("lang", P["lang"])
    if lang not in ("en", "zh"):
        ck.err("lang", f"只能写 \"en\"（英文）或 \"zh\"（中文），现在是「{lang}」")
    font = dict(latin=P["latin"], cjk=P["cjk"], size=P["size"], line_width=P["line_width"],
                axis_width=P["axis_width"], ticks="out", frame="open")
    user_font = spec.get("font") or {}
    ck.keys("font", user_font, FONT_KEYS)
    for k, v in user_font.items():
        if k == "size":
            font[k] = _size_pt(ck, "font.size", v)
        elif k in ("line_width", "axis_width"):
            font[k] = float(v)
        elif k == "ticks":
            font[k] = _enum(ck, "font", "ticks", v, {"out": "out", "in": "in", "朝外": "out", "朝内": "in"})
        elif k == "frame":
            font[k] = _enum(ck, "font", "frame", v, {"open": "open", "box": "box", "半框": "open", "全框": "box"})
        elif k in FONT_KEYS:
            font[k] = v
    pal = spec.get("palette", "okabe-ito")
    if isinstance(pal, str) and pal not in PALETTES and pal not in matplotlib.colormaps:
        ck.err("palette", f"不认识配色「{pal}」{_suggest(pal, list(PALETTES) + ['viridis', 'cividis'])}")
        pal = "okabe-ito"
    if isinstance(pal, str) and pal in BAD_CMAPS:
        ck.err("palette", f"「{pal}」是彩虹色，色盲读者分不清、黑白打印也会乱，换成 okabe-ito 或 viridis")
    formats = spec.get("formats", P["formats"])
    if isinstance(formats, str):
        formats = [formats]
    for f in formats:
        if str(f).lower().lstrip(".") not in FORMATS + ("tif",):
            ck.err("formats", f"不支持「{f}」，可选：{'、'.join(FORMATS)}")
    formats = [str(f).lower().lstrip(".").replace("tif", "tiff").replace("tifff", "tiff") for f in formats]
    dpi = spec.get("dpi", P["dpi"])
    if not isinstance(dpi, (int, float)) or dpi < 72 or dpi > 2400:
        ck.err("dpi", f"dpi 写 300～1200 之间的数字，现在是「{dpi}」")
        dpi = P["dpi"]
    label_style = spec.get("label_style", P["label_style"])
    rename = spec.get("rename") or {}
    if not isinstance(rename, dict):
        ck.err("rename", "rename 写成 {\"原名\": \"新名\"}")
        rename = {}
    figs = spec.get("figures")
    if not isinstance(figs, list) or not figs:
        ck.err("figures", "至少要有一张图：\"figures\": [ { \"name\": …, \"panels\": [ … ] } ]")
        figs = []
    out = {"journal": jkey, "preset": P, "lang": lang, "font": font, "palette": pal, "formats": formats,
           "dpi": int(dpi), "rename": rename, "figures": [], "base": base}
    names = set()
    for fi, fig in enumerate(figs, 1):
        fw = f"第 {fi} 张图"
        if not isinstance(fig, dict):
            ck.err(fw, "每张图写成一组 { }")
            continue
        ck.keys(fw, fig, FIG_KEYS)
        name = str(fig.get("name") or f"图{fi}")
        if re.search(r'[\\/:*?"<>|]', name):
            ck.err(fw, f"图名「{name}」里不能有 \\ / : * ? \" < > | 这些字符")
        if name in names:
            ck.err(fw, f"图名「{name}」和前面的重复了")
        names.add(name)
        fw = f"图「{name}」"
        panels = fig.get("panels") or []
        if not panels:
            ck.err(fw, "panels 是空的，至少要有一个子图")
        widths = P["widths"]
        w = fig.get("width", "single" if len(panels) <= 1 else "double")
        alias = {"单栏": "single", "1.5栏": "onehalf", "一栏半": "onehalf", "双栏": "double", "通栏": "double"}
        w = alias.get(w, w)
        if isinstance(w, (int, float)):
            wmm = float(w)
        elif w in widths:
            wmm = widths[w]
        else:
            ck.err(fw, f"width 可选 {'、'.join(widths)}（{P['name']}：" +
                   "、".join(f"{k} {v} mm" for k, v in widths.items()) + "），或直接写毫米数")
            wmm = widths["single"]
        grid = parse_layout(ck, fw, fig.get("layout"), len(panels))
        rows, cols = len(grid), len(grid[0])
        h = fig.get("height")
        if h is None:
            h = min(P["max_height"], round(rows * (wmm / cols) * (0.78 if cols > 1 else 0.75)))
        elif not isinstance(h, (int, float)) or h <= 10:
            ck.err(fw, f"height 写毫米数，如 120，现在是「{h}」")
            h = 100
        F = {"name": name, "width_mm": wmm, "width_key": w, "height_mm": float(h), "layout": grid,
             "label_style": fig.get("label_style", label_style), "panels": []}
        if F["label_style"] not in LABEL_STYLES:
            ck.err(fw, f"label_style 可选：{'、'.join(LABEL_STYLES)}")
        for pi, p in enumerate(panels):
            pid = chr(ord("a") + pi)
            F["panels"].append(_panel(ck, f"{fw} 子图 {pid}", pid, p, out))
        out["figures"].append(F)
    if ck.errors:
        raise UserError("作图方案有 {} 处需要改：\n".format(len(ck.errors)) +
                        "\n".join(f"  {i}. {e}" for i, e in enumerate(ck.errors, 1)))
    return out


def _panel(ck, where, pid, p, out):
    if not isinstance(p, dict):
        ck.err(where, "每个子图写成一组 { }")
        return {}
    t = p.get("type")
    if t not in TYPES:
        ck.err(where, f"type 写「{t}」不认识，可选：" + "、".join(f"{k}（{v}）" for k, v in TYPES.items()))
        return {}
    allowed = COMMON + tuple(func_keys(t))
    ck.keys(where, p, allowed)
    df = ck.data(where, p)
    q = {"id": pid, "type": t, "data": p.get("data"), "sheet": p.get("sheet"), "args": {}, "finish": {},
         "load": {}, "compare": None, "reflines": []}
    for k in REQUIRED[t]:
        if k not in p:
            ck.err(where, f"{TYPES[t]}需要写 {k}（用哪一列）")
    for k in ("keep_marked", "where", "exclude"):
        if k in p:
            q["load"][k] = p[k]
    for i, e in enumerate(p.get("exclude") or []):
        if not isinstance(e, dict) or "row" not in e or not str(e.get("reason", "")).strip():
            ck.err(where, f"exclude 第 {i + 1} 项要写成 {{\"row\": \"编号或行号\", \"reason\": \"剔除理由\"}}，理由不能空")
    for k in func_keys(t):
        if k in p:
            v = p[k]
            if k in ENUMS:
                v = _enum(ck, where, k, v, ENUMS[k])
            q["args"][k] = v
    for k, v in SHOWN[t].items():
        q["args"].setdefault(k, v)
    for k in FINISH_KEYS:
        if k in p:
            v = p[k]
            if k in ("xscale", "yscale"):
                v = _enum(ck, where, k, v, ENUMS[k])
            if k in ("xlim", "ylim") and not (isinstance(v, list) and len(v) == 2):
                ck.err(where, f"{k} 写成 [最小值, 最大值]，如 [0, 25]；只限一头可以写 null，如 [0, null]")
            q["finish"][k] = v
    if t == "hist" and "ylabel" not in p:
        dens = q["args"].get("density")
        q["finish"]["ylabel"] = ("Density" if dens else "Count") if out["lang"] == "en" else ("密度" if dens else "频数")
    if df is not None:
        for k in COLUMN_KEYS:
            v = q["args"].get(k)
            if v is None:
                continue
            if isinstance(v, list):
                q["args"][k] = [ck.col(where, df, c, k) for c in v]
            else:
                q["args"][k] = ck.col(where, df, v, k)
        if "columns" in q["args"]:
            q["args"]["columns"] = [ck.col(where, df, c, "columns") for c in q["args"]["columns"]]
        if q["load"].get("where"):
            wh = {}
            for col, vals in q["load"]["where"].items():
                c = ck.col(where, df, col, "where")
                ck.values(where, df, c, vals if isinstance(vals, list) else [vals], "where")
                wh[c] = vals
            q["load"]["where"] = wh
        catcol = q["args"].get("x") if t in ("bar", "box", "violin") else q["args"].get("group")
        if q["args"].get("order") and catcol:
            ck.values(where, df, catcol, q["args"]["order"], "order")
        if q["args"].get("group_order") and q["args"].get("group"):
            ck.values(where, df, q["args"]["group"], q["args"]["group_order"], "group_order")
        if t == "bar" and q["args"].get("group") and "compare" in p:
            ck.err(where, "分组柱状图（写了 group）暂不支持 compare，请把要比较的两组单独画一个子图")
        if t == "bar" and q["args"].get("err_col") and "compare" in p:
            ck.err(where, "写了 err_col（数据已经是均值和误差）时没有原始数据，不能做 compare；请改用每个样本一行的原始数据")
        cmp_ = p.get("compare")
        if cmp_:
            if t not in ("bar", "box", "violin"):
                ck.err(where, "compare 只能用在柱状图、箱线图、小提琴图上")
            else:
                if isinstance(cmp_, list):
                    cmp_ = {"pairs": cmp_}
                ck.keys(where + " compare", cmp_, ("pairs", "test", "correction", "show"))
                pairs = cmp_.get("pairs") or []
                if not pairs or not all(isinstance(pr, list) and len(pr) == 2 for pr in pairs):
                    ck.err(where, "compare.pairs 写成 [[\"组1\", \"组2\"], [\"组1\", \"组3\"]]")
                    pairs = []
                ck.values(where, df, q["args"].get("x"), [v for pr in pairs for v in pr], "compare")
                c = {"pairs": [tuple(map(str, pr)) for pr in pairs]}
                for k, tbl in CMP_ENUMS.items():
                    if k in cmp_:
                        c[k] = _enum(ck, where, f"compare.{k}", cmp_[k], tbl)
                q["compare"] = c
    for r in p.get("reflines") or []:
        if not isinstance(r, dict) or not ({"x", "y"} & set(r)):
            ck.err(where, "reflines 每项写成 {\"x\": 12.7, \"text\": \"PbI$_2$\"} 或 {\"y\": 1}")
            continue
        ck.keys(where + " reflines", r, ("x", "y", "text", "style", "color"))
        q["reflines"].append(r)
    if t == "heatmap" and q["args"].get("cmap"):
        cm = q["args"]["cmap"]
        if cm not in matplotlib.colormaps:
            ck.err(where, f"cmap「{cm}」不认识{_suggest(cm, ['viridis', 'cividis', 'magma', 'RdBu_r', 'Blues'])}")
        elif cm in BAD_CMAPS:
            ck.err(where, f"cmap「{cm}」是彩虹色，色盲读者分不清，换成 viridis、cividis 或 RdBu_r（有正负时）")
    if "palette" in p:
        q["palette"] = p["palette"]
        if isinstance(p["palette"], str) and p["palette"] not in PALETTES and p["palette"] not in matplotlib.colormaps:
            ck.err(where, f"palette「{p['palette']}」不认识")
    return q


# ---- 生成脚本 ----

def figlib_source():
    s = (HERE / "figlib.py").read_text(encoding="utf-8")
    a = s.index("# ==== 作图函数（一般不需要改） ====")
    b = s.index("# ==== 作图函数结束 ====") + len("# ==== 作图函数结束 ====")
    return s[a:b]


def lit(v):
    if isinstance(v, list):
        return "[" + ", ".join(lit(x) for x in v) + "]"
    if isinstance(v, tuple):
        return "(" + ", ".join(lit(x) for x in v) + ("," if len(v) == 1 else "") + ")"
    if isinstance(v, dict):
        return "{" + ", ".join(f"{lit(k)}: {lit(x)}" for k, x in v.items()) + "}"
    return repr(v)


def _n_series(q):
    a = q["args"]
    if q["type"] == "line" and isinstance(a.get("y"), list) and not a.get("group"):
        return len(a["y"])
    return 8


def render(R, F, name, rel_cmd):
    P = R["preset"]
    pal = R["palette"]
    colors = palette_colors(pal, 8) if isinstance(pal, (str, list)) else pal
    L = [
        "# -*- coding: utf-8 -*-",
        f'"""{name}：绘图脚本（「出版级数据图」生成，{date.today().isoformat()}）',
        "",
        "想调整就改下面「设置」里的数字和文字，保存后运行（会重新做出图检查、写作图记录）：",
        f"    {rel_cmd}",
        "也可以用装了 matplotlib、pandas、scipy 的 Python 直接运行本文件。",
        "图会重新生成在同一个文件夹里（覆盖同名文件），终端会打印每组的 n、均值和检验结果。",
        '"""',
        "from pathlib import Path",
        "",
        "# ==== 设置（可以改） ====",
        "HERE = Path(__file__).resolve().parent",
        f"NAME = {lit(name)}",
        f"WIDTH_MM, HEIGHT_MM = {F['width_mm']:g}, {F['height_mm']:g}"
        f"  # {P['name']}：" + "、".join(f"{k} {v} mm" for k, v in P["widths"].items()),
        f"DPI = {R['dpi']}",
        f"FORMATS = {lit(R['formats'])}",
        f"FONT = dict(latin={lit(R['font']['latin'])}, cjk={lit(R['font']['cjk'])}, size={R['font']['size']:g}, "
        f"line_width={R['font']['line_width']:g}, axis_width={R['font']['axis_width']:g}, "
        f"ticks={lit(R['font']['ticks'])}, frame={lit(R['font']['frame'])})",
        f"PALETTE = {lit(colors)}  # {pal if isinstance(pal, str) else '自定义'}",
        f"RENAME = {lit(R['rename'])}  # 图上显示的名字：{{\"数据里的名字\": \"图上的名字\"}}",
        f"LABEL_STYLE = {lit(F['label_style'])}  # 子图编号：a、A、(a)、(A)、none",
        f"LABEL_SIZE = {P['label_size']:g}",
        f"LABEL_BOLD = {P['label_bold']!r}",
        f"LAYOUT = {lit(F['layout'])}",
        "",
        "",
        "def build():",
        "    setup(**FONT, palette=PALETTE)",
        "    fig, axd = plt.subplot_mosaic(LAYOUT, figsize=(mm(WIDTH_MM), mm(HEIGHT_MM)), layout=\"constrained\",",
        "                                  empty_sentinel=\".\")",
    ]
    for q in F["panels"]:
        pid = q["id"]
        t = q["type"]
        L.append("")
        desc = q["args"].get("y") or q["args"].get("value") or ""
        L.append(f"    # 子图 {pid}：{TYPES[t]}" + (f"，{desc}" if isinstance(desc, str) and desc else ""))
        L.append(f"    ax = axd[{lit(pid)}]")
        largs = "".join(f", {k}={lit(v)}" for k, v in q["load"].items())
        if q.get("sheet"):
            largs = f", sheet={lit(q['sheet'])}" + largs
        L.append(f"    df = load(HERE / {lit(q['data'])}, {lit(pid)}{largs})")
        a = dict(q["args"])
        pos = [f"{lit(a.pop(k))}" for k in REQUIRED[t]]
        if t == "violin":
            a["kind"] = "violin"
        if "palette" in q:
            a.setdefault("colors", palette_colors(q["palette"], _n_series(q)))
        if R["rename"] and "rename" in func_keys(t):
            a.setdefault("rename", "__RENAME__")
        kw = ", ".join(f"{k}={'RENAME' if v == '__RENAME__' else lit(v)}" for k, v in a.items())
        fn = "box" if t == "violin" else t
        head = f"    {fn}(ax, df, " + "".join(f"{v}, " for v in pos) + f"{lit(pid)}"
        L.append(head + (f", {kw})" if kw else ")"))
        fin = ", ".join(f"{k}={lit(v)}" for k, v in q["finish"].items())
        L.append(f"    finish(ax, {lit(pid)}" + (f", {fin})" if fin else ")"))
        for r in q["reflines"]:
            L.append(f"    refline(ax, {lit(pid)}, " + ", ".join(f"{k}={lit(v)}" for k, v in r.items()) + ")")
        if q["compare"]:
            c = dict(q["compare"])
            pairs = c.pop("pairs")
            extra = "".join(f", {k}={lit(v)}" for k, v in c.items())
            L.append(f"    compare(ax, {lit(pid)}, {lit(pairs)}{extra})")
    L += [
        "",
        "    panel_labels(fig, axd, LABEL_STYLE, size=LABEL_SIZE, bold=LABEL_BOLD)",
        "    return fig, axd",
        "",
        "",
        figlib_source(),
        "",
        "",
        'if __name__ == "__main__":',
        "    fig, axd = build()",
        "    for f in save(fig, HERE, NAME, FORMATS, DPI):",
        "        print(\"已保存：\", f.name)",
        "    print_record()",
        "",
    ]
    return "\n".join(L)
