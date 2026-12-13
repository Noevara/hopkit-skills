"""inspect：读懂数据，列出需要确认的地方，写出作图方案草稿。"""
import json
import os
import re
from pathlib import Path

import numpy as np
import pandas as pd

import figlib

DATA_EXT = (".csv", ".xlsx", ".xlsm", ".txt", ".tsv")
UNIT_FIX = [(r"\(mA/cm2\)|\(mA/cm\^2\)|\(mA cm-2\)", "(mA cm$^{-2}$)"), (r"\(mW/cm2\)", "(mW cm$^{-2}$)"),
            (r"cm2", "cm$^{2}$"), (r"cm-1", "cm$^{-1}$"), (r"2θ|2theta|2-theta", "2$\\theta$"),
            (r"\(°C\)|\(℃\)", "(°C)")]
X_HINTS = [(r"2θ|2theta|衍射角", "XRD"), (r"电压|Voltage|^V\b", "J-V"), (r"波长|Wavelength|nm", "光谱"),
           (r"拉曼|Raman|波数|cm-1", "光谱"), (r"时间|Time|\(h\)|\(min\)|\(s\)|天|day", "随时间变化"),
           (r"温度|Temp", "随温度变化")]
METRIC_HINT = r"PCE|效率|产率|Yield|浓度|含量|强度|得分|Score|活性|容量"


def pretty_label(col):
    s = figlib._pretty(col)
    for pat, rep in UNIT_FIX:
        s = re.sub(pat, lambda m, r=rep: r, s)
    return s


def _numeric(s):
    v = pd.to_numeric(s.map(lambda x: str(x).replace(",", "").strip() if isinstance(x, str) else x), errors="coerce")
    blank = s.isna() | (s.astype(str).str.strip() == "")
    return v, blank


def _files(path):
    p = Path(path)
    if p.is_file():
        return [p]
    return sorted(q for q in p.rglob("*") if q.suffix.lower() in DATA_EXT and not q.name.startswith(("~$", "."))
                  and "数据图_" not in str(q.parent))


def _sheets(p):
    if p.suffix.lower() in (".xlsx", ".xlsm"):
        import openpyxl
        return openpyxl.load_workbook(p, read_only=True).sheetnames
    return [None]


def _runs(df, idx):
    out = []
    for i in idx:
        if out and df.index.get_loc(i) == df.index.get_loc(out[-1][-1]) + 1:
            out[-1].append(i)
        else:
            out.append([i])
    return out


def analyse(df):
    """返回列信息、结构判断和需要确认的事项。"""
    cols = [c for c in df.columns if c != "_行号"]
    note = next((c for c in cols if c.lower() in figlib.NOTE_COLS or c in figlib.NOTE_COLS), None)
    idc = figlib._id_col(df)
    info, issues = [], []
    marked = set()
    if note:
        for i in df.index:
            v = str(df.at[i, note] or "").strip()
            if v and v != "nan":
                if any(w in v for w in figlib.EXCLUDE_WORDS):
                    marked.add(i)
                    issues.append(("备注剔除", figlib.row_name(df, i), f"备注「{v}」，作图时自动不计入"))
                else:
                    issues.append(("备注说明", figlib.row_name(df, i), f"备注「{v}」，不会自动剔除，请确认这一行能否使用"))
    nums = {}
    for c in cols:
        if c in (note, idc):
            info.append({"列": c, "类型": "备注" if c == note else "编号", "说明": ""})
            continue
        v, blank = _numeric(df[c])
        filled = (~blank).sum()
        ratio = v.notna().sum() / filled if filled else 0
        if filled and ratio >= 0.8:
            nums[c] = v
            bad = [i for i in df.index if not blank[i] and pd.isna(v[i])]
            miss = [i for i in df.index if blank[i] and i not in marked]
            for run in _runs(df, miss):
                if len(run) == 1:
                    issues.append(("缺失", figlib.row_name(df, run[0]), f"「{c}」是空的，这个值不画"))
                else:
                    issues.append(("缺失", f"第 {df.at[run[0], '_行号']}–{df.at[run[-1], '_行号']} 行",
                                   f"「{c}」连续 {len(run)} 个空白，这些点不画（曲线末端没测到时属正常）"))
            for i in bad:
                issues.append(("非数字", figlib.row_name(df, i), f"「{c}」写的是「{df.at[i, c]}」，不是数字，这个值不画"))
            vv = v.drop(index=list(marked), errors="ignore").dropna()
            info.append({"列": c, "类型": "数值", "说明": f"{vv.min():.4g} ～ {vv.max():.4g}，{v.notna().sum()} 个值"
                         + (f"，空白 {int(blank.sum())}" if blank.sum() else "")})
        else:
            vals = list(dict.fromkeys(df[c].dropna().astype(str)))
            kind = "分组" if 1 < len(vals) <= max(20, len(df) // 3) and len(vals) < len(df) else "文字"
            info.append({"列": c, "类型": kind, "说明": f"{len(vals)} 种：" + "、".join(vals[:12]) + ("…" if len(vals) > 12 else ""),
                         "values": vals})
    groups = [d for d in info if d["类型"] == "分组"]
    gcol = groups[0]["列"] if groups else None
    for c, v in nums.items():
        vv = v.drop(index=list(marked), errors="ignore")
        pos, neg = (vv > 0).sum(), (vv < 0).sum()
        signed = set()
        if pos >= 5 and 0 < neg <= max(1, 0.1 * (pos + neg)):
            for i in vv[vv < 0].index:
                signed.add(i)
                issues.append(("符号", figlib.row_name(df, i), f"「{c}」= {vv[i]:g}，这一列其他值都是正数，"
                               "可能是仪器的符号约定或录入错误"))
        elif neg >= 5 and 0 < pos <= max(1, 0.1 * (pos + neg)):
            for i in vv[vv > 0].index:
                signed.add(i)
                issues.append(("符号", figlib.row_name(df, i), f"「{c}」= {vv[i]:g}，这一列其他值都是负数"))
        parts = [(None, vv)] if not gcol else [(g, vv[df[gcol].astype(str) == g]) for g in
                                                dict.fromkeys(df[gcol].dropna().astype(str))]
        if len(vv.dropna()) > 40 and not gcol:
            continue
        for g, s in parts:
            s = s.dropna()
            if len(s) < 4:
                continue
            med = s.median()
            mad = (s - med).abs().median()
            if mad == 0:
                continue
            z = 0.6745 * (s - med) / mad
            far = (s - med).abs() > 0.1 * abs(med) if med else z.abs() > 0
            for i in z[(z.abs() > 3.5) & far].index:
                if i in signed:
                    continue
                issues.append(("离群", figlib.row_name(df, i),
                               f"「{c}」= {s[i]:g}，明显偏离{('「' + g + '」组') if g else '其他值'}（中位数 {med:.4g}）：请核对原始记录，"
                               "是录入错误就改数据，确实要剔除就写进 exclude 并注明理由；不确认就保留"))
    if idc is None:
        for c in cols:
            if (re.search(r"编号|样品|器件|ID|Sample", c) and df[c].duplicated().any()
                    and df[c].nunique() >= 0.8 * df[c].notna().sum()):
                d = df[c][df[c].duplicated(keep=False)].dropna().astype(str).unique()
                issues.append(("重复", "—", f"「{c}」有重复的编号：{'、'.join(d[:8])}"))
    shape = guess_shape(df, cols, nums, info, note, idc, gcol)
    return {"cols": info, "issues": issues, "shape": shape, "note": note, "id": idc, "group": gcol, "nums": list(nums)}


def guess_shape(df, cols, nums, info, note, idc, gcol):
    num_cols = [c for c in cols if c in nums]
    cats = [d["列"] for d in info if d["类型"] == "分组"]
    first = cols[0] if cols else None
    if first in nums and len(num_cols) >= 2 and len(num_cols) == len([c for c in cols if c not in (note, idc)]):
        x = nums[first].dropna()
        mono = x.is_monotonic_increasing or x.is_monotonic_decreasing
        if len(df) >= 15 and mono:
            hint = next((h for p, h in X_HINTS if re.search(p, first, re.I)), "曲线")
            return {"kind": "宽表曲线", "x": first, "y": num_cols[1:], "hint": hint,
                    "text": f"宽表：第一列「{first}」是横轴，其余 {len(num_cols) - 1} 列各是一条曲线（{hint}）"}
        return {"kind": "矩阵", "index": first, "columns": num_cols[1:],
                "text": f"矩阵：行是「{first}」，列是 {'、'.join(num_cols[1:])}，适合画热图"}
    if first not in nums and len(num_cols) >= 2 and len(df) <= 30 and df[first].is_unique and not cats[1:]:
        return {"kind": "矩阵", "index": first, "columns": num_cols,
                "text": f"矩阵：行是「{first}」，列是 {'、'.join(num_cols)}，适合画热图"}
    if gcol and num_cols:
        xnum = next((c for c in num_cols if df[c].duplicated().any() and nums[c].nunique() >= 5
                     and re.search(r"时间|Time|温度|浓度|电压|波长|天|h\)", c, re.I)), None)
        rep = next((c for c in cats if c != gcol and df[c].nunique() > df[gcol].nunique()), None)
        if xnum:
            ys = [c for c in num_cols if c != xnum]
            return {"kind": "长表曲线", "x": xnum, "y": ys[0] if ys else None, "group": gcol, "replicate": rep,
                    "text": f"长表：「{xnum}」是横轴，「{gcol}」分组" + (f"，每组有多个「{rep}」重复（画均值 ± 误差）" if rep else "")}
        sizes = df[gcol].value_counts()
        metric = next((c for c in num_cols if re.search(METRIC_HINT, c, re.I)), num_cols[-1])
        return {"kind": "分组数据", "x": gcol, "y": metric, "metrics": num_cols,
                "text": f"分组数据：「{gcol}」分 {len(sizes)} 组（每组 {sizes.min() if sizes.min() == sizes.max() else f'{sizes.min()}～{sizes.max()}'} 行），"
                        f"数值列 {'、'.join(num_cols)}"}
    if len(num_cols) >= 2:
        return {"kind": "成对数值", "x": num_cols[0], "y": num_cols[1],
                "text": f"数值表：可以画任意两列的散点（如「{num_cols[0]}」对「{num_cols[1]}」）"}
    return {"kind": "其他", "text": "没认出结构，请告诉 Codex 想画哪几列"}


def draft_panel(rel, sheet, a):
    s = a["shape"]
    base = {"data": rel}
    if sheet:
        base["sheet"] = sheet
    k = s["kind"]
    if k == "分组数据":
        p = {"type": "bar", **base, "x": s["x"], "y": s["y"], "error": "sd",
             "ylabel": pretty_label(s["y"])}
        return p
    if k == "宽表曲线":
        p = {"type": "line", **base, "x": s["x"], "y": s["y"], "xlabel": pretty_label(s["x"])}
        if s["hint"] == "XRD":
            p.update(normalize="max", offset="auto", labels="inline", ylabel="Intensity (a.u.)")
        elif s["hint"] in ("光谱",):
            p.update(ylabel="Intensity (a.u.)")
        return p
    if k == "长表曲线":
        p = {"type": "line", **base, "x": s["x"], "y": s["y"], "group": s["group"],
             "xlabel": pretty_label(s["x"]), "ylabel": pretty_label(s["y"])}
        if s.get("replicate"):
            p.update(replicate=s["replicate"], error="sd")
        return p
    if k == "矩阵":
        return {"type": "heatmap", **base, "index": s["index"], "columns": s["columns"], "decimals": 2,
                "ylabel": pretty_label(s["index"])}
    if k == "成对数值":
        return {"type": "scatter", **base, "x": s["x"], "y": s["y"], "fit": "linear",
                "xlabel": pretty_label(s["x"]), "ylabel": pretty_label(s["y"])}
    return None


def inspect(path, out=None):
    src = Path(path).expanduser().resolve()
    if not src.exists():
        raise FileNotFoundError(src)
    files = _files(src)
    if not files:
        raise ValueError(f"「{src.name}」里没有 CSV 或 Excel 文件")
    out = Path(out).expanduser().resolve() if out else src.parent / f"数据图_{src.stem}"
    out.mkdir(parents=True, exist_ok=True)
    md = [f"# 数据概览：{src.name}", "",
          "作图前请先看「需要你确认」。程序**不会自动删除任何数据**：备注里写了剔除的行作图时不计入，"
          "其他可疑的值都保留，由你决定。", ""]
    todo, panels, rename_cands, summary = [], [], [], []
    for f in files:
        for sh in _sheets(f):
            try:
                df = figlib._read(f, sh)
            except Exception as e:
                todo.append(f"- {f.name}：读不了（{e}）")
                continue
            name = f.name + (f"｜{sh}" if sh and len(_sheets(f)) > 1 else "")
            a = analyse(df)
            rel = os.path.relpath(f, out).replace(os.sep, "/")
            summary.append(f"| {name} | {len(df)} 行 × {len(df.columns) - 1} 列 | {a['shape']['text']} |")
            md += [f"## {name}", "", f"- 文件：`{rel}`（相对本文件夹）",
                   f"- 结构：{a['shape']['text']}"]
            if a["id"]:
                md.append(f"- 编号列：「{a['id']}」（剔除、核对都按编号说）")
            md += ["", "| 列 | 类型 | 内容 |", "|---|---|---|"]
            md += [f"| {d['列']} | {d['类型']} | {d['说明']} |" for d in a["cols"]]
            md.append("")
            if a["issues"]:
                md += ["**需要你确认：**", ""]
                for kind, row, msg in a["issues"]:
                    md.append(f"- [{kind}] {row}：{msg}")
                    if kind != "备注剔除":
                        todo.append(f"- {name} {row}：{msg}")
                md.append("")
            p = draft_panel(rel, sh if sh and len(_sheets(f)) > 1 else None, a)
            if p:
                panels.append((f, sh, p))
                shown = []
                for k in ("x", "group") if p["type"] in ("bar", "box") else ("group",):
                    if p.get(k) in df.columns:
                        shown += list(dict.fromkeys(df[p[k]].dropna().astype(str)))
                if p["type"] == "line" and isinstance(p.get("y"), list):
                    shown += p["y"]
                if p["type"] == "heatmap":
                    shown += p["columns"]
                rename_cands += [v for v in shown if re.search(r"[一-鿿]", v)]
    head = ["| 文件 | 大小 | 结构 |", "|---|---|---|"] + summary + [""]
    md[4:4] = head
    if todo:
        md[4:4] = ["## 需要你确认（汇总）", ""] + todo + [""]
    else:
        md[4:4] = ["## 需要你确认", "", "没有发现缺失、符号异常或明显离群的值。", ""]
    rename_cands = list(dict.fromkeys(rename_cands))
    if rename_cands:
        md += ["## 投英文期刊时", "",
               "图上不能有中文。下面这些组名需要在作图方案的 `rename` 里写英文名：" + "、".join(f"「{v}」" for v in rename_cands),
               "坐标轴标题用每个子图的 `xlabel`、`ylabel` 写英文。", ""]
    md += ["## 下一步", "",
           "1. 告诉 Codex：投哪个期刊（或学位论文、组会 PPT）、要哪几张图、每张图放哪些子图；",
           "2. Codex 改好 `作图方案.json` 后运行 plot，生成 TIFF / PDF / SVG 和可以自己改的绘图脚本。", ""]
    (out / "数据概览.md").write_text("\n".join(md), encoding="utf-8")

    figs = []
    for f, sh, p in panels:
        nm = re.sub(r'[\\/:*?"<>|\s]', "_", f.stem + (f"_{sh}" if sh and len(_sheets(f)) > 1 else ""))
        figs.append({"name": f"图_{nm}", "width": "single", "panels": [p]})
    spec = {"说明": "inspect 生成的草稿：每个数据文件先给了一个子图。按需要合并成多子图、改图类型、写英文标签；"
                  "journal 必须选好才能出图。写法见技能目录 references/spec_format.md",
            "journal": "待定", "lang": "en", "palette": "okabe-ito",
            "rename": {v: v for v in rename_cands}, "figures": figs}
    target = out / "作图方案.json"
    if target.exists():
        target = out / "作图方案_草稿.json"
    target.write_text(json.dumps(spec, ensure_ascii=False, indent=2), encoding="utf-8")
    return out, target, todo, len(files)
