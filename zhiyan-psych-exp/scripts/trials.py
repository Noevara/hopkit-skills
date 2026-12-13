"""读取实验数据、按被试和条件整理、反应时清洗。

两种数据：
  trial：每行一个试次（E-Prime、PsychoPy、jsPsych 等导出的原始数据），先清洗再按被试 × 条件求平均；
  wide：每行一个被试，每个条件一列（已经整理好的均值）。
"""
from __future__ import annotations

import difflib
import itertools
import re
from dataclasses import dataclass, field
from pathlib import Path

import numpy as np
import pandas as pd


class UserError(Exception):
    """给用户看的错误：说明哪里不对、怎么改。"""


MISSING = {"", "nan", "NaN", "None", "NULL", "null", "N/A", "NA", "?", "-"}
ACC_TRUE = {"1", "1.0", "true", "t", "yes", "y", "correct", "right", "hit", "正确", "对", "是", "√"}
ACC_FALSE = {"0", "0.0", "false", "f", "no", "n", "incorrect", "wrong", "error", "miss", "错误", "错", "否", "×"}
DV_LABEL = {"rt": "反应时", "acc": "正确率", "ies": "反应效率（IES）"}
DV_UNIT = {"rt": "ms", "acc": "", "ies": "ms"}


# ======================================================================
# 读文件、找列
# ======================================================================

def read_table(path: Path, sheet: str | None = None) -> pd.DataFrame:
    path = Path(path)
    if not path.exists():
        raise UserError(f"找不到数据文件：{path}")
    suf = path.suffix.lower()
    if suf in (".xlsx", ".xlsm"):
        try:
            df = pd.read_excel(path, sheet_name=sheet or 0, dtype=object)
        except ValueError as e:
            names = pd.ExcelFile(path).sheet_names
            raise UserError(f"Excel 里没有工作表「{sheet}」，现有：{'、'.join(names)}") from e
    elif suf in (".csv", ".txt", ".tsv", ".dat"):
        df = None
        for enc in ("utf-8-sig", "gb18030", "utf-16"):
            try:
                df = pd.read_csv(path, dtype=object, encoding=enc, sep=None, engine="python")
                break
            except (UnicodeDecodeError, UnicodeError):
                continue
        if df is None:
            raise UserError(f"{path.name} 的编码无法识别，请在 Excel 里另存为 .xlsx 再试")
    elif suf == ".xls":
        raise UserError("不支持旧版 .xls，请在 Excel 里另存为 .xlsx")
    elif suf == ".sav":
        raise UserError("不支持 SPSS 的 .sav 文件，请在 SPSS 里导出为 Excel（文件 → 导出 → Excel）")
    elif suf in (".edat2", ".edat3", ".edat"):
        raise UserError("E-Prime 的 .edat 文件要先在 E-DataAid 里导出（File → Export → Excel 或 StatView/SPSS 文本），再用导出的文件")
    elif suf == ".psydat":
        raise UserError("PsychoPy 的 .psydat 请改用同一次实验生成的 .csv 文件（data 文件夹里同名的 .csv）")
    else:
        raise UserError(f"不支持 {suf} 文件，请用 .xlsx / .csv")
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how="all")
    for c in df.columns:
        df[c] = df[c].map(lambda v: v.strip() if isinstance(v, str) else v)
    return df.reset_index(drop=True)


def read_many(paths: list[Path], sheet=None) -> pd.DataFrame:
    """一个被试一个文件时合并成一张表，加一列「来源文件」。"""
    frames = []
    for p in paths:
        d = read_table(p, sheet)
        d.insert(0, "来源文件", p.name)
        frames.append(d)
    return pd.concat(frames, ignore_index=True, sort=False)


def code_of(i: int) -> str:
    return f"V{i + 1}"


def resolve(df: pd.DataFrame, ref, what: str = "列") -> str:
    """按「完整列名」「V 编号」「唯一包含的文字」三种方式找列。"""
    ref = str(ref).strip()
    cols = list(df.columns)
    if ref in cols:
        return ref
    m = re.fullmatch(r"[Vv](\d+)", ref)
    if m and 1 <= int(m.group(1)) <= len(cols):
        return cols[int(m.group(1)) - 1]
    low = [c for c in cols if c.lower() == ref.lower()]
    if len(low) == 1:
        return low[0]
    hits = [c for c in cols if ref in c]
    if len(hits) == 1:
        return hits[0]
    if len(hits) > 1:
        raise UserError(f"「{ref}」同时匹配到多个{what}：{'；'.join(hits[:6])}。请写完整列名或 V 编号")
    near = difflib.get_close_matches(ref, cols, n=5, cutoff=0.3)
    tip = f"最接近的是：{'；'.join(near)}" if near else "请对照「数据概览.md」里的列名或 V 编号"
    raise UserError(f"数据里没有「{ref}」这一{what}。{tip}")


def missing(v) -> bool:
    if v is None:
        return True
    if isinstance(v, float) and np.isnan(v):
        return True
    return str(v).strip() in MISSING


def key(v) -> str:
    """条件取值统一成文字比较：1 和 1.0 算同一个。"""
    if missing(v):
        return ""
    if isinstance(v, (float, np.floating)) and float(v).is_integer():
        return str(int(v))
    t = str(v).strip()
    if re.fullmatch(r"-?\d+\.0+", t):
        t = t.split(".")[0]
    return t


def to_num(v):
    if missing(v):
        return np.nan
    if isinstance(v, (int, float, np.integer, np.floating)):
        return float(v)
    try:
        return float(str(v).strip().replace(",", ""))
    except ValueError:
        return None


def to_acc(s: pd.Series, name: str) -> pd.Series:
    out, bad = [], set()
    for v in s:
        if missing(v):
            out.append(np.nan)
            continue
        t = key(v).lower()
        if t in ACC_TRUE:
            out.append(1.0)
        elif t in ACC_FALSE:
            out.append(0.0)
        else:
            bad.add(str(v))
            out.append(np.nan)
    if bad:
        raise UserError(f"正确率列「{name}」里有认不出的取值：{'、'.join(sorted(bad)[:6])}。"
                        "正确写 1 / 正确 / correct，错误写 0 / 错误 / incorrect；如果这一列不是对错，请换一列")
    return pd.Series(out, index=s.index)


# ======================================================================
# 设计
# ======================================================================

@dataclass
class Factor:
    name: str
    column: str | None
    raw: list[str]        # 数据里的取值（统一成文字）
    labels: list[str]     # 报告里的名称

    @property
    def k(self):
        return len(self.labels)


def _levels(spec_levels, name, where) -> tuple[list[str], list[str]]:
    if isinstance(spec_levels, dict):
        raw = [key(k) for k in spec_levels]
        lab = [str(v) for v in spec_levels.values()]
    elif isinstance(spec_levels, list):
        raw = [key(k) for k in spec_levels]
        lab = [str(k) for k in spec_levels]
    else:
        raise UserError(f"{where}「{name}」的 levels 要写成列表 [\"水平1\", \"水平2\"]，或 {{\"数据里的值\": \"报告里的名称\"}}")
    if len(raw) < 2:
        raise UserError(f"{where}「{name}」至少要有 2 个水平")
    if len(set(raw)) < len(raw) or len(set(lab)) < len(lab):
        raise UserError(f"{where}「{name}」的水平有重复")
    return raw, lab


def factors(df: pd.DataFrame, spec: dict, kind: str, need_column: bool) -> list[Factor]:
    where = "被试内因素" if kind == "within" else "被试间因素"
    out = []
    for name, f in (spec.get(kind) or {}).items():
        if isinstance(f, list):
            f = {"levels": f}
        if not isinstance(f, dict):
            raise UserError(f"{where}「{name}」要写成 {{\"column\": \"列名\", \"levels\": [...]}}")
        bad = [k for k in f if not str(k).startswith("_") and k not in ("column", "levels")]
        if bad:
            raise UserError(f"{where}「{name}」里有不认识的字段：{'、'.join(bad)}。可用：column、levels")
        col = None
        if need_column or f.get("column"):
            if not f.get("column"):
                raise UserError(f"{where}「{name}」要写 column（条件写在哪一列）")
            col = resolve(df, f["column"])
        if "levels" not in f:
            if col is None:
                raise UserError(f"{where}「{name}」要写 levels")
            vals = sorted({key(v) for v in df[col] if not missing(v)})
            raise UserError(f"{where}「{name}」要写 levels（按报告里想要的顺序）。「{col}」这一列现有：{'、'.join(vals[:12])}")
        raw, lab = _levels(f["levels"], name, where)
        out.append(Factor(name, col, raw, lab))
    return out


# ======================================================================
# 清洗与整理
# ======================================================================

@dataclass
class Data:
    fmt: str
    subject: str
    within: list[Factor]
    between: list[Factor]
    cells: list[tuple]                       # 被试内条件组合（标签），第一个因素变化最慢
    wide: dict[str, pd.DataFrame]            # 指标 → 被试 × 条件（列名为「水平1 / 水平2」）
    subjects: pd.DataFrame                   # 每个被试一行：编号、分组、试次、正确率、剔除原因
    trials: pd.DataFrame | None = None       # 试次数据，多一列「剔除原因」
    log: list[str] = field(default_factory=list)
    trial_steps: list[dict] = field(default_factory=list)
    subject_steps: list[dict] = field(default_factory=list)
    settings: dict = field(default_factory=dict)
    dv_label: dict = field(default_factory=dict)
    dv_unit: dict = field(default_factory=dict)

    @property
    def ids(self):
        return list(self.subjects.loc[self.subjects["剔除原因"] == "", "被试"])

    def group_of(self, name: str) -> list[str]:
        s = self.subjects.set_index("被试")
        return [s.at[i, name] for i in self.ids]


def cell_name(cell: tuple) -> str:
    return " / ".join(cell) if cell else "全部"


def _cells(within: list[Factor]) -> list[tuple]:
    return list(itertools.product(*[f.labels for f in within])) if within else [()]


def _map_levels(df, f: Factor, where: str) -> pd.Series:
    vals = df[f.column].map(key)
    idx = dict(zip(f.raw, f.labels))
    bad = sorted({v for v in vals.unique() if v not in idx and v != ""})
    if bad:
        raise UserError(f"{where}「{f.name}」的列「{f.column}」里有 levels 没写到的取值：{'、'.join(bad[:8])}。"
                        "如果这些是填充试次、练习或别的条件，用 trials.drop 去掉；否则把它们写进 levels")
    return vals.map(lambda v: idx.get(v, ""))


def _between_table(df, subj: str, between: list[Factor]) -> pd.DataFrame:
    rows = {}
    for f in between:
        lab = _map_levels(df, f, "被试间因素")
        g = pd.DataFrame({"s": df[subj], "v": lab})
        g = g[g["v"] != ""]
        per = g.groupby("s")["v"].agg(lambda x: sorted(set(x)))
        mixed = [s for s, v in per.items() if len(v) > 1]
        if mixed:
            raise UserError(f"被试间因素「{f.name}」在同一个被试身上出现了不同取值（如被试 {mixed[0]}：{'、'.join(per[mixed[0]])}）。"
                            "被试间因素每个被试只能有一个水平；如果它其实是被试内条件，请写到 within 里")
        rows[f.name] = per.map(lambda v: v[0])
    return pd.DataFrame(rows)


def build(df: pd.DataFrame, spec: dict) -> Data:
    fmt = spec.get("format", "trial")
    if fmt not in ("trial", "wide"):
        raise UserError("format 只能是 trial（每行一个试次）或 wide（每行一个被试）")
    if not spec.get("subject"):
        raise UserError("要写 subject（被试编号在哪一列）")
    subj = resolve(df, spec["subject"])
    df = df[~df[subj].map(missing)].copy()
    df[subj] = df[subj].map(key)
    within = factors(df, spec, "within", need_column=(fmt == "trial"))
    between = factors(df, spec, "between", need_column=True)
    names = [f.name for f in within + between]
    if len(set(names)) < len(names):
        raise UserError("被试内因素和被试间因素的名称有重复")
    for n in names:
        if re.search(r"[×/]", n):
            raise UserError(f"因素名「{n}」里不要用 × 或 /")
    if len(within) > 3 or len(between) > 2:
        raise UserError("最多 3 个被试内因素、2 个被试间因素")
    return (_build_trial if fmt == "trial" else _build_wide)(df, spec, subj, within, between)


def _build_wide(df, spec, subj, within, between) -> Data:
    cells = _cells(within)
    cs = spec.get("cells")
    if not isinstance(cs, dict) or not cs:
        raise UserError("format 为 wide 时要写 cells：{\"指标名\": [各条件的列，按第一个被试内因素变化最慢的顺序]}")
    if df[subj].duplicated().any():
        dup = df.loc[df[subj].duplicated(), subj].iloc[0]
        raise UserError(f"format 为 wide 时每个被试只能有一行，但被试 {dup} 出现了不止一次。"
                        "如果是每行一个试次的原始数据，请把 format 改成 trial")
    bt = _between_table(df, subj, between) if between else pd.DataFrame(index=df[subj])
    wide, log = {}, []
    for dv, cols in cs.items():
        if isinstance(cols, str):
            cols = [cols]
        if len(cols) != len(cells):
            lay = "；".join(cell_name(c) for c in cells)
            raise UserError(f"cells 的「{dv}」写了 {len(cols)} 列，但被试内条件有 {len(cells)} 个（顺序：{lay}）")
        real = [resolve(df, c) for c in cols]
        vals = pd.DataFrame({cell_name(c): df[r].map(to_num).values for c, r in zip(cells, real)}, index=df[subj].values)
        bad = [(r, v) for r in real for v in df[r] if to_num(v) is None]
        if bad:
            raise UserError(f"「{bad[0][0]}」里有不是数字的内容：{bad[0][1]}")
        wide[dv] = vals.astype(float)
        log.append(f"{dv}：" + "；".join(f"{cell_name(c)} ← {r}" for c, r in zip(cells, real)))
    subs = pd.DataFrame({"被试": df[subj].values})
    for f in between:
        subs[f.name] = subs["被试"].map(bt[f.name]).fillna("")
    reason = []
    for _, r in subs.iterrows():
        why = ""
        for f in between:
            if r[f.name] == "":
                why = f"「{f.name}」没有取值"
        miss = [dv for dv, w in wide.items() if w.loc[r["被试"]].isna().any()]
        if not why and miss:
            why = f"{'、'.join(miss)} 有空的条件"
        reason.append(why)
    subs["剔除原因"] = reason
    steps: list = []
    _manual_exclude(subs, spec, steps)
    d = Data("wide", subj, within, between, cells, wide, subs, None, log, [], steps)
    d.dv_label = {dv: DV_LABEL.get(dv, dv) for dv in wide}
    d.dv_unit = {dv: (spec.get("units") or {}).get(dv, DV_UNIT.get(dv, "")) for dv in wide}
    return d


CLEAN_KEYS = {"rt_min", "rt_max", "sd", "sd_by", "drop_errors", "min_accuracy", "max_trial_loss", "stat"}


def _build_trial(df, spec, subj, within, between) -> Data:
    log, tsteps, ssteps = [], [], []
    cl = spec.get("cleaning") or {}
    bad = [k for k in cl if not str(k).startswith("_") and k not in CLEAN_KEYS]
    if bad:
        raise UserError(f"cleaning 里有不认识的字段：{'、'.join(bad)}。可用：{'、'.join(sorted(CLEAN_KEYS))}")
    n_raw = len(df)
    # 1. 去掉练习、填充等不分析的试次
    tr = spec.get("trials") or {}
    for i, rule in enumerate(tr.get("drop") or []):
        if not isinstance(rule, dict) or "column" not in rule or "values" not in rule:
            raise UserError(f"trials.drop 第 {i + 1} 条要写成 {{\"column\": \"列名\", \"values\": [\"练习\"]}}")
        c = resolve(df, rule["column"])
        vals = {key(v) for v in (rule["values"] if isinstance(rule["values"], list) else [rule["values"]])}
        hit = df[c].map(key).isin(vals)
        if "" in vals:
            hit |= df[c].map(missing)
        log.append(f"去掉「{c}」为 {'、'.join(sorted(v or '空' for v in vals))} 的行 {int(hit.sum())} 行")
        df = df[~hit]
    if not len(df):
        raise UserError("按 trials.drop 去掉之后一行都不剩了，请检查 values")
    df = df.copy()
    lab = {f.name: _map_levels(df, f, "被试内因素") for f in within}
    keep = pd.Series(True, index=df.index)
    for f in within:
        keep &= lab[f.name] != ""
    if (~keep).any():
        log.append(f"条件列为空的行 {int((~keep).sum())} 行不参与分析（通常是指导语、注视点等非试次行）")
    df = df[keep].copy()
    if not len(df):
        raise UserError("没有可分析的试次，请检查 within 的 column 和 levels")
    for f in within:
        df["条件:" + f.name] = lab[f.name][keep]
    bt = _between_table(df, subj, between) if between else None

    rt_col = resolve(df, spec["rt"]) if spec.get("rt") else None
    acc_col = resolve(df, spec["accuracy"]) if spec.get("accuracy") else None
    if not rt_col and not acc_col and not spec.get("means"):
        raise UserError("trial 格式要写 rt（反应时列）和 / 或 accuracy（正确与否的列）")
    if acc_col:
        df["_acc"] = to_acc(df[acc_col], acc_col)
    if rt_col:
        rt = df[rt_col].map(to_num)
        nonnum = [v for v, x in zip(df[rt_col], rt) if x is None]
        if nonnum:
            raise UserError(f"反应时列「{rt_col}」里有不是数字的内容：{'、'.join(map(str, nonnum[:5]))}")
        rt = rt.astype(float)
        unit = spec.get("rt_unit")
        if unit not in (None, "ms", "s"):
            raise UserError("rt_unit 只能是 ms 或 s")
        med = float(np.nanmedian(rt)) if rt.notna().any() else 0
        if unit is None:
            unit = "s" if 0 < med < 20 else "ms"
            if unit == "s":
                log.append(f"反应时中位数 {med:.3f}，判断单位是秒，已换算成毫秒（不对的话写 \"rt_unit\": \"ms\"）")
        df["_rt"] = rt * (1000 if unit == "s" else 1)
        if acc_col:   # 没有按键（反应时为空或 0）记为错误
            nores = df["_rt"].isna() | (df["_rt"] <= 0)
            df.loc[nores & df["_acc"].isna(), "_acc"] = 0.0
    if acc_col and df["_acc"].isna().any():
        log.append(f"正确率列为空的试次 {int(df['_acc'].isna().sum())} 个按错误计")
        df["_acc"] = df["_acc"].fillna(0.0)
    means = {}
    for name, c in (spec.get("means") or {}).items():
        cc = resolve(df, c)
        v = df[cc].map(to_num)
        if any(x is None for x in v):
            raise UserError(f"means 的「{name}」所在列「{cc}」里有不是数字的内容")
        df["_m:" + name] = v.astype(float)
        means[name] = cc

    df["剔除原因"] = ""
    subs = pd.DataFrame({"被试": sorted(df[subj].unique(), key=_natural)})
    for f in between:
        subs[f.name] = subs["被试"].map(bt[f.name]).fillna("")
    subs["剔除原因"] = ""
    for f in between:
        subs.loc[(subs[f.name] == "") & (subs["剔除原因"] == ""), "剔除原因"] = f"「{f.name}」没有取值"

    _manual_exclude(subs, spec, ssteps)

    # 2. 被试层面：正确率过低
    cnt = df.groupby(subj).size()
    subs["试次数"] = subs["被试"].map(cnt).astype(int)
    if acc_col:
        subs["总正确率"] = subs["被试"].map(df.groupby(subj)["_acc"].mean())
        mina = cl.get("min_accuracy")
        if mina is not None:
            mina = float(mina)
            if mina > 1:
                mina /= 100
            low = (subs["总正确率"] < mina) & (subs["剔除原因"] == "")
            subs.loc[low, "剔除原因"] = subs.loc[low, "总正确率"].map(lambda a: f"总正确率 {a * 100:.1f}% 低于 {mina * 100:.0f}%")
            ssteps.append({"rule": f"总正确率低于 {mina * 100:.0f}%", "n": int(low.sum())})

    # 3. 试次层面：只对反应时，只看上一步留下的被试（百分比的分母也是他们的试次数）
    kept = df[subj].map(subs.set_index("被试")["剔除原因"]).eq("")
    df.loc[~kept, "剔除原因"] = "被试已剔除"
    total = int(kept.sum())
    settings = {"rt_unit": "ms"}
    if rt_col:
        drop_err = cl.get("drop_errors", True) if acc_col else False
        settings["drop_errors"] = drop_err
        live = kept.copy()

        def mark(mask, why, quiet=False):
            m = mask & live
            df.loc[m, "剔除原因"] = why
            live[m] = False
            if m.any() or not quiet:
                tsteps.append({"rule": why, "n": int(m.sum()), "pct": m.sum() / total * 100})

        if drop_err:
            mark(df["_acc"] == 0, "错误或未反应")
        mark(df["_rt"].isna() | (df["_rt"] <= 0), "没有反应时", quiet=True)
        lo, hi = cl.get("rt_min"), cl.get("rt_max")
        settings.update(rt_min=lo, rt_max=hi)
        if lo is not None:
            mark(df["_rt"] < float(lo), f"反应时短于 {_fmt(lo)} ms")
        if hi is not None:
            mark(df["_rt"] > float(hi), f"反应时长于 {_fmt(hi)} ms")
        sd = cl.get("sd")
        by = cl.get("sd_by", "cell")
        if by not in ("cell", "subject"):
            raise UserError("cleaning.sd_by 只能是 cell（每个被试每个条件内）或 subject（每个被试内）")
        settings.update(sd=sd, sd_by=by)
        if sd is not None:
            sd = float(sd)
            keys = [subj] + (["条件:" + f.name for f in within] if by == "cell" else [])
            x = df.loc[live, "_rt"]
            g = x.groupby([df.loc[live, k] for k in keys])
            m, s = g.transform("mean"), g.transform("std")
            out = ((x - m).abs() > sd * s) & s.notna()
            mask = pd.Series(False, index=df.index)
            mask[out.index[out]] = True
            mark(mask, f"超出{'该条件' if by == 'cell' else '该被试'}平均数 ±{_fmt(sd)} 个标准差")
        df["_rt_ok"] = live
        lost = 1 - df[kept].groupby(subj)["_rt_ok"].mean()
        subs["反应时剔除比例"] = subs["被试"].map(lost)
        mx = cl.get("max_trial_loss")
        if mx is not None:
            mx = float(mx)
            if mx > 1:
                mx /= 100
            hit = (subs["反应时剔除比例"] > mx) & (subs["剔除原因"] == "")
            subs.loc[hit, "剔除原因"] = subs.loc[hit, "反应时剔除比例"].map(lambda a: f"反应时试次剔除 {a * 100:.1f}%，超过 {mx * 100:.0f}%")
            ssteps.append({"rule": f"反应时试次剔除超过 {mx * 100:.0f}%", "n": int(hit.sum())})
    stat = cl.get("stat", "mean")
    if stat not in ("mean", "median"):
        raise UserError("cleaning.stat 只能是 mean（平均数）或 median（中位数）")
    settings["stat"] = stat

    # 4. 按被试 × 条件整理
    cells = _cells(within)
    ckeys = ["条件:" + f.name for f in within]
    wide = {}

    def agg(values: pd.Series, mask: pd.Series, how: str) -> pd.DataFrame:
        sub = df[mask]
        if within:
            grp = sub.groupby([sub[subj]] + [sub[k] for k in ckeys])[values.name]
            t = grp.median() if how == "median" else grp.mean()
            t = t.unstack(list(range(1, len(ckeys) + 1)))
            t.columns = [cell_name(c if isinstance(c, tuple) else (c,)) for c in t.columns]
        else:
            grp = sub.groupby(sub[subj])[values.name]
            t = (grp.median() if how == "median" else grp.mean()).to_frame("全部")
        return t.reindex(index=subs["被试"], columns=[cell_name(c) for c in cells])

    if rt_col:
        df["_rt_v"] = df["_rt"]
        wide["rt"] = agg(df["_rt_v"], df["_rt_ok"], stat)
    if acc_col:
        wide["acc"] = agg(df["_acc"], pd.Series(True, index=df.index), "mean")
        if rt_col:
            wide["ies"] = wide["rt"] / wide["acc"].replace(0, np.nan)
    for name in means:
        wide[name] = agg(df["_m:" + name], df["_m:" + name].notna(), "mean")
    dvs = spec.get("dvs") or [k for k in ("rt", "acc") if k in wide] + list(means)
    for dv in dvs:
        if dv not in wide:
            raise UserError(f"dvs 里的「{dv}」没有数据。可用：{'、'.join(wide)}")
    wide = {k: v for k, v in wide.items() if k in dvs or k in ("rt", "acc")}
    # 某个条件没有有效试次的被试
    for dv in dvs:
        holes = wide[dv].isna().any(axis=1)
        hit = holes.values & (subs["剔除原因"] == "").values
        if hit.any():
            subs.loc[hit, "剔除原因"] = f"{DV_LABEL.get(dv, dv)}有条件没有有效试次"
            ssteps.append({"rule": f"{DV_LABEL.get(dv, dv)}有条件没有有效试次", "n": int(hit.sum())})
    for k in wide:
        wide[k].index = subs["被试"].values
    out = df.drop(columns=[c for c in df.columns if c.startswith("_")])
    if rt_col:
        out["反应时(ms)"] = df["_rt"]
    if acc_col:
        out["正确(1/0)"] = df["_acc"]
    d = Data("trial", subj, within, between, cells, wide, subs, out, log, tsteps, ssteps, settings)
    d.settings.update(n_rows=n_raw, n_trials=len(df), n_trials_kept=total, rt_col=rt_col, acc_col=acc_col, dvs=dvs, means=means)
    d.dv_label = {k: DV_LABEL.get(k, k) for k in wide}
    d.dv_unit = {k: (spec.get("units") or {}).get(k, DV_UNIT.get(k, "")) for k in wide}
    return d


def _manual_exclude(subs: pd.DataFrame, spec: dict, steps: list):
    """exclude_subjects：手动剔除（必须写理由）。trial 格式在清洗试次之前做，剔除的被试不计入试次剔除的占比。"""
    n = 0
    for i, e in enumerate(spec.get("exclude_subjects") or []):
        if not isinstance(e, dict) or "id" not in e or not str(e.get("reason", "")).strip():
            raise UserError(f"exclude_subjects 第 {i + 1} 条要写成 {{\"id\": \"被试编号\", \"reason\": \"剔除理由\"}}，理由不能空")
        sid = key(e["id"])
        hit = subs["被试"].map(key) == sid
        if not hit.any():
            raise UserError(f"exclude_subjects 里的被试「{e['id']}」在数据里找不到")
        n += 1
        if subs.loc[hit, "剔除原因"].iloc[0] == "":
            subs.loc[hit, "剔除原因"] = "手动剔除：" + str(e["reason"]).strip()
    if n:
        steps.insert(0, {"rule": "手动剔除（写明理由）", "n": n})


def _natural(s):
    return [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", str(s))]


def _fmt(x) -> str:
    x = float(x)
    return str(int(x)) if x.is_integer() else f"{x:g}"
