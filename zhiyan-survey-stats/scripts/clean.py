"""按分析方案清洗数据：变量改名、量表转分、反向计分、无效问卷筛除、计算量表得分。"""
from __future__ import annotations

from dataclasses import dataclass, field

import numpy as np
import pandas as pd

from loader import UserError, clean_values, detect_levels, parse_seconds, resolve, to_score


@dataclass
class Scale:
    name: str
    code: str
    items: list[str]           # 原始列名
    item_names: list[str]      # 题项简称，如 AS1
    reverse: list[str]         # 原始列名
    points: int
    levels: list[str] | None
    score: str = "mean"


@dataclass
class Cleaned:
    raw: pd.DataFrame
    data: pd.DataFrame                 # 有效样本：变量简称 + 题项分（已反向）+ 量表得分
    id_col: str | None
    scales: list[Scale]
    variables: dict[str, str]          # 简称 -> 原始列名
    categories: dict[str, list]        # 分类变量 -> 类别顺序
    excluded: pd.DataFrame             # 序号 / 原因
    rules: list[dict]                  # 每条规则：名称、命中份数、按顺序剔除份数
    log: list[str] = field(default_factory=list)
    item_raw: pd.DataFrame | None = None


def _as_list(v):
    if v is None:
        return []
    return v if isinstance(v, list) else [v]


def build(df: pd.DataFrame, spec: dict) -> Cleaned:
    log: list[str] = []
    id_col = resolve(df, spec["id"], "编号列") if spec.get("id") else None

    variables = {}
    for short, ref in (spec.get("variables") or {}).items():
        variables[short] = resolve(df, ref, "变量列")

    scales: list[Scale] = []
    for s in spec.get("scales") or []:
        if not s.get("name") or not s.get("items"):
            raise UserError("scales 里每个量表都要写 name 和 items")
        cols = [resolve(df, it, "题项列") for it in s["items"]]
        if len(set(cols)) != len(cols):
            raise UserError(f"量表「{s['name']}」里有重复的题项")
        rev = [resolve(df, it, "反向题列") for it in _as_list(s.get("reverse"))]
        for r in rev:
            if r not in cols:
                raise UserError(f"反向题「{r}」不在量表「{s['name']}」的 items 里")
        code = s.get("code") or s["name"]
        levels = s.get("levels")
        if levels is None:
            found = {tuple(lv) for lv in (detect_levels(df[c]) for c in cols) if lv}
            levels = list(found.pop()) if len(found) == 1 else None
        points = int(s.get("points") or (len(levels) if levels else 0))
        if not points:
            raise UserError(f"量表「{s['name']}」是数字计分，请写明 points（几点量表，如 5）")
        scales.append(Scale(s["name"], code, cols, [f"{code}{i + 1}" for i in range(len(cols))], rev,
                            points, levels, s.get("score", "mean")))

    names = list(variables) + [sc.name for sc in scales] + [n for sc in scales for n in sc.item_names]
    dup = {n for n in names if names.count(n) > 1}
    if dup:
        raise UserError(f"变量名重复：{'、'.join(dup)}。variables 的简称、量表名、题项编号不能相同")

    # 题项转分（反向前）
    item_raw = pd.DataFrame(index=df.index)
    for sc in scales:
        for col, nm in zip(sc.items, sc.item_names):
            item_raw[nm] = to_score(df[col], sc.levels, col)
            bad = item_raw[nm].dropna()
            bad = bad[(bad < 1) | (bad > sc.points)]
            if len(bad):
                raise UserError(f"「{col}」有超出 1–{sc.points} 的分数：{sorted(set(bad))[:5]}。检查 points 是否写对")

    # ---------- 筛除 ----------
    scr = spec.get("screening") or {}
    reasons: dict[int, list[str]] = {i: [] for i in df.index}
    rules = []

    def hit(rule: str, mask: pd.Series, detail: str):
        idx = list(mask[mask].index)
        for i in idx:
            reasons[i].append(rule)
        rules.append({"rule": rule, "detail": detail, "hits": len(idx)})

    if scr.get("min_seconds") is not None:
        tcol = resolve(df, scr.get("time_column") or "所用时间", "作答时间列")
        secs = df[tcol].map(parse_seconds)
        if secs.isna().all():
            raise UserError(f"「{tcol}」里读不出作答时间，请确认 time_column")
        lim = float(scr["min_seconds"])
        hit("作答时间过短", secs < lim, f"「{tcol}」少于 {lim:g} 秒")
        log.append(f"作答时间：中位数 {secs.median():.0f} 秒，最短 {secs.min():.0f} 秒，少于 {lim:g} 秒 {int((secs < lim).sum())} 份")

    for a in _as_list(scr.get("attention")):
        col = resolve(df, a["item"], "注意力检测题列")
        exp = [str(e).strip() for e in _as_list(a["expect"])]
        vals = clean_values(df[col]).map(lambda v: None if pd.isna(v) else str(v).strip())
        num_ok = vals.map(lambda v: v is not None and v in exp)
        label = f"「{col}」" if len(col) <= 12 else f"第 {df.columns.get_loc(col) + 1} 列（V{df.columns.get_loc(col) + 1}）"
        hit("注意力检测题未通过", ~num_ok, f"{label}没有选「{'或'.join(exp)}」")

    if scr.get("straightline"):
        if not scales:
            raise UserError("straightline 需要先在 scales 里写量表")
        allitems = item_raw[[n for sc in scales for n in sc.item_names]]
        same = allitems.nunique(axis=1, dropna=True).eq(1) & allitems.notna().all(axis=1)
        hit("规律作答", same, f"全部 {allitems.shape[1]} 道量表题选了同一个选项")

    if scr.get("duplicates"):
        dcols = [variables[k] for k in variables] + [c for sc in scales for c in sc.items]
        for a in _as_list(scr.get("attention")):
            dcols.append(resolve(df, a["item"]))
        dup = df.duplicated(subset=list(dict.fromkeys(dcols)), keep="first")
        hit("重复提交", dup, "与前面某份问卷的全部作答完全相同，保留第一份")

    for ex in _as_list(scr.get("exclude")):
        if not id_col:
            raise UserError("按编号手动剔除需要先写 id（编号列）")
        if not ex.get("reason"):
            raise UserError(f"手动剔除编号 {ex.get('id')} 必须写 reason（剔除理由），否则不允许剔除")
        ids = {str(i) for i in _as_list(ex["id"])}
        mask = df[id_col].map(lambda v: str(v).rstrip("0").rstrip(".") if isinstance(v, float) else str(v)).isin(ids)
        if not mask.any():
            raise UserError(f"找不到编号 {'、'.join(sorted(ids))}")
        hit(f"手动剔除：{ex['reason']}", mask, ex["reason"])

    removed = [i for i, r in reasons.items() if r]
    seen: set[int] = set()
    for rl in rules:
        first = [i for i in removed if reasons[i] and reasons[i][0] == rl["rule"]]
        rl["removed"] = len(first)
        seen.update(first)
    ex_rows = []
    for i in removed:
        ex_rows.append({"编号": df.at[i, id_col] if id_col else i + 2, "剔除原因": "；".join(reasons[i])})
    excluded = pd.DataFrame(ex_rows, columns=["编号", "剔除原因"])

    keep = [i for i in df.index if not reasons[i]]

    # ---------- 有效样本 ----------
    data = pd.DataFrame(index=keep)
    if id_col:
        data["编号"] = df.loc[keep, id_col]
    categories: dict[str, list] = {}
    for short, col in variables.items():
        s = clean_values(df.loc[keep, col])
        num = pd.to_numeric(s, errors="coerce")
        if s.notna().sum() and num.notna().sum() == s.notna().sum() and s.nunique() > 7:
            data[short] = num.astype(float)
        else:
            data[short] = s.map(lambda v: v if pd.isna(v) else str(v).strip())
            order = (spec.get("categories") or {}).get(short)
            present = [v for v in pd.unique(data[short].dropna())]
            if order:
                miss = [v for v in present if v not in order]
                if miss:
                    raise UserError(f"「{short}」的 categories 漏了：{'、'.join(map(str, miss))}")
                categories[short] = [v for v in order if v in present]
            else:
                categories[short] = sorted(present, key=lambda v: str(v))

    for sc in scales:
        for col, nm in zip(sc.items, sc.item_names):
            v = item_raw.loc[keep, nm]
            data[nm] = (sc.points + 1 - v) if col in sc.reverse else v
        block = data[sc.item_names]
        score = block.mean(axis=1) if sc.score == "mean" else block.sum(axis=1)
        score[block.isna().any(axis=1)] = np.nan
        data[sc.name] = score
        miss = int(block.isna().any(axis=1).sum())
        if miss:
            log.append(f"量表「{sc.name}」有 {miss} 份题项缺答，这些问卷的量表得分记为缺失，相关分析按可用样本计算")
    data = data.reset_index(drop=True)
    return Cleaned(df, data, id_col, scales, variables, categories, excluded, rules, log, item_raw)
