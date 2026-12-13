"""Stata·计量回归：读 Excel / CSV，本机做描述统计、相关、缩尾、OLS（稳健、聚类标准误）、多维固定效应、DID（双向固定效应、事件研究、安慰剂检验），
口径对齐 Stata 的 regress / reghdfe；出经济学论文格式的三线表 Word、对应的 Stata 代码（.do）和结果解读草稿。"""
from __future__ import annotations

import argparse
import json
import math
import platform
import re
import sys
from pathlib import Path

import numpy as np

import hk_route as hk
import st_data as D
import st_est as E
from st_report import Report, num, pv, star

TREAT = [None]  # did_frame 取到的处理组变量（和样本对齐）


# ---------- 公用 ----------

def start(a):
    data = D.load(a.data, a.sheet)
    out = Path(a.out).expanduser() if getattr(a, "out", None) else data.path.parent / f"回归结果_{data.path.stem}"
    return data, Report(out, new=getattr(a, "new", False))


def sname(n):
    """列名 -> Stata 能用的变量名（字母、数字、下划线、汉字，32 个字以内，不以数字开头）"""
    s = re.sub(r"[^0-9A-Za-z_一-鿿]", "_", str(n)).strip("_") or "v"
    if s[0].isdigit():
        s = "v" + s
    return s[:32]


class Do:
    """把每一步对应的 Stata 代码追加进「回归代码.do」"""

    def __init__(self, rep, data):
        self.path = rep.dir / "回归代码.do"
        self.data = data
        self.lines = []

    def add(self, title, code, names=()):
        ren = [(n, sname(n)) for n in names if sname(n) != n]
        L = ["", f"* ---------- {title} ----------"]
        L += [f"* 列名「{a}」在 Stata 里写成 {b}" for a, b in ren]
        for c in (code if isinstance(code, list) else [code]):
            c = re.sub(r"[ \t]+,", ",", c)
            m = re.match(r"gen (\w+) =", c)
            if m:  # 重复运行 .do 不报「已存在」
                L.append(f"capture drop {m.group(1)}")
            L.append(c)
        self.lines += L

    def save(self):
        new = not self.path.exists()
        head = []
        if new:
            f = self.data.path
            head = ["* 由本机生成，和回归结果.docx 一一对应。reghdfe、winsor2、coefplot、esttab 没装的先运行：",
                    "* ssc install reghdfe, replace", "* ssc install ftools, replace", "* ssc install winsor2, replace", "* ssc install coefplot, replace", "* ssc install estout, replace",
                    "clear all", "set more off",
                    (f'import excel using "{f.name}", firstrow clear' if f.suffix.lower() in (".xlsx", ".xlsm")
                     else f'import delimited using "{f.name}", clear encoding(utf-8) varnames(1) case(preserve)')]
        with open(self.path, "a", encoding="utf-8") as fh:
            fh.write("\n".join(head + self.lines) + "\n")
        print(f"Stata 代码：{self.path}")


def store_path(rep):
    return rep.dir / "models.json"


def load_models(rep):
    p = store_path(rep)
    if p.exists():
        try:
            return json.loads(p.read_text(encoding="utf-8"))
        except Exception:  # noqa: BLE001
            return []
    return []


def save_model(rep, m):
    ms = load_models(rep)
    m["no"] = len(ms) + 1
    ms.append(m)
    store_path(rep).write_text(json.dumps(ms, ensure_ascii=False, indent=1), encoding="utf-8")
    return m["no"]


def vce_of(a, default="ols"):
    if getattr(a, "cluster", None):
        return "cluster"
    if getattr(a, "robust", False):
        return "robust"
    return default


def vce_text(r, cl_name=None):
    return {"ols": "普通标准误", "robust": "异方差稳健标准误", "cluster": f"按{cl_name}聚类的稳健标准误（{r['G']} 个聚类）"}[r["vce"]]


def vce_code(vce, cl=None):
    return {"ols": "", "robust": ", vce(robust)", "cluster": f", vce(cluster {sname(cl)})"}[vce]


def sig_text(p):
    return "1%" if p < 0.01 else "5%" if p < 0.05 else "10%" if p < 0.1 else None


def collect(data, y, xs, cats, extra=()):
    """按列表删除缺失，取因变量、数值自变量、分类自变量和额外列（固定效应、聚类、时间等）"""
    N, C, drop = data.frame([y] + list(xs), list(cats) + list(extra))
    yv = np.array(N[0])
    X = [np.array(v) for v in N[1:]]
    names = [data.name(v) for v in xs]
    cat_cols = C[:len(cats)]
    ext = C[len(cats):]
    for vals, ref in zip(cat_cols, cats):
        nm = data.name(ref)
        lv = sorted(set(vals), key=lambda s: (D.to_num(s) is None, D.to_num(s) if D.to_num(s) is not None else 0, s))
        for L in lv[1:]:
            X.append(np.array([1.0 if v == L else 0.0 for v in vals]))
            names.append(f"{nm}={L}")
    Xm = np.column_stack(X) if X else np.empty((len(yv), 0))
    return yv, Xm, names, ext, drop


def coef_rows(r, show_cons=True):
    rows = []
    for c in r["coef"]:
        if c["name"] == "_cons" and not show_cons:
            continue
        rows.append([("常数项" if c["name"] == "_cons" else c["name"]), num(c["b"], 4) + star(c["p"]), num(c["se"], 4), num(c["t"]),
                     pv(c["p"]), f"[{num(c['lo'], 4)}, {num(c['hi'], 4)}]"])
    return rows


def fit_note(r, fe_names, cl_name):
    s = [f"N = {r['N']}", f"R² = {num(r['R2'], 4)}"]
    if r["r2_within"] is not None:
        s.append(f"组内 R² = {num(r['r2_within'], 4)}")
    elif r["adjR2"] is not None:
        s.append(f"调整 R² = {num(r['adjR2'], 4)}")
    if r["F"] is not None:
        s.append(f"F = {num(r['F'])}（p {('< 0.001' if r['Fp'] < 0.001 else '= ' + pv(r['Fp']))}）")
    t = "，".join(s) + "。"
    if fe_names:
        t += f"控制了{'、'.join(fe_names)}固定效应。"
    t += f"标准误为{vce_text(r, cl_name)}。* p < 0.1，** p < 0.05，*** p < 0.01。"
    if r["omitted"]:
        t += f"因共线去掉：{'、'.join('常数项' if o == '_cons' else o for o in r['omitted'])}。"
    return t


def model_record(cmd, y, r, fe_names, cl_name, xs, title):
    return dict(cmd=cmd, y=y, title=title, N=r["N"], R2=r["R2"], r2w=r["r2_within"], fe=fe_names, cluster=cl_name, vce=r["vce"],
                xs=xs, coefs=[{k: c[k] for k in ("name", "b", "se", "t", "p")} for c in r["coef"]])


def explain(rep, r, y, focus, fe_names):
    parts = []
    for c in r["coef"]:
        if c["name"] == "_cons" or (focus and c["name"] not in focus):
            continue
        lv = sig_text(c["p"])
        if lv:
            head = f"{c['name']}的系数为 {num(c['b'], 4)}，在 {lv} 的水平上显著（{'p < 0.001' if c['p'] < 0.001 else 'p = ' + pv(c['p'])}），"
            if "=" in c["name"]:  # 分类变量的哑变量：和参照组比
                v, L = c["name"].split("=", 1)
                parts.append(head + f"即其他条件不变时，{v}为「{L}」的比参照组的{y}平均{'高' if c['b'] > 0 else '低'} {num(abs(c['b']), 4)} 个单位")
            else:
                parts.append(head + f"即其他条件不变时，{c['name']}每增加 1 个单位，{y}平均{'增加' if c['b'] > 0 else '减少'} {num(abs(c['b']), 4)} 个单位")
        elif focus:
            parts.append(f"{c['name']}的系数为 {num(c['b'], 4)}，不显著（p = {pv(c['p'])}）")
    ctrl = f"在控制{'、'.join(fe_names)}固定效应后，" if fe_names else ""
    if parts:
        rep.p(ctrl + "；".join(parts) + "。", draft=True)
    else:
        rep.p(ctrl + "各解释变量的系数在 10% 的水平上都不显著。", draft=True)


# ---------- 命令：看数据 ----------

def cmd_vars(a):
    data = D.load(a.data, a.sheet)
    print(f"{data.path.name}：{len(data.rows)} 行，{len(data.names)} 列\n")
    for i, n in enumerate(data.names, 1):
        raw = data.raw(n)
        miss = sum(D.is_missing(v) for v in raw)
        k = data.kind(n)
        vals = [v for v in raw if not D.is_missing(v)]
        if k == "数值":
            xs = [D.to_num(v) for v in vals]
            bad = sorted({str(v) for v, x in zip(vals, xs) if x is None})
            xs = [x for x in xs if x is not None]
            rng = f"{num(min(xs))} ~ {num(max(xs))}" if xs else ""
            if bad:
                miss += sum(x is None for x in [D.to_num(v) for v in vals])
                rng += f"（有不是数字的值：{'、'.join(bad[:3])}，分析时当缺失）"
        else:
            u = sorted({D.label(v) for v in vals}, key=str)
            rng = f"{len(u)} 类：" + "、".join(u[:8]) + ("…" if len(u) > 8 else "")
        st = f"（Stata 里写 {sname(n)}）" if sname(n) != n else ""
        print(f"#{i:<3} {n}{st}  {k}  缺失 {miss}  {rng}")
    print("\n面板数据先跑 panel 看个体、时间是否重复、是否平衡。")
    return 0


def cmd_panel(a):
    data = D.load(a.data, a.sheet)
    ids, ts = data.raw(a.id), data.raw(a.time)
    pairs = [(D.label(i), D.to_num(t)) for i, t in zip(ids, ts) if not D.is_missing(i) and not D.is_missing(t)]
    if any(t is None for _, t in pairs):
        raise hk.UserError(f"时间变量「{data.name(a.time)}」要是数字（年份 2015、或 1、2、3 这样的期数）")
    units = {}
    for i, t in pairs:
        units.setdefault(i, []).append(t)
    times = sorted({t for _, t in pairs})
    dup = sum(len(v) - len(set(v)) for v in units.values())
    Ts = [len(set(v)) for v in units.values()]
    print(f"个体 {len(units)} 个，时间 {len(times)} 期（{num(times[0], 0)} ~ {num(times[-1], 0)}），观测 {len(pairs)} 个")
    if dup:
        ex = next(k for k, v in units.items() if len(v) != len(set(v)))
        print(f"⚠ 有 {dup} 个重复的「个体-时间」（比如 {ex}）。Stata 的 xtset 会报 repeated time values within panel：先查是不是数据重复或个体编码有误。")
    bal = all(x == len(times) for x in Ts)
    print("平衡面板：每个个体都有全部期数。" if bal else f"非平衡面板：每个个体的期数 {min(Ts)} ~ {max(Ts)}，平均 {num(sum(Ts) / len(Ts), 1)}。reghdfe 能直接用。")
    one = sum(1 for x in Ts if x == 1)
    if one:
        print(f"只出现 1 期的个体 {one} 个：加个体固定效应时会被 reghdfe 当单例去掉。")
    print(f"\nStata：xtset {sname(data.name(a.id))} {sname(data.name(a.time))}（个体是文字的先 encode 成数字：encode {sname(data.name(a.id))}, gen(id_n)）")
    return 0


def cmd_describe(a):
    data, rep = start(a)
    do = Do(rep, data)
    rows = []
    names = [data.name(v) for v in a.vars]
    for v in a.vars:
        xs = [D.to_num(x) for x in data.raw(v)]
        xs = np.array([x for x in xs if x is not None])
        if len(xs) < 2:
            raise hk.UserError(f"「{data.name(v)}」有效的数字不到 2 个")
        rows.append([data.name(v), str(len(xs)), num(xs.mean(), 3), num(xs.std(ddof=1), 3), num(xs.min(), 3), num(E.pctile(xs, 50), 3), num(xs.max(), 3)])
    rep.h("描述性统计")
    rep.table("主要变量的描述性统计", ["变量", "观测数", "均值", "标准差", "最小值", "中位数", "最大值"], rows)
    do.add("描述性统计", f"tabstat {' '.join(sname(n) for n in names)}, s(N mean sd min p50 max) c(s) format(%9.3f)", names)
    rep.save()
    do.save()
    return 0


def cmd_corr(a):
    from scipy import stats
    data, rep = start(a)
    do = Do(rep, data)
    N, _, drop = data.frame(a.vars, [])
    names = [data.name(v) for v in a.vars]
    k = len(names)
    rows = []
    for i in range(k):
        row = [f"({i + 1}) {names[i]}"]
        for j in range(k):
            if j > i:
                row.append("")
            elif j == i:
                row.append("1")
            else:
                if a.spearman:
                    r, p = stats.spearmanr(N[i], N[j])
                else:
                    r, p = stats.pearsonr(N[i], N[j])
                row.append(num(float(r), 3) + star(float(p)))
        rows.append(row)
    rep.h("相关分析")
    rep.table(f"主要变量的{'Spearman' if a.spearman else 'Pearson'} 相关系数（N = {len(N[0])}）", ["变量"] + [f"({i + 1})" for i in range(k)], rows,
              ("剔除了任一变量缺失的 " + str(drop) + " 行。" if drop else "") + "* p < 0.1，** p < 0.05，*** p < 0.01。")
    vs = " ".join(sname(n) for n in names)
    do.add("相关分析", (f"spearman {vs}, star(0.1)" if a.spearman else f"pwcorr {vs} if !missing({', '.join(sname(n) for n in names)}), star(0.1)"), names)
    big = [(names[i], names[j]) for i in range(k) for j in range(i) if rows[i][j + 1] and abs(float(re.sub(r"\*", "", rows[i][j + 1]))) >= 0.7]
    if big:
        print("⚠ 相关系数绝对值 ≥ 0.7：" + "、".join(f"{x} 和 {y}" for x, y in big) + "。其中两个都当自变量时要看共线性（reg 加 --vif）；有一个是因变量就不用管。")
    rep.save()
    do.save()
    return 0


# ---------- 取数 ----------

def frame2(data, nums, cats, opt=()):
    """按列表删除缺失：数值列、分类列都不能缺；opt 列可以缺（比如政策年份，空着表示一直没受政策影响）"""
    ni, ci, oi = [data.col(c) for c in nums], [data.col(c) for c in cats], [data.col(c) for c in opt]
    N, C, O, drop = [[] for _ in ni], [[] for _ in ci], [[] for _ in oi], 0
    for r in data.rows:
        nv = [D.to_num(r[i]) for i in ni]
        cv = [r[i] for i in ci]
        if any(v is None for v in nv) or any(D.is_missing(v) for v in cv):
            drop += 1
            continue
        for k, v in enumerate(nv):
            N[k].append(v)
        for k, v in enumerate(cv):
            C[k].append(D.label(v))
        for k, i in enumerate(oi):
            O[k].append(D.to_num(r[i]))
    return [np.array(v) for v in N], C, O, drop


def dummies(cvals, nm):
    lv = sorted(set(cvals), key=lambda s: (D.to_num(s) is None, D.to_num(s) if D.to_num(s) is not None else 0, s))
    cols, names = [], []
    for L in lv[1:]:
        cols.append(np.array([1.0 if v == L else 0.0 for v in cvals]))
        names.append(f"{nm}={L}")
    return cols, names


class Stata:
    """生成 Stata 代码时用的变量名（文字列先 encode）"""

    def __init__(self, data):
        self.data, self.pre = data, []

    def v(self, ref, numeric=False):
        n = self.data.name(ref)
        s = sname(n)
        if numeric and self.data.kind(ref) == "分类":
            line = f"capture encode {s}, gen({s}_n)"
            if line not in self.pre:
                self.pre.append(line)
            return f"{s}_n"
        return s


def build(data, y, xs, cats, fe_refs, cl_ref, opt=()):
    """-> y, X, 列名, fes, cluster, 原始额外列(dict), 提示"""
    fe_refs = list(fe_refs or [])
    extra = list(dict.fromkeys(fe_refs + ([cl_ref] if cl_ref else [])))
    N, C, O, drop = frame2(data, [y] + list(xs), list(cats) + extra, opt)
    yv = N[0]
    X, names = list(N[1:]), [data.name(v) for v in xs]
    for vals, ref in zip(C[:len(cats)], cats):
        c, nm = dummies(vals, data.name(ref))
        X += c
        names += nm
    ext = dict(zip([data.name(e) for e in extra], C[len(cats):]))
    notes = []
    if drop:
        notes.append(f"有缺失的 {drop} 行没用（按列表删除）")
    keep = np.ones(len(yv), bool)
    fes = [E.codes(ext[data.name(f)]) for f in fe_refs]
    if fes:
        keep = E.drop_singletons(fes)
        if (~keep).sum():
            notes.append(f"去掉了 {(~keep).sum()} 个固定效应里只出现一次的观测（单例，和 reghdfe 一样）")
    yv = yv[keep]
    Xm = np.column_stack([x[keep] for x in X]) if X else np.empty((int(keep.sum()), 0))
    ext = {k: [v for v, ok in zip(vals, keep) if ok] for k, vals in ext.items()}
    O = [[v for v, ok in zip(vals, keep) if ok] for vals in O]
    fes = [E.codes(ext[data.name(f)]) for f in fe_refs]
    cl = E.codes(ext[data.name(cl_ref)]) if cl_ref else None
    return yv, Xm, names, fes, cl, ext, O, notes, keep


def vif_table(rep, X, names, fes):
    A = E.demean(X, fes) if fes else X - X.mean(axis=0)
    rows = []
    for i in range(A.shape[1]):
        o = np.delete(A, i, axis=1)
        if o.shape[1] == 0:
            rows.append([names[i], "1.00"])
            continue
        bo, *_ = np.linalg.lstsq(o, A[:, i], rcond=None)
        ss = float((A[:, i] ** 2).sum())
        r2 = 1 - float(((A[:, i] - o @ bo) ** 2).sum()) / ss if ss > 0 else 1
        rows.append([names[i], num(1 / (1 - r2)) if r2 < 1 - 1e-12 else "∞"])
    rep.table("方差膨胀因子（VIF）", ["变量", "VIF"], rows, "VIF 大于 10 一般认为共线性严重，大于 5 要留意。")


# ---------- 命令：缩尾 ----------

def cmd_winsor(a):
    data = D.load(a.data, a.sheet)
    lo, hi = a.cuts
    if not (0 <= lo < hi <= 100):
        raise hk.UserError("--cuts 写两个百分位，比如 1 99")
    by = data.raw(a.by) if a.by else None
    names = list(data.names)
    rows = [list(r) for r in data.rows]
    report = []
    for v in a.vars:
        i = data.col(v)
        nm = data.names[i]
        vals = [D.to_num(r[i]) for r in rows]
        groups = {}
        for k, x in enumerate(vals):
            if x is not None:
                groups.setdefault(D.label(by[k]) if by else "", []).append(k)
        out = list(vals)
        changed = 0
        for g, ks in groups.items():
            xs = np.array([vals[k] for k in ks])
            if len(xs) < 3:
                continue
            pl, ph = E.pctile(xs, lo), E.pctile(xs, hi)
            for k in ks:
                x = vals[k]
                if a.trim:
                    out[k] = None if (x < pl or x > ph) else x
                else:
                    out[k] = min(max(x, pl), ph)
                changed += out[k] != x
            if not by:
                report.append(f"{nm}：P{lo:g} = {num(pl, 4)}，P{hi:g} = {num(ph, 4)}，{'删掉' if a.trim else '改动'} {changed} 个值")
        if by:
            report.append(f"{nm}：按{data.name(a.by)}分 {len(groups)} 组，{'删掉' if a.trim else '改动'} {changed} 个值")
        if a.replace:
            for k, r in enumerate(rows):
                r[i] = out[k] if vals[k] is not None else r[i]
        else:
            names.append(nm + ("_tr" if a.trim else "_w"))
            for k, r in enumerate(rows):
                r.append(out[k] if vals[k] is not None else None)
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(names)
    for r in rows:
        ws.append([None if (isinstance(x, float) and math.isnan(x)) else x for x in r])
    out = hk.new_path(Path(a.out).expanduser() if a.out else data.path.parent / f"{data.path.stem}_{'截尾' if a.trim else '缩尾'}.xlsx")
    wb.save(str(out))
    for t in report:
        print(t)
    print(f"新数据：{out}（原文件没动）。后面的回归用这份。")
    vs = " ".join(sname(data.name(v)) for v in a.vars)
    code = f"winsor2 {vs}, cuts({lo:g} {hi:g}){' trim' if a.trim else ''}{' replace' if a.replace else ''}{f' by({sname(data.name(a.by))})' if a.by else ''}"
    print(f"Stata：{code}")
    return 0


# ---------- 命令：回归 ----------

def cmd_reg(a):
    data, rep = start(a)
    do = Do(rep, data)
    st = Stata(data)
    vce = vce_of(a)
    yv, X, names, fes, cl, ext, _, notes, _ = build(data, a.y, a.x or [], a.cat or [], a.fe, a.cluster)
    r = E.fit(yv, X, names, fes, cl, vce)
    yn = data.name(a.y)
    fe_names = [data.name(f) for f in (a.fe or [])]
    cl_name = data.name(a.cluster) if a.cluster else None
    title = a.title or f"{yn}的回归结果"
    no = save_model(rep, model_record("reg", yn, r, fe_names, cl_name, names, title))
    rep.h(f"模型 ({no})：{title}")
    for n_ in notes:
        rep.p(n_ + "。")
    rep.table(f"{title}（模型 {no}）", ["变量", "系数", "标准误", "t", "p", "95% 置信区间"], coef_rows(r, not fes), fit_note(r, fe_names, cl_name))
    if a.vif:
        vif_table(rep, X, names, fes)
    explain(rep, r, yn, set(a.focus or []) and {data.name(f) for f in a.focus}, fe_names)
    xs = [st.v(v) for v in (a.x or [])] + [f"i.{st.v(c, True)}" for c in (a.cat or [])]
    cv = st.v(a.cluster, True) if a.cluster else None
    if fes:
        ab = " ".join(st.v(f, True) for f in a.fe)
        code = f"eststo m{no}: reghdfe {sname(yn)} {' '.join(xs)}, absorb({ab}) {vce_code(vce, cv).lstrip(', ') or 'vce(unadjusted)'}"
    else:
        code = f"eststo m{no}: reg {sname(yn)} {' '.join(xs)}{vce_code(vce, cv)}"
    code = code.replace(f"vce(cluster {sname(cv)})", f"vce(cluster {cv})") if cv else code
    do.add(f"模型 ({no})：{title}", st.pre + [code] + (["estat vif"] if a.vif and not fes else []),
           [yn] + [data.name(v) for v in (a.x or []) + (a.cat or []) + (a.fe or [])] + ([cl_name] if cl_name else []))
    if r["N"] < 10 * max(1, r["K"]):
        print(f"⚠ 观测 {r['N']} 个、解释变量 {r['K']} 个，样本偏少，结果不稳。")
    if vce == "cluster" and r["G"] < 30:
        print(f"⚠ 只有 {r['G']} 个聚类，聚类标准误在聚类少于 30～50 个时偏小，可以补做 wild bootstrap（Stata：boottest）。")
    rep.save()
    do.save()
    print(f"已存为模型 ({no})；几个模型并排成一张表：table --models 1 2 …")
    return 0


# ---------- 命令：DID ----------

def did_frame(a, data):
    """取 DID 要的数：返回 y, D(处理×政策后), X 控制, 列名, fes, cl, 时间, 首次处理期, 是否交错"""
    if not (a.first or (a.treat and (a.post or a.year))):
        raise hk.UserError("DID 要告诉我谁受政策影响、什么时候：\n"
                           "  一刀切（同一年）：--treat 处理组（1/0）--post 政策后（1/0），或 --treat 处理组 --year 2018\n"
                           "  多期 / 交错：--first 首次受影响的年份（这一列空着 = 一直没受影响）")
    fe_refs = [] if a.no_fe else [x for x in (a.id, a.time) if x]
    cl_ref = a.cluster or (a.id if not a.robust else None)
    nums = list(a.x or [])
    extra_num = []
    if a.treat:
        extra_num.append(a.treat)
    if a.post:
        extra_num.append(a.post)
    opt = [a.first] if a.first else []
    if (a.year or a.first) and not a.time:
        raise hk.UserError("用 --year / --first 时要给 --time 时间变量（年份）")
    tcol = [a.time] if a.time else []
    yv, X, names, fes, cl, ext, O, notes, keep = build(data, a.y, nums + extra_num + tcol, a.cat or [], fe_refs, cl_ref, opt)
    k0 = len(nums)
    ctrl = X[:, :k0]
    rest = X[:, k0:]
    j = 0
    treat = post = None
    if a.treat:
        treat = rest[:, j]
        j += 1
        if set(np.unique(treat)) - {0.0, 1.0}:
            raise hk.UserError(f"--treat「{data.name(a.treat)}」要是 1（处理组）/ 0（对照组）")
    if a.post:
        post = rest[:, j]
        j += 1
        if set(np.unique(post)) - {0.0, 1.0}:
            raise hk.UserError(f"--post「{data.name(a.post)}」要是 1（政策后）/ 0（政策前）")
    tv = rest[:, j] if tcol else None
    first = None
    if a.first:
        first = np.array([np.nan if v is None else v for v in O[0]])
        Dv = np.where(np.isnan(first), 0.0, (tv >= first).astype(float))
    else:
        if post is None:
            post = (tv >= a.year).astype(float)
        Dv = treat * post
    TREAT[0] = treat
    cnames = names[:k0] + names[k0 + len(extra_num) + len(tcol):]
    ctrl = np.column_stack([ctrl, X[:, k0 + len(extra_num) + len(tcol):]]) if X.shape[1] > k0 + len(extra_num) + len(tcol) else ctrl
    base_cols, base_names = [], []
    if not fes:  # 没有固定效应时把处理组、政策后两个主效应放进去（经典 2×2）
        if treat is not None:
            base_cols.append(treat)
            base_names.append("处理组")
        if post is not None:
            base_cols.append(post)
            base_names.append("政策后")
    return yv, Dv, ctrl, cnames, base_cols, base_names, fes, cl, tv, first, notes, cl_ref, fe_refs, ext


def cmd_did(a):
    data, rep = start(a)
    do = Do(rep, data)
    st = Stata(data)
    yv, Dv, ctrl, cnames, bc, bn, fes, cl, tv, first, notes, cl_ref, fe_refs, ext = did_frame(a, data)
    X = np.column_stack([Dv] + bc + ([ctrl] if ctrl.size else []))
    names = ["处理组×政策后"] + bn + cnames
    vce = "cluster" if cl_ref else ("robust" if a.robust else "ols")
    r = E.fit(yv, X, names, fes, cl, vce)
    yn = data.name(a.y)
    fe_names = [data.name(f) for f in fe_refs]
    cl_name = data.name(cl_ref) if cl_ref else None
    title = a.title or f"政策对{yn}的影响（DID）"
    no = save_model(rep, model_record("did", yn, r, fe_names, cl_name, names, title))
    rep.h(f"模型 ({no})：{title}")
    nt = int(Dv.sum())
    stag = first is not None and len({v for v in first if not np.isnan(v)}) > 1
    rep.p(f"处理组×政策后 = 1 的观测 {nt} 个，占 {num(100 * nt / len(Dv), 1)}%。" + (" ".join(n + "。" for n in notes)))
    rep.table(f"{title}（模型 {no}）", ["变量", "系数", "标准误", "t", "p", "95% 置信区间"], coef_rows(r, not fes), fit_note(r, fe_names, cl_name))
    c = r["coef"][0]
    lv = sig_text(c["p"])
    rep.p(f"{'在控制' + '、'.join(fe_names) + '固定效应后，' if fe_names else ''}处理组×政策后的系数为 {num(c['b'], 4)}，"
          + (f"在 {lv} 的水平上显著，说明政策实施后处理组的{yn}相对对照组平均{'提高' if c['b'] > 0 else '降低'}了 {num(abs(c['b']), 4)} 个单位。" if lv
             else f"不显著（p = {pv(c['p'])}），没有证据表明政策改变了处理组的{yn}。")
          + "这个结论成立的前提是平行趋势，要用 event 命令做事件研究检验。", draft=True)
    if stag:
        rep.p("⚠ 处理时间是交错的（不同个体不同年份受政策影响）。近年的文献指出，这时双向固定效应 DID 的系数可能被「已处理组当对照」带偏"
              "（Goodman-Bacon 2021）。建议补充：Stata 的 csdid（Callaway-Sant'Anna）或 did_imputation（Borusyak 等），代码已写进 .do 文件供参考。")
    # Stata 代码
    yS = sname(yn)
    ctr = " ".join([st.v(v) for v in (a.x or [])] + [f"i.{st.v(cc, True)}" for cc in (a.cat or [])])
    clS = st.v(cl_ref, True) if cl_ref else None
    ab = " ".join(st.v(f, True) for f in fe_refs)
    pre = list(st.pre)
    if a.first:
        fS, tS = sname(data.name(a.first)), sname(data.name(a.time))
        pre.append(f"gen did = ({tS} >= {fS}) & !missing({fS})")
    elif a.post:
        pre.append(f"gen did = {sname(data.name(a.treat))} * {sname(data.name(a.post))}")
    else:
        pre.append(f"gen post = {sname(data.name(a.time))} >= {a.year:g}")
        pre.append(f"gen did = {sname(data.name(a.treat))} * post")
    if fes:
        code = f"eststo m{no}: reghdfe {yS} did {ctr}, absorb({ab}) " + (f"vce(cluster {clS})" if clS else ("vce(robust)" if a.robust else "vce(unadjusted)"))
    else:
        mains = " ".join(([sname(data.name(a.treat))] if a.treat else []) + ([sname(data.name(a.post))] if a.post else (["post"] if a.year else [])))
        code = f"eststo m{no}: reg {yS} did {mains} {ctr}" + (f", vce(cluster {clS})" if clS else (", vce(robust)" if a.robust else ""))
    extra = []
    if stag:
        iS, tS, fS = st.v(a.id, True), sname(data.name(a.time)), sname(data.name(a.first))
        extra = ["* 交错 DID 的稳健估计（ssc install csdid / drdid）：", f"gen gvar = cond(missing({fS}), 0, {fS})",
                 f"* csdid {yS} {ctr}, ivar({iS}) time({tS}) gvar(gvar) notyet", "* estat simple"]
    do.add(f"模型 ({no})：{title}", pre + [re.sub(r"\s+", " ", code).replace(" ,", ",")] + extra,
           [yn] + [data.name(v) for v in (a.x or [])] + [data.name(x) for x in (a.id, a.time, a.treat, a.post, a.first) if x])
    rep.save()
    do.save()
    print(f"已存为模型 ({no})。")
    return 0


def event_dummies(tv, first, treat_year, lo, hi, ref):
    """相对政策的期数 k = t − 首次处理期；端点合并（≤lo 并到 lo，≥hi 并到 hi）；ref 那期做基准"""
    rel = tv - first
    ks = [k for k in range(lo, hi + 1) if k != ref]
    cols, names = [], []
    for k in ks:
        if k == lo:
            d = (rel <= lo)
        elif k == hi:
            d = (rel >= hi)
        else:
            d = (rel == k)
        d = np.where(np.isnan(first), False, d)
        cols.append(d.astype(float))
        names.append(f"pre{-k}" if k < 0 else f"post{k}" if k > 0 else "current")
    return np.column_stack(cols), names, ks


def cmd_event(a):
    data, rep = start(a)
    do = Do(rep, data)
    st = Stata(data)
    if not (a.id and a.time):
        raise hk.UserError("事件研究要 --id 个体、--time 时间")
    yv, Dv, ctrl, cnames, bc, bn, fes, cl, tv, first, notes, cl_ref, fe_refs, ext = did_frame(a, data)
    lo, hi = a.window
    if not (lo < 0 <= hi) or not (lo <= a.ref < 0 or a.ref == lo):
        raise hk.UserError("--window 写政策前几期、后几期，比如 -4 4（前一个要是负数）；--ref 基准期在窗口里、在政策前（默认 -1）")
    if first is None:
        if TREAT[0] is None:
            raise hk.UserError("事件研究要知道谁是处理组：--treat 处理组（1/0）加 --year 政策年份，或 --first 首次处理年份列")
        yr = a.year
        if yr is None:
            post_t = [t for t, d in zip(tv, Dv) if d > 0]
            if not post_t:
                raise hk.UserError("没有处理组×政策后 = 1 的观测")
            yr = min(post_t)
        first = np.where(TREAT[0] > 0, float(yr), np.nan)
    Ev, enames, ks = event_dummies(tv, first, a.year, lo, hi, a.ref)
    X = np.column_stack([Ev] + ([ctrl] if ctrl.size else []))
    names = enames + cnames
    vce = "cluster" if cl_ref else ("robust" if a.robust else "ols")
    r = E.fit(yv, X, names, fes, cl, vce)
    yn = data.name(a.y)
    fe_names = [data.name(f) for f in fe_refs]
    cl_name = data.name(cl_ref) if cl_ref else None
    title = a.title or f"{yn}的事件研究（平行趋势检验）"
    no = save_model(rep, model_record("event", yn, r, fe_names, cl_name, names, title))
    rep.h(f"模型 ({no})：{title}")
    for n_ in notes:
        rep.p(n_ + "。")
    rep.table(f"{title}（模型 {no}）", ["变量", "系数", "标准误", "t", "p", "95% 置信区间"], coef_rows(r, not fes),
              f"以政策前第 {-a.ref} 期为基准（系数取 0）；pre{-lo}、post{hi} 分别合并了更早、更晚的期数。" + fit_note(r, fe_names, cl_name))
    pre = [n for n in enames if n.startswith("pre")]
    F, Fp, q = E.wald(r, pre)
    sigpre = [c["name"] for c in r["coef"] if c["name"] in pre and c["p"] < 0.1]
    if F is not None:
        rep.p(f"政策前 {q} 个系数联合为 0 的检验：F = {num(F)}，p = {pv(Fp)}。"
              + ("政策前各期系数联合不显著，" if Fp >= 0.1 else "政策前各期系数联合显著，平行趋势可能不成立，")
              + (f"其中 {'、'.join(sigpre)} 单独在 10% 水平显著。" if sigpre else "且单个看都不显著，满足平行趋势假设。"), draft=True)
    # 图
    plt = plt_setup()
    bm = {c["name"]: c for c in r["coef"]}
    xs_, b_, lo_, hi_ = [], [], [], []
    for k, n in zip(ks, enames):
        c = bm.get(n)
        if c:
            xs_.append(k), b_.append(c["b"]), lo_.append(c["lo"]), hi_.append(c["hi"])
    xs_.append(a.ref), b_.append(0.0), lo_.append(0.0), hi_.append(0.0)
    o = np.argsort(xs_)
    xs_, b_, lo_, hi_ = (np.array(v)[o] for v in (xs_, b_, lo_, hi_))
    fig, ax = plt.subplots(figsize=(6.4, 3.8), dpi=200)
    ax.axhline(0, color="#888", lw=0.8)
    ax.axvline(a.ref + 0.5 if a.ref == -1 else -0.5, color="#888", lw=0.8, ls="--")
    ax.fill_between(xs_, lo_, hi_, color="#1f5f3f", alpha=0.12, lw=0)
    ax.errorbar(xs_, b_, yerr=[b_ - lo_, hi_ - b_], fmt="o-", color="#1f5f3f", ms=4, lw=1.2, capsize=3)
    ax.set_xticks(xs_)
    ax.set_xticklabels([f"≤{k}" if k == lo else f"≥{k}" if k == hi else str(k) for k in xs_])
    ax.set_xlabel("相对政策实施的期数")
    ax.set_ylabel(f"对{yn}的影响（95% 置信区间）")
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    fig.tight_layout()
    img = rep.dir / f"事件研究图_模型{no}.png"
    fig.savefig(img)
    plt.close(fig)
    rep.img(img, f"图  {yn}的事件研究图（基准期 {a.ref}）")
    # Stata
    iS, tS = st.v(a.id, True), sname(data.name(a.time))
    clS = st.v(cl_ref, True) if cl_ref else None
    ab = " ".join(st.v(f, True) for f in fe_refs)
    lines = list(st.pre)
    if a.first:
        lines.append(f"gen rel = {tS} - {sname(data.name(a.first))}")
    else:
        lines.append(f"gen rel = cond({sname(data.name(a.treat))} == 1, {tS} - {a.year:g}, .)")
    for k, n in zip(ks, enames):
        cond = f"rel <= {k}" if k == lo else f"rel >= {k}" if k == hi else f"rel == {k}"
        lines.append(f"gen {n} = ({cond}) & !missing(rel)")
    ctr = " ".join([st.v(v) for v in (a.x or [])] + [f"i.{st.v(cc, True)}" for cc in (a.cat or [])])
    lines.append(re.sub(r"\s+", " ", f"eststo m{no}: reghdfe {sname(yn)} {' '.join(enames)} {ctr}, absorb({ab}) "
                        + (f"vce(cluster {clS})" if clS else "vce(robust)")))
    lines.append(f"test {' '.join(pre)}")
    lines.append(f"coefplot m{no}, keep({' '.join(enames)}) vertical yline(0) xline({len(pre)}.5, lpattern(dash)) ciopts(recast(rcap))")
    do.add(f"模型 ({no})：{title}", lines, [yn, data.name(a.id), data.name(a.time)] + [data.name(v) for v in (a.x or [])])
    rep.save()
    do.save()
    return 0


def cmd_placebo(a):
    data, rep = start(a)
    if not (a.id and a.time):
        raise hk.UserError("安慰剂检验要 --id 个体、--time 时间")
    yv, Dv, ctrl, cnames, bc, bn, fes, cl, tv, first, notes, cl_ref, fe_refs, ext = did_frame(a, data)
    vce = "cluster" if cl_ref else ("robust" if a.robust else "ols")
    X0 = np.column_stack([Dv] + bc + ([ctrl] if ctrl.size else []))
    names = ["处理组×政策后"] + bn + cnames
    real = E.fit(yv, X0, names, fes, cl, vce)["coef"][0]
    ids = ext[data.name(a.id)]
    uid = sorted(set(ids))
    pos = {u: i for i, u in enumerate(uid)}
    gi = np.array([pos[u] for u in ids])
    # 每个个体的处理时间（不处理的为 nan）
    if first is not None:
        unit_first = np.full(len(uid), np.nan)
        for k, f in zip(gi, first):
            unit_first[k] = f
    else:
        unit_D = np.zeros(len(uid))
        for k, d in zip(gi, Dv):
            unit_D[k] = max(unit_D[k], d)
        tmin = np.array([np.inf] * len(uid))
        for k, d, t in zip(gi, Dv, tv):
            if d > 0:
                tmin[k] = min(tmin[k], t)
        unit_first = np.where(np.isinf(tmin), np.nan, tmin)
    rng = np.random.default_rng(a.seed)
    bs = []
    for _ in range(a.reps):
        perm = rng.permutation(unit_first)
        f = perm[gi]
        Dp = np.where(np.isnan(f), 0.0, (tv >= f).astype(float))
        X = X0.copy()
        X[:, 0] = Dp
        r = E.fit(yv, X, names, fes, None, "ols")
        bs.append(r["coef"][0]["b"])
    bs = np.array(bs)
    p = float((np.abs(bs) >= abs(real["b"])).mean())
    yn = data.name(a.y)
    rep.h(f"安慰剂检验：{yn}")
    rep.table(f"随机分配处理组的安慰剂检验（{a.reps} 次）", ["项目", "数值"],
              [["真实的 DID 系数", num(real["b"], 4)], ["安慰剂系数均值", num(float(bs.mean()), 4)], ["安慰剂系数标准差", num(float(bs.std(ddof=1)), 4)],
               ["安慰剂系数 5%~95% 分位", f"[{num(float(np.percentile(bs, 5)), 4)}, {num(float(np.percentile(bs, 95)), 4)}]"],
               ["|安慰剂系数| ≥ |真实系数| 的比例（经验 p 值）", num(p, 3)]],
              f"把各个体的政策时间随机打乱重新分配，保持处理组个数和时间分布不变，每次重估 DID 系数；随机种子 {a.seed}。")
    rep.p(f"{a.reps} 次随机分配得到的安慰剂系数均值为 {num(float(bs.mean()), 4)}，集中在 0 附近；真实系数 {num(real['b'], 4)} "
          + (f"落在安慰剂分布的尾部（经验 p 值 {num(p, 3)}），说明结果不太可能是偶然或其他未观测因素造成的。" if p < 0.1
             else f"没有明显偏离安慰剂分布（经验 p 值 {num(p, 3)}），要谨慎解读主回归的结果。"), draft=True)
    plt = plt_setup()
    fig, ax = plt.subplots(figsize=(6.4, 3.6), dpi=200)
    ax.hist(bs, bins=min(40, max(10, a.reps // 15)), color="#9bb8a8", edgecolor="white")
    ax.axvline(real["b"], color="#c0392b", lw=1.5, ls="--")
    ax.text(real["b"], ax.get_ylim()[1] * 0.92, f" 真实系数 {num(real['b'], 4)}", color="#c0392b", fontsize=9, ha="left" if real["b"] <= np.median(bs) or True else "right")
    ax.set_xlabel("安慰剂 DID 系数")
    ax.set_ylabel("次数")
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    fig.tight_layout()
    img = rep.dir / "安慰剂检验图.png"
    fig.savefig(img)
    plt.close(fig)
    rep.img(img, f"图  安慰剂检验：{a.reps} 次随机分配的系数分布")
    do = Do(rep, data)
    st = Stata(data)
    iS = st.v(a.id, True)
    ab = " ".join(st.v(f, True) for f in fe_refs)
    do.add("安慰剂检验", st.pre + ["* 随机打乱政策时间重估，示意代码（ssc install ritest 更省事）：",
                          f"* ritest did _b[did], reps({a.reps}) seed({a.seed}) cluster({iS}): reghdfe {sname(yn)} did, absorb({ab})"])
    rep.save()
    do.save()
    return 0


# ---------- 命令：工具变量 ----------

def cmd_iv(a):
    data, rep = start(a)
    do = Do(rep, data)
    st = Stata(data)
    fe_refs = list(a.fe or [])
    nx = list(a.x or [])
    yv, X, names, fes, cl, ext, _, notes, _ = build(data, a.y, list(a.endog) + list(a.iv) + nx, a.cat or [], fe_refs, a.cluster)
    ke, kz = len(a.endog), len(a.iv)
    En, Z, W = X[:, :ke], X[:, ke:ke + kz], X[:, ke + kz:]
    en_names, wn = names[:ke], names[ke + kz:]
    vce = vce_of(a)
    r = E.iv2sls(yv, W, wn, En, en_names, Z, fes, cl, vce)
    yn = data.name(a.y)
    fe_names = [data.name(f) for f in fe_refs]
    cl_name = data.name(a.cluster) if a.cluster else None
    title = a.title or f"{yn}的工具变量回归（2SLS）"
    no = save_model(rep, model_record("iv", yn, r, fe_names, cl_name, names, title))
    rep.h(f"模型 ({no})：{title}")
    for n_ in notes:
        rep.p(n_ + "。")
    rows = []
    for j, (en, f) in enumerate(zip(en_names, r["first"])):
        for m, ivn in enumerate(names[ke:ke + kz]):
            b, se = f["coefs"][m]
            rows.append([f"第一阶段：{en}", ivn, num(b, 4), num(se, 4), num(f["F"])])
    rep.table("第一阶段：内生变量对工具变量的回归", ["因变量", "工具变量", "系数", "标准误", "排除工具变量的 F"], rows,
              "F 是排除的工具变量联合为 0 的检验（同样的标准误口径），一般要大于 10，否则是弱工具变量。")
    rep.table(f"{title}（模型 {no}，第二阶段）", ["变量", "系数", "标准误", "t", "p", "95% 置信区间"], coef_rows(r, not fes),
              f"内生变量：{'、'.join(en_names)}；工具变量：{'、'.join(names[ke:ke + kz])}。" + fit_note(r, fe_names, cl_name))
    weak = [en for en, f in zip(en_names, r["first"]) if f["F"] < 10]
    c = r["coef"][0]
    lv = sig_text(c["p"])
    rep.p(f"以{'、'.join(names[ke:ke + kz])}作为{en_names[0]}的工具变量，第一阶段 F 为 {num(r['first'][0]['F'])}"
          + ("，低于 10，存在弱工具变量问题，第二阶段结果要谨慎解读。" if weak else "，大于 10，不存在明显的弱工具变量问题。")
          + f"第二阶段{en_names[0]}的系数为 {num(c['b'], 4)}，" + (f"在 {lv} 的水平上显著。" if lv else f"不显著（p = {pv(c['p'])}）。"), draft=True)
    if kz > ke:
        rep.p(f"工具变量 {kz} 个多于内生变量 {ke} 个，可以做过度识别检验（Hansen J），Stata 的 ivreghdfe 会直接报，见 .do 文件。")
    ctr = " ".join([st.v(v) for v in nx] + [f"i.{st.v(cc, True)}" for cc in (a.cat or [])])
    en_s = " ".join(st.v(v) for v in a.endog)
    iv_s = " ".join(st.v(v) for v in a.iv)
    clS = st.v(a.cluster, True) if a.cluster else None
    opt = f"cluster({clS})" if clS else ("robust" if vce == "robust" else "")
    if fes:
        code = f"eststo m{no}: ivreghdfe {sname(yn)} {ctr} ({en_s} = {iv_s}), absorb({' '.join(st.v(f, True) for f in fe_refs)}) {opt} first small"
    else:
        code = f"eststo m{no}: ivregress 2sls {sname(yn)} {ctr} ({en_s} = {iv_s})" + (f", vce(cluster {clS}) small" if clS else (", vce(robust) small" if vce == "robust" else ", small"))
    lines = st.pre + ["* ivreghdfe 没装的：ssc install ivreg2; ssc install ranktest; ssc install ivreghdfe" if fes else "", re.sub(r"\s+", " ", code).strip()]
    if not fes:
        lines.append("estat firststage")
    do.add(f"模型 ({no})：{title}", [x for x in lines if x], [yn] + [data.name(v) for v in list(a.endog) + list(a.iv) + nx])
    rep.save()
    do.save()
    return 0


# ---------- 命令：多模型并排 ----------

def cmd_table(a):
    out = Path(a.out).expanduser() if a.out else None
    if out is None:
        raise hk.UserError("--out 写之前回归用的输出文件夹（「回归结果_数据名」）")
    rep = Report(out, new=False)
    ms = load_models(rep)
    if not ms:
        raise hk.UserError(f"{out} 里没有存过的模型，先跑 reg / did / iv")
    want = a.models or [m["no"] for m in ms]
    pick = []
    for n in want:
        m = next((m for m in ms if m["no"] == n), None)
        if not m:
            raise hk.UserError(f"没有模型 ({n})，有：{'、'.join(str(m['no']) for m in ms)}")
        pick.append(m)
    keep = a.keep
    order = []
    for m in pick:
        for c in m["coefs"]:
            if c["name"] not in order and (not keep or c["name"] in keep or c["name"] == "_cons"):
                order.append(c["name"])
    if "_cons" in order:
        order.remove("_cons")
        order.append("_cons")
    head = [""] + [f"({i + 1})\n{m['y']}" for i, m in enumerate(pick)]
    rows = []
    for nm in order:
        r1, r2 = ["常数项" if nm == "_cons" else nm], [""]
        for m in pick:
            c = next((c for c in m["coefs"] if c["name"] == nm), None)
            r1.append(num(c["b"], a.digits) + star(c["p"]) if c else "")
            r2.append(f"({num(c['se'], a.digits)})" if c else "")
        rows += [r1, r2]
    fes = []
    for m in pick:
        for f in m["fe"]:
            if f not in fes:
                fes.append(f)
    for f in fes:
        rows.append([f"{f}固定效应"] + ["是" if f in m["fe"] else "否" for m in pick])
    rows.append(["观测数"] + [str(m["N"]) for m in pick])
    rows.append(["R²"] + [num(m["R2"], 3) for m in pick])
    if any(m.get("r2w") is not None for m in pick):
        rows.append(["组内 R²"] + [num(m["r2w"], 3) if m.get("r2w") is not None else "" for m in pick])
    se_kind = {m["vce"] + (m["cluster"] or "") for m in pick}
    m0 = pick[0]
    se_t = {"ols": "普通标准误", "robust": "异方差稳健标准误", "cluster": f"按{m0['cluster']}聚类的稳健标准误"}[m0["vce"]] if len(se_kind) == 1 else "各列标准误口径见正文"
    title = a.title or "回归结果"
    rep.h(title)
    rep.table(title, head, rows, f"括号里是{se_t}。* p < 0.1，** p < 0.05，*** p < 0.01。")
    rep.save()
    do_p = rep.dir / "回归代码.do"
    if do_p.exists():
        with open(do_p, "a", encoding="utf-8") as fh:
            fh.write("\n* ---------- 多模型并排表 ----------\n"
                     f"esttab {' '.join('m' + str(m['no']) for m in pick)} using \"回归表.rtf\", replace b({a.digits}) se({a.digits}) "
                     "star(* 0.1 ** 0.05 *** 0.01) r2 nogaps compress\n")
    return 0


# ---------- 公用：画图字体 ----------

def plt_setup():
    import logging
    import os
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import font_manager
    logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)
    win = os.environ.get("WINDIR", "C:" + "\\Windows")
    cands = [win + "\\Fonts\\msyh.ttc", win + "\\Fonts\\simhei.ttf", "/System/Library/Fonts/PingFang.ttc", "/System/Library/Fonts/Hiragino Sans GB.ttc",
             "/System/Library/Fonts/STHeiti Medium.ttc", "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc"]
    fam = []
    for p in cands:
        if os.path.exists(p):
            try:
                font_manager.fontManager.addfont(p)
                fam.append(font_manager.FontProperties(fname=p).get_name())
                break
            except Exception:  # noqa: BLE001
                continue
    plt.rcParams["font.family"] = fam + ["DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    return plt


def doctor():
    print(f"Python {platform.python_version()}（{platform.system()}）")
    import numpy
    import scipy
    import matplotlib
    import docx  # noqa: F401
    import openpyxl  # noqa: F401
    print(f"numpy {numpy.__version__}，scipy {scipy.__version__}，matplotlib {matplotlib.__version__}，Word、Excel 组件：有")
    print("这个技能在本机算，不用装 Stata；不联网、不用 Key，数据不上传。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="st.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def mk(name, help_, out=True):
        c = s.add_parser(name, help=help_)
        c.add_argument("data")
        c.add_argument("--sheet")
        if out:
            c.add_argument("--out", help="输出文件夹，默认数据旁边的「回归结果_文件名」")
            c.add_argument("--new", action="store_true", help="另起一份回归结果.docx（默认追加）")
        return c

    def se_opts(c):
        c.add_argument("--robust", action="store_true", help="异方差稳健标准误")
        c.add_argument("--cluster", help="按这个变量聚类的标准误")
        c.add_argument("--title")

    def did_opts(c):
        c.add_argument("--y", required=True)
        c.add_argument("--id", help="个体（公司、城市、省）")
        c.add_argument("--time", help="时间（年份）")
        c.add_argument("--treat", help="处理组 1 / 对照组 0")
        c.add_argument("--post", help="政策后 1 / 政策前 0")
        c.add_argument("--year", type=float, help="政策开始那年（一刀切时代替 --post）")
        c.add_argument("--first", help="首次受政策影响的年份这一列（交错 DID；空着 = 一直没受影响）")
        c.add_argument("--x", nargs="+", help="控制变量")
        c.add_argument("--cat", nargs="+", help="分类控制变量（自动哑变量）")
        c.add_argument("--no-fe", action="store_true", help="不加个体、时间固定效应（经典 2×2 DID）")
        c.add_argument("--robust", action="store_true", help="稳健标准误（默认按个体聚类）")
        c.add_argument("--cluster", help="聚类变量（默认 --id）")
        c.add_argument("--title")

    mk("vars", "看有哪些变量", out=False)
    c = mk("panel", "看面板结构：个体、时间、是否平衡、有没有重复", out=False)
    c.add_argument("--id", required=True)
    c.add_argument("--time", required=True)
    mk("describe", "描述性统计表").add_argument("--vars", nargs="+", required=True)
    c = mk("corr", "相关系数矩阵（下三角带星号）")
    c.add_argument("--vars", nargs="+", required=True)
    c.add_argument("--spearman", action="store_true")
    c = mk("winsor", "缩尾 / 截尾，存成新的 Excel", out=False)
    c.add_argument("--vars", nargs="+", required=True)
    c.add_argument("--cuts", nargs=2, type=float, default=[1, 99])
    c.add_argument("--trim", action="store_true", help="截尾（删掉）而不是缩尾")
    c.add_argument("--by", help="分组缩尾（比如按年份）")
    c.add_argument("--replace", action="store_true", help="直接替换原列（默认加 _w 新列）")
    c.add_argument("--out")
    c = mk("reg", "OLS 回归，可加稳健 / 聚类标准误、多维固定效应")
    c.add_argument("--y", required=True)
    c.add_argument("--x", nargs="+")
    c.add_argument("--cat", nargs="+", help="分类变量（自动哑变量，第一类做参照）")
    c.add_argument("--fe", nargs="+", help="吸收的固定效应（个体、年份、行业……）")
    c.add_argument("--focus", nargs="+", help="解读里只说这几个核心变量")
    c.add_argument("--vif", action="store_true", help="加方差膨胀因子")
    se_opts(c)
    did_opts(mk("did", "双重差分 DID（经典 2×2、双向固定效应、交错）"))
    c = mk("event", "事件研究：平行趋势检验 + 动态效应图")
    did_opts(c)
    c.add_argument("--window", nargs=2, type=int, default=[-4, 4])
    c.add_argument("--ref", type=int, default=-1, help="基准期（默认政策前一期 -1）")
    c = mk("placebo", "安慰剂检验：随机分配政策时间重估")
    did_opts(c)
    c.add_argument("--reps", type=int, default=500)
    c.add_argument("--seed", type=int, default=2026)
    c = mk("iv", "工具变量 2SLS（第一阶段 F）")
    c.add_argument("--y", required=True)
    c.add_argument("--endog", nargs="+", required=True, help="内生变量")
    c.add_argument("--iv", nargs="+", required=True, help="工具变量")
    c.add_argument("--x", nargs="+", help="外生控制变量")
    c.add_argument("--cat", nargs="+")
    c.add_argument("--fe", nargs="+")
    se_opts(c)
    c = s.add_parser("table", help="把存过的几个模型并排成一张论文表")
    c.add_argument("--out", required=True, help="回归结果文件夹")
    c.add_argument("--models", nargs="+", type=int)
    c.add_argument("--keep", nargs="+", help="只显示这几个变量")
    c.add_argument("--digits", type=int, default=3)
    c.add_argument("--title")
    return hk.run(p, {"vars": cmd_vars, "panel": cmd_panel, "describe": cmd_describe, "corr": cmd_corr, "winsor": cmd_winsor, "reg": cmd_reg,
                      "did": cmd_did, "event": cmd_event, "placebo": cmd_placebo, "iv": cmd_iv, "table": cmd_table}, argv)


if __name__ == "__main__":
    sys.exit(main())
