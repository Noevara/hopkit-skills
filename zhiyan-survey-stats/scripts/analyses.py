"""逐项分析并写进报告与分析记录。"""
from __future__ import annotations

import re

import numpy as np
import pandas as pd

import advanced as adv
import stats_core as sc
from clean import Cleaned
from loader import UserError
from report import Report

CN = "一二三四五六七八九十"
CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩"


def _cn(n: int) -> str:
    if n <= 10:
        return CN[n - 1]
    if n < 20:
        return "十" + CN[n - 11]
    return CN[n // 10 - 1] + "十" + (CN[n % 10 - 1] if n % 10 else "")


class Ctx:
    def __init__(self, cl: Cleaned, rep: Report, spec: dict):
        self.cl, self.rep, self.f, self.spec = cl, rep, rep.f, spec
        self.md: list[str] = []
        self.checks: list[list[str]] = []      # 分析 / 检查项 / 结果 / 处理
        self.hyps: list[list[str]] = []        # 编号 / 内容 / 结果 / 依据
        self.sec = 0
        self.done: list[str] = []

    def section(self, title):
        self.sec += 1
        rep_no = _cn(self.sec)
        self.rep.heading(f"{rep_no}、{title}")
        self.md += ["", f"## {self.sec}. {title.replace('«', '').replace('»', '')}", ""]

    # ---------- 取变量 ----------
    def is_cat(self, name):
        return name in self.cl.categories

    def col(self, name) -> pd.Series:
        d = self.cl.data
        if name not in d.columns:
            known = [c for c in d.columns if c != "编号"]
            raise UserError(f"分析里用到的变量「{name}」不存在。可用的有：{'、'.join(known)}")
        return d[name]

    def num(self, name) -> pd.Series:
        if self.is_cat(name):
            raise UserError(f"「{name}」是分类变量，不能直接当数值用。分组比较请用 ttest / anova，回归里会自动转成虚拟变量")
        return self.col(name).astype(float)

    def design(self, names: list[str], frame: pd.DataFrame) -> tuple[np.ndarray, list[str], list[str]]:
        """把变量转成回归矩阵：分类变量按第一个类别为参照做虚拟编码。"""
        cols, labels, notes = [], [], []
        for nm in names:
            if self.is_cat(nm):
                cats = [c for c in self.cl.categories[nm] if (frame[nm] == c).any()]
                for c in cats[1:]:
                    cols.append((frame[nm] == c).astype(float).to_numpy())
                    labels.append(f"{nm}：{c}" if len(cats) > 2 else f"{nm}（{c}）")
                notes.append(f"{nm}以「{cats[0]}」为参照")
            else:
                cols.append(frame[nm].astype(float).to_numpy())
                labels.append(nm)
        X = np.column_stack(cols) if cols else np.empty((len(frame), 0))
        return X, labels, notes

    def frame(self, names) -> pd.DataFrame:
        names = list(dict.fromkeys(names))
        fr = pd.DataFrame({n: self.col(n) for n in names}).dropna()
        return fr

    def hyp(self, a: dict, ok: bool, basis: str, dv: str | None = None):
        hs = a.get("hypothesis")
        if not hs:
            return
        multi = isinstance(a.get("dv"), list) and len(a["dv"]) > 1
        for h in hs if isinstance(hs, list) else [hs]:
            if isinstance(h, str):
                h = dict(zip(("id", "text"), h.split("：", 1))) if "：" in h else {"text": h}
            if multi and not h.get("dv"):
                raise UserError(f"这一项分析有多个因变量（{'、'.join(a['dv'])}），hypothesis 里要写 dv 指明检验的是哪一个")
            if dv is not None and h.get("dv") and h["dv"] != dv:
                continue
            self.hyps.append([h.get("id", ""), h.get("text", ""), "支持" if ok else "不支持", basis])


# ======================================================================
# 数据清洗与样本
# ======================================================================

def cleaning(ctx: Ctx):
    cl, f, rep = ctx.cl, ctx.f, ctx.rep
    n_raw, n_ok = len(cl.raw), len(cl.data)
    n_ex = n_raw - n_ok
    ctx.section("数据清洗与样本情况")
    rep.heading("（一）无效问卷剔除", 2)
    if cl.rules:
        parts = [f"{r['rule']} {r['removed']} 份" for r in cl.rules if r["removed"]]
        rep.para(f"本次调查共回收问卷 {n_raw} 份。按预先设定的规则依次筛除无效问卷"
                 + (f"（{'，'.join(parts)}）" if parts else "")
                 + f"，共剔除 {n_ex} 份，得到有效问卷 {n_ok} 份，有效率为 {f.num(n_ok / n_raw * 100)}%。")
        rows = [[r["rule"], r["detail"], str(r["hits"]), str(r["removed"])] for r in cl.rules]
        rows.append(["合计", "", "", str(n_ex)])
        rep.table("无效问卷剔除情况", ["规则", "判定标准", "符合该条的份数", "实际剔除份数"], rows,
                  note="规则按表中顺序依次执行，一份问卷同时符合多条规则时只在第一条计入实际剔除份数；"
                       "每份被剔除问卷的编号和全部原因见「清洗后数据」文件的「剔除记录」表。")
    else:
        rep.para(f"本次调查共回收问卷 {n_raw} 份，未设定剔除规则，全部 {n_raw} 份进入分析。")
    rev = [(s, [nm for c, nm in zip(s.items, s.item_names) if c in s.reverse]) for s in cl.scales]
    rev_txt = "、".join(n for _, ns in rev for n in ns)
    if cl.scales:
        lv = "；".join(f"{s.name}（{s.code}1–{s.code}{len(s.items)}，{s.points} 点计分）" for s in cl.scales)
        rep.para(f"量表计分：{lv}。"
                 + (f"反向计分题 {rev_txt} 先按「{cl.scales[0].points + 1} − 原始分」转换，" if rev_txt else "")
                 + "量表得分取各题" + ("平均分" if all(s.score == "mean" for s in cl.scales) else "总分")
                 + "，分数越高表示该特质越明显。")
    ctx.md += [f"- 原始问卷 {n_raw} 份，剔除 {n_ex} 份，有效 {n_ok} 份（有效率 {n_ok / n_raw * 100:.2f}%）"]
    for r in cl.rules:
        ctx.md.append(f"- 规则「{r['rule']}」：{r['detail']}；符合 {r['hits']} 份，按顺序剔除 {r['removed']} 份")
    for s, ns in rev:
        ctx.md.append(f"- 量表「{s.name}」：{len(s.items)} 题，{s.points} 点计分，反向题 {('、'.join(ns)) or '无'}")
        for c, nm in zip(s.items, s.item_names):
            ctx.md.append(f"  - {nm} = {c}" + ("（反向）" if c in s.reverse else ""))
    ctx.md += [f"- {x}" for x in cl.log]


def sample(ctx: Ctx, a: dict):
    cl, f, rep = ctx.cl, ctx.f, ctx.rep
    names = a.get("vars") or [v for v in cl.variables if ctx.is_cat(v)]
    if not names:
        return
    rep.heading("（二）样本基本情况", 2)
    rows, desc = [], []
    for nm in names:
        s = ctx.col(nm)
        if not ctx.is_cat(nm):
            d = sc.describe(s)
            rows.append([nm, "M ± SD", f"{f.num(d['mean'])} ± {f.num(d['sd'])}", f"n = {d['n']}"])
            continue
        tot = s.notna().sum()
        first = True
        for c in cl.categories[nm]:
            k = int((s == c).sum())
            rows.append([nm if first else "", str(c), str(k), f.num(k / tot * 100)])
            first = False
        top = max(cl.categories[nm], key=lambda c: (s == c).sum())
        desc.append(f"{nm}以{top}为主（{f.num((s == top).sum() / tot * 100, 1)}%）")
        if s.isna().any():
            rows.append(["", "缺失", str(int(s.isna().sum())), ""])
    rep.table("样本基本情况（«N» = " + str(len(cl.data)) + "）", ["变量", "类别", "人数", "百分比（%）"], rows)
    if desc:
        rep.para("有效样本中，" + "；".join(desc) + "。")
    ctx.done.append("样本基本情况")


# ======================================================================
# 信度、效度、共同方法偏差
# ======================================================================

def _level_alpha(a):
    return "良好" if a >= 0.8 else "可以接受" if a >= 0.7 else "偏低" if a >= 0.6 else "不理想"


def reliability(ctx: Ctx, a: dict):
    cl, f, rep = ctx.cl, ctx.f, ctx.rep
    scales = [s for s in cl.scales if not a.get("scales") or s.name in a["scales"]]
    if not scales:
        raise UserError("reliability 需要先在 scales 里写量表")
    ctx.section("信度分析")
    res = {s.name: sc.cronbach(cl.data[s.item_names]) for s in scales}
    rows = [[s.name, str(res[s.name]["k"]), f.bnum(res[s.name]["alpha"], 3)] for s in scales]
    rep.table("各量表的 Cronbach's «α» 系数", ["量表", "题项数", "Cronbach's «α»"], rows)
    txt = "、".join(s.name for s in scales)
    vals = "、".join(f.bnum(res[s.name]["alpha"], 3) for s in scales)
    lv = {_level_alpha(res[s.name]["alpha"]) for s in scales}
    tail = (f"均在 {f.bnum(0.8, 2)} 以上，内部一致性良好" if lv == {"良好"}
            else f"均在 {f.bnum(0.7, 2)} 以上，内部一致性可以接受" if lv <= {"良好", "可以接受"}
            else "其中" + "、".join(f"{s.name}（{_level_alpha(res[s.name]['alpha'])}）" for s in scales
                                  if res[s.name]["alpha"] < 0.7) + "低于 " + f.bnum(0.7, 2) + "，解释结果时要谨慎")
    rep.para(f"采用 Cronbach's «α» 系数检验量表的内部一致性。{txt}的 «α» 系数"
             + ("分别为 " if len(scales) > 1 else "为 ") + f"{vals}，{tail}。")
    rows, warn = [], []
    for s in scales:
        r = res[s.name]
        first = True
        for it, raw in zip(r["items"], s.items):
            mark = ""
            if it["citc"] < 0.3:
                mark = "a"
                warn.append(f"{it['item']} 的 CITC 为 {f.bnum(it['citc'], 3)}"
                            + ("（为负，常见原因是反向题没有反向计分，请对照题项说明确认）" if it["citc"] < 0 else ""))
            if it["alpha_if_deleted"] > r["alpha"] + 0.005:
                mark += "b"
            rows.append([s.name if first else "", it["item"] + ("（R）" if raw in s.reverse else ""),
                         f.bnum(it["citc"], 3) + (f"^{mark}" if mark else ""), f.bnum(it["alpha_if_deleted"], 3)])
            first = False
    rep.table("题项总体相关与删除该题后的 «α»", ["量表", "题项", "校正的题项总体相关（CITC）", "删除该题后的 «α»"], rows,
              note="（R）为反向计分题，表中为反向后的结果。CITC 一般应大于 0.3"
                   + ("；a 表示 CITC 低于 0.3" if any("a" in r[2] for r in rows) else "")
                   + ("；b 表示删除该题后 «α» 会升高" if any("b" in r[2] for r in rows) else "") + "。")
    if warn:
        rep.para("需要注意：" + "；".join(warn) + "。本报告没有删除任何题项；是否删题请结合量表来源和理论决定，并在论文里说明。")
    for s in scales:
        r = res[s.name]
        ctx.md.append(f"- {s.name}：α = {r['alpha']:.4f}（n = {r['n']}，{r['k']} 题）")
        for it in r["items"]:
            ctx.md.append(f"  - {it['item']}：M = {it['mean']:.3f}，SD = {it['sd']:.3f}，CITC = {it['citc']:.4f}，"
                          f"删除后 α = {it['alpha_if_deleted']:.4f}")
    ctx.done.append("信度分析")


def _kmo_level(k):
    return ("非常适合" if k >= 0.9 else "适合" if k >= 0.8 else "比较适合" if k >= 0.7
            else "勉强可以" if k >= 0.6 else "不太适合")


def efa(ctx: Ctx, a: dict):
    cl, f, rep = ctx.cl, ctx.f, ctx.rep
    scales = [s for s in cl.scales if not a.get("scales") or s.name in a["scales"]]
    if not scales:
        raise UserError("efa 需要先在 scales 里写量表")
    names = [n for s in scales for n in s.item_names]
    owner = {n: s.name for s in scales for n in s.item_names}
    X = cl.data[names].dropna().to_numpy(float)
    kb = sc.kmo_bartlett(X)
    nf = a.get("n_factors")
    nf = None if nf in (None, "auto") else int(nf)
    r = sc.efa_pca(X, nf)
    k = r["k"]
    ctx.section("效度分析（探索性因子分析）")
    rep.para(f"对 {len(names)} 个量表题项进行探索性因子分析。KMO 值为 {f.bnum(kb['kmo'], 3)}，"
             f"Bartlett 球形检验 «χ»²({kb['df']}) = {f.num(kb['chi2'])}，{f.p(kb['p'])}，"
             f"{_kmo_level(kb['kmo'])}做因子分析。采用主成分分析法提取因子、最大方差法旋转，"
             + (f"按特征值大于 1 提取到 {k} 个因子" if nf is None else f"按理论设定提取 {k} 个因子")
             + f"，累计方差解释率为 {f.num(r['cum_pct'][-1])}%。")
    L = r["loadings"]
    fac_owner = []
    for j in range(k):
        votes = {}
        for i, n in enumerate(names):
            if np.argmax(np.abs(L[i])) == j:
                votes[owner[n]] = votes.get(owner[n], 0) + 1
        fac_owner.append(max(votes, key=votes.get) if votes else "")
    rows, bad, cross = [], [], []
    for i, n in enumerate(names):
        j = int(np.argmax(np.abs(L[i])))
        if fac_owner[j] != owner[n]:
            bad.append(f"{n}（属于{owner[n]}，最高载荷在因子 {j + 1}）")
        if (np.abs(L[i]) >= 0.4).sum() > 1:
            cross.append(n)
        rows.append([n] + [f.bnum(L[i, jj], 3) for jj in range(k)] + [f.bnum(r["communality"][i], 3)])
    rows.append(["特征值（旋转后）"] + [f.num(v, 3) for v in r["ss"]] + [""])
    rows.append(["方差解释率（%）"] + [f.num(v) for v in r["var_pct"]] + [""])
    rows.append(["累计方差解释率（%）"] + [f.num(v) for v in r["cum_pct"]] + [""])
    head = ["题项"] + [f"因子 {j + 1}" + (f"（{fac_owner[j]}）" if fac_owner[j] else "") for j in range(k)] + ["共同度"]
    rep.table("旋转后的因子载荷矩阵", head, rows, note="提取方法：主成分分析；旋转方法：Kaiser 标准化的最大方差法。")
    if k == len(scales) and not bad:
        rep.para(f"提取的 {k} 个因子与 {len(scales)} 个量表一一对应，各题项都在所属量表的因子上载荷最高"
                 + ("" if not cross else f"；{('、'.join(cross))} 在两个因子上的载荷都超过 0.4，存在交叉载荷")
                 + "，量表的结构效度" + ("较好" if not cross else "基本可以接受") + "。")
    else:
        msg = [f"提取的因子数（{k}）与量表数（{len(scales)}）不一致" if k != len(scales) else ""]
        if bad:
            msg.append("以下题项没有落在所属量表的因子上：" + "；".join(bad))
        if cross:
            msg.append(f"{('、'.join(cross))} 存在交叉载荷")
        rep.para("需要注意：" + "；".join(m for m in msg if m) + "。可以尝试按理论设定因子数（n_factors）重新分析，"
                 "或结合量表来源判断是否删题；删题需要在论文中说明理由。")
    if not any(x.get("type") == "cfa" for x in ctx.spec.get("analyses") or []):
        rep.para("说明：探索性因子分析只能初步检验结构效度；如果期刊要求验证性因子分析（CFA）、组合信度（CR）、"
                 "平均方差抽取量（AVE）或区分效度，可以在分析方案里加一项 cfa。", size=10.5)
    ctx.md.append(f"- KMO = {kb['kmo']:.4f}，Bartlett χ²({kb['df']}) = {kb['chi2']:.3f}，p = {kb['p']:.3g}，n = {kb['n']}")
    ctx.md.append(f"- 初始特征值：{', '.join(f'{v:.3f}' for v in r['eigen'][:max(k + 2, 4)])}")
    ctx.md.append(f"- 提取 {k} 个因子，累计方差解释率 {r['cum_pct'][-1]:.3f}%")
    ctx.done.append("探索性因子分析")


def cmb(ctx: Ctx, a: dict):
    cl, f, rep = ctx.cl, ctx.f, ctx.rep
    names = [n for s in cl.scales for n in s.item_names]
    if not names:
        raise UserError("cmb 需要先在 scales 里写量表")
    X = cl.data[names].dropna().to_numpy(float)
    r = sc.efa_pca(X, None, rotate=False)
    first = r["init_pct"][0]
    n_gt1 = int((np.array(r["eigen"]) > 1).sum())
    ctx.section("共同方法偏差检验")
    ok = first < 40
    rep.para(f"数据均来自被试自评，采用 Harman 单因素检验考察共同方法偏差。对全部 {len(names)} 个量表题项进行未旋转的探索性因子分析，"
             f"特征值大于 1 的因子共 {n_gt1} 个，第一个因子解释的变异量为 {f.num(first)}%，"
             + ("小于 40% 的临界标准，说明本研究不存在严重的共同方法偏差。" if ok
                else "超过 40% 的临界标准，可能存在较严重的共同方法偏差，解释结果时要谨慎，并在论文局限中说明。"))
    ctx.md.append(f"- Harman 单因素：特征值 > 1 的因子 {n_gt1} 个，第一因子解释 {first:.3f}%")
    ctx.done.append("共同方法偏差检验")


# ======================================================================
# 描述统计与相关
# ======================================================================

def describe_corr(ctx: Ctx, a: dict):
    cl, f, rep = ctx.cl, ctx.f, ctx.rep
    names = a.get("vars") or [s.name for s in cl.scales]
    method = a.get("method", "pearson")
    for n in names:
        ctx.num(n)
    fr = pd.DataFrame({n: ctx.num(n) for n in names})
    res = sc.corr(fr, method)
    ctx.section("描述统计与相关分析")
    rows = []
    for i, n in enumerate(names):
        d = sc.describe(fr[n])
        nm = sc.normality(fr[n])
        ctx.checks.append(["描述统计", f"{n}的分布", f"偏度 {f.num(nm['skew'])}，峰度 {f.num(nm['kurt'])}",
                           "近似正态（|偏度| < 2，|峰度| < 7）" if nm["ok"] else "明显偏离正态，相关分析同时参考 Spearman 结果"])
        row = [f"{i + 1}. {n}", f.num(d["mean"]), f.num(d["sd"])]
        for j in range(len(names)):
            if j < i:
                row.append(f.bnum(res["r"][i, j]) + f.stars(res["p"][i, j]))
            elif j == i:
                row.append("1")
            else:
                row.append("")
        rows.append(row)
        ctx.md.append(f"- {n}：n = {d['n']}，M = {d['mean']:.4f}，SD = {d['sd']:.4f}，偏度 {d['skew']:.3f}，峰度 {d['kurt']:.3f}")
    lab = "Pearson" if method == "pearson" else "Spearman"
    rep.table(f"各变量的描述统计与 {lab} 相关系数", ["变量", "«M»", "«SD»"] + [str(j + 1) for j in range(len(names))], rows,
              note=f"«N» = {int(res['n'].max()) if len(names) > 1 else len(fr)}。" + ctx.f.star_note())
    parts = []
    for i in range(len(names)):
        for j in range(i + 1, len(names)):
            r, p = res["r"][i, j], res["p"][i, j]
            ctx.md.append(f"- r({names[i]}, {names[j]}) = {r:.4f}，p = {p:.4g}，n = {res['n'][i, j]}")
            if p < 0.05:
                parts.append(f"{names[i]}与{names[j]}显著{'正' if r > 0 else '负'}相关（«r» = {f.bnum(r)}，{f.p(p)}）")
            else:
                parts.append(f"{names[i]}与{names[j]}的相关不显著（«r» = {f.bnum(r)}，{f.p(p)}）")
    if parts:
        rep.para(f"{lab} 相关分析显示：" + "；".join(parts) + "。")
    if a.get("hypothesis"):
        raise UserError("describe_corr 不判断假设，请把假设写在 regression / mediation 等分析里")
    ctx.done.append("描述统计与相关分析")


# ======================================================================
# 差异检验
# ======================================================================

def _dvs(a):
    dv = a.get("dv")
    if not dv:
        raise UserError(f"{a['type']} 需要写 dv（因变量）")
    return dv if isinstance(dv, list) else [dv]


def _groups(ctx, gname):
    if not ctx.is_cat(gname):
        raise UserError(f"分组变量「{gname}」不是分类变量")
    return ctx.cl.categories[gname]


def ttest(ctx: Ctx, a: dict):
    f, rep = ctx.f, ctx.rep
    g = a.get("group")
    order = _groups(ctx, g)
    if a.get("groups"):
        order = a["groups"]
    if len(order) != 2:
        raise UserError(f"t 检验需要正好两组，「{g}」有 {len(order)} 组：{'、'.join(map(str, order))}。"
                        "多于两组请用 anova，或用 groups 指定要比较的两组")
    dvs = _dvs(a)
    ctx.section(f"{g}差异分析（独立样本 «t» 检验）") if not a.get("_sub") else None
    rows, texts, any_welch = [], [], False
    for dv in dvs:
        y, gg = ctx.num(dv), ctx.col(g)
        r = sc.ttest_ind(y, gg, order)
        st = r[r["use"]]
        welch = r["use"] == "welch"
        any_welch |= welch
        g1, g2 = r["groups"]
        rows.append([dv, f"{f.num(g1['mean'])} ± {f.num(g1['sd'])}", f"{f.num(g2['mean'])} ± {f.num(g2['sd'])}",
                     f.num(st["t"]) + ("^a" if welch else ""), f.pcell(st["p"]), f.num(r["d"])])
        lv = r["levene"]
        ctx.checks.append([f"{g} × {dv}（t 检验）", "方差齐性（Levene）",
                           f"«F» = {f.num(lv['F'])}，{f.p(lv['p'])}",
                           "方差不齐，采用 Welch 校正的 «t» 检验" if welch else "方差齐，采用 Student «t» 检验"])
        small = min(g1["n"], g2["n"]) < 30
        bad_norm = [order[i] for i, nm in enumerate(r["normal"]) if not nm["ok"]]
        ctx.checks.append([f"{g} × {dv}（t 检验）", "正态性",
                           "；".join(f"{order[i]}组偏度 {f.num(nm['skew'])}、峰度 {f.num(nm['kurt'])}" for i, nm in enumerate(r["normal"])),
                           ("偏离正态且样本较小，同时报告 Mann-Whitney «U» 检验" if bad_norm and small
                            else "近似正态" if not bad_norm else "偏离正态，但每组样本量 ≥ 30，«t» 检验较稳健")])
        sig = st["p"] < 0.05
        df_txt = f.num(st["df"]) if welch else str(int(st["df"]))
        tt = (f"{order[0]}（«M» = {f.num(g1['mean'])}，«SD» = {f.num(g1['sd'])}）与{order[1]}（«M» = {f.num(g2['mean'])}，"
              f"«SD» = {f.num(g2['sd'])}）在{dv}上的差异{'显著' if sig else '不显著'}，"
              f"«t»({df_txt}) = {f.num(st['t'])}，{f.p(st['p'])}，Cohen's «d» = {f.num(r['d'])}")
        if sig:
            tt += f"，{order[0] if g1['mean'] > g2['mean'] else order[1]}得分更高"
        if bad_norm and small:
            mw = r["mannwhitney"]
            tt += f"；Mann-Whitney «U» 检验结果为 «U» = {f.num(mw['U'], 1)}，{f.p(mw['p'])}"
        texts.append(tt)
        ctx.md.append(f"- {dv}：{order[0]} n={g1['n']} M={g1['mean']:.4f} SD={g1['sd']:.4f}；{order[1]} n={g2['n']} M={g2['mean']:.4f} "
                      f"SD={g2['sd']:.4f}；Levene F={lv['F']:.4f} p={lv['p']:.4g}；Student t={r['student']['t']:.4f} "
                      f"df={r['student']['df']:.0f} p={r['student']['p']:.4g}；Welch t={r['welch']['t']:.4f} "
                      f"df={r['welch']['df']:.3f} p={r['welch']['p']:.4g}；采用 {r['use']}；d={r['d']:.4f}；"
                      f"Mann-Whitney U={r['mannwhitney']['U']:.1f} p={r['mannwhitney']['p']:.4g}")
        ctx.hyp(a, sig, f"«t» = {f.num(st['t'])}，{f.p(st['p'])}", dv)
    n1 = int((ctx.col(g) == order[0]).sum())
    n2 = int((ctx.col(g) == order[1]).sum())
    note = "表中为 «M» ± «SD»。" + ("a 表示方差不齐，报告 Welch 校正的 «t» 检验结果。" if any_welch else "")
    rep.table(f"不同{g}在各变量上的差异", ["变量", f"{order[0]}（«n» = {n1}）", f"{order[1]}（«n» = {n2}）", "«t»", "«p»", "Cohen's «d»"],
              rows, note=note)
    rep.para("独立样本 «t» 检验显示：" + "；".join(texts) + "。")
    ctx.done.append(f"{g}差异（t 检验）")


def anova(ctx: Ctx, a: dict):
    f, rep = ctx.f, ctx.rep
    g = a.get("group")
    order = a.get("groups") or _groups(ctx, g)
    if len(order) < 3:
        raise UserError(f"「{g}」只有 {len(order)} 组，两组比较请用 ttest")
    dvs = _dvs(a)
    ctx.section(f"{g}差异分析（单因素方差分析）")
    rows, texts, any_welch = [], [], False
    label = {lv: CIRCLED[i] if i < len(CIRCLED) else str(i + 1) for i, lv in enumerate(order)}
    for dv in dvs:
        r = sc.anova_oneway(ctx.num(dv), ctx.col(g), list(order))
        welch = r["use"] == "welch"
        any_welch |= welch
        st = r["welch"] if welch else r["anova"]
        sig_pairs = [p for p in r["posthoc"] if p["p"] < 0.05]
        post_txt = "，".join(f"{label[p['a']] if p['diff'] > 0 else label[p['b']]} > {label[p['b']] if p['diff'] > 0 else label[p['a']]}"
                             for p in sig_pairs) if st["p"] < 0.05 else ""
        bygrp = {x["name"]: x for x in r["groups"]}
        rows.append({"ms": {lv: f"{f.num(bygrp[lv]['mean'])} ± {f.num(bygrp[lv]['sd'])}" if lv in bygrp else "—" for lv in order},
                     "F": f.num(st["F"]) + ("^a" if welch else ""), "p": f.pcell(st["p"]),
                     "eta": f.bnum(r["eta2"], 3), "post": post_txt or "—"})
        lv = r["levene"]
        ctx.checks.append([f"{g} × {dv}（方差分析）", "方差齐性（Levene）",
                           f"«F»({lv['df1']}, {lv['df2']}) = {f.num(lv['F'])}，{f.p(lv['p'])}",
                           "方差不齐，采用 Welch 方差分析，事后比较用 Games-Howell" if welch
                           else "方差齐，采用单因素方差分析，事后比较用 Tukey HSD"])
        small = min(x["n"] for x in r["groups"]) < 30
        bad = [order[i] for i, nm in enumerate(r["normal"]) if not nm["ok"]]
        ctx.checks.append([f"{g} × {dv}（方差分析）", "正态性",
                           "各组 |偏度| 最大 " + f.num(max(abs(nm["skew"]) for nm in r["normal"])) + "，|峰度| 最大 "
                           + f.num(max(abs(nm["kurt"]) for nm in r["normal"])),
                           ("偏离正态且有组样本较小，同时报告 Kruskal-Wallis 检验" if bad and small
                            else "近似正态" if not bad else "偏离正态，但各组样本量 ≥ 30，方差分析较稳健")])
        sig = st["p"] < 0.05
        df2 = f.num(st["df2"]) if welch else str(int(st["df2"]))
        tt = (f"不同{g}在{dv}上的差异{'显著' if sig else '不显著'}，"
              f"{'Welch ' if welch else ''}«F»({st['df1']}, {df2}) = {f.num(st['F'])}，{f.p(st['p'])}，«η»² = {f.bnum(r['eta2'], 3)}")
        if sig:
            if sig_pairs:
                desc = []
                for p in sig_pairs:
                    hi_, lo_ = (p["a"], p["b"]) if p["diff"] > 0 else (p["b"], p["a"])
                    desc.append(f"{hi_}显著高于{lo_}（{f.p(p['p'])}）")
                tt += f"。{r['posthoc_method']} 事后比较显示，" + "，".join(desc)
            else:
                tt += f"，但 {r['posthoc_method']} 两两比较均未达到显著水平"
        if bad and small:
            kw = r["kruskal"]
            tt += f"；Kruskal-Wallis 检验 «H»({kw['df']}) = {f.num(kw['H'])}，{f.p(kw['p'])}"
        texts.append(tt)
        gs = "；".join(f"{x['name']} n={x['n']} M={x['mean']:.4f} SD={x['sd']:.4f}" for x in r["groups"])
        ctx.md.append(f"- {dv}：{gs}")
        ctx.md.append(f"  - Levene F({lv['df1']},{lv['df2']})={lv['F']:.4f} p={lv['p']:.4g}；ANOVA F={r['anova']['F']:.4f} "
                      f"p={r['anova']['p']:.4g}；Welch F({r['welch']['df1']},{r['welch']['df2']:.3f})={r['welch']['F']:.4f} "
                      f"p={r['welch']['p']:.4g}；η²={r['eta2']:.4f}；采用 {r['use']}；Kruskal-Wallis H={r['kruskal']['H']:.4f} p={r['kruskal']['p']:.4g}")
        for p in r["posthoc"]:
            ctx.md.append(f"  - {r['posthoc_method']}：{p['a']} − {p['b']} = {p['diff']:.4f}，p = {p['p']:.4g}")
        ctx.hyp(a, sig, f"«F» = {f.num(st['F'])}，{f.p(st['p'])}", dv)
    ns = {lv: int((ctx.col(g) == lv).sum()) for lv in order}
    head = ["组别", "«n»"] + dvs
    trows = [[f"{label[lv]} {lv}", str(ns[lv])] + [c["ms"][lv] for c in rows] for lv in order]
    for key, lab in (("F", "«F»"), ("p", "«p»"), ("eta", "«η»²"), ("post", "事后比较")):
        trows.append([lab, ""] + [c[key] for c in rows])
    note = "表中为 «M» ± «SD»。" + ("a 表示方差不齐，报告 Welch 方差分析结果，事后比较用 Games-Howell 法；" if any_welch else "")
    note += "事后比较只列出差异显著（«p» < " + ("." if f.apa else "0.") + "05）的组别。"
    rep.table(f"不同{g}在各变量上的差异", head, trows, note=note)
    rep.para("单因素方差分析显示：" + "；".join(texts) + "。")
    ctx.done.append(f"{g}差异（方差分析）")


def chisq(ctx: Ctx, a: dict):
    f, rep = ctx.f, ctx.rep
    rv, cv = a.get("row"), a.get("col")
    if not rv or not cv:
        raise UserError("chisq 需要写 row 和 col 两个分类变量")
    ro, co = _groups(ctx, rv), _groups(ctx, cv)
    fr = ctx.frame([rv, cv])
    r = sc.chisq(fr[rv], fr[cv], ro, co)
    ctx.section(f"{rv}与{cv}的关系（卡方检验）")
    tab = r["table"]
    rows = []
    for lv in ro:
        tot = tab.loc[lv].sum()
        rows.append([str(lv)] + [f"{int(tab.loc[lv, c])}（{f.num(tab.loc[lv, c] / tot * 100, 1)}%）" for c in co] + [str(int(tot))])
    use_fisher = r["small_share"] > 0.2 and r["fisher_p"] is not None
    p = r["fisher_p"] if use_fisher else r["p"]
    sig = p < 0.05
    rep.table(f"不同{rv}的{cv}分布", [rv] + [str(c) for c in co] + ["合计"], rows,
              note=f"括号内为行百分比。«χ»²({r['df']}) = {f.num(r['chi2'])}，{f.p(r['p'])}，Cramér's «V» = {f.bnum(r['cramer_v'], 3)}"
                   + (f"；Fisher 精确检验 {f.p(r['fisher_p'])}" if use_fisher else "") + "。")
    ctx.checks.append([f"{rv} × {cv}（卡方检验）", "期望频数",
                       f"最小期望频数 {f.num(r['min_expected'])}，期望频数小于 5 的格子占 {f.num(r['small_share'] * 100, 1)}%",
                       "满足要求（不超过 20%）" if r["small_share"] <= 0.2
                       else ("超过 20%，改用 Fisher 精确检验" if r["fisher_p"] is not None
                             else "超过 20%，卡方结果可能不准确，建议合并类别后重新分析")])
    tt = (f"卡方检验显示，不同{rv}的{cv}分布差异{'显著' if sig else '不显著'}，"
          f"«χ»²({r['df']}) = {f.num(r['chi2'])}，{f.p(r['p'])}，Cramér's «V» = {f.bnum(r['cramer_v'], 3)}")
    if use_fisher:
        tt += f"（期望频数偏小，以 Fisher 精确检验为准：{f.p(r['fisher_p'])}）"
    if sig and len(co) == 2:
        target = a.get("focus") if a.get("focus") in co else co[-1]
        pr = {lv: tab.loc[lv, target] / tab.loc[lv].sum() * 100 for lv in ro}
        hi_, lo_ = max(pr, key=pr.get), min(pr, key=pr.get)
        tt += f"。其中{hi_}选择「{target}」的比例最高（{f.num(pr[hi_], 1)}%），{lo_}最低（{f.num(pr[lo_], 1)}%）"
    rep.para(tt + "。")
    ctx.md.append(f"- χ²({r['df']}) = {r['chi2']:.4f}，p = {r['p']:.4g}，V = {r['cramer_v']:.4f}，n = {r['n']}，"
                  f"最小期望频数 {r['min_expected']:.3f}" + (f"，Fisher p = {r['fisher_p']:.4g}" if r["fisher_p"] is not None else ""))
    for lv in ro:
        ctx.md.append(f"  - {lv}：" + "，".join(f"{c} {int(tab.loc[lv, c])}" for c in co))
    ctx.hyp(a, sig, f"«χ»² = {f.num(r['chi2'])}，{f.p(p)}")
    ctx.done.append(f"{rv} × {cv}（卡方检验）")


# ======================================================================
# 回归、中介、调节
# ======================================================================

def regression(ctx: Ctx, a: dict):
    f, rep = ctx.f, ctx.rep
    dv = a.get("dv")
    steps = a.get("steps")
    if not dv or not steps:
        raise UserError("regression 需要写 dv（因变量）和 steps（每一步加入的自变量列表）")
    if steps and not isinstance(steps[0], list):
        steps = [steps]
    allv = [v for s in steps for v in s]
    fr = ctx.frame([dv] + allv)
    y = fr[dv].astype(float).to_numpy()
    models, labels_by_step, notes = [], [], []
    cum: list[str] = []
    for s in steps:
        cum = cum + s
        X, labels, nt = ctx.design(cum, fr)
        models.append(sc.ols(y, X, labels))
        labels_by_step.append(labels)
        notes = nt
    ctx.section(f"{dv}的影响因素（{'分层' if len(steps) > 1 else ''}回归分析）")
    all_labels = labels_by_step[-1]
    head = ["变量"]
    head2 = [""]
    for i in range(len(models)):
        head += [f"模型 {i + 1}", None]
        head2 += ["«β»", "«t»"]
    rows = []
    for lab in all_labels:
        row = [lab]
        for m in models:
            c = next((c for c in m["coefs"] if c["name"] == lab), None)
            row += ([f.bnum(c["beta"], 3) + f.stars(c["p"]), f.num(c["t"])] if c else ["", ""])
        rows.append(row)
    rows.append(["«R»²"] + sum(([f.bnum(m["r2"], 3), ""] for m in models), []))
    rows.append(["调整后 «R»²"] + sum(([f.bnum(m["adj_r2"], 3), ""] for m in models), []))
    chs = [None] + [sc.r2_change(models[i - 1], models[i]) for i in range(1, len(models))]
    if len(models) > 1:
        rows.append(["Δ«R»²"] + sum(([("—" if ch is None else f.bnum(ch["dr2"], 3) + f.stars(ch["p"])), ""] for ch in chs), []))
    rows.append(["«F»"] + sum(([f.num(m["F"]) + f.stars(m["p"]), ""] for m in models), []))
    rep.table(f"{dv}的回归分析（«N» = {len(fr)}）", head, rows, header2=head2,
              note=f"因变量为{dv}；表中为标准化回归系数 «β»。" + ("；".join(notes) + "。" if notes else "") + f.star_note())
    last = models[-1]
    mx_vif = max((c["vif"] for c in last["coefs"][1:]), default=1)
    ctx.checks.append([f"{dv} 回归", "多重共线性（VIF）", f"最大 VIF = {f.num(mx_vif)}",
                       "VIF < 5，不存在严重共线性" if mx_vif < 5 else "VIF ≥ 5，存在共线性，解释单个系数要谨慎"])
    bp = last["bp"]
    changed = [c["name"] for c in last["coefs"][1:] if (c["p"] < 0.05) != (c["p_hc3"] < 0.05)]
    ctx.checks.append([f"{dv} 回归", "异方差（Breusch-Pagan）", f"«χ»²({bp['df']}) = {f.num(bp['chi2'])}，{f.p(bp['p'])}",
                       "未发现明显异方差" if bp["p"] >= 0.05 else
                       ("存在异方差；改用 HC3 稳健标准误后各系数的显著性不变" if not changed
                        else f"存在异方差；改用 HC3 稳健标准误后 {'、'.join(changed)} 的显著性发生变化，结论以稳健标准误为准")])
    rn = last["resid"]
    ctx.checks.append([f"{dv} 回归", "残差正态性", f"偏度 {f.num(rn['skew'])}，峰度 {f.num(rn['kurt'])}",
                       "近似正态" if rn["ok"] else "残差偏离正态，样本较大时系数检验仍较稳健"])
    texts = []
    for i, m in enumerate(models):
        new = labels_by_step[i] if i == 0 else [l for l in labels_by_step[i] if l not in labels_by_step[i - 1]]
        sig_new = [c for c in m["coefs"] if c["name"] in new]
        seg = "；".join(f"{c['name']}{'显著' + ('正' if c['beta'] > 0 else '负') + '向预测' if c['p'] < 0.05 else '的预测作用不显著'}"
                       f"{dv if c['p'] < 0.05 else ''}（«β» = {f.bnum(c['beta'], 3)}，«t» = {f.num(c['t'])}，{f.p(c['p'])}）"
                       for c in sig_new)
        if i == 0:
            texts.append(f"模型 1 纳入{'、'.join(steps[0])}，可解释{dv}变异的 {f.num(m['r2'] * 100)}%"
                         f"（«F»({m['df1']}, {m['df2']}) = {f.num(m['F'])}，{f.p(m['p'])}），{seg}")
        else:
            ch = chs[i]
            texts.append(f"模型 {i + 1} 加入{'、'.join(steps[i])}后，解释量增加 {f.num(ch['dr2'] * 100)}%"
                         f"（Δ«R»² = {f.bnum(ch['dr2'], 3)}，Δ«F»({ch['df1']}, {ch['df2']}) = {f.num(ch['F'])}，{f.p(ch['p'])}），{seg}")
    rep.para("回归分析结果显示：" + "。".join(texts) + "。")
    for i, m in enumerate(models):
        ctx.md.append(f"- 模型 {i + 1}：R² = {m['r2']:.4f}，调整 R² = {m['adj_r2']:.4f}，F({m['df1']},{m['df2']}) = {m['F']:.4f}，p = {m['p']:.4g}"
                      + (f"；ΔR² = {chs[i]['dr2']:.4f}，ΔF = {chs[i]['F']:.4f}，p = {chs[i]['p']:.4g}" if chs[i] else ""))
        for c in m["coefs"]:
            ctx.md.append(f"  - {c['name']}：B = {c['B']:.4f}，SE = {c['SE']:.4f}，β = {c['beta']:.4f}，t = {c['t']:.4f}，"
                          f"p = {c['p']:.4g}，VIF = {c['vif']:.3f}，HC3 p = {c['p_hc3']:.4g}")
    hs = a.get("hypothesis")
    if hs:
        for h in hs if isinstance(hs, list) else [hs]:
            test = h.get("test") if isinstance(h, dict) else None
            if not test:
                raise UserError("regression 的 hypothesis 要写 test（检验哪个自变量）和 expect（正向 / 负向，可不写）")
            c = next((c for c in last["coefs"] if c["name"] == test), None)
            if c is None:
                raise UserError(f"hypothesis 的 test「{test}」不是模型里的自变量；分类变量请写虚拟变量名，如 {all_labels[:3]}")
            exp = (h.get("expect") or "").strip()
            ok = c["p"] < 0.05 and (not exp or (exp.startswith("正") and c["beta"] > 0) or (exp.startswith("负") and c["beta"] < 0))
            ctx.hyps.append([h.get("id", ""), h.get("text", ""), "支持" if ok else "不支持",
                             f"«β» = {f.bnum(c['beta'], 3)}，{f.p(c['p'])}"])
    ctx.done.append(f"{dv}回归分析")


def _zs(v):
    return (v - v.mean()) / v.std(ddof=1)


def mediation(ctx: Ctx, a: dict):
    f, rep = ctx.f, ctx.rep
    x, m, y = a.get("x"), a.get("m"), a.get("y")
    if isinstance(m, list):
        if len(m) > 1:
            return adv.multi_mediation(ctx, a, serial=False)
        m = m[0] if m else None
    if not (x and m and y):
        raise UserError("mediation 需要写 x（自变量）、m（中介变量）、y（因变量）")
    covs = a.get("covariates") or []
    boot = int(a.get("boot", 5000))
    seed = int(a.get("seed", 2026))
    std = bool(a.get("standardize", False))
    fr = ctx.frame([x, m, y] + covs)
    xv, mv, yv = (fr[v].astype(float).to_numpy() for v in (x, m, y))
    if std:
        xv, mv, yv = _zs(xv), _zs(mv), _zs(yv)
    C, clabels, cnotes = ctx.design(covs, fr)
    if std and C.shape[1]:
        C = np.column_stack([_zs(C[:, j]) if not set(np.unique(C[:, j])) <= {0.0, 1.0} else C[:, j] for j in range(C.shape[1])])
    r = sc.mediation(xv, mv, yv, C, boot, seed)
    ctx.section(f"{m}的中介作用")
    coef = "«β»" if std else "«B»"
    head = ["结果变量", "预测变量", "拟合指标", None, None, "系数显著性", None]
    head2 = ["", "", "«R»", "«R»²", "«F»", coef, "«t»"]
    rows = []
    for title, mod, names in [(y, r["model_total"], [x] + clabels), (m, r["model_m"], [x] + clabels),
                              (y, r["model_y"], [x, m] + clabels)]:
        first = True
        for c, nm in zip(mod["coefs"][1:], names):
            rows.append([title if first else "", nm,
                         f.bnum(np.sqrt(mod["r2"]), 3) if first else "", f.bnum(mod["r2"], 3) if first else "",
                         (f.num(mod["F"]) + f.stars(mod["p"])) if first else "",
                         f.num(c["B"], 3) + f.stars(c["p"]), f.num(c["t"])])
            first = False
    rep.table("中介模型的回归分析", head, rows, header2=head2,
              note=("各变量均已标准化。" if std else "表中为非标准化系数。") + ("；".join(cnotes) + "。" if cnotes else "")
                   + f.star_note())
    ind, dr, tot = r["indirect"], r["direct"], r["total"]
    ratio = r["ratio"]
    rows = [["总效应", f.num(tot["effect"], 3), f.num(tot["se"], 3), f.num(tot["llci"], 3), f.num(tot["ulci"], 3), ""],
            ["直接效应", f.num(dr["effect"], 3), f.num(dr["se"], 3), f.num(dr["llci"], 3), f.num(dr["ulci"], 3),
             f.num(dr["effect"] / tot["effect"] * 100) + "%" if ratio is not None else ""],
            ["间接效应", f.num(ind["effect"], 3), f.num(ind["boot_se"], 3), f.num(ind["llci"], 3), f.num(ind["ulci"], 3),
             f.num(ratio * 100) + "%" if ratio is not None else ""]]
    rep.table("中介效应分解", ["效应", "效应值", "«SE»", "95% CI 下限", "95% CI 上限", "效应占比"], rows,
              note=f"间接效应的标准误和置信区间来自 {boot} 次百分位 Bootstrap 抽样（随机种子 {seed}）；"
                   "总效应和直接效应的标准误和置信区间来自回归。")
    sig_ind = ind["llci"] > 0 or ind["ulci"] < 0
    sig_dir = dr["p"] < 0.05
    kind = ("部分中介" if sig_dir else "完全中介") if sig_ind else ""
    tt = (f"采用 PROCESS 模型 4 的方法，以{x}为自变量、{m}为中介变量、{y}为因变量"
          + (f"，控制{'、'.join(covs)}" if covs else "") + f"，进行 {boot} 次 Bootstrap 抽样检验中介效应。"
          f"{x}对{m}的影响（路径 «a»）{'显著' if r['a']['p'] < 0.05 else '不显著'}（{coef} = {f.num(r['a']['B'], 3)}，{f.p(r['a']['p'])}），"
          f"{m}对{y}的影响（路径 «b»）{'显著' if r['b']['p'] < 0.05 else '不显著'}（{coef} = {f.num(r['b']['B'], 3)}，{f.p(r['b']['p'])}）。"
          f"间接效应为 {f.num(ind['effect'], 3)}，95% 置信区间为 {f.ci(ind['llci'], ind['ulci'], 3)}，"
          + (f"不包含 0，说明{m}的中介效应显著" + (f"，占总效应的 {f.num(ratio * 100)}%" if ratio is not None else "")
             if sig_ind else f"包含 0，说明{m}的中介效应不显著")
          + f"。控制{m}后，{x}对{y}的直接效应{'仍然显著' if sig_dir else '不显著'}（{coef} = {f.num(dr['effect'], 3)}，{f.p(dr['p'])}）"
          + (f"，{m}在{x}与{y}之间起{kind}作用" if kind else "") + "。")
    rep.para(tt)
    if ratio is None and sig_ind:
        rep.para("间接效应与总效应方向相反（遮掩效应），这时不计算效应占比。", size=10.5)
    ctx.checks.append([f"{x} → {m} → {y}（中介）", "间接效应检验", f"{boot} 次百分位 Bootstrap，种子 {seed}",
                       "Bootstrap 置信区间不要求间接效应服从正态分布"])
    ctx.md.append(f"- n = {r['n']}；a = {r['a']['B']:.4f}（p = {r['a']['p']:.4g}），b = {r['b']['B']:.4f}（p = {r['b']['p']:.4g}），"
                  f"c = {tot['effect']:.4f}（p = {tot['p']:.4g}），c' = {dr['effect']:.4f}（p = {dr['p']:.4g}）")
    ctx.md.append(f"- 间接效应 = {ind['effect']:.4f}，Boot SE = {ind['boot_se']:.4f}，95% CI [{ind['llci']:.4f}, {ind['ulci']:.4f}]，"
                  f"占比 = {('%.4f' % ratio) if ratio is not None else '不计算'}；standardize = {std}")
    ctx.hyp(a, sig_ind, f"间接效应 95% CI {f.ci(ind['llci'], ind['ulci'], 3)}")
    ctx.done.append(f"{m}的中介作用")


def moderation(ctx: Ctx, a: dict):
    f, rep = ctx.f, ctx.rep
    x, w, y = a.get("x"), a.get("w"), a.get("y")
    if not (x and w and y):
        raise UserError("moderation 需要写 x（自变量）、w（调节变量）、y（因变量）")
    covs = a.get("covariates") or []
    fr = ctx.frame([x, w, y] + covs)
    xv, yv = fr[x].astype(float).to_numpy(), fr[y].astype(float).to_numpy()
    if ctx.is_cat(w):
        cats = [c for c in ctx.cl.categories[w] if (fr[w] == c).any()]
        if len(cats) != 2:
            raise UserError(f"调节变量「{w}」有 {len(cats)} 个类别，目前只支持连续变量或两类变量")
        wv = (fr[w] == cats[1]).astype(float).to_numpy()
        points = [(f"{cats[0]}", 0.0), (f"{cats[1]}", 1.0)]
        wlab = f"{w}（{cats[1]} = 1，{cats[0]} = 0）"
        center_w = False
    else:
        wv = fr[w].astype(float).to_numpy()
        mu, sd = wv.mean(), wv.std(ddof=1)
        points = [("低（«M» − 1«SD»）", mu - sd), ("中（«M»）", mu), ("高（«M» + 1«SD»）", mu + sd)]
        wlab = w
        center_w = True
    C, clabels, cnotes = ctx.design(covs, fr)
    r = sc.moderation(xv, wv, yv, C, points, center=True) if center_w else _moderation_binary(xv, wv, yv, C, points)
    mod = r["model"]
    ctx.section(f"{w}的调节作用")
    names = [x, wlab, f"{x} × {w}"] + clabels
    rows = []
    for c, nm in zip(mod["coefs"][1:], names):
        rows.append([nm, f.num(c["B"], 3), f.num(c["SE"], 3), f.num(c["t"]), f.pcell(c["p"])])
    ch = r["change"]
    rep.table(f"{w}调节作用的回归分析（«N» = {r['n']}）", ["变量", "«B»", "«SE»", "«t»", "«p»"], rows,
              note=f"因变量为{y}；{x}已做均值中心化" + ("、" + w + "也已中心化" if center_w else "")
                   + f"。«R»² = {f.bnum(mod['r2'], 3)}，交互项带来的 Δ«R»² = {f.bnum(ch['dr2'], 3)}，"
                     f"«F»({ch['df1']}, {ch['df2']}) = {f.num(ch['F'])}，{f.p(ch['p'])}。" + ("；".join(cnotes) + "。" if cnotes else ""))
    inter = mod["coefs"][3]
    sig = inter["p"] < 0.05
    rows = [[s["label"], f.num(s["effect"], 3), f.num(s["se"], 3), f.num(s["t"]), f.pcell(s["p"]),
             f.ci(s["llci"], s["ulci"], 3)] for s in r["slopes"]]
    rep.table(f"不同{w}水平下{x}对{y}的简单斜率", [f"{w}", "效应值", "«SE»", "«t»", "«p»", "95% CI"], rows)
    tt = (f"采用 PROCESS 模型 1 的方法检验{w}的调节作用" + (f"（控制{'、'.join(covs)}）" if covs else "") +
          f"。{x}与{w}的交互项{'显著' if sig else '不显著'}（«B» = {f.num(inter['B'], 3)}，«t» = {f.num(inter['t'])}，{f.p(inter['p'])}），"
          f"交互项使解释量增加 {f.num(ch['dr2'] * 100)}%")
    if sig:
        ss = "；".join(f"{s['label']}时，{x}对{y}的效应为 {f.num(s['effect'], 3)}（{f.p(s['p'])}）" for s in r["slopes"])
        tt += f"，说明{w}调节了{x}与{y}的关系。简单斜率分析显示：{ss}"
    else:
        tt += f"，说明{w}的调节作用不显著"
    rep.para(tt + "。")
    ctx.md.append(f"- n = {r['n']}；交互项 B = {inter['B']:.4f}，SE = {inter['SE']:.4f}，t = {inter['t']:.4f}，p = {inter['p']:.4g}；"
                  f"ΔR² = {ch['dr2']:.4f}，F = {ch['F']:.4f}，p = {ch['p']:.4g}")
    for s in r["slopes"]:
        ctx.md.append(f"  - 简单斜率 {s['label']}（W = {s['w']:.4f}）：{s['effect']:.4f}，SE = {s['se']:.4f}，p = {s['p']:.4g}")
    ctx.hyp(a, sig, f"交互项 «B» = {f.num(inter['B'], 3)}，{f.p(inter['p'])}")
    ctx.done.append(f"{w}的调节作用")


def _moderation_binary(x, w, y, C, points):
    n = len(y)
    xc = x - x.mean()
    cn = [f"C{i}" for i in range(C.shape[1])]
    full = sc.ols(y, np.column_stack([xc, w, xc * w, C]), ["X", "W", "XW"] + cn)
    base = sc.ols(y, np.column_stack([xc, w, C]), ["X", "W"] + cn)
    ch = sc.r2_change(base, full)
    V, b = full["cov"], full["b"]
    from scipy import stats as st
    tcrit = st.t.ppf(0.975, full["df2"])
    slopes = []
    for label, wv in points:
        est = b[1] + b[3] * wv
        se = np.sqrt(V[1, 1] + wv ** 2 * V[3, 3] + 2 * wv * V[1, 3])
        t = est / se
        slopes.append({"label": label, "w": wv, "effect": float(est), "se": float(se), "t": float(t),
                       "p": float(2 * st.t.sf(abs(t), full["df2"])), "llci": float(est - tcrit * se), "ulci": float(est + tcrit * se)})
    return {"n": n, "model": full, "change": ch, "slopes": slopes, "centered": True}


# ======================================================================

def hypotheses(ctx: Ctx):
    if not ctx.hyps:
        return
    ctx.section("研究假设检验结果汇总")
    if all(h[0] for h in ctx.hyps):
        ctx.hyps.sort(key=lambda h: [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", h[0])])
    ctx.rep.table("研究假设检验结果", ["编号", "假设内容", "结果", "依据"], ctx.hyps)
    n_ok = sum(h[2] == "支持" for h in ctx.hyps)
    no = [h[0] or h[1] for h in ctx.hyps if h[2] != "支持"]
    ctx.rep.para(f"{len(ctx.hyps)} 项假设中，{n_ok} 项得到支持" + (f"，{('、'.join(no))} 未得到支持" if no else "") + "。"
                 "未得到支持的假设同样是研究结果，建议在讨论部分分析可能的原因。")
    for h in ctx.hyps:
        ctx.md.append(f"- {h[0]} {h[1]}：{h[2]}（{h[3].replace('«', '').replace('»', '')}）")


def appendix(ctx: Ctx, command: str):
    if ctx.checks:
        ctx.section("附录：检验前提检查记录")
        ctx.rep.table("各项检验的前提检查", ["分析", "检查项", "结果", "处理"], ctx.checks)
        for c in ctx.checks:
            ctx.md.append("- " + " | ".join(x.replace("«", "").replace("»", "") for x in c))
    ctx.rep.heading("复跑方法", 2)
    ctx.rep.para(f"本报告由分析方案文件和原始数据自动生成，不手工改动任何数字。重新运行下面的命令可以得到完全相同的结果"
                 f"（Bootstrap 使用固定随机种子）：", indent=True, size=10.5)
    ctx.rep.para(command, indent=False, size=9)


RUNNERS = {"sample": sample, "reliability": reliability, "efa": efa, "cmb": cmb, "describe_corr": describe_corr,
           "ttest": ttest, "anova": anova, "chisq": chisq, "regression": regression, "mediation": mediation,
           "moderation": moderation, "item_analysis": adv.item_analysis, "cfa": adv.cfa,
           "chain_mediation": adv.chain_mediation, "moderated_mediation": adv.moderated_mediation}
