"""SPSS 常用分析（本机）：描述统计、频数、正态性检验、t 检验、方差分析（事后比较）、卡方检验、相关、
线性回归、Logistic 回归、非参数检验。口径对齐 SPSS，出三线表 Word 和结果段落草稿。不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import platform
import sys
from pathlib import Path

import hk_route as hk
import sp_data as D
import sp_report as R
import sp_stats as S
from sp_report import num, nr, pv, pw, star


def start(a):
    R.APA = bool(getattr(a, "apa", False))
    data = D.load(a.data, a.sheet)
    out = Path(a.out).expanduser() if a.out else data.path.with_name(f"统计结果_{data.path.stem}")
    return data, R.Report(out, new=a.new)


def note_drop(rep, drop, total):
    if drop:
        rep.p(f"（有 {drop} 条记录在这几个变量上有缺失，按列表删除，实际用 {total - drop} 条。）")


def two_groups(data, y, by, groups):
    (yy,), (gg,), drop = data.frame([y], [by])
    lv = S.order_levels(gg)
    if groups:
        miss = [g for g in groups if g not in lv]
        if miss:
            raise hk.UserError(f"「{data.name(by)}」里没有 {'、'.join(miss)}，有：{'、'.join(lv[:20])}")
        lv = groups
    if len(lv) != 2:
        raise hk.UserError(f"「{data.name(by)}」有 {len(lv)} 类（{'、'.join(lv[:10])}）：两组比较用 --groups 挑两类，三组及以上用 anova")
    sp = S.split(yy, gg, lv)
    return sp, drop


def check_normal(rep, groups):
    bad = []
    for k, v in groups.items():
        if 3 <= len(v) < 50:
            r = S.normality(v)
            if r["p"] < 0.05:
                bad.append(f"{k}（W = {num(r['W'], 3)}，{pw(r['p'])}）")
    return bad


# ---------------------------------------------------------------- 看数据


def cmd_vars(a):
    data = D.load(a.data, a.sheet)
    print(f"{data.path.name}：{len(data.rows)} 行（记录），{len(data.names)} 列（变量）")
    for i, n in enumerate(data.names, 1):
        raw = data.raw(n)
        miss = sum(D.is_missing(v) for v in raw)
        k = data.kind(n)
        vals = [D.label(v) for v in raw if not D.is_missing(v)]
        u = S.order_levels(vals)
        extra = f"{len(u)} 个取值：{'、'.join(u[:8])}{'……' if len(u) > 8 else ''}" if k != "数值" else \
            f"{num(min(D.to_num(v) for v in vals))} ~ {num(max(D.to_num(v) for v in vals))}" if vals else ""
        print(f"  #{i} {n}：{k}，缺失 {miss}；{extra}")
    print("\n列可以写列名，也可以写 #序号。数值写成 1、2 的分类变量（性别 1=男 2=女）会被看成「分类或等级」。")
    return 0


def cmd_describe(a):
    data, rep = start(a)
    rep.h("描述统计")
    rows = []
    for v in a.vars:
        (x,), _, drop = data.frame([v])
        if len(x) < 2:
            raise hk.UserError(f"「{data.name(v)}」有效数值不到 2 个")
        d = S.describe(x)
        rows.append([data.name(v), d["n"], num(d["min"]), num(d["max"]), num(d["mean"]), num(d["sd"]), num(d["median"]),
                     num(d["skew"]), num(d["kurt"])])
    rep.table("描述统计", ["变量", "N", "最小值", "最大值", "M", "SD", "中位数", "偏度", "峰度"], rows,
              "偏度、峰度为 SPSS 口径（样本校正）；绝对值小于 2 和 7 一般可视为近似正态。")
    return rep.save() and 0


def cmd_freq(a):
    data, rep = start(a)
    rep.h("频数分析")
    for v in a.vars:
        _, (x,), drop = data.frame([], [v])
        rows = [[k, n, num(p, 1), num(c, 1)] for k, n, p, c in S.freq(x)]
        rep.table(f"{data.name(v)}的分布（N = {len(x)}）", ["类别", "人数", "百分比（%）", "累计百分比（%）"], rows,
                  f"缺失 {drop} 条，不计入。" if drop else None)
    return rep.save() and 0


def cmd_normal(a):
    data, rep = start(a)
    rep.h("正态性检验")
    rows = []
    for v in a.vars:
        if a.by:
            (x,), (g,), _ = data.frame([v], [a.by])
            parts = S.split(x, g)
        else:
            (x,), _, _ = data.frame([v])
            parts = {"全部": x}
        for k, xs in parts.items():
            r = S.normality(xs)
            rows.append([data.name(v) + ("" if k == "全部" else f"（{k}）"), r["n"], num(r["skew"]), num(r["kurt"]),
                         num(r["W"], 3), pv(r["p"])])
    rep.table("正态性检验（Shapiro-Wilk）", ["变量", "N", "偏度", "峰度", "W", "p"], rows,
              "p < 0.05 表示偏离正态。样本大（每组 50 以上）时很小的偏离也会显著，结合偏度、峰度和直方图判断。")
    return rep.save() and 0


# ---------------------------------------------------------------- t 检验


def cmd_ttest(a):
    data, rep = start(a)
    sp, drop = two_groups(data, a.y, a.by, a.groups)
    (g1, x1), (g2, x2) = sp.items()
    r = S.t_ind(x1, x2)
    yn, bn = data.name(a.y), data.name(a.by)
    rep.h(f"独立样本 t 检验：{bn}对{yn}的影响")
    note_drop(rep, drop, len(data.rows))
    u = r[r["use"]]
    rep.table(f"不同{bn}的{yn}比较（M ± SD）", ["变量", f"{g1}（n = {r['n1']}）", f"{g2}（n = {r['n2']}）", "t", "df", "p", "Cohen's d"],
              [[yn, f"{num(r['m1'])} ± {num(r['s1'])}", f"{num(r['m2'])} ± {num(r['s2'])}", num(u["t"]) + star(u["p"]),
                num(u["df"], 0 if r["use"] == "st" else 2), pv(u["p"]), num(r["d"])]],
              f"Levene 方差齐性检验 F = {num(r['F_lev'])}，{pw(r['p_lev'])}，"
              + ("方差不齐，用校正的 t 检验（Welch，SPSS「不假定等方差」那一行）。" if r["use"] == "we" else "方差齐，用 SPSS「假定等方差」那一行。")
              + "* p < 0.05，** p < 0.01，*** p < 0.001。")
    hi, lo = (g1, g2) if r["diff"] > 0 else (g2, g1)
    sig = u["p"] < 0.05
    rep.p(f"独立样本 t 检验显示，{g1}（M = {num(r['m1'])}，SD = {num(r['s1'])}）与{g2}（M = {num(r['m2'])}，SD = {num(r['s2'])}）的{yn}"
          + (f"差异显著，t({num(u['df'], 0 if r['use'] == 'st' else 2)}) = {num(u['t'])}，{pw(u['p'])}，Cohen's d = {num(abs(r['d']))}，{hi}显著高于{lo}。"
             if sig else f"差异不显著，t({num(u['df'], 0 if r['use'] == 'st' else 2)}) = {num(u['t'])}，{pw(u['p'])}，Cohen's d = {num(abs(r['d']))}。")
          + f"均值差的 95% 置信区间为 [{num(u['lo'])}, {num(u['hi'])}]。", draft=True)
    bad = check_normal(rep, sp)
    if bad and min(r["n1"], r["n2"]) < 30:
        print(f"⚠ 小样本且不太正态：{'；'.join(bad)}。建议同时报告 Mann-Whitney U 检验（mw 命令）。")
    rep.save()
    return 0


def cmd_paired(a):
    data, rep = start(a)
    (x1, x2), _, drop = data.frame([a.a, a.b])
    r = S.t_paired(x1, x2)
    n1, n2 = data.name(a.a), data.name(a.b)
    rep.h(f"配对样本 t 检验：{n1}与{n2}")
    note_drop(rep, drop, len(data.rows))
    rep.table(f"{n1}与{n2}的比较（n = {r['n']}）", ["", "M ± SD", "差值 M ± SD", "t", "df", "p", "Cohen's dz"],
              [[n1, f"{num(r['m1'])} ± {num(r['s1'])}", f"{num(r['diff'])} ± {num(r['sdd'])}", num(r["t"]) + star(r["p"]), r["df"], pv(r["p"]), num(r["dz"])],
               [n2, f"{num(r['m2'])} ± {num(r['s2'])}", "", "", "", "", ""]],
              f"差值 = {n1} − {n2}；两次测量的相关 r = {nr(r['r'])}。* p < 0.05，** p < 0.01，*** p < 0.001。")
    sig = r["p"] < 0.05
    rep.p(f"配对样本 t 检验显示，{n1}（M = {num(r['m1'])}，SD = {num(r['s1'])}）与{n2}（M = {num(r['m2'])}，SD = {num(r['s2'])}）"
          + (f"差异显著，t({r['df']}) = {num(r['t'])}，{pw(r['p'])}，Cohen's dz = {num(abs(r['dz']))}，{n1 if r['diff'] > 0 else n2}更高。"
             if sig else f"差异不显著，t({r['df']}) = {num(r['t'])}，{pw(r['p'])}。")
          + f"差值的 95% 置信区间为 [{num(r['lo'])}, {num(r['hi'])}]。", draft=True)
    import numpy as np
    bad = check_normal(rep, {"差值": list(np.asarray(x1) - np.asarray(x2))})
    if bad and r["n"] < 30:
        print("⚠ 小样本且差值不太正态，建议同时报告 Wilcoxon 符号秩检验（wilcoxon 命令）。")
    rep.save()
    return 0


def cmd_ttest1(a):
    data, rep = start(a)
    (x,), _, drop = data.frame([a.y])
    r = S.t_one(x, a.mu)
    yn = data.name(a.y)
    rep.h(f"单样本 t 检验：{yn}与 {num(a.mu)} 比较")
    rep.table(f"{yn}与检验值 {num(a.mu)} 的比较", ["变量", "N", "M ± SD", "t", "df", "p", "Cohen's d", "差值 95% CI"],
              [[yn, r["n"], f"{num(r['mean'])} ± {num(r['sd'])}", num(r["t"]) + star(r["p"]), r["df"], pv(r["p"]), num(r["d"]),
                f"[{num(r['lo'])}, {num(r['hi'])}]"]])
    rep.p(f"单样本 t 检验显示，{yn}（M = {num(r['mean'])}，SD = {num(r['sd'])}）"
          + ("显著" + ("高于" if r["mean"] > a.mu else "低于") if r["p"] < 0.05 else "与") + f"检验值 {num(a.mu)}"
          + ("" if r["p"] < 0.05 else "差异不显著") + f"，t({r['df']}) = {num(r['t'])}，{pw(r['p'])}，Cohen's d = {num(abs(r['d']))}。", draft=True)
    rep.save()
    return 0


# ---------------------------------------------------------------- 方差分析


def cmd_anova(a):
    data, rep = start(a)
    (yy,), (gg,), drop = data.frame([a.y], [a.by])
    gs = S.split(yy, gg, a.groups)
    if len(gs) < 3:
        print("· 只有两组：结果和独立样本 t 检验等价（F = t²），一般报 t 检验（ttest）。")
    r = S.anova1(gs)
    yn, bn = data.name(a.y), data.name(a.by)
    rep.h(f"单因素方差分析：{bn}对{yn}的影响")
    note_drop(rep, drop, len(data.rows))
    rows = [[k, n, num(m), num(s)] for k, n, m, s in r["desc"]]
    rep.table(f"不同{bn}的{yn}（描述统计）", [bn, "n", "M", "SD"], rows)
    rep.table(f"不同{bn}的{yn}方差分析", ["来源", "SS", "df", "MS", "F", "p", "η²"],
              [["组间", num(r["ssb"]), r["dfb"], num(r["ssb"] / r["dfb"]), num(r["F"]) + star(r["p"]), pv(r["p"]), nr(r["eta"], 3)],
               ["组内", num(r["ssw"]), r["dfw"], num(r["ssw"] / r["dfw"]), "", "", ""],
               ["总计", num(r["ssb"] + r["ssw"]), r["dfb"] + r["dfw"], "", "", "", ""]],
              f"Levene 方差齐性检验 F({r['dfl'][0]}, {r['dfl'][1]}) = {num(r['F_lev'])}，{pw(r['p_lev'])}"
              + (f"，方差不齐，以 Welch 检验为准：F({r['dfb']}, {num(r['df2w'])}) = {num(r['Fw'])}，{pw(r['pw'])}。" if r["unequal"] else "，方差齐。")
              + f"ω² = {nr(r['omega'], 3)}。")
    F, p, df2 = (r["Fw"], r["pw"], num(r["df2w"])) if r["unequal"] else (r["F"], r["p"], r["dfw"])
    sig = p < 0.05
    txt = (f"单因素方差分析显示，不同{bn}的{yn}" + (f"差异显著，{'Welch ' if r['unequal'] else ''}F({r['dfb']}, {df2}) = {num(F)}，{pw(p)}，η² = {nr(r['eta'], 3)}。"
                                                 if sig else f"差异不显著，F({r['dfb']}, {df2}) = {num(F)}，{pw(p)}，η² = {nr(r['eta'], 3)}。"))
    if sig and r["k"] > 2:
        rows = [[f"{x} − {y}", num(d), num(se), pv(pp) + star(pp)] for x, y, d, se, pp in r["post"]]
        rep.table(f"{yn}的事后多重比较（{r['post_name']}）", ["比较", "均值差", "标准误", "p"], rows,
                  "方差齐用 Tukey HSD，方差不齐用 Games-Howell（SPSS 两种都有）。")
        sigs = [f"{x}{'高于' if d > 0 else '低于'}{y}" for x, y, d, se, pp in r["post"] if pp < 0.05]
        txt += f"事后比较（{r['post_name']}）显示，" + ("、".join(sigs) + "（p < 0.05），其余差异不显著。" if sigs else "两两之间差异都不显著。")
    rep.p(txt, draft=True)
    bad = check_normal(rep, gs)
    if bad and min(len(v) for v in gs.values()) < 30:
        print(f"⚠ 有组小样本且不太正态：{'；'.join(bad)}。建议同时报告 Kruskal-Wallis 检验（kw 命令）。")
    rep.save()
    return 0


# ---------------------------------------------------------------- 卡方


def cmd_chisq(a):
    data, rep = start(a)
    _, (x, y), drop = data.frame([], [a.a, a.b])
    r = S.chisq(x, y)
    an, bn = data.name(a.a), data.name(a.b)
    rep.h(f"卡方检验：{an}与{bn}")
    note_drop(rep, drop, len(data.rows))
    t = r["table"]
    head = [an] + [f"{c}" for c in r["cols"]] + ["合计"]
    rows = []
    for i, rv in enumerate(r["rows"]):
        tot = t[i].sum()
        rows.append([rv] + [f"{t[i, j]}（{num(t[i, j] / tot * 100 if tot else 0, 1)}%）" for j in range(len(r["cols"]))] + [str(tot)])
    rows.append(["合计"] + [str(t[:, j].sum()) for j in range(len(r["cols"]))] + [str(t.sum())])
    use_f = "fisher" in r and r["min_exp"] < 5
    use_y = "fisher" in r and not use_f and r["min_exp"] < 40 and r["n"] < 40
    chi, pp = r["chi"], r["p"]
    note = f"括号内为行百分比。Pearson χ²({r['df']}) = {num(chi)}，{pw(pp)}，Cramér's V = {nr(r['V'], 3)}"
    if "fisher" in r:
        note += f"；连续性校正 χ² = {num(r['yates'])}，{pw(r['p_yates'])}；Fisher 精确检验 {pw(r['fisher'])}；OR = {num(r['OR'])}"
    note += f"。期望频数小于 5 的格子 {r['low']} 个（{num(r['low'] / r['cells'] * 100, 1)}%），最小期望频数 {num(r['min_exp'])}。"
    rep.table(f"{an}与{bn}的交叉表（N = {r['n']}）", head + [f"χ²"], [row + ([num(chi) + star(pp)] if k == 0 else [""]) for k, row in enumerate(rows)], note)
    if use_f:
        stat = f"有期望频数小于 5 的格子，以 Fisher 精确检验为准，{pw(r['fisher'])}"
        sig = r["fisher"] < 0.05
    elif r["low"] / r["cells"] > 0.2:
        stat = f"χ²({r['df']}) = {num(chi)}，{pw(pp)}（但超过 20% 的格子期望频数小于 5，结果不可靠，考虑合并类别）"
        sig = pp < 0.05
        print("⚠ 超过 20% 的格子期望频数小于 5：把人少的类别合并后再做。")
    else:
        stat = f"χ²({r['df']}) = {num(chi)}，{pw(pp)}，Cramér's V = {nr(r['V'], 3)}"
        sig = pp < 0.05
    rep.p(f"卡方检验显示，{an}与{bn}之间" + ("存在显著关联" if sig else "无显著关联") + f"，{stat}。", draft=True)
    rep.save()
    return 0


# ---------------------------------------------------------------- 相关、回归


def cmd_corr(a):
    data, rep = start(a)
    if len(a.vars) < 2:
        raise hk.UserError("相关分析至少写两个变量")
    cols, _, drop = data.frame(a.vars)
    names = [data.name(v) for v in a.vars]
    m = "spearman" if a.spearman else "pearson"
    r, p = S.corr(cols, m)
    rep.h(("Spearman" if a.spearman else "Pearson") + " 相关分析")
    note_drop(rep, drop, len(data.rows))
    rows = []
    for i, nm in enumerate(names):
        d = S.describe(cols[i])
        rows.append([f"{i + 1}. {nm}", num(d["mean"]), num(d["sd"])] +
                    [nr(r[i, j]) + star(p[i, j]) for j in range(i)] + ["1"] + [""] * (len(names) - i - 1))
    rep.table(f"各变量的均值、标准差和相关系数（N = {len(cols[0])}）", ["变量", "M", "SD"] + [str(i + 1) for i in range(len(names))], rows,
              ("Spearman 等级相关。" if a.spearman else "Pearson 相关。") + "* p < 0.05，** p < 0.01，*** p < 0.001（双侧）。")
    pairs = [(names[i], names[j], r[i, j], p[i, j]) for i in range(len(names)) for j in range(i + 1, len(names))]
    sigs = [f"{x}与{y}{'正' if v > 0 else '负'}相关（{'rs' if a.spearman else 'r'} = {nr(v)}，{pw(q)}）" for x, y, v, q in pairs if q < 0.05]
    rep.p(("Spearman 等级" if a.spearman else "Pearson ") + "相关分析显示，" + ("；".join(sigs[:8]) if sigs else "各变量之间相关都不显著") + "。" +
          ("其余相关不显著。" if sigs and len(sigs) < len(pairs) else ""), draft=True)
    rep.save()
    return 0


def xs(data, a):
    if not a.x and not a.cat:
        raise hk.UserError("--x 写数值自变量，--cat 写分类自变量（会自动做成哑变量，第一类做参照）")
    N, C, drop = data.frame([a.y] + (a.x or []), a.cat or [])
    X, names, ref = S.design(N[1:], C, [data.name(v) for v in (a.x or [])], [data.name(v) for v in (a.cat or [])])
    return N[0], X, names, drop


def cmd_reg(a):
    data, rep = start(a)
    y, X, names, drop = xs(data, a)
    r = S.ols(y, X, names)
    yn = data.name(a.y)
    rep.h(f"线性回归：因变量 {yn}")
    note_drop(rep, drop, len(data.rows))
    rows = [[c["name"], num(c["B"]), num(c["se"]), "" if c["name"] == "（常量）" else nr(c["beta"]), num(c["t"]) + star(c["p"]), pv(c["p"]),
             f"[{num(c['lo'])}, {num(c['hi'])}]", "" if c["name"] == "（常量）" else num(c["vif"])] for c in r["coef"]]
    rep.table(f"{yn}的回归分析（N = {r['n']}）", ["变量", "B", "SE", "β", "t", "p", "B 的 95% CI", "VIF"], rows,
              f"R² = {nr(r['R2'], 3)}，调整 R² = {nr(r['adjR2'], 3)}，F({r['df1']}, {r['df2']}) = {num(r['F'])}，{pw(r['p'])}；"
              f"Durbin-Watson = {num(r['dw'])}。* p < 0.05，** p < 0.01，*** p < 0.001。")
    sig = [c for c in r["coef"][1:] if c["p"] < 0.05]
    rep.p(f"以{yn}为因变量做线性回归，模型{'显著' if r['p'] < 0.05 else '不显著'}，F({r['df1']}, {r['df2']}) = {num(r['F'])}，{pw(r['p'])}，"
          f"R² = {nr(r['R2'], 3)}，可解释{yn} {num(r['R2'] * 100, 1)}% 的变异。"
          + ("；".join(f"{c['name']}{'正' if c['B'] > 0 else '负'}向预测{yn}（β = {nr(c['beta'])}，{pw(c['p'])}）" for c in sig) + "。" if sig else "各自变量的预测作用都不显著。"),
          draft=True)
    hv = [c["name"] for c in r["coef"][1:] if c["vif"] > 5]
    if hv:
        print(f"⚠ VIF 大于 5（共线性偏高）：{'、'.join(hv)}，考虑去掉一个或合并。")
    if r["n"] < 10 * r["k"]:
        print(f"⚠ 样本 {r['n']}，自变量 {r['k']} 个，少于 10 倍，结果不稳定。")
    rep.save()
    return 0


def cmd_logit(a):
    data, rep = start(a)
    N, C, drop = data.frame(a.x or [], [a.y] + (a.cat or []))
    if not a.x and not a.cat:
        raise hk.UserError("--x 写数值自变量，--cat 写分类自变量")
    yv = C[0]
    lv = S.order_levels(yv)
    if len(lv) != 2:
        raise hk.UserError(f"因变量要正好两类（是 / 否），「{data.name(a.y)}」有 {len(lv)} 类：{'、'.join(lv[:10])}")
    ev = a.event or lv[1]
    if ev not in lv:
        raise hk.UserError(f"--event 写因变量里的一类：{'、'.join(lv)}")
    y01 = [1.0 if v == ev else 0.0 for v in yv]
    X, names, _ = S.design(N, C[1:], [data.name(v) for v in (a.x or [])], [data.name(v) for v in (a.cat or [])])
    r = S.logit(y01, X, names)
    yn = data.name(a.y)
    rep.h(f"二元 Logistic 回归：{yn}（{ev} = 1）")
    note_drop(rep, drop, len(data.rows))
    rows = [[c["name"], num(c["B"]), num(c["se"]), num(c["wald"]), pv(c["p"]) + star(c["p"]),
             num(c["OR"]), "" if c["name"] == "（常量）" else f"[{num(c['lo'])}, {num(c['hi'])}]"] for c in r["coef"]]
    hl = r["hl"]
    rep.table(f"{yn}的 Logistic 回归（N = {r['n']}，其中{yn} = {ev} 的 {r['n1']} 人）", ["变量", "B", "SE", "Wald χ²", "p", "OR", "OR 的 95% CI"], rows,
              f"模型 χ²({r['df']}) = {num(r['G'])}，{pw(r['p'])}；−2LL = {num(r['m2ll'])}；Cox & Snell R² = {nr(r['cs'], 3)}，"
              f"Nagelkerke R² = {nr(r['nag'], 3)}" + (f"；Hosmer-Lemeshow χ²({hl[1]}) = {num(hl[0])}，{pw(hl[2])}" if hl else "")
              + f"；预测正确率 {num(r['acc'] * 100, 1)}%。OR > 1 表示更可能「{ev}」。")
    sig = [c for c in r["coef"][1:] if c["p"] < 0.05]
    rep.p(f"二元 Logistic 回归显示，模型整体{'显著' if r['p'] < 0.05 else '不显著'}，χ²({r['df']}) = {num(r['G'])}，{pw(r['p'])}，"
          f"Nagelkerke R² = {nr(r['nag'], 3)}。"
          + ("；".join(f"{c['name']}的 OR = {num(c['OR'])}（95% CI [{num(c['lo'])}, {num(c['hi'])}]，{pw(c['p'])}）" for c in sig) + "。" if sig else "各自变量的作用都不显著。"),
          draft=True)
    if r["sep"]:
        print("⚠ 模型没有收敛或系数特别大：可能某个自变量把两类完全分开了（完全分离），这个结果不能用，检查交叉表。")
    if min(r["n1"], r["n"] - r["n1"]) < 10 * r["k"]:
        print(f"⚠ 少的那一类只有 {min(r['n1'], r['n'] - r['n1'])} 人，每个自变量最好对应 10 个以上，结果不稳定。")
    rep.save()
    return 0


# ---------------------------------------------------------------- 非参数


def cmd_mw(a):
    data, rep = start(a)
    sp, drop = two_groups(data, a.y, a.by, a.groups)
    (g1, x1), (g2, x2) = sp.items()
    r = S.mann_whitney(x1, x2)
    yn, bn = data.name(a.y), data.name(a.by)
    rep.h(f"Mann-Whitney U 检验：{bn}对{yn}")
    rep.table(f"不同{bn}的{yn}比较（非参数）", ["组", "n", "中位数", "平均秩"],
              [[g1, r["n1"], num(r["md1"]), num(r["mr1"])], [g2, r["n2"], num(r["md2"]), num(r["mr2"])]],
              f"U = {num(r['U'])}，Z = {num(r['z'])}，{pw(r['p'])}" + (f"（精确 {pw(r['exact'])}）" if r["exact"] is not None else "")
              + f"，效应量 r = {nr(r['r'])}。")
    rep.p(f"Mann-Whitney U 检验显示，{g1}（Mdn = {num(r['md1'])}）与{g2}（Mdn = {num(r['md2'])}）的{yn}"
          + ("差异显著" if r["p"] < 0.05 else "差异不显著") + f"，U = {num(r['U'])}，Z = {num(r['z'])}，{pw(r['p'])}，r = {nr(r['r'])}。", draft=True)
    rep.save()
    return 0


def cmd_kw(a):
    data, rep = start(a)
    (yy,), (gg,), drop = data.frame([a.y], [a.by])
    gs = S.split(yy, gg, a.groups)
    r = S.kruskal(gs)
    yn, bn = data.name(a.y), data.name(a.by)
    rep.h(f"Kruskal-Wallis 检验：{bn}对{yn}")
    rep.table(f"不同{bn}的{yn}比较（非参数）", [bn, "n", "中位数", "平均秩"], [[k, n, num(m), num(mr)] for k, n, m, mr in r["desc"]],
              f"H({r['df']}) = {num(r['H'])}，{pw(r['p'])}，ε² = {nr(r['eps2'], 3)}。")
    txt = f"Kruskal-Wallis 检验显示，不同{bn}的{yn}" + ("差异显著" if r["p"] < 0.05 else "差异不显著") + f"，H({r['df']}) = {num(r['H'])}，{pw(r['p'])}。"
    if r["p"] < 0.05:
        rep.table(f"{yn}的两两比较（Dunn 检验）", ["比较", "Z", "p", "校正 p（Bonferroni）"],
                  [[f"{x} − {y}", num(z), pv(p0), pv(pb) + star(pb)] for x, y, z, p0, pb in r["post"]], "与 SPSS 非参数「成对比较」的口径一致。")
        sigs = [f"{x}与{y}" for x, y, z, p0, pb in r["post"] if pb < 0.05]
        txt += "两两比较（Bonferroni 校正）显示，" + ("、".join(sigs) + "之间差异显著。" if sigs else "两两之间差异都不显著。")
    rep.p(txt, draft=True)
    rep.save()
    return 0


def cmd_wilcoxon(a):
    data, rep = start(a)
    (x1, x2), _, drop = data.frame([a.a, a.b])
    r = S.wilcoxon(x1, x2)
    n1, n2 = data.name(a.a), data.name(a.b)
    rep.h(f"Wilcoxon 符号秩检验：{n1}与{n2}")
    rep.table(f"{n1}与{n2}的比较（非参数，n = {r['n']}）", ["", "中位数", f"{n1} > {n2}", f"{n1} < {n2}", "相同", "Z", "p", "r"],
              [[n1, num(r["md1"]), r["npos"], r["nneg"], r["n0"], num(r["z"]), pv(r["p"]) + star(r["p"]), nr(r["r"])],
               [n2, num(r["md2"]), "", "", "", "", "", ""]])
    rep.p(f"Wilcoxon 符号秩检验显示，{n1}（Mdn = {num(r['md1'])}）与{n2}（Mdn = {num(r['md2'])}）"
          + ("差异显著" if r["p"] < 0.05 else "差异不显著") + f"，Z = {num(r['z'])}，{pw(r['p'])}，r = {nr(r['r'])}。", draft=True)
    rep.save()
    return 0


def doctor():
    print(f"Python {platform.python_version()}（{platform.system()}）")
    import numpy
    import scipy
    import docx  # noqa: F401
    import openpyxl  # noqa: F401
    print(f"numpy {numpy.__version__}，scipy {scipy.__version__}，Word、Excel 组件：有")
    print("这个技能不联网、不用 Key，数据不上传。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="spss.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def mk(name, help_):
        c = s.add_parser(name, help=help_)
        c.add_argument("data")
        c.add_argument("--sheet")
        if name != "vars":
            c.add_argument("--out", help="输出文件夹，默认数据旁边的「统计结果_文件名」")
            c.add_argument("--new", action="store_true", help="另起一份统计结果.docx（默认追加）")
            c.add_argument("--apa", action="store_true", help="APA 写法（p = .023，去掉前导 0）")
        return c
    mk("vars", "看有哪些变量")
    mk("describe", "描述统计").add_argument("--vars", nargs="+", required=True)
    mk("freq", "频数分析").add_argument("--vars", nargs="+", required=True)
    c = mk("normal", "正态性检验")
    c.add_argument("--vars", nargs="+", required=True)
    c.add_argument("--by")
    for name, h in (("ttest", "独立样本 t 检验"), ("anova", "单因素方差分析"), ("mw", "Mann-Whitney U"), ("kw", "Kruskal-Wallis")):
        c = mk(name, h)
        c.add_argument("--y", required=True, help="因变量（数值）")
        c.add_argument("--by", required=True, help="分组变量")
        c.add_argument("--groups", nargs="+", help="只比较这几类")
    for name, h in (("paired", "配对样本 t 检验"), ("wilcoxon", "Wilcoxon 符号秩检验")):
        c = mk(name, h)
        c.add_argument("--a", required=True)
        c.add_argument("--b", required=True)
    c = mk("ttest1", "单样本 t 检验")
    c.add_argument("--y", required=True)
    c.add_argument("--mu", type=float, required=True)
    c = mk("chisq", "卡方检验")
    c.add_argument("--a", required=True)
    c.add_argument("--b", required=True)
    c = mk("corr", "相关分析")
    c.add_argument("--vars", nargs="+", required=True)
    c.add_argument("--spearman", action="store_true")
    for name, h in (("reg", "线性回归"), ("logit", "二元 Logistic 回归")):
        c = mk(name, h)
        c.add_argument("--y", required=True)
        c.add_argument("--x", nargs="+")
        c.add_argument("--cat", nargs="+", help="分类自变量（自动做哑变量）")
        if name == "logit":
            c.add_argument("--event", help="因变量里算作 1 的那一类")
    return hk.run(p, {"vars": cmd_vars, "describe": cmd_describe, "freq": cmd_freq, "normal": cmd_normal, "ttest": cmd_ttest,
                      "paired": cmd_paired, "ttest1": cmd_ttest1, "anova": cmd_anova, "chisq": cmd_chisq, "corr": cmd_corr,
                      "reg": cmd_reg, "logit": cmd_logit, "mw": cmd_mw, "kw": cmd_kw, "wilcoxon": cmd_wilcoxon}, argv)


if __name__ == "__main__":
    sys.exit(main())
