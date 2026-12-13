"""样本量计算：两组均数、配对、率、相关、方差分析、卡方、回归、生存分析（log-rank）、横断面调查估计率和均数；
算所需样本量、给定样本量的检验效能和能检出的最小效应，考虑脱落率和整群设计效应，写一段方法部分的说明。
t、F、χ² 检验用非中心分布精确算（同 G*Power 3.1）。不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import datetime as dt
import logging
import math
import os
import platform
import sys
from pathlib import Path

import hk_route as hk

MAX_N = 10 ** 7


def st():
    from scipy import stats
    return stats


def z(p):
    return float(st().norm.ppf(p))


def phi(x):
    return float(st().norm.cdf(x))


def za(a):
    return z(1 - a.alpha / a.tails)


def pow_t(ncp, df, alpha, tails):
    s = st()
    if df <= 0:
        return 0.0
    if tails == 1:
        return float(s.nct.sf(s.t.ppf(1 - alpha, df), df, ncp))
    tc = s.t.ppf(1 - alpha / 2, df)
    return float(s.nct.sf(tc, df, abs(ncp)) + s.nct.cdf(-tc, df, abs(ncp)))


def pow_f(lam, df1, df2, alpha):
    s = st()
    if df2 <= 0:
        return 0.0
    return float(s.ncf.sf(s.f.ppf(1 - alpha, df1, df2), df1, df2, lam)) if lam > 0 else alpha


def pow_chi(lam, df, alpha):
    s = st()
    return float(s.ncx2.sf(s.chi2.ppf(1 - alpha, df), df, lam)) if lam > 0 else alpha


def need(v, name, lo=None, hi=None, open_=True):
    if v is None:
        raise hk.UserError(f"缺少 {name}")
    if lo is not None and (v <= lo if open_ else v < lo):
        raise hk.UserError(f"{name} 要大于 {lo}")
    if hi is not None and (v >= hi if open_ else v > hi):
        raise hk.UserError(f"{name} 要小于 {hi}")
    return v


def two(n1, ratio):
    return [n1, max(2, math.ceil(n1 * ratio - 1e-9))]


def split2(N, ratio):
    n1 = max(2, math.floor(N / (1 + ratio)))
    return [n1, max(2, N - n1)]


# ---------------------------------------------------------------- 各种设计
# 每种设计返回 dict：
#   title 方法名；eff 效应量数值；eff_name；eff_text 效应量怎么来的；power(gs, eff) → 检验效能
#   groups(n) 搜索单位 → 各组人数；from_total(N) → 各组人数；bounds 敏感性分析时效应量的范围
#   method 中文方法说明；method_en；raw(eff) 把效应量换回原单位（可无）

def d_mean1(a):
    if a.d is not None:
        d, how = a.d, f"效应量 dz = {a.d:g}" if a.paired else f"效应量 d = {a.d:g}"
        raw = None
    else:
        diff = need(a.diff, "--diff（均数差，或配对前后差值的均数）")
        if a.sd_diff:
            sd, sdt = a.sd_diff, f"差值的标准差 {a.sd_diff:g}"
        elif a.sd and a.r is not None:
            sd = a.sd * math.sqrt(2 * (1 - a.r))
            sdt = f"标准差 {a.sd:g}、前后相关 r = {a.r:g}，差值的标准差 = {a.sd:g}×√(2×(1−{a.r:g})) = {sd:.3f}"
        else:
            sd = need(a.sd, "--sd（标准差；配对设计给 --sd-diff，或 --sd 加 --r 前后相关）")
            sdt = f"标准差 {a.sd:g}"
        d = abs(diff) / sd
        how = f"均数差 {diff:g}、{sdt}，效应量 {'dz' if a.paired else 'd'} = {d:.3f}"
        raw = lambda e, sd=sd: f"均数差 {e * sd:.3g}"  # noqa: E731
    name = "配对 t 检验" if a.paired else "单样本 t 检验"
    return dict(title=name, eff=abs(d), eff_name="dz" if a.paired else "d", eff_text=how, raw=raw, unit="对" if a.paired else "例",
                power=lambda gs, e: pow_t(e * math.sqrt(gs[0]), gs[0] - 1, a.alpha, a.tails),
                groups=lambda n: [n], from_total=lambda N: [N], bounds=(1e-4, 20), start=3,
                method=f"按{name}（非中心 t 分布，算法同 G*Power 3.1）估算",
                method_en=f"a {'paired' if a.paired else 'one-sample'} t-test (noncentral t distribution, as in G*Power 3.1)")


def d_mean2(a):
    ratio = need(a.ratio, "--ratio", 0)
    if a.d is not None:
        d, how, sd, diff = a.d, f"效应量 Cohen's d = {a.d:g}", None, None
    else:
        if a.m1 is not None and a.m2 is not None:
            diff = a.m2 - a.m1
        else:
            diff = need(a.diff, "--diff（两组均数差），或 --m1 --m2")
        if a.sd1 and a.sd2:
            sd = math.sqrt((a.sd1 ** 2 + a.sd2 ** 2) / 2)
            sdt = f"两组标准差 {a.sd1:g}、{a.sd2:g}，合并标准差 {sd:.3f}"
        else:
            sd = need(a.sd, "--sd（标准差），或 --sd1 --sd2")
            sdt = f"标准差 {a.sd:g}"
        d = diff / sd
        how = (f"两组均数 {a.m1:g}、{a.m2:g}（差 {diff:g}）" if a.m1 is not None else f"均数差 {diff:g}") + f"、{sdt}，效应量 d = {abs(d):.3f}"
    if a.margin is not None:
        sd = need(sd, "非劣效要用原单位：--m1 --m2（或 --diff）加 --sd")
        M = need(a.margin, "--margin", 0)
        dd = (diff + M) / sd
        if dd <= 0:
            raise hk.UserError("预计的差值比非劣效界值还差，做不出非劣效结论。检查 --diff 的方向（试验组减对照组，越大越好）")
        how = f"试验组 − 对照组 = {diff:g}，非劣效界值 {M:g}，标准差 {sd:g}，(差值 + 界值) / 标准差 = {dd:.3f}"
        return dict(title="两组均数非劣效检验", eff=dd, eff_en=f"a difference of {diff:g}, SD = {sd:g} and a non-inferiority margin of {M:g}", eff_name="(差值+界值)/SD", eff_text=how, unit="例",
                    raw=lambda e: f"差值 + 界值 = {e * sd:.3g}",
                    power=lambda gs, e: pow_t(e * math.sqrt(gs[0] * gs[1] / sum(gs)), sum(gs) - 2, a.alpha, 1),
                    groups=lambda n: two(n, ratio), from_total=lambda N: split2(N, ratio), bounds=(1e-4, 20), start=2,
                    method=f"按两组均数非劣效检验（单侧 α = {a.alpha:g}，非中心 t 分布）估算",
                    method_en=f"a non-inferiority t-test for two means (one-sided alpha = {a.alpha:g}, noncentral t)", one_sided=True)
    raw = (lambda e: f"均数差 {e * sd:.3g}") if sd else None
    return dict(title="两独立样本 t 检验", eff=abs(d), eff_name="d", eff_text=how, raw=raw, unit="例",
                power=lambda gs, e: pow_t(e * math.sqrt(gs[0] * gs[1] / sum(gs)), sum(gs) - 2, a.alpha, a.tails),
                groups=lambda n: two(n, ratio), from_total=lambda N: split2(N, ratio), bounds=(1e-4, 20), start=2,
                method="按两独立样本 t 检验（非中心 t 分布，算法同 G*Power 3.1）估算",
                method_en="a two-sided independent-samples t-test (noncentral t distribution, as in G*Power 3.1)"
                if a.tails == 2 else "a one-sided independent-samples t-test (noncentral t distribution, as in G*Power 3.1)")


def prob(v, name):
    return need(v, name, 0, 1)


def d_prop1(a):
    p0, p1 = prob(a.p0, "--p0（已知的率 / 目标值）"), prob(a.p1, "--p1（预计的率）")
    if p0 == p1:
        raise hk.UserError("--p0 和 --p1 一样，没有差别可检验")
    up = p1 > p0

    def pw(gs, e):
        n = gs[0]
        return phi((abs(e - p0) * math.sqrt(n) - za(a) * math.sqrt(p0 * (1 - p0))) / math.sqrt(e * (1 - e)))
    return dict(title="单个率与已知值比较", eff=p1, eff_en=f"p0 = {p0:g} and p1 = {p1:g}", eff_name="预计的率", eff_text=f"已知率 {p0:g}、研究人群的率 {p1:g}", unit="例",
                power=pw, groups=lambda n: [n], from_total=lambda N: [N],
                bounds=(p0 + 1e-6, 1 - 1e-6) if up else (p0 - 1e-6, 1e-6), start=2,
                method="按单个率与已知值比较的正态近似公式估算", method_en="the normal approximation for a single proportion")


def d_prop2(a):
    ratio = need(a.ratio, "--ratio", 0)
    p1 = prob(a.p1, "--p1（对照组的率）")
    if a.p2 is not None:
        p2, how = prob(a.p2, "--p2"), f"对照组率 {p1:g}、试验组率 {a.p2:g}"
    elif a.or_ is not None:
        o = p1 / (1 - p1) * need(a.or_, "--or", 0)
        p2 = o / (1 + o)
        how = f"对照组率 {p1:g}、OR = {a.or_:g}，试验组率 = {p2:.3f}"
    elif a.rr is not None:
        p2 = prob(p1 * a.rr, "--p1 × --rr")
        how = f"对照组率 {p1:g}、RR = {a.rr:g}，试验组率 = {p2:.3f}"
    else:
        raise hk.UserError("给 --p2（试验组的率），或 --or、--rr")
    if a.margin is not None:
        M = need(a.margin, "--margin", 0, 1)
        if p2 - p1 + M <= 0:
            raise hk.UserError("预计的差值比非劣效界值还差，做不出非劣效结论（率越高越好；越低越好的指标先换成 1 − 率）")

        def pw(gs, e):
            n1, n2 = gs
            return phi((e - p1 + M) / math.sqrt(p1 * (1 - p1) / n1 + e * (1 - e) / n2) - z(1 - a.alpha))
        return dict(title="两个率非劣效检验", eff=p2, eff_en=f"p1 = {p1:g}, p2 = {p2:.3g} and a non-inferiority margin of {M:g}", eff_name="试验组的率", eff_text=how + f"，非劣效界值 {M:g}（率越高越好）",
                    unit="例", power=pw, groups=lambda n: two(n, ratio), from_total=lambda N: split2(N, ratio),
                    bounds=(max(1e-6, p1 - M + 1e-6), 1 - 1e-6), start=2,
                    method=f"按两个率非劣效检验（单侧 α = {a.alpha:g}，正态近似）估算",
                    method_en=f"a non-inferiority test for two proportions (one-sided alpha = {a.alpha:g}, normal approximation)", one_sided=True)
    if p1 == p2:
        raise hk.UserError("两组的率一样，没有差别可检验")

    def pw(gs, e):
        n1, n2 = gs
        dlt = abs(p1 - e) - ((1 / n1 + 1 / n2) / 2 if a.cc else 0)
        if dlt <= 0:
            return 0.0
        pb = (n1 * p1 + n2 * e) / (n1 + n2)
        return phi((dlt - za(a) * math.sqrt(pb * (1 - pb) * (1 / n1 + 1 / n2))) / math.sqrt(p1 * (1 - p1) / n1 + e * (1 - e) / n2))
    cc = "（Fleiss 连续性校正）" if a.cc else ""
    return dict(title="两个率比较", eff=p2, eff_en=f"p1 = {p1:g} and p2 = {p2:.3g}", eff_name="试验组的率", eff_text=how, unit="例", power=pw,
                groups=lambda n: two(n, ratio), from_total=lambda N: split2(N, ratio),
                bounds=(p1 + 1e-6, 1 - 1e-6) if p2 > p1 else (p1 - 1e-6, 1e-6), start=2,
                method=f"按两个率比较的正态近似公式{cc}估算",
                method_en="the normal approximation for comparing two proportions" + (" with Fleiss continuity correction" if a.cc else ""))


def d_corr(a):
    r = need(a.r, "--r（预计的相关系数）", -1, 1)
    r0 = a.r0
    if r == r0:
        raise hk.UserError("--r 和 --r0 一样")
    up = r > r0

    def pw(gs, e):
        n = gs[0]
        if n <= 3:
            return 0.0
        return phi(abs(math.atanh(e) - math.atanh(r0)) * math.sqrt(n - 3) - za(a))
    return dict(title="相关系数检验", eff=r, eff_name="r", eff_text=f"相关系数 r = {r:g}" + (f"（与 {r0:g} 比较）" if r0 else ""),
                unit="例", power=pw, groups=lambda n: [n], from_total=lambda N: [N],
                bounds=(r0 + 1e-6, 0.9999) if up else (r0 - 1e-6, -0.9999), start=4,
                method="按相关系数检验（Fisher z 变换）估算", method_en="a test of a correlation coefficient (Fisher z transformation)")


def d_anova(a):
    k = int(need(a.k, "--k（组数）", 1))
    if a.f is not None:
        f, how = a.f, f"效应量 f = {a.f:g}"
    else:
        e2 = need(a.eta2, "--f 或 --eta2（η² / 偏 η²）", 0, 1)
        f = math.sqrt(e2 / (1 - e2))
        how = f"η² = {e2:g}，f = √(η² / (1 − η²)) = {f:.3f}"
    return dict(title=f"单因素方差分析（{k} 组）", eff=f, eff_name="f", eff_text=how, unit="例",
                power=lambda gs, e: pow_f(e * e * sum(gs), k - 1, sum(gs) - k, a.alpha),
                groups=lambda n: [n] * k, from_total=lambda N: [N // k] * k, bounds=(1e-4, 10), start=2,
                no_tails=True, method=f"按单因素方差分析（{k} 组，非中心 F 分布，算法同 G*Power 3.1）估算",
                method_en=f"a one-way ANOVA with {k} groups (noncentral F distribution, as in G*Power 3.1)")


def d_chisq(a):
    w = need(a.w, "--w（效应量 w）", 0)
    df = int(need(a.df, "--df（自由度：四格表 1；R×C 表 (R−1)(C−1)）", 0))
    return dict(title=f"卡方检验（自由度 {df}）", eff=w, eff_name="w", eff_text=f"效应量 w = {w:g}", unit="例",
                power=lambda gs, e: pow_chi(e * e * gs[0], df, a.alpha), groups=lambda n: [n], from_total=lambda N: [N],
                bounds=(1e-4, 10), start=2,
                no_tails=True, method=f"按卡方检验（自由度 {df}，非中心 χ² 分布，算法同 G*Power 3.1）估算",
                method_en=f"a chi-square test with {df} degree(s) of freedom (noncentral chi-square, as in G*Power 3.1)")


def d_reg(a):
    u = int(need(a.u, "--u（模型里一共几个自变量）", 0))
    q = int(a.q or u)
    if q > u:
        raise hk.UserError("--q（要检验的自变量个数）不能多于 --u")
    if a.f2 is not None:
        f2, how = a.f2, f"效应量 f² = {a.f2:g}"
    elif a.r2_change is not None:
        full = need(a.r2, "--r2（完整模型的 R²）", 0, 1)
        f2 = a.r2_change / (1 - full)
        how = f"新增 {q} 个自变量使 R² 增加 {a.r2_change:g}（完整模型 R² = {full:g}），f² = {f2:.4f}"
    else:
        r2 = need(a.r2, "--f2 或 --r2", 0, 1)
        f2 = r2 / (1 - r2)
        how = f"R² = {r2:g}，f² = R² / (1 − R²) = {f2:.4f}"
    what = f"{q} 个自变量" + ("" if q == u else f"（模型共 {u} 个）")
    return dict(title=f"多元线性回归（检验 {what}）", eff=f2, eff_name="f²", eff_text=how, unit="例",
                power=lambda gs, e: pow_f(e * gs[0], q, gs[0] - u - 1, a.alpha), groups=lambda n: [n], from_total=lambda N: [N],
                bounds=(1e-5, 20), start=u + 2,
                no_tails=True, method=f"按多元线性回归 F 检验（{what}，非中心 F 分布，算法同 G*Power 3.1）估算",
                method_en=f"the F test of {q} predictor(s) in multiple linear regression with {u} predictor(s) (noncentral F, as in G*Power 3.1)")


def p_event(lam, acc, fol):
    if acc <= 0:
        return 1 - math.exp(-lam * fol)
    return 1 - (math.exp(-lam * fol) - math.exp(-lam * (acc + fol))) / (lam * acc)


def d_surv(a):
    ratio = need(a.ratio, "--ratio", 0)
    note = ""
    if a.median:
        try:
            m1, m2 = (float(x) for x in a.median.replace("，", ",").split(","))
        except ValueError:
            raise hk.UserError("--median 写成 对照组,试验组 的中位生存时间，比如 12,18") from None
        hr = m1 / m2
        note = f"中位生存时间 对照组 {m1:g}、试验组 {m2:g}（指数分布），HR = {hr:.3f}"
    else:
        hr = need(a.hr, "--hr（风险比），或 --median 对照,试验", 0)
        note = f"HR = {hr:g}"
    if hr == 1:
        raise hk.UserError("HR 是 1，没有差别可检验")
    if a.p_event is not None:
        pe = lambda e: need(a.p_event, "--p-event", 0, 1, open_=False)  # noqa: E731
        note += f"，研究期间预计 {a.p_event:.0%} 的人发生事件"
    elif a.median and a.follow:
        acc = a.accrual or 0.0

        def pe(e):
            l1 = math.log(2) / m1
            return (p_event(l1, acc, a.follow) + ratio * p_event(l1 * e, acc, a.follow)) / (1 + ratio)
        note += (f"，入组 {acc:g}、入组结束后再随访 {a.follow:g}" if acc else f"，每人随访 {a.follow:g}") + f"（时间单位同中位生存时间），预计 {pe(hr):.0%} 的人发生事件"
    else:
        raise hk.UserError("要知道多少人会发生事件：给 --p-event 0.6，或者 --median 加 --follow（和 --accrual）")

    def pw(gs, e):
        D = sum(gs) * pe(e)
        return phi(math.sqrt(D * ratio / (1 + ratio) ** 2) * abs(math.log(e)) - za(a))
    return dict(title="生存分析 log-rank 检验", eff=hr, eff_name="HR", eff_text=note, unit="例", power=pw,
                groups=lambda n: two(n, ratio), from_total=lambda N: split2(N, ratio),
                bounds=(1 - 1e-6, 1e-3) if hr < 1 else (1 + 1e-6, 1e3), start=2, events=lambda gs, e: sum(gs) * pe(e),
                method="按 log-rank 检验的 Schoenfeld 公式估算所需事件数，再按事件发生比例折算样本量",
                method_en="the Schoenfeld formula for the log-rank test (required events converted to sample size by the expected event proportion)")


def d_est(a, kind):
    conf = need(a.conf, "--conf", 0, 1)
    zc = z(1 - (1 - conf) / 2)
    if kind == "prop":
        p = prob(a.p, "--p（预计的率，不知道就写 0.5）")
        if a.rel is not None:
            E = p * need(a.rel, "--rel", 0, 1)
            et = f"相对误差 {a.rel:.0%}（绝对误差 {E:.4g}）"
        else:
            E = need(a.e, "--e（允许误差，比如 0.05 表示 ±5 个百分点）或 --rel", 0, 1)
            et = f"允许误差 ±{E:g}"
        n0 = zc ** 2 * p * (1 - p) / E ** 2
        how = f"预计率 {p:g}、{et}、置信度 {conf:.0%}"
        title, m, me = "估计总体率（横断面调查）", "按估计总体率的公式 n = z²p(1−p)/δ² 估算", "the formula for estimating a proportion, n = z²p(1−p)/d²"
    else:
        sd = need(a.sd, "--sd（标准差）", 0)
        E = need(a.e, "--e（允许误差，和均数同单位）", 0)
        n0 = zc ** 2 * sd ** 2 / E ** 2
        how = f"标准差 {sd:g}、允许误差 ±{E:g}、置信度 {conf:.0%}"
        title, m, me = "估计总体均数", "按估计总体均数的公式 n = z²σ²/δ² 估算", "the formula for estimating a mean, n = z²σ²/d²"
    if a.pop:
        n0 = n0 / (1 + (n0 - 1) / a.pop)
        how += f"、总体 {a.pop} 人（有限总体校正）"
    return title, how, math.ceil(n0 - 1e-9), m, me


DESIGNS = {
    "mean2": ("两组均数比较（两独立样本 t 检验；--margin 非劣效）", d_mean2),
    "mean1": ("单组均数与已知值比较、配对设计前后比较（--paired）", d_mean1),
    "prop2": ("两个率比较（有效率、发生率、阳性率；--margin 非劣效）", d_prop2),
    "prop1": ("单个率与已知值比较", d_prop1),
    "corr": ("相关系数（Pearson r）", d_corr),
    "anova": ("多组均数比较（单因素方差分析）", d_anova),
    "chisq": ("卡方检验（R×C 表、拟合优度，用效应量 w）", d_chisq),
    "reg": ("多元线性回归（R²、新增自变量的 ΔR²）", d_reg),
    "surv": ("生存分析（log-rank，HR 或中位生存时间）", d_surv),
    "est-prop": ("横断面调查：估计患病率、知晓率等（允许误差）", None),
    "est-mean": ("横断面调查：估计均数（允许误差）", None),
}


# ---------------------------------------------------------------- 计算

def search(D, target):
    pw = lambda n: D["power"](D["groups"](n), D["eff"])  # noqa: E731
    lo = D["start"]
    if pw(lo) >= target:
        return lo
    hi = lo
    while pw(hi) < target:
        lo, hi = hi, hi * 2
        if hi > MAX_N:
            raise hk.UserError("效应量太小，样本量超过一千万，基本做不了。换一个有依据、更实际的效应量")
    while hi - lo > 1:
        mid = (lo + hi) // 2
        lo, hi = (lo, mid) if pw(mid) >= target else (mid, hi)
    return hi


def sens(D, gs, target):
    """bounds = (靠近「没有差别」的一端, 差别最大的一端)，效能从前往后变大；算不出的数（效应极大时）当作效能 1"""
    near, far = D["bounds"]

    def ok(e):
        v = D["power"](gs, e)
        return v != v or v >= target
    if not ok(far):
        return None
    if ok(near):
        return near
    for _ in range(80):
        mid = (near + far) / 2
        near, far = (near, mid) if ok(mid) else (mid, far)
    return far


def adjust(gs, a):
    deff = a.deff or (1 + (a.m - 1) * a.icc if a.icc is not None and a.m else 1.0)
    out = [math.ceil(n * deff / (1 - a.dropout) - 1e-9) for n in gs]
    return out, deff


def sp(t):
    """中文里夹的数字、字母前面空一格"""
    return (" " if t[:1].isascii() else "") + t


def gtext(gs, unit="例"):
    if len(gs) == 1:
        return f"{gs[0]} {unit}"
    if len(set(gs)) == 1:
        return f"每组 {gs[0]} {unit}，共 {sum(gs)} {unit}"
    return "、".join(f"第 {i + 1} 组 {n}" for i, n in enumerate(gs)) + f" {unit}，共 {sum(gs)} {unit}"


def gtext_en(gs):
    if len(gs) == 1:
        return f"{gs[0]} participants"
    if len(set(gs)) == 1:
        return f"{gs[0]} per group ({sum(gs)} in total)"
    return " and ".join(str(n) for n in gs) + f" in the two groups ({sum(gs)} in total)"


def check_common(a):
    need(a.alpha, "--alpha", 0, 0.5)
    need(a.power, "--power", 0.5, 1)
    if not 0 <= a.dropout < 0.9:
        raise hk.UserError("--dropout 写成 0.2（20%），0～0.9")
    if a.icc is not None and not (0 <= a.icc < 1 and a.m and a.m >= 1):
        raise hk.UserError("整群设计写 --icc 0.05 --m 20（组内相关系数、每群平均人数）")
    if a.deff is not None and a.deff < 1:
        raise hk.UserError("--deff 设计效应要 ≥ 1")


def alpha_text(a, D=None):
    if D and D.get("no_tails"):
        return f"α = {a.alpha:g}"
    if D and D.get("one_sided"):
        return f"单侧 α = {a.alpha:g}"
    return f"{'双' if a.tails == 2 else '单'}侧 α = {a.alpha:g}"


def cmd_calc(a):
    check_common(a)
    if a.design in ("est-prop", "est-mean"):
        return est(a)
    D = DESIGNS[a.design][1](a)
    if D.get("one_sided") and a.alpha_given is None:
        a.alpha = 0.025
        D = DESIGNS[a.design][1](a)
    unit = D["unit"]
    lines, res = [], {}
    print(f"{D['title']}：{D['eff_text']}；{alpha_text(a, D)}")
    adj_note = ""
    if a.n:
        gs = D["from_total"](a.n)
        p = D["power"](gs, D["eff"])
        res["given"] = (gs, p)
        print(f"给定样本量 {gtext(gs, unit)}：检验效能 = {p:.3f}（{p:.1%}）")
        e = sens(D, gs, a.power)
        if e is None:
            print(f"  这个样本量下，再大的效应也到不了 {a.power:.0%} 的效能")
        else:
            print(f"  以 {a.power:.0%} 的效能能检出的最小效应：{D['eff_name']} = {e:.4g}" + (f"（{D['raw'](e)}）" if D.get("raw") else ""))
        res["sens"] = e
    n = search(D, a.power)
    gs = D["groups"](n)
    gp = D["power"](gs, D["eff"])
    adj, deff = adjust(gs, a)
    res.update(gs=gs, gp=gp, adj=adj, deff=deff)
    print(f"所需样本量：{gtext(gs, unit)}（实际效能 {gp:.3f}）")
    if D.get("events"):
        ev = math.ceil(D["events"](gs, D["eff"]))
        res["events"] = ev
        print(f"  其中需要观察到约 {ev} 个事件")
    if deff > 1:
        adj_note += f"设计效应 {deff:.3g}"
    if a.dropout:
        adj_note += ("、" if adj_note else "") + f"脱落率 {a.dropout:.0%}"
    if adj_note:
        print(f"考虑{adj_note}：{gtext(adj, unit)}")
    tab = []
    for pp in sorted({0.8, 0.85, 0.9, 0.95, a.power}):
        g2 = D["groups"](search(D, pp))
        tab.append((pp, g2, adjust(g2, a)[0]))
    print("不同检验效能下：" + "；".join(f"{pp:.0%} → {sum(g)}" + (f"（调整后 {sum(g3)}）" if adj_note else "") for pp, g, g3 in tab))
    if D["eff_name"] in ("d", "dz") and D["eff"] > 1.2 or D["eff_name"] == "f" and D["eff"] > 0.6:
        print("⚠ 效应量很大，算出来的样本量会偏小。确认是有依据的（以往研究、预实验、最小有临床意义的差值），不要为了凑小样本把效应往大里写")
    para, para_en = paragraph(a, D, res, adj_note)
    print("\n方法部分可以这样写（按自己的情况改，效应量的出处要补上）：\n" + para)
    if a.en:
        print("\n" + para_en)
    if a.report:
        report(a, D, res, tab, para, para_en)
    return 0


def paragraph(a, D, res, adj_note):
    gs, adj = res["gs"], res["adj"]
    unit = D["unit"]
    s = (f"本研究样本量{D['method']}。根据【效应量出处：以往研究 / 预实验 / 最小有临床意义的差值】，预计{sp(D['eff_text'])}，"
         f"取{sp(alpha_text(a, D))}、检验效能（1 − β）= {a.power:g}，计算得需要{sp(gtext(gs, unit))}")
    if res.get("events"):
        s += f"（需观察到约 {res['events']} 个事件）"
    s += f"；考虑{adj_note}，最终计划纳入{sp(gtext(adj, unit))}。" if adj_note else "。"
    e = (f"The sample size was calculated using {D['method_en']}. Assuming {D.get('eff_en') or D['eff_name'] + ' = %.3g' % D['eff']} "
         f"[source of the effect size], with alpha = {a.alpha:g} and power = {a.power:g}, {gtext_en(gs)} were required")
    if adj_note:
        e += f"; allowing for {'a design effect of %.3g' % res['deff'] if res['deff'] > 1 else ''}" \
             f"{' and ' if res['deff'] > 1 and a.dropout else ''}{'%.0f%% dropout' % (a.dropout * 100) if a.dropout else ''}, " \
             f"we plan to enrol {gtext_en(adj)}."
    else:
        e += "."
    return s, e


def est(a):
    title, how, n, m, me = d_est(a, "prop" if a.design == "est-prop" else "mean")
    gs = [n]
    adj, deff = adjust(gs, a)
    note = ""
    if deff > 1:
        note += f"设计效应 {deff:.3g}"
    if a.dropout:
        note += ("、" if note else "") + f"无应答率 {a.dropout:.0%}"
    print(f"{title}：{how}")
    print(f"所需样本量：{n} 人" + (f"；考虑{note}：{adj[0]} 人" if note else ""))
    if a.design == "est-prop" and a.p in (None, 0.5):
        print("（不知道大概的率时取 0.5，算出来的样本量最大，最保守）")
    para = (f"本研究样本量{m}。根据【出处：以往调查 / 文献】，{how}，计算得需要 {n} 人"
            + (f"；考虑{note}，计划调查 {adj[0]} 人。" if note else "。"))
    para_en = f"The sample size was calculated using {me}; {n} participants were required" + \
        (f", and {adj[0]} will be surveyed after allowing for {'design effect and ' if deff > 1 else ''}non-response." if note else ".")
    print("\n方法部分可以这样写：\n" + para)
    if a.en:
        print("\n" + para_en)
    if a.report:
        report(a, {"title": title, "eff_text": how, "unit": "人"}, {"gs": gs, "adj": adj, "deff": deff}, [], para, para_en, curve=False)
    return 0


# ---------------------------------------------------------------- 报告

CJK = [
    (os.environ.get("WINDIR", r"C:\Windows") + r"\Fonts\msyh.ttc", "Microsoft YaHei"),
    (os.environ.get("WINDIR", r"C:\Windows") + r"\Fonts\simhei.ttf", "SimHei"),
    ("/System/Library/Fonts/PingFang.ttc", "PingFang SC"), ("/System/Library/Fonts/Hiragino Sans GB.ttc", "Hiragino Sans GB"),
    ("/System/Library/Fonts/STHeiti Medium.ttc", "Heiti SC"),
    ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "Noto Sans CJK SC"),
    ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", "WenQuanYi Micro Hei"),
]


def plot(path, D, a, res):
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
    n = sum(res["gs"])
    top = max(n * 2, sum(res["given"][0]) * 1.3 if res.get("given") else 0)
    xs, ys = [], []
    for k in range(D["start"], 10 ** 7):
        gs = D["groups"](k)
        if sum(gs) > top:
            break
        xs.append(sum(gs))
        ys.append(D["power"](gs, D["eff"]))
        if len(xs) > 400:
            step = max(1, len(xs) // 200)
            xs, ys = xs[::step], ys[::step]
    fig, ax = plt.subplots(figsize=(6, 3.8), dpi=200)
    ax.plot(xs, ys, color="#1f5f3f", lw=1.8)
    ax.axhline(a.power, color="#999", ls="--", lw=0.8)
    ax.axvline(n, color="#999", ls="--", lw=0.8)
    ax.plot([n], [res["gp"]], "o", color="#c0392b")
    ax.annotate(f"N = {n}", (n, res["gp"]), xytext=(8, -14), textcoords="offset points", fontsize=9)
    ax.set_xlabel("总样本量 N")
    ax.set_ylabel("检验效能")
    ax.set_ylim(0, 1.02)
    ax.set_title(f"{D['title']}：{D['eff_name']} = {D['eff']:.3g}，α = {a.alpha:g}", fontsize=10)
    ax.grid(alpha=0.25)
    fig.tight_layout()
    fig.savefig(path)
    plt.close(fig)


def report(a, D, res, tab, para, para_en, curve=True):
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    out.mkdir(parents=True, exist_ok=True)
    stamp = dt.date.today().strftime("%Y%m%d")
    f = hk.new_path(out / f"样本量_{a.design}_{stamp}.docx")
    d = Document()
    stl = d.styles["Normal"]
    stl.font.name = "Times New Roman"
    stl.font.size = Pt(10.5)
    stl.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    d.add_heading("样本量计算", level=1)
    d.add_paragraph(f"设计：{D['title']}")
    d.add_paragraph(f"参数：{D['eff_text']}；{alpha_text(a, D) if 'power' in D else ''}"
                    + (f"；检验效能 {a.power:g}" if "power" in D else ""))
    d.add_paragraph(f"结果：需要{gtext(res['gs'], D['unit'])}" + (f"；调整后{gtext(res['adj'], D['unit'])}" if res["adj"] != res["gs"] else ""))
    if res.get("given"):
        gs, p = res["given"]
        d.add_paragraph(f"给定样本量{gtext(gs, D['unit'])}时，检验效能 {p:.3f}" +
                        (f"；能以 {a.power:.0%} 效能检出的最小效应 {D['eff_name']} = {res['sens']:.4g}" if res.get("sens") else ""))
    if tab:
        t = d.add_table(rows=1, cols=3)
        t.style = "Table Grid"
        for c, h in zip(t.rows[0].cells, ("检验效能", "所需样本量", "调整后")):
            c.text = h
        for pp, g, g3 in tab:
            r = t.add_row().cells
            r[0].text, r[1].text, r[2].text = f"{pp:.0%}", str(sum(g)), str(sum(g3))
    d.add_heading("方法部分（初稿）", level=2)
    d.add_paragraph(para)
    d.add_paragraph(para_en)
    if curve and "power" in D:
        png = f.with_suffix(".png")
        plot(png, D, a, res)
        d.add_heading("检验效能曲线", level=2)
        d.add_picture(str(png), width=Cm(14))
    d.add_paragraph("说明：效应量要有依据（以往研究、元分析、预实验或最小有临床 / 实际意义的差值），写清出处；"
                    "复杂设计（多水平、重复测量、多终点、适应性设计）请和统计师一起定。本页由程序计算，请自己核对参数。")
    d.save(f)
    print(f"\n写好了：{f}" + ("（含检验效能曲线，另存了一张 png）" if curve and "power" in D else ""))


def cmd_es(a):
    """常见的效应量换算"""
    if a.from_ == "d":
        v = a.value
        print(f"d = {v:g} → r = {v / math.sqrt(v * v + 4):.3f}；f = {v / 2:.3f}（两组）；η² = {v * v / (v * v + 4):.4f}")
    elif a.from_ == "eta2":
        v = need(a.value, "η²", 0, 1)
        f = math.sqrt(v / (1 - v))
        print(f"η² = {v:g} → f = {f:.3f}；两组时 d = {2 * f:.3f}")
    elif a.from_ == "r":
        v = need(a.value, "r", -1, 1)
        print(f"r = {v:g} → d = {2 * v / math.sqrt(1 - v * v):.3f}；r² = {v * v:.4f}；f² = {v * v / (1 - v * v):.4f}")
    elif a.from_ == "r2":
        v = need(a.value, "R²", 0, 1)
        print(f"R² = {v:g} → f² = {v / (1 - v):.4f}")
    elif a.from_ == "or":
        v = need(a.value, "OR", 0)
        print(f"OR = {v:g} → d ≈ {math.log(v) * math.sqrt(3) / math.pi:.3f}（Chinn 法）")
    print("Cohen 的参考（没有任何依据时才用，写论文要说明）：d 0.2/0.5/0.8；f 0.10/0.25/0.40；r 0.1/0.3/0.5；w 0.1/0.3/0.5；f² 0.02/0.15/0.35")
    return 0


def cmd_designs(a):
    for k, (t, _) in DESIGNS.items():
        print(f"- {k}：{t}")
    print("\n通用选项：--alpha 0.05 --power 0.8 --tails 2 --dropout 0.2 --icc 0.05 --m 20（或 --deff 2）--n 120（算效能）--report（出 Word）")
    return 0


def doctor():
    print(f"Python {platform.python_version()}（{platform.system()}）")
    import docx  # noqa: F401
    import matplotlib
    import scipy
    print(f"scipy {scipy.__version__}，matplotlib {matplotlib.__version__}，Word 组件：有")
    print("中文字体：" + next((n for p, n in CJK if os.path.exists(p)), "没找到（曲线图里的中文可能显示成方框，不影响计算）"))
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="samplesize.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("designs", help="能算哪些设计")
    c = s.add_parser("calc", help="算样本量 / 检验效能")
    c.add_argument("design", choices=list(DESIGNS))
    g = c.add_argument_group("通用")
    g.add_argument("--alpha", type=float, default=None); g.add_argument("--power", type=float, default=0.8)
    g.add_argument("--tails", type=int, default=2, choices=(1, 2)); g.add_argument("--ratio", type=float, default=1.0)
    g.add_argument("--n", type=int); g.add_argument("--dropout", type=float, default=0.0)
    g.add_argument("--deff", type=float); g.add_argument("--icc", type=float); g.add_argument("--m", type=float)
    g.add_argument("--report", action="store_true"); g.add_argument("--en", action="store_true"); g.add_argument("--out")
    e = c.add_argument_group("效应量")
    for k in ("d", "diff", "sd", "sd1", "sd2", "sd-diff", "m1", "m2", "r", "r0", "margin", "p0", "p1", "p2", "rr",
              "f", "eta2", "w", "f2", "r2", "r2-change", "hr", "p-event", "accrual", "follow", "p", "e", "rel"):
        e.add_argument("--" + k, type=float)
    e.add_argument("--or", dest="or_", type=float); e.add_argument("--paired", action="store_true"); e.add_argument("--cc", action="store_true")
    e.add_argument("--k", type=int); e.add_argument("--df", type=int); e.add_argument("--u", type=int); e.add_argument("--q", type=int)
    e.add_argument("--median"); e.add_argument("--pop", type=int); e.add_argument("--conf", type=float, default=0.95)
    c = s.add_parser("es", help="效应量换算")
    c.add_argument("from_", choices=("d", "eta2", "r", "r2", "or")); c.add_argument("value", type=float)

    def calc(a):
        a.alpha_given = a.alpha
        if a.alpha is None:
            a.alpha = 0.05
        if a.r0 is None:
            a.r0 = 0.0
        return cmd_calc(a)
    return hk.run(p, {"designs": cmd_designs, "calc": calc, "es": cmd_es}, argv)


if __name__ == "__main__":
    sys.exit(main())
