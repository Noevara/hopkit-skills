"""Meta 分析的计算：效应量、固定 / 随机效应合并、异质性、亚组、逐一剔除、Egger / Begg、中位数换均数。"""
from __future__ import annotations

import math

import numpy as np
from scipy import stats

RATIO = {"OR", "RR", "HR"}
NAMES = {"OR": "OR", "RR": "RR", "HR": "HR", "RD": "RD", "MD": "MD", "SMD": "SMD"}


# ---------------------------------------------------------------- 单个研究的效应量

def es_bin(e1, n1, e2, n2, measure):
    """返回 (y, v, 备注)；y 对 OR、RR 是对数。双零研究返回 None。"""
    a, b, c, d = e1, n1 - e1, e2, n2 - e2
    if min(a, b, c, d) < 0:
        raise ValueError("事件数大于总人数")
    if measure == "RD":
        p1, p2 = a / n1, c / n2
        v = p1 * (1 - p1) / n1 + p2 * (1 - p2) / n2
        if v == 0:
            a, b, c, d = a + .5, b + .5, c + .5, d + .5
            p1, p2 = a / (a + b), c / (c + d)
            v = p1 * (1 - p1) / (a + b) + p2 * (1 - p2) / (c + d)
        return e1 / n1 - e2 / n2, v, ""
    if (a == 0 and c == 0) or (b == 0 and d == 0):
        return None
    note = ""
    if min(a, b, c, d) == 0:
        a, b, c, d = a + .5, b + .5, c + .5, d + .5
        note = "有 0 格，各格加 0.5"
    if measure == "OR":
        return math.log(a * d / (b * c)), 1 / a + 1 / b + 1 / c + 1 / d, note
    return math.log((a / (a + b)) / (c / (c + d))), 1 / a - 1 / (a + b) + 1 / c - 1 / (c + d), note


def es_cont(m1, sd1, n1, m2, sd2, n2, measure):
    if min(sd1, sd2) <= 0 or min(n1, n2) < 2:
        raise ValueError("标准差要大于 0、每组至少 2 人")
    if measure == "MD":
        return m1 - m2, sd1 ** 2 / n1 + sd2 ** 2 / n2, ""
    sp = math.sqrt(((n1 - 1) * sd1 ** 2 + (n2 - 1) * sd2 ** 2) / (n1 + n2 - 2))
    j = 1 - 3 / (4 * (n1 + n2) - 9)
    g = j * (m1 - m2) / sp
    return g, (n1 + n2) / (n1 * n2) + g ** 2 / (2 * (n1 + n2)), ""


def es_gen(est, lo, hi, se, measure, level=0.95):
    zc = stats.norm.ppf(1 - (1 - level) / 2)
    if measure in RATIO:
        if est is None or est <= 0 or (lo is not None and lo <= 0):
            raise ValueError(f"{measure} 要大于 0")
        y = math.log(est)
        if se is None:
            se = (math.log(hi) - math.log(lo)) / (2 * zc)
    else:
        y = est
        if se is None:
            se = (hi - lo) / (2 * zc)
    if not se or se <= 0:
        raise ValueError("可信区间上下限写反了或标准误不大于 0")
    return y, se ** 2, ""


# ---------------------------------------------------------------- 合并

def fixed_iv(y, v):
    w = 1 / v
    mu = float(np.sum(w * y) / np.sum(w))
    return mu, math.sqrt(1 / np.sum(w))


def q_stat(y, v):
    w = 1 / v
    mu = np.sum(w * y) / np.sum(w)
    return float(np.sum(w * (y - mu) ** 2))


def tau2_dl(y, v):
    k = len(y)
    if k < 2:
        return 0.0
    w = 1 / v
    c = np.sum(w) - np.sum(w ** 2) / np.sum(w)
    return max(0.0, (q_stat(y, v) - (k - 1)) / c)


def tau2_reml(y, v):
    if len(y) < 2:
        return 0.0
    t = tau2_dl(y, v)
    for _ in range(500):
        w = 1 / (v + t)
        mu = np.sum(w * y) / np.sum(w)
        new = max(0.0, float(np.sum(w ** 2 * ((y - mu) ** 2 - v)) / np.sum(w ** 2) + 1 / np.sum(w)))
        if abs(new - t) < 1e-10:
            return new
        t = new
    return t


def mh(rows, measure):
    """Mantel-Haenszel 合并 OR / RR，返回 (log 估计, se)。rows 是 (e1, n1, e2, n2)。"""
    a = np.array([r[0] for r in rows], float)
    n1 = np.array([r[1] for r in rows], float)
    c = np.array([r[2] for r in rows], float)
    n2 = np.array([r[3] for r in rows], float)
    b, d, N = n1 - a, n2 - c, n1 + n2
    if measure == "OR":
        R, S = a * d / N, b * c / N
        if R.sum() == 0 or S.sum() == 0:
            return None
        P, Q = (a + d) / N, (b + c) / N
        var = (np.sum(P * R) / (2 * R.sum() ** 2) + np.sum(P * S + Q * R) / (2 * R.sum() * S.sum())
               + np.sum(Q * S) / (2 * S.sum() ** 2))
        return math.log(R.sum() / S.sum()), math.sqrt(var)
    R, S = a * n2 / N, c * n1 / N
    if R.sum() == 0 or S.sum() == 0:
        return None
    var = np.sum((n1 * n2 * (a + c) - a * c * N) / N ** 2) / (R.sum() * S.sum())
    return math.log(R.sum() / S.sum()), math.sqrt(var)


def pool(y, v, model="random", tau="REML", hk=False, level=0.95, mh_rows=None, measure=None):
    """返回合并结果 dict：mu、se、lo、hi、z/t、p、Q、df、pQ、I2、tau2、pi(预测区间)。"""
    y, v = np.asarray(y, float), np.asarray(v, float)
    k = len(y)
    Q = q_stat(y, v) if k > 1 else 0.0
    df = k - 1
    I2 = max(0.0, (Q - df) / Q) if Q > 0 else 0.0
    t2 = (tau2_reml if tau == "REML" else tau2_dl)(y, v) if model == "random" else 0.0
    method = "IV"
    if model == "fixed" and mh_rows is not None and measure in ("OR", "RR") and k > 1:
        r = mh(mh_rows, measure)
        if r:
            mu, se = r
            method = "MH"
        else:
            mu, se = fixed_iv(y, v)
    else:
        w = 1 / (v + t2)
        mu = float(np.sum(w * y) / np.sum(w))
        se = math.sqrt(1 / np.sum(w))
    dist = "z"
    crit = stats.norm.ppf(1 - (1 - level) / 2)
    if model == "random" and hk and k > 1:
        w = 1 / (v + t2)
        se = math.sqrt(max(float(np.sum(w * (y - mu) ** 2) / ((k - 1) * np.sum(w))), 1e-300))
        crit = stats.t.ppf(1 - (1 - level) / 2, k - 1)
        dist = "t"
    stat = mu / se
    p = 2 * (stats.t.sf(abs(stat), k - 1) if dist == "t" else stats.norm.sf(abs(stat)))
    pi = None
    if model == "random" and k >= 3:
        tc = stats.t.ppf(1 - (1 - level) / 2, k - 2)
        h = tc * math.sqrt(t2 + se ** 2)
        pi = (mu - h, mu + h)
    w = 1 / (v + t2)
    return dict(mu=mu, se=se, lo=mu - crit * se, hi=mu + crit * se, stat=stat, dist=dist, p=float(p), k=k,
                Q=Q, df=df, pQ=float(stats.chi2.sf(Q, df)) if df > 0 else float("nan"), I2=I2, tau2=t2,
                pi=pi, w=w / w.sum(), method=method, model=model)


def subgroup_test(res):
    """亚组间差异检验（各亚组的合并结果再做 Q 检验）。res 是 {名字: pool 结果}。"""
    mu = np.array([r["mu"] for r in res.values()])
    w = np.array([1 / r["se"] ** 2 for r in res.values()])
    m = np.sum(w * mu) / np.sum(w)
    Q = float(np.sum(w * (mu - m) ** 2))
    df = len(mu) - 1
    return Q, df, float(stats.chi2.sf(Q, df)) if df > 0 else float("nan")


def egger(y, v):
    y, se = np.asarray(y, float), np.sqrt(np.asarray(v, float))
    k = len(y)
    if k < 3:
        return None
    X = np.column_stack([np.ones(k), 1 / se])
    Y = y / se
    beta, *_ = np.linalg.lstsq(X, Y, rcond=None)
    resid = Y - X @ beta
    s2 = float(resid @ resid) / (k - 2)
    cov = s2 * np.linalg.inv(X.T @ X)
    b0, se0 = float(beta[0]), math.sqrt(cov[0, 0])
    t = b0 / se0 if se0 > 0 else float("inf")
    return dict(b0=b0, se=se0, t=t, df=k - 2, p=float(2 * stats.t.sf(abs(t), k - 2)))


def begg(y, v):
    y, v = np.asarray(y, float), np.asarray(v, float)
    if len(y) < 3:
        return None
    mu, se = fixed_iv(y, v)
    vs = np.maximum(v - se ** 2, 1e-12)
    tau, p = stats.kendalltau((y - mu) / np.sqrt(vs), v)
    return dict(tau=float(tau), p=float(p))


# ---------------------------------------------------------------- 中位数、四分位数换均数和标准差

def median_to_mean(n, m=None, q1=None, q3=None, lo=None, hi=None):
    """Luo 2018 估均数、Wan 2014 估标准差。返回 (mean, sd, 用的公式)。"""
    if n is None or n < 2 or m is None:
        raise ValueError("要给样本量 n 和中位数")
    ppf = stats.norm.ppf
    has_q, has_r = q1 is not None and q3 is not None, lo is not None and hi is not None
    if has_q and has_r:
        wa = 2.2 / (2.2 + n ** 0.75)
        wb = 0.7 - 0.72 / n ** 0.55
        mean = wa * (lo + hi) / 2 + wb * (q1 + q3) / 2 + (1 - wa - wb) * m
        sd = (hi - lo) / (4 * ppf((n - 0.375) / (n + 0.25))) + (q3 - q1) / (4 * ppf((0.75 * n - 0.125) / (n + 0.25)))
        return mean, sd, "最小值、四分位数、中位数、最大值都有（Luo 2018 / Wan 2014 的 S3）"
    if has_q:
        w = 0.7 + 0.39 / n
        mean = w * (q1 + q3) / 2 + (1 - w) * m
        sd = (q3 - q1) / (2 * ppf((0.75 * n - 0.125) / (n + 0.25)))
        return mean, sd, "中位数和四分位数（Luo 2018 / Wan 2014 的 S2）"
    if has_r:
        w = 4 / (4 + n ** 0.75)
        mean = w * (lo + hi) / 2 + (1 - w) * m
        sd = (hi - lo) / (2 * ppf((n - 0.375) / (n + 0.25)))
        return mean, sd, "中位数和最小、最大值（Luo 2018 / Wan 2014 的 S1）"
    raise ValueError("还要给四分位数（--q1 --q3）或最小、最大值（--min --max）")


def combine_groups(n1, m1, sd1, n2, m2, sd2):
    """两组合成一组（Cochrane 手册 6.5.2.10 的公式）"""
    n = n1 + n2
    m = (n1 * m1 + n2 * m2) / n
    sd = math.sqrt(((n1 - 1) * sd1 ** 2 + (n2 - 1) * sd2 ** 2 + n1 * n2 / n * (m1 - m2) ** 2) / (n - 1))
    return n, m, sd
