"""重复测量 / 混合设计方差分析、t 检验、两两比较、效应量与置信区间、统计检验力。只用 numpy / scipy。

方差分析按一元方法（与 SPSS GLM 重复测量的「被试内效应检验」一致）：被试内因素用正交对比变换，
被试间因素用效应编码、Ⅲ型平方和；球形检验用 Mauchly，校正给出 Greenhouse-Geisser 和 Huynh-Feldt 的 ε。
检验力按 G*Power 3.1（Faul et al., 2007）的非中心分布公式。
"""
from __future__ import annotations

import itertools
import math

import numpy as np
from scipy import optimize, stats


# ======================================================================
# 方差分析
# ======================================================================

def orth_contrasts(k: int) -> np.ndarray:
    """k × (k−1) 的正交单位对比（列与全 1 向量正交）。"""
    m = np.eye(k) - 1.0 / k
    q, _ = np.linalg.qr(m[:, : k - 1])
    return q


def _effect_code(labels, levels) -> np.ndarray:
    k = len(levels)
    x = np.zeros((len(labels), k - 1))
    for i, lab in enumerate(labels):
        j = levels.index(lab)
        if j < k - 1:
            x[i, j] = 1.0
        else:
            x[i, :] = -1.0
    return x


def _proj(a: np.ndarray) -> np.ndarray:
    return a @ np.linalg.pinv(a)


def rm_anova(Y: np.ndarray, within: list[tuple[str, int]], groups: dict[str, list], group_levels: dict[str, list],
             order: list[str] | None = None) -> dict:
    """Y：被试 × 单元格（被试内因素按 within 的顺序展开，第一个因素变化最慢）。
    groups：被试间因素 → 每个被试的水平；group_levels：各因素的水平顺序。
    返回 effects（每个效应一项）、sphericity（每个被试内效应一项）、sse_all（全部误差平方和，算 η²G 用）。"""
    Y = np.asarray(Y, float)
    n, L = Y.shape
    wnames = [w for w, _ in within]
    wk = [k for _, k in within]
    if int(np.prod(wk)) != L if wk else L != 1:
        raise ValueError("单元格数与被试内因素水平数不符")
    bnames = list(groups)
    order = order or (wnames + bnames)
    codes = {b: _effect_code(groups[b], group_levels[b]) for b in bnames}
    terms = []
    for r in range(len(bnames) + 1):
        for combo in itertools.combinations(bnames, r):
            cols = np.ones((n, 1))
            for b in combo:
                cols = np.einsum("ni,nj->nij", cols, codes[b]).reshape(n, -1)
            terms.append((combo, cols))
    X = np.hstack([c for _, c in terms])
    rank = np.linalg.matrix_rank(X)
    if rank < X.shape[1]:
        raise ValueError("被试间因素有空的组合")
    df_err = n - rank
    if df_err < 1:
        raise ValueError("被试太少，误差自由度为 0")
    P = _proj(X)
    reduced = []
    start = 0
    for combo, cols in terms:
        idx = [i for i in range(X.shape[1]) if not (start <= i < start + cols.shape[1])]
        reduced.append((combo, cols.shape[1], _proj(X[:, idx])))
        start += cols.shape[1]

    effects, spher, sse_all = [], {}, []
    for r in range(len(wnames) + 1):
        for S in itertools.combinations(wnames, r):
            C = np.ones((1, 1))
            for w, k in within:
                C = np.kron(C, orth_contrasts(k) if w in S else np.ones((k, 1)) / math.sqrt(k))
            Z = Y @ C
            q = C.shape[1]
            R = Z - P @ Z
            E = R.T @ R
            sse = float(np.trace(E))
            sse_all.append(sse)
            sp = None
            if q >= 2:
                cov = E / df_err
                tr = float(np.trace(cov))
                gg = tr ** 2 / (q * float(np.trace(cov @ cov)))
                hf = min(1.0, (n * q * gg - 2) / (q * (df_err - q * gg))) if df_err - q * gg > 0 else 1.0
                det = float(np.linalg.det(cov))
                W = det / (tr / q) ** q if tr > 0 else float("nan")
                chi = -(df_err - (2 * q * q + q + 2) / (6 * q)) * math.log(W) if W and W > 0 else float("nan")
                dfm = q * (q + 1) // 2 - 1
                sp = {"W": W, "chi2": chi, "df": dfm, "p": float(stats.chi2.sf(chi, dfm)) if chi == chi else float("nan"),
                      "gg": gg, "hf": max(hf, gg), "lb": 1.0 / q, "q": q}
                spher[S] = sp
            for (combo, dft, Pr) in reduced:
                if not S and not combo:
                    continue
                H = Z.T @ (P - Pr) @ Z
                ss = float(np.trace(H))
                df1, df2 = dft * q, df_err * q
                F = (ss / df1) / (sse / df2) if sse > 0 else float("inf")
                facs = set(combo) | set(S)
                name = " × ".join(f for f in order if f in facs)
                effects.append({"effect": name, "factors": [f for f in order if f in facs], "within": list(S),
                                "between": list(combo), "ss": ss, "df1": df1, "df2": df2, "sse": sse,
                                "ms": ss / df1, "mse": sse / df2, "F": F, "p": float(stats.f.sf(F, df1, df2)),
                                "np2": ss / (ss + sse) if ss + sse > 0 else float("nan"), "sph": sp})
    tot_err = sum(sse_all)
    for e in effects:
        e["ges"] = e["ss"] / (e["ss"] + tot_err) if e["ss"] + tot_err > 0 else float("nan")
    key = {f: i for i, f in enumerate(order)}
    effects.sort(key=lambda e: (len(e["factors"]), [key[f] for f in e["factors"]]))
    return {"effects": effects, "n": n, "df_err": df_err, "sphericity": spher}


def corrected(e: dict, mode: str = "auto") -> dict:
    """按球形处理方式给出采用的自由度和 p。mode：auto（Mauchly 显著才用 GG）、gg、hf、none。"""
    sp = e.get("sph")
    eps, how = 1.0, ""
    if sp and mode != "none":
        if mode == "gg" or (mode == "auto" and sp["p"] < 0.05):
            eps, how = sp["gg"], "Greenhouse-Geisser"
        elif mode == "hf":
            eps, how = sp["hf"], "Huynh-Feldt"
    df1, df2 = e["df1"] * eps, e["df2"] * eps
    return {"eps": eps, "how": how, "df1": df1, "df2": df2, "p": float(stats.f.sf(e["F"], df1, df2))}


# ======================================================================
# 效应量的置信区间（非中心分布反推，Steiger, 2004）
# ======================================================================

def _bracket(fn, target, lo, step):
    hi = lo + step
    for _ in range(200):
        if fn(hi) < target:
            return hi
        hi = hi * 2 + step
    return hi


def ci_np2(F, df1, df2, conf=0.90):
    """偏 η² 的置信区间（F 检验按惯例报 90%）。"""
    if not (F == F) or math.isinf(F):
        return (float("nan"), float("nan"))
    a = (1 - conf) / 2

    def cdf(lam):
        return float(stats.f.cdf(F, df1, df2)) if lam <= 0 else float(stats.ncf.cdf(F, df1, df2, lam))

    def solve(target):
        if cdf(0) <= target:
            return 0.0
        hi = _bracket(cdf, target, max(F * df1, 1.0), 10.0)
        return optimize.brentq(lambda lam: cdf(lam) - target, 0, hi, xtol=1e-10)

    lo, hi = solve(1 - a), solve(a)
    n = df1 + df2 + 1
    return (lo / (lo + n), hi / (hi + n))


def ci_ncp_t(t, df, conf=0.95):
    a = (1 - conf) / 2

    def solve(target):
        f = lambda d: float(stats.nct.cdf(t, df, d)) - target  # noqa: E731
        lo, hi = t - 10, t + 10
        while f(lo) < 0:
            lo -= 10
        while f(hi) > 0:
            hi += 10
        return optimize.brentq(f, lo, hi, xtol=1e-10)

    return solve(1 - a), solve(a)


# ======================================================================
# t 检验与两两比较
# ======================================================================

def paired_t(a, b, conf=0.95) -> dict:
    a, b = np.asarray(a, float), np.asarray(b, float)
    d = a - b
    n = len(d)
    m, sd = float(d.mean()), float(d.std(ddof=1))
    se = sd / math.sqrt(n)
    t = m / se if se > 0 else float("inf")
    df = n - 1
    lo, hi = ci_ncp_t(t, df, conf) if se > 0 else (float("nan"), float("nan"))
    tc = stats.t.ppf(1 - (1 - conf) / 2, df)
    sav = math.sqrt((a.var(ddof=1) + b.var(ddof=1)) / 2)
    r = float(np.corrcoef(a, b)[0, 1]) if n > 2 else float("nan")
    return {"n": n, "m1": float(a.mean()), "sd1": float(a.std(ddof=1)), "m2": float(b.mean()), "sd2": float(b.std(ddof=1)),
            "diff": m, "sd_diff": sd, "se": se, "t": t, "df": df, "p": float(2 * stats.t.sf(abs(t), df)),
            "diff_lo": m - tc * se, "diff_hi": m + tc * se, "dz": m / sd if sd > 0 else float("nan"),
            "dz_lo": lo / math.sqrt(n), "dz_hi": hi / math.sqrt(n), "dav": m / sav if sav > 0 else float("nan"), "r": r,
            "shapiro_p": float(stats.shapiro(d).pvalue) if 3 <= n <= 5000 and sd > 0 else float("nan")}


def independent_t(a, b, conf=0.95) -> dict:
    a, b = np.asarray(a, float), np.asarray(b, float)
    n1, n2 = len(a), len(b)
    m1, m2 = float(a.mean()), float(b.mean())
    v1, v2 = float(a.var(ddof=1)), float(b.var(ddof=1))
    lev = stats.levene(a, b, center="mean")
    welch = bool(lev.pvalue < 0.05)
    sp = math.sqrt(((n1 - 1) * v1 + (n2 - 1) * v2) / (n1 + n2 - 2))
    if welch:
        se = math.sqrt(v1 / n1 + v2 / n2)
        df = (v1 / n1 + v2 / n2) ** 2 / ((v1 / n1) ** 2 / (n1 - 1) + (v2 / n2) ** 2 / (n2 - 1))
    else:
        se = sp * math.sqrt(1 / n1 + 1 / n2)
        df = n1 + n2 - 2
    t = (m1 - m2) / se
    tc = stats.t.ppf(1 - (1 - conf) / 2, df)
    d = (m1 - m2) / sp if sp > 0 else float("nan")
    t_d = d / math.sqrt(1 / n1 + 1 / n2)
    lo, hi = ci_ncp_t(t_d, n1 + n2 - 2, conf)
    k = math.sqrt(1 / n1 + 1 / n2)
    J = 1 - 3 / (4 * (n1 + n2 - 2) - 1)
    return {"n1": n1, "n2": n2, "m1": m1, "sd1": math.sqrt(v1), "m2": m2, "sd2": math.sqrt(v2), "diff": m1 - m2,
            "se": se, "t": t, "df": df, "p": float(2 * stats.t.sf(abs(t), df)), "welch": welch,
            "levene_F": float(lev.statistic), "levene_p": float(lev.pvalue),
            "diff_lo": m1 - m2 - tc * se, "diff_hi": m1 - m2 + tc * se,
            "d": d, "d_lo": lo * k, "d_hi": hi * k, "g": d * J}


def adjust(ps: list[float], how: str = "bonferroni") -> list[float]:
    k = len(ps)
    if how == "holm":
        idx = sorted(range(k), key=lambda i: ps[i])
        out, run = [0.0] * k, 0.0
        for rank, i in enumerate(idx):
            run = max(run, min(1.0, (k - rank) * ps[i]))
            out[i] = run
        return out
    return [min(1.0, p * k) for p in ps]


def pairwise_within(M: np.ndarray, levels: list[str], group_of: list | None = None, how="bonferroni") -> list[dict]:
    """被试内因素各水平两两比较。M：被试 × 水平（其他被试内因素已取平均）。
    有被试间分组时按 SPSS 估计边际均值的做法：各组均值不加权平均，标准误用合并的组内方差，df = N − 组数。"""
    M = np.asarray(M, float)
    n = M.shape[0]
    g = np.array(group_of if group_of is not None else [0] * n, dtype=object)
    gl = list(dict.fromkeys(g.tolist()))
    out = []
    for i, j in itertools.combinations(range(len(levels)), 2):
        d = M[:, i] - M[:, j]
        means = [d[g == k].mean() for k in gl]
        ns = [int((g == k).sum()) for k in gl]
        ss = sum(((d[g == k] - mk) ** 2).sum() for k, mk in zip(gl, means))
        df = n - len(gl)
        s2 = ss / df
        est = float(np.mean(means))
        se = math.sqrt(s2 * sum(1 / x for x in ns)) / len(gl)
        t = est / se if se > 0 else float("inf")
        out.append({"a": levels[i], "b": levels[j], "diff": est, "se": se, "t": t, "df": df,
                    "p": float(2 * stats.t.sf(abs(t), df)), "dz": est / math.sqrt(s2) if s2 > 0 else float("nan")})
    for o, pa in zip(out, adjust([o["p"] for o in out], how)):
        o["p_adj"] = pa
    return out


def pairwise_between(m: np.ndarray, groups: list, levels: list[str], how="bonferroni") -> list[dict]:
    """被试间因素各组两两比较：标准误用合并的组内方差（与方差分析的误差项一致）。"""
    m = np.asarray(m, float)
    g = np.array(groups, dtype=object)
    means = {k: m[g == k].mean() for k in levels}
    ns = {k: int((g == k).sum()) for k in levels}
    df = len(m) - len(levels)
    s2 = sum(((m[g == k] - means[k]) ** 2).sum() for k in levels) / df
    out = []
    for a, b in itertools.combinations(levels, 2):
        est = float(means[a] - means[b])
        se = math.sqrt(s2 * (1 / ns[a] + 1 / ns[b]))
        t = est / se
        out.append({"a": a, "b": b, "diff": est, "se": se, "t": t, "df": df, "p": float(2 * stats.t.sf(abs(t), df)),
                    "d": est / math.sqrt(s2) if s2 > 0 else float("nan")})
    for o, pa in zip(out, adjust([o["p"] for o in out], how)):
        o["p_adj"] = pa
    return out


def cell_ci(Y: np.ndarray, conf=0.95) -> np.ndarray:
    Y = np.asarray(Y, float)
    n = Y.shape[0]
    return stats.t.ppf(1 - (1 - conf) / 2, n - 1) * Y.std(axis=0, ddof=1) / math.sqrt(n)


def morey_half(Y: np.ndarray, conf=0.95) -> np.ndarray:
    """一组被试的 Cousineau-Morey 95% CI 半宽（每个单元格一个）。"""
    Y = np.asarray(Y, float)
    n, L = Y.shape
    if L < 2:
        return cell_ci(Y, conf)
    norm = Y - Y.mean(axis=1, keepdims=True) + Y.mean()
    sd = norm.std(axis=0, ddof=1) * math.sqrt(L / (L - 1))
    return stats.t.ppf(1 - (1 - conf) / 2, n - 1) * sd / math.sqrt(n)


# ======================================================================
# 统计检验力（G*Power 3.1 的公式）
# ======================================================================

def _pow_t(ncp, df, alpha, tails):
    if tails == 1:
        return float(stats.nct.sf(stats.t.ppf(1 - alpha, df), df, ncp))
    tc = stats.t.ppf(1 - alpha / 2, df)
    return float(stats.nct.sf(tc, df, ncp) + stats.nct.cdf(-tc, df, ncp))


def _pow_f(lam, df1, df2, alpha):
    fc = stats.f.ppf(1 - alpha, df1, df2)
    return float(stats.ncf.sf(fc, df1, df2, lam)) if lam > 0 else alpha


DESIGNS = {
    "paired": "配对样本 / 单样本 t 检验（被试内两个条件）",
    "independent": "独立样本 t 检验（两组被试）",
    "oneway": "单因素被试间方差分析",
    "rm_within": "重复测量方差分析：被试内效应",
    "rm_between": "重复测量方差分析：被试间效应",
    "rm_interaction": "重复测量方差分析：被试内 × 被试间交互",
}


def power_at(design: str, n_total: int, es: float, alpha=0.05, tails=2, ratio=1.0, groups=2, measures=2,
             corr=0.5, eps=1.0, spss=False) -> dict:
    """给定总样本量的检验力。es：paired 是 dz，independent 是 d，其余是 f。
    spss=True：es 是由偏 η² 换算的 f（f² = η²p / (1 − η²p)），
    偏 η² 已经包含了重复测量之间的相关，被试内效应的非中心参数按 λ = f²·N·(m − 1)·ε，被试间效应按 λ = f²·N。"""
    N = n_total
    if design == "paired":
        return {"power": _pow_t(es * math.sqrt(N), N - 1, alpha, tails), "df": N - 1, "n": N}
    if design == "independent":
        n1 = round(N / (1 + ratio))
        n2 = N - n1
        return {"power": _pow_t(es * math.sqrt(n1 * n2 / (n1 + n2)), N - 2, alpha, tails), "df": N - 2, "n1": n1, "n2": n2, "n": N}
    k, m = groups, measures
    if design == "oneway":
        df1, df2 = k - 1, N - k
        lam = es ** 2 * N
    elif design == "rm_between":
        df1, df2 = k - 1, N - k
        lam = es ** 2 * (N if spss else N * m / (1 + (m - 1) * corr))
    elif design in ("rm_within", "rm_interaction"):
        u = (m - 1) if design == "rm_within" else (k - 1) * (m - 1)
        df1, df2 = u * eps, (N - k) * (m - 1) * eps
        lam = es ** 2 * (N * (m - 1) if spss else N * m / (1 - corr)) * eps
    else:
        raise ValueError(design)
    if df2 <= 0:
        return {"power": float("nan"), "lambda": lam, "df1": df1, "df2": df2, "n": N}
    return {"power": _pow_f(lam, df1, df2, alpha), "lambda": lam, "df1": df1, "df2": df2, "n": N}


def _step(design, groups, ratio):
    if design == "independent":
        return 1
    if design in ("oneway", "rm_between", "rm_within", "rm_interaction"):
        return groups
    return 1


def sample_size(design: str, es: float, power=0.80, **kw) -> dict:
    """达到目标检验力所需的最小总样本量。各组人数相等（independent 按 ratio 分配）。"""
    if es <= 0:
        raise ValueError("效应量要大于 0")
    groups = kw.get("groups", 2) if design != "rm_within" else kw.get("groups", 1)
    kw = dict(kw, groups=groups)
    ratio = kw.get("ratio", 1.0)
    if design == "independent":
        n1 = 2
        while n1 < 10 ** 6:
            n2 = math.ceil(n1 * ratio)
            r = power_at(design, n1 + n2, es, ratio=n2 / n1, **{k: v for k, v in kw.items() if k != "ratio"})
            if r["power"] >= power:
                return dict(r, n1=n1, n2=n2)
            n1 += 1
        raise ValueError("样本量超过一百万，效应量太小")
    step = _step(design, groups, ratio)
    N = max(step * 2, step + 2) if design != "paired" else 2
    while N < 10 ** 6:
        r = power_at(design, N, es, **kw)
        if r["power"] == r["power"] and r["power"] >= power:
            return r
        N += step
    raise ValueError("样本量超过一百万，效应量太小")


def sensitivity(design: str, n_total: int, power=0.80, **kw) -> float:
    """给定样本量，能以目标检验力检测到的最小效应量。"""
    f = lambda es: power_at(design, n_total, es, **kw)["power"] - power  # noqa: E731
    hi = 0.5
    while f(hi) < 0:
        hi *= 2
        if hi > 1e3:
            return float("nan")
    return optimize.brentq(f, 1e-6, hi, xtol=1e-8)


def sensitivity_np2(df1: float, df2: float, q: int, n: int, alpha=0.05, power=0.80) -> float:
    """方差分析某个效应的敏感性：给定样本量，以目标检验力能检测到的最小偏 η²。
    非中心参数按 λ = f²·N·q（q 为该效应被试内部分的对比数，纯被试间效应 q = 1），f² = η²p / (1 − η²p)。"""
    fc = stats.f.ppf(1 - alpha, df1, df2)
    g = lambda f2: float(stats.ncf.sf(fc, df1, df2, f2 * n * q)) - power  # noqa: E731
    hi = 0.1
    while g(hi) < 0:
        hi *= 2
        if hi > 1e4:
            return float("nan")
    f2 = optimize.brentq(g, 1e-9, hi, xtol=1e-10)
    return f2 / (1 + f2)
