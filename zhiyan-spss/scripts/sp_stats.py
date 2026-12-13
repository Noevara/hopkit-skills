"""统计计算（口径对齐 SPSS）：返回字典，排版和措辞在 spss.py。"""
from __future__ import annotations

import math
import re
from collections import Counter, OrderedDict

import numpy as np
from scipy import stats

import hk_route as hk


CN_NUM = {c: i for i, c in enumerate("零一二三四五六七八九十", 0)}


def order_levels(vals):
    def key(s):
        try:
            return (0, float(s), s)
        except ValueError:
            m = re.search(r"[一二三四五六七八九十]", s)
            return (1, CN_NUM[m[0]] if m else 99, s)
    return sorted(set(vals), key=key)


def split(y, g, levels=None):
    lv = levels or order_levels(g)
    out = OrderedDict((k, []) for k in lv)
    for v, k in zip(y, g):
        if k in out:
            out[k].append(v)
    return out


def msd(x):
    x = np.asarray(x, float)
    return len(x), float(x.mean()), float(x.std(ddof=1)) if len(x) > 1 else float("nan")


# ---------------------------------------------------------------- 描述、正态


def describe(x):
    x = np.asarray(x, float)
    n = len(x)
    sk = float(stats.skew(x, bias=False)) if n > 2 else float("nan")
    ku = float(stats.kurtosis(x, bias=False)) if n > 3 else float("nan")
    ses = math.sqrt(6 * n * (n - 1) / ((n - 2) * (n + 1) * (n + 3))) if n > 2 else float("nan")
    sek = 2 * ses * math.sqrt((n * n - 1) / ((n - 3) * (n + 5))) if n > 3 else float("nan")
    return dict(n=n, min=float(x.min()), max=float(x.max()), mean=float(x.mean()), sd=float(x.std(ddof=1)) if n > 1 else float("nan"),
                median=float(np.median(x)), skew=sk, se_skew=ses, kurt=ku, se_kurt=sek)


def freq(vals):
    c = Counter(vals)
    n = len(vals)
    rows, cum = [], 0
    for k in order_levels(c):
        cum += c[k]
        rows.append((k, c[k], c[k] / n * 100, cum / n * 100))
    return rows


def normality(x):
    d = describe(x)
    x = np.asarray(x, float)
    if d["n"] < 3 or d["sd"] == 0:
        d.update(W=float("nan"), p=float("nan"))
        return d
    w, p = stats.shapiro(x[:5000])
    d.update(W=float(w), p=float(p))
    return d


# ---------------------------------------------------------------- t 检验


def t_one(x, mu):
    n, m, s = msd(x)
    r = stats.ttest_1samp(x, mu)
    se = s / math.sqrt(n)
    tc = stats.t.ppf(0.975, n - 1)
    return dict(n=n, mean=m, sd=s, mu=mu, t=float(r.statistic), df=n - 1, p=float(r.pvalue),
                d=(m - mu) / s, lo=m - mu - tc * se, hi=m - mu + tc * se)


def t_ind(a, b):
    n1, m1, s1 = msd(a)
    n2, m2, s2 = msd(b)
    if n1 < 2 or n2 < 2:
        raise hk.UserError("每组至少要 2 个有效数据")
    lev = stats.levene(a, b, center="mean")
    sp = math.sqrt(((n1 - 1) * s1 ** 2 + (n2 - 1) * s2 ** 2) / (n1 + n2 - 2))
    diff = m1 - m2
    out = dict(n1=n1, m1=m1, s1=s1, n2=n2, m2=m2, s2=s2, diff=diff, F_lev=float(lev.statistic), p_lev=float(lev.pvalue),
               d=diff / sp if sp else float("nan"))
    J = 1 - 3 / (4 * (n1 + n2) - 9)
    out["g"] = out["d"] * J
    for tag, eq in (("st", True), ("we", False)):
        r = stats.ttest_ind(a, b, equal_var=eq)
        if eq:
            df, se = n1 + n2 - 2, sp * math.sqrt(1 / n1 + 1 / n2)
        else:
            v1, v2 = s1 ** 2 / n1, s2 ** 2 / n2
            se = math.sqrt(v1 + v2)
            df = (v1 + v2) ** 2 / (v1 ** 2 / (n1 - 1) + v2 ** 2 / (n2 - 1))
        tc = stats.t.ppf(0.975, df)
        out[tag] = dict(t=float(r.statistic), df=df, p=float(r.pvalue), lo=diff - tc * se, hi=diff + tc * se)
    out["use"] = "we" if out["p_lev"] < 0.05 else "st"
    return out


def t_paired(a, b):
    a, b = np.asarray(a, float), np.asarray(b, float)
    d = a - b
    n, md, sd = msd(d)
    r = stats.ttest_rel(a, b)
    tc = stats.t.ppf(0.975, n - 1)
    cor = stats.pearsonr(a, b) if n > 2 and a.std() and b.std() else None
    return dict(n=n, m1=float(a.mean()), s1=float(a.std(ddof=1)), m2=float(b.mean()), s2=float(b.std(ddof=1)), diff=md, sdd=sd,
                t=float(r.statistic), df=n - 1, p=float(r.pvalue), dz=md / sd if sd else float("nan"),
                lo=md - tc * sd / math.sqrt(n), hi=md + tc * sd / math.sqrt(n),
                r=float(cor[0]) if cor else float("nan"), p_r=float(cor[1]) if cor else float("nan"))


# ---------------------------------------------------------------- 方差分析


def anova1(groups):
    gs = [np.asarray(v, float) for v in groups.values()]
    if len(gs) < 2 or any(len(x) < 2 for x in gs):
        raise hk.UserError("方差分析每组至少要 2 个有效数据")
    k, N = len(gs), sum(len(x) for x in gs)
    allx = np.concatenate(gs)
    gm = allx.mean()
    ssb = sum(len(x) * (x.mean() - gm) ** 2 for x in gs)
    ssw = sum(((x - x.mean()) ** 2).sum() for x in gs)
    dfb, dfw = k - 1, N - k
    F = (ssb / dfb) / (ssw / dfw)
    p = float(stats.f.sf(F, dfb, dfw))
    lev = stats.levene(*gs, center="mean")
    w = [len(x) / x.var(ddof=1) for x in gs]
    W = sum(w)
    mw = sum(wi * x.mean() for wi, x in zip(w, gs)) / W
    A = sum(wi * (x.mean() - mw) ** 2 for wi, x in zip(w, gs)) / (k - 1)
    lam = sum((1 - wi / W) ** 2 / (len(x) - 1) for wi, x in zip(w, gs))
    Fw = A / (1 + 2 * (k - 2) / (k * k - 1) * lam)
    df2w = (k * k - 1) / (3 * lam)
    eta = ssb / (ssb + ssw)
    omega = (ssb - dfb * ssw / dfw) / (ssb + ssw + ssw / dfw)
    desc = [(name, *msd(x)) for name, x in zip(groups, gs)]
    names = list(groups)
    post = []
    unequal = lev.pvalue < 0.05
    if unequal:
        for i in range(k):
            for j in range(i + 1, k):
                a, b = gs[i], gs[j]
                va, vb = a.var(ddof=1) / len(a), b.var(ddof=1) / len(b)
                se = math.sqrt(va + vb)
                df = (va + vb) ** 2 / (va ** 2 / (len(a) - 1) + vb ** 2 / (len(b) - 1))
                q = abs(a.mean() - b.mean()) / se * math.sqrt(2)
                pp = float(stats.studentized_range.sf(q, k, df))
                post.append((names[i], names[j], a.mean() - b.mean(), se, min(1.0, pp)))
    else:
        th = stats.tukey_hsd(*gs)
        msw = ssw / dfw
        for i in range(k):
            for j in range(i + 1, k):
                se = math.sqrt(msw * (1 / len(gs[i]) + 1 / len(gs[j])))
                post.append((names[i], names[j], gs[i].mean() - gs[j].mean(), se, float(th.pvalue[i, j])))
    return dict(k=k, N=N, ssb=ssb, ssw=ssw, dfb=dfb, dfw=dfw, F=F, p=p, eta=eta, omega=max(0.0, omega),
                F_lev=float(lev.statistic), p_lev=float(lev.pvalue), dfl=(k - 1, N - k),
                Fw=Fw, df2w=df2w, pw=float(stats.f.sf(Fw, k - 1, df2w)), desc=desc, post=post,
                post_name="Games-Howell" if unequal else "Tukey HSD", unequal=unequal)


# ---------------------------------------------------------------- 卡方


def crosstab(a, b):
    ra, cb = order_levels(a), order_levels(b)
    t = np.zeros((len(ra), len(cb)), int)
    ia, ib = {k: i for i, k in enumerate(ra)}, {k: i for i, k in enumerate(cb)}
    for x, y in zip(a, b):
        t[ia[x], ib[y]] += 1
    return ra, cb, t


def chisq(a, b):
    ra, cb, t = crosstab(a, b)
    if len(ra) < 2 or len(cb) < 2:
        raise hk.UserError("卡方检验两个变量都要至少有两类")
    keep_r, keep_c = t.sum(1) > 0, t.sum(0) > 0
    t2 = t[keep_r][:, keep_c]
    chi, p, df, exp = stats.chi2_contingency(t2, correction=False)
    n = int(t2.sum())
    out = dict(rows=ra, cols=cb, table=t, chi=float(chi), df=int(df), p=float(p), n=n,
               V=math.sqrt(chi / (n * (min(t2.shape) - 1))), low=int((exp < 5).sum()), cells=exp.size,
               min_exp=float(exp.min()))
    if t2.shape == (2, 2):
        yc, yp, _, _ = stats.chi2_contingency(t2, correction=True)
        out.update(yates=float(yc), p_yates=float(yp), fisher=float(stats.fisher_exact(t2).pvalue))
        (a_, b_), (c_, d_) = t2
        out["OR"] = (a_ * d_) / (b_ * c_) if b_ * c_ else float("inf")
    return out


# ---------------------------------------------------------------- 相关


def corr(cols, method="pearson"):
    k = len(cols)
    r, p = np.eye(k), np.zeros((k, k))
    for i in range(k):
        for j in range(i + 1, k):
            res = stats.pearsonr(cols[i], cols[j]) if method == "pearson" else stats.spearmanr(cols[i], cols[j])
            r[i, j] = r[j, i] = float(res[0])
            p[i, j] = p[j, i] = float(res[1])
    return r, p


# ---------------------------------------------------------------- 回归


def design(nums, cats, names_n, names_c):
    """数值自变量原样，分类自变量哑变量（第一类做参照）"""
    X, names, ref = [np.asarray(v, float) for v in nums], list(names_n), {}
    for vals, nm in zip(cats, names_c):
        lv = order_levels(vals)
        ref[nm] = lv[0]
        for L in lv[1:]:
            X.append(np.array([1.0 if v == L else 0.0 for v in vals]))
            names.append(f"{nm}：{L}（参照 {lv[0]}）")
    return (np.column_stack(X) if X else np.empty((len(nums[0]) if nums else 0, 0))), names, ref


def ols(y, X, names):
    y = np.asarray(y, float)
    n, k = X.shape
    if n <= k + 1:
        raise hk.UserError(f"样本太少：{n} 个有效样本、{k} 个自变量，样本至少要比自变量多 2 个（最好 10 倍以上）")
    A = np.column_stack([np.ones(n), X])
    if np.linalg.matrix_rank(A) < A.shape[1]:
        raise hk.UserError("自变量之间完全共线（比如一个是另一个的倍数，或哑变量全写进去了），去掉一个再算")
    b, *_ = np.linalg.lstsq(A, y, rcond=None)
    res = y - A @ b
    sse = float(res @ res)
    sst = float(((y - y.mean()) ** 2).sum())
    dfe = n - k - 1
    mse = sse / dfe
    cov = mse * np.linalg.inv(A.T @ A)
    se = np.sqrt(np.diag(cov))
    t = b / se
    p = 2 * stats.t.sf(np.abs(t), dfe)
    sy = y.std(ddof=1)
    beta = [float("nan")] + [float(b[i + 1] * X[:, i].std(ddof=1) / sy) for i in range(k)]
    vif = [float("nan")]
    for i in range(k):
        if k == 1:
            vif.append(1.0)
            continue
        o = np.delete(X, i, axis=1)
        Ao = np.column_stack([np.ones(n), o])
        bo, *_ = np.linalg.lstsq(Ao, X[:, i], rcond=None)
        r2 = 1 - ((X[:, i] - Ao @ bo) ** 2).sum() / ((X[:, i] - X[:, i].mean()) ** 2).sum()
        vif.append(1 / (1 - r2) if r2 < 1 else float("inf"))
    R2 = 1 - sse / sst
    F = ((sst - sse) / k) / mse
    tc = stats.t.ppf(0.975, dfe)
    dw = float((np.diff(res) ** 2).sum() / sse)
    coef = [dict(name=nm, B=float(b[i]), se=float(se[i]), beta=beta[i], t=float(t[i]), p=float(p[i]),
                 lo=float(b[i] - tc * se[i]), hi=float(b[i] + tc * se[i]), vif=vif[i])
            for i, nm in enumerate(["（常量）"] + names)]
    return dict(n=n, k=k, R2=R2, adjR2=1 - (1 - R2) * (n - 1) / dfe, F=F, df1=k, df2=dfe, p=float(stats.f.sf(F, k, dfe)),
                coef=coef, dw=dw, R=math.sqrt(max(R2, 0)))


def logit(y01, X, names):
    y = np.asarray(y01, float)
    n, k = X.shape
    A = np.column_stack([np.ones(n), X])
    if np.linalg.matrix_rank(A) < A.shape[1]:
        raise hk.UserError("自变量之间完全共线，去掉一个再算")
    b = np.zeros(k + 1)
    b[0] = math.log(y.mean() / (1 - y.mean()))
    ok = False
    for _ in range(50):
        eta = np.clip(A @ b, -30, 30)
        pr = 1 / (1 + np.exp(-eta))
        W = pr * (1 - pr)
        H = A.T @ (A * W[:, None])
        try:
            step = np.linalg.solve(H, A.T @ (y - pr))
        except np.linalg.LinAlgError:
            break
        b = b + step
        if np.abs(step).max() < 1e-8:
            ok = True
            break
    eta = np.clip(A @ b, -30, 30)
    pr = 1 / (1 + np.exp(-eta))
    sep = (not ok) or np.abs(b).max() > 15
    cov = np.linalg.pinv(A.T @ (A * (pr * (1 - pr))[:, None]))
    se = np.sqrt(np.diag(cov))
    eps = 1e-12
    ll = float((y * np.log(pr + eps) + (1 - y) * np.log(1 - pr + eps)).sum())
    p0 = y.mean()
    ll0 = float(n * (p0 * math.log(p0) + (1 - p0) * math.log(1 - p0)))
    G = 2 * (ll - ll0)
    cs = 1 - math.exp(-G / n)
    nag = cs / (1 - math.exp(2 * ll0 / n))
    wald = (b / se) ** 2
    coef = [dict(name=nm, B=float(b[i]), se=float(se[i]), wald=float(wald[i]), p=float(stats.chi2.sf(wald[i], 1)),
                 OR=float(math.exp(min(b[i], 700))), lo=float(math.exp(min(b[i] - 1.96 * se[i], 700))),
                 hi=float(math.exp(min(b[i] + 1.96 * se[i], 700))))
            for i, nm in enumerate(["（常量）"] + names)]
    pred = (pr >= 0.5).astype(float)
    hl = hosmer(y, pr)
    return dict(n=n, k=k, m2ll=-2 * ll, G=G, df=k, p=float(stats.chi2.sf(G, k)), cs=cs, nag=nag,
                acc=float((pred == y).mean()), sens=float(((pred == 1) & (y == 1)).sum() / max(1, (y == 1).sum())),
                spec=float(((pred == 0) & (y == 0)).sum() / max(1, (y == 0).sum())), coef=coef, sep=sep, hl=hl, n1=int(y.sum()))


def hosmer(y, pr, g=10):
    o = np.argsort(pr, kind="mergesort")
    groups = np.array_split(o, g)
    chi = 0.0
    for idx in groups:
        if not len(idx):
            continue
        e1, o1, m = pr[idx].sum(), y[idx].sum(), len(idx)
        e0, o0 = m - e1, m - o1
        chi += (o1 - e1) ** 2 / max(e1, 1e-9) + (o0 - e0) ** 2 / max(e0, 1e-9)
    df = len([x for x in groups if len(x)]) - 2
    return (chi, df, float(stats.chi2.sf(chi, df))) if df > 0 else None


# ---------------------------------------------------------------- 非参数


def mann_whitney(a, b):
    a, b = np.asarray(a, float), np.asarray(b, float)
    n1, n2 = len(a), len(b)
    allx = np.concatenate([a, b])
    rk = stats.rankdata(allx)
    R1 = rk[:n1].sum()
    U1 = R1 - n1 * (n1 + 1) / 2
    U = min(U1, n1 * n2 - U1)
    N = n1 + n2
    _, cnt = np.unique(allx, return_counts=True)
    tie = (cnt ** 3 - cnt).sum()
    sd = math.sqrt(n1 * n2 / 12 * ((N + 1) - tie / (N * (N - 1))))
    z = (U - n1 * n2 / 2) / sd if sd else 0.0
    p = float(2 * stats.norm.sf(abs(z)))
    exact = None
    if N <= 30 and tie == 0:
        exact = float(stats.mannwhitneyu(a, b, method="exact").pvalue)
    return dict(n1=n1, n2=n2, md1=float(np.median(a)), md2=float(np.median(b)), mr1=R1 / n1, mr2=rk[n1:].sum() / n2,
                U=float(U), W=float(min(R1, rk[n1:].sum())), z=-abs(z), p=p, r=abs(z) / math.sqrt(N), exact=exact)


def kruskal(groups):
    gs = [np.asarray(v, float) for v in groups.values()]
    r = stats.kruskal(*gs)
    allx = np.concatenate(gs)
    rk = stats.rankdata(allx)
    out, i = [], 0
    for name, x in zip(groups, gs):
        out.append((name, len(x), float(np.median(x)), float(rk[i:i + len(x)].mean())))
        i += len(x)
    N, k = len(allx), len(gs)
    H = float(r.statistic)
    post = []
    _, cnt = np.unique(allx, return_counts=True)
    C = 1 - (cnt ** 3 - cnt).sum() / (N ** 3 - N)
    m = k * (k - 1) // 2
    for a in range(k):
        for b in range(a + 1, k):
            se = math.sqrt(C * N * (N + 1) / 12 * (1 / out[a][1] + 1 / out[b][1]))
            z = (out[a][3] - out[b][3]) / se
            pp = float(2 * stats.norm.sf(abs(z)))
            post.append((out[a][0], out[b][0], z, pp, min(1.0, pp * m)))
    return dict(H=H, df=k - 1, p=float(r.pvalue), N=N, desc=out, eps2=H / (N - 1), post=post)


def wilcoxon(a, b):
    a, b = np.asarray(a, float), np.asarray(b, float)
    d = a - b
    nz = d[d != 0]
    n = len(nz)
    if n < 2:
        raise hk.UserError("两次测量几乎都一样，没法做 Wilcoxon 检验")
    rk = stats.rankdata(np.abs(nz))
    Wp, Wn = float(rk[nz > 0].sum()), float(rk[nz < 0].sum())
    _, cnt = np.unique(np.abs(nz), return_counts=True)
    var = n * (n + 1) * (2 * n + 1) / 24 - (cnt ** 3 - cnt).sum() / 48
    z = (min(Wp, Wn) - n * (n + 1) / 4) / math.sqrt(var)
    return dict(n=len(d), n0=int((d == 0).sum()), npos=int((nz > 0).sum()), nneg=int((nz < 0).sum()),
                md1=float(np.median(a)), md2=float(np.median(b)), Wp=Wp, Wn=Wn, z=float(z),
                p=float(2 * stats.norm.sf(abs(z))), r=abs(z) / math.sqrt(len(d)))
