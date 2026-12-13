"""回归的核心计算：OLS、稳健标准误（HC1）、聚类标准误、吸收多维固定效应（交替去均值），口径对齐 Stata 的 regress / reghdfe。"""
from __future__ import annotations

import math

import numpy as np
from scipy import stats

import hk_route as hk


def codes(vals):
    """任意取值 -> 0..G-1 的整数编码"""
    m, out = {}, np.empty(len(vals), dtype=np.int64)
    for i, v in enumerate(vals):
        out[i] = m.setdefault(v, len(m))
    return out, len(m)


def gmean(M, g, G):
    cnt = np.bincount(g, minlength=G).astype(float)
    out = np.empty_like(M)
    for j in range(M.shape[1]):
        out[:, j] = (np.bincount(g, weights=M[:, j], minlength=G) / cnt)[g]
    return out


def demean(M, fes, tol=1e-12, maxit=5000):
    """减去各维固定效应：一维直接减组均值，多维交替投影到收敛（reghdfe 的做法）"""
    if not fes:
        return M
    if len(fes) == 1:
        g, G = fes[0]
        return M - gmean(M, g, G)
    M = M.copy()
    scale = max(1.0, float(np.abs(M).max()))
    for _ in range(maxit):
        old = M.copy()
        for g, G in fes:
            M -= gmean(M, g, G)
        if np.abs(M - old).max() < tol * scale:
            break
    return M


def drop_singletons(fes):
    """反复去掉固定效应里只出现一次的观测（reghdfe 默认这样做），返回保留的布尔向量"""
    keep = np.ones(len(fes[0][0]), bool)
    while True:
        bad = np.zeros_like(keep)
        for g, G in fes:
            cnt = np.bincount(g[keep], minlength=G)
            bad |= keep & (cnt[g] == 1)
        if not bad.any():
            return keep
        keep &= ~bad


def components(g1, G1, g2, G2):
    """两维固定效应组成的二部图有几个连通块（算被吸收的自由度要用）"""
    parent = list(range(G1 + G2))

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x
    for a, b in zip(g1, g2):
        ra, rb = find(int(a)), find(G1 + int(b))
        if ra != rb:
            parent[ra] = rb
    used = set(int(a) for a in g1) | set(G1 + int(b) for b in g2)
    return len({find(x) for x in used})


def nested(g, cl):
    """固定效应的每一组是不是都只落在一个聚类里"""
    seen = {}
    for a, c in zip(g.tolist(), cl.tolist()):
        if seen.setdefault(a, c) != c:
            return False
    return True


def absorbed_df(fes, cl=None):
    """被固定效应吸收的自由度（含常数项）；嵌套在聚类变量里的那一维不算（reghdfe 的口径）"""
    if not fes:
        return 1
    lv = [(g, G, cl is not None and nested(g, cl)) for g, G in fes]
    df = 1 + sum(G - 1 for g, G, n in lv if not n)
    free = [(g, G) for g, G, n in lv if not n]
    if len(free) == 2:
        (g1, G1), (g2, G2) = free
        df -= components(g1, G1, g2, G2) - 1
    elif len(free) > 2:
        pass  # 多于两维：按各维水平数保守地算
    return df


def fit(y, X, names, fes=(), cluster=None, vce="ols"):
    """y: n；X: n×k（不含常数）；fes: [(编码, 组数)]；cluster: 编码数组或 None；vce: ols / robust / cluster。
    返回 dict：coef 列表（name, b, se, t, p, lo, hi）、omitted、N、R2、r2_within、df_r、F 等"""
    y = np.asarray(y, float)
    X = np.asarray(X, float).reshape(len(y), -1)
    n = len(y)
    fes = list(fes)
    if fes:
        Z = demean(np.column_stack([y, X]), fes)
        yt, Xt = Z[:, 0], Z[:, 1:]
        A, cols = Xt, list(names)
    else:
        yt = y
        A, cols = np.column_stack([X, np.ones(n)]), list(names) + ["_cons"]
    # 共线的列按顺序去掉（Stata：omitted because of collinearity）
    keep, omitted = [], []
    for j in range(A.shape[1]):
        trial = keep + [j]
        col = A[:, j]
        if np.abs(col).max() < 1e-9 * max(1.0, float(np.abs(y).max())) or np.linalg.matrix_rank(A[:, trial], tol=1e-8 * math.sqrt(n)) < len(trial):
            omitted.append(cols[j])
        else:
            keep.append(j)
    A, cols = A[:, keep], [cols[j] for j in keep]
    K = len([c for c in cols if c != "_cons"])
    dfa = absorbed_df(fes)
    df_r = n - K - dfa
    if df_r <= 0:
        raise hk.UserError(f"样本太少：{n} 个观测，要估的系数和固定效应一共 {K + dfa} 个，不够算")
    XtX = A.T @ A
    inv = np.linalg.inv(XtX)
    b = inv @ (A.T @ yt)
    e = yt - A @ b
    sse = float(e @ e)
    dfm = df_r
    if vce == "ols":
        V = inv * (sse / df_r)
    elif vce == "robust":
        meat = (A * (e ** 2)[:, None]).T @ A
        V = inv @ meat @ inv * (n / df_r)
    else:
        g, G = cluster
        if G < 2:
            raise hk.UserError("聚类变量只有一个取值，没法聚类")
        U = np.zeros((G, A.shape[1]))
        for j in range(A.shape[1]):
            U[:, j] = np.bincount(g, weights=A[:, j] * e, minlength=G)
        meat = U.T @ U
        kc = K + absorbed_df(fes, g)
        V = inv @ meat @ inv * (G / (G - 1)) * ((n - 1) / (n - kc))
        dfm = G - 1
    se = np.sqrt(np.maximum(np.diag(V), 0))
    t = np.divide(b, se, out=np.full_like(b, np.nan), where=se > 0)
    p = 2 * stats.t.sf(np.abs(t), dfm)
    tc = stats.t.ppf(0.975, dfm)
    sst = float(((y - y.mean()) ** 2).sum())
    r2 = 1 - sse / sst if sst > 0 else float("nan")
    r2w = None
    if fes:
        sstw = float((yt ** 2).sum())
        r2w = 1 - sse / sstw if sstw > 0 else float("nan")
    coef = [dict(name=c, b=float(b[i]), se=float(se[i]), t=float(t[i]), p=float(p[i]), lo=float(b[i] - tc * se[i]), hi=float(b[i] + tc * se[i]))
            for i, c in enumerate(cols)]
    if fes:  # reghdfe 报的常数项：ȳ − x̄b
        xb = X.mean(axis=0)
        bmap = {c["name"]: c["b"] for c in coef}
        cons = float(y.mean() - sum(xb[i] * bmap.get(nm, 0.0) for i, nm in enumerate(names)))
    else:
        cons = None
    # 回归整体的 F（只看自变量）
    idx = [i for i, c in enumerate(cols) if c != "_cons"]
    F = Fp = None
    if idx:
        bb, VV = b[idx], V[np.ix_(idx, idx)]
        try:
            F = float(bb @ np.linalg.solve(VV, bb) / len(idx))
            Fp = float(stats.f.sf(F, len(idx), dfm))
        except np.linalg.LinAlgError:
            pass
    adj = 1 - (1 - r2) * (n - 1) / df_r if fes == [] else None
    return dict(coef=coef, omitted=omitted, N=n, K=K, R2=r2, adjR2=adj, r2_within=r2w, df_r=df_r, df_t=dfm, F=F, Fp=Fp,
                cons=cons, V=V, cols=cols, b=b, vce=vce, G=cluster[1] if cluster else None)


def wald(r, names):
    """几个系数同时为 0 的 F 检验（事件研究的事前系数）"""
    idx = [r["cols"].index(n) for n in names if n in r["cols"]]
    if not idx:
        return None, None, 0
    bb, VV = r["b"][idx], r["V"][np.ix_(idx, idx)]
    F = float(bb @ np.linalg.solve(VV, bb) / len(idx))
    return F, float(stats.f.sf(F, len(idx), r["df_t"])), len(idx)


def pctile(x, q):
    """Stata 的 _pctile / summarize 口径：P = n·q/100，是整数取第 P、P+1 个的平均，否则取第 ⌈P⌉ 个"""
    s = np.sort(np.asarray(x, float))
    n = len(s)
    P = n * q / 100
    if q <= 0:
        return float(s[0])
    if q >= 100:
        return float(s[-1])
    if abs(P - round(P)) < 1e-9:
        i = int(round(P))
        return float((s[i - 1] + s[min(i, n - 1)]) / 2)
    return float(s[int(math.ceil(P)) - 1])


def iv2sls(y, Xex, names_ex, En, names_en, Z, fes=(), cluster=None, vce="ols"):
    """两阶段最小二乘：y 对 [内生变量, 外生控制] 回归，工具变量 Z。口径对齐 ivreghdfe / ivregress 2sls（small）。"""
    y = np.asarray(y, float)
    n = len(y)
    Xex = np.asarray(Xex, float).reshape(n, -1)
    En = np.asarray(En, float).reshape(n, -1)
    Z = np.asarray(Z, float).reshape(n, -1)
    if Z.shape[1] < En.shape[1]:
        raise hk.UserError(f"工具变量 {Z.shape[1]} 个，比内生变量 {En.shape[1]} 个少，识别不了；工具变量至少要和内生变量一样多")
    fes = list(fes)
    if fes:
        M = demean(np.column_stack([y, En, Xex, Z]), fes)
        k1, k2 = En.shape[1], Xex.shape[1]
        yt, Et, Wt, Zt = M[:, 0], M[:, 1:1 + k1], M[:, 1 + k1:1 + k1 + k2], M[:, 1 + k1 + k2:]
        cons = []
    else:
        yt, Et, Wt, Zt = y, En, np.column_stack([Xex, np.ones(n)]), Z
        cons = ["_cons"]
    X = np.column_stack([Et, Wt])
    Zf = np.column_stack([Zt, Wt])
    cols = list(names_en) + list(names_ex) + cons
    if np.linalg.matrix_rank(Zf) < Zf.shape[1] or np.linalg.matrix_rank(X) < X.shape[1]:
        raise hk.UserError("工具变量或控制变量之间完全共线，去掉重复的再算")
    PZ = Zf @ np.linalg.solve(Zf.T @ Zf, Zf.T)
    Xh = PZ @ X
    inv = np.linalg.inv(Xh.T @ X)
    b = inv @ (Xh.T @ yt)
    e = yt - X @ b
    K = X.shape[1] - len(cons)
    dfa = absorbed_df(fes) if fes else 1
    df_r = n - K - dfa
    sse = float(e @ e)
    dfm = df_r
    if vce == "ols":
        V = inv * (sse / df_r)
    elif vce == "robust":
        meat = (Xh * (e ** 2)[:, None]).T @ Xh
        V = inv @ meat @ inv.T * (n / df_r)
    else:
        g, G = cluster
        U = np.zeros((G, Xh.shape[1]))
        for j in range(Xh.shape[1]):
            U[:, j] = np.bincount(g, weights=Xh[:, j] * e, minlength=G)
        kc = K + (absorbed_df(fes, g) if fes else 1)
        V = inv @ (U.T @ U) @ inv.T * (G / (G - 1)) * ((n - 1) / (n - kc))
        dfm = G - 1
    se = np.sqrt(np.maximum(np.diag(V), 0))
    t = b / se
    p = 2 * stats.t.sf(np.abs(t), dfm)
    tc = stats.t.ppf(0.975, dfm)
    coef = [dict(name=c, b=float(b[i]), se=float(se[i]), t=float(t[i]), p=float(p[i]), lo=float(b[i] - tc * se[i]), hi=float(b[i] + tc * se[i]))
            for i, c in enumerate(cols)]
    # 第一阶段：每个内生变量对 [Z, W] 回归，看排除的工具变量是否联合显著（同样的标准误口径）
    first = []
    nz = Zt.shape[1]
    for j in range(Et.shape[1]):
        ej = Et[:, j]
        ij = np.linalg.inv(Zf.T @ Zf)
        bj = ij @ (Zf.T @ ej)
        rj = ej - Zf @ bj
        Kf = Zf.shape[1] - len(cons)
        dff = n - Kf - dfa
        if vce == "ols":
            Vj = ij * (float(rj @ rj) / dff)
        elif vce == "robust":
            Vj = ij @ ((Zf * (rj ** 2)[:, None]).T @ Zf) @ ij * (n / dff)
        else:
            g, G = cluster
            U = np.zeros((G, Zf.shape[1]))
            for m in range(Zf.shape[1]):
                U[:, m] = np.bincount(g, weights=Zf[:, m] * rj, minlength=G)
            kc = Kf + (absorbed_df(fes, g) if fes else 1)
            Vj = ij @ (U.T @ U) @ ij * (G / (G - 1)) * ((n - 1) / (n - kc))
        bz, Vz = bj[:nz], Vj[:nz, :nz]
        F = float(bz @ np.linalg.solve(Vz, bz) / nz)
        first.append(dict(coefs=[(float(bj[m]), float(np.sqrt(Vj[m, m]))) for m in range(nz)], F=F))
    sst = float(((y - y.mean()) ** 2).sum())
    return dict(coef=coef, N=n, K=K, R2=1 - sse / sst if sst > 0 else float("nan"), first=first, vce=vce, G=cluster[1] if cluster else None,
                df_r=df_r, df_t=dfm, omitted=[], r2_within=None, adjR2=None, F=None, Fp=None, cols=cols, b=b, V=V)
