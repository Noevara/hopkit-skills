"""统计计算。只用 numpy / scipy，口径对齐 SPSS 与 PROCESS。"""
from __future__ import annotations

import numpy as np
import pandas as pd
from scipy import stats


# ---------- 描述与正态 ----------

def describe(x) -> dict:
    x = np.asarray(pd.Series(x).dropna(), dtype=float)
    n = len(x)
    d = {"n": n, "mean": float(np.mean(x)) if n else np.nan, "sd": float(np.std(x, ddof=1)) if n > 1 else np.nan,
         "min": float(np.min(x)) if n else np.nan, "max": float(np.max(x)) if n else np.nan,
         "skew": np.nan, "kurt": np.nan}
    if n > 3 and np.std(x) > 0:
        d["skew"] = float(stats.skew(x, bias=False))
        d["kurt"] = float(stats.kurtosis(x, bias=False))
    return d


def normality(x) -> dict:
    """偏度、峰度（Kline 标准 |偏度|<2、|峰度|<7）+ Shapiro-Wilk。"""
    d = describe(x)
    x = np.asarray(pd.Series(x).dropna(), dtype=float)
    sw_p = np.nan
    if 3 <= len(x) <= 5000 and np.std(x) > 0:
        sw_p = float(stats.shapiro(x).pvalue)
    ok_shape = (not np.isnan(d["skew"])) and abs(d["skew"]) < 2 and abs(d["kurt"]) < 7
    return {"n": d["n"], "skew": d["skew"], "kurt": d["kurt"], "sw_p": sw_p, "ok": bool(ok_shape)}


# ---------- 信度与效度 ----------

def cronbach(items: pd.DataFrame) -> dict:
    X = items.dropna().to_numpy(dtype=float)
    n, k = X.shape

    def alpha(M):
        kk = M.shape[1]
        if kk < 2:
            return np.nan
        tot = M.sum(axis=1)
        return kk / (kk - 1) * (1 - M.var(axis=0, ddof=1).sum() / tot.var(ddof=1))

    a = float(alpha(X))
    rows = []
    for j, name in enumerate(items.columns):
        rest = np.delete(X, j, axis=1)
        citc = float(np.corrcoef(X[:, j], rest.sum(axis=1))[0, 1])
        rows.append({"item": name, "mean": float(X[:, j].mean()), "sd": float(X[:, j].std(ddof=1)),
                     "citc": citc, "alpha_if_deleted": float(alpha(rest))})
    return {"alpha": a, "n": n, "k": k, "items": rows}


def kmo_bartlett(X: np.ndarray) -> dict:
    n, p = X.shape
    R = np.corrcoef(X, rowvar=False)
    inv = np.linalg.pinv(R)
    d = np.sqrt(np.outer(np.diag(inv), np.diag(inv)))
    P = -inv / d
    np.fill_diagonal(P, 0)
    R0 = R.copy()
    np.fill_diagonal(R0, 0)
    kmo = float((R0 ** 2).sum() / ((R0 ** 2).sum() + (P ** 2).sum()))
    sign, logdet = np.linalg.slogdet(R)
    chi2 = float(-(n - 1 - (2 * p + 5) / 6) * logdet)
    df = p * (p - 1) // 2
    return {"kmo": kmo, "chi2": chi2, "df": df, "p": float(stats.chi2.sf(chi2, df)), "n": n, "p_items": p}


def varimax(L: np.ndarray, tol: float = 1e-8, max_iter: int = 500) -> np.ndarray:
    """Kaiser 标准化的最大方差旋转（与 SPSS 一致）。"""
    h = np.sqrt((L ** 2).sum(axis=1))
    h[h == 0] = 1
    A = L / h[:, None]
    p, k = A.shape
    Rm = np.eye(k)
    d = 0
    for _ in range(max_iter):
        B = A @ Rm
        u, s, vt = np.linalg.svd(A.T @ (B ** 3 - B @ np.diag((B ** 2).sum(axis=0)) / p))
        Rm = u @ vt
        d_new = s.sum()
        if d and d_new < d * (1 + tol):
            break
        d = d_new
    return (A @ Rm) * h[:, None]


def efa_pca(X: np.ndarray, n_factors: int | None = None, rotate: bool = True) -> dict:
    """主成分提取 + 最大方差旋转；不指定因子数时按特征值 > 1。"""
    R = np.corrcoef(X, rowvar=False)
    ev, vec = np.linalg.eigh(R)
    order = np.argsort(ev)[::-1]
    ev, vec = ev[order], vec[:, order]
    p = len(ev)
    k = n_factors or int((ev > 1).sum()) or 1
    L = vec[:, :k] * np.sqrt(ev[:k])
    Lr = varimax(L) if rotate and k > 1 else L.copy()
    for j in range(k):
        if Lr[:, j].sum() < 0:
            Lr[:, j] *= -1
    ss = (Lr ** 2).sum(axis=0)
    order_f = np.argsort(ss)[::-1]
    Lr, ss = Lr[:, order_f], ss[order_f]
    return {"eigen": ev.tolist(), "k": k, "loadings": Lr, "ss": ss.tolist(),
            "var_pct": (ss / p * 100).tolist(), "cum_pct": (np.cumsum(ss) / p * 100).tolist(),
            "init_pct": (ev / p * 100).tolist(), "communality": (Lr ** 2).sum(axis=1).tolist()}


# ---------- 相关 ----------

def corr(df: pd.DataFrame, method: str = "pearson") -> dict:
    cols = list(df.columns)
    k = len(cols)
    r = np.eye(k)
    p = np.zeros((k, k))
    n = np.zeros((k, k), dtype=int)
    for i in range(k):
        for j in range(i + 1, k):
            sub = df[[cols[i], cols[j]]].dropna()
            f = stats.pearsonr if method == "pearson" else stats.spearmanr
            res = f(sub.iloc[:, 0], sub.iloc[:, 1])
            r[i, j] = r[j, i] = float(res[0])
            p[i, j] = p[j, i] = float(res[1])
            n[i, j] = n[j, i] = len(sub)
    return {"cols": cols, "r": r, "p": p, "n": n, "method": method}


# ---------- 差异检验 ----------

def levene(groups) -> dict:
    res = stats.levene(*groups, center="mean")
    k = len(groups)
    N = sum(len(g) for g in groups)
    return {"F": float(res.statistic), "p": float(res.pvalue), "df1": k - 1, "df2": N - k}


def ttest_ind(y: pd.Series, g: pd.Series, order: list) -> dict:
    a = np.asarray(y[g == order[0]].dropna(), float)
    b = np.asarray(y[g == order[1]].dropna(), float)
    lev = levene([a, b])
    st = stats.ttest_ind(a, b, equal_var=True)
    we = stats.ttest_ind(a, b, equal_var=False)
    n1, n2 = len(a), len(b)
    v1, v2 = a.var(ddof=1), b.var(ddof=1)
    sp = np.sqrt(((n1 - 1) * v1 + (n2 - 1) * v2) / (n1 + n2 - 2))
    df_w = (v1 / n1 + v2 / n2) ** 2 / ((v1 / n1) ** 2 / (n1 - 1) + (v2 / n2) ** 2 / (n2 - 1))
    use_welch = lev["p"] < 0.05
    mw = stats.mannwhitneyu(a, b, alternative="two-sided")
    return {
        "groups": [{"name": order[0], **describe(a)}, {"name": order[1], **describe(b)}],
        "levene": lev,
        "student": {"t": float(st.statistic), "df": float(n1 + n2 - 2), "p": float(st.pvalue)},
        "welch": {"t": float(we.statistic), "df": float(df_w), "p": float(we.pvalue)},
        "use": "welch" if use_welch else "student",
        "d": float((a.mean() - b.mean()) / sp) if sp > 0 else np.nan,
        "normal": [normality(a), normality(b)],
        "mannwhitney": {"U": float(mw.statistic), "p": float(mw.pvalue)},
    }


def anova_oneway(y: pd.Series, g: pd.Series, order: list) -> dict:
    groups = [np.asarray(y[g == lv].dropna(), float) for lv in order]
    keep = [(lv, x) for lv, x in zip(order, groups) if len(x) > 0]
    order = [lv for lv, _ in keep]
    groups = [x for _, x in keep]
    k = len(groups)
    allv = np.concatenate(groups)
    N = len(allv)
    gm = allv.mean()
    ssb = sum(len(x) * (x.mean() - gm) ** 2 for x in groups)
    ssw = sum(((x - x.mean()) ** 2).sum() for x in groups)
    df1, df2 = k - 1, N - k
    F = (ssb / df1) / (ssw / df2)
    p = float(stats.f.sf(F, df1, df2))
    # Welch ANOVA
    n = np.array([len(x) for x in groups], float)
    m = np.array([x.mean() for x in groups])
    v = np.array([x.var(ddof=1) for x in groups])
    w = n / v
    mw = (w * m).sum() / w.sum()
    tmp = ((1 - w / w.sum()) ** 2 / (n - 1)).sum()
    Fw = ((w * (m - mw) ** 2).sum() / (k - 1)) / (1 + 2 * (k - 2) / (k ** 2 - 1) * tmp)
    dfw2 = (k ** 2 - 1) / (3 * tmp)
    pw = float(stats.f.sf(Fw, k - 1, dfw2))
    lev = levene(groups)
    use_welch = lev["p"] < 0.05
    post = games_howell(groups, order) if use_welch else tukey(groups, order)
    kw = stats.kruskal(*groups)
    return {
        "groups": [{"name": lv, **describe(x)} for lv, x in zip(order, groups)],
        "levene": lev, "anova": {"F": float(F), "df1": df1, "df2": df2, "p": p},
        "welch": {"F": float(Fw), "df1": k - 1, "df2": float(dfw2), "p": pw},
        "use": "welch" if use_welch else "anova", "eta2": float(ssb / (ssb + ssw)),
        "posthoc": post, "posthoc_method": "Games-Howell" if use_welch else "Tukey HSD",
        "normal": [normality(x) for x in groups],
        "kruskal": {"H": float(kw.statistic), "df": k - 1, "p": float(kw.pvalue)},
    }


def tukey(groups, names) -> list[dict]:
    res = stats.tukey_hsd(*groups)
    out = []
    for i in range(len(groups)):
        for j in range(i + 1, len(groups)):
            out.append({"a": names[i], "b": names[j], "diff": float(groups[i].mean() - groups[j].mean()),
                        "p": float(res.pvalue[i, j])})
    return out


def games_howell(groups, names) -> list[dict]:
    k = len(groups)
    out = []
    for i in range(k):
        for j in range(i + 1, k):
            a, b = groups[i], groups[j]
            na, nb = len(a), len(b)
            va, vb = a.var(ddof=1) / na, b.var(ddof=1) / nb
            diff = a.mean() - b.mean()
            se = np.sqrt(va + vb)
            df = (va + vb) ** 2 / (va ** 2 / (na - 1) + vb ** 2 / (nb - 1))
            q = abs(diff) / se * np.sqrt(2)
            p = float(stats.studentized_range.sf(q, k, df))
            out.append({"a": names[i], "b": names[j], "diff": float(diff), "p": min(p, 1.0)})
    return out


def chisq(r: pd.Series, c: pd.Series, r_order: list, c_order: list) -> dict:
    tab = pd.crosstab(r, c).reindex(index=r_order, columns=c_order, fill_value=0)
    obs = tab.to_numpy()
    chi2, p, df, exp = stats.chi2_contingency(obs, correction=False)
    n = obs.sum()
    small = float((exp < 5).mean())
    out = {"table": tab, "chi2": float(chi2), "df": int(df), "p": float(p), "n": int(n),
           "min_expected": float(exp.min()), "small_share": small,
           "cramer_v": float(np.sqrt(chi2 / (n * (min(obs.shape) - 1)))), "fisher_p": None, "yates": None}
    if obs.shape == (2, 2):
        out["fisher_p"] = float(stats.fisher_exact(obs).pvalue)
        cy = stats.chi2_contingency(obs, correction=True)
        out["yates"] = {"chi2": float(cy[0]), "p": float(cy[1])}
    return out


# ---------- 回归 ----------

def ols(y: np.ndarray, X: np.ndarray, names: list[str]) -> dict:
    """X 不含常数列；返回 B、SE、β、t、p、VIF、HC3 稳健标准误。"""
    n, k = X.shape
    Xc = np.column_stack([np.ones(n), X])
    XtX_inv = np.linalg.pinv(Xc.T @ Xc)
    b = XtX_inv @ Xc.T @ y
    e = y - Xc @ b
    df_res = n - k - 1
    s2 = (e @ e) / df_res
    se = np.sqrt(np.diag(XtX_inv) * s2)
    t = b / se
    p = 2 * stats.t.sf(np.abs(t), df_res)
    h = np.einsum("ij,jk,ik->i", Xc, XtX_inv, Xc)
    meat = Xc.T @ (Xc * (e ** 2 / (1 - h) ** 2)[:, None])
    se_hc3 = np.sqrt(np.diag(XtX_inv @ meat @ XtX_inv))
    p_hc3 = 2 * stats.t.sf(np.abs(b / se_hc3), df_res)
    sst = ((y - y.mean()) ** 2).sum()
    r2 = 1 - (e @ e) / sst
    adj = 1 - (1 - r2) * (n - 1) / df_res
    F = (r2 / k) / ((1 - r2) / df_res) if k else np.nan
    sdx = X.std(axis=0, ddof=1)
    beta = b[1:] * sdx / y.std(ddof=1)
    vif = []
    for j in range(k):
        if k == 1:
            vif.append(1.0)
            continue
        others = np.delete(X, j, axis=1)
        oc = np.column_stack([np.ones(n), others])
        bj = np.linalg.lstsq(oc, X[:, j], rcond=None)[0]
        res = X[:, j] - oc @ bj
        r2j = 1 - (res @ res) / ((X[:, j] - X[:, j].mean()) ** 2).sum()
        vif.append(float(1 / (1 - r2j)) if r2j < 1 else np.inf)
    # Breusch-Pagan（Koenker 版）
    u2 = e ** 2
    g = np.linalg.lstsq(Xc, u2, rcond=None)[0]
    fit = Xc @ g
    r2_bp = 1 - ((u2 - fit) ** 2).sum() / ((u2 - u2.mean()) ** 2).sum()
    bp = n * r2_bp
    coefs = [{"name": "（常量）", "B": float(b[0]), "SE": float(se[0]), "beta": np.nan, "t": float(t[0]), "p": float(p[0]),
              "vif": np.nan, "p_hc3": float(p_hc3[0])}]
    for j, nm in enumerate(names):
        coefs.append({"name": nm, "B": float(b[j + 1]), "SE": float(se[j + 1]), "beta": float(beta[j]),
                      "t": float(t[j + 1]), "p": float(p[j + 1]), "vif": vif[j], "p_hc3": float(p_hc3[j + 1])})
    return {"n": n, "k": k, "coefs": coefs, "r2": float(r2), "adj_r2": float(adj), "F": float(F),
            "df1": k, "df2": df_res, "p": float(stats.f.sf(F, k, df_res)) if k else np.nan,
            "resid": normality(e), "bp": {"chi2": float(bp), "df": k, "p": float(stats.chi2.sf(bp, k))},
            "b": b, "cov": XtX_inv * s2}


def r2_change(m0: dict, m1: dict) -> dict:
    dr2 = m1["r2"] - m0["r2"]
    q = m1["k"] - m0["k"]
    F = (dr2 / q) / ((1 - m1["r2"]) / m1["df2"])
    return {"dr2": float(dr2), "F": float(F), "df1": q, "df2": m1["df2"], "p": float(stats.f.sf(F, q, m1["df2"]))}


def _coef(y, X):
    Xc = np.column_stack([np.ones(len(y)), X])
    return np.linalg.lstsq(Xc, y, rcond=None)[0]


def mediation(x, m, y, C, boot: int = 5000, seed: int = 2026, conf: float = 0.95) -> dict:
    """PROCESS Model 4：百分位 Bootstrap。C 为协变量矩阵（可为 0 列）。"""
    n = len(y)
    C = C if C is not None else np.empty((n, 0))
    a_m = ols(m, np.column_stack([x, C]), ["X"] + [f"C{i}" for i in range(C.shape[1])])
    b_m = ols(y, np.column_stack([x, m, C]), ["X", "M"] + [f"C{i}" for i in range(C.shape[1])])
    c_m = ols(y, np.column_stack([x, C]), ["X"] + [f"C{i}" for i in range(C.shape[1])])
    a = a_m["coefs"][1]["B"]
    b = b_m["coefs"][2]["B"]
    ind = a * b
    rng = np.random.default_rng(seed)
    est = np.empty(boot)
    for i in range(boot):
        idx = rng.integers(0, n, n)
        xa, ma, ya, Ca = x[idx], m[idx], y[idx], C[idx]
        aa = _coef(ma, np.column_stack([xa, Ca]))[1]
        bb = _coef(ya, np.column_stack([xa, ma, Ca]))[2]
        est[i] = aa * bb
    lo, hi = np.percentile(est, [(1 - conf) / 2 * 100, (1 + conf) / 2 * 100])
    total = c_m["coefs"][1]["B"]
    tcrit = stats.t.ppf((1 + conf) / 2, b_m["df2"])
    direct = b_m["coefs"][1]
    tot = c_m["coefs"][1]
    return {
        "n": n, "boot": boot, "seed": seed,
        "a": a_m["coefs"][1], "b": b_m["coefs"][2], "c": tot, "c_prime": direct,
        "model_m": a_m, "model_y": b_m, "model_total": c_m,
        "indirect": {"effect": float(ind), "boot_se": float(est.std(ddof=1)), "llci": float(lo), "ulci": float(hi)},
        "direct": {"effect": direct["B"], "se": direct["SE"], "p": direct["p"],
                   "llci": direct["B"] - tcrit * direct["SE"], "ulci": direct["B"] + tcrit * direct["SE"]},
        "total": {"effect": total, "se": tot["SE"], "p": tot["p"],
                  "llci": total - tcrit * tot["SE"], "ulci": total + tcrit * tot["SE"]},
        "ratio": float(ind / total) if total != 0 and np.sign(ind) == np.sign(total) else None,
    }


def moderation(x, w, y, C, w_points: list[tuple[str, float]], center: bool = True, conf: float = 0.95) -> dict:
    """PROCESS Model 1。w_points：简单斜率取值 [(标签, 原始 W 值)]。"""
    n = len(y)
    C = C if C is not None else np.empty((n, 0))
    xm = x.mean() if center else 0.0
    wm = w.mean() if center else 0.0
    xc, wc = x - xm, w - wm
    cn = [f"C{i}" for i in range(C.shape[1])]
    full = ols(y, np.column_stack([xc, wc, xc * wc, C]), ["X", "W", "XW"] + cn)
    base = ols(y, np.column_stack([xc, wc, C]), ["X", "W"] + cn)
    ch = r2_change(base, full)
    V = full["cov"]
    b = full["b"]
    tcrit = stats.t.ppf((1 + conf) / 2, full["df2"])
    slopes = []
    for label, wv in w_points:
        wvc = wv - wm
        est = b[1] + b[3] * wvc
        se = np.sqrt(V[1, 1] + wvc ** 2 * V[3, 3] + 2 * wvc * V[1, 3])
        t = est / se
        slopes.append({"label": label, "w": float(wv), "effect": float(est), "se": float(se), "t": float(t),
                       "p": float(2 * stats.t.sf(abs(t), full["df2"])),
                       "llci": float(est - tcrit * se), "ulci": float(est + tcrit * se)})
    return {"n": n, "model": full, "change": ch, "slopes": slopes, "centered": center}


# ---------- 项目分析（量表编制） ----------

def item_analysis(items: pd.DataFrame, share: float = 0.27) -> dict:
    """高低分组决断值、题总相关、校正题总相关、删除后 α、单因子共同度与载荷（吴明隆的项目分析摘要表口径）。"""
    X = items.dropna().to_numpy(dtype=float)
    n, k = X.shape
    tot = X.sum(axis=1)
    srt = np.sort(tot)
    kk = int(np.ceil(share * n))
    lo_cut, hi_cut = float(srt[kk - 1]), float(srt[n - kk])
    low, high = tot <= lo_cut, tot >= hi_cut
    rel = cronbach(items.dropna())
    R = np.corrcoef(X, rowvar=False)
    ev, vec = np.linalg.eigh(R)
    l1 = vec[:, -1] * np.sqrt(ev[-1])
    if l1.sum() < 0:
        l1 = -l1
    rows = []
    for j, name in enumerate(items.columns):
        hi_v, lo_v = X[high, j], X[low, j]
        lev = levene([hi_v, lo_v])
        welch = lev["p"] < 0.05
        tt = stats.ttest_ind(hi_v, lo_v, equal_var=not welch)
        it = rel["items"][j]
        rows.append({"item": name, "t": float(tt.statistic), "p": float(tt.pvalue), "welch": bool(welch),
                     "levene_p": lev["p"], "hi_mean": float(hi_v.mean()), "lo_mean": float(lo_v.mean()),
                     "r_total": float(np.corrcoef(X[:, j], tot)[0, 1]), "citc": it["citc"],
                     "alpha_if_deleted": it["alpha_if_deleted"], "communality": float(l1[j] ** 2),
                     "loading": float(l1[j])})
    return {"n": n, "k": k, "alpha": rel["alpha"], "lo_cut": lo_cut, "hi_cut": hi_cut,
            "n_low": int(low.sum()), "n_high": int(high.sum()), "items": rows}


# ---------- 验证性因子分析（最大似然） ----------

class _CFAModel:
    """因子方差固定为 1、因子间自由相关、每题只属于一个因子的 CFA。参数：载荷、残差方差、因子相关。"""

    def __init__(self, S: np.ndarray, groups: list[list[int]]):
        self.S, self.groups = S, groups
        self.p, self.k = S.shape[0], len(groups)
        self.load_idx = [(i, j) for j, g in enumerate(groups) for i in g]
        self.phi_idx = [(a, b) for a in range(self.k) for b in range(a)]
        self.nl, self.q = len(self.load_idx), len(self.load_idx) + self.p + len(self.phi_idx)
        self.logdetS = np.linalg.slogdet(S)[1]

    def unpack(self, t):
        L = np.zeros((self.p, self.k))
        for v, (i, j) in zip(t[:self.nl], self.load_idx):
            L[i, j] = v
        th = np.asarray(t[self.nl:self.nl + self.p])
        Phi = np.eye(self.k)
        for v, (a, b) in zip(t[self.nl + self.p:], self.phi_idx):
            Phi[a, b] = Phi[b, a] = v
        return L, th, Phi

    def sigma(self, t):
        L, th, Phi = self.unpack(t)
        return L @ Phi @ L.T + np.diag(th)

    def fg(self, t):
        L, th, Phi = self.unpack(t)
        Sig = L @ Phi @ L.T + np.diag(th)
        sign, ld = np.linalg.slogdet(Sig)
        if sign <= 0:
            return 1e10, np.zeros_like(t)
        Si = np.linalg.inv(Sig)
        F = ld + np.trace(self.S @ Si) - self.logdetS - self.p
        G = Si @ (Sig - self.S) @ Si
        gL, gP = 2 * G @ L @ Phi, 2 * (L.T @ G @ L)
        g = np.concatenate([[gL[i, j] for i, j in self.load_idx], np.diag(G), [gP[a, b] for a, b in self.phi_idx]])
        return float(F), g

    def derivs(self, t):
        """dΣ/dθ（每个参数一个 p×p 矩阵）。"""
        L, th, Phi = self.unpack(t)
        LP = L @ Phi
        out = []
        for i, j in self.load_idx:
            D = np.zeros((self.p, self.p))
            D[i, :] += LP[:, j]
            D[:, i] += LP[:, j]
            out.append(D)
        for i in range(self.p):
            D = np.zeros((self.p, self.p))
            D[i, i] = 1
            out.append(D)
        for a, b in self.phi_idx:
            out.append(np.outer(L[:, a], L[:, b]) + np.outer(L[:, b], L[:, a]))
        return out

    def info(self, t):
        """F_ML 的期望 Hessian：H_ij = tr(Σ⁻¹ Δi Σ⁻¹ Δj)。"""
        Si = np.linalg.inv(self.sigma(t))
        Ds = self.derivs(t)
        A = [Si @ D @ Si for D in Ds]
        return np.array([[float((A[i] * Ds[j]).sum()) for j in range(len(Ds))] for i in range(len(Ds))])


def _ml_chi2(S, Sig, n1):
    p = S.shape[0]
    Si = np.linalg.inv(Sig)
    F = np.linalg.slogdet(Sig)[1] + np.trace(S @ Si) - np.linalg.slogdet(S)[1] - p
    return max(float(F), 0.0) * n1


def _rmsea_ci(chi2, df, n1, level=0.90):
    from scipy.optimize import brentq

    def cdf(lam):
        return stats.chi2.cdf(chi2, df) if lam <= 0 else stats.ncx2.cdf(chi2, df, lam)

    def solve(target):
        if cdf(0) < target:
            return 0.0
        hi = max(chi2, 1.0)
        while cdf(hi) > target:
            hi *= 2
        return brentq(lambda lam: cdf(lam) - target, 0, hi)

    lo, up = solve((1 + level) / 2), solve((1 - level) / 2)
    return float(np.sqrt(lo / (df * n1))), float(np.sqrt(up / (df * n1)))


def cfa(X: np.ndarray, groups: list[list[int]]) -> dict:
    """最大似然 CFA，口径对齐 AMOS：样本协方差除以 N − 1，χ² = (N − 1)·F_ML；标准误用期望信息矩阵。

    groups：每个因子包含的题项列号。返回载荷（标记题 = 1 的非标准化载荷、SE、C.R.、p，以及标准化载荷）、
    因子相关、拟合指标、CR、AVE、HTMT。"""
    from scipy.optimize import minimize

    n, p = X.shape
    n1 = n - 1
    S = np.cov(X, rowvar=False)
    md = _CFAModel(S, groups)
    k = md.k
    # 初值：每个因子内第一主成分
    sd = np.sqrt(np.diag(S))
    lam0 = np.zeros(p)
    for g in groups:
        R = np.corrcoef(X[:, g], rowvar=False)
        ev, vec = np.linalg.eigh(R)
        v = np.abs(vec[:, -1]) * np.sqrt(max(ev[-1], 1e-6))
        lam0[g] = np.clip(v, 0.3, 0.95) * sd[g]
    th0 = np.maximum(np.diag(S) - lam0 ** 2, 0.1 * np.diag(S))
    sc_ = np.column_stack([X[:, g].mean(axis=1) for g in groups])
    Rf = np.corrcoef(sc_, rowvar=False) if k > 1 else np.eye(1)
    phi0 = [float(np.clip(Rf[a, b], -0.9, 0.9)) for a, b in md.phi_idx]
    t0 = np.concatenate([[lam0[i] for i, _ in md.load_idx], th0, phi0])
    lb = 1e-6 * np.diag(S)
    bounds = [(None, None)] * md.nl + [(float(b), None) for b in lb] + [(-0.999, 0.999)] * len(md.phi_idx)
    res = minimize(md.fg, t0, jac=True, method="L-BFGS-B", bounds=bounds,
                   options={"maxiter": 20000, "ftol": 1e-15, "gtol": 1e-10, "maxcor": 30})
    t = res.x.copy()
    # Fisher 打分再精修几步
    for _ in range(20):
        F0, g = md.fg(t)
        try:
            step = np.linalg.solve(md.info(t), g)
        except np.linalg.LinAlgError:
            break
        tn = t - step
        if np.any(tn[md.nl:md.nl + p] < lb) or np.any(np.abs(tn[md.nl + p:]) >= 1):
            break
        if md.fg(tn)[0] > F0 + 1e-14:
            break
        t = tn
        if np.max(np.abs(step)) < 1e-10:
            break
    # 让每个因子的载荷以正为主
    L, th, Phi = md.unpack(t)
    for j, g in enumerate(groups):
        if L[g, j].sum() < 0:
            for idx, (i, jj) in enumerate(md.load_idx):
                if jj == j:
                    t[idx] = -t[idx]
            for idx, (a, b) in enumerate(md.phi_idx):
                if j in (a, b):
                    t[md.nl + p + idx] = -t[md.nl + p + idx]
    L, th, Phi = md.unpack(t)
    Sig = md.sigma(t)
    F = md.fg(t)[0]
    chi2 = max(F, 0.0) * n1
    df = p * (p + 1) // 2 - md.q
    H = md.info(t)
    try:
        acov = 2.0 / n1 * np.linalg.inv(H)
    except np.linalg.LinAlgError:
        acov = np.full((md.q, md.q), np.nan)
    se = np.sqrt(np.clip(np.diag(acov), 0, None))
    heywood = [i for i in range(p) if th[i] <= lb[i] * 1.0001]

    implied_sd = np.sqrt(np.diag(Sig))
    loads = []
    for j, g in enumerate(groups):
        mk = g[0]
        imk = md.load_idx.index((mk, j))
        l1 = t[imk]
        for i in g:
            ii = md.load_idx.index((i, j))
            li = t[ii]
            std = li / implied_sd[i]
            if i == mk:
                est, s_e, z, pv = 1.0, np.nan, np.nan, np.nan
            else:
                est = li / l1
                gr = np.zeros(md.q)
                gr[ii], gr[imk] = 1 / l1, -li / l1 ** 2
                s_e = float(np.sqrt(gr @ acov @ gr))
                z = est / s_e
                pv = float(2 * stats.norm.sf(abs(z)))
            loads.append({"item": i, "factor": j, "est": float(est), "se": s_e, "z": z, "p": pv,
                          "std": float(std), "smc": float(std ** 2), "theta": float(th[i])})
    phis = []
    for idx, (a, b) in enumerate(md.phi_idx):
        e = t[md.nl + p + idx]
        s_e = se[md.nl + p + idx]
        phis.append({"a": b, "b": a, "r": float(e), "se": float(s_e), "z": float(e / s_e) if s_e > 0 else np.nan,
                     "p": float(2 * stats.norm.sf(abs(e / s_e))) if s_e > 0 else np.nan})
    cr, ave = [], []
    for j in range(k):
        ls = np.array([x["std"] for x in loads if x["factor"] == j])
        cr.append(float(ls.sum() ** 2 / (ls.sum() ** 2 + (1 - ls ** 2).sum())))
        ave.append(float((ls ** 2).mean()))

    # 拟合指标
    chi0 = _ml_chi2(S, np.diag(np.diag(S)), n1)
    df0 = p * (p - 1) // 2
    Si = np.linalg.inv(Sig)
    A = Si @ S
    gfi = 1 - np.trace((A - np.eye(p)) @ (A - np.eye(p))) / np.trace(A @ A)
    agfi = 1 - p * (p + 1) / (2 * df) * (1 - gfi) if df > 0 else np.nan
    d_m, d_0 = max(chi2 - df, 0), max(chi0 - df0, 0)
    cfi = 1 - d_m / max(d_m, d_0) if max(d_m, d_0) > 0 else 1.0
    tli = ((chi0 / df0) - (chi2 / df)) / ((chi0 / df0) - 1) if df > 0 else np.nan
    nfi = 1 - chi2 / chi0
    ifi = (chi0 - chi2) / (chi0 - df)
    rmsea = float(np.sqrt(max(chi2 - df, 0) / (df * n1))) if df > 0 else np.nan
    rlo, rhi = _rmsea_ci(chi2, df, n1) if df > 0 else (np.nan, np.nan)
    dS = np.sqrt(np.diag(S))
    resid = (S - Sig) / np.outer(dS, dS)
    iu = np.triu_indices(p)
    srmr = float(np.sqrt((resid[iu] ** 2).mean()))
    fit = {"chi2": float(chi2), "df": int(df), "p": float(stats.chi2.sf(chi2, df)) if df > 0 else np.nan,
           "chi2_df": float(chi2 / df) if df > 0 else np.nan, "gfi": float(gfi), "agfi": float(agfi),
           "nfi": float(nfi), "ifi": float(ifi), "tli": float(tli), "cfi": float(cfi), "rmsea": rmsea,
           "rmsea_lo": rlo, "rmsea_hi": rhi, "srmr": srmr, "chi2_null": float(chi0), "df_null": df0}

    # HTMT（题项相关的绝对值）
    R = np.abs(np.corrcoef(X, rowvar=False))
    htmt = np.full((k, k), np.nan)
    mono = []
    for g in groups:
        sub = R[np.ix_(g, g)]
        mono.append(sub[np.triu_indices(len(g), 1)].mean() if len(g) > 1 else np.nan)
    for a in range(k):
        for b in range(a):
            het = R[np.ix_(groups[a], groups[b])].mean()
            htmt[a, b] = htmt[b, a] = het / np.sqrt(mono[a] * mono[b])

    # Mardia 多元峰度（AMOS 口径）
    Xc = X - X.mean(axis=0)
    Sb_inv = np.linalg.pinv(Xc.T @ Xc / n)
    dsq = np.einsum("ij,jk,ik->i", Xc, Sb_inv, Xc)
    kurt = float((dsq ** 2).mean() - p * (p + 2))
    kurt_cr = kurt / np.sqrt(8 * p * (p + 2) / n)

    return {"n": n, "p": p, "k": k, "loadings": loads, "phi": phis, "Phi": Phi, "cr": cr, "ave": ave,
            "fit": fit, "htmt": htmt, "heywood": heywood, "converged": bool(res.success) or F < 1e9,
            "mardia": {"kurtosis": kurt, "cr": float(kurt_cr)}, "q": md.q}


# ---------- 多个中介（并列 / 链式）与有调节的中介 ----------

def _paths(k: int, serial: bool) -> list[tuple[int, ...]]:
    if not serial:
        return [(i,) for i in range(k)]
    from itertools import combinations
    out = []
    for r in range(1, k + 1):
        out += list(combinations(range(k), r))
    return sorted(out, key=lambda c: (len(c), c))


def _multi_coefs(x, M, y, C, serial):
    k = M.shape[1]
    a, D = np.zeros(k), np.zeros((k, k))
    for j in range(k):
        cols = [x] + ([M[:, :j]] if serial and j else []) + [C]
        bj = _coef(M[:, j], np.column_stack(cols))
        a[j] = bj[1]
        if serial and j:
            D[j, :j] = bj[2:2 + j]
    by = _coef(y, np.column_stack([x, M, C]))
    return a, D, by[2:2 + k], by[1]


def _path_effect(path, a, D, b):
    e = a[path[0]]
    for u, v in zip(path[:-1], path[1:]):
        e *= D[v, u]
    return e * b[path[-1]]


def multi_mediation(x, Ms: list, y, C, serial: bool, boot: int = 5000, seed: int = 2026, conf: float = 0.95) -> dict:
    """PROCESS 模型 4（多个并列中介）/ 模型 6（链式中介），百分位 Bootstrap；含两两比较（PROCESS contrast = 1）。"""
    n = len(y)
    C = C if C is not None else np.empty((n, 0))
    M = np.column_stack(Ms)
    k = M.shape[1]
    cn = [f"C{i}" for i in range(C.shape[1])]
    models = []
    for j in range(k):
        pre = ["X"] + ([f"M{i + 1}" for i in range(j)] if serial else [])
        cols = [x] + ([M[:, :j]] if serial and j else []) + [C]
        models.append(ols(M[:, j], np.column_stack(cols), pre + cn))
    model_y = ols(y, np.column_stack([x, M, C]), ["X"] + [f"M{i + 1}" for i in range(k)] + cn)
    model_total = ols(y, np.column_stack([x, C]), ["X"] + cn)
    paths = _paths(k, serial)
    a, D, b, cp = _multi_coefs(x, M, y, C, serial)
    point = np.array([_path_effect(pt, a, D, b) for pt in paths])
    rng = np.random.default_rng(seed)
    est = np.empty((boot, len(paths)))
    for r in range(boot):
        idx = rng.integers(0, n, n)
        aa, DD, bb, _ = _multi_coefs(x[idx], M[idx], y[idx], C[idx], serial)
        est[r] = [_path_effect(pt, aa, DD, bb) for pt in paths]
    lo_q, hi_q = (1 - conf) / 2 * 100, (1 + conf) / 2 * 100

    def summ(pt, col):
        lo, hi = np.percentile(col, [lo_q, hi_q])
        return {"effect": float(pt), "boot_se": float(col.std(ddof=1)), "llci": float(lo), "ulci": float(hi)}

    ind = [dict(path=pt, **summ(point[i], est[:, i])) for i, pt in enumerate(paths)]
    total_ind = summ(point.sum(), est.sum(axis=1))
    contrasts = []
    for i in range(len(paths)):
        for j in range(i + 1, len(paths)):
            contrasts.append(dict(a=paths[i], b=paths[j], **summ(point[i] - point[j], est[:, i] - est[:, j])))
    tcrit = stats.t.ppf((1 + conf) / 2, model_y["df2"])
    dr, tot = model_y["coefs"][1], model_total["coefs"][1]
    t2 = stats.t.ppf((1 + conf) / 2, model_total["df2"])
    return {"n": n, "k": k, "serial": serial, "boot": boot, "seed": seed, "models_m": models, "model_y": model_y,
            "model_total": model_total, "indirect": ind, "total_indirect": total_ind, "contrasts": contrasts,
            "direct": {"effect": dr["B"], "se": dr["SE"], "p": dr["p"], "t": dr["t"],
                       "llci": dr["B"] - tcrit * dr["SE"], "ulci": dr["B"] + tcrit * dr["SE"]},
            "total": {"effect": tot["B"], "se": tot["SE"], "p": tot["p"], "t": tot["t"],
                      "llci": tot["B"] - t2 * tot["SE"], "ulci": tot["B"] + t2 * tot["SE"]}}


def _modmed_coefs(x, m, y, w, C, model):
    if model == 7:
        am = _coef(m, np.column_stack([x, w, x * w, C]))
        by = _coef(y, np.column_stack([x, m, C]))
        return am[1], am[3], by[2], 0.0
    am = _coef(m, np.column_stack([x, C]))
    by = _coef(y, np.column_stack([x, m, w, m * w, C]))
    return am[1], 0.0, by[2], by[4]


def moderated_mediation(x, m, y, w, C, model: int, w_points: list[tuple[str, float]], center_w: bool = True,
                        boot: int = 5000, seed: int = 2026, conf: float = 0.95) -> dict:
    """PROCESS 模型 7（W 调节 X→M）/ 模型 14（W 调节 M→Y）。X、M 与连续的 W 先做均值中心化（不改变条件间接效应和指数）。

    w_points：条件间接效应取值 [(标签, 原始 W 值)]。"""
    n = len(y)
    C = C if C is not None else np.empty((n, 0))
    wm = w.mean() if center_w else 0.0
    xc, wc = x - x.mean(), w - wm
    mc = m - m.mean() if model == 14 else m
    cn = [f"C{i}" for i in range(C.shape[1])]
    if model == 7:
        model_m = ols(m, np.column_stack([xc, wc, xc * wc, C]), ["X", "W", "XW"] + cn)
        model_y = ols(y, np.column_stack([xc, m, C]), ["X", "M"] + cn)
        V, bb, ix, iw, df2 = model_m["cov"], model_m["b"], 1, 3, model_m["df2"]
        base = ols(m, np.column_stack([xc, wc, C]), ["X", "W"] + cn)
        change = r2_change(base, model_m)
    else:
        model_m = ols(m, np.column_stack([xc, C]), ["X"] + cn)
        model_y = ols(y, np.column_stack([xc, mc, wc, mc * wc, C]), ["X", "M", "W", "MW"] + cn)
        V, bb, ix, iw, df2 = model_y["cov"], model_y["b"], 2, 4, model_y["df2"]
        base = ols(y, np.column_stack([xc, mc, wc, C]), ["X", "M", "W"] + cn)
        change = r2_change(base, model_y)
    a1, a3, b1, b3 = _modmed_coefs(xc, mc, y, wc, C, model)

    def cond(a1, a3, b1, b3, wv):
        return (a1 + a3 * wv) * b1 if model == 7 else a1 * (b1 + b3 * wv)

    index = a3 * b1 if model == 7 else a1 * b3
    rng = np.random.default_rng(seed)
    wvals = [wv - wm for _, wv in w_points]
    est = np.empty((boot, len(wvals) + 1))
    for r in range(boot):
        idx = rng.integers(0, n, n)
        c = _modmed_coefs(xc[idx], mc[idx], y[idx], wc[idx], C[idx], model)
        est[r, :-1] = [cond(*c, wv) for wv in wvals]
        est[r, -1] = c[1] * c[2] if model == 7 else c[0] * c[3]
    lo_q, hi_q = (1 - conf) / 2 * 100, (1 + conf) / 2 * 100

    def summ(pt, col):
        lo, hi = np.percentile(col, [lo_q, hi_q])
        return {"effect": float(pt), "boot_se": float(col.std(ddof=1)), "llci": float(lo), "ulci": float(hi)}

    conds = [dict(label=lab, w=float(wv), **summ(cond(a1, a3, b1, b3, wv - wm), est[:, i]))
             for i, (lab, wv) in enumerate(w_points)]
    tcrit = stats.t.ppf((1 + conf) / 2, df2)
    slopes = []
    for lab, wv in w_points:
        wvc = wv - wm
        e = bb[ix] + bb[iw] * wvc
        s_e = np.sqrt(V[ix, ix] + wvc ** 2 * V[iw, iw] + 2 * wvc * V[ix, iw])
        tt = e / s_e
        slopes.append({"label": lab, "w": float(wv), "effect": float(e), "se": float(s_e), "t": float(tt),
                       "p": float(2 * stats.t.sf(abs(tt), df2)), "llci": float(e - tcrit * s_e), "ulci": float(e + tcrit * s_e)})
    dr = model_y["coefs"][1]
    t2 = stats.t.ppf((1 + conf) / 2, model_y["df2"])
    return {"n": n, "model": model, "boot": boot, "seed": seed, "model_m": model_m, "model_y": model_y,
            "change": change, "conditional": conds, "index": summ(index, est[:, -1]), "slopes": slopes,
            "direct": {"effect": dr["B"], "se": dr["SE"], "p": dr["p"], "t": dr["t"],
                       "llci": dr["B"] - t2 * dr["SE"], "ulci": dr["B"] + t2 * dr["SE"]}}
