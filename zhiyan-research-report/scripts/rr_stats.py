"""问卷统计：频数、多选、打分题、矩阵题、数值题、交叉表和卡方检验。"""
from __future__ import annotations

import math
from collections import Counter

from rr_data import is_missing, strip_opt, text, to_num


def pct(a, b):
    return 100.0 * a / b if b else 0.0


def f1(x):
    return f"{x:.1f}%"


def kept(sv):
    return [sv.rows[r] for r in sv.keep]


def answers(q, row):
    """这一份答卷在这一题的答案：单选 / 打分返回 [选项]，多选返回 [选项…]，没答返回 []"""
    if q.kind in ("single", "scale"):
        v = row[q.cols[0]]
        return [] if is_missing(v) else [text(v)]
    if q.kind == "multi":
        if len(q.cols) == 1:
            v = row[q.cols[0]]
            return [] if is_missing(v) else [p for p in q.split.split(text(v)) if p]
        return [o for c, o in zip(q.cols, q.options) if not is_missing(row[c]) and q.chosen(row[c])]
    return []


def freq(q, rows):
    """单选、打分：[(选项, 人数, 占比)], 有效人数"""
    cnt, n = Counter(), 0
    for r in rows:
        a = answers(q, r)
        if a:
            cnt[a[0]] += 1
            n += 1
    opts = [o for o in q.options if cnt[o]] + [o for o in cnt if o not in q.options]
    return [(o, cnt[o], pct(cnt[o], n)) for o in opts], n


def multi(q, rows):
    """多选：[(选项, 人数, 占答题人数比例, 占选择次数比例)], 答题人数, 选择总次数"""
    cnt, n = Counter(), 0
    for r in rows:
        a = answers(q, r)
        if a:
            n += 1
            cnt.update(set(a))
    tot = sum(cnt.values())
    opts = [o for o in q.options if cnt[o]] + [o for o in cnt if o not in q.options]
    if len(q.cols) == 1:
        opts.sort(key=lambda o: (bool(_other(o)), -cnt[o]))
    return [(o, cnt[o], pct(cnt[o], n), pct(cnt[o], tot)) for o in opts], n, tot


def _other(o):
    import re
    return re.match(r"^(其他|其它|以上都不|都不|没有|无)", strip_opt(o))


def mean_sd(xs):
    n = len(xs)
    if not n:
        return None, None
    m = sum(xs) / n
    sd = math.sqrt(sum((x - m) ** 2 for x in xs) / (n - 1)) if n > 1 else 0.0
    return m, sd


def scale_scores(q, rows):
    out = []
    for r in rows:
        a = answers(q, r)
        if a and a[0] in q.scores:
            out.append(q.scores[a[0]])
    return out


def top_box(q, xs):
    """打分题里打 4、5 分（或满分 10 分里 8 分以上）的比例"""
    if not xs:
        return 0.0
    top = q.top
    lim = top - 1 if top <= 7 else top - 2
    return pct(sum(x >= lim for x in xs), len(xs))


def matrix(q, rows):
    """矩阵题：[(小题, 有效人数, 均值, 标准差, 高分比例, {分: 人数})]"""
    out = []
    lim = q.top - 1 if q.top <= 7 else q.top - 2
    for c, item in zip(q.cols, q.items):
        xs = [q.score(r[c]) for r in rows if not is_missing(r[c])]
        xs = [x for x in xs if x is not None]
        m, sd = mean_sd(xs)
        out.append((item, len(xs), m, sd, pct(sum(x >= lim for x in xs), len(xs)), Counter(xs)))
    return out


def matrix_labels(q, rows):
    """矩阵题每个分数对应的文字（选项是文字时）"""
    lab = {}
    for c in q.cols:
        for r in rows:
            v = r[c]
            if not is_missing(v) and to_num(v) is None:
                s = q.score(v)
                if s is not None:
                    lab.setdefault(s, strip_opt(text(v)))
    return lab


def numbers(q, rows):
    xs = [to_num(r[q.cols[0]]) for r in rows]
    xs = sorted(x for x in xs if x is not None)
    if not xs:
        return None
    n = len(xs)
    m, sd = mean_sd(xs)

    def qt(p):
        k = (n - 1) * p
        lo = math.floor(k)
        return xs[lo] + (xs[min(lo + 1, n - 1)] - xs[lo]) * (k - lo)
    return {"n": n, "mean": m, "sd": sd, "min": xs[0], "q1": qt(.25), "median": qt(.5), "q3": qt(.75), "max": xs[-1],
            "xs": xs}


def texts(q, rows):
    return [text(r[q.cols[0]]) for r in rows if not is_missing(r[q.cols[0]])]


EDGE = set("的了太很有点是在和与也都就还不没把被让给向对等吗呢吧啊着过个些一我你他她它这那要会能得地么")


def keywords(ts, k=12):
    """开放题里出现多的词：两到四个字的片段，左右两边接的字要有变化（或者在句子头尾），才算一个词"""
    import re
    stop = set("我们 你们 他们 这个 那个 没有 就是 还是 可以 希望 觉得 一些 一下 比较 非常 已经 因为 所以 但是 如果 而且 以及 还有 "
               "自己 什么 怎么 这样 那样 有点 不是 不会 能够 进行 问题 方面 情况 目前 感觉 其实 认为 个人 建议 一点 东西 时候 应该 需要 "
               "可能 现在 真的 特别 稍微".split())
    cnt, lft, rgt = Counter(), {}, {}
    for t in ts:
        seen = set()
        for seg in re.findall(r"[一-鿿]{2,}", t):
            for L in (2, 3, 4):
                for i in range(len(seg) - L + 1):
                    w = seg[i:i + L]
                    lft.setdefault(w, set()).add(seg[i - 1] if i else "^")
                    rgt.setdefault(w, set()).add(seg[i + L] if i + L < len(seg) else "$")
                    if w not in seen:
                        seen.add(w)
                        cnt[w] += 1

    def free(side, edge):
        return len(side) >= 2 or side == {edge}
    ok = [(w, c) for w, c in cnt.items() if c >= 2 and w not in stop and w[0] not in EDGE and w[-1] not in EDGE
          and free(lft[w], "^") and free(rgt[w], "$")]
    good = []
    for w, c in sorted(ok, key=lambda x: (-x[1], -len(x[0]))):
        if any((w in g or g in w) and gc <= c * 1.25 for g, gc in good):
            continue
        good.append((w, c))
        if len(good) >= k:
            break
    return good


# ---------- 交叉 ----------
def groups_of(q, rows):
    """分组题每份答卷属于哪一组（多选分组不支持）"""
    out = []
    for r in rows:
        a = answers(q, r)
        out.append(a[0] if a else None)
    return out


def crosstab(qr, qc, rows):
    """行：qr 的选项；列：qc 的组。返回 (行选项, 列组, 表 {行:{列:人数}}, 列人数, 是多选)"""
    g = groups_of(qc, rows)
    cols = [o for o in qc.options if o in set(g)] + sorted({x for x in g if x and x not in qc.options})
    tab, ncol = {}, Counter()
    for r, grp in zip(rows, g):
        if grp is None:
            continue
        a = answers(qr, r)
        if not a:
            continue
        ncol[grp] += 1
        for o in (set(a) if qr.kind == "multi" else a[:1]):
            tab.setdefault(o, Counter())[grp] += 1
    order = [o for o in qr.options if o in tab] + [o for o in tab if o not in qr.options]
    return order, [c for c in cols if ncol[c]], tab, ncol


def chisq(order, cols, tab):
    """单选 × 单选的卡方检验。返回 (χ², df, p, Cramér V, 期望频数<5 的格子比例)"""
    from scipy.stats import chi2
    R = [[tab[o][c] for c in cols] for o in order]
    rs = [sum(r) for r in R]
    keep = [i for i, s in enumerate(rs) if s]
    R = [R[i] for i in keep]
    cs = [sum(R[i][j] for i in range(len(R))) for j in range(len(cols))]
    n = sum(cs)
    if len(R) < 2 or sum(c > 0 for c in cs) < 2 or not n:
        return None
    x2, small, cells = 0.0, 0, 0
    for i, r in enumerate(R):
        for j, o in enumerate(r):
            if not cs[j]:
                continue
            e = sum(r) * cs[j] / n
            cells += 1
            small += e < 5
            x2 += (o - e) ** 2 / e
    df = (len(R) - 1) * (sum(c > 0 for c in cs) - 1)
    p = float(chi2.sf(x2, df))
    v = math.sqrt(x2 / (n * max(1, min(len(R), sum(c > 0 for c in cs)) - 1)))
    return x2, df, p, v, small / cells if cells else 0


def anova_scale(xs_by_group):
    """打分题、数值题按组比均值：单因素方差分析 F、p"""
    from scipy.stats import f_oneway
    gs = [x for x in xs_by_group if len(x) >= 2]
    if len(gs) < 2:
        return None
    try:
        r = f_oneway(*gs)
    except Exception:  # noqa: BLE001
        return None
    if r.pvalue != r.pvalue:
        return None
    return float(r.statistic), float(r.pvalue)


def by_group_scores(q, qc, rows, col=None):
    """打分题 / 矩阵小题 / 数值题，按 qc 分组，返回 {组: [分]}"""
    g = groups_of(qc, rows)
    out = {}
    for r, grp in zip(rows, g):
        if grp is None:
            continue
        if q.kind == "scale":
            a = answers(q, r)
            x = q.scores.get(a[0]) if a else None
        elif q.kind == "matrix":
            v = r[col]
            x = None if is_missing(v) else q.score(v)
        else:
            x = to_num(r[q.cols[0]])
        if x is not None:
            out.setdefault(grp, []).append(x)
    order = [o for o in qc.options if o in out] + [o for o in out if o not in qc.options]
    return {o: out[o] for o in order}


def nps(q, xs):
    """0-10 分的推荐意愿：9、10 分减 0～6 分的比例"""
    if q.top != 10 or not xs or "推荐" not in q.title:
        return None
    return pct(sum(x >= 9 for x in xs), len(xs)) - pct(sum(x <= 6 for x in xs), len(xs))


def pv(p):
    return "p < 0.001" if p < .001 else f"p = {p:.3f}"
