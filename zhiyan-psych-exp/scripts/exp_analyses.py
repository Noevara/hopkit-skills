"""各项分析：数据预处理说明、描述统计、重复测量 / 混合方差分析（含简单效应、事后比较、作图）、t 检验、敏感性分析、假设汇总。"""
from __future__ import annotations

import itertools
import math
import re

import numpy as np
from scipy import stats

import plot
import stats_rm as S
from report import Report
from trials import Data, UserError, cell_name

ETA = "«η»²«_{p}»"
ETAG = "«η»²_{G}"
CN = "一二三四五六七八九十"


def _cn(i: int) -> str:
    if i <= 10:
        return CN[i - 1]
    return ("十" if i < 20 else CN[i // 10 - 1] + "十") + (CN[i % 10 - 1] if i % 10 else "")


def plain(s: str) -> str:
    s = re.sub(r"_\{([^}]*)\}", r"\1", str(s))
    s = re.sub(r"\^([a-z]+)", r"\1", s)
    return s.replace("«", "").replace("»", "")


class Ctx:
    def __init__(self, d: Data, rep: Report, spec: dict, out, stamp: str):
        self.d, self.rep, self.f, self.spec = d, rep, rep.f, spec
        self.out, self.stamp = out, stamp
        self.md: list[str] = []
        self.checks: list[list[str]] = []
        self.hyps: list[list[str]] = []
        self.done: list[str] = []
        self.sens: list[list] = []
        self.methods: list[str] = []
        self.figs: list = []
        self.sec = 0
        self.tf = None

    def section(self, title):
        self.sec += 1
        self.rep.heading(f"{_cn(self.sec)}、{title}")
        self.md += ["", f"## {self.sec}. {plain(title)}", ""]

    def dec(self, dv) -> int:
        return 3 if dv == "acc" or self.tf == "log" else 2

    def ylab(self, dv) -> str:
        u = self.d.dv_unit.get(dv, "")
        return self.d.dv_label[dv] + (f"（{u}）" if u else "")


# ======================================================================
# 取数据
# ======================================================================

def frame(ctx: Ctx, dv: str, wn: list[str], bn: list[str], fix: dict | None = None, transform=None):
    """按分析需要整理成被试 × 单元格矩阵。fix：固定某些因素的水平（简单效应、at）。
    没用到的被试内因素取平均；没用到的被试间因素忽略。"""
    d = ctx.d
    fix = fix or {}
    ids = d.ids
    sub = d.subjects.set_index("被试").loc[ids]
    mask = np.ones(len(ids), bool)
    for b in d.between:
        if b.name in fix:
            mask &= (sub[b.name] == fix[b.name]).to_numpy()
    W = d.wide[dv].loc[ids].to_numpy(float)
    if transform == "log":
        if (W <= 0).any():
            raise UserError("对数变换要求所有数值大于 0")
        W = np.log(W)
    W = W[mask]
    n = int(mask.sum())
    A = W.reshape([n] + [f.k for f in d.within])
    idx = [slice(None)] + [f.labels.index(fix[f.name]) if f.name in fix else slice(None) for f in d.within]
    A = A[tuple(idx)]
    rest = [f for f in d.within if f.name not in fix]
    axes = tuple(i + 1 for i, f in enumerate(rest) if f.name not in wn)
    if axes:
        A = A.mean(axis=axes)
    used = [f for f in rest if f.name in wn]
    Y = A.reshape(n, -1)
    bused = [b for b in d.between if b.name in bn and b.name not in fix]
    groups = {b.name: list(sub[b.name].to_numpy()[mask]) for b in bused}
    glev = {}
    for b in bused:
        have = set(groups[b.name])
        lv = [x for x in b.labels if x in have]
        if len(lv) < 2:
            raise UserError(f"「{b.name}」在这部分数据里只有一个水平（{'、'.join(lv) or '无'}），做不了比较")
        glev[b.name] = lv
    return Y, used, bused, groups, glev, list(np.array(ids)[mask])


def combo_labels(groups: dict, bused) -> list[str]:
    if not bused:
        return []
    n = len(groups[bused[0].name])
    return [" / ".join(groups[b.name][i] for b in bused) for i in range(n)]


def _norm_effect(s: str) -> frozenset:
    return frozenset(x.strip() for x in re.split(r"[×*xX✕]", str(s)) if x.strip())


def _check_names(ctx, names, kind, where):
    pool = [f.name for f in (ctx.d.within if kind == "within" else ctx.d.between)]
    for n in names:
        if n not in pool:
            raise UserError(f"{where}的 {kind}「{n}」不是已定义的{'被试内' if kind == 'within' else '被试间'}因素。可用：{'、'.join(pool) or '（无）'}")


def _fix(ctx, a, where) -> dict:
    at = a.get("at") or {}
    if not isinstance(at, dict):
        raise UserError(f"{where}的 at 要写成 {{\"因素\": \"水平\"}}")
    allf = {f.name: f for f in ctx.d.within + ctx.d.between}
    for k, v in at.items():
        if k not in allf:
            raise UserError(f"{where}的 at 里「{k}」不是因素名")
        if v not in allf[k].labels:
            raise UserError(f"{where}的 at 里「{k}」没有水平「{v}」，可用：{'、'.join(allf[k].labels)}")
    return at


def _dv(ctx, a, where) -> str:
    dvs = ctx.d.settings.get("dvs") or list(ctx.d.wide)
    dv = a.get("dv") or dvs[0]
    if dv not in ctx.d.wide:
        raise UserError(f"{where}的 dv「{dv}」不存在，可用：{'、'.join(ctx.d.wide)}")
    return dv


# ======================================================================
# 数据预处理与描述统计
# ======================================================================

def cleaning(ctx: Ctx):
    d, f, rep = ctx.d, ctx.f, ctx.rep
    ctx.section("数据预处理")
    subs = d.subjects
    n_all, n_ok = len(subs), len(d.ids)
    ex = subs[subs["剔除原因"] != ""]
    gtxt = ""
    if d.between:
        parts = []
        ok = subs[subs["剔除原因"] == ""]
        for combo in itertools.product(*[b.labels for b in d.between]):
            n_c = int(np.all([ok[b.name] == v for b, v in zip(d.between, combo)], axis=0).sum())
            parts.append(f"{' / '.join(combo)} {n_c} 名")
        gtxt = "，其中" + "、".join(parts)
    if d.fmt == "trial":
        st = d.settings
        txt = f"原始数据共 {st['n_rows']} 行，来自 {n_all} 名被试。"
        if d.log:
            txt += "；".join(d.log) + "。"
        txt += f"进入分析的正式试次共 {st['n_trials']} 个。"
        rep.para(txt)
        if st.get("rt_col"):
            steps = d.trial_steps
            if steps:
                rows = [[s["rule"], str(s["n"]), f.num(s["pct"], 2)] for s in steps]
                tot = sum(s["n"] for s in steps)
                rows.append(["合计", str(tot), f.num(tot / st["n_trials_kept"] * 100, 2)])
                skipped = st["n_trials"] - st["n_trials_kept"]
                rep.table("反应时分析前剔除的试次", ["剔除原因", "试次数", "占比（%）"], rows,
                          note="各条规则按表中顺序依次执行，前面已剔除的试次不重复计算。"
                               + (f"因正确率等原因先行剔除的被试（共 {skipped} 个试次）不计入，占比的分母为其余被试的 {st['n_trials_kept']} 个试次。"
                                  if skipped else "")
                               + "正确率按全部正式试次计算，不受这些规则影响。")
                desc = "，".join(f"{s['rule']}的试次 {s['n']} 个（{f.num(s['pct'], 2)}%）" for s in steps)
                rep.para(f"计算反应时前，依次剔除{desc}，共剔除 {f.num(tot / st['n_trials_kept'] * 100, 2)}% 的试次。"
                         f"每名被试每种条件的反应时取有效试次的{'平均数' if st['stat'] == 'mean' else '中位数'}。")
            ctx.md += ["### 试次剔除", "", f"- 正式试次 {st['n_trials']} 个，其中先行剔除的被试 {st['n_trials'] - st['n_trials_kept']} 个，占比分母 {st['n_trials_kept']} 个"] + [f"- {s['rule']}：{s['n']} 个（{s['pct']:.3f}%）" for s in steps]
        ctx.methods.append(_method_trials(ctx))
    else:
        rep.para(f"数据为每名被试一行的条件均值，共 {n_all} 名被试。")
    if len(ex):
        rows = [[str(r["被试"]), r["剔除原因"]] for _, r in ex.iterrows()]
        rep.table("剔除的被试", ["被试", "剔除原因"], rows)
    rep.para(f"共剔除 {len(ex)} 名被试，最终纳入分析 {n_ok} 名{gtxt}。")
    ctx.md += ["### 被试", "", f"- 原始被试 {n_all} 名，剔除 {len(ex)} 名，纳入 {n_ok} 名{gtxt}"]
    ctx.md += [f"- 剔除 {r['被试']}：{r['剔除原因']}" for _, r in ex.iterrows()]
    if n_ok < 2:
        raise UserError(f"剔除后只剩 {n_ok} 名被试，无法分析。请检查 cleaning 里的 min_accuracy、max_trial_loss")
    ctx.done.append("数据预处理")


def _method_trials(ctx) -> str:
    d, f = ctx.d, ctx.f
    st = d.settings
    if not st.get("rt_col"):
        return ""
    parts = []
    for s in d.trial_steps:
        parts.append(f"{s['rule']}的试次（{f.num(s['pct'], 2)}%）")
    tot = sum(s["pct"] for s in d.trial_steps)
    txt = "反应时分析前，依次剔除" + "、".join(parts) + f"，共剔除 {f.num(tot, 2)}% 的试次" if parts else "反应时未剔除试次"
    txt += f"，每名被试每种条件的反应时取有效试次的{'平均数' if st['stat'] == 'mean' else '中位数'}。"
    rules = [s["rule"] for s in d.subject_steps if s["n"]]
    ex = d.subjects[d.subjects["剔除原因"] != ""]
    if len(ex):
        txt += f"共有 {len(ex)} 名被试被剔除（{'；'.join(rules)}），最终纳入 {len(d.ids)} 名。"
    return txt


def describe(ctx: Ctx):
    d, f, rep = ctx.d, ctx.f, ctx.rep
    ctx.section("描述统计")
    dvs = d.settings.get("dvs") or list(d.wide)
    for dv in dvs:
        Y, used, bused, groups, glev, ids = frame(ctx, dv, [w.name for w in d.within], [b.name for b in d.between])
        dec = ctx.dec(dv)
        cells = list(itertools.product(*[w.labels for w in used])) if used else [()]
        lab = combo_labels(groups, bused)
        combos = [" / ".join(c) for c in itertools.product(*[glev[b.name] for b in bused])] if bused else ["全体"]
        header, header2, rows = ["条件"], [None], []
        for c in combos:
            n_c = sum(1 for x in lab if x == c) if bused else len(ids)
            header += [f"{c}（«n» = {n_c}）" if bused else f"全体（«n» = {n_c}）", None, None]
            header2 += ["«M»", "«SD»", "95% CI"]
        header2[0] = ""
        ctx.md += [f"### {d.dv_label[dv]}", ""]
        for j, cell in enumerate(cells):
            row = [cell_name(cell)]
            for c in combos:
                sel = np.array([x == c for x in lab]) if bused else np.ones(len(ids), bool)
                v = Y[sel, j]
                m, sd = float(v.mean()), float(v.std(ddof=1)) if len(v) > 1 else float("nan")
                h = float(S.morey_half(Y[sel])[j]) if len(cells) > 1 and sel.sum() > 1 else float(S.cell_ci(Y[sel][:, [j]])[0])
                row += [f.num(m, dec), f.num(sd, dec), f.ci(m - h, m + h, dec)]
                ctx.md.append(f"- {cell_name(cell)}｜{c}：M = {m:.4f}，SD = {sd:.4f}，n = {len(v)}，95% CI [{m - h:.4f}, {m + h:.4f}]")
            rows.append(row)
        note = ("95% CI 为置信区间；有被试内条件时按 Cousineau-Morey 法计算（先去掉被试间的整体差异），"
                "反映条件之间比较的精度。") if len(cells) > 1 else "95% CI 为均值的置信区间。"
        rep.table(f"{ctx.ylab(dv)}的描述统计", header, rows, header2=header2, note=note,
                  size=9 if len(combos) > 2 else 10.5)
        ctx.md.append("")
    ctx.done.append("描述统计")


# ======================================================================
# 方差分析
# ======================================================================

def _design_name(used, bused) -> str:
    parts = [f"{f.k}（{f.name}：{'、'.join(f.labels)}）" for f in used + bused]
    kind = "混合设计" if used and bused else ("重复测量" if used else "被试间")
    return " × ".join(parts) + f" {kind}方差分析" if len(parts) > 1 else parts[0] + f" {'重复测量' if used else '单因素被试间'}方差分析"


def _df(x) -> str:
    return str(int(round(x))) if abs(x - round(x)) < 1e-9 else f"{x:.2f}"


def _stat(f, F, df1, df2, p, np2) -> str:
    return f"«F»({_df(df1)}, {_df(df2)}) = {f.num(F)}，{f.p(p)}，{ETA} = {f.bnum(np2)}"


def _marg(Y, used, bused, groups, factor) -> dict:
    """某个因素各水平的边际均值（各组不加权平均，同 SPSS 估计边际均值）和被试层面的标准差。"""
    lab = combo_labels(groups, bused)
    out = {}
    names = [u.name for u in used]
    if factor.name in names:
        shape = [Y.shape[0]] + [u.k for u in used]
        A = Y.reshape(shape)
        ax = names.index(factor.name) + 1
        other = tuple(i for i in range(1, len(shape)) if i != ax)
        M = A.mean(axis=other) if other else A   # 被试 × 水平
        for j, lv in enumerate(factor.labels):
            v = M[:, j]
            if lab:
                gm = [v[np.array([x == c for x in lab])].mean() for c in dict.fromkeys(lab)]
                m = float(np.mean(gm))
            else:
                m = float(v.mean())
            out[lv] = (m, float(v.std(ddof=1)), len(v))
    else:
        mean_s = Y.mean(axis=1)
        g = np.array(groups[factor.name], dtype=object)
        for lv in factor.labels:
            sel = g == lv
            if sel.any():
                out[lv] = (float(mean_s[sel].mean()), float(mean_s[sel].std(ddof=1)) if sel.sum() > 1 else float("nan"), int(sel.sum()))
    return out


def _within_matrix(Y, used, name):
    names = [u.name for u in used]
    shape = [Y.shape[0]] + [u.k for u in used]
    A = Y.reshape(shape)
    ax = names.index(name) + 1
    other = tuple(i for i in range(1, len(shape)) if i != ax)
    return A.mean(axis=other) if other else A


def _pairwise(Y, used, bused, groups, factor, how):
    if factor.name in [u.name for u in used]:
        M = _within_matrix(Y, used, factor.name)
        lab = combo_labels(groups, bused)
        return S.pairwise_within(M, factor.labels, lab if lab else None, how)
    mean_s = Y.mean(axis=1)
    lv = [x for x in factor.labels if x in set(groups[factor.name])]
    return S.pairwise_between(mean_s, groups[factor.name], lv, how)


def _sub(ctx, dv, target, fix, transform, mode):
    """固定其他因素水平后，target 因素的效应（简单效应）。"""
    is_w = target.name in [w.name for w in ctx.d.within]
    Y, used, bused, groups, glev, ids = frame(ctx, dv, [target.name] if is_w else [], [] if is_w else [target.name], fix, transform)
    r = S.rm_anova(Y, [(u.name, u.k) for u in used], groups, glev)
    e = r["effects"][0]
    c = S.corrected(e, mode)
    return Y, used, bused, groups, e, c


def anova(ctx: Ctx, a: dict, idx: int):
    d, f, rep = ctx.d, ctx.f, ctx.rep
    where = f"analyses 第 {idx} 项（anova）"
    dv = _dv(ctx, a, where)
    wn = a.get("within", [w.name for w in d.within])
    bn = a.get("between", [b.name for b in d.between])
    wn = [wn] if isinstance(wn, str) else wn
    bn = [bn] if isinstance(bn, str) else bn
    _check_names(ctx, wn, "within", where)
    _check_names(ctx, bn, "between", where)
    fix = _fix(ctx, a, where)
    if set(fix) & set(wn + bn):
        raise UserError(f"{where}：at 里固定的因素不能同时出现在 within / between 里")
    if not wn and not bn:
        raise UserError(f"{where}：within 和 between 至少要有一个因素")
    mode = a.get("sphericity", "auto")
    if mode not in ("auto", "gg", "hf", "none"):
        raise UserError(f"{where}：sphericity 只能是 auto、gg、hf、none")
    how = a.get("posthoc", "bonferroni")
    if how not in ("bonferroni", "holm"):
        raise UserError(f"{where}：posthoc 只能是 bonferroni 或 holm")
    tf = a.get("transform")
    if tf not in (None, "log"):
        raise UserError(f"{where}：transform 只能是 log")
    ctx.tf = tf
    Y, used, bused, groups, glev, ids = frame(ctx, dv, wn, bn, fix, tf)
    order = [u.name for u in used] + [b.name for b in bused]
    lab = combo_labels(groups, bused)
    if bused:
        for c in itertools.product(*[glev[b.name] for b in bused]):
            k = sum(1 for x in lab if x == " / ".join(c))
            if k < 2:
                raise UserError(f"{where}：被试间组合「{' / '.join(c)}」只有 {k} 名被试，做不了方差分析")
    try:
        res = S.rm_anova(Y, [(u.name, u.k) for u in used], groups, glev, order)
    except ValueError as e:
        raise UserError(f"{where}：{e}") from e
    n = res["n"]
    title = d.dv_label[dv] + ("（对数变换后）" if tf == "log" else "")
    at_txt = "（" + "，".join(f"{k}为{v}" for k, v in fix.items()) + "）" if fix else ""
    ctx.section(f"{title}{at_txt}的方差分析")
    design = _design_name(used, bused)
    rep.para(f"以{title}为因变量，进行 {design}{at_txt}，纳入被试 {n} 名。")
    ctx.md += [f"- 设计：{design}{at_txt}；N = {n}；误差自由度 {res['df_err']}；球形处理：{mode}；事后比较：{how}", ""]

    # ---- 球形检验 ----
    corr = {}
    any_eps = False
    for e in res["effects"]:
        c = S.corrected(e, mode)
        corr[e["effect"]] = c
        any_eps |= bool(c["how"])
    for S_, sp in res["sphericity"].items():
        nm = " × ".join(S_)
        sig = sp["p"] < 0.05
        handle = ("采用 Greenhouse-Geisser 校正" if sig else "满足球形假设，不校正") if mode == "auto" else \
            {"gg": "按设定一律采用 Greenhouse-Geisser 校正", "hf": "按设定一律采用 Huynh-Feldt 校正", "none": "按设定不校正"}[mode]
        ctx.checks.append([f"{title}{at_txt}方差分析", f"球形检验（{nm}）",
                           f"Mauchly «W» = {f.bnum(sp['W'], 3)}，χ²({sp['df']}) = {f.num(sp['chi2'])}，{f.p(sp['p'])}；"
                           f"ε_{{GG}} = {f.bnum(sp['gg'], 3)}，ε_{{HF}} = {f.bnum(sp['hf'], 3)}", handle])
        ctx.md.append(f"- 球形检验 {nm}：W = {sp['W']:.5f}，χ²({sp['df']}) = {sp['chi2']:.4f}，p = {sp['p']:.5g}，"
                      f"ε_GG = {sp['gg']:.5f}，ε_HF = {sp['hf']:.5f}，ε_下限 = {sp['lb']:.4f}")
    _assumptions(ctx, title + at_txt, Y, used, bused, groups, glev, dv)

    # ---- 方差分析表 ----
    rows, paras = [], []
    for e in res["effects"]:
        c = corr[e["effect"]]
        lo, hi = S.ci_np2(e["F"], c["df1"], c["df2"])
        e.update(p_use=c["p"], df1_use=c["df1"], df2_use=c["df2"], ci=(lo, hi), how=c["how"], eps=c["eps"])
        row = [e["effect"], f.num(e["F"]), f"{_df(c['df1'])}, {_df(c['df2'])}", f.pcell(c["p"]) + f.stars(c["p"]),
               f.bnum(e["np2"]), f.ci(*(f.bnum(x) for x in (lo, hi))).replace("[−", "[−") if False else
               "[" + f.bnum(lo) + ", " + f.bnum(hi) + "]", f.bnum(e["ges"], 3)]
        if any_eps:
            row.append(f.bnum(c["eps"], 3) if c["how"] else "—")
        rows.append(row)
        ctx.md.append(f"- {e['effect']}：SS = {e['ss']:.4f}，MS = {e['ms']:.4f}，误差 SS = {e['sse']:.4f}，MSE = {e['mse']:.4f}，"
                      f"F({e['df1']}, {e['df2']}) = {e['F']:.4f}，p = {e['p']:.5g}"
                      + (f"；{c['how']} 校正 ε = {c['eps']:.4f}，df = {c['df1']:.3f}, {c['df2']:.3f}，p = {c['p']:.5g}" if c["how"] else "")
                      + f"；η²p = {e['np2']:.4f}，90% CI [{lo:.4f}, {hi:.4f}]；η²G = {e['ges']:.4f}")
    header = ["效应", "«F»", "«df»", "«p»", ETA, f"{ETA} 90% CI", ETAG] + (["«ε»"] if any_eps else [])
    note = []
    if any_eps:
        hows = sorted({c["how"] for c in corr.values() if c["how"]})
        note.append(f"«ε» 不为「—」的效应，自由度和 «p» 按 {'、'.join(hows)} 法校正")
    note.append(f"{ETA} 为偏 η²，置信区间按惯例取 90%；{ETAG} 为广义 η²，可与其他设计的研究比较")
    note.append(f.star_note())
    rep.table(f"{title}的方差分析结果{at_txt}", header, rows, note="；".join(note[:-1]) + "。" + note[-1])

    # ---- 逐个效应写结果 ----
    allf = {x.name: x for x in used + bused}
    for e in res["effects"]:
        sig = e["p_use"] < 0.05
        st = _stat(f, e["F"], e["df1_use"], e["df2_use"], e["p_use"], e["np2"])
        fs = [allf[x] for x in e["factors"]]
        if len(fs) == 1:
            fac = fs[0]
            mm = _marg(Y, used, bused, groups, fac)
            mtxt = "，".join(f"{lv}（«M» = {f.num(m, ctx.dec(dv))}，«SD» = {f.num(sd, ctx.dec(dv))}）" for lv, (m, sd, _) in mm.items())
            txt = f"{fac.name}的主效应{'显著' if sig else '不显著'}，{st}。"
            if sig and fac.k == 2:
                (l1, (m1, _, _)), (l2, (m2, _, _)) = list(mm.items())
                hi_, lo_ = (l1, l2) if m1 > m2 else (l2, l1)
                txt += f"{hi_}条件下的{title}高于{lo_}条件：{mtxt}。"
            elif sig:
                pw = _pairwise(Y, used, bused, groups, fac, how)
                e["pairwise"] = pw
                txt += f"各水平：{mtxt}。" + _pair_text(f, pw, how, title) + f"（见表 {rep.n_table + 1}）。"
            else:
                txt += f"各水平：{mtxt}。"
            rep.para(txt)
            if sig and fac.k > 2:
                _pair_table(ctx, e["pairwise"], fac, title, how, dv)
        else:
            txt = f"{'与'.join(x.name for x in fs)}的交互作用{'显著' if sig else '不显著'}，{st}。"
            rep.para(txt + ("进一步做简单效应分析。" if sig else ""))
            if sig:
                _simple(ctx, dv, title, e, fs, fix, tf, mode, how, Y, used, bused, groups)

    # ---- 敏感性 ----
    for e in res["effects"]:
        q = 1
        for x in e["within"]:
            q *= allf[x].k - 1
        mn = S.sensitivity_np2(e["df1_use"], e["df2_use"], q, n)
        ctx.sens.append([f"{title}{at_txt}", e["effect"], f"{_df(e['df1_use'])}, {_df(e['df2_use'])}", f.bnum(e["np2"]), f.bnum(mn)])
        ctx.md.append(f"- 敏感性 {e['effect']}：N = {n} 时以 80% 检验力能检测到的最小 η²p = {mn:.4f}")

    # ---- 作图 ----
    if a.get("plot", "bar") and len(order) <= 3:
        _figure(ctx, a, dv, title + at_txt, Y, used, bused, groups, glev)

    # ---- 假设 ----
    _anova_hyp(ctx, a, res, allf, Y, used, bused, groups, how, where, title)
    ctx.methods.append(f"对{title}进行 {design}{at_txt}"
                       + ("，不满足球形假设时采用 Greenhouse-Geisser 法校正自由度" if mode == "auto" and used and any(u.k > 2 for u in used) else
                          "，自由度按 Greenhouse-Geisser 法校正" if mode == "gg" else "，自由度按 Huynh-Feldt 法校正" if mode == "hf" else "")
                       + f"；事后比较和简单效应的两两比较采用 {'Bonferroni' if how == 'bonferroni' else 'Holm'} 法校正。")
    ctx.done.append(f"{title}{at_txt}方差分析")


def _pair_text(f, pw, how, title) -> str:
    sig = [p for p in pw if p["p_adj"] < 0.05]
    name = "Bonferroni" if how == "bonferroni" else "Holm"
    if not sig:
        return f"事后比较（{name} 校正）未发现两两之间的显著差异"
    parts = []
    for p in sig:
        hi_, lo_ = (p["a"], p["b"]) if p["diff"] > 0 else (p["b"], p["a"])
        parts.append(f"{hi_}高于{lo_}（{f.p(p['p_adj'])}）")
    rest = len(pw) - len(sig)
    return f"事后比较（{name} 校正）显示，" + "，".join(parts) + (f"，其余 {rest} 对差异不显著" if rest else "")


def _pair_table(ctx, pw, fac, title, how, dv, cond=""):
    f = ctx.f
    rows = []
    es = "«d_{z}»" if "dz" in pw[0] else "«d»"
    for p in pw:
        rows.append([f"{p['a']} − {p['b']}", f.num(p["diff"], ctx.dec(dv)), f.num(p["se"], ctx.dec(dv) + 1 if ctx.dec(dv) == 3 else 2),
                     f.num(p["t"]), _df(p["df"]), f.pcell(p["p_adj"]) + f.stars(p["p_adj"]), f.num(p.get("dz", p.get("d")))])
        ctx.md.append(f"  - {cond}{fac.name} {p['a']} − {p['b']}：差 = {p['diff']:.4f}，SE = {p['se']:.4f}，t({p['df']}) = {p['t']:.4f}，"
                      f"p = {p['p']:.5g}，校正后 p = {p['p_adj']:.5g}，效应量 = {p.get('dz', p.get('d')):.4f}")
    name = "Bonferroni" if how == "bonferroni" else "Holm"
    note = f"«p» 为 {name} 校正后的值。"
    if "dz" in pw[0]:
        note += "被试内比较的效应量 «d_{z}» = 差值均值 / 差值标准差；有被试间分组时均值取各组不加权平均、标准差用合并的组内标准差。"
    else:
        note += "被试间比较的效应量 «d» = 均值差 / 合并组内标准差。"
    ctx.rep.table(f"{cond}{fac.name}各水平的两两比较（{title}）",
                  ["比较", "均值差", "«SE»", "«t»", "«df»", "«p»", es.replace("d_{z}", "d_{z}")], rows, note=note)


def _simple(ctx, dv, title, e, fs, fix, tf, mode, how, Y, used, bused, groups):
    f, rep = ctx.f, ctx.rep
    dec = ctx.dec(dv)
    if len(fs) == 2:
        rows, texts, pw_all = [], [], []
        for target, mod in ((fs[0], fs[1]), (fs[1], fs[0])):
            for lv in mod.labels:
                fx = dict(fix, **{mod.name: lv})
                try:
                    Ys, us, bs, gs, se, c = _sub(ctx, dv, target, fx, tf, mode)
                except UserError:
                    continue
                lo, hi = S.ci_np2(se["F"], c["df1"], c["df2"])
                rows.append([f"{target.name}（{mod.name}为{lv}）", f.num(se["F"]), f"{_df(c['df1'])}, {_df(c['df2'])}",
                             f.pcell(c["p"]) + f.stars(c["p"]), f.bnum(se["np2"]), "[" + f.bnum(lo) + ", " + f.bnum(hi) + "]"])
                ctx.md.append(f"  - 简单效应 {target.name}｜{mod.name}={lv}：F({c['df1']:.3f}, {c['df2']:.3f}) = {se['F']:.4f}，"
                              f"p = {c['p']:.5g}，η²p = {se['np2']:.4f}" + (f"（{c['how']} 校正）" if c["how"] else ""))
                mm = _marg(Ys, us, bs, gs, target)
                if c["p"] < 0.05:
                    if target.k == 2:
                        (l1, (m1, _, _)), (l2, (m2, _, _)) = list(mm.items())
                        hi_, lo_ = (l1, l2) if m1 > m2 else (l2, l1)
                        texts.append(f"{mod.name}为{lv}时，{target.name}的简单效应显著（{_stat(f, se['F'], c['df1'], c['df2'], c['p'], se['np2'])}），"
                                     f"{hi_}（«M» = {f.num(mm[hi_][0], dec)}）高于{lo_}（«M» = {f.num(mm[lo_][0], dec)}）")
                    else:
                        pw = _pairwise(Ys, us, bs, gs, target, how)
                        pw_all.append((target, mod, lv, pw))
                        texts.append(f"{mod.name}为{lv}时，{target.name}的简单效应显著（{_stat(f, se['F'], c['df1'], c['df2'], c['p'], se['np2'])}），"
                                     + _pair_text(f, pw, how, title))
                else:
                    texts.append(f"{mod.name}为{lv}时，{target.name}的简单效应不显著（{_stat(f, se['F'], c['df1'], c['df2'], c['p'], se['np2'])}）")
        if rows:
            rep.table(f"{e['effect']}交互作用的简单效应分析（{title}）", ["简单效应", "«F»", "«df»", "«p»", ETA, f"{ETA} 90% CI"], rows,
                      note="每个简单效应在另一个因素的某一水平上单独检验，被试内因素的误差项只用该水平的数据；"
                           + ("被试内效应的球形处理与主分析相同。" if any(u.k > 2 for u in used) else "") + f.star_note())
            rep.para("；".join(texts) + "。")
            for target, mod, lv, pw in pw_all:
                _pair_table(ctx, pw, target, title, how, dv, cond=f"{mod.name}为{lv}时，")
    else:
        # 三阶交互：在最后一个因素的各水平上检验前两个因素的简单交互作用
        mod, pair = fs[-1], fs[:-1]
        rows, texts = [], []
        for lv in mod.labels:
            fx = dict(fix, **{mod.name: lv})
            wn = [x.name for x in pair if x.name in [w.name for w in ctx.d.within]]
            bn = [x.name for x in pair if x.name not in wn]
            try:
                Ys, us, bs, gs, gl, _ = frame(ctx, dv, wn, bn, fx, tf)
            except UserError:
                continue
            r = S.rm_anova(Ys, [(u.name, u.k) for u in us], gs, gl, [p.name for p in pair])
            ie = next(x for x in r["effects"] if len(x["factors"]) == 2)
            c = S.corrected(ie, mode)
            lo, hi = S.ci_np2(ie["F"], c["df1"], c["df2"])
            rows.append([f"{ie['effect']}（{mod.name}为{lv}）", f.num(ie["F"]), f"{_df(c['df1'])}, {_df(c['df2'])}",
                         f.pcell(c["p"]) + f.stars(c["p"]), f.bnum(ie["np2"]), "[" + f.bnum(lo) + ", " + f.bnum(hi) + "]"])
            texts.append(f"{mod.name}为{lv}时，{ie['effect']}的简单交互作用{'显著' if c['p'] < 0.05 else '不显著'}"
                         f"（{_stat(f, ie['F'], c['df1'], c['df2'], c['p'], ie['np2'])}）")
            ctx.md.append(f"  - 简单交互 {ie['effect']}｜{mod.name}={lv}：F = {ie['F']:.4f}，p = {c['p']:.5g}，η²p = {ie['np2']:.4f}")
        if rows:
            rep.table(f"{e['effect']}三阶交互作用的简单交互作用分析（{title}）", ["简单交互作用", "«F»", "«df»", "«p»", ETA, f"{ETA} 90% CI"], rows,
                      note="在第三个因素的每个水平上分别做两因素方差分析。" + f.star_note())
            rep.para("；".join(texts) + "。简单交互作用显著的水平，可以在分析方案里用 at 固定该水平，再做两因素方差分析得到简单简单效应。")


def _assumptions(ctx, title, Y, used, bused, groups, glev, dv="rt"):
    f = ctx.f
    lab = combo_labels(groups, bused)
    combos = list(dict.fromkeys(lab)) if lab else ["全体"]
    bad, tot = [], 0
    for c in combos:
        sel = np.array([x == c for x in lab]) if lab else np.ones(Y.shape[0], bool)
        if sel.sum() < 3:
            continue
        for j in range(Y.shape[1]):
            v = Y[sel, j]
            if v.std() == 0:
                continue
            tot += 1
            if stats.shapiro(v).pvalue < 0.05:
                bad.append(j)
    if tot:
        ctx.checks.append([f"{title}方差分析", "正态性（各单元格 Shapiro-Wilk）", f"{tot} 个单元格中 {len(bad)} 个 «p» < {'.' if f.apa else '0.'}05",
                           ("方差分析对中等程度的偏离比较稳健；正确率接近 100% 时分布偏斜很常见，可在讨论中说明天花板效应" if dv == "acc" else
                            "方差分析对中等程度的偏离比较稳健；反应时明显正偏时，可在 anova 里加 \"transform\": \"log\" 做对数变换后复核") if bad else "无明显偏离"])
    if bused:
        sig = 0
        for j in range(Y.shape[1]):
            parts = [Y[np.array([x == c for x in lab]), j] for c in combos]
            if all(len(p) > 1 for p in parts) and any(p.std() > 0 for p in parts):
                if stats.levene(*parts, center="mean").pvalue < 0.05:
                    sig += 1
        ctx.checks.append([f"{title}方差分析", "方差齐性（各单元格 Levene 检验）", f"{Y.shape[1]} 个单元格中 {sig} 个 «p» < {'.' if f.apa else '0.'}05",
                           "各组人数相等或接近时影响较小；人数相差大且方差不齐时，被试间效应的结果要谨慎解释" if sig else "方差齐"])


def _figure(ctx, a, dv, title, Y, used, bused, groups, glev):
    d = ctx.d
    roles = used + bused
    xf = roles[0]
    sf = roles[1] if len(roles) > 1 else None
    pf = roles[2] if len(roles) > 2 else None
    lab = combo_labels(groups, bused)
    bnames = [b.name for b in bused]
    combos = list(itertools.product(*[glev[b] for b in bnames])) if bused else [()]
    stats_by = {}
    for c in combos:
        sel = np.array([x == " / ".join(c) for x in lab]) if bused else np.ones(Y.shape[0], bool)
        Yg = Y[sel]
        half = S.morey_half(Yg) if Yg.shape[1] > 1 else S.cell_ci(Yg)
        stats_by[c] = (Yg.mean(axis=0), half)
    wcells = list(itertools.product(*[u.labels for u in used])) if used else [()]

    def value(levels: dict):
        c = tuple(levels[b] for b in bnames)
        w = tuple(levels[u.name] for u in used)
        m, h = stats_by[c]
        j = wcells.index(w)
        return float(m[j]), float(h[j])

    panels = []
    for pl in (pf.labels if pf else [None]):
        series = []
        for sl in (sf.labels if sf else [None]):
            ms, es = [], []
            for xl in xf.labels:
                lv = {xf.name: xl}
                if sf:
                    lv[sf.name] = sl
                if pf:
                    lv[pf.name] = pl
                m, h = value(lv)
                ms.append(m)
                es.append(h)
            series.append({"name": sl or "", "mean": ms, "err": es})
        panels.append({"title": f"{pf.name}：{pl}" if pf else None, "x": xf.labels, "series": series})
    kind = a.get("plot", "bar")
    kind = "line" if kind == "line" else "bar"
    path = ctx.out / f"图{len(ctx.figs) + 1}_{plain(title)}_{ctx.stamp}.png"
    k = 2
    while path.exists():
        path = path.with_name(f"图{len(ctx.figs) + 1}_{plain(title)}_{ctx.stamp}_{k}.png")
        k += 1
    ylab = ctx.ylab(dv) if "对数" not in title else f"ln（{ctx.ylab(dv)}）"
    plot.draw(path, panels, xf.name, ylab, sf.name if sf else None, kind)
    ctx.figs.append(path)
    err = "Cousineau-Morey 法计算的 95% 置信区间（先去掉被试间的整体差异，适合看被试内条件之间的差别）" if used else "95% 置信区间"
    ctx.rep.figure(path, f"各条件下的{title}", note=f"误差线为{err}。")


def _anova_hyp(ctx, a, res, allf, Y, used, bused, groups, how, where, title):
    hs = a.get("hypothesis")
    if not hs:
        return
    by = {frozenset(e["factors"]): e for e in res["effects"]}
    for h in hs if isinstance(hs, list) else [hs]:
        if not isinstance(h, dict) or not h.get("effect"):
            raise UserError(f"{where}：hypothesis 每一条要写 effect（检验哪个效应，如「一致性」或「一致性×组别」）")
        e = by.get(_norm_effect(h["effect"]))
        if e is None:
            raise UserError(f"{where}：hypothesis 的 effect「{h['effect']}」不在这个方差分析里。可用：{'、'.join(x['effect'] for x in res['effects'])}")
        f = ctx.f
        ok = e["p_use"] < 0.05
        basis = f"{e['effect']}：" + _stat(f, e["F"], e["df1_use"], e["df2_use"], e["p_use"], e["np2"])
        if h.get("expect"):
            m = re.fullmatch(r"\s*(.+?)\s*([<>])\s*(.+?)\s*", str(h["expect"]))
            if not m or len(e["factors"]) != 1:
                raise UserError(f"{where}：expect 只能用于主效应，写成「水平A > 水平B」")
            fac = allf[e["factors"][0]]
            a_, op, b_ = m.groups()
            for x in (a_, b_):
                if x not in fac.labels:
                    raise UserError(f"{where}：expect 里的「{x}」不是「{fac.name}」的水平（{'、'.join(fac.labels)}）")
            mm = _marg(Y, used, bused, groups, fac)
            right = (mm[a_][0] > mm[b_][0]) if op == ">" else (mm[a_][0] < mm[b_][0])
            if fac.k > 2:
                pw = next((p for p in _pairwise(Y, used, bused, groups, fac, how) if {p["a"], p["b"]} == {a_, b_}))
                ok = ok and pw["p_adj"] < 0.05
                basis += f"；{a_} vs {b_} 校正后 {f.p(pw['p_adj'])}"
            ok = ok and right
            basis += f"；{a_} «M» = {f.num(mm[a_][0], ctx.dec(a.get('dv') or ''))}，{b_} «M» = {f.num(mm[b_][0], ctx.dec(a.get('dv') or ''))}" \
                     + ("" if right else "，方向与预期相反")
        ctx.hyps.append([h.get("id", ""), h.get("text", ""), "支持" if ok else "不支持", basis])


# ======================================================================
# t 检验
# ======================================================================

def ttest(ctx: Ctx, a: dict, idx: int):
    d, f, rep = ctx.d, ctx.f, ctx.rep
    ctx.tf = None
    where = f"analyses 第 {idx} 项（ttest）"
    dv = _dv(ctx, a, where)
    name = a.get("factor")
    allf = {x.name: x for x in d.within + d.between}
    if name not in allf:
        raise UserError(f"{where}：要写 factor（比较哪个因素的两个水平），可用：{'、'.join(allf)}")
    fac = allf[name]
    lv = [a["a"], a["b"]] if a.get("a") and a.get("b") else fac.labels if fac.k == 2 else None
    if not lv:
        raise UserError(f"{where}：「{name}」有 {fac.k} 个水平，要用 a、b 写出比较哪两个（{'、'.join(fac.labels)}）")
    for x in lv:
        if x not in fac.labels:
            raise UserError(f"{where}：「{x}」不是「{name}」的水平（{'、'.join(fac.labels)}）")
    fix = _fix(ctx, a, where)
    if name in fix:
        raise UserError(f"{where}：at 里不能固定要比较的因素")
    tails = a.get("tails", 2)
    if tails not in (1, 2):
        raise UserError(f"{where}：tails 只能是 1 或 2")
    title = d.dv_label[dv]
    at_txt = "（" + "，".join(f"{k}为{v}" for k, v in fix.items()) + "）" if fix else ""
    dec = ctx.dec(dv)
    within = name in [w.name for w in d.within]
    if within:
        Y, used, *_ = frame(ctx, dv, [name], [], fix)
        r = S.paired_t(Y[:, fac.labels.index(lv[0])], Y[:, fac.labels.index(lv[1])])
        kind = "配对样本 t 检验"
    else:
        Y, used, bused, groups, glev, ids = frame(ctx, dv, [], [name], fix)
        g = np.array(groups[name], dtype=object)
        r = S.independent_t(Y[g == lv[0], 0], Y[g == lv[1], 0])
        kind = "独立样本 t 检验" + ("（Welch 校正）" if r["welch"] else "")
    p = r["p"]
    if tails == 1:
        exp = a.get("expect", f"{lv[0]} > {lv[1]}")
        m = re.fullmatch(r"\s*(.+?)\s*([<>])\s*(.+?)\s*", exp)
        if not m or {m.group(1), m.group(3)} != set(lv):
            raise UserError(f"{where}：单侧检验要用 expect 写明方向，如「{lv[0]} > {lv[1]}」")
        sign = 1 if (m.group(1) == lv[0]) == (m.group(2) == ">") else -1
        p = r["p"] / 2 if r["t"] * sign > 0 else 1 - r["p"] / 2
    ctx.section(f"{title}{at_txt}：{lv[0]}与{lv[1]}的比较（{kind}）")
    if within:
        rows = [[f"{f.num(r['m1'], dec)}（{f.num(r['sd1'], dec)}）", f"{f.num(r['m2'], dec)}（{f.num(r['sd2'], dec)}）",
                 f"{f.num(r['diff'], dec)} {f.ci(r['diff_lo'], r['diff_hi'], dec)}", f.num(r["t"]), str(r["df"]), f.pcell(p) + f.stars(p),
                 f"{f.num(r['dz'])} {f.ci(r['dz_lo'], r['dz_hi'])}"]]
        rep.table(f"{title}{at_txt}的配对样本 «t» 检验", [f"{lv[0]} «M»（«SD»）", f"{lv[1]} «M»（«SD»）", "差值 [95% CI]",
                                                    "«t»", "«df»", "«p»", "«d_{z}» [95% CI]"], rows, size=9, first_left=False,
                  note=f"差值 = {lv[0]} − {lv[1]}。«d_{{z}}» = 差值均值 / 差值标准差；另一种常用效应量 «d_{{av}}» = {f.num(r['dav'])}（差值均值 / 两条件标准差的平均）。"
                       + ("单侧检验。" if tails == 1 else "") + f.star_note())
        es = f"«d_{{z}}» = {f.num(r['dz'])}，95% CI {f.ci(r['dz_lo'], r['dz_hi'])}"
        df_txt = str(r["df"])
        ctx.checks.append([f"{title}{at_txt}配对 t 检验", "差值正态性（Shapiro-Wilk）", f.p(r["shapiro_p"]).replace("«p» ", "«p» "),
                           "差值明显偏离正态且被试较少时，可同时报告 Wilcoxon 符号秩检验" if r["shapiro_p"] < 0.05 else "无明显偏离"])
    else:
        rows = [[f"{f.num(r['m1'], dec)}（{f.num(r['sd1'], dec)}）", f"{f.num(r['m2'], dec)}（{f.num(r['sd2'], dec)}）",
                 f"{f.num(r['diff'], dec)} {f.ci(r['diff_lo'], r['diff_hi'], dec)}", f.num(r["t"]), _df(r["df"]), f.pcell(p) + f.stars(p),
                 f"{f.num(r['d'])} {f.ci(r['d_lo'], r['d_hi'])}"]]
        rep.table(f"{title}{at_txt}的独立样本 «t» 检验", [f"{lv[0]} «M»（«SD»）", f"{lv[1]} «M»（«SD»）", "差值 [95% CI]", "«t»",
                                                    "«df»", "«p»", "«d» [95% CI]"], rows, size=9, first_left=False,
                  note=f"{lv[0]} «n» = {r['n1']}，{lv[1]} «n» = {r['n2']}。差值 = {lv[0]} − {lv[1]}。«d» 用合并标准差；小样本校正后的 Hedges' «g» = {f.num(r['g'])}。"
                       + ("采用 Welch 校正（方差不齐），«df» 为校正后的自由度。" if r["welch"] else "")
                       + ("单侧检验。" if tails == 1 else "") + f.star_note())
        es = f"«d» = {f.num(r['d'])}，95% CI {f.ci(r['d_lo'], r['d_hi'])}"
        df_txt = _df(r["df"])
        ctx.checks.append([f"{title}{at_txt}独立样本 t 检验", "方差齐性（Levene）", f"«F» = {f.num(r['levene_F'])}，{f.p(r['levene_p'])}",
                           "方差不齐，采用 Welch 校正" if r["welch"] else "方差齐"])
    sig = p < 0.05
    hi_, lo_ = (lv[0], lv[1]) if r["diff"] > 0 else (lv[1], lv[0])
    txt = (f"{lv[0]}条件（«M» = {f.num(r['m1'], dec)}，«SD» = {f.num(r['sd1'], dec)}）与{lv[1]}条件（«M» = {f.num(r['m2'], dec)}，"
           f"«SD» = {f.num(r['sd2'], dec)}）的{title}差异{'显著' if sig else '不显著'}，«t»({df_txt}) = {f.num(r['t'])}，{f.p(p)}，{es}")
    txt += f"，{hi_}高于{lo_}。" if sig else "。"
    rep.para(txt)
    ctx.md += [f"- {kind}：{lv[0]} vs {lv[1]}，t({r['df']}) = {r['t']:.4f}，p = {p:.5g}（{'单侧' if tails == 1 else '双侧'}），差值 = {r['diff']:.4f}，"
               f"95% CI [{r['diff_lo']:.4f}, {r['diff_hi']:.4f}]，" + (f"dz = {r['dz']:.4f} [{r['dz_lo']:.4f}, {r['dz_hi']:.4f}]，dav = {r['dav']:.4f}"
                                                                     if within else f"d = {r['d']:.4f} [{r['d_lo']:.4f}, {r['d_hi']:.4f}]，g = {r['g']:.4f}")]
    n_ = r["n"] if within else r["n1"] + r["n2"]
    if within:
        mn = S.sensitivity("paired", n_, tails=tails)
        ctx.sens.append([f"{title}{at_txt}", f"{lv[0]} vs {lv[1]}（配对）", str(r["df"]), "«d_{z}» = " + f.num(r["dz"]), "«d_{z}» = " + f.num(mn)])
    else:
        mn = S.sensitivity("independent", n_, tails=tails, ratio=r["n2"] / r["n1"])
        ctx.sens.append([f"{title}{at_txt}", f"{lv[0]} vs {lv[1]}（独立）", _df(r["df"]), "«d» = " + f.num(r["d"]), "«d» = " + f.num(mn)])
    hs = a.get("hypothesis")
    for h in (hs if isinstance(hs, list) else [hs]) if hs else []:
        exp = h.get("expect") or a.get("expect")
        ok = sig
        basis = f"«t»({df_txt}) = {f.num(r['t'])}，{f.p(p)}"
        if exp:
            m = re.fullmatch(r"\s*(.+?)\s*([<>])\s*(.+?)\s*", exp)
            if not m or {m.group(1), m.group(3)} != set(lv):
                raise UserError(f"{where}：expect 写成「{lv[0]} > {lv[1]}」或「{lv[0]} < {lv[1]}」")
            mean = {lv[0]: r["m1"], lv[1]: r["m2"]}
            right = (mean[m.group(1)] > mean[m.group(3)]) if m.group(2) == ">" else (mean[m.group(1)] < mean[m.group(3)])
            ok = ok and right
            basis += "" if right else "，方向与预期相反"
        ctx.hyps.append([h.get("id", ""), h.get("text", ""), "支持" if ok else "不支持", basis])
    ctx.methods.append(f"{title}{at_txt}上{lv[0]}与{lv[1]}的比较采用{kind}，效应量报告 {'«d_{z}»' if within else 'Cohen «d» 和 Hedges «g»'} 及其 95% 置信区间。")
    ctx.done.append(f"{title}{at_txt} {lv[0]} vs {lv[1]}")


# ======================================================================
# 敏感性分析、假设汇总、附录
# ======================================================================

def sensitivity(ctx: Ctx):
    if not ctx.sens:
        return
    f = ctx.f
    ctx.section("敏感性分析")
    ctx.rep.para(f"按本研究的实际样本量，计算 α = {'.' if f.apa else '0.'}05、检验力为 80% 时能可靠检测到的最小效应量（敏感性分析），"
                 "可写进论文的方法部分说明样本量是否足够。不建议报告用观测效应量算出的「事后检验力」，它只是 «p» 值的换算，不提供新信息。")
    ctx.rep.table("敏感性分析（检验力 80%）", ["分析", "效应", "«df»", "实际效应量", "可检测的最小效应量"], ctx.sens,
                  note=f"方差分析的效应量为 {ETA}，换算时 «f»² = {ETA} / (1 − {ETA})。实际效应量小于可检测的最小效应量时，"
                       "不显著的结果可能是样本量不足，不能据此认为效应不存在。")
    ctx.md += [f"- {plain(r[0])}｜{plain(r[1])}：df = {plain(r[2])}，实际 {plain(r[3])}，可检测的最小 {plain(r[4])}" for r in ctx.sens]
    ctx.done.append("敏感性分析")


def hypotheses(ctx: Ctx):
    if not ctx.hyps:
        return
    ctx.section("研究假设检验结果汇总")
    if all(h[0] for h in ctx.hyps):
        ctx.hyps.sort(key=lambda h: [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", h[0])])
    ctx.rep.table("研究假设检验结果", ["编号", "假设内容", "结果", "依据"], ctx.hyps, widths=[1.4, 4.6, 1.4, 8.6], size=9)
    n_ok = sum(h[2] == "支持" for h in ctx.hyps)
    no = [h[0] or h[1] for h in ctx.hyps if h[2] != "支持"]
    ctx.rep.para(f"{len(ctx.hyps)} 项假设中，{n_ok} 项得到支持" + (f"，{'、'.join(no)} 未得到支持" if no else "") + "。"
                 "未得到支持的假设同样是研究结果，建议在讨论部分分析可能的原因。")
    for h in ctx.hyps:
        ctx.md.append(f"- {h[0]} {h[1]}：{h[2]}（{plain(h[3])}）")


def appendix(ctx: Ctx, command: str):
    ctx.section("附录")
    ctx.rep.heading("方法部分参考写法", 2)
    ctx.rep.para("下面是按本次分析自动生成的方法描述，写进论文前请按期刊要求调整措辞，并补充实验程序、材料等内容。", size=10.5)
    for m in ctx.methods:
        if m:
            ctx.rep.para(m, size=10.5)
    ctx.rep.para(f"效应量报告偏 η²（{ETA}）及其 90% 置信区间、广义 η²（{ETAG}，Olejnik & Algina, 2003）；"
                 "两两比较的效应量为 Cohen «d»（被试内比较为 «d_{z}»）。统计分析使用 Python（numpy、scipy）完成。", size=10.5)
    if ctx.checks:
        ctx.rep.heading("检验前提检查", 2)
        ctx.rep.table("各项检验的前提检查", ["分析", "检查项", "结果", "处理"], ctx.checks, size=9)
        for c in ctx.checks:
            ctx.md.append("- " + " | ".join(plain(x) for x in c))
    ctx.rep.heading("复跑方法", 2)
    ctx.rep.para("本报告由分析方案文件和原始数据自动生成，不手工改动任何数字。重新运行下面的命令可以得到完全相同的结果：", size=10.5)
    ctx.rep.para(command, indent=False, size=9)


RUNNERS = {"anova": anova, "ttest": ttest}
