"""量表编制与进阶模型：项目分析、验证性因子分析（CR / AVE / 区分效度）、并列与链式中介、有调节的中介。

各函数的写法与 analyses.py 相同：传入 Ctx 和一项分析，写进报告和分析记录。"""
from __future__ import annotations

import numpy as np

import stats_core as sc
from loader import UserError, resolve

FIT_STD = [("chi2_df", "«χ»²/«df»", "< 3"), ("gfi", "GFI", "> 0.90"), ("agfi", "AGFI", "> 0.90"),
           ("nfi", "NFI", "> 0.90"), ("ifi", "IFI", "> 0.90"), ("tli", "TLI", "> 0.90"), ("cfi", "CFI", "> 0.90"),
           ("rmsea", "RMSEA", "< 0.08"), ("srmr", "SRMR", "< 0.08")]


def _fit_ok(key, v):
    if v is None or np.isnan(v):
        return False
    if key == "chi2_df":
        return v < 3
    if key in ("rmsea", "srmr"):
        return v < 0.08
    return v > 0.90


def _zs(v):
    return (v - v.mean()) / v.std(ddof=1)


def _scales(ctx, a, what):
    cl = ctx.cl
    want = a.get("scales")
    if want:
        known = [s.name for s in cl.scales]
        miss = [w for w in want if w not in known]
        if miss:
            raise UserError(f"scales 里的「{'、'.join(miss)}」不是量表名。量表有：{'、'.join(known)}")
    scales = [s for s in cl.scales if not want or s.name in want]
    if not scales:
        raise UserError(f"{what} 需要先在 scales 里写量表")
    return scales


def _item_ref(ctx, ref):
    """factors 里的题项：题项简称（AS1）、V 编号或原始列名都可以。"""
    names = [n for s in ctx.cl.scales for n in s.item_names]
    ref = str(ref).strip()
    if ref in names:
        return ref
    raw2nm = {c: n for s in ctx.cl.scales for c, n in zip(s.items, s.item_names)}
    try:
        col = resolve(ctx.cl.raw, ref, "题项")
    except UserError:
        col = None
    if col in raw2nm:
        return raw2nm[col]
    raise UserError(f"factors 里的「{ref}」不是量表题项。请写题项简称（如 {'、'.join(names[:3])}）或 V 编号")


# ======================================================================
# 项目分析
# ======================================================================

def item_analysis(ctx, a: dict):
    cl, f, rep = ctx.cl, ctx.f, ctx.rep
    scales = _scales(ctx, a, "item_analysis")
    ctx.section("项目分析")
    rep.para("采用极端组比较、题项与总分相关和同质性检验进行项目分析。以量表总分排在前 27% 的被试为高分组、后 27% 的为低分组，"
             "用独立样本 «t» 检验比较两组在每个题项上的得分（决断值）；同时计算各题项与总分的相关、校正的题总相关、"
             "删除该题后的 «α» 系数，以及单因子主成分分析下的共同度和因子载荷。")
    any_bad = []
    for s in scales:
        if len(s.item_names) < 3:
            raise UserError(f"量表「{s.name}」只有 {len(s.item_names)} 题，项目分析至少要 3 题")
        r = sc.item_analysis(cl.data[s.item_names])
        rows, fails = [], {}
        for it, raw in zip(r["items"], s.items):
            bad = []
            if not (it["t"] >= 3 and it["p"] < 0.05):
                bad.append("决断值")
            if it["r_total"] < 0.4:
                bad.append("题总相关")
            if it["citc"] < 0.4:
                bad.append("校正题总相关")
            if it["alpha_if_deleted"] > r["alpha"] + 0.0005:
                bad.append("删除后 «α» 升高")
            if it["communality"] < 0.2:
                bad.append("共同度")
            if it["loading"] < 0.45:
                bad.append("因子载荷")
            fails[it["item"]] = bad
            note = "保留" if not bad else "留意" if len(bad) <= 2 else "考虑删除"
            rows.append([it["item"] + ("^r" if raw in s.reverse else ""),
                         f.num(it["t"], 3) + ("^a" if it["welch"] else "") + f.stars(it["p"]),
                         f.bnum(it["r_total"], 3) + f.stars(_r_p(it["r_total"], r["n"])), f.bnum(it["citc"], 3),
                         f.bnum(it["alpha_if_deleted"], 3), f.bnum(it["communality"], 3), f.bnum(it["loading"], 3),
                         note])
        rows.append(["判断标准", "≥ 3.000", "≥ " + f.bnum(0.4, 3), "≥ " + f.bnum(0.4, 3), "≤ " + f.bnum(r["alpha"], 3),
                     "≥ " + f.bnum(0.2, 3), "≥ " + f.bnum(0.45, 3), ""])
        head = ["题项", "极端组比较", "与总分的相关", None, "同质性检验", None, None, "备注"]
        head2 = ["", "决断值 «t»", "题总相关", "校正题总相关", "删除后 «α»", "共同度", "因子载荷", ""]
        rep.table(f"{s.name}的项目分析（«N» = {r['n']}）", head, rows, header2=head2, size=9,
                  note=f"高分组为总分 ≥ {f.num(r['hi_cut'], 0)} 分（«n» = {r['n_high']}），低分组为总分 ≤ {f.num(r['lo_cut'], 0)} 分"
                       f"（«n» = {r['n_low']}）；量表 «α» = {f.bnum(r['alpha'], 3)}。"
                       + ("a 表示两组方差不齐，报告 Welch 校正的 «t» 值。" if any(it["welch"] for it in r["items"]) else "")
                       + ("r 表示反向计分题，表中为反向后的结果。" if s.reverse else "")
                       + "备注：全部达标为「保留」，1–2 项未达标为「留意」，3 项及以上为「考虑删除」。" + f.star_note())
        bad_items = [k for k, v in fails.items() if v]
        if not bad_items:
            rep.para(f"{s.name}各题项的决断值均大于 3 且显著，题总相关和校正题总相关均在 {f.bnum(0.4, 2)} 以上，"
                     f"删除任一题项后 «α» 都不会升高，共同度和因子载荷也都达到标准，全部 {len(s.item_names)} 个题项的鉴别度和同质性良好，予以保留。")
        else:
            parts = [f"{k}（{'、'.join(fails[k])}）" for k in bad_items]
            rep.para(f"{s.name}中，{'；'.join(parts)}未达到标准，其余题项各项指标均达标。")
            any_bad += bad_items
        ctx.md.append(f"- {s.name}：n = {r['n']}，α = {r['alpha']:.4f}；高分组 ≥ {r['hi_cut']:g}（n = {r['n_high']}），"
                      f"低分组 ≤ {r['lo_cut']:g}（n = {r['n_low']}）")
        for it in r["items"]:
            ctx.md.append(f"  - {it['item']}：高分组 M = {it['hi_mean']:.3f}，低分组 M = {it['lo_mean']:.3f}，"
                          f"t = {it['t']:.4f}（{'Welch' if it['welch'] else 'Student'}，Levene p = {it['levene_p']:.4g}），p = {it['p']:.4g}；"
                          f"题总相关 {it['r_total']:.4f}，CITC {it['citc']:.4f}，删除后 α {it['alpha_if_deleted']:.4f}，"
                          f"共同度 {it['communality']:.4f}，载荷 {it['loading']:.4f}；未达标：{'、'.join(fails[it['item']]) or '无'}")
    if any_bad:
        rep.para("本报告没有删除任何题项。是否删题要结合量表的理论结构和题目内容决定；删题后请修改分析方案里的 items 重新运行，"
                 "并在论文里写明删除了哪些题、依据是什么。", size=10.5)
    ctx.done.append("项目分析")


def _r_p(r, n):
    from scipy import stats
    t = r * np.sqrt((n - 2) / max(1 - r * r, 1e-12))
    return float(2 * stats.t.sf(abs(t), n - 2))


# ======================================================================
# 验证性因子分析
# ======================================================================

def _factors(ctx, a):
    fs = a.get("factors")
    if fs:
        if not isinstance(fs, dict):
            raise UserError('factors 要写成 {"因子名": ["题项1", "题项2", …]}')
        out = [(str(k), [_item_ref(ctx, x) for x in v]) for k, v in fs.items()]
    else:
        out = [(s.name, list(s.item_names)) for s in _scales(ctx, a, "cfa")]
    seen = [n for _, its in out for n in its]
    dup = sorted({n for n in seen if seen.count(n) > 1})
    if dup:
        raise UserError(f"题项 {'、'.join(dup)} 同时放进了多个因子；每个题项只能属于一个因子")
    for nm, its in out:
        if len(its) < 2:
            raise UserError(f"因子「{nm}」只有 {len(its)} 个题项，每个因子至少要 2 个（只有一个因子时至少 3 个）")
    if len(out) == 1 and len(out[0][1]) < 3:
        raise UserError("只有一个因子时至少要 3 个题项")
    return out


def _fit_row(f, label, fit):
    return [label, f.num(fit["chi2"]), str(fit["df"]), f.num(fit["chi2_df"])] + \
        [f.bnum(fit[k], 3) for k, _, _ in FIT_STD[1:]]


def cfa(ctx, a: dict):
    cl, f, rep = ctx.cl, ctx.f, ctx.rep
    facs = _factors(ctx, a)
    names = [n for _, its in facs for n in its]
    fr = cl.data[names].dropna()
    X = fr.to_numpy(float)
    groups, pos = [], 0
    for _, its in facs:
        groups.append(list(range(pos, pos + len(its))))
        pos += len(its)
    p, k = len(names), len(facs)
    if len(X) <= p + 1:
        raise UserError(f"有效样本 {len(X)} 份，少于题项数 {p}，无法做验证性因子分析")
    r = sc.cfa(X, groups)
    fit = r["fit"]
    if fit["df"] <= 0:
        raise UserError("模型的自由度为 0，拟合指标无法判断。请增加题项或因子")
    compare = a.get("compare", True) and k > 1
    one = sc.cfa(X, [list(range(p))]) if compare else None
    fnames = [nm for nm, _ in facs]
    ctx.section("验证性因子分析" + ("（聚合效度与区分效度）" if k > 1 else ""))
    rep.para(f"采用最大似然法对{'、'.join(fnames)}{'共 ' + str(k) + ' 个因子' if k > 1 else ''}（{p} 个题项）进行验证性因子分析，"
             "每个题项只在所属因子上载荷" + ("，因子之间允许相关" if k > 1 else "") + "。")

    # 拟合指标
    rows = []
    if compare:
        rows.append(_fit_row(f, "单因子", one["fit"]))
    rows.append(_fit_row(f, f"{k} 因子" if k > 1 else "单因子", fit))
    rows.append(["参考标准", "", "", "< 3"] + [s.replace("0.", "." if f.apa else "0.") for _, _, s in FIT_STD[1:]])
    rep.table("验证性因子分析的模型拟合指标", ["模型", "«χ»²", "«df»"] + [lab for _, lab, _ in FIT_STD], rows, size=9,
              widths=[1.7, 1.55, 0.95, 1.25] + [1.2] * 6 + [1.5, 1.45],
              note="样本协方差矩阵按 «N» − 1 计算，«χ»² = («N» − 1) × 最小拟合函数值，与 AMOS 的默认口径一致；"
                   "SRMR 为标准化残差均方根。" + (f"RMSEA 的 90% 置信区间为 {f.ci(fit['rmsea_lo'], fit['rmsea_hi'], 3)}。"))
    main_keys = ("chi2_df", "cfi", "tli", "rmsea", "srmr")
    lab = {k_: l for k_, l, _ in FIT_STD}
    bad_main = [lab[x] for x in main_keys if not _fit_ok(x, fit[x])]
    bad_other = [lab[x] for x in ("gfi", "agfi", "nfi", "ifi") if not _fit_ok(x, fit[x])]
    vals = (f"«χ»²/«df» = {f.num(fit['chi2_df'])}，CFI = {f.bnum(fit['cfi'], 3)}，TLI = {f.bnum(fit['tli'], 3)}，"
            f"RMSEA = {f.bnum(fit['rmsea'], 3)}，SRMR = {f.bnum(fit['srmr'], 3)}")
    if not bad_main:
        tt = f"{'该模型' if k == 1 else str(k) + ' 因子模型'}的拟合指标为 {vals}，均达到常用标准，模型拟合良好"
        if bad_other:
            tt += f"；{('、'.join(bad_other))} 略低于 {f.bnum(0.9, 2)}，这几项受样本量和题项数影响较大，可以只作参考"
    else:
        tt = (f"{'该模型' if k == 1 else str(k) + ' 因子模型'}的拟合指标为 {vals}，其中 {'、'.join(bad_main)} 没有达到常用标准，"
              "模型拟合不够理想。不要为了改善拟合随意删题或添加残差相关；如需修正，应有理论依据并在论文中说明修正过程")
    rep.para(tt + "。")
    if compare:
        d_chi = one["fit"]["chi2"] - fit["chi2"]
        d_df = one["fit"]["df"] - fit["df"]
        from scipy import stats
        p_d = float(stats.chi2.sf(d_chi, d_df))
        rep.para(f"把全部题项归为一个因子的单因子模型拟合明显更差（«χ»²/«df» = {f.num(one['fit']['chi2_df'])}，"
                 f"CFI = {f.bnum(one['fit']['cfi'], 3)}，RMSEA = {f.bnum(one['fit']['rmsea'], 3)}），"
                 f"Δ«χ»²({d_df}) = {f.num(d_chi)}，{f.p(p_d)}，说明{'、'.join(fnames)}是可以区分的不同构念。"
                 if p_d < 0.05 and one["fit"]["cfi"] < fit["cfi"] else
                 f"单因子模型与 {k} 因子模型的差异 Δ«χ»²({d_df}) = {f.num(d_chi)}，{f.p(p_d)}，"
                 f"{'、'.join(fnames)}之间的区分不够明显，解释时要谨慎。")
        ctx.md.append(f"- 单因子模型：χ²({one['fit']['df']}) = {one['fit']['chi2']:.4f}，CFI = {one['fit']['cfi']:.4f}，"
                      f"RMSEA = {one['fit']['rmsea']:.4f}；Δχ²({d_df}) = {d_chi:.4f}，p = {p_d:.4g}")

    # 载荷、CR、AVE
    rows, low = [], []
    for j, (nm, its) in enumerate(facs):
        ls = [x for x in r["loadings"] if x["factor"] == j]
        for t, x in enumerate(ls):
            it = its[t]
            if x["std"] < 0.5:
                low.append(f"{it}（{f.bnum(x['std'], 3)}）")
            rows.append([nm if t == 0 else "", it, f.num(x["est"], 3),
                         "—" if np.isnan(x["se"]) else f.num(x["se"], 3),
                         "—" if np.isnan(x["z"]) else f.num(x["z"], 3) + f.stars(x["p"]),
                         f.bnum(x["std"], 3), f.bnum(x["smc"], 3),
                         f.bnum(r["cr"][j], 3) if t == 0 else "", f.bnum(r["ave"][j], 3) if t == 0 else ""])
    rep.table("验证性因子分析的因子载荷、组合信度与平均方差抽取量",
              ["因子", "题项", "非标准化载荷", "«SE»", "C.R.", "标准化载荷", "SMC", "CR", "AVE"], rows,
              note="每个因子的第一个题项载荷固定为 1（参照题），不计算标准误；C.R. 为临界比（«z» 值）。"
                   "SMC 为题项的复相关平方；CR 为组合信度，AVE 为平均方差抽取量。" + f.star_note())
    bad_cr = [nm for j, (nm, _) in enumerate(facs) if r["cr"][j] < 0.7]
    bad_ave = [nm for j, (nm, _) in enumerate(facs) if r["ave"][j] < 0.5]
    crs = "、".join(f.bnum(v, 3) for v in r["cr"])
    aves = "、".join(f.bnum(v, 3) for v in r["ave"])
    lo_std = min(x["std"] for x in r["loadings"])
    hi_std = max(x["std"] for x in r["loadings"])
    tt = (f"各题项的标准化载荷在 {f.bnum(lo_std, 3)}～{f.bnum(hi_std, 3)} 之间" +
          ("，均大于 " + f.bnum(0.5, 2) if not low else f"，其中 {'、'.join(low)} 低于 {f.bnum(0.5, 2)}") + "。"
          f"{'、'.join(fnames)}的组合信度（CR）{'分别' if k > 1 else ''}为 {crs}，平均方差抽取量（AVE）{'分别' if k > 1 else ''}为 {aves}。")
    if not (bad_cr or bad_ave or low):
        tt += f"CR 均大于 {f.bnum(0.7, 2)}，AVE 均大于 {f.bnum(0.5, 2)}，量表的聚合效度良好。"
    else:
        msg = []
        if bad_cr:
            msg.append(f"{'、'.join(bad_cr)}的 CR 低于 {f.bnum(0.7, 2)}")
        if bad_ave:
            msg.append(f"{'、'.join(bad_ave)}的 AVE 低于 {f.bnum(0.5, 2)}")
        if low:
            msg.append("部分题项载荷偏低")
        tt += "其中" + "，".join(msg) + "，聚合效度不够理想" + \
            ("（AVE 在 0.36～0.50 之间、CR 大于 0.6 时，也有研究认为可以接受，引用时请注明标准来源）"
             if bad_ave and all(r["ave"][j] >= 0.36 for j, (nm, _) in enumerate(facs) if nm in bad_ave) else "") + "。"
    rep.para(tt)

    # 区分效度
    fl_bad, ht_bad = [], []
    if k > 1:
        sq = [np.sqrt(v) for v in r["ave"]]
        Phi = r["Phi"]
        rows = []
        pmap = {(x["a"], x["b"]): x for x in r["phi"]}
        for i in range(k):
            row = [f"{i + 1}. {fnames[i]}"]
            for j in range(k):
                if j < i:
                    x = pmap.get((j, i)) or pmap.get((i, j))
                    row.append(f.bnum(Phi[i, j], 3) + f.stars(x["p"]))
                    if abs(Phi[i, j]) >= min(sq[i], sq[j]):
                        fl_bad.append(f"{fnames[j]}与{fnames[i]}")
                elif j == i:
                    row.append(f.bnum(sq[i], 3))
                else:
                    row.append("")
            rows.append(row)
        rep.table("区分效度检验（Fornell-Larcker 标准）", ["因子"] + [str(j + 1) for j in range(k)], rows,
                  note="对角线为各因子 AVE 的平方根，下三角为验证性因子分析得到的因子间相关系数。" + f.star_note())
        rows = []
        H = r["htmt"]
        for i in range(k):
            row = [f"{i + 1}. {fnames[i]}"]
            for j in range(k):
                row.append(f.bnum(H[i, j], 3) if j < i else "—" if j == i else "")
                if j < i and H[i, j] >= 0.85:
                    ht_bad.append(f"{fnames[j]}与{fnames[i]}（{f.bnum(H[i, j], 3)}）")
            rows.append(row)
        rep.table("区分效度检验（HTMT）", ["因子"] + [str(j + 1) for j in range(k)], rows,
                  note="HTMT 为异质—单质比率（按题项相关的绝对值计算），小于 0.85 表示区分效度良好（较宽松的标准为 0.90）。")
        mx = max(abs(Phi[i, j]) for i in range(k) for j in range(i))
        mh = np.nanmax(H)
        tt = (f"区分效度方面，各因子 AVE 的平方根在 {f.bnum(min(sq), 3)}～{f.bnum(max(sq), 3)} 之间，"
              f"因子间相关系数的绝对值最大为 {f.bnum(mx, 3)}；")
        tt += ("每个因子 AVE 的平方根都大于它与其他因子的相关系数，满足 Fornell-Larcker 标准" if not fl_bad
               else f"{'、'.join(fl_bad)}的相关系数不小于 AVE 的平方根，未满足 Fornell-Larcker 标准")
        tt += f"。HTMT 最大为 {f.bnum(mh, 3)}，" + ("均小于 0.85" if not ht_bad else f"{'、'.join(ht_bad)}达到或超过 0.85")
        tt += "，" + ("各因子之间具有良好的区分效度。" if not (fl_bad or ht_bad) else "这几个因子之间的区分效度不够理想，解释结果时要谨慎。")
        rep.para(tt)

    # 前提与提示
    n = r["n"]
    ctx.checks.append(["验证性因子分析", "样本量", f"«N» = {n}，题项 {p} 个（每题 {f.num(n / p, 1)} 份）",
                       "样本量充足（«N» ≥ 200）" if n >= 200 else "样本量偏小，参数估计和拟合指标可能不稳定"])
    md_ = r["mardia"]
    ctx.checks.append(["验证性因子分析", "多元正态（Mardia 峰度）", f"峰度 {f.num(md_['kurtosis'])}，临界比 {f.num(md_['cr'])}",
                       "临界比 < 5，近似多元正态，适合最大似然估计" if md_["cr"] < 5 else
                       "临界比 ≥ 5，存在多元非正态；最大似然估计的系数仍较稳健，但 «χ»² 可能偏大，论文中应说明"])
    if r["heywood"]:
        hw = "、".join(names[i] for i in r["heywood"])
        ctx.checks.append(["验证性因子分析", "残差方差", f"{hw} 的残差方差被限制在 0 附近", "出现 Heywood 现象，该题项的载荷不可信，请检查题项或因子设定"])
        rep.para(f"需要注意：{hw} 的残差方差估计为 0（Heywood 现象），通常是因子题项太少、题项高度相似或模型设定有误，"
                 "这些结果要谨慎使用。", size=10.5)
    ctx.md.append(f"- n = {n}，题项 {p} 个，因子 {k} 个，自由参数 {r['q']} 个；χ²({fit['df']}) = {fit['chi2']:.4f}，p = {fit['p']:.4g}；"
                  f"χ²/df = {fit['chi2_df']:.4f}，GFI = {fit['gfi']:.4f}，AGFI = {fit['agfi']:.4f}，NFI = {fit['nfi']:.4f}，"
                  f"IFI = {fit['ifi']:.4f}，TLI = {fit['tli']:.4f}，CFI = {fit['cfi']:.4f}，RMSEA = {fit['rmsea']:.4f} "
                  f"[{fit['rmsea_lo']:.4f}, {fit['rmsea_hi']:.4f}]，SRMR = {fit['srmr']:.4f}；基线模型 χ²({fit['df_null']}) = {fit['chi2_null']:.4f}")
    for j, (nm, its) in enumerate(facs):
        ctx.md.append(f"- {nm}：CR = {r['cr'][j]:.4f}，AVE = {r['ave'][j]:.4f}，√AVE = {np.sqrt(r['ave'][j]):.4f}")
        for t, x in enumerate([x for x in r["loadings"] if x["factor"] == j]):
            ctx.md.append(f"  - {its[t]}：非标准化 {x['est']:.4f}" + ("（参照）" if np.isnan(x["se"]) else
                          f"，SE = {x['se']:.4f}，C.R. = {x['z']:.3f}，p = {x['p']:.4g}") +
                          f"，标准化 {x['std']:.4f}，残差方差 {x['theta']:.4f}")
    for x in r["phi"]:
        ctx.md.append(f"- 因子相关 {fnames[x['a']]}–{fnames[x['b']]}：{x['r']:.4f}（SE = {x['se']:.4f}，p = {x['p']:.4g}），"
                      f"HTMT = {r['htmt'][x['a'], x['b']]:.4f}")
    ctx.md.append(f"- Mardia 多元峰度 = {md_['kurtosis']:.4f}，临界比 = {md_['cr']:.4f}")
    ctx.done.append("验证性因子分析")


# ======================================================================
# 并列 / 链式中介
# ======================================================================

def _path_name(x, ms, path, y):
    return " → ".join([x] + [ms[i] for i in path] + [y])


def multi_mediation(ctx, a: dict, serial: bool):
    f, rep = ctx.f, ctx.rep
    x, ms, y = a.get("x"), a.get("m"), a.get("y")
    kind = "chain_mediation" if serial else "mediation"
    if not (x and ms and y):
        raise UserError(f"{kind} 需要写 x（自变量）、m（中介变量列表）、y（因变量）")
    ms = ms if isinstance(ms, list) else [ms]
    if serial and not 2 <= len(ms) <= 4:
        raise UserError("chain_mediation 的 m 要按顺序写 2～4 个中介变量，如 [\"自我效能感\", \"科研投入\"]")
    if len(set(ms)) != len(ms) or x in ms or y in ms:
        raise UserError("x、m、y 不能重复")
    covs = a.get("covariates") or []
    boot, seed = int(a.get("boot", 5000)), int(a.get("seed", 2026))
    std = bool(a.get("standardize", False))
    for v in [x, y] + ms:
        ctx.num(v)
    fr = ctx.frame([x, y] + ms + covs)
    xv, yv = fr[x].astype(float).to_numpy(), fr[y].astype(float).to_numpy()
    Ms = [fr[m].astype(float).to_numpy() for m in ms]
    if std:
        xv, yv, Ms = _zs(xv), _zs(yv), [_zs(v) for v in Ms]
    C, clabels, cnotes = ctx.design(covs, fr)
    if std and C.shape[1]:
        C = np.column_stack([_zs(C[:, j]) if not set(np.unique(C[:, j])) <= {0.0, 1.0} else C[:, j] for j in range(C.shape[1])])
    r = sc.multi_mediation(xv, Ms, yv, C, serial, boot, seed)
    k = len(ms)
    ctx.section(f"{'→'.join(ms)}的链式中介作用" if serial else f"{'、'.join(ms)}的并列中介作用")
    coef = "«β»" if std else "«B»"
    # 回归表：每个方程一组（系数、t）
    outs = [(ms[j], r["models_m"][j], [x] + (ms[:j] if serial else []) + clabels) for j in range(k)]
    outs.append((y, r["model_y"], [x] + ms + clabels))
    preds = [x] + ms + clabels
    head, head2 = ["预测变量"], [""]
    for nm, _, _ in outs:
        head += [nm, None]
        head2 += [coef, "«t»"]
    rows = []
    for pv in preds:
        row = [pv]
        for _, mod, names in outs:
            if pv in names:
                c = mod["coefs"][1 + names.index(pv)]
                row += [f.num(c["B"], 3) + f.stars(c["p"]), f.num(c["t"])]
            else:
                row += ["", ""]
        if any(row[1:]):
            rows.append(row)
    rows.append(["«R»²"] + sum(([f.bnum(m["r2"], 3), ""] for _, m, _ in outs), []))
    rows.append(["«F»"] + sum(([f.num(m["F"]) + f.stars(m["p"]), ""] for _, m, _ in outs), []))
    rep.table(("链式" if serial else "并列") + "中介模型的回归分析", head, rows, header2=head2, size=9 if len(head) > 7 else 10.5,
              note=f"«N» = {r['n']}。第一行为各方程的结果变量。" + ("各变量均已标准化。" if std else "表中为非标准化系数。")
                   + ("；".join(cnotes) + "。" if cnotes else "") + f.star_note())
    tot, dr, ti = r["total"], r["direct"], r["total_indirect"]
    te = tot["effect"]

    def share(v):
        return f.num(v / te * 100) + "%" if te != 0 else "—"

    rows = [["总效应", f.num(te, 3), f.num(tot["se"], 3), f.num(tot["llci"], 3), f.num(tot["ulci"], 3), ""],
            ["直接效应", f.num(dr["effect"], 3), f.num(dr["se"], 3), f.num(dr["llci"], 3), f.num(dr["ulci"], 3), share(dr["effect"])],
            ["总间接效应", f.num(ti["effect"], 3), f.num(ti["boot_se"], 3), f.num(ti["llci"], 3), f.num(ti["ulci"], 3), share(ti["effect"])]]
    for i, d in enumerate(r["indirect"]):
        rows.append([f"Ind{i + 1}：{_path_name(x, ms, d['path'], y)}", f.num(d["effect"], 3), f.num(d["boot_se"], 3),
                     f.num(d["llci"], 3), f.num(d["ulci"], 3), share(d["effect"])])
    mixed = te != 0 and any(np.sign(d["effect"]) != np.sign(te) for d in r["indirect"] + [dr])
    rep.table("中介效应分解", ["效应", "效应值", "«SE»", "95% CI 下限", "95% CI 上限", "相对效应"], rows,
              note=f"间接效应的标准误和置信区间来自 {boot} 次百分位 Bootstrap 抽样（随机种子 {seed}）；"
                   "总效应和直接效应的标准误和置信区间来自回归。相对效应 = 该效应 ÷ 总效应。"
                   + ("有效应与总效应方向相反，相对效应会出现负数或超过 100%，解释时以效应值和置信区间为准。" if mixed else ""))
    if r["contrasts"]:
        rows = [[f"Ind{r['indirect'].index(next(d for d in r['indirect'] if d['path'] == c['a'])) + 1} − "
                 f"Ind{r['indirect'].index(next(d for d in r['indirect'] if d['path'] == c['b'])) + 1}",
                 f.num(c["effect"], 3), f.num(c["boot_se"], 3), f.ci(c["llci"], c["ulci"], 3)] for c in r["contrasts"]]
        rep.table("各间接效应的两两比较", ["比较", "效应值之差", "Boot «SE»", "95% CI"], rows,
                  note="置信区间不包含 0 表示两条路径的间接效应差异显著。")

    def sig(d):
        return d["llci"] > 0 or d["ulci"] < 0

    seg = []
    for i, d in enumerate(r["indirect"]):
        seg.append(f"{_path_name(x, ms, d['path'], y)}（Ind{i + 1}）的间接效应为 {f.num(d['effect'], 3)}，"
                   f"95% CI {f.ci(d['llci'], d['ulci'], 3)}，{'不包含 0，达到显著水平' if sig(d) else '包含 0，不显著'}")
    tt = (f"采用 PROCESS 模型 {6 if serial else 4} 的方法，以{x}为自变量、{y}为因变量，"
          + (f"{'、'.join(ms)}依次作为链式中介变量" if serial else f"{'、'.join(ms)}作为并列的中介变量")
          + (f"，控制{'、'.join(covs)}" if covs else "") + f"，进行 {boot} 次 Bootstrap 抽样检验中介效应。"
          f"总间接效应为 {f.num(ti['effect'], 3)}，95% CI {f.ci(ti['llci'], ti['ulci'], 3)}；具体来看，" + "；".join(seg) + "。"
          f"控制中介变量后，{x}对{y}的直接效应{'仍然显著' if dr['p'] < 0.05 else '不显著'}（{coef} = {f.num(dr['effect'], 3)}，{f.p(dr['p'])}）。")
    sig_c = [i for i, c in enumerate(r["contrasts"]) if sig(c)]
    if r["contrasts"]:
        tt += ("两两比较显示，" + "；".join(
            f"Ind{r['indirect'].index(next(d for d in r['indirect'] if d['path'] == r['contrasts'][i]['a'])) + 1}与"
            f"Ind{r['indirect'].index(next(d for d in r['indirect'] if d['path'] == r['contrasts'][i]['b'])) + 1}的差异显著"
            for i in sig_c) + "，其余差异不显著。" if sig_c else "两两比较显示，各间接效应之间的差异都不显著。")
    rep.para(tt)
    ctx.checks.append([f"{x} → {'、'.join(ms)} → {y}（{'链式' if serial else '并列'}中介）", "间接效应检验",
                       f"{boot} 次百分位 Bootstrap，种子 {seed}", "Bootstrap 置信区间不要求间接效应服从正态分布"])
    ctx.md.append(f"- n = {r['n']}；c = {te:.4f}（p = {tot['p']:.4g}），c' = {dr['effect']:.4f}（p = {dr['p']:.4g}）；standardize = {std}")
    for nm, mod, names in outs:
        ctx.md.append(f"  - 结果变量 {nm}：R² = {mod['r2']:.4f}，F({mod['df1']},{mod['df2']}) = {mod['F']:.4f}；"
                      + "，".join(f"{n_} B = {c['B']:.4f}（SE = {c['SE']:.4f}，p = {c['p']:.4g}）" for n_, c in zip(names, mod["coefs"][1:])))
    ctx.md.append(f"- 总间接效应 = {ti['effect']:.4f}，Boot SE = {ti['boot_se']:.4f}，95% CI [{ti['llci']:.4f}, {ti['ulci']:.4f}]")
    for i, d in enumerate(r["indirect"]):
        ctx.md.append(f"- Ind{i + 1} {_path_name(x, ms, d['path'], y)} = {d['effect']:.4f}，Boot SE = {d['boot_se']:.4f}，"
                      f"95% CI [{d['llci']:.4f}, {d['ulci']:.4f}]")
    for c in r["contrasts"]:
        ctx.md.append(f"- 比较 {_path_name(x, ms, c['a'], y)} − {_path_name(x, ms, c['b'], y)} = {c['effect']:.4f}，"
                      f"95% CI [{c['llci']:.4f}, {c['ulci']:.4f}]")
    hs = a.get("hypothesis")
    for h in (hs if isinstance(hs, list) else [hs]) if hs else []:
        if isinstance(h, str):
            h = dict(zip(("id", "text"), h.split("：", 1))) if "：" in h else {"text": h}
        path = h.get("path")
        if path is None:
            d = (next(d for d in r["indirect"] if len(d["path"]) == k) if serial else ti)
            label = _path_name(x, ms, d["path"], y) if serial else "总间接效应"
        else:
            path = path if isinstance(path, list) else [path]
            miss = [p_ for p_ in path if p_ not in ms]
            if miss:
                raise UserError(f"hypothesis 的 path 里「{'、'.join(miss)}」不是 m 里的中介变量")
            want = tuple(ms.index(p_) for p_ in path)
            d = next((d for d in r["indirect"] if d["path"] == want), None)
            if d is None:
                raise UserError(f"hypothesis 的 path {path} 不是模型里的间接路径；链式中介的 path 要按 m 的顺序写")
            label = _path_name(x, ms, d["path"], y)
        ctx.hyps.append([h.get("id", ""), h.get("text", ""), "支持" if sig(d) else "不支持",
                         f"{label} 间接效应 95% CI {f.ci(d['llci'], d['ulci'], 3)}"])
    ctx.done.append(("链式" if serial else "并列") + f"中介（{'、'.join(ms)}）")


def chain_mediation(ctx, a: dict):
    multi_mediation(ctx, a, serial=True)


# ======================================================================
# 有调节的中介
# ======================================================================

def moderated_mediation(ctx, a: dict):
    f, rep = ctx.f, ctx.rep
    x, m, w, y = a.get("x"), a.get("m"), a.get("w"), a.get("y")
    model = a.get("model")
    if not (x and m and w and y):
        raise UserError("moderated_mediation 需要写 x（自变量）、m（中介变量）、w（调节变量）、y（因变量）")
    if model not in (7, 14, "7", "14"):
        raise UserError("moderated_mediation 要写 model：7（调节变量作用在 x → m 这一段）或 14（作用在 m → y 这一段）")
    model = int(model)
    covs = a.get("covariates") or []
    boot, seed = int(a.get("boot", 5000)), int(a.get("seed", 2026))
    for v in (x, m, y):
        ctx.num(v)
    fr = ctx.frame([x, m, w, y] + covs)
    xv, mv, yv = (fr[v].astype(float).to_numpy() for v in (x, m, y))
    if ctx.is_cat(w):
        cats = [c for c in ctx.cl.categories[w] if (fr[w] == c).any()]
        if len(cats) != 2:
            raise UserError(f"调节变量「{w}」有 {len(cats)} 个类别，目前只支持连续变量或两类变量")
        wv = (fr[w] == cats[1]).astype(float).to_numpy()
        points = [(str(cats[0]), 0.0), (str(cats[1]), 1.0)]
        wlab, center_w = f"{w}（{cats[1]} = 1）", False
    else:
        wv = fr[w].astype(float).to_numpy()
        mu, sd = wv.mean(), wv.std(ddof=1)
        points = [("低（«M» − 1«SD»）", mu - sd), ("中（«M»）", mu), ("高（«M» + 1«SD»）", mu + sd)]
        wlab, center_w = w, True
    C, clabels, cnotes = ctx.design(covs, fr)
    r = sc.moderated_mediation(xv, mv, yv, wv, C, model, points, center_w, boot, seed)
    stage = f"{x} → {m}" if model == 7 else f"{m} → {y}"
    stage_cn = f"{x}对{m}" if model == 7 else f"{m}对{y}"
    ctx.section(f"有调节的中介：{w}调节{x if model == 7 else m}与{m if model == 7 else y}的关系（模型 {model}）")
    disp = {"X": x, "M": m, "W": wlab, "XW": f"{x} × {w}", "MW": f"{m} × {w}"}
    disp.update({f"C{i}": lab for i, lab in enumerate(clabels)})
    order = ["X", "W", "XW", "M", "MW"] + [f"C{i}" for i in range(len(clabels))]
    mods = [(m, r["model_m"]), (y, r["model_y"])]
    head, head2 = ["预测变量"], [""]
    for nm, _ in mods:
        head += [f"结果变量：{nm}", None, None]
        head2 += ["«B»", "«SE»", "«t»"]
    rows = []
    for key in order:
        row = [disp[key]]
        for _, mod in mods:
            c = next((c for c in mod["coefs"] if c["name"] == key), None)
            row += [f.num(c["B"], 3) + f.stars(c["p"]), f.num(c["SE"], 3), f.num(c["t"])] if c else ["", "", ""]
        if any(row[1:]):
            rows.append(row)
    rows.append(["«R»²"] + sum(([f.bnum(mod["r2"], 3), "", ""] for _, mod in mods), []))
    rows.append(["«F»"] + sum(([f.num(mod["F"]) + f.stars(mod["p"]), "", ""] for _, mod in mods), []))
    ctr = [x] + ([m] if model == 14 else []) + ([w] if center_w else [])
    rep.table(f"有调节的中介模型的回归分析（PROCESS 模型 {model}）", head, rows, header2=head2,
              note=f"«N» = {r['n']}；{'、'.join(ctr)}已做均值中心化；表中为非标准化系数。"
                   + ("；".join(cnotes) + "。" if cnotes else "") + f.star_note())
    inter_key = "XW" if model == 7 else "MW"
    inter = next(c for c in (r["model_m"] if model == 7 else r["model_y"])["coefs"] if c["name"] == inter_key)
    ch = r["change"]
    rows = [[s["label"], f.num(s["effect"], 3), f.num(s["se"], 3), f.num(s["t"]), f.pcell(s["p"]), f.ci(s["llci"], s["ulci"], 3)]
            for s in r["slopes"]]
    rep.table(f"不同{w}水平下{stage_cn}的简单斜率", [w, "效应值", "«SE»", "«t»", "«p»", "95% CI"], rows)
    rows = [[c["label"], f.num(c["effect"], 3), f.num(c["boot_se"], 3), f.num(c["llci"], 3), f.num(c["ulci"], 3)]
            for c in r["conditional"]]
    ix = r["index"]
    rows.append(["有调节的中介指数", f.num(ix["effect"], 3), f.num(ix["boot_se"], 3), f.num(ix["llci"], 3), f.num(ix["ulci"], 3)])
    rep.table(f"不同{w}水平下{m}的条件间接效应", [w, "间接效应", "Boot «SE»", "Boot CI 下限", "Boot CI 上限"], rows,
              note=f"{boot} 次百分位 Bootstrap 抽样（随机种子 {seed}），95% 置信区间。有调节的中介指数的置信区间不包含 0，"
                   "说明间接效应随调节变量变化（Hayes, 2015）。")
    sig_i = ix["llci"] > 0 or ix["ulci"] < 0
    dr = r["direct"]
    tt = (f"采用 PROCESS 模型 {model} 的方法，以{x}为自变量、{m}为中介变量、{y}为因变量、{w}为调节变量"
          + (f"，控制{'、'.join(covs)}" if covs else "") + f"，检验{w}对中介路径前半段（{x} → {m}）的调节作用。" if model == 7 else
          f"采用 PROCESS 模型 {model} 的方法，以{x}为自变量、{m}为中介变量、{y}为因变量、{w}为调节变量"
          + (f"，控制{'、'.join(covs)}" if covs else "") + f"，检验{w}对中介路径后半段（{m} → {y}）的调节作用。")
    tt += (f"{disp[inter_key]}的交互项{'显著' if inter['p'] < 0.05 else '不显著'}（«B» = {f.num(inter['B'], 3)}，«t» = {f.num(inter['t'])}，"
           f"{f.p(inter['p'])}），交互项使{m if model == 7 else y}的解释量增加 {f.num(ch['dr2'] * 100)}%。")
    if inter["p"] < 0.05:
        tt += "简单斜率分析显示，" + "；".join(f"{s['label']}时，{stage_cn}的效应为 {f.num(s['effect'], 3)}（{f.p(s['p'])}）"
                                             for s in r["slopes"]) + "。"
    tt += ("条件间接效应方面，" + "；".join(
        f"{c['label']}时，间接效应为 {f.num(c['effect'], 3)}，95% CI {f.ci(c['llci'], c['ulci'], 3)}"
        + ("" if (c["llci"] > 0 or c["ulci"] < 0) else "（包含 0）") for c in r["conditional"]) + "。")
    tt += (f"有调节的中介指数为 {f.num(ix['effect'], 3)}，95% CI {f.ci(ix['llci'], ix['ulci'], 3)}，"
           + (f"不包含 0，说明{w}调节了{m}的中介作用，有调节的中介效应成立。" if sig_i
              else f"包含 0，说明{w}对{m}中介作用的调节不显著，有调节的中介效应不成立。"))
    tt += f"{x}对{y}的直接效应{'显著' if dr['p'] < 0.05 else '不显著'}（«B» = {f.num(dr['effect'], 3)}，{f.p(dr['p'])}）。"
    rep.para(tt)
    if sig_i != (inter["p"] < 0.05):
        rep.para("交互项的显著性与有调节的中介指数结论不一致时，以有调节的中介指数（Bootstrap 置信区间）为准判断有调节的中介效应，"
                 "交互项只说明该段路径本身是否受调节。", size=10.5)
    ctx.checks.append([f"{x} → {m} → {y}，{w} 调节 {stage}（模型 {model}）", "条件间接效应检验",
                       f"{boot} 次百分位 Bootstrap，种子 {seed}", "Bootstrap 置信区间不要求间接效应服从正态分布"])
    ctx.md.append(f"- PROCESS 模型 {model}，n = {r['n']}；交互项 {disp[inter_key]} B = {inter['B']:.4f}，SE = {inter['SE']:.4f}，"
                  f"t = {inter['t']:.4f}，p = {inter['p']:.4g}；ΔR² = {ch['dr2']:.4f}，F = {ch['F']:.4f}，p = {ch['p']:.4g}")
    for nm, mod in mods:
        ctx.md.append(f"  - 结果变量 {nm}：R² = {mod['r2']:.4f}；" + "，".join(
            f"{disp[c['name']]} B = {c['B']:.4f}（SE = {c['SE']:.4f}，p = {c['p']:.4g}）" for c in mod["coefs"][1:]))
    for s in r["slopes"]:
        ctx.md.append(f"  - 简单斜率 {s['label']}（W = {s['w']:.4f}）：{s['effect']:.4f}，SE = {s['se']:.4f}，p = {s['p']:.4g}")
    for c in r["conditional"]:
        ctx.md.append(f"  - 条件间接效应 {c['label']}（W = {c['w']:.4f}）：{c['effect']:.4f}，Boot SE = {c['boot_se']:.4f}，"
                      f"95% CI [{c['llci']:.4f}, {c['ulci']:.4f}]")
    ctx.md.append(f"- 有调节的中介指数 = {ix['effect']:.4f}，Boot SE = {ix['boot_se']:.4f}，95% CI [{ix['llci']:.4f}, {ix['ulci']:.4f}]；"
                  f"直接效应 = {dr['effect']:.4f}（p = {dr['p']:.4g}）")
    ctx.hyp(a, sig_i, f"有调节的中介指数 95% CI {f.ci(ix['llci'], ix['ulci'], 3)}")
    ctx.done.append(f"有调节的中介（{w}，模型 {model}）")
