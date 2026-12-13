"""作图记录：数据来源、剔除、每组统计量、检验结果、检查结果、图注草稿。"""
import numpy as np

ERR_ZH = {"sd": "标准差（SD）", "sem": "标准误（SEM）", "ci95": "95% 置信区间", "none": ""}
ERR_EN = {"sd": "s.d.", "sem": "s.e.m.", "ci95": "95% confidence interval", "none": ""}
TEST_ZH = {"welch": "Welch t 检验（双侧）", "t": "Student t 检验（双侧）", "mannwhitney": "Mann–Whitney U 检验（双侧）"}
TEST_EN = {"welch": "two-sided Welch's t-test", "t": "two-sided Student's t-test",
           "mannwhitney": "two-sided Mann–Whitney U test"}
CORR_ZH = {"holm": "，Holm 法校正多重比较", "bonferroni": "，Bonferroni 法校正多重比较", "none": ""}
CORR_EN = {"holm": " with Holm correction", "bonferroni": " with Bonferroni correction", "none": ""}


SUP = str.maketrans("0123456789-+", "⁰¹²³⁴⁵⁶⁷⁸⁹⁻⁺")
SUB = str.maketrans("0123456789", "₀₁₂₃₄₅₆₇₈₉")


def plain(s):
    """把坐标轴标题里的公式写法换成普通文字，用在图注里。"""
    import re
    s = str(s or "")
    s = re.sub(r"\^\{?([-+0-9]+)\}?", lambda m: m.group(1).translate(SUP), s)
    s = re.sub(r"_\{?([0-9]+)\}?", lambda m: m.group(1).translate(SUB), s)
    s = s.replace("\\theta", "θ").replace("\\mu", "μ").replace("\\lambda", "λ").replace("\\mathrm", "")
    return s.replace("$", "").replace("{", "").replace("}", "")


def g(v, d=4):
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return "—"
    return f"{v:.{d}g}"


def pfmt(p):
    return "< 0.0001" if p < 1e-4 else f"{p:.4f}"


def _n_text(groups, zh=True):
    ns = sorted({st["n"] for st in groups.values()})
    if not ns:
        return ""
    if len(ns) == 1:
        return f"每组 n = {ns[0]}" if zh else f"n = {ns[0]} per group"
    return f"n = {ns[0]}–{ns[-1]}" + ("（各组见作图记录）" if zh else "")


def caption(p, zh=True):
    t = p.get("type")
    lab = p.get("label", "")
    head = (f"（{lab.strip('()')}）" if zh else f"({lab.strip('()')}) ") if lab else ""
    s = []
    if t == "bar":
        e = p.get("error", "sd")
        if zh:
            s.append(f"{plain(p.get('ylabel') or p.get('y'))}：柱高为均值" + (f"，误差线为{ERR_ZH.get(e, e)}" if ERR_ZH.get(e, e) else "")
                     + ("，圆点为单个样本" if p.get("points_shown") else "") + f"；{_n_text(p['groups'])}")
        else:
            s.append(f"{plain(p.get('ylabel') or p.get('y'))}. Bars show mean" + (f" ± {ERR_EN.get(e, e)}" if ERR_EN.get(e, e) else "")
                     + ("; dots are individual samples" if p.get("points_shown") else "") + f"; {_n_text(p['groups'], False)}")
    elif t in ("box", "violin"):
        if zh:
            s.append((f"{plain(p.get('ylabel') or p.get('y'))}：" +
                      ("箱体为上下四分位数，中线为中位数，须延伸至 1.5 倍四分位距以内的最值" if t == "box"
                       else "轮廓为核密度估计，黑条为上下四分位数，白点为中位数"))
                     + ("，圆点为单个样本" if p.get("points_shown") else "") + f"；{_n_text(p['groups'])}")
        else:
            s.append((f"{plain(p.get('ylabel') or p.get('y'))}. " +
                      ("Boxes show the interquartile range with the median line; whiskers extend to 1.5 × IQR"
                       if t == "box" else "Violins show kernel density; bars, interquartile range; white dots, median"))
                     + ("; dots are individual samples" if p.get("points_shown") else "") + f"; {_n_text(p['groups'], False)}")
    elif t == "scatter":
        for k, f in (p.get("fits") or {}).items():
            who = "" if k == "全部" else f"{k}："
            if zh:
                s.append(f"{who}实线为{'线性' if 'b' in f and 'c' not in f else '二次'}拟合"
                         + ("，阴影为 95% 置信带" if "c" not in f else "") + f"（R² = {f['r2']:.3f}，n = {f['n']}）")
            else:
                s.append(f"{who}solid line, {'linear' if 'c' not in f else 'quadratic'} fit"
                         + (" with 95% confidence band" if "c" not in f else "") + f" (R² = {f['r2']:.3f}, n = {f['n']})")
    elif t == "line":
        ser = p.get("series") or {}
        xl, yl = plain(p.get("xlabel") or p.get("x")), plain(p.get("ylabel") or "")
        if yl:
            s.append(f"{yl} 随 {xl} 的变化" if zh else f"{yl} versus {xl}")
        reps = [v["replicates"] for v in ser.values() if v["replicates"] != 1]
        e = p.get("error", "sd")
        if reps:
            r = reps[0]
            s.append(f"曲线为 n = {r} 次重复的均值，{'阴影' if p.get('error_style', 'band') == 'band' else '误差线'}为{ERR_ZH.get(e, e)}"
                     if zh else f"lines show mean of n = {r} replicates; shading, {ERR_EN.get(e, e)}")
        if p.get("normalize") == "max":
            s.append("各曲线按自身最大值归一化" if zh else "each curve normalized to its maximum")
        elif p.get("normalize") == "first":
            s.append("各曲线按第一个点归一化" if zh else "each curve normalized to its first point")
        if p.get("offset_step"):
            s.append("为便于比较纵向平移" if zh else "curves offset vertically for clarity")
    elif t == "heatmap":
        cb = p.get("colorbar") or ""
        s.append(f"颜色和数字为{cb or '各格的数值'}" if zh else f"colour and numbers show {cb or 'cell values'}")
    elif t == "hist":
        s.append(f"直方图，{p.get('bins')} 个区间" if zh else f"histogram with {p.get('bins')} bins")
    c = p.get("compare")
    if c:
        if zh:
            s.append(f"{TEST_ZH[c['test']]}{CORR_ZH[c['correction']]}"
                     + ("；*P < 0.05，**P < 0.01，***P < 0.001，n.s. 不显著" if c["show"] == "stars" else ""))
        else:
            s.append(f"{TEST_EN[c['test']]}{CORR_EN[c['correction']]}"
                     + ("; *P < 0.05, **P < 0.01, ***P < 0.001; n.s., not significant" if c["show"] == "stars" else ""))
    if p.get("dropped"):
        n = len(p["dropped"])
        s.append(f"已剔除 {n} 个样本（理由见作图记录）" if zh else f"{n} samples excluded (see methods)")
    sep = "；" if zh else "; "
    body = sep.join(x for x in s if x).rstrip("。.")
    if not body:
        return ""
    if not zh:
        body = body[0].upper() + body[1:]
    return head + body + ("。" if zh else ".")


def figure_md(F, rec, checks, outs, name, script, px):
    L = [f"## {name}", ""]
    L.append(f"- 尺寸：{F['width_mm']:g} × {F['height_mm']:g} mm" + (f"（{px[0]} × {px[1]} 像素）" if px else ""))
    L.append("- 文件：" + "、".join(f"`{o.name}`" for o in outs))
    L.append(f"- 绘图脚本：`{script.name}`（改「设置」里的数字后可以单独运行）")
    L.append("- 实际使用的字体：" + "；".join(f"{k} → {v}" for k, v in rec["fonts"].items()))
    L.append("")
    probs = [c for c in checks if c[0] == "问题"]
    tips = [c for c in checks if c[0] == "提醒"]
    L.append("### 出图检查")
    L.append("")
    if not checks:
        L.append("全部通过：尺寸、字号、缺字、坐标范围、标签重叠、图例遮挡、色盲可分辨性均无问题。")
    for lv, pid, msg in probs + tips:
        L.append(f"- **{lv}**（{str(pid).strip('()')}）{msg}")
    L.append("")
    for pid, p in rec["panels"].items():
        lab = p.get("label", pid)
        L += [f"### 子图 {lab}", ""]
        L.append(f"- 数据：`{p.get('file')}`" + (f"｜工作表 {p['sheet']}" if p.get("sheet") else "")
                 + f"，读入 {p.get('rows_read')} 行")
        for w in p.get("where") or []:
            L.append(f"- 筛选：{w}")
        if p.get("dropped"):
            L.append("- 不计入：")
            L += [f"    - {r}：{why}" for r, why in p["dropped"]]
        if p.get("missing"):
            L.append("- 空白或非数字（不画）：")
            L += [f"    - {r}「{c}」：{why}" for r, c, why in p["missing"]]
        if p.get("groups"):
            L += ["", "| 组 | n | 均值 | SD | SEM | 95% CI 半宽 | 中位数 | 最小 | 最大 |", "|---|---|---|---|---|---|---|---|---|"]
            for k, st in p["groups"].items():
                L.append(f"| {k} | {st['n']} | {g(st['mean'])} | {g(st.get('sd'))} | {g(st.get('sem'))} | "
                         f"{g(st.get('ci95'))} | {g(st.get('median'))} | {g(st.get('min'))} | {g(st.get('max'))} |")
        for k, f in (p.get("fits") or {}).items():
            L.append(f"- 拟合（{k}）：{f['model']}，a = {g(f['a'], 6)}，b = {g(f['b'], 6)}"
                     + (f"，c = {g(f['c'], 6)}" if "c" in f else "")
                     + f"，R² = {f['r2']:.4f}" + (f"，r = {f['r']:.4f}，P {'' if f['p'] < 1e-4 else '= '}{pfmt(f['p'])}" if "p" in f else "")
                     + f"，n = {f['n']}")
        for k, s in (p.get("series") or {}).items():
            L.append(f"- 曲线「{k}」：{s['points']} 个点，横轴 {g(s['x_range'][0])}～{g(s['x_range'][1])}，"
                     f"原始纵轴 {g(s['y_range'][0])}～{g(s['y_range'][1])}"
                     + (f"，每点 {s['replicates']} 次重复" if s["replicates"] != 1 else "")
                     + (f"，缩放 ×{g(s['scale'])}" if s["scale"] != 1 else "")
                     + (f"，上移 {g(s['offset'])}" if s["offset"] else ""))
        if p.get("type") == "heatmap" and p.get("matrix") is not None:
            M = p["matrix"]
            L += ["", "| " + str(p.get("y")) + " | " + " | ".join(map(str, M.columns)) + " |",
                  "|---|" + "---|" * len(M.columns)]
            for i, row in M.iterrows():
                L.append(f"| {i} | " + " | ".join(g(v) for v in row) + " |")
        c = p.get("compare")
        if c:
            L += ["", f"检验：{TEST_ZH[c['test']]}{CORR_ZH[c['correction']]}（p 值由脚本计算）", "",
                  "| 比较 | n | 统计量 | 自由度 | P（原始） | P（校正后） | 图上标注 |", "|---|---|---|---|---|---|---|"]
            for r in c["results"]:
                L.append(f"| {r['a']} vs {r['b']} | {r['n_a']} / {r['n_b']} | {r['stat']:.4f} | "
                         f"{g(r['df'])} | {pfmt(r['p'])} | {pfmt(r['p_adj'])} | {plain(r['label'])} |")
        for r in p.get("reflines") or []:
            L.append(f"- 参考线：{'x = ' + g(r['x']) if r['x'] is not None else 'y = ' + g(r['y'])}"
                     + (f"（{r['text']}）" if r.get("text") else ""))
        L.append("")
    L += ["### 图注草稿（请核对后使用）", "",
          "中文：" + " ".join(c for p in rec["panels"].values() if (c := caption(p, True))), "",
          "English: " + " ".join(c for p in rec["panels"].values() if (c := caption(p, False))), ""]
    return L
