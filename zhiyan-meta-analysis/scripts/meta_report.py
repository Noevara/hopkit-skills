"""Meta 分析的输出：森林图、漏斗图、Excel 结果表、Word 报告（方法和结果段初稿）。"""
from __future__ import annotations

import math

import hk_route as hk
import meta_plot as mp


def back(x, ratio):
    return math.exp(x) if ratio else x


def fmt_p(p):
    if p is None or not math.isfinite(p):
        return "—"
    return "< 0.001" if p < 0.001 else f"= {p:.3f}"


def ci(r, ratio, sep="～"):
    return f"{back(r['mu'], ratio):.2f}（95% CI {back(r['lo'], ratio):.2f}{sep}{back(r['hi'], ratio):.2f}）"


def ci_en(r, ratio):
    return f"{back(r['mu'], ratio):.2f} (95% CI {back(r['lo'], ratio):.2f} to {back(r['hi'], ratio):.2f})"


def study_ci(d, ratio, level):
    from scipy import stats
    zc = stats.norm.ppf(1 - (1 - level) / 2)
    se = math.sqrt(d["v"])
    return back(d["y"], ratio), back(d["y"] - zc * se, ratio), back(d["y"] + zc * se, ratio)


def forest_rows(R, a):
    ratio, rows = R["ratio"], []
    het = lambda r: f"I² = {r['I2']:.0%}，P {fmt_p(r['pQ'])}"  # noqa: E731
    model_name = "随机效应" if a.model == "random" else "固定效应"

    def block(ds, res_main, res_other=None):
        for d in ds:
            y, lo, hi = study_ci(d, ratio, a.level)
            rows.append(("study", d["name"], y, lo, hi, d["w"] * 100))
        rows.append(("pool", f"合计（{model_name}）", back(res_main["mu"], ratio), back(res_main["lo"], ratio),
                      back(res_main["hi"], ratio), ""))
        if res_other is not None:
            other = "固定效应" if a.model == "random" else "随机效应"
            rows.append(("pool", f"合计（{other}）", back(res_other["mu"], ratio), back(res_other["lo"], ratio),
                          back(res_other["hi"], ratio), ""))
        if res_main["k"] > 1:
            rows.append(("note", f"异质性：{het(res_main)}" + (f"，τ² = {res_main['tau2']:.3f}" if a.model == "random" else "")))

    main = R["main"]
    for d, w in zip(R["used"], main["w"]):
        d["w"] = float(w)
    if R["subs"]:
        for g, (ds, r) in R["subs"].items():
            for d, w in zip(ds, r["w"]):
                d["w"] = float(w)
            rows.append(("head", g))
            block(ds, r)
            rows.append(("gap",))
        for d, w in zip(R["used"], main["w"]):
            d["w"] = float(w)
        rows.append(("pool", f"总合计（{model_name}）", back(main["mu"], ratio), back(main["lo"], ratio), back(main["hi"], ratio), ""))
        rows.append(("note", f"异质性：{het(main)}；亚组间差异 P {fmt_p(R['sub_test'][2])}"))
    else:
        other = R["fx"] if a.model == "random" else R["rd"]
        block(R["used"], main, other)
    return rows


def write_all(out, R, a):
    files = []
    ratio, m = R["ratio"], R["measure"]
    stem = R["file"].stem
    f1 = hk.new_path(out / f"{stem}_森林图.png")
    mp.forest(f1, forest_rows(R, a), ratio, m, a.left, a.right, a.title)
    files.append(f1)
    f2 = None
    if len(R["used"]) >= 3:
        f2 = hk.new_path(out / f"{stem}_漏斗图.png")
        mp.funnel(f2, [d["y"] for d in R["used"]], [math.sqrt(d["v"]) for d in R["used"]], R["fx"]["mu"], ratio, m,
                  [d["name"] for d in R["used"]], True)
        files.append(f2)
    files.append(excel(out, R, a, stem))
    files.append(word(out, R, a, stem, f1, f2))
    return files


def excel(out, R, a, stem):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    ratio, m = R["ratio"], R["measure"]
    wb = Workbook()
    ws = wb.active
    ws.title = "各研究"
    ws.append(["研究", "亚组", m, "95% CI 下限", "95% CI 上限", "权重（%）", "备注"])
    main = R["main"]
    for d, w in zip(R["used"], main["w"]):
        y, lo, hi = study_ci(d, ratio, a.level)
        ws.append([d["name"], d["sub"], round(y, 4), round(lo, 4), round(hi, 4), round(float(w) * 100, 2), d["note"]])
    for n, why in R["skipped"]:
        ws.append([n, "", None, None, None, None, why])
    s = wb.create_sheet("合并结果")
    s.append(["项目", "结果"])
    for k, r in (("固定效应", R["fx"]), ("随机效应", R["rd"])):
        s.append([f"{k} {m}", round(back(r["mu"], ratio), 4)])
        s.append([f"{k} 95% CI", f"{back(r['lo'], ratio):.4f} ～ {back(r['hi'], ratio):.4f}"])
        s.append([f"{k} P", r["p"]])
    rd = R["rd"]
    s.append(["Q", round(rd["Q"], 4)]); s.append(["df", rd["df"]]); s.append(["异质性 P", rd["pQ"]])
    s.append(["I²（%）", round(rd["I2"] * 100, 1)]); s.append([f"τ²（{a.tau}）", round(rd["tau2"], 6)])
    if rd["pi"]:
        s.append(["预测区间", f"{back(rd['pi'][0], ratio):.4f} ～ {back(rd['pi'][1], ratio):.4f}"])
    if R["egger"]:
        s.append(["Egger 截距", round(R["egger"]["b0"], 4)]); s.append(["Egger P", R["egger"]["p"]])
        s.append(["Begg Kendall τ", round(R["begg"]["tau"], 4)]); s.append(["Begg P", R["begg"]["p"]])
    if R["subs"]:
        g = wb.create_sheet("亚组")
        g.append(["亚组", "研究数", m, "95% CI 下限", "95% CI 上限", "I²（%）", "P"])
        for name, (ds, r) in R["subs"].items():
            g.append([name, len(ds), round(back(r["mu"], ratio), 4), round(back(r["lo"], ratio), 4),
                      round(back(r["hi"], ratio), 4), round(r["I2"] * 100, 1), r["p"]])
        Q, df, p = R["sub_test"]
        g.append(["亚组间差异", None, None, None, None, None, p]); g.append([f"Q = {Q:.3f}，df = {df}"])
    if R["loo"]:
        lo = wb.create_sheet("逐一剔除")
        lo.append(["剔除的研究", m, "95% CI 下限", "95% CI 上限", "I²（%）", "P"])
        for n, r in R["loo"]:
            lo.append([n, round(back(r["mu"], ratio), 4), round(back(r["lo"], ratio), 4), round(back(r["hi"], ratio), 4),
                       round(r["I2"] * 100, 1), r["p"]])
    for sh in wb.worksheets:
        for c in sh[1]:
            c.font = Font(bold=True)
        sh.column_dimensions["A"].width = 24
        for col in "BCDEFG":
            sh.column_dimensions[col].width = 14
    f = hk.new_path(out / f"{stem}_结果表.xlsx")
    wb.save(f)
    return f


M_CN = {"OR": "比值比（OR）", "RR": "相对危险度（RR）", "HR": "风险比（HR）", "RD": "率差（RD）",
        "MD": "均数差（MD）", "SMD": "标准化均数差（SMD，Hedges' g）"}
M_EN = {"OR": "odds ratio (OR)", "RR": "risk ratio (RR)", "HR": "hazard ratio (HR)", "RD": "risk difference (RD)",
        "MD": "mean difference (MD)", "SMD": "standardised mean difference (SMD, Hedges' g)"}


def paragraphs(R, a):
    m, ratio = R["measure"], R["ratio"]
    fx, rd, main = R["fx"], R["rd"], R["main"]
    k = len(R["used"])
    tau = "限制性极大似然法（REML）" if a.tau == "REML" else "DerSimonian-Laird 法"
    fixed_m = "Mantel-Haenszel 法" if fx["method"] == "MH" else "倒方差法"
    meth = (f"二分类结局用{M_CN[m]}" if R["kind"] == "bin" else
            f"连续变量结局用{M_CN[m]}" if R["kind"] == "cont" else f"效应量用{M_CN[m]}") + f"及其 {a.level:.0%} 可信区间（CI）表示。"
    meth += (f"异质性用 Cochran Q 检验和 I² 统计量评价，I² 取 25%、50%、75% 分别表示低、中、高度异质性。"
             f"主要分析用{'随机' if a.model == 'random' else '固定'}效应模型"
             + (f"（研究间方差用{tau}估计{'，并用 Hartung-Knapp 法校正' if a.hk else ''}）" if a.model == "random"
                else f"（{fixed_m}）")
             + f"，同时报告{'固定' if a.model == 'random' else '随机'}效应模型的结果作对照。")
    if R["subs"]:
        meth += "按【亚组变量】做亚组分析，用 Q 检验比较亚组间差异。"
    if R["loo"]:
        meth += "用逐一剔除法做敏感性分析。"
    if R["egger"]:
        meth += "用漏斗图、Egger 回归和 Begg 秩相关检验评价发表偏倚。"
    meth += f"检验水准 α = 0.05（双侧）。统计分析用【软件名称及版本】完成。"

    other = fx if a.model == "random" else rd
    res = (f"共纳入 {k} 项研究" + (f"（另有 {len(R['skipped'])} 项两组均无事件，未纳入合并）" if R["skipped"] else "")
           + f"。异质性检验 Q = {rd['Q']:.2f}，P {fmt_p(rd['pQ'])}，I² = {rd['I2']:.1%}。"
           + f"{'随机' if a.model == 'random' else '固定'}效应模型合并 {m} = {ci(main, ratio)}，P {fmt_p(main['p'])}"
           + f"；{'固定' if a.model == 'random' else '随机'}效应模型 {m} = {ci(other, ratio)}。")
    if rd["pi"] and a.model == "random":
        res += f"95% 预测区间 {back(rd['pi'][0], ratio):.2f}～{back(rd['pi'][1], ratio):.2f}。"
    if R["subs"]:
        parts = [f"{g}（{len(ds)} 项）{m} = {ci(r, ratio)}" for g, (ds, r) in R["subs"].items()]
        res += "亚组分析：" + "；".join(parts) + f"；亚组间差异 P {fmt_p(R['sub_test'][2])}。"
    if R["loo"]:
        vals = [back(r["mu"], ratio) for _, r in R["loo"]]
        flip = [n for n, r in R["loo"] if (r["p"] < 0.05) != (main["p"] < 0.05)]
        res += (f"逐一剔除各研究后，合并 {m} 在 {min(vals):.2f}～{max(vals):.2f} 之间，"
                + (f"剔除 {'、'.join(flip)} 后结果的统计学意义发生改变，结论需谨慎。" if flip else "结果的统计学意义没有改变，结果较稳定。"))
    if R["egger"]:
        eg, bg = R["egger"], R["begg"]
        res += f"Egger 检验 P {fmt_p(eg['p'])}，Begg 检验 P {fmt_p(bg['p'])}"
        res += ("，提示可能存在发表偏倚" if eg["p"] < 0.1 else "，未发现明显的发表偏倚")
        res += ("（纳入研究少于 10 项，检验效能有限）。" if k < 10 else "。")

    en = (f"Effects were expressed as {M_EN[m]} with {a.level:.0%} confidence intervals (CI). Heterogeneity was assessed "
          f"with Cochran's Q test and the I² statistic. A {'random' if a.model == 'random' else 'fixed'}-effects model was used "
          + (f"(between-study variance estimated by {'restricted maximum likelihood' if a.tau == 'REML' else 'the DerSimonian-Laird method'}"
             f"{', with the Hartung-Knapp adjustment' if a.hk else ''}). " if a.model == "random"
             else f"({'Mantel-Haenszel' if fx['method'] == 'MH' else 'inverse-variance'} method). ")
          + f"A total of {k} studies were included. Heterogeneity: Q = {rd['Q']:.2f}, P {fmt_p(rd['pQ'])}, I² = {rd['I2']:.1%}. "
          f"The pooled {m} was {ci_en(main, ratio)}, P {fmt_p(main['p'])}.")
    if R["egger"]:
        en += f" Egger's test P {fmt_p(R['egger']['p'])}; Begg's test P {fmt_p(R['begg']['p'])}."
    return meth, res, en


def word(out, R, a, stem, f1, f2):
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    ratio, m = R["ratio"], R["measure"]
    d = Document()
    stl = d.styles["Normal"]
    stl.font.name = "Times New Roman"
    stl.font.size = Pt(10.5)
    stl.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    d.add_heading("Meta 分析结果", level=1)
    d.add_paragraph(f"数据文件：{R['file'].name}；效应量：{M_CN[m]}；纳入合并 {len(R['used'])} 项研究。")
    t = d.add_table(rows=1, cols=5)
    t.style = "Table Grid"
    for c, h in zip(t.rows[0].cells, ("研究", "亚组", f"{m}（95% CI）", "权重", "备注")):
        c.text = h
    for x, w in zip(R["used"], R["main"]["w"]):
        y, lo, hi = study_ci(x, ratio, a.level)
        r = t.add_row().cells
        r[0].text, r[1].text = x["name"], x["sub"]
        r[2].text, r[3].text, r[4].text = f"{y:.2f}（{lo:.2f}～{hi:.2f}）", f"{float(w) * 100:.1f}%", x["note"]
    for n, why in R["skipped"]:
        r = t.add_row().cells
        r[0].text, r[4].text = n, why
    for row in t.rows:
        for c, w in zip(row.cells, (4.2, 2.4, 4.6, 1.6, 3.6)):
            c.width = Cm(w)
    meth, res, en = paragraphs(R, a)
    d.add_heading("统计方法（初稿）", level=2)
    d.add_paragraph(meth)
    d.add_heading("结果（初稿）", level=2)
    d.add_paragraph(res)
    if a.en:
        d.add_heading("Methods and results (draft)", level=2)
        d.add_paragraph(en)
    d.add_heading("森林图", level=2)
    d.add_picture(str(f1), width=Cm(16))
    if f2:
        d.add_heading("漏斗图", level=2)
        d.add_picture(str(f2), width=Cm(12))
    d.add_paragraph("说明：数据请按原文逐项核对（提取错误是 Meta 分析最常见的问题）；文献检索、筛选、质量评价（如 Cochrane 偏倚风险、"
                    "NOS 量表）和 GRADE 证据分级要另外做并写进论文。【】里的内容请自己填。本报告由程序计算，"
                    "投稿前建议用 RevMan、R（meta 包）或 Stata 复核一遍。")
    f = hk.new_path(out / f"{stem}_Meta分析报告.docx")
    d.save(f)
    return f
