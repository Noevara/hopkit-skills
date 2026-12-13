"""Meta 分析：读文献提取表（Excel、csv），算每个研究的效应量，固定 / 随机效应合并，异质性、亚组、逐一剔除、
Egger / Begg 检验，出森林图、漏斗图、Word 报告（方法和结果段初稿）。不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import csv
import math
import platform
import re
import sys
from pathlib import Path

import hk_route as hk

G1 = ("试验组", "实验组", "干预组", "治疗组", "观察组", "暴露组", "病例组", "研究组")
G2 = ("对照组", "控制组", "非暴露组", "安慰剂组")
SUF = {
    "e": ("事件数", "事件", "发生数", "发生例数", "阳性数", "阳性例数", "有效数", "有效例数", "结局数"),
    "n": ("人数", "总数", "例数", "总例数", "总人数", "样本量", "n"),
    "m": ("均数", "均值", "平均数", "平均值", "mean"),
    "sd": ("标准差", "sd"),
}
SINGLE = {
    "study": ("研究", "研究名称", "作者", "第一作者", "文献", "study", "author"),
    "year": ("年份", "发表年份", "year"),
    "sub": ("亚组", "分组", "subgroup", "group"),
    "est": ("效应量", "估计值", "or", "rr", "hr", "md", "smd", "est", "effect"),
    "lo": ("下限", "95%ci下限", "ci下限", "可信区间下限", "置信区间下限", "lower", "lo", "lcl"),
    "hi": ("上限", "95%ci上限", "ci上限", "可信区间上限", "置信区间上限", "upper", "hi", "ucl"),
    "se": ("标准误", "se"),
    "e1": ("e1", "event.e", "events1"), "n1": ("n1", "n.e", "total1"), "e2": ("e2", "event.c", "events2"),
    "n2": ("n2", "n.c", "total2"), "m1": ("m1", "mean.e", "mean1"), "sd1": ("sd1", "sd.e"),
    "m2": ("m2", "mean.c", "mean2"), "sd2": ("sd2", "sd.c"),
}
TEMPLATES = {
    "bin": ["研究", "年份", "试验组事件数", "试验组人数", "对照组事件数", "对照组人数", "亚组"],
    "cont": ["研究", "年份", "试验组均数", "试验组标准差", "试验组人数", "对照组均数", "对照组标准差", "对照组人数", "亚组"],
    "gen": ["研究", "年份", "效应量", "95%CI下限", "95%CI上限", "亚组"],
}
KIND_NAME = {"bin": "二分类（事件数 / 人数）", "cont": "连续变量（均数、标准差）", "gen": "已算好的效应量和可信区间"}
MEASURES = {"bin": ("OR", "RR", "RD"), "cont": ("MD", "SMD"), "gen": ("OR", "RR", "HR", "MD", "SMD", "RD")}
M_CN = {"OR": "比值比（OR）", "RR": "相对危险度（RR）", "HR": "风险比（HR）", "RD": "率差（RD）",
        "MD": "均数差（MD）", "SMD": "标准化均数差（SMD，Hedges' g）"}


def norm(h):
    h = str(h or "").strip().lower()
    h = re.sub(r"[（(][^）)]*[）)]", "", h)
    return re.sub(r"[\s_：:]", "", h)


def colkey(h):
    h = norm(h)
    if not h:
        return None
    for k, names in SINGLE.items():
        if h in names:
            return k
    for g, pre in (("1", G1), ("2", G2)):
        for p in pre:
            if h.startswith(p):
                rest = h[len(p):]
                for k, sufs in SUF.items():
                    if rest in sufs:
                        return k + g
    return None


def read_rows(f):
    suf = f.suffix.lower()
    if suf in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(f, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
    elif suf in (".csv", ".txt", ".tsv"):
        text = hk.read_text(f)
        dialect = "excel-tab" if suf == ".tsv" or ("\t" in text.split("\n", 1)[0]) else "excel"
        rows = list(csv.reader(text.splitlines(), dialect=dialect))
    elif suf == ".xls":
        raise hk.UserError("老的 .xls 读不了，请在 Excel 里另存为 .xlsx 再传")
    else:
        raise hk.UserError(f"{f.name} 不是 Excel（.xlsx）或 csv 文件")
    rows = [r for r in rows if any(str(c).strip() for c in r if c is not None)]
    if len(rows) < 2:
        raise hk.UserError("表里没有数据（第一行是表头，下面每行一个研究）")
    return rows


def num(v, what, row, required=True):
    if v is None or str(v).strip() in ("", "-", "—", "NA", "NR", "na", "nr"):
        if required:
            raise hk.UserError(f"第 {row} 行「{what}」是空的")
        return None
    try:
        return float(str(v).strip().replace("，", ".").replace(",", ""))
    except ValueError:
        raise hk.UserError(f"第 {row} 行「{what}」不是数字：{v}") from None


def load(f):
    rows = read_rows(f)
    head = rows[0]
    cols = {}
    for i, h in enumerate(head):
        k = colkey(h)
        if k and k not in cols:
            cols[k] = i
    if {"e1", "n1", "e2", "n2"} <= cols.keys():
        kind = "bin"
    elif {"m1", "sd1", "n1", "m2", "sd2", "n2"} <= cols.keys():
        kind = "cont"
    elif "est" in cols and ({"lo", "hi"} <= cols.keys() or "se" in cols):
        kind = "gen"
    else:
        raise hk.UserError("认不出表头。表头请照模板写（`template bin|cont|gen` 能生成），现在认出的列："
                           + ("、".join(str(head[i]) for i in cols.values()) or "没有"))
    need = {"bin": ("e1", "n1", "e2", "n2"), "cont": ("m1", "sd1", "n1", "m2", "sd2", "n2"), "gen": ("est",)}[kind]
    out = []
    for j, r in enumerate(rows[1:], start=2):
        r = list(r) + [None] * (len(head) - len(r))
        get = lambda k: r[cols[k]] if k in cols else None  # noqa: E731
        name = str(get("study") or "").strip() or f"研究 {j - 1}"
        yr = get("year")
        if yr not in (None, ""):
            yr = str(int(yr)) if isinstance(yr, float) and yr.is_integer() else str(yr).strip()
            if yr not in name:
                name = f"{name} {yr}"
        d = {"name": name, "row": j, "sub": str(get("sub") or "").strip()}
        for k in need:
            d[k] = num(get(k), head[cols[k]], j)
        if kind == "gen":
            d["lo"] = num(get("lo"), "下限", j, False)
            d["hi"] = num(get("hi"), "上限", j, False)
            d["se"] = num(get("se"), "标准误", j, False)
            if d["se"] is None and (d["lo"] is None or d["hi"] is None):
                raise hk.UserError(f"第 {j} 行要有可信区间上下限或标准误")
        if kind in ("bin", "cont"):
            for k in ("n1", "n2"):
                if d[k] <= 0 or not float(d[k]).is_integer():
                    raise hk.UserError(f"第 {j} 行人数要是正整数：{d[k]}")
        out.append(d)
    if len(out) < 2:
        raise hk.UserError("至少要 2 个研究才能合并")
    return kind, out


def compute(kind, data, measure, level):
    import meta_calc as mc
    used, skipped = [], []
    for d in data:
        try:
            if kind == "bin":
                if d["e1"] > d["n1"] or d["e2"] > d["n2"]:
                    raise ValueError("事件数大于人数")
                r = mc.es_bin(int(d["e1"]), int(d["n1"]), int(d["e2"]), int(d["n2"]), measure)
                if r is None:
                    skipped.append((d["name"], "两组都没有事件（或都全部发生），不参与合并"))
                    continue
            elif kind == "cont":
                r = mc.es_cont(d["m1"], d["sd1"], int(d["n1"]), d["m2"], d["sd2"], int(d["n2"]), measure)
            else:
                r = mc.es_gen(d["est"], d.get("lo"), d.get("hi"), d.get("se"), measure, level)
        except ValueError as e:
            raise hk.UserError(f"第 {d['row']} 行（{d['name']}）：{e}") from None
        d["y"], d["v"], d["note"] = r
        used.append(d)
    if len(used) < 2:
        raise hk.UserError("能合并的研究不到 2 个")
    return used, skipped


def back(x, ratio):
    return math.exp(x) if ratio else x


def fmt_p(p):
    if p is None or not math.isfinite(p):
        return "—"
    return "< 0.001" if p < 0.001 else f"= {p:.3f}"


def ci_text(res, ratio):
    return f"{back(res['mu'], ratio):.2f}（95% CI {back(res['lo'], ratio):.2f}～{back(res['hi'], ratio):.2f}）"


def pool_all(used, a, measure, ratio):
    import meta_calc as mc
    y = [d["y"] for d in used]
    v = [d["v"] for d in used]
    mh = [(d["e1"], d["n1"], d["e2"], d["n2"]) for d in used] if a.kind == "bin" else None
    kw = dict(tau=a.tau, hk=a.hk, level=a.level, mh_rows=mh, measure=measure)
    return mc.pool(y, v, "fixed", **kw), mc.pool(y, v, "random", **kw)


def cmd_run(a):
    import meta_calc as mc
    f = hk.need_file(a.file)
    kind, data = load(f)
    a.kind = kind
    measure = (a.measure or {"bin": "OR", "cont": "MD", "gen": ""}[kind]).upper()
    if not measure:
        raise hk.UserError("表里是已算好的效应量，请用 --measure 说明是哪种：OR、RR、HR、MD、SMD、RD")
    if measure not in MEASURES[kind]:
        raise hk.UserError(f"{KIND_NAME[kind]}的数据只能算 {'、'.join(MEASURES[kind])}")
    ratio = measure in mc.RATIO
    used, skipped = compute(kind, data, measure, a.level)
    fx, rd = pool_all(used, a, measure, ratio)
    main = rd if a.model == "random" else fx
    k = len(used)

    print(f"数据：{KIND_NAME[kind]}，{len(data)} 个研究" + (f"，{len(skipped)} 个不参与合并" if skipped else ""))
    for n, why in skipped:
        print(f"  ⚠ {n}：{why}")
    for d in used:
        if d["note"]:
            print(f"  · {d['name']}：{d['note']}")
    print(f"效应量：{M_CN[measure]}")
    print(f"\n异质性：Q = {fx['Q']:.2f}，df = {fx['df']}，P {fmt_p(fx['pQ'])}，I² = {fx['I2']:.1%}，τ² = {rd['tau2']:.4f}（{a.tau}）")
    print(f"固定效应（{'Mantel-Haenszel' if fx['method'] == 'MH' else '倒方差'}）：{measure} = {ci_text(fx, ratio)}，P {fmt_p(fx['p'])}")
    print(f"随机效应（{a.tau}{'，Hartung-Knapp 校正' if a.hk else ''}）：{measure} = {ci_text(rd, ratio)}，P {fmt_p(rd['p'])}")
    if rd["pi"]:
        print(f"预测区间（随机效应）：{back(rd['pi'][0], ratio):.2f}～{back(rd['pi'][1], ratio):.2f}")
    print(f"报告里用：{'随机' if a.model == 'random' else '固定'}效应模型")

    subs = {}
    sub_test = None
    names = [d["sub"] for d in used]
    if any(names):
        groups = list(dict.fromkeys(n or "（未分组）" for n in names))
        if len(groups) >= 2:
            print("\n亚组：")
            for g in groups:
                ds = [d for d in used if (d["sub"] or "（未分组）") == g]
                y, v = [d["y"] for d in ds], [d["v"] for d in ds]
                mh = [(d["e1"], d["n1"], d["e2"], d["n2"]) for d in ds] if kind == "bin" else None
                r = mc.pool(y, v, a.model, tau=a.tau, hk=a.hk and len(ds) > 1, level=a.level, mh_rows=mh, measure=measure)
                subs[g] = (ds, r)
                print(f"  {g}（{len(ds)} 个）：{measure} = {ci_text(r, ratio)}，I² = {r['I2']:.0%}")
            sub_test = mc.subgroup_test({g: r for g, (_, r) in subs.items()})
            print(f"  亚组间差异：Q = {sub_test[0]:.2f}，df = {sub_test[1]}，P {fmt_p(sub_test[2])}")

    loo = []
    if k >= 3:
        for i, d in enumerate(used):
            rest = used[:i] + used[i + 1:]
            mh = [(x["e1"], x["n1"], x["e2"], x["n2"]) for x in rest] if kind == "bin" else None
            r = mc.pool([x["y"] for x in rest], [x["v"] for x in rest], a.model, tau=a.tau, hk=a.hk,
                        level=a.level, mh_rows=mh, measure=measure)
            loo.append((d["name"], r))
        lo_ = min(back(r["mu"], ratio) for _, r in loo)
        hi_ = max(back(r["mu"], ratio) for _, r in loo)
        flip = [n for n, r in loo if (r["p"] < 0.05) != (main["p"] < 0.05)]
        print(f"\n逐一剔除：合并 {measure} 在 {lo_:.2f}～{hi_:.2f} 之间"
              + (f"；剔除 {'、'.join(flip)} 后显著性改变" if flip else "；显著性都没有改变"))

    y, v = [d["y"] for d in used], [d["v"] for d in used]
    eg = mc.egger(y, v) if k >= 3 else None
    bg = mc.begg(y, v) if k >= 3 else None
    if eg:
        warn = "" if k >= 10 else "（研究不到 10 个，检验效能低，只作参考）"
        print(f"\n发表偏倚：Egger 截距 = {eg['b0']:.2f}，t = {eg['t']:.2f}，P {fmt_p(eg['p'])}；"
              f"Begg Kendall τ = {bg['tau']:.2f}，P {fmt_p(bg['p'])}{warn}")

    out = Path(a.out).expanduser() if a.out else f.parent / f"{f.stem}_Meta分析"
    out.mkdir(parents=True, exist_ok=True)
    R = dict(kind=kind, measure=measure, ratio=ratio, used=used, skipped=skipped, fx=fx, rd=rd, main=main,
             subs=subs, sub_test=sub_test, loo=loo, egger=eg, begg=bg, file=f)
    import meta_report as mr
    files = mr.write_all(out, R, a)
    print(f"\n写好了（{out}）：")
    for x in files:
        print(f"  {x.name}")
    return 0


def cmd_template(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "数据"
    ws.append(TEMPLATES[a.kind])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E8F0EA")
    for i, h in enumerate(TEMPLATES[a.kind], start=1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = max(10, len(h) * 2 + 2)
    n = wb.create_sheet("说明")
    tips = {
        "bin": ["每行一个研究。试验组事件数：发生结局的人数；试验组人数：这一组的总人数。对照组同理。",
                "事件是「好」的结局（有效、治愈）时，OR、RR 大于 1 利于试验组；是「坏」的结局（死亡、复发）时小于 1 利于试验组。"],
        "cont": ["每行一个研究。均数、标准差、人数分组填。",
                 "只有中位数和四分位数的，用 `median` 命令先换成均数和标准差；有多个试验组要合成一组的，用 `combine`。",
                 "各研究用同一个量表就用 MD，量表不同（比如不同的焦虑量表）用 SMD。"],
        "gen": ["每行一个研究，填文中报告的效应量（OR、RR、HR 填原值，不要取对数）和 95% 可信区间；没有区间有标准误的，加一列「标准误」。",
                "OR、RR、HR 的标准误要是对数尺度的。运行时用 --measure 说明是哪种效应量。"],
    }[a.kind]
    for t in tips + ["亚组一列可以不填；填了就按亚组分别合并，并检验亚组间差异。", "第一行表头不要改；可以在后面加别的列（比如质量评分），会被忽略。"]:
        n.append([t])
    n.column_dimensions["A"].width = 120
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    f = hk.new_path(out / f"Meta分析数据模板_{a.kind}.xlsx")
    wb.save(f)
    print(f"写好了：{f}\n照「数据」页的表头填，每行一个研究；「说明」页有填法。")
    return 0


def cmd_median(a):
    import meta_calc as mc
    try:
        m, sd, how = mc.median_to_mean(a.n, a.median, a.q1, a.q3, a.min, a.max)
    except ValueError as e:
        raise hk.UserError(str(e)) from None
    print(f"估计的均数 = {m:.3f}，标准差 = {sd:.3f}")
    print(f"用的公式：{how}")
    print("方法部分可以写：中位数和四分位数（或极差）按 Luo 等（2018）和 Wan 等（2014）的方法换算成均数和标准差。"
          "数据偏态明显时换算误差大，可以在敏感性分析里去掉这些研究看看。")
    return 0


def cmd_combine(a):
    import meta_calc as mc
    n, m, sd = mc.combine_groups(a.n1, a.m1, a.sd1, a.n2, a.m2, a.sd2)
    print(f"合成后：人数 = {n:g}，均数 = {m:.3f}，标准差 = {sd:.3f}（Cochrane 手册的合并公式）")
    return 0


def doctor():
    import meta_plot
    print(f"Python {platform.python_version()}（{platform.system()}）")
    import docx  # noqa: F401
    import matplotlib
    import openpyxl  # noqa: F401
    import scipy
    print(f"scipy {scipy.__version__}，matplotlib {matplotlib.__version__}，Word、Excel 组件：有")
    print("中文字体：" + (meta_plot.font_name() or "没找到（图里的中文可能显示成方框，不影响计算）"))
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="meta.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("run", help="做 Meta 分析")
    c.add_argument("file")
    c.add_argument("--measure", type=str.upper, choices=("OR", "RR", "HR", "RD", "MD", "SMD"))
    c.add_argument("--model", choices=("random", "fixed"), default="random")
    c.add_argument("--tau", type=str.upper, choices=("REML", "DL"), default="REML")
    c.add_argument("--hk", action="store_true")
    c.add_argument("--level", type=float, default=0.95)
    c.add_argument("--left", default="")
    c.add_argument("--right", default="")
    c.add_argument("--title", default="")
    c.add_argument("--en", action="store_true")
    c.add_argument("--out")
    c = s.add_parser("template", help="生成数据模板")
    c.add_argument("kind", choices=("bin", "cont", "gen"))
    c.add_argument("--out")
    c = s.add_parser("median", help="中位数、四分位数换均数和标准差")
    c.add_argument("--n", type=int, required=True)
    c.add_argument("--median", type=float, required=True)
    for k in ("q1", "q3", "min", "max"):
        c.add_argument("--" + k, type=float)
    c = s.add_parser("combine", help="两个组合成一组（均数、标准差）")
    for k in ("n1", "m1", "sd1", "n2", "m2", "sd2"):
        c.add_argument("--" + k, type=float, required=True)

    def run(a):
        if not 0.5 < a.level < 1:
            raise hk.UserError("--level 写 0.95 这样的小数")
        return cmd_run(a)
    return hk.run(p, {"run": run, "template": cmd_template, "median": cmd_median, "combine": cmd_combine}, argv)


if __name__ == "__main__":
    sys.exit(main())
