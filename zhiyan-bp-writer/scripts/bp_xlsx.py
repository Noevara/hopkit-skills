"""把测算写成 Excel：假设页填数，逐月、年度页全是公式，改假设 Excel 会自己重算。"""
from __future__ import annotations

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L

from bp_model import MONTHS, month_label

IN = PatternFill("solid", fgColor="FFF2CC")
HEAD = PatternFill("solid", fgColor="DDEBF7")
SUM = PatternFill("solid", fgColor="F2F2F2")
B = Font(bold=True)
MONEY = '#,##0;[Red]-#,##0'
PCT = '0.0%'
G = ["初始资金", "社保公积金比例", "营销占收入", "其他占收入", "回款天数", "所得税率", "销量倍数", "单价倍数"]


def _assume(ws, A):
    ws["A1"] = f"{A.get('公司', '')} 财务测算假设（黄色格子可以改，逐月、年度页会自动重算）"
    ws["A1"].font = Font(bold=True, size=13)
    ref = {}
    r = 3
    for k in G:
        v = A.get(k, 1.0)
        ws.cell(r, 1, k)
        c = ws.cell(r, 2, v)
        c.fill = IN
        c.number_format = PCT if k in ("社保公积金比例", "营销占收入", "其他占收入", "所得税率") else MONEY if k == "初始资金" else "0.00"
        ref[k] = f"假设!$B${r}"
        r += 1
    ws.cell(r - 2, 3, "做情景：销量、单价乘以这个倍数（1 = 基准）")

    def table(title, head, rows, fmts):
        nonlocal r
        r += 1
        ws.cell(r, 1, title).font = B
        r += 1
        for j, h in enumerate(head, 1):
            c = ws.cell(r, j, h)
            c.font, c.fill = B, HEAD
        r += 1
        out = []
        for row in rows:
            for j, (v, f) in enumerate(zip(row, fmts), 1):
                c = ws.cell(r, j, v)
                if j > 1:
                    c.fill = IN
                c.number_format = f
            out.append(r)
            r += 1
        return out
    ref["收入"] = table("收入", ["名称", "单价", "首月销量", "月增长", "开始月", "直接支出占比"],
                      [[p["名称"], p["单价"], p["首月销量"], p["月增长"], p["开始月"], p["直接支出占比"]] for p in A["收入"]],
                      ["@", MONEY, "#,##0.0", PCT, "0", PCT])
    ref["人员"] = table("人员（月薪是税前工资，另加社保公积金比例）", ["岗位", "月薪", "第1年人数", "第2年人数", "第3年人数"],
                      [[p["岗位"], p["月薪"], *p["人数"]] for p in A["人员"]], ["@", MONEY, "0.#", "0.#", "0.#"])
    ref["固定支出"] = table("固定支出", ["名称", "每月", "开始月"], [[p["名称"], p["每月"], p["开始月"]] for p in A["固定支出"]],
                        ["@", MONEY, "0"])
    ref["一次性投入"] = table("一次性投入（折旧年 0 = 当月一次算进支出）", ["名称", "金额", "月", "折旧年"],
                         [[p["名称"], p["金额"], p["月"], p["折旧年"]] for p in A["一次性投入"]], ["@", MONEY, "0", "0.#"])
    ref["融资"] = table("融资", ["名称", "金额", "月"], [[p["名称"], p["金额"], p["月"]] for p in A["融资"]], ["@", MONEY, "0"])
    ws.column_dimensions["A"].width = 22
    for c in "BCDEF":
        ws.column_dimensions[c].width = 14
    return ref


def write(path, A, Y, scen, summary):
    wb = Workbook()
    wa = wb.active
    wa.title = "假设"
    ref = _assume(wa, A)
    wm = wb.create_sheet("逐月")
    wy = wb.create_sheet("年度")
    ws = wb.create_sheet("情景")
    wz = wb.create_sheet("摘要")
    wm["A1"], wm["A2"], wm["A3"] = "项目", "第几个月", "第几年"
    for k in range(1, MONTHS + 1):
        c = L(k + 1)
        wm[f"{c}1"] = month_label(A, k)
        wm[f"{c}2"] = k
        wm[f"{c}3"] = f"=INT(({c}$2-1)/12)+1"
    for cell in wm[1]:
        cell.font, cell.fill = B, HEAD
    rows = {}
    nxt = [4]

    def line(name, f, bold=False, fmt=MONEY):
        r = nxt[0]
        nxt[0] += 1
        rows[name] = r
        wm.cell(r, 1, name)
        for k in range(1, MONTHS + 1):
            c = L(k + 1)
            cell = wm.cell(r, k + 1, f(c, k))
            cell.number_format = fmt
            if bold:
                cell.font, cell.fill = B, SUM
        if bold:
            wm.cell(r, 1).font, wm.cell(r, 1).fill = B, SUM
        rows[name] = r
        return r

    def at(name, c):
        return f"{c}{rows[name]}"
    rv = []
    for p, ar in zip(A["收入"], ref["收入"]):
        v = line(f"销量·{p['名称']}", lambda c, k, ar=ar: f"=IF({c}$2>=假设!$E${ar},假设!$C${ar}*{ref['销量倍数']}*(1+假设!$D${ar})^({c}$2-假设!$E${ar}),0)",
                 fmt="#,##0.0")
        rv.append((line(f"收入·{p['名称']}", lambda c, k, v=v, ar=ar: f"={c}{v}*假设!$B${ar}*{ref['单价倍数']}"), ar))
    line("营业收入", lambda c, k: "=" + "+".join(f"{c}{r}" for r, _ in rv), True)
    line("直接支出", lambda c, k: "=" + "+".join(f"{c}{r}*假设!$F${ar}" for r, ar in rv))
    line("贡献额", lambda c, k: f"={at('营业收入', c)}-{at('直接支出', c)}", True)
    ps = [line(f"人员·{p['岗位']}", lambda c, k, ar=ar: f"=假设!$B${ar}*(1+{ref['社保公积金比例']})*CHOOSE({c}$3,假设!$C${ar},假设!$D${ar},假设!$E${ar})")
          for p, ar in zip(A["人员"], ref["人员"])]
    line("人员支出", lambda c, k: "=" + ("+".join(f"{c}{r}" for r in ps) or "0"))
    fs = [line(f"固定·{p['名称']}", lambda c, k, ar=ar: f"=IF({c}$2>=假设!$C${ar},假设!$B${ar},0)")
          for p, ar in zip(A["固定支出"], ref["固定支出"])]
    line("固定支出", lambda c, k: "=" + ("+".join(f"{c}{r}" for r in fs) or "0"))
    line("营销支出", lambda c, k: f"={at('营业收入', c)}*{ref['营销占收入']}")
    line("其他支出", lambda c, k: f"={at('营业收入', c)}*{ref['其他占收入']}")

    def dep(c, ar):
        return (f"IF(假设!$D${ar}=0,IF({c}$2=假设!$C${ar},假设!$B${ar},0),"
                f"IF(AND({c}$2>=假设!$C${ar},{c}$2<假设!$C${ar}+假设!$D${ar}*12),假设!$B${ar}/(假设!$D${ar}*12),0))")
    line("折旧摊销", lambda c, k: "=" + ("+".join(dep(c, ar) for ar in ref["一次性投入"]) or "0"))
    line("经营利润", lambda c, k: f"={at('贡献额', c)}-{at('人员支出', c)}-{at('固定支出', c)}-{at('营销支出', c)}"
                              f"-{at('其他支出', c)}-{at('折旧摊销', c)}", True)
    line("所得税", lambda c, k: f"=IF(MOD({c}$2,12)=0,INDEX(年度!$B$TAX:$D$TAX,{c}$3),0)")
    line("应收账款（月末）", lambda c, k: f"={at('营业收入', c)}*{ref['回款天数']}/30")
    line("经营现金流", lambda c, k: f"={at('经营利润', c)}+{at('折旧摊销', c)}-{at('所得税', c)}-({at('应收账款（月末）', c)}"
                               + (f"-{L(k)}{rows['应收账款（月末）']})" if k > 1 else ")"))
    line("投资现金流", lambda c, k: "=-(" + ("+".join(f"IF({c}$2=假设!$C${ar},假设!$B${ar},0)" for ar in ref["一次性投入"]) or "0") + ")")
    line("融资现金流", lambda c, k: "=" + ("+".join(f"IF({c}$2=假设!$C${ar},假设!$B${ar},0)" for ar in ref["融资"]) or "0"))
    line("月末现金", lambda c, k: (f"={L(k)}{rows['月末现金']}" if k > 1 else f"={ref['初始资金']}")
         + f"+{at('经营现金流', c)}+{at('投资现金流', c)}+{at('融资现金流', c)}", True)
    wm.column_dimensions["A"].width = 20
    wm.freeze_panes = "B4"

    # 年度
    wy["A1"], wy["B1"], wy["C1"], wy["D1"] = "项目", "第1年", "第2年", "第3年"
    for cell in wy[1]:
        cell.font, cell.fill = B, HEAD
    yr = {}
    r = 2
    for name in [n for n in rows if n not in ("所得税", "应收账款（月末）", "月末现金")]:
        wy.cell(r, 1, name)
        mr = rows[name]
        for y in (1, 2, 3):
            a, b = L(2 + (y - 1) * 12), L(13 + (y - 1) * 12)
            wy.cell(r, 1 + y, f"=SUM(逐月!{a}{mr}:{b}{mr})").number_format = "#,##0.0" if name.startswith("销量") else MONEY
        yr[name] = r
        r += 1
    op, loss, tax = yr["经营利润"], r, r + 1
    wy.cell(loss, 1, "可抵亏损（年末）")
    wy.cell(tax, 1, "所得税")
    for y in (1, 2, 3):
        c, pc = L(1 + y), L(y)
        prev = f"{pc}{loss}" if y > 1 else "0"
        wy.cell(loss, 1 + y, f"=MAX(0,{prev}-{c}{op})").number_format = MONEY
        wy.cell(tax, 1 + y, f"=MAX(0,{c}{op}-{prev})*{ref['所得税率']}").number_format = MONEY
    r = tax + 1
    net = r
    for name, f in (("净利润", lambda c: f"={c}{op}-{c}{tax}"),
                    ("年末现金", lambda c: f"=逐月!{L(1 + {'B': 12, 'C': 24, 'D': 36}[c])}{rows['月末现金']}"),
                    ("贡献率（贡献额/收入）", lambda c: f"=IF({c}{yr['营业收入']}=0,0,{c}{yr['贡献额']}/{c}{yr['营业收入']})"),
                    ("净利率", lambda c: f"=IF({c}{yr['营业收入']}=0,0,{c}{net}/{c}{yr['营业收入']})")):
        wy.cell(r, 1, name)
        for c in "BCD":
            wy[f"{c}{r}"] = f(c)
            wy[f"{c}{r}"].number_format = PCT if "率" in name else MONEY
        r += 1
    for rr in (yr["营业收入"], yr["经营利润"], tax + 1):
        for cell in wy[rr]:
            cell.font = B
    wy.column_dimensions["A"].width = 22
    for c in "BCD":
        wy.column_dimensions[c].width = 16
    for row in wm.iter_rows(min_row=rows["所得税"], max_row=rows["所得税"], min_col=2):
        for cell in row:
            cell.value = cell.value.replace("TAX", str(tax))

    # 情景、摘要（静态，改了假设要重新跑）
    ws["A1"] = "情景对比（按跑命令时的假设算好的数，改了假设页要重新跑一遍命令）"
    ws["A1"].font = B
    head = ["情景", "销量倍数", "单价倍数", "第1年收入", "第2年收入", "第3年收入", "第3年净利润", "盈亏平衡月", "最低现金", "不融资时还缺"]
    ws.append([])
    ws.append(head)
    for cell in ws[3]:
        cell.font, cell.fill = B, HEAD
    for s in scen:
        ws.append([s["名称"], s["销量"], s["单价"], *s["Y"]["营业收入"], s["Y"]["净利润"][2],
                   s["m"]["盈亏平衡月"] or "36 个月内没有", s["m"]["最低现金"], s["m"]["不融资时还缺"]])
    for row in ws.iter_rows(min_row=4, min_col=4):
        for cell in row:
            if isinstance(cell.value, float):
                cell.number_format = MONEY
    ws.column_dimensions["A"].width = 10
    for j in range(2, 11):
        ws.column_dimensions[L(j)].width = 15
    wz["A1"] = "摘要（按跑命令时的假设算好的数，改了假设页要重新跑一遍命令）"
    wz["A1"].font = B
    for i, (k, v) in enumerate(summary, 3):
        wz.cell(i, 1, k)
        wz.cell(i, 2, v).alignment = Alignment(wrap_text=True)
    wz.column_dimensions["A"].width = 24
    wz.column_dimensions["B"].width = 70
    wb.move_sheet("摘要", -4)
    wb.active = 0
    wb.save(path)
