"""预算明细核算：每行金额 = 单价 × 数量、科目小计、总额与申请金额、指南里写明的比例和上限；生成带公式的预算表.xlsx 和预算说明.docx 框架。

科目名称、顺序全部沿用用户的预算明细；不编单价、不补测算依据。
"""
from __future__ import annotations

import csv
import re
from pathlib import Path

from docxlib import UserError
from guidelines import budget_limits

OK, FAIL, WARN, MANUAL = "✓", "✗", "⚠", "需人工确认"
TODO = "【待填写】"
CHECK = "【待核对】"

ALIASES = {
    "subject": r"(?:预算|支出|费用|开支|经费)?科目(?:名称)?|费用类别|类别",
    "item": r"事项|明细|支出内容|开支内容|内容|名称|用途|支出事项|开支事项|明细事项",
    "price": r"单价",
    "qty": r"数量|次数|人次|人数|人月|台套数?|件数|天数",
    "amount": r"金额|预算金额|预算数|经费|申请金额|合计金额|预算",
    "basis": r"测算依据|测算说明|计算依据|依据|测算|说明|备注",
}
SUM_WORDS = re.compile(r"小计|合计|总计|总额")


def _is_sum(cell: str) -> bool:
    """「小计」「设备费小计」「合计」「总计」这类汇总行。"""
    return bool(re.fullmatch(r".{0,12}?(?:小计|合计|总计|总额)[:：]?", cell.strip()))


def _num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "")
    s = re.sub(r"(?:万元|元|万)$", "", s)
    if not s or s in ("-", "—", "/"):
        return None
    try:
        return float(s)
    except ValueError:
        return "bad"


def _unit(header: str) -> str | None:
    if "万元" in header or re.search(r"[（(]\s*万\s*[）)]", header):
        return "万元"
    if "元" in header:
        return "元"
    return None


def _match_header(row: list) -> dict | None:
    cols = {}
    for j, v in enumerate(row):
        h = re.sub(r"\s", "", str(v or ""))
        if not h:
            continue
        bare = re.sub(r"[（(][^）)]*[）)]", "", h)
        for key, pat in ALIASES.items():
            if key in cols:
                continue
            if re.fullmatch(f"(?:{pat})", bare) or (key in ("price", "basis") and re.search(pat, bare)):
                cols[key] = (j, h)
                break
    if "subject" in cols and "amount" in cols:
        return cols
    return None


def read_rows(path: Path) -> tuple[list[list], str]:
    suf = path.suffix.lower()
    if suf == ".xls":
        raise UserError("预算明细是旧版 .xls，请在 Excel / WPS 里另存为 .xlsx，或另存为 CSV")
    if suf == ".csv":
        for enc in ("utf-8-sig", "gbk"):
            try:
                with path.open(encoding=enc, newline="") as f:
                    return [list(r) for r in csv.reader(f)], "CSV"
            except UnicodeDecodeError:
                continue
        raise UserError("CSV 编码无法识别，请另存为 UTF-8 编码的 CSV")
    if suf in (".xlsx", ".xlsm"):
        try:
            import openpyxl
        except ImportError as e:  # pragma: no cover
            raise UserError("缺少 openpyxl。请用技能命令运行（会自动准备环境）") from e
        try:
            wb = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
        except Exception as e:
            raise UserError(f"无法读取 {path.name}：{e}。请确认是 .xlsx，且没有加密") from e
        for ws in wb.worksheets:
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            if any(_match_header(r) for r in rows[:15]):
                return rows, f"工作表「{ws.title}」"
        raise UserError("预算明细里没有找到表头。第一行（或前几行）需要有「科目」和「金额」两列，"
                        "最好还有「事项」「单价」「数量」「测算依据」，格式见技能里的 assets/budget_example.csv")
    raise UserError(f"预算明细请用 .xlsx 或 .csv（现在是 {suf or '无扩展名'}）")


def parse(path: Path) -> dict:
    rows, where = read_rows(path)
    hdr_i, cols = next(((i, c) for i, r in enumerate(rows[:15]) if (c := _match_header(r))), (None, None))
    if cols is None:
        raise UserError("预算明细里没有找到表头。需要有「科目」和「金额」两列，格式见技能里的 assets/budget_example.csv")
    amt_unit = _unit(cols["amount"][1])
    price_unit = _unit(cols["price"][1]) if "price" in cols else None
    get = lambda r, k: (r[cols[k][0]] if k in cols and cols[k][0] < len(r) else None)
    items, stated_sub, stated_total, notes = [], {}, None, []
    cur = None
    for i, r in enumerate(rows[hdr_i + 1:], start=hdr_i + 2):
        if not any(str(x).strip() for x in r if x is not None):
            continue
        subj = str(get(r, "subject") or "").strip()
        item = str(get(r, "item") or "").strip()
        amount = _num(get(r, "amount"))
        s_sum, i_sum = _is_sum(subj), _is_sum(item)
        if s_sum or i_sum:
            amount = None if amount == "bad" else amount
            owner = subj if subj and not s_sum else cur
            if "小计" in subj + item and owner:
                stated_sub[owner] = (i, amount)
            elif i_sum and subj and not s_sum:
                stated_sub[subj] = (i, amount)  # 某科目下一行写「合计」
            else:
                stated_total = (i, amount)
            continue
        if subj:
            cur = subj
        if not cur:
            notes.append(f"第 {i} 行没有科目，已跳过")
            continue
        price, qty = _num(get(r, "price")), _num(get(r, "qty"))
        if not item and amount is None and price is None and qty is None:
            continue  # 只有科目名的分组行，或表下方的备注行
        basis = str(get(r, "basis") or "").strip()
        bad = [n for n, v in (("单价", price), ("数量", qty), ("金额", amount)) if v == "bad"]
        items.append({"row": i, "subject": cur, "item": item, "price": None if price == "bad" else price,
                      "qty": None if qty == "bad" else qty, "amount": None if amount == "bad" else amount,
                      "basis": basis, "bad": bad})
    if not items:
        raise UserError("预算明细里没有读到任何一行支出（表头下面是空的？）")
    return {"path": path, "where": where, "items": items, "stated_sub": stated_sub, "stated_total": stated_total,
            "amt_unit": amt_unit, "price_unit": price_unit, "notes": notes, "cols": cols}


def fmt(x: float | None, unit: str | None) -> str:
    if x is None:
        return "—"
    if unit == "元":
        s = f"{x:,.2f}"
    else:
        s = f"{x:,.4f}"
    s = s.rstrip("0").rstrip(".") if "." in s else s
    return s


def analyze(b: dict, total: float | None, gtext: str | None) -> dict:
    unit = b["amt_unit"]
    conv = 1.0
    if b["price_unit"] == "元" and unit == "万元":
        conv = 1 / 10000
    elif b["price_unit"] == "万元" and unit == "元":
        conv = 10000
    tol = 0.00005 if unit == "万元" else 0.005
    order, sub_calc, sub_orig = [], {}, {}
    for it in b["items"]:
        s = it["subject"]
        if s not in order:
            order.append(s)
        if it["price"] is not None and it["qty"] is not None:
            it["calc"] = round(it["price"] * it["qty"] * conv, 6)
            if it["amount"] is None:
                it["status"] = "amount_missing"
            elif abs(it["calc"] - it["amount"]) > tol:
                it["status"] = "wrong"
            else:
                it["status"] = "ok"
        else:
            it["calc"] = it["amount"]
            it["status"] = "no_formula" if it["amount"] is not None else "empty"
        it["use"] = it["calc"] if it["calc"] is not None else 0.0
        sub_calc[s] = round(sub_calc.get(s, 0.0) + it["use"], 6)
        sub_orig[s] = round(sub_orig.get(s, 0.0) + (it["amount"] or 0.0), 6)
    total_calc = round(sum(sub_calc.values()), 6)
    total_orig = round(sum(sub_orig.values()), 6)
    direct = round(sum(v for k, v in sub_calc.items() if "间接" not in k), 6)
    limits, unmatched = budget_limits(gtext, order) if gtext else ([], [])
    checks = []
    for lim in limits:
        subj = lim["subject"]
        conv_l = 1.0
        if lim["kind"] == "amount":
            lu = lim["unit"]
            conv_l = 1 / 10000 if (lu == "元" and unit == "万元") else (10000 if (lu == "万元" and unit == "元") else 1.0)
            cap = round(lim["n"] * conv_l, 6)
            actual = total_calc if subj == "__total__" else sub_calc.get(subj, 0.0)
            checks.append({**lim, "cap": cap, "actual": actual, "over": actual > cap + tol})
        else:
            base = lim["base"]
            if base is None:
                checks.append({**lim, "base_val": None, "actual": sub_calc.get(subj, 0.0), "over": None})
                continue
            if base == "direct":
                bv, bl = direct, "直接费用（科目名不含「间接」的各科目合计）"
            elif base == "total":
                bv, bl = (total if total is not None else total_calc), ("申请金额" if total is not None else "预算合计")
            else:
                bv, bl = sub_calc.get(base[1], 0.0), base[1]
            act = sub_calc.get(subj, 0.0)
            ratio = act / bv if bv else None
            checks.append({**lim, "base_val": bv, "base_label": bl, "actual": act, "ratio": ratio,
                           "over": (ratio is not None and ratio * 100 > lim["n"] + 1e-9)})
    not_in_guide = []
    if gtext:
        flat = re.sub(r"\s", "", gtext)
        not_in_guide = [s for s in order if re.sub(r"\s", "", s) not in flat]
    return {"b": b, "unit": unit, "order": order, "sub_calc": sub_calc, "sub_orig": sub_orig,
            "total_calc": total_calc, "total_orig": total_orig, "direct": direct, "total": total, "tol": tol,
            "checks": checks, "unmatched": unmatched, "not_in_guide": not_in_guide, "conv": conv,
            "has_guide": bool(gtext)}


def findings(a: dict) -> list[tuple[str, str]]:
    """[(级别, 说明)]，级别为 ✗ / ⚠ / 需人工确认。"""
    u = a["unit"] or ""
    f = []
    for it in a["b"]["items"]:
        name = f"第 {it['row']} 行「{it['subject']}{('·' + it['item']) if it['item'] else ''}」"
        if it["bad"]:
            f.append((FAIL, f"预算 {name}的{'、'.join(it['bad'])}不是数字，请改成纯数字（单位写在表头里）"))
        if it["status"] == "wrong":
            f.append((FAIL, f"预算 {name}：单价 {fmt(it['price'], a['b']['price_unit'] or u)} × 数量 {fmt(it['qty'], None)} "
                            f"= {fmt(it['calc'], u)} {u}，表里填的是 {fmt(it['amount'], u)} {u}"))
        elif it["status"] == "amount_missing":
            f.append((WARN, f"预算 {name}金额空着，已按单价 × 数量计为 {fmt(it['calc'], u)} {u}，请在原表里补上"))
        elif it["status"] == "no_formula" and not it["bad"]:
            f.append((MANUAL, f"预算 {name}没有填单价或数量，金额 {fmt(it['amount'], u)} {u} 没法核算；"
                              "如果这一项按比例或定额计算，请在测算依据里写清楚算法"))
        elif it["status"] == "empty":
            f.append((WARN, f"预算 {name}单价、数量、金额都没填"))
        if not it["basis"]:
            f.append((WARN, f"预算 {name}缺测算依据，预算说明里已标「{TODO}」，需要你按实际情况补写（不要照抄别人的单价）"))
    for s, (row, v) in a["b"]["stated_sub"].items():
        if v is not None and s in a["sub_calc"] and abs(v - a["sub_calc"][s]) > a["tol"]:
            f.append((FAIL, f"预算「{s}」小计（第 {row} 行）填 {fmt(v, u)} {u}，按明细核算为 {fmt(a['sub_calc'][s], u)} {u}"))
    st = a["b"]["stated_total"]
    if st and st[1] is not None and abs(st[1] - a["total_calc"]) > a["tol"]:
        f.append((FAIL, f"预算合计（第 {st[0]} 行）填 {fmt(st[1], u)} {u}，按明细核算为 {fmt(a['total_calc'], u)} {u}"))
    if a["total"] is None:
        f.append((MANUAL, "没有提供申请金额，预算合计与申请金额是否一致没有核对"))
    elif abs(a["total"] - a["total_calc"]) > a["tol"]:
        extra = ""
        if abs(a["total"] - a["total_orig"]) <= a["tol"]:
            extra = "（与表里原填金额的合计一致，差额来自金额算错的行）"
        f.append((FAIL, f"预算合计按明细核算为 {fmt(a['total_calc'], u)} {u}，申请金额是 {fmt(a['total'], u)} {u}，"
                        f"相差 {fmt(abs(a['total'] - a['total_calc']), u)} {u}{extra}"))
    for c in a["checks"]:
        if c["kind"] == "amount":
            who = "预算合计" if c["subject"] == "__total__" else f"「{c['subject']}」"
            if c["over"]:
                f.append((FAIL, f"{who} {fmt(c['actual'], u)} {u}，超过指南写的上限 {fmt(c['cap'], u)} {u}（指南原文：{c['sentence']}）"))
        elif c["over"] is None:
            f.append((MANUAL, f"指南里「{c['subject']}」的比例限制基数比较复杂，请人工核算（指南原文：{c['sentence']}）"))
        elif c["over"]:
            f.append((FAIL, f"「{c['subject']}」{fmt(c['actual'], u)} {u}，占{c['base_label']}的 {c['ratio'] * 100:.2f}%，"
                            f"超过指南写的 {c['n']:g}%（指南原文：{c['sentence']}）"))
    for s in a["unmatched"]:
        f.append((MANUAL, f"指南里有预算限制没有对应到你的预算科目，请人工核对：{s}"))
    for s in a["not_in_guide"]:
        f.append((WARN, f"预算科目「{s}」在指南里没找到同名科目，请核对科目名称是否与当年《指南》或预算表一致"))
    if a["b"]["amt_unit"] is None:
        f.append((MANUAL, "预算明细的金额列没有写单位（万元 / 元），请在表头写明，例如「金额（万元）」"))
    if a["b"]["price_unit"] and a["b"]["amt_unit"] and a["b"]["price_unit"] != a["b"]["amt_unit"]:
        f.append((MANUAL, f"单价单位是{a['b']['price_unit']}、金额单位是{a['b']['amt_unit']}，已按换算核对，请确认表头单位写得对"))
    return f


def markdown(a: dict) -> list[str]:
    u = a["unit"] or "（未标单位）"
    L = [f"预算明细：{a['b']['path'].name}（{a['b']['where']}），金额单位：{u}。", "",
         "| 科目 | 明细条数 | 按单价×数量核算 | 表里原填金额合计 | 状态 |", "|---|---|---|---|---|"]
    for s in a["order"]:
        n = sum(1 for it in a["b"]["items"] if it["subject"] == s)
        bad = any(it["subject"] == s and it["status"] == "wrong" for it in a["b"]["items"])
        st = f"{FAIL} 有金额算错" if bad else OK
        L.append(f"| {s} | {n} | {fmt(a['sub_calc'][s], a['unit'])} | {fmt(a['sub_orig'][s], a['unit'])} | {st} |")
    tot_st = OK
    if a["total"] is None:
        tot_st = MANUAL + "（未给申请金额）"
    elif abs(a["total"] - a["total_calc"]) > a["tol"]:
        tot_st = f"{FAIL} 与申请金额 {fmt(a['total'], a['unit'])} 不一致"
    L.append(f"| **合计** |  | **{fmt(a['total_calc'], a['unit'])}** | {fmt(a['total_orig'], a['unit'])} | {tot_st} |")
    if a["checks"]:
        L += ["", "指南里写明的比例 / 上限：", "", "| 限制 | 实际 | 状态 |", "|---|---|---|"]
        for c in a["checks"]:
            if c["kind"] == "amount":
                who = "预算合计" if c["subject"] == "__total__" else c["subject"]
                L.append(f"| {who} ≤ {fmt(c['cap'], a['unit'])} {u} | {fmt(c['actual'], a['unit'])} | "
                         f"{FAIL + ' 超出' if c['over'] else OK} |")
            elif c["over"] is None:
                L.append(f"| {c['subject']} ≤ {c['n']:g}%（{c['base_text'] or '基数见原文'}） | {fmt(c['actual'], a['unit'])} | {MANUAL} |")
            else:
                L.append(f"| {c['subject']} ≤ {c['base_label']}的 {c['n']:g}% | {c['ratio'] * 100:.2f}% | "
                         f"{FAIL + ' 超出' if c['over'] else OK} |")
        L += ["", "> 「直接费用」按科目名不含「间接」的各科目合计计算；指南的算法不同时（如要扣除某些科目），以指南为准。"]
    elif a["has_guide"]:
        L += ["", "> 指南里没有提取到预算比例或金额上限。指南没写就不必核对；写了但没提取到的，请对照原文手动核算。"]
    else:
        L += ["", "> 没有提供指南，预算的比例、上限、科目名称没有核对，请以当年《指南》为准。"]
    return L


# ---------------------------------------------------------------- 产出文件

def write_xlsx(a: dict, dest: Path) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    u = a["unit"] or ""
    pu = a["b"]["price_unit"] or u
    wb = Workbook()
    ws = wb.active
    ws.title = "预算明细"
    head = ["科目", "事项", f"单价（{pu}）" if pu else "单价", "数量", f"金额（{u}）" if u else "金额",
            "原表金额", "差额", "测算依据", "核对说明"]
    ws.append(head)
    bold = Font(bold=True)
    red = PatternFill("solid", fgColor="F8D7DA")
    yellow = PatternFill("solid", fgColor="FFF3CD")
    grey = PatternFill("solid", fgColor="EDEDED")
    thin = Side(style="thin", color="BBBBBB")
    for c in ws[1]:
        c.font = bold
        c.fill = grey
    mul = "" if a["conv"] == 1 else ("/10000" if a["conv"] < 1 else "*10000")
    sub_cells, r = {}, 1
    for s in a["order"]:
        first = r + 1
        for it in (x for x in a["b"]["items"] if x["subject"] == s):
            r += 1
            note = {"wrong": "单价×数量与原表金额不符" + CHECK, "amount_missing": "原表金额空着，已按单价×数量计",
                    "no_formula": "没有单价或数量，金额沿用原表", "empty": "没有填金额" + TODO}.get(it["status"], "")
            if it["status"] in ("ok", "wrong", "amount_missing"):
                amt = f"=C{r}*D{r}{mul}"
            else:
                amt = it["amount"]
            ws.append([s, it["item"], it["price"], it["qty"], amt, it["amount"], f"=IF(F{r}=\"\",\"\",E{r}-F{r})",
                       it["basis"] or TODO, note])
            if it["status"] == "wrong":
                for c in ws[r]:
                    c.fill = red
            if not it["basis"]:
                ws.cell(r, 8).fill = yellow
        r += 1
        ws.append([s, "小计", None, None, f"=SUM(E{first}:E{r - 1})", f"=SUM(F{first}:F{r - 1})", f"=E{r}-F{r}", None, None])
        for c in ws[r]:
            c.font = bold
        sub_cells[s] = f"E{r}"
    r += 1
    ws.append(["合计", None, None, None, "=" + "+".join(sub_cells.values()), "=" + "+".join(f"F{c[1:]}" for c in sub_cells.values()),
               f"=E{r}-F{r}", None, None])
    for c in ws[r]:
        c.font = bold
        c.fill = grey
    total_row = r
    r += 1
    ws.append(["申请金额", None, None, None, a["total"], None, None, None,
               "你提供的申请金额" if a["total"] is not None else "没有给出申请金额" + TODO])
    r += 1
    ws.append(["申请金额 − 合计", None, None, None, f"=IF(E{r - 1}=\"\",\"\",E{r - 1}-E{total_row})", None, None, None,
               "应为 0"])
    for c in ws[r]:
        c.font = bold
    for row in ws.iter_rows(min_row=1, max_row=r):
        for c in row:
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
            c.alignment = Alignment(vertical="center", wrap_text=c.column in (2, 8, 9))
    nf = "#,##0.00" if u == "元" else "#,##0.0000"
    for row in ws.iter_rows(min_row=2, max_row=r, min_col=3, max_col=7):
        for c in row:
            if c.column != 4:
                c.number_format = nf if c.column != 3 or pu == u else ("#,##0.00" if pu == "元" else "#,##0.0000")
    for j, w in enumerate([12, 26, 12, 8, 14, 12, 10, 40, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    if a["checks"]:
        ws2 = wb.create_sheet("比例与上限")
        ws2.append(["指南原文", "科目", "科目金额", "基数", "基数金额", "实际比例", "上限", "结论"])
        for c in ws2[1]:
            c.font = bold
            c.fill = grey
        k = 1
        for c in a["checks"]:
            k += 1
            if c["kind"] == "amount":
                ref = f"='预算明细'!E{total_row}" if c["subject"] == "__total__" else f"='预算明细'!{sub_cells.get(c['subject'], 'E1')}"
                ws2.append([c["sentence"], "预算合计" if c["subject"] == "__total__" else c["subject"], ref, "—", None, None,
                            c["cap"], f"=IF(C{k}<=G{k},\"未超出\",\"超出\")"])
            else:
                ref = f"='预算明细'!{sub_cells.get(c['subject'], 'E1')}"
                if c["over"] is None:
                    ws2.append([c["sentence"], c["subject"], ref, c["base_text"] + "（请按原文手动核算）", None, None,
                                c["n"] / 100, "需人工核算"])
                    continue
                if c["base"] == "direct":
                    base_ref = "=" + "+".join(f"'预算明细'!{v}" for s, v in sub_cells.items() if "间接" not in s)
                elif c["base"] == "total":
                    base_ref = f"='预算明细'!E{total_row + 1}" if a["total"] is not None else f"='预算明细'!E{total_row}"
                else:
                    base_ref = f"='预算明细'!{sub_cells.get(c['base'][1], 'E1')}"
                ws2.append([c["sentence"], c["subject"], ref, c["base_label"], base_ref, f"=IF(E{k}=0,\"\",C{k}/E{k})",
                            c["n"] / 100, f"=IF(F{k}=\"\",\"\",IF(F{k}<=G{k}+1E-9,\"未超出\",\"超出\"))"])
                ws2.cell(k, 6).number_format = "0.00%"
                ws2.cell(k, 7).number_format = "0.00%"
        for j, w in enumerate([50, 12, 12, 28, 12, 10, 10, 10], 1):
            ws2.column_dimensions[get_column_letter(j)].width = w
        for row in ws2.iter_rows(min_row=2):
            row[0].alignment = Alignment(wrap_text=True, vertical="center")

    ws3 = wb.create_sheet("说明")
    for line in [
        "本表根据你的预算明细生成：金额列是公式（单价 × 数量），小计、合计用 SUM 公式，改单价或数量会自动重算。",
        "「原表金额」是你原来填的数，「差额」不为 0 的行（红色）请核对。",
        f"黄色的「{TODO}」是缺测算依据的地方，请按实际情况补写，不要照抄别人的单价。",
        "科目名称、顺序沿用你的预算明细；科目设置、开支范围、比例限制以当年《指南》和预算表模板为准。",
        "「直接费用」按科目名不含「间接」的各科目合计计算；指南算法不同时以指南为准。",
        "填进申报系统前，请删掉「原表金额」「差额」「核对说明」三列。",
    ]:
        ws3.append([line])
    ws3.column_dimensions["A"].width = 100
    for sh in wb.worksheets:
        sh.page_setup.orientation = "landscape"
        sh.page_setup.fitToWidth = 1
        sh.page_setup.fitToHeight = 0
        sh.sheet_properties.pageSetUpPr.fitToPage = True
    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(dest))


def write_docx(a: dict, dest: Path) -> None:
    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor

    u = a["unit"] or ""
    pu = a["b"]["price_unit"] or u
    d = docx.Document()
    st = d.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(12)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
    cp = d.core_properties
    cp.author = ""
    cp.last_modified_by = ""
    cp.comments = ""
    cp.title = "预算说明"

    t = d.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = t.add_run("预算说明")
    run.bold = True
    run.font.size = Pt(16)
    note = d.add_paragraph()
    nr = note.add_run(f"（本框架根据预算明细生成，科目和顺序沿用你的预算明细。各科目需要说明哪些内容、怎么写，以当年《指南》和申请书模板为准。"
                      f"「{TODO}」「{CHECK}」处补全、核对后，删除这些标记和本段说明。）")
    nr.font.color.rgb = RGBColor(0x80, 0x80, 0x80)
    nr.font.size = Pt(10.5)

    cn = "一二三四五六七八九十"
    for k, s in enumerate(a["order"]):
        h = d.add_paragraph()
        hr = h.add_run(f"{cn[k] if k < 10 else k + 1}、{s}：{fmt(a['sub_calc'][s], a['unit'])} {u}")
        hr.bold = True
        for j, it in enumerate((x for x in a["b"]["items"] if x["subject"] == s), 1):
            p = d.add_paragraph()
            p.paragraph_format.first_line_indent = Pt(24)
            name = it["item"] or TODO
            if it["status"] in ("ok", "wrong", "amount_missing"):
                p.add_run(f"{j}. {name}：单价 {fmt(it['price'], pu)} {pu} × 数量 {fmt(it['qty'], None)} = {fmt(it['calc'], u)} {u}。")
                if it["status"] == "wrong":
                    p.add_run(f"（原表填写 {fmt(it['amount'], u)} {u}，与单价 × 数量不符{CHECK}）")
            elif it["status"] == "no_formula" and not it["bad"]:
                p.add_run(f"{j}. {name}：{fmt(it['amount'], u)} {u}（计算方式{TODO}）。")
            else:
                p.add_run(f"{j}. {name}：金额{TODO}。")
            p.add_run("测算依据：" + (it["basis"] if it["basis"] else TODO))
    d.add_paragraph()
    tail = d.add_paragraph()
    tail.add_run(f"合计：{fmt(a['total_calc'], a['unit'])} {u}。").bold = True
    if a["total"] is not None:
        tail.add_run(f"申请金额：{fmt(a['total'], a['unit'])} {u}。")
        if abs(a["total"] - a["total_calc"]) > a["tol"]:
            tail.add_run(f"（合计与申请金额相差 {fmt(abs(a['total'] - a['total_calc']), a['unit'])} {u}{CHECK}）")
    else:
        tail.add_run(f"申请金额：{TODO}。")
    dest.parent.mkdir(parents=True, exist_ok=True)
    d.save(str(dest))
