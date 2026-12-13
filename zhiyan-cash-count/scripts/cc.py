"""现金盘点：读账面现金余额和实盘明细（面额、张数），按面额算实盘合计，对比账面算盘盈、
盘亏及差异率；出面额 × 张数 × 金额小计的盘点表（带签字栏）、汇总表、差异说明和异常清单；
查面额不在允许清单、张数为负、同一面额重复行。金额用 Decimal，四舍五入到分。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("盘点只按面额和张数算：残币、假币、代金券、外币要单列，不能混进人民币合计；"
            "盘盈盘亏按单位财务制度处理，脚本只算差额，不替你做账。")

CENT = Decimal("0.01")
# 默认允许的面额：第五套人民币纸币 + 常见硬币
ALLOW = (Decimal("100"), Decimal("50"), Decimal("20"), Decimal("10"), Decimal("5"),
         Decimal("1"), Decimal("0.5"), Decimal("0.2"), Decimal("0.1"))

REASONS = ("找零差错", "漏记支出", "暂借款未登记", "记账错误", "假币或残币", "多记收款", "其他")

STOCK_ALIASES = {
    "denom": ("面额", "面额元", "票面", "券别", "币值", "面值", "面额人民币", "金额面额"),
    "count": ("张数", "枚数", "数量", "张", "枚", "张数张", "张数枚", "把数"),
    "note": ("备注", "说明", "残损", "备注说明", "成色"),
}
STOCK_ORDER = ["denom", "count", "note"]

BOOK_ALIASES = {
    "book": ("账面余额", "账面金额", "账面数", "账面现金", "现金账面余额", "账面余额元", "账面"),
    "date": ("盘点日期", "盘点日", "日期", "截止日期", "对账日期"),
    "who": ("盘点人", "制表人", "盘点人姓名", "经办人"),
    "currency": ("币种", "货币", "币别"),
}
BOOK_ORDER = ["book", "date", "who", "currency"]


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases, order):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in aliases[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(order):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            hit = [a for a in aliases[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def find_stock_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, STOCK_ALIASES, STOCK_ORDER)
        if "denom" not in cols or "count" not in cols:
            continue
        sc = len(cols) + 4
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


def find_book_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, BOOK_ALIASES, BOOK_ORDER)
        if "book" not in cols:
            continue
        sc = len(cols) + 4
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


# ---------- 读文件 ----------

def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [("CSV", [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        if sheet:
            if sheet not in wb.sheetnames:
                raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(wb.sheetnames)}")
            names = [sheet]
        else:
            names = list(wb.sheetnames)
        out = []
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


# ---------- 数字 ----------

def parse_date(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        x = int(v)
        if 19000101 <= x <= 21001231:
            try:
                return date(x // 10000, x // 100 % 100, x % 100)
            except ValueError:
                return None
        if 20000 <= x <= 80000:
            return date(1899, 12, 30) + timedelta(days=x)
        return None
    m = re.search(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?", str(v))
    if not m:
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def to_dec(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip()
    for ch in ("￥", "¥", "元", "RMB", "rmb", ",", "，", " ", " ", "　"):
        s = s.replace(ch, "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    try:
        x = Decimal(s)
    except InvalidOperation:
        return None
    return -x if neg else x


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def ds(v):
    """面额去掉多余的零：100.00 → 100、0.50 → 0.5"""
    x = q(v)
    if x == x.to_integral_value():
        return f"{int(x)}"
    return format(x.normalize(), "f")


def denom_kind(d):
    return "纸币" if d >= 1 else "硬币"


def parse_count(v, row):
    """张数必须是 0 或正整数；负数、小数、认不出的直接报错，不猜"""
    if v is None or isinstance(v, bool) or str(v).strip() == "":
        raise hk.UserError(f"第 {row} 行没写张数：每一行都要有面额和张数，没有这个面额就删掉这一行")
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        x = Decimal(str(v))
    else:
        s = str(v).strip().replace(",", "").replace("，", "")
        try:
            x = Decimal(s)
        except InvalidOperation:
            raise hk.UserError(f"第 {row} 行张数认不出：{v}；张数只写整数，比如 50")
    if x < 0:
        raise hk.UserError(f"第 {row} 行张数是 {ds(x)}，不能为负：盘点表只记实有张数，"
                           "少了的钱在盘盈盘亏里体现，不靠负数张数抵")
    if x != x.to_integral_value():
        raise hk.UserError(f"第 {row} 行张数是 {x}，要整数：半张、半枚没法点，"
                           "残币单独记在备注里")
    if x > 1000000:
        raise hk.UserError(f"第 {row} 行张数是 {int(x)}，太离谱了，核对一下是不是多打了几个 0")
    return int(x)


# ---------- 解析 ----------

def parse_stock(rows, hrow, cols):
    out, problems = [], []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(g("denom") or "").strip()
        if first in ("合计", "小计", "总计", "合计金额") or first.startswith("合计"):
            continue
        if not first and not str(g("count") or "").strip():
            continue
        d = to_dec(g("denom"))
        if d is None:
            problems.append({"lv": "✘", "row": i + 1, "denom": first, "count": "",
                             "what": f"面额认不出：{first or '（空）'}",
                             "fix": "面额只写数字：100、50、20、10、5、1、0.5、0.2、0.1；"
                                    "写「一百」「100 元整」认不出"})
            continue
        n = parse_count(g("count"), i + 1)
        out.append({"row": i + 1, "denom": q(d), "count": n,
                    "note": str(g("note") or "").strip()})
    return out, problems


def parse_book(rows):
    """账面表：键值对（账面余额 | 10000）或一行一条都认"""
    acc = {}
    hrow, cols = find_book_header(rows)
    for i, r in enumerate(rows[:30]):
        if hrow is not None and i >= hrow:
            break
        cells = list(r or [])
        filled = [v for v in cells if str(v if v is not None else "").strip()]
        if len(filled) != 2:
            continue
        j = next(k for k, v in enumerate(cells) if str(v if v is not None else "").strip())
        k, raw = norm(cells[j]), cells[j + 1]
        for role, al in BOOK_ALIASES.items():
            if k in al and role not in acc:
                x = to_dec(raw) if role == "book" else None
                if role == "book":
                    if x is not None:
                        acc[role] = q(x)
                elif role == "date":
                    d = parse_date(raw)
                    if d:
                        acc[role] = d
                elif str(raw or "").strip() and norm(raw) not in sum(BOOK_ALIASES.values(), ()):
                    acc[role] = str(raw).strip()
    if hrow is not None:
        for i in range(hrow + 1, len(rows)):
            row = rows[i] or []
            if not any(str(v if v is not None else "").strip() for v in row):
                continue
            for role, j in cols.items():
                if role in acc:
                    continue
                v = row[j] if j < len(row) else None
                if role == "book":
                    x = to_dec(v)
                    if x is not None:
                        acc[role] = q(x)
                elif role == "date":
                    d = parse_date(v)
                    if d:
                        acc[role] = d
                elif str(v or "").strip():
                    acc[role] = str(v).strip()
            break
    return acc


# ---------- 计算 ----------

def analyze(entries, book, allow=ALLOW, date_=None):
    problems = []
    allow_set = {q(d) for d in allow}

    def add(lv, row, what, fix, denom="", count=""):
        problems.append({"lv": lv, "row": row, "denom": denom, "count": count,
                         "what": what, "fix": fix})

    groups = {}
    for e in entries:
        if e["denom"] not in allow_set:
            add("✘", e["row"], f"面额 {ds(e['denom'])} 不在允许清单里，不参与合计",
                "人民币只有 100、50、20、10、5、1 元和 0.5、0.2、0.1 元；"
                "外币、代金券、200 元这种（没有的）要单独列表，不能混进人民币合计"
                "（--allow 可以改清单）", ds(e["denom"]), e["count"])
            continue
        groups.setdefault(e["denom"], []).append(e)

    rows = []
    for d in sorted(groups, reverse=True):
        es = groups[d]
        n = sum(e["count"] for e in es)
        if len(es) > 1:
            add("⚠", es[1]["row"],
                f"面额 {ds(d)} 出现 {len(es)} 行（第 " + "、".join(str(e["row"]) for e in es) + " 行），已合并计算",
                f"同一面额写一行就行：合并后 {n} 张；分开写容易漏加或重复加",
                ds(d), n)
        rows.append({"denom": d, "count": n, "amount": q(d * n),
                     "rows": [e["row"] for e in es],
                     "note": "；".join(e["note"] for e in es if e["note"])})
    rows.sort(key=lambda r: (-r["denom"],))

    total = q(sum((r["amount"] for r in rows), Decimal("0")))
    n_total = sum(r["count"] for r in rows)
    paper = q(sum((r["amount"] for r in rows if r["denom"] >= 1), Decimal("0")))
    coin = q(total - paper)
    book = q(book) if book is not None else None
    diff = q(total - book) if book is not None else None
    if diff is None:
        verdict = "没给账面余额"
    elif diff > 0:
        verdict = "盘盈"
    elif diff < 0:
        verdict = "盘亏"
    else:
        verdict = "账实相符"
    rate = (diff / book * 100) if (book not in (None, 0) and diff is not None) else None

    big = q(sum((r["amount"] for r in rows if r["denom"] >= 50), Decimal("0")))
    return {"rows": rows, "total": total, "count": n_total, "paper": paper, "coin": coin,
            "big": big, "book": book, "diff": diff, "verdict": verdict, "rate": rate,
            "problems": problems, "date": date_, "kinds": len(rows)}


# ---------- 打印 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def build_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()

    # 1. 盘点表
    ws = wb.active
    ws.title = "盘点表"
    ws["A1"] = "现金盘点表"
    ws["A1"].font = Font(bold=True, size=16)
    ws.merge_cells("A1:E1")
    ws["A1"].alignment = center
    ws["A2"] = (f"盘点日期：{res['date'].isoformat() if res['date'] else ''}　　"
                f"币种：{meta.get('currency') or '人民币'}"
                + (f"　　盘点人：{meta['who']}" if meta.get("who") else ""))
    ws["A2"].font = Font(bold=True)
    ws.merge_cells("A2:E2")
    ws["A3"] = (f"账面余额：{money(res['book'])}　　实盘金额：{money(res['total'])}　　"
                f"盘盈亏：{money(res['diff'])}（{res['verdict']}）")
    ws["A3"].font = Font(bold=True, size=11)
    ws.merge_cells("A3:E3")
    head = ["序号", "面额（元）", "张数", "金额小计（元）", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(5, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for i, r in enumerate(res["rows"], 1):
        row = 5 + i
        vals = [i, float(r["denom"]), r["count"], float(r["amount"]), r["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row, j, v)
            c.border = box
            if j in (2, 4):
                c.number_format = "#,##0.00"
            if j in (1, 3):
                c.alignment = center
    r0 = 6 + len(res["rows"])
    ws.cell(r0, 1, "合计").font = Font(bold=True)
    ws.merge_cells(start_row=r0, start_column=1, end_row=r0, end_column=2)
    ws.cell(r0, 1).alignment = center
    ws.cell(r0, 3, res["count"])
    ws.cell(r0, 4, float(res["total"])).number_format = "#,##0.00"
    for j in range(1, 6):
        ws.cell(r0, j).font = Font(bold=True)
        ws.cell(r0, j).fill = green
        ws.cell(r0, j).border = box
    ws.cell(r0 + 1, 1, "其中：纸币（≥1 元）")
    ws.merge_cells(start_row=r0 + 1, start_column=1, end_row=r0 + 1, end_column=3)
    ws.cell(r0 + 1, 4, float(res["paper"])).number_format = "#,##0.00"
    ws.cell(r0 + 2, 1, "　　　硬币（＜1 元）")
    ws.merge_cells(start_row=r0 + 2, start_column=1, end_row=r0 + 2, end_column=3)
    ws.cell(r0 + 2, 4, float(res["coin"])).number_format = "#,##0.00"
    for r in (r0 + 1, r0 + 2):
        for j in range(1, 5):
            ws.cell(r, j).border = box

    sign = r0 + 4
    ws.cell(sign, 1, "盘点人：____________　　复核人：____________　　监盘人：____________　　日期：____________")
    ws.cell(sign, 1).font = Font(bold=True)
    ws.merge_cells(start_row=sign, start_column=1, end_row=sign, end_column=5)
    ws.cell(sign + 1, 1, "说明：按面额清点，张数 × 面额 = 金额小计；残币、假币、外币、代金券不混进本表合计。")
    ws.merge_cells(start_row=sign + 1, start_column=1, end_row=sign + 1, end_column=5)
    for j, w in enumerate([10, 14, 10, 16, 28], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A6"

    # 2. 汇总
    ws2 = wb.create_sheet("汇总")
    ws2.append(["项目", "数值", "说明"])
    for j in range(1, 4):
        c = ws2.cell(1, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    items = [
        ("账面余额", res["book"], "来自账面表或 --book 指定"),
        ("实盘金额", res["total"], "各面额 张数 × 面额 的合计"),
        ("盘盈亏", res["diff"], "= 实盘 − 账面；正数盘盈，负数盘亏"),
        ("盘盈亏率", res["rate"], "= 盘盈亏 ÷ 账面余额，百分比"),
        ("判定", res["verdict"], "盘盈 / 盘亏 / 账实相符"),
        ("张数合计", Decimal(res["count"]), "所有面额的张数加起来"),
        ("面额种数", Decimal(res["kinds"]), "实际点到的面额有几种"),
        ("纸币小计", res["paper"], "面额 ≥ 1 元"),
        ("硬币小计", res["coin"], "面额 < 1 元"),
        ("大额小计", res["big"], "100 元和 50 元"),
        ("异常条数", Decimal(len(res["problems"])), "见「异常清单」"),
    ]
    for name, val, note in items:
        if name == "盘盈亏率" and isinstance(val, Decimal):
            val = val / 100          # 存成小数，单元格用百分比格式显示
        ws2.append([name, float(val) if isinstance(val, Decimal) else (val if val is not None else ""), note])
    for r in range(2, 2 + len(items)):
        for j in range(1, 4):
            ws2.cell(r, j).border = box
        c = ws2.cell(r, 2)
        if isinstance(c.value, float):
            c.number_format = "#,##0.00"
    ws2.cell(5, 2).number_format = "0.00%"
    for j, w in enumerate([16, 16, 40], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    # 3. 差异说明
    ws3 = wb.create_sheet("差异说明")
    ws3["A1"] = "现金盘点差异说明"
    ws3["A1"].font = Font(bold=True, size=14)
    ws3.merge_cells("A1:E1")
    ws3["A1"].alignment = center
    head3 = ["项目", "金额（元）", "说明"]
    for j, h in enumerate(head3, 1):
        c = ws3.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for i, (k, v, note) in enumerate([
            ("账面余额", res["book"], "账面记录"),
            ("实盘金额", res["total"], "清点结果"),
            ("盘盈亏", res["diff"], "正数盘盈，负数盘亏")], 4):
        ws3.cell(i, 1, k).border = box
        c = ws3.cell(i, 2, float(v) if v is not None else None)
        c.number_format = "#,##0.00"
        c.border = box
        ws3.cell(i, 3, note).border = box
    if res["diff"] == Decimal("0"):
        ws3.cell(7, 1, "账实相符，没有差额需要说明；下面留空即可。").font = Font(bold=True)
    else:
        ws3.cell(7, 1, "差异原因分类（下拉选，选完在说明里写清楚）").font = Font(bold=True)
    ws3.merge_cells("A7:E7")
    head4 = ["序号", "差异事项", "原因分类", "说明", "处理意见"]
    for j, h in enumerate(head4, 1):
        c = ws3.cell(9, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for i in range(1, 6):
        r = 9 + i
        ws3.cell(r, 1, i).alignment = center
        for j in range(1, 6):
            ws3.cell(r, j).border = box
    dv = DataValidation(type="list", formula1='"' + ",".join(REASONS) + '"', allow_blank=True)
    dv.error = "从清单里选一个，或者在「说明」里写清楚"
    dv.errorTitle = "原因分类"
    ws3.add_data_validation(dv)
    dv.add("C10:C14")
    tip = 16
    ws3.cell(tip, 1, "处理建议：")
    ws3.cell(tip, 1).font = Font(bold=True)
    lines = [
        "1. 盘亏先查：找零差错、漏记支出、暂借款没登记、记账方向记反；查不出来的按单位制度报批后调账。",
        "2. 盘盈先查：多记收款、少记支出、把别的钱混进来了；不能直接算收入。",
        "3. 盘盈亏要两个人以上签字确认，监盘人不能是现金保管人本人。",
        "4. 残币、假币单独封存，不进本表合计，按银行兑换规定处理。",
    ]
    for i, t in enumerate(lines, tip + 1):
        ws3.cell(i, 1, t)
        ws3.merge_cells(start_row=i, start_column=1, end_row=i, end_column=5)
    for j, w in enumerate([20, 16, 18, 30, 30], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    # 4. 异常清单
    ws4 = wb.create_sheet("异常清单")
    head5 = ["级别", "行号", "面额", "张数", "问题", "怎么改"]
    ws4.append(head5)
    for j, _ in enumerate(head5, 1):
        c = ws4.cell(1, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for i, p in enumerate(res["problems"], 2):
        ws4.append([p["lv"], p["row"] or "", p["denom"], p["count"], p["what"], p["fix"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, len(head5) + 1):
            c = ws4.cell(i, j)
            c.border = box
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                c.fill = fill
    for j, w in enumerate([6, 8, 10, 8, 46, 52], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))


def build_summary(res, meta):
    print(f"实盘 {res['kinds']} 种面额、{res['count']} 张，合计 {money(res['total'])}")
    rows = [[ds(r["denom"]), r["count"], money(r["amount"]), r["note"]] for r in res["rows"]]
    print()
    print_table(["面额", "张数", "金额小计", "备注"], rows)
    print(f"\n二、对比账面")
    print(f"  账面 {money(res['book'])}　实盘 {money(res['total'])}　"
          f"盘盈亏 {money(res['diff'])}（{res['verdict']}"
          + (f"，{res['rate']:.2f}%" if res["rate"] is not None else "") + "）")
    print(f"  纸币 {money(res['paper'])}　硬币 {money(res['coin'])}　大额（100/50）{money(res['big'])}")
    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    print(f"\n三、异常：✘ {len(bad)} 条，⚠ {len(warn)} 条")
    for p in res["problems"]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, None)
    pick = None
    if a.sheet:
        for name, rows in sheets:
            if name == a.sheet:
                pick = (name, rows)
                break
        if pick is None:
            raise hk.UserError(f"没有叫「{a.sheet}」的表；这个文件里有："
                               f"{'、'.join(n for n, _ in sheets)}")
    else:
        best = (-1, None)
        for name, rows in sheets:
            _, _, sc = find_stock_header(rows)
            if sc > best[0]:
                best = (sc, (name, rows))
        if best[0] < 0:
            raise hk.UserError("没找到实盘表：需要表头里有「面额」和「张数」两列")
        pick = best[1]
    name, rows = pick
    hrow, cols, _ = find_stock_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到实盘表头：要「面额」「张数」两列，"
                           "表头放在前几行，别合并单元格")
    return f, sheets, name, rows, hrow, cols


def cmd_count(a):
    f, sheets, sheet, rows, hrow, cols = load(a)
    book = to_dec(a.book)
    date_ = parse_date(a.date) or date.today()
    who, currency = "", "人民币"
    for name, rws in sheets:
        if name == sheet:
            continue
        got = parse_book(rws)
        if got:
            if book is None and "book" in got:
                book = got["book"]
            if "date" in got and not a.date:
                date_ = got["date"]
            who = who or got.get("who", "")
            currency = got.get("currency", currency)
    for name, rws in sheets:
        if name == sheet:
            got = parse_book(rws)
            if "book" in got and book is None:
                book = got["book"]
    if book is None:
        raise hk.UserError("没有账面余额：在文件里加一张「账面」表（账面余额 10000），"
                           "或者用 --book 10000 指定")
    entries, problems = parse_stock(rows, hrow, cols)
    if not entries:
        raise hk.UserError(f"「{sheet}」里只有表头，没有实盘数据；先跑 sample 看看表该怎么填")
    allow = ALLOW
    if a.allow:
        vals = [to_dec(x) for x in re.split(r"[,，\s]+", a.allow) if x.strip()]
        if not vals or any(v is None or v <= 0 for v in vals):
            raise hk.UserError(f"--allow 写得不对：{a.allow}；写成 100,50,20,10,5,1,0.5 这样")
        allow = tuple(q(v) for v in vals)
    res = analyze(entries, book, allow, date_)
    res["problems"] = problems + res["problems"]
    if a.actual:
        act = to_dec(a.actual)
        if act is None:
            raise hk.UserError(f"--actual 写得不对：{a.actual}；只写金额数字，比如 9900")
        act = q(act)
        if act != res["total"]:
            res["problems"].insert(0, {
                "lv": "✘", "row": "", "denom": "", "count": "",
                "what": f"表里算出来的实盘合计 {money(res['total'])} 和你填的 {money(act)} "
                        f"差 {money(q(act - res['total']))}",
                "fix": "核对张数：少一张 100 元就差 100；也可能是表格漏了一行面额"})

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "现金盘点表.xlsx")
    meta = {"who": who, "currency": currency,
            "note": f"数据来源：{f.name}（工作表「{sheet}」）；盘点日期 {date_.isoformat()}。"}
    build_xlsx(xls, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(
        {"denom": "面额", "count": "张数", "note": "备注"}[r] for r in STOCK_ORDER if r in cols))
    print("一、实盘")
    build_summary(res, meta)
    print("\n已生成：")
    print(f"  {xls}")
    print("    4 张表：盘点表（面额 × 张数 × 金额小计，带签字栏）、汇总、差异说明（原因分类下拉）、异常清单")
    print("\n改过张数重新跑一次；同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    """内置小例子自检：算得对不对，不依赖任何文件"""
    print("内置例子自检（现金盘点）")

    def E(d, n, row):
        return {"row": row, "denom": q(Decimal(str(d))), "count": n, "note": ""}

    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    base = [E(100, 50, 2), E(50, 40, 3), E(20, 100, 4), E(10, 50, 5), E(5, 100, 6)]
    r = analyze(base, Decimal("10000.00"), ALLOW, date(2026, 12, 6))
    print("\n例子 1：账面 10000，100×50 + 50×40 + 20×100 + 10×50 + 5×100")
    ok(r["total"] == Decimal("10000.00"),
       f"实盘 = 5000 + 2000 + 2000 + 500 + 500 = {money(r['total'])}（应 10,000.00）")
    ok(r["diff"] == Decimal("0.00") and r["verdict"] == "账实相符",
       f"盘盈亏 {money(r['diff'])}，判定「{r['verdict']}」")
    ok(r["count"] == 340, f"张数合计 {r['count']} 张（50+40+100+50+100）")

    r2 = analyze([E(100, 49, 2), E(50, 40, 3), E(20, 100, 4), E(10, 50, 5), E(5, 100, 6)],
                 Decimal("10000.00"), ALLOW, date(2026, 12, 6))
    print("\n例子 2：100 元少一张（49 张）")
    ok(r2["total"] == Decimal("9900.00"), f"实盘 = {money(r2['total'])}（应 9,900.00）")
    ok(r2["diff"] == Decimal("-100.00") and r2["verdict"] == "盘亏",
       f"盘盈亏 {money(r2['diff'])}，判定「{r2['verdict']}」（实盘少 100）")

    print("\n例子 3：面额 200 不在允许清单")
    r3 = analyze(base + [E(200, 1, 7)], Decimal("10000.00"), ALLOW, date(2026, 12, 6))
    ok(r3["total"] == Decimal("10000.00"), f"200 元不参与合计，实盘仍是 {money(r3['total'])}")
    ok(any(p["lv"] == "✘" and "不在允许清单" in p["what"] for p in r3["problems"]),
       "200 元报异常（✘）")
    ok(all(rw["denom"] != Decimal("200") for rw in r3["rows"]), "200 元不出现在盘点表的分面额行里")

    print("\n例子 4：张数为负 → 直接报错")
    try:
        parse_count(-3, 5)
        ok(False, "张数 -3 应该报错，但没报")
    except hk.UserError as e:
        ok("不能为负" in str(e), f"张数 -3 报错：{e}")

    print("\n例子 5：同一面额两行 → 合并计算并提示")
    r5 = analyze([E(100, 30, 2), E(100, 20, 3), E(50, 40, 4)], Decimal("8000.00"),
                 ALLOW, date(2026, 12, 6))
    ok(len(r5["rows"]) == 2 and r5["rows"][0]["count"] == 50,
       f"100 元两行合并成 50 张（{r5['rows'][0]['count']} 张）")
    ok(r5["total"] == Decimal("7000.00"), f"实盘 = 5000 + 2000 = {money(r5['total'])}（应 7,000.00）")
    ok(any(p["lv"] == "⚠" and "出现 2 行" in p["what"] for p in r5["problems"]),
       "两行同一面额报 ⚠ 并提示已合并")

    print("\n例子 6：金额精度")
    r6 = analyze([E(0.1, 3, 2)], Decimal("0.30"), ALLOW, date(2026, 12, 6))
    ok(r6["total"] == Decimal("0.30"), f"0.1 × 3 = {money(r6['total'])}（不出现 0.30000000000000004）")
    ok(r6["diff"] == Decimal("0.00"), "0.10 + 0.20 这类分币不算歪")

    print("\n例子 7：盘点表分面额、纸币硬币分开")
    ok(r["paper"] == Decimal("10000.00") and r["coin"] == Decimal("0.00"),
       f"纸币 {money(r['paper'])}、硬币 {money(r['coin'])}")
    ok(r["big"] == Decimal("7000.00"), f"100/50 元大额 {money(r['big'])}（应 7,000.00）")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：实盘合计、盘盈亏、面额清单、负数张数报错、重复面额合并、分币精度都对。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(a.today) or date.today()
    out = Path(a.out).expanduser() if a.out else Path.cwd() / "现金盘点.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "现金盘点.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()

    ws = wb.active
    ws.title = "账面"
    ws["A1"] = "账面现金（示例，数字是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, (k, v) in enumerate([("账面余额", 10000), ("盘点日期", today),
                                ("盘点人", "李出纳"), ("币种", "人民币")], 1):
        ws.cell(3, j, k).font = Font(bold=True)
        ws.cell(3, j).fill = head_fill
        ws.cell(3, j).alignment = Alignment(horizontal="center")
        c = ws.cell(4, j, v)
        if j == 2:
            c.number_format = "yyyy-mm-dd"
        if j == 1:
            c.number_format = "#,##0.00"
    for j, w in enumerate([12, 12, 10, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws["A6"] = "这就是手算例子：100×50 + 50×40 + 20×100 + 10×50 + 5×100 = 10,000.00，和账面一样，盘盈亏 0。"
    ws.merge_cells("A6:D6")

    ws2 = wb.create_sheet("实盘")
    ws2["A1"] = "实盘明细（一行一个面额；张数写整数）"
    ws2["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["面额", "张数", "备注"], 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    rows = [(100, 50, ""), (50, 40, ""), (20, 100, ""), (10, 50, ""), (5, 100, "")]
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if j == 1:
                c.number_format = "#,##0.00"
            if j == 2:
                c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([12, 10, 24], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("问题示例")
    ws3["A1"] = "问题示例：故意留了 3 类问题，跑 count --sheet 问题示例 看会不会被抓出来"
    ws3["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["面额", "张数", "备注"], 1):
        c = ws3.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    bad = [(100, 49, "1. 比账面少一张 100"), (200, 1, "2. 面额 200 不在允许清单"),
           (100, 21, "3. 100 元又写一行（应合并）"), (50, 40, ""), (20, 100, ""),
           (10, 50, ""), (5, 100, "")]
    for i, r in enumerate(bad, 4):
        for j, v in enumerate(r, 1):
            c = ws3.cell(i, j, v)
            if j == 1:
                c.number_format = "#,##0.00"
            if j == 2:
                c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([12, 10, 34], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    print(f"已存：{out}（三张表：账面、实盘、问题示例）")
    print("「实盘」是手算例子：100×50 + 50×40 + 20×100 + 10×50 + 5×100 = 10,000.00，盘盈亏 0。")
    print("「问题示例」留了 3 类问题（少一张 100、面额 200、同一面额两行），用来试检查。")
    print("\n接着跑：count 现金盘点.xlsx　和　count 现金盘点.xlsx --sheet 问题示例")
    print("　　　　check（内置例子自检）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读写 Excel"
        except Exception:  # noqa: BLE001
            can, ok = "能 import，但写不了文件", False
        print(f"openpyxl {openpyxl.__version__}：{can}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import hk_route as _hk
        mod = Path(getattr(_hk, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(_hk, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    try:
        from decimal import Decimal as _D
        if _D("0.1") + _D("0.2") != _D("0.3"):
            ok = False
            print("Decimal 算得不对，Python 环境有问题")
    except Exception:  # noqa: BLE001
        ok = False
        print("标准库 decimal 用不了")
    print("只用 openpyxl 和标准库（decimal 做金额），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("count", help="出盘点表 Excel（盘点表、汇总、差异说明、异常清单）")
    c.add_argument("file", help="盘点文件（xlsx/csv，账面表可以和实盘在同一个文件里）")
    c.add_argument("--sheet", help="实盘在 Excel 的第几张表")
    c.add_argument("--book", help="直接指定账面余额（元）")
    c.add_argument("--date", help="盘点日期（默认今天，或取账面表里的日期）")
    c.add_argument("--actual", help="用你手上的实盘金额核对表格算出来的合计（对不上会报 ✘）")
    c.add_argument("--allow", help="允许的面额清单，默认 100,50,20,10,5,1,0.5,0.2,0.1")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="内置小例子自检：实盘合计、盘盈亏、面额清单、负数张数算得对不对")
    c.add_argument("--today", help="自检用的盘点日期（固定值，方便核对）")

    c = s.add_parser("sample", help="造示例：账面 + 实盘（手算例子）+ 问题示例表")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例的盘点日期（默认今天）")
    return hk.run(p, {"count": cmd_count, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
