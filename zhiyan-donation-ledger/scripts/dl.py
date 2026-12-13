"""捐赠台账：读捐赠记录（日期、捐赠人、类型 现金/物资、金额或品名数量单价、指定用途、票据号、
是否匿名）和支出记录（日期、项目、用途、金额、受益人、凭证号），算累计收入、支出、余额，
按捐赠人和用途汇总，查支出超指定用途、余额为负、凭证缺失、物资未折价，出年度汇总和公示表。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

EXCEL_EPOCH = date(1899, 12, 30)
CENT = Decimal("0.01")

# ---------- 表头 ----------

INCOME_ALIASES = {
    "date": ("日期", "捐赠日期", "到账日期", "收到日期", "入账日期", "时间"),
    "donor": ("捐赠人", "捐赠者", "捐赠单位", "捐赠方", "单位", "姓名", "捐赠个人"),
    "kind": ("类型", "捐赠类型", "形式", "捐赠形式", "捐赠方式"),
    "amount": ("金额", "捐赠金额", "现金金额", "金额元", "折合金额", "价值"),
    "goods": ("品名", "物资名称", "物品", "物资", "品名规格", "名称", "规格"),
    "qty": ("数量", "件数", "数量件", "个数", "册数"),
    "price": ("单价", "单价元", "折价单价", "价格"),
    "use": ("指定用途", "用途", "定向用途", "限定用途", "指定项目", "资助方向", "用于"),
    "receipt": ("票据号", "票据编号", "收据号", "捐赠票据", "凭证号", "票据"),
    "anon": ("是否匿名", "匿名", "是否公开", "公开方式"),
    "note": ("备注", "说明", "其他"),
}
INCOME_ORDER = ["date", "donor", "kind", "amount", "goods", "qty", "price", "use", "receipt", "anon", "note"]

EXPENSE_ALIASES = {
    "date": ("日期", "支出日期", "付款日期", "拨付日期", "发放日期"),
    "project": ("项目", "项目名称", "支出项目", "资助项目", "用途", "科目"),
    "use": ("用途", "支出用途", "资金用途", "说明", "事由"),
    "amount": ("金额", "支出金额", "金额元", "拨付金额"),
    "payee": ("受益人", "受助人", "接收方", "收款单位", "受赠人", "受益对象"),
    "voucher": ("凭证号", "凭证编号", "单据号", "发票号", "凭证", "付款凭证"),
    "note": ("备注", "说明"),
}
EXPENSE_ORDER = ["date", "project", "use", "amount", "payee", "voucher", "note"]

INCOME_NAME = {"date": "日期", "donor": "捐赠人", "kind": "类型", "amount": "金额", "goods": "品名",
               "qty": "数量", "price": "单价", "use": "指定用途", "receipt": "票据号",
               "anon": "是否匿名", "note": "备注"}
EXPENSE_NAME = {"date": "日期", "project": "项目", "use": "用途", "amount": "金额",
                "payee": "受益人", "voucher": "凭证号", "note": "备注"}

GOODS_WORDS = ("物资", "实物", "物品", "货物", "捐赠物")
CASH_WORDS = ("现金", "款项", "货币", "转账", "汇款", "捐款", "资金")
YES_WORDS = {"是", "匿名", "y", "yes", "true", "1", "要", "不公开"}

PUNCT = re.compile(r"[\s　，。、；：？！“”‘’（）()《》〈〉【】\[\]{}<>·…—–_/\\|@#$%^&*+=~`'\",.!?;:-]+")


def clean_text(v):
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


def norm(h):
    s = unicodedata.normalize("NFKC", str(h or "")).lower().replace(" ", "")
    return re.sub(r"[（(][^）)]*[）)]", "", s).replace("：", "").replace(":", "")


def norm_key(s):
    s = unicodedata.normalize("NFKC", clean_text(s)).lower()
    return PUNCT.sub("", s)


def detect_columns(headers, aliases):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    order = list(aliases)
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


def find_header(rows, aliases):
    best = (-1, 0, {})
    for i, r in enumerate(rows[:20]):
        cols = detect_columns(r, aliases)
        if len(cols) > best[0]:
            best = (len(cols), i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    f = hk.need_file(str(f), ".xlsx", ".xlsm", ".csv")
    if f.suffix.lower() == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return f, [("CSV", [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if f.suffix.lower() == ".xls":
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
        return f, out
    finally:
        wb.close()


def pick_sheet(book, sheet, aliases, needed, what, names_map):
    if sheet:
        hit = [x for x in book if x[0] == sheet]
        if not hit:
            raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(x[0] for x in book)}")
        book = hit
    best = None
    for name, rows in book:
        hrow, cols = find_header(rows, aliases)
        if all(k in cols for k in needed):
            cand = (len(cols), name, rows, hrow, cols)
            if best is None or cand[0] > best[0]:
                best = cand
    if best is None:
        raise hk.UserError(f"没认出{what}的表头：至少要能认出「" + "、".join(
            names_map.get(k, k) for k in needed) + "」这几列")
    return best[1], best[2], best[3], best[4]


# ---------- 日期和数字 ----------

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)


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
            return EXCEL_EPOCH + timedelta(days=x)
        return None
    m = DATE_RE.search(str(v))
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        if m.group("y8"):
            return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None
    return None


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = unicodedata.normalize("NFKC", str(v)).strip().replace(",", "").replace(" ", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "NA", "--", "待定"):
        return None
    s = s.replace("元", "").replace("￥", "").replace("¥", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s)
    if not m:
        return None
    x = float(m.group(0))
    return -x if neg else x


def q(x):
    """金额四舍五入到分（不是银行家舍入）"""
    if x is None:
        return None
    return float(Decimal(str(x)).quantize(CENT, rounding=ROUND_HALF_UP))


def dstr(d):
    return d.isoformat() if d else ""


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def num(x):
    if x is None:
        return "?"
    return str(int(x)) if abs(x - int(x)) < 1e-9 else f"{x:g}"


def is_total_row(row):
    vals = [str(v).strip() for v in row if str(v if v is not None else "").strip()]
    return bool(vals) and re.match(r"^(合计|小计|总计|累计|本页合计|承前页|过次页)", vals[0])


# ---------- 读数据 ----------

def load_incomes(f, sheet=None):
    af, book = open_book(f, sheet)
    name, rows, hrow, cols = pick_sheet(book, sheet, INCOME_ALIASES, ["donor"], "捐赠记录", INCOME_NAME)
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if is_total_row(row):
            continue

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        donor = clean_text(g("donor"))
        if not donor:
            continue
        out.append({
            "row": i + 1,
            "date": parse_date(g("date")),
            "date_raw": clean_text(g("date")),
            "donor": donor,
            "kind_raw": clean_text(g("kind")),
            "amount_raw": to_num(g("amount")),
            "goods": clean_text(g("goods")),
            "qty": to_num(g("qty")),
            "price": to_num(g("price")),
            "use": clean_text(g("use")),
            "receipt": clean_text(g("receipt")),
            "anon": norm(g("anon")) in YES_WORDS,
            "note": clean_text(g("note")),
        })
    if not out:
        raise hk.UserError(f"{af.name} 里没读到捐赠记录：确认表头下面有数据行")
    return af, name, cols, out


def load_expenses(f, sheet=None):
    af, book = open_book(f, sheet)
    name, rows, hrow, cols = pick_sheet(book, sheet, EXPENSE_ALIASES, ["amount"], "支出记录", EXPENSE_NAME)
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if is_total_row(row):
            continue

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        amt = to_num(g("amount"))
        if amt is None and not clean_text(g("project")) and not clean_text(g("payee")):
            continue
        out.append({
            "row": i + 1,
            "date": parse_date(g("date")),
            "date_raw": clean_text(g("date")),
            "project": clean_text(g("project")) or clean_text(g("use")) or "未填项目",
            "use": clean_text(g("use")),
            "amount_raw": amt,
            "payee": clean_text(g("payee")),
            "voucher": clean_text(g("voucher")),
            "note": clean_text(g("note")),
        })
    if not out:
        raise hk.UserError(f"{af.name} 里没读到支出记录：确认表头下面有数据行")
    return af, name, cols, out


def kind_of(rec):
    k = rec["kind_raw"]
    if any(w in k for w in GOODS_WORDS):
        return "物资"
    if any(w in k for w in CASH_WORDS):
        return "现金"
    if rec["goods"] or (rec["qty"] is not None and rec["amount_raw"] is None):
        return "物资"
    return "现金"


def value_income(rec):
    """返回 (折价金额或 None, 说明)；物资没填单价就是 None + 未折价"""
    kind = rec["kind"]
    amt = rec["amount_raw"]
    if kind == "物资":
        calc = None
        if rec["qty"] is not None and rec["price"] is not None:
            calc = q(float(Decimal(str(rec["qty"])) * Decimal(str(rec["price"]))))
        if amt is None:
            if calc is None:
                return None, "未折价"
            return calc, ""
        if calc is not None and abs(calc - q(amt)) > 0.005:
            return q(amt), f"金额按填的 {money(q(amt))} 算，单价×数量是 {money(calc)}"
        return q(amt), ""
    if amt is None and rec["qty"] is not None and rec["price"] is not None:
        return q(float(Decimal(str(rec["qty"])) * Decimal(str(rec["price"])))), "按单价×数量折算"
    if amt is None:
        return None, "金额缺失"
    return q(amt), ""


# ---------- 汇总 ----------

def build(incomes, expenses):
    for r in incomes:
        r["kind"] = kind_of(r)
        r["value"], r["value_note"] = value_income(r)
        r["ym"] = r["date"].year if r["date"] else None

    for r in expenses:
        r["value"] = q(r["amount_raw"]) if r["amount_raw"] is not None else None

    total_cash = q(sum(r["value"] for r in incomes if r["kind"] == "现金" and r["value"] is not None) or 0)
    total_goods = q(sum(r["value"] for r in incomes if r["kind"] == "物资" and r["value"] is not None) or 0)
    total_income = q(total_cash + total_goods)
    total_expense = q(sum(r["value"] for r in expenses if r["value"] is not None) or 0)
    balance = q(total_income - total_expense)

    # 按捐赠人
    donors = {}
    for r in incomes:
        d = donors.setdefault(r["donor"], {"count": 0, "cash": 0.0, "goods": 0.0, "total": 0.0,
                                           "uses": {}, "anon": r["anon"], "unpriced": 0})
        d["count"] += 1
        if r["value"] is not None:
            if r["kind"] == "现金":
                d["cash"] += r["value"]
            else:
                d["goods"] += r["value"]
            d["total"] += r["value"]
        if r["value"] is None and r["value_note"] == "未折价":
            d["unpriced"] += 1
        if r["use"]:
            d["uses"][r["use"]] = d["uses"].get(r["use"], 0.0) + (r["value"] or 0)
    for d in donors.values():
        d["cash"] = q(d["cash"])
        d["goods"] = q(d["goods"])
        d["total"] = q(d["total"])
        d["pct"] = (d["total"] / total_income) if total_income else 0

    # 按用途 / 项目
    designated = {}
    for r in incomes:
        if r["use"] and r["value"] is not None:
            p = designated.setdefault(r["use"], {"amount": 0.0, "donors": []})
            p["amount"] += r["value"]
            if r["donor"] not in p["donors"]:
                p["donors"].append(r["donor"])
    spent = {}
    for r in expenses:
        if r["value"] is not None:
            spent[r["project"]] = spent.get(r["project"], 0.0) + r["value"]
    projects = {}
    for p in set(designated) | set(spent):
        d = designated.get(p, {"amount": 0.0, "donors": []})
        s = q(spent.get(p, 0.0))
        a = q(d["amount"])
        over = q(s - a) if s > a + 0.004 else 0.0
        projects[p] = {"designated": a, "spent": s, "over": over,
                       "left": q(a - s), "donors": d["donors"],
                       "over_flag": a > 0 and s > a + 0.004}

    # 年度
    years = {}
    for r in incomes:
        y = r["ym"] or 0
        d = years.setdefault(y, {"cash": 0.0, "goods": 0.0, "expense": 0.0, "no_voucher": 0,
                                 "unpriced": 0})
        if r["value"] is not None:
            if r["kind"] == "现金":
                d["cash"] += r["value"]
            else:
                d["goods"] += r["value"]
        elif r["value_note"] == "未折价":
            d["unpriced"] += 1
    for r in expenses:
        y = (r["date"].year if r["date"] else 0)
        d = years.setdefault(y, {"cash": 0.0, "goods": 0.0, "expense": 0.0, "no_voucher": 0,
                                 "unpriced": 0})
        if r["value"] is not None:
            d["expense"] += r["value"]
        if not r["voucher"]:
            d["no_voucher"] += 1
    cum = 0.0
    year_rows = []
    for y in sorted(years, key=lambda x: (x == 0, x)):
        d = years[y]
        inc = q(d["cash"] + d["goods"])
        exp = q(d["expense"])
        cum = q(cum + inc - exp)
        year_rows.append({"year": y, "cash": q(d["cash"]), "goods": q(d["goods"]), "income": inc,
                          "expense": exp, "net": q(inc - exp), "cum": cum,
                          "no_voucher": d["no_voucher"], "unpriced": d["unpriced"]})

    # 异常
    issues = []
    for r in incomes:
        if not r["date"]:
            issues.append(("⚠", "日期缺失", r, f"{r['donor']} 的捐赠日期认不出（填的是「{r['date_raw']}」）",
                           "补成 2026-03-05 这种格式，年度汇总才分得对。"))
        if r["value"] is None:
            if r["value_note"] == "未折价":
                issues.append(("⚠", "物资未折价", r,
                               f"{r['donor']} 捐的「{r['goods']}」{num(r['qty'])} 件没填单价，"
                               f"不计入金额，只在公示表列数量", "补单价或按评估价填金额，补完重跑。"))
            else:
                issues.append(("✘", "金额缺失", r, f"{r['donor']} 的捐赠没有金额",
                               "补金额；物资按单价×数量或评估价折算。"))
        if not r["receipt"]:
            issues.append(("⚠", "票据缺失", r, f"{r['donor']} 的捐赠没有票据号",
                           "补开捐赠票据；公示时票据号可以只留后四位。"))
        if r["value_note"] and r["value_note"] not in ("未折价", "金额缺失") and "按填的" in r["value_note"]:
            issues.append(("·", "折价不一致", r, f"{r['donor']}：{r['value_note']}", "确认以金额为准还是按单价×数量。"))
    for r in expenses:
        if r["value"] is None:
            issues.append(("✘", "金额缺失", r, f"{r['project']} 的支出没有金额", "补金额。"))
        if not r["voucher"]:
            issues.append(("⚠", "凭证缺失", r, f"{r['project']} {money(r['value'])} 没有凭证号",
                           "补凭证号（付款单、发票或签收单），不然审计时说不清这笔钱去哪了。"))
        if not r["date"]:
            issues.append(("⚠", "日期缺失", r, f"{r['project']} 的支出日期认不出", "补日期。"))
    if balance < -0.004:
        issues.append(("✘", "余额为负", None, f"支出 {money(total_expense)} 超过收入 {money(total_income)}，"
                                              f"余额 {money(balance)}", "核对是不是漏记了捐赠收入，或支出重复记账；"
                                                                        "余额为负不能对外公示。"))
    for p, d in projects.items():
        if d["over_flag"]:
            issues.append(("✘", "超指定用途", None,
                           f"「{p}」指定 {money(d['designated'])}，实际支出 {money(d['spent'])}，"
                           f"超 {money(d['over'])}",
                           "把超出的部分改由非指定捐赠承担，或补捐赠人书面同意。"))

    return {"income": incomes, "expense": expenses, "cash": total_cash, "goods": total_goods,
            "total_income": total_income, "total_expense": total_expense, "balance": balance,
            "donors": donors, "projects": projects, "years": year_rows, "issues": issues}


# ---------- 输出 ----------

def _head(ws, row, headers, widths):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(headers, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def _title(ws, text, span):
    from openpyxl.styles import Font
    ws.cell(1, 1, text).font = Font(bold=True, size=12)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(2, span))


def _money_cells(ws, cols):
    for j in cols:
        for i in range(3, ws.max_row + 1):
            c = ws.cell(i, j)
            if isinstance(c.value, (int, float)):
                c.number_format = "#,##0.00"


def _pct_cells(ws, cols):
    for j in cols:
        for i in range(3, ws.max_row + 1):
            c = ws.cell(i, j)
            if isinstance(c.value, (int, float)):
                c.number_format = "0.0%"


def public_name(r):
    return "爱心人士" if r["anon"] else r["donor"]


def write_ledger(out, d, all_anon=False):
    from openpyxl import Workbook
    wb = Workbook()

    # 1 收入明细
    ws = wb.active
    ws.title = "收入明细"
    heads = ["序号", "日期", "捐赠人", "类型", "现金金额", "品名", "数量", "单价", "物资折价",
             "金额合计", "指定用途", "票据号", "是否匿名", "备注"]
    _title(ws, "捐赠收入明细（按日期排）", len(heads))
    _head(ws, 2, heads, [6, 12, 14, 8, 14, 14, 8, 10, 12, 12, 14, 14, 10, 30])
    ws.freeze_panes = "A3"
    rows = sorted(d["income"], key=lambda r: (r["date"] or date.min, r["row"]))
    for i, r in enumerate(rows, 1):
        ws.append([i, dstr(r["date"]), r["donor"], r["kind"],
                   r["value"] if r["kind"] == "现金" else None,
                   r["goods"], r["qty"], r["price"],
                   r["value"] if r["kind"] == "物资" else None, r["value"],
                   r["use"], r["receipt"], "是" if r["anon"] else "否",
                   r["value_note"] or r["note"]])
    _money_cells(ws, (5, 8, 9, 10))

    # 2 支出明细
    ws = wb.create_sheet("支出明细")
    heads = ["序号", "日期", "项目", "用途", "金额", "受益人", "凭证号", "备注"]
    _title(ws, "捐赠支出明细（按日期排）", len(heads))
    _head(ws, 2, heads, [6, 12, 16, 20, 14, 18, 14, 30])
    ws.freeze_panes = "A3"
    rows = sorted(d["expense"], key=lambda r: (r["date"] or date.min, r["row"]))
    for i, r in enumerate(rows, 1):
        ws.append([i, dstr(r["date"]), r["project"], r["use"], r["value"], r["payee"],
                   r["voucher"], r["note"] or ("凭证缺失" if not r["voucher"] else "")])
    _money_cells(ws, (5,))

    # 3 余额与年度汇总
    ws = wb.create_sheet("余额与年度汇总")
    heads = ["年度", "现金收入", "物资折价", "收入合计", "支出合计", "当年结余", "累计余额",
             "凭证缺失", "未折价笔数", "备注"]
    _title(ws, "年度收支与余额", len(heads))
    _head(ws, 2, heads, [10, 14, 14, 14, 14, 14, 14, 10, 10, 30])
    ws.freeze_panes = "A3"
    for y in d["years"]:
        ws.append([y["year"] if y["year"] else "未填日期", y["cash"], y["goods"], y["income"],
                   y["expense"], y["net"], y["cum"], y["no_voucher"], y["unpriced"], ""])
    ws.append(["合计", d["cash"], d["goods"], d["total_income"], d["total_expense"],
               q(d["total_income"] - d["total_expense"]), d["balance"],
               sum(y["no_voucher"] for y in d["years"]), sum(y["unpriced"] for y in d["years"]), ""])
    from openpyxl.styles import Font
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
    _money_cells(ws, (2, 3, 4, 5, 6, 7))
    r = ws.max_row + 2
    ws.cell(r, 1, "口径：余额 = 累计收入（现金 + 物资折价）− 累计支出；未折价物资不计入金额，只计笔数。").font = Font(italic=True)

    # 4 按捐赠人
    ws = wb.create_sheet("按捐赠人")
    heads = ["捐赠人", "笔数", "现金", "物资折价", "合计", "占比", "未折价笔数", "指定用途"]
    _title(ws, "按捐赠人汇总", len(heads))
    _head(ws, 2, heads, [16, 8, 14, 14, 14, 10, 12, 30])
    ws.freeze_panes = "A3"
    for name, x in sorted(d["donors"].items(), key=lambda kv: (-kv[1]["total"], kv[0])):
        ws.append([name, x["count"], x["cash"], x["goods"], x["total"], x["pct"], x["unpriced"],
                   "、".join(f"{k} {money(v)}" for k, v in x["uses"].items()) or "—"])
    _money_cells(ws, (3, 4, 5))
    _pct_cells(ws, (6,))

    # 5 按用途
    ws = wb.create_sheet("按用途")
    heads = ["项目/用途", "指定金额", "实际支出", "结余", "是否超支", "超出金额", "捐赠人"]
    _title(ws, "按指定用途核对：指定多少、花了多少、超没超", len(heads))
    _head(ws, 2, heads, [18, 14, 14, 14, 10, 14, 24])
    ws.freeze_panes = "A3"
    for p, x in sorted(d["projects"].items(), key=lambda kv: (-kv[1]["spent"], kv[0])):
        ws.append([p, x["designated"], x["spent"], x["left"],
                   "超支" if x["over_flag"] else ("未超" if x["designated"] else "无指定"),
                   x["over"] if x["over_flag"] else 0.0, "、".join(x["donors"]) or "—"])
    _money_cells(ws, (2, 3, 4, 6))

    # 6 异常清单
    ws = wb.create_sheet("异常清单")
    heads = ["序号", "级别", "类型", "对象", "说明", "怎么改"]
    _title(ws, f"异常清单（{len(d['issues'])} 条）", len(heads))
    _head(ws, 2, heads, [6, 8, 14, 22, 60, 50])
    ws.freeze_panes = "A3"
    for i, (lv, kind, rec, what, fix) in enumerate(d["issues"], 1):
        who = rec["donor"] if rec and "donor" in rec else (rec["project"] if rec else "全表")
        ws.append([i, lv, kind, who, what, fix])

    # 7 公示表
    ws = wb.create_sheet("公示表")
    heads = ["序号", "捐赠人", "日期", "类型", "金额（元）", "指定用途", "票据号", "说明"]
    _title(ws, "捐赠公示表（匿名捐赠显示为「爱心人士」，可直接对外公示）", len(heads))
    _head(ws, 2, heads, [6, 16, 12, 8, 14, 16, 16, 30])
    ws.freeze_panes = "A3"
    rows = sorted(d["income"], key=lambda r: (r["date"] or date.min, r["row"]))
    for i, r in enumerate(rows, 1):
        nm = "爱心人士" if (all_anon or r["anon"]) else r["donor"]
        amt = r["value"]
        note = r["value_note"] or r["note"]
        if amt is None and r["kind"] == "物资":
            note = f"{r['goods']} {num(r['qty'])} 件，未折价"
        tail = note
        ws.append([i, nm, dstr(r["date"]), r["kind"], amt, r["use"], r["receipt"], tail])
    _money_cells(ws, (5,))

    wb.save(str(out))


# ---------- 主命令 ----------

def cmd_ledger(a):
    inf, iname, icols, incomes = load_incomes(a.income, a.income_sheet)
    ef, ename, ecols, expenses = load_expenses(a.expense, a.expense_sheet)
    d = build(incomes, expenses)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "捐赠台账.xlsx")
    write_ledger(out, d, all_anon=a.anonymous)

    unpriced = [r for r in incomes if r["value"] is None and r["kind"] == "物资"]
    print(f"读到：{inf.name}（工作表「{iname}」，{len(incomes)} 笔捐赠）、"
          f"{ef.name}（工作表「{ename}」，{len(expenses)} 笔支出）")
    print(f"\n一、收支")
    print(f"  现金 {money(d['cash'])} + 物资折价 {money(d['goods'])} = 累计收入 {money(d['total_income'])}")
    print(f"  支出 {money(d['total_expense'])}，余额 {money(d['balance'])}"
          + ("（余额为负，先核对）" if d["balance"] < -0.004 else ""))
    if unpriced:
        print(f"  未折价物资 {len(unpriced)} 笔："
              + "、".join(f"{r['donor']}「{r['goods']}」{num(r['qty'])} 件" for r in unpriced)
              + "，不计入金额，已单列")

    print("\n二、按捐赠人")
    for name, x in sorted(d["donors"].items(), key=lambda kv: (-kv[1]["total"], kv[0]))[:10]:
        tail = f"，含未折价物资 {x['unpriced']} 笔" if x["unpriced"] else ""
        print(f"  {name}：{x['count']} 笔，合计 {money(x['total'])}（{x['pct']:.1%}）"
              + ("，匿名" if x["anon"] else "") + tail)

    print("\n三、指定用途")
    for p, x in sorted(d["projects"].items(), key=lambda kv: (-kv[1]["spent"], kv[0])):
        if not x["designated"]:
            print(f"  {p}：没有指定金额，支出 {money(x['spent'])}（不做超支判断）")
            continue
        tail = f"，超 {money(x['over'])}" if x["over_flag"] else ""
        print(f"  {p}：指定 {money(x['designated'])}，支出 {money(x['spent'])}，"
              f"结余 {money(x['left'])}{tail}")

    if d["issues"]:
        print("\n四、异常")
        for lv, kind, rec, what, fix in d["issues"][:10]:
            print(f"  {lv} {kind}：{what}")
        if len(d["issues"]) > 10:
            print(f"  …… 还有 {len(d['issues']) - 10} 条，见「异常清单」")

    print(f"\n已生成：{out}")
    print("    7 张表：收入明细、支出明细、余额与年度汇总、按捐赠人、按用途、异常清单、公示表")
    print(f"    公示表{'已全部匿名（--anonymous）' if a.anonymous else '只把标了匿名的显示为「爱心人士」'}")
    return 0


# ---------- 示例 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    ifile = hk.new_path(out_dir / "捐赠记录.xlsx")
    efile = hk.new_path(out_dir / "支出记录.xlsx")

    incomes = [
        (date(2026, 3, 5), "甲", "现金", 60000, "", None, None, "项目A", "JZ-2026-001", "否", ""),
        (date(2026, 4, 12), "乙", "现金", 40000, "", None, None, "项目B", "JZ-2026-002", "是", "捐赠人要求匿名"),
        (date(2026, 5, 20), "丙", "物资", None, "文具套装", 200, 100, "", "JZ-2026-003", "否", "200 套 × 100 元"),
        (date(2026, 6, 8), "丁", "物资", None, "图书", 500, None, "图书角", "JZ-2026-004", "否",
         "500 册，单价待评估，未折价"),
    ]
    expenses = [
        (date(2026, 7, 15), "项目A", "助学款发放", 60000, "某小学 30 名学生", "PZ-2026-001", ""),
        (date(2026, 9, 10), "项目B", "社区图书角采购", 20000, "某社区服务中心", "", "凭证还没归档"),
    ]

    def fill(ws, title, heads, rows, widths):
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=12)
        for j, h in enumerate(heads, 1):
            c = ws.cell(2, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DCE6F1")
            c.alignment = Alignment(horizontal="center")
        for i, r in enumerate(rows, 3):
            for j, v in enumerate(r, 1):
                c = ws.cell(i, j, v)
                if j == 1 and not isinstance(v, str):
                    c.number_format = "yyyy-mm-dd"
                elif isinstance(v, (int, float)):
                    c.number_format = "#,##0.00"
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A3"

    wb = Workbook()
    ws = wb.active
    ws.title = "捐赠记录"
    fill(ws, "示例捐赠记录（捐赠人用化名，金额只用来试算）",
         ["日期", "捐赠人", "类型", "金额", "品名", "数量", "单价", "指定用途", "票据号", "是否匿名", "备注"],
         incomes, [12, 10, 8, 12, 14, 8, 8, 12, 16, 10, 26])
    wb.save(str(ifile))

    wb = Workbook()
    ws = wb.active
    ws.title = "支出记录"
    fill(ws, "示例支出记录（项目 A 支出 6 万、项目 B 支出 2 万）",
         ["日期", "项目", "用途", "金额", "受益人", "凭证号", "备注"],
         expenses, [12, 12, 20, 12, 22, 16, 24])
    wb.save(str(efile))

    print(f"已存：{ifile}（{len(incomes)} 笔捐赠）、{efile}（{len(expenses)} 笔支出）")
    print("这份示例的手算是：")
    print("  · 现金 10 万（甲 6 万、乙 4 万）+ 物资 2 万（200 套 × 100 元）= 累计收入 12 万")
    print("  · 支出 8 万（项目 A 6 万、项目 B 2 万）→ 余额 4 万")
    print("  · 甲 6 万指定项目 A，A 实际支出 6 万，不超；要是 A 花了 7 万，会标「超指定用途 1 万」")
    print("  · 乙选了匿名，公示表显示「爱心人士」")
    print("  · 丁捐图书 500 册没填单价 → 标「未折价」，不计入金额，只列数量")
    print("  · 项目 B 的支出没填凭证号 → 标「凭证缺失」")
    print("\n接着跑：ledger 捐赠记录.xlsx 支出记录.xlsx")
    return 0


# ---------- 自检 ----------

def _inc(donor, amount, kind="现金", goods="", qty=None, price=None, use="", receipt="T1", anon=False):
    return {"row": 0, "date": date(2026, 1, 1), "date_raw": "2026-01-01", "donor": donor,
            "kind_raw": kind, "amount_raw": amount, "goods": goods, "qty": qty, "price": price,
            "use": use, "receipt": receipt, "anon": anon, "note": ""}


def _exp(project, amount, voucher="PZ1", date_=date(2026, 2, 1), payee="某学校"):
    return {"row": 0, "date": date_, "date_raw": str(date_), "project": project, "use": "",
            "amount_raw": amount, "payee": payee, "voucher": voucher, "note": ""}


def selftest():
    checks = []

    def ok(cond, label):
        checks.append((bool(cond), label))

    incomes = [_inc("甲", 60000, use="项目A", receipt="JZ-1"),
               _inc("乙", 40000, use="项目B", receipt="JZ-2", anon=True),
               _inc("丙", None, kind="物资", goods="文具套装", qty=200, price=100, receipt="JZ-3")]
    expenses = [_exp("项目A", 60000, "PZ-1"), _exp("项目B", 20000, "")]
    d = build(incomes, expenses)
    ok(d["cash"] == 100000, "现金收入 10 万（甲 6 万 + 乙 4 万）")
    ok(d["goods"] == 20000, "物资折价 2 万（200 × 100）")
    ok(d["total_income"] == 120000, "累计收入 12 万")
    ok(d["total_expense"] == 80000, "支出 8 万（项目 A 6 万 + 项目 B 2 万）")
    ok(d["balance"] == 40000, "余额 4 万")
    ok(d["donors"]["甲"]["total"] == 60000 and d["donors"]["乙"]["total"] == 40000,
       "按捐赠人：甲 6 万、乙 4 万")
    a = d["projects"]["项目A"]
    ok(a["designated"] == 60000 and a["spent"] == 60000 and not a["over_flag"],
       "项目 A 指定 6 万、支出 6 万，不超")

    d2 = build([_inc("甲", 60000, use="项目A", receipt="JZ-1")], [_exp("项目A", 70000, "PZ-1")])
    ok(d2["projects"]["项目A"]["over_flag"] and d2["projects"]["项目A"]["over"] == 10000,
       "项目 A 支出 7 万 → 超指定用途 1 万")
    ok(any(k == "超指定用途" for _, k, *_ in d2["issues"]), "超指定用途进异常清单")

    ok(any(k == "凭证缺失" for _, k, *_ in d["issues"]), "支出没凭证号 → 标凭证缺失")
    d3 = build([_inc("甲", 10000, receipt="JZ-1")], [_exp("项目A", 13000, "PZ-1")])
    ok(d3["balance"] == -3000 and any(k == "余额为负" for _, k, *_ in d3["issues"]),
       "支出超过收入 → 余额为负并报异常")

    d4 = build([_inc("丁", None, kind="物资", goods="图书", qty=500, price=None, receipt="JZ-4")], [])
    ok(d4["total_income"] == 0 and d4["income"][0]["value"] is None, "物资没填单价 → 不计入金额")
    ok(any(k == "物资未折价" for _, k, *_ in d4["issues"]), "物资没填单价 → 标未折价")
    ok(d4["income"][0]["qty"] == 500, "未折价物资仍保留数量 500 册")

    d5 = build([_inc("戊", 1000, anon=True, receipt="JZ-5")], [])
    ok(public_name(d5["income"][0]) == "爱心人士", "匿名捐赠在公示表显示为爱心人士")

    d6 = build([_inc("己", None, kind="物资", goods="书包", qty=3, price=33.335, receipt="JZ-6")], [])
    ok(d6["goods"] == 100.01 and q(0.005) == 0.01 and q(-0.005) == -0.01,
       "金额四舍五入到分：3 × 33.335 = 100.01，0.005 → 0.01")
    ok(d["years"][0]["income"] == 120000 and d["years"][0]["expense"] == 80000
       and d["years"][0]["cum"] == 40000, "年度汇总：2026 年收入 12 万、支出 8 万、累计余额 4 万")
    return checks


def cmd_check(a):
    print("捐赠台账自检")
    print("=" * 46)
    print("一、内置算例（手算核对）")
    checks = selftest()
    for okv, label in checks:
        print(f"  {'✔' if okv else '✘'} {label}")
    good = sum(1 for okv, _ in checks if okv)
    print(f"  {good}/{len(checks)} 项通过")
    if a.income and a.expense:
        inf, iname, icols, incomes = load_incomes(a.income, a.income_sheet)
        ef, ename, ecols, expenses = load_expenses(a.expense, a.expense_sheet)
        d = build(incomes, expenses)
        print(f"\n二、试算：{inf.name}（{len(incomes)} 笔）+ {ef.name}（{len(expenses)} 笔）")
        print(f"  收入 {money(d['total_income'])}，支出 {money(d['total_expense'])}，"
              f"余额 {money(d['balance'])}，异常 {len(d['issues'])} 条")
        print("  ✔ 数据能读、能算；要正式出表跑 ledger。")
    else:
        print("\n没给捐赠和支出文件：只跑了内置算例。要试算自己的数据：check 捐赠记录.xlsx 支出记录.xlsx")
    return 0 if good == len(checks) else 2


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
    print("CSV 用标准库读，Excel 用 openpyxl；金额用 decimal 四舍五入到分，本技能不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="dl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("ledger", help="算收支、按捐赠人和用途汇总，出 捐赠台账.xlsx（7 张表）")
    c.add_argument("income", help="捐赠记录（xlsx/csv）：日期、捐赠人、类型、金额或品名数量单价、指定用途、票据号")
    c.add_argument("expense", help="支出记录（xlsx/csv）：日期、项目、用途、金额、受益人、凭证号")
    c.add_argument("--income-sheet", help="捐赠记录在第几张表")
    c.add_argument("--expense-sheet", help="支出记录在第几张表")
    c.add_argument("--anonymous", action="store_true", help="公示表里所有捐赠人都匿名显示")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例：捐赠记录.xlsx + 支出记录.xlsx")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="自检：内置手算断言 + 可选试算自己的数据")
    c.add_argument("income", nargs="?", help="捐赠记录（可选）")
    c.add_argument("expense", nargs="?", help="支出记录（可选）")
    c.add_argument("--income-sheet", help="捐赠记录在第几张表")
    c.add_argument("--expense-sheet", help="支出记录在第几张表")

    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
