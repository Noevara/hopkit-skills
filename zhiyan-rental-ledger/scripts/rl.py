"""设备租赁台账：读租赁合同台账（合同号、客户、设备、数量、单价、计租方式 按天/按月、起租日、
约定退租日、押金、结算日）和收租记录、退租记录，算应收租金（按实际台天或整月）、已收、欠租、
超期天数和超期租金、押金应退（扣损坏赔偿），标超期未退、欠租、押金不足、退租超过在租数量；
出台账 Excel、对账单、欠租清单和计租明细。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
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

DISCLAIM = ("租赁台账只按合同和收租/退租记录上的日期、数量、单价算：租金口径（含不含税、"
            "超期怎么算、押金怎么退）以合同为准，脚本按表上写的算，不改合同。")

OT_MULT = 2.0        # 超期租金默认按 2 倍单价

# ---------- 表头 ----------

ALIASES_CON = {
    "no": ("合同号", "合同编号", "租赁合同号", "合同", "单号"),
    "cust": ("客户", "客户名称", "承租方", "租赁方", "客户方", "单位", "承租单位"),
    "dev": ("设备", "设备名称", "设备型号", "品名", "租赁物", "机具", "物资名称"),
    "qty": ("数量", "台数", "租用数量", "台", "租出数量"),
    "price": ("单价", "日租金", "租金单价", "价格", "租金", "单价元", "每天租金", "月租金"),
    "mode": ("计租方式", "计租", "租金方式", "计租单位", "结算方式", "计费方式", "计价方式"),
    "start": ("起租日", "起租日期", "开始日", "租出日", "起租", "起租时间"),
    "agree": ("约定退租日", "约定退租日期", "退租日", "约定归还日", "到期日", "约定结束日",
              "合同到期日", "计划退租日"),
    "deposit": ("押金", "保证金", "押金金额", "押金元"),
    "settle": ("结算日", "计租截止日", "结算日期", "截止日", "结算至", "计租至"),
    "status": ("状态", "合同状态"),
    "note": ("备注", "说明"),
}
ALIASES_REC = {
    "no": ("合同号", "合同编号", "租赁合同号", "合同", "单号"),
    "date": ("日期", "收款日", "收款日期", "到账日", "交款日"),
    "amount": ("金额", "收款金额", "已收", "实收", "转账金额", "收款额"),
    "note": ("备注", "说明", "方式", "付款方式"),
}
ALIASES_RET = {
    "no": ("合同号", "合同编号", "租赁合同号", "合同", "单号"),
    "date": ("日期", "退租日", "退租日期", "归还日", "实际退租日", "归还日期"),
    "qty": ("数量", "退租数量", "台数", "归还数量", "退租台数"),
    "damage": ("损坏赔偿", "赔偿", "损坏赔偿金", "扣款", "维修费", "赔偿金额"),
    "note": ("备注", "说明", "原因"),
}

KIND_ALIASES = {"con": ALIASES_CON, "rec": ALIASES_REC, "ret": ALIASES_RET}
KIND_W = {
    "con": {"no": 4, "cust": 3, "dev": 3, "qty": 2, "price": 3, "mode": 2, "start": 3,
            "agree": 2, "deposit": 2, "settle": 1, "status": 0.5, "note": 0.2},
    "rec": {"no": 4, "date": 3, "amount": 4, "note": 0.2},
    "ret": {"no": 4, "date": 3, "qty": 3, "damage": 2, "note": 0.2},
}
KIND_NAME = {"con": "合同台账", "rec": "收租记录", "ret": "退租记录"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


# ---------- 通用 ----------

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


def find_header(rows, aliases):
    order = list(aliases)
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        if len(cols) > best[0]:
            best = (len(cols), i, cols)
    return best[1], best[2]


def kind_ok(kind, cols):
    if kind == "con":
        return all(r in cols for r in ("no", "start", "qty"))
    if kind == "rec":
        return "no" in cols and "amount" in cols
    return "no" in cols and "date" in cols and "qty" in cols


def kind_score(kind, cols):
    w = KIND_W[kind]
    return sum(w.get(r, 0) for r in cols) + 0.5 * len(cols)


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
    s = str(v).strip()
    m = DATE_RE.search(s)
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
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace("%", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    for u in ("元", "台", "件", "套", "天", "月", "年"):
        s = s.replace(u, "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def q2(x):
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def qty_txt(x):
    if x is None:
        return "—"
    return f"{x:,.0f}" if abs(x - round(x)) < 1e-9 else f"{x:,.2f}"


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def fmt_d(d):
    return "" if d is None else d.isoformat()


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.%]+", str(v)))))
                       for i, v in enumerate(r)))


def mode_of(v):
    s = norm(v)
    if not s:
        return "day"
    if "月" in s:
        return "month"
    return "day"


MODE_TXT = {"day": "按天", "month": "按月"}


# ---------- 读表 ----------

def read_sheets(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        import csv
        import io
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


def pick_kinds(sheets, want):
    best, used = {}, set()
    for kind in ("con", "rec", "ret"):
        if kind not in want:
            continue
        lst = []
        for name, rows in sheets:
            if name in used:
                continue
            hrow, cols = find_header(rows, KIND_ALIASES[kind])
            if hrow is None or not kind_ok(kind, cols):
                continue
            lst.append((kind_score(kind, cols), name, rows, hrow, cols))
        if lst:
            lst.sort(key=lambda x: -x[0])
            best[kind] = lst[0][1:]
            used.add(lst[0][1])
    return best


def parse_contracts(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") or "").strip()
        if not no and not str(g("cust") or "").strip():
            continue
        if no in ("合计", "小计", "总计"):
            continue
        out.append({
            "row": i + 1, "no": no, "cust": str(g("cust") or "").strip(),
            "dev": str(g("dev") or "").strip(), "qty": to_num(g("qty")),
            "price": to_num(g("price")), "mode": mode_of(g("mode")),
            "mode_raw": str(g("mode") or "").strip(),
            "start": parse_date(g("start")), "start_raw": str(g("start") if g("start") is not None else "").strip(),
            "agree": parse_date(g("agree")), "agree_raw": str(g("agree") if g("agree") is not None else "").strip(),
            "deposit": to_num(g("deposit")), "settle": parse_date(g("settle")),
            "settle_raw": str(g("settle") if g("settle") is not None else "").strip(),
            "status": str(g("status") or "").strip(), "note": str(g("note") or "").strip(),
        })
    return out


def parse_receipts(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") or "").strip()
        amt = to_num(g("amount"))
        if not no and amt is None:
            continue
        if no in ("合计", "小计", "总计"):
            continue
        out.append({"row": i + 1, "no": no, "date": parse_date(g("date")),
                    "date_raw": str(g("date") if g("date") is not None else "").strip(),
                    "amount": amt, "note": str(g("note") or "").strip()})
    return out


def parse_returns(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") or "").strip()
        if not no and to_num(g("qty")) is None:
            continue
        if no in ("合计", "小计", "总计"):
            continue
        out.append({"row": i + 1, "no": no, "date": parse_date(g("date")),
                    "date_raw": str(g("date") if g("date") is not None else "").strip(),
                    "qty": to_num(g("qty")), "damage": to_num(g("damage")),
                    "note": str(g("note") or "").strip()})
    return out


# ---------- 计算 ----------

def month_count(s, e):
    """从 s 到 e（不含 e）的月数，不满一个月按一个月"""
    if e <= s:
        return 0
    n = (e.year - s.year) * 12 + (e.month - s.month)
    if e.day > s.day:
        n += 1
    return max(n, 1)


def compute_contract(c, recs, rets, asof, mult=OT_MULT, prorate=False):
    probs = []

    def add(lv, what, fix, row=None):
        probs.append((lv, c["no"] or "（没写合同号）", row or c["row"], what, fix))

    no = c["no"]
    start, agree = c["start"], c["agree"]
    settle = c["settle"] or asof
    qty0 = c["qty"] or 0
    price = c["price"] or 0
    deposit = c["deposit"] or 0

    if start is None:
        add("✘", f"起租日认不出：{c['start_raw']}" if c["start_raw"] else "缺起租日",
            "改成 2026-03-01 这样；没有起租日算不出租金")
        return None, probs
    if qty0 <= 0:
        add("✘", f"数量是 {qty0:g}，不是正数", "补上租出的台数（只写数字）")
    if price <= 0:
        add("✘", f"单价是 {price:g}，不是正数", "补上单价（按天写每天每台多少元，按月写每月每台多少元）")
    if c["settle"] and c["settle"] < start:
        add("⚠", f"结算日 {fmt_d(c['settle'])} 早于起租日 {fmt_d(start)}", "核对日期；结算日不能早于起租日")
    if c["deposit"] is None:
        add("⚠", "押金没填", "补上押金金额；没有押金的填 0")

    # 退租记录：按日期排，超过在租数量的按在租数量算并报异常
    used, active, actual_end = [], qty0, None
    for r in sorted(rets, key=lambda x: (x["date"] or date(1900, 1, 1))):
        if r["date"] is None:
            add("✘", f"退租日认不出：{r['date_raw']}" if r["date_raw"] else "退租记录缺日期",
                "改成 2026-03-11 这样；退租日和数量都要有", r["row"])
            continue
        if r["date"] < start:
            add("⚠", f"退租日 {fmt_d(r['date'])} 早于起租日 {fmt_d(start)}", "核对日期", r["row"])
        eff = r["qty"] if r["qty"] is not None else 0
        if eff <= 0:
            add("⚠", "退租数量没填或不是正数", "补上退了几台", r["row"])
            continue
        if eff > active + 1e-9:
            add("✘", f"退租 {qty_txt(eff)} 台，但当时在租只有 {qty_txt(active)} 台",
                "核对退租记录：退多了按在租数量算，多余的那条多半是记错了合同或数量", r["row"])
            eff = active
        if eff <= 0:
            continue
        used.append({"date": r["date"], "eff": eff, "row": r["row"],
                     "damage": r["damage"] or 0, "note": r["note"]})
        active -= eff
        if active <= 1e-9 and actual_end is None and r["date"] >= start:
            actual_end = r["date"]
    rets = used

    if agree and start and agree < start:
        add("✘", f"约定退租日 {fmt_d(agree)} 早于起租日 {fmt_d(start)}", "核对日期，多半是年份写错")

    base_last = min(settle, agree) if agree else settle
    if base_last < start:
        base_last = start - timedelta(days=1)

    def base_qty(b):
        return max(qty0 - sum(r["eff"] for r in rets if r["date"] <= b), 0)

    base_segs = []
    bounds = [start] + sorted({r["date"] for r in rets if start < r["date"] <= base_last})
    for i, b in enumerate(bounds):
        e = bounds[i + 1] if i + 1 < len(bounds) else base_last + timedelta(days=1)
        if e <= b:
            continue
        q = base_qty(b)
        if q <= 0:
            continue
        days = (e - b).days
        if c["mode"] == "month":
            units = days / 30.0 if prorate else month_count(b, e)
        else:
            units = days
        base_segs.append({"kind": "正常", "start": b, "end": e - timedelta(days=1), "days": days,
                          "qty": q, "units": units, "price": price, "mult": 1,
                          "amount": units * q * price})
    base_units = sum(s["units"] * s["qty"] for s in base_segs)
    base_rent = sum(s["amount"] for s in base_segs)

    ot_segs, ot_last = [], None
    if agree and settle > agree:
        first = agree + timedelta(days=1)
        last = min(settle, actual_end) if actual_end else settle
        if last >= first:
            ot_last = last
            bounds = [first] + sorted({r["date"] for r in rets if first < r["date"] < last})
            for i, b in enumerate(bounds):
                e = bounds[i + 1] if i + 1 < len(bounds) else last + timedelta(days=1)
                if e <= b:
                    continue
                q = max(qty0 - sum(r["eff"] for r in rets if r["date"] < b), 0)
                if q <= 0:
                    continue
                days = (e - b).days
                if c["mode"] == "month":
                    units = days / 30.0 if prorate else month_count(b, e)
                else:
                    units = days
                ot_segs.append({"kind": "超期", "start": b, "end": e - timedelta(days=1), "days": days,
                                "qty": q, "units": units, "price": price, "mult": mult,
                                "amount": units * q * price * mult})
    ot_units = sum(s["units"] * s["qty"] for s in ot_segs)
    ot_rent = sum(s["amount"] for s in ot_segs)
    ot_days = (ot_last - agree).days if ot_last else 0

    total = q2(base_rent + ot_rent)
    received = q2(sum(r["amount"] or 0 for r in recs))
    owed = q2(max(total - received, 0))
    overpaid = q2(max(received - total, 0))
    damage = q2(sum(r["damage"] or 0 for r in rets))
    refund = q2(max(deposit - damage, 0))
    refund_net = q2(max(deposit - damage - owed, 0))
    deposit_short = q2(deposit - damage - owed) < 0

    if active > 1e-9:
        if agree and settle > agree:
            status = "超期未退"
        else:
            status = "在租"
    elif actual_end and agree and actual_end > agree:
        status = "超期已退"
    else:
        status = "已退租"

    flags = []
    if owed > 0.004:
        flags.append(f"欠租 {money(owed)} 元")
        fix = ("押金扣掉赔偿后够抵这笔欠租：书面通知客户从押金里扣，余款退回"
               if deposit - damage >= owed else "押金不够抵：先按对账单催欠租差额，再退押金")
        add("⚠", f"应收 {money(total)} 元、已收 {money(received)} 元，欠租 {money(owed)} 元", fix)
    if overpaid > 0.004:
        flags.append(f"多收 {money(overpaid)} 元")
        add("⚠", f"已收 {money(received)} 元，比应收 {money(total)} 元多 {money(overpaid)} 元",
            "核对是不是重复收款或算多了台天；多的退给客户或记到下一期")
    if ot_days > 0:
        flags.append(f"超期 {ot_days} 天")
        add("⚠", f"约定 {fmt_d(agree)} 退租，实际 {fmt_d(ot_last)}，超期 {ot_days} 天，"
                 f"超期租金 {money(ot_rent)} 元（{mult:g} 倍单价）",
            "跟客户确认超期天数和计费口径，补进对账单")
    if deposit_short:
        flags.append("押金不足")
        add("⚠", f"押金 {money(deposit)} 元，损坏赔偿 {money(damage)} + 欠租 {money(owed)} 元，押金不够抵",
            "按合同向客户追收差额")
    if active > 1e-9 and status == "超期未退":
        flags.append(f"仍有 {qty_txt(active)} 台未退")

    return {
        "no": no, "cust": c["cust"], "dev": c["dev"], "qty": qty0, "price": price,
        "mode": c["mode"], "start": start, "agree": agree, "actual_end": actual_end,
        "settle": settle, "remain": max(active, 0), "base_units": base_units, "base_rent": q2(base_rent),
        "ot_days": ot_days, "ot_units": ot_units, "ot_rent": q2(ot_rent), "total": total,
        "received": received, "owed": owed, "overpaid": overpaid, "deposit": q2(deposit),
        "damage": damage, "refund": refund, "refund_net": refund_net, "status": status,
        "flags": flags, "segs": base_segs + ot_segs, "note": c["note"],
    }, probs


# ---------- Excel ----------

def write_xlsx(out, items, probs, asof, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")

    def head_sheet(ws, head, widths, hrow=1):
        for j, h in enumerate(head, 1):
            c = ws.cell(hrow, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.freeze_panes = ws.cell(hrow + 1, 2)
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w

    total = q2(sum(i["total"] for i in items))
    received = q2(sum(i["received"] for i in items))
    owed = q2(sum(i["owed"] for i in items))
    deposit = q2(sum(i["deposit"] for i in items))
    damage = q2(sum(i["damage"] for i in items))
    refund = q2(sum(i["refund"] for i in items))
    refund_net = q2(sum(i["refund_net"] for i in items))

    wb = Workbook()
    ws = wb.active
    ws.title = "台账"
    ws["A1"] = f"设备租赁台账（基准日 {asof.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"合同 {len(items)} 份：应收租金 {money(total)} 元、已收 {money(received)} 元、欠租 {money(owed)} 元",
        f"押金合计 {money(deposit)} 元，损坏赔偿 {money(damage)} 元，押金应退（扣赔偿）{money(refund)} 元，"
        f"再扣欠租后应退 {money(refund_net)} 元",
    ]
    if meta:
        lines += list(meta)
    for i, x in enumerate(lines, 2):
        ws.cell(i, 1, x)
    hrow = 2 + len(lines) + 1
    head = ["序号", "合同号", "客户", "设备", "数量", "单价", "计租方式", "起租日", "约定退租日",
            "实际退租日", "结算日", "在租数量", "计租数量(台天/台月)", "正常租金", "超期天数", "超期租金",
            "应收租金", "已收", "欠租", "多收", "押金", "损坏赔偿", "押金应退", "实退(扣欠租)", "状态", "说明"]
    head_sheet(ws, head, [5, 13, 12, 16, 7, 9, 8, 11, 11, 11, 11, 8, 9, 12, 8, 11, 12, 11, 11, 9,
                          10, 10, 11, 12, 9, 38], hrow)
    for i, it in enumerate(items, hrow + 1):
        vals = [i - hrow, it["no"], it["cust"], it["dev"], it["qty"], it["price"],
                MODE_TXT[it["mode"]], it["start"], it["agree"], it["actual_end"], it["settle"],
                it["remain"], q2(it["base_units"]) if it["mode"] == "day" else q2(it["base_units"]),
                it["base_rent"], it["ot_days"], it["ot_rent"], it["total"], it["received"],
                it["owed"] or None, it["overpaid"] or None, it["deposit"], it["damage"],
                it["refund"], it["refund_net"], it["status"], "；".join(it["flags"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (8, 9, 10, 11):
                c.number_format = "yyyy-mm-dd"
            elif j in (5, 12, 13, 15):
                c.number_format = "#,##0.##"
            elif j in (6, 14, 16, 17, 18, 19, 20, 21, 22, 23, 24):
                c.number_format = "#,##0.00"
            if j in (1, 5, 7, 12, 13, 15, 25):
                c.alignment = Alignment(horizontal="center")
        if it["owed"] > 0.004:
            ws.cell(i, 19).fill = red
        if it["ot_days"] > 0:
            ws.cell(i, 15).fill = yellow
        if it["status"] == "超期未退":
            ws.cell(i, 25).fill = red
        elif it["status"] == "在租":
            ws.cell(i, 25).fill = green
        elif it["status"] == "超期已退":
            ws.cell(i, 25).fill = yellow

    # 对账单（按客户）
    ws = wb.create_sheet("对账单")
    head = ["客户", "合同数", "应收租金", "已收", "欠租", "押金", "损坏赔偿", "押金应退",
            "实退(扣欠租)", "超期合同", "未结清合同"]
    head_sheet(ws, head, [16, 8, 13, 12, 12, 11, 11, 12, 12, 10, 12])
    custs = {}
    for it in items:
        c = custs.setdefault(norm(it["cust"]) or "（没写客户）",
                             {"cust": it["cust"] or "（没写客户）", "n": 0, "total": 0.0, "rec": 0.0,
                              "owed": 0.0, "dep": 0.0, "dmg": 0.0, "ref": 0.0, "refn": 0.0,
                              "ot": 0, "open": 0})
        c["n"] += 1
        for k, f in (("total", "total"), ("rec", "received"), ("owed", "owed"), ("dep", "deposit"),
                     ("dmg", "damage"), ("ref", "refund"), ("refn", "refund_net")):
            c[k] += it[f]
        if it["ot_days"] > 0:
            c["ot"] += 1
        if it["owed"] > 0.004 or it["remain"] > 1e-9:
            c["open"] += 1
    row = 2
    for c in sorted(custs.values(), key=lambda x: -x["owed"]):
        vals = [c["cust"], c["n"], q2(c["total"]), q2(c["rec"]), q2(c["owed"]), q2(c["dep"]),
                q2(c["dmg"]), q2(c["ref"]), q2(c["refn"]), c["ot"], c["open"]]
        for j, v in enumerate(vals, 1):
            cc = ws.cell(row, j, v)
            if j >= 3:
                cc.number_format = "#,##0.00"
                cc.alignment = Alignment(horizontal="right" if j < 10 else "center")
        row += 1
    if row > 2:
        ws.cell(row, 1, "合计").font = Font(bold=True)
        for j, v in ((3, total), (4, received), (5, owed), (6, deposit), (7, damage), (8, refund),
                     (9, refund_net)):
            cc = ws.cell(row, j, v)
            cc.number_format = "#,##0.00"
            cc.font = Font(bold=True)
    else:
        ws.cell(2, 1, "—")
        ws.cell(2, 2, "没有合同")

    # 欠租清单
    ws = wb.create_sheet("欠租清单")
    head = ["序号", "合同号", "客户", "设备", "应收租金", "已收", "欠租", "押金应退", "实退(扣欠租)",
            "超期天数", "状态", "建议"]
    head_sheet(ws, head, [5, 13, 12, 16, 12, 11, 11, 11, 12, 9, 9, 42])
    due = [it for it in items if it["owed"] > 0.004 or it["status"] == "超期未退"]
    due.sort(key=lambda x: (-x["owed"], -(x["ot_days"] or 0)))
    for i, it in enumerate(due, 2):
        if it["status"] == "超期未退":
            adv = f"还有 {qty_txt(it['remain'])} 台没退，先联系客户定退租日；超期按 {qty_txt(it['ot_units'])} 台天×倍率算"
        elif it["owed"] > 0.004:
            adv = f"对账单已出，欠 {money(it['owed'])} 元；押金够抵可书面通知从押金扣，不够的单独催"
        else:
            adv = "已结清"
        vals = [i - 1, it["no"], it["cust"], it["dev"], it["total"], it["received"], it["owed"],
                it["refund"], it["refund_net"], it["ot_days"], it["status"], adv]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (5, 6, 7, 8, 9):
                c.number_format = "#,##0.00"
            if j in (1, 10, 11):
                c.alignment = Alignment(horizontal="center")
        if it["owed"] > 0.004:
            ws.cell(i, 7).fill = red
    if not due:
        ws.cell(2, 1, "—")
        ws.cell(2, 2, "没有欠租和超期未退的合同")

    # 计租明细
    ws = wb.create_sheet("计租明细")
    head = ["合同号", "客户", "设备", "类型", "起始日", "截止日", "天数", "在租台数", "计租数量",
            "单价", "倍率", "金额"]
    head_sheet(ws, head, [13, 12, 16, 8, 11, 11, 7, 9, 10, 10, 7, 13])
    row = 2
    for it in items:
        for s in it["segs"]:
            vals = [it["no"], it["cust"], it["dev"], s["kind"], s["start"], s["end"], s["days"],
                    s["qty"], q2(s["units"]), s["price"], s["mult"], q2(s["amount"])]
            for j, v in enumerate(vals, 1):
                c = ws.cell(row, j, v)
                if j in (5, 6):
                    c.number_format = "yyyy-mm-dd"
                elif j == 9:
                    c.number_format = "#,##0.##"
                elif j in (10, 12, 11):
                    c.number_format = "#,##0.00" if j != 11 else "0.##"
            if s["kind"] == "超期":
                for j in (4, 11, 12):
                    ws.cell(row, j).fill = yellow
            row += 1
    if row == 2:
        ws.cell(2, 1, "—")
        ws.cell(2, 2, "没有计租区间")

    # 异常清单
    ws = wb.create_sheet("异常清单")
    head = ["级别", "合同号", "行号", "问题", "怎么改"]
    head_sheet(ws, head, [6, 15, 7, 58, 58])
    order = {"✘": 0, "⚠": 1, "·": 2}
    probs = sorted(probs, key=lambda p: (order[p[0]], p[2], p[3]))
    for i, (lv, no, rn, what, fix) in enumerate(probs, 2):
        for j, v in enumerate([lv, no, rn, what, fix], 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=(j >= 4))
            if j in (1, 3):
                c.alignment = Alignment(horizontal="center", vertical="top")
        if lv == "✘":
            ws.cell(i, 1).fill = red
        elif lv == "⚠":
            ws.cell(i, 1).fill = yellow
    if not probs:
        ws.cell(2, 1, "—")
        ws.cell(2, 2, "没有异常")

    wb.save(str(out))


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "as_of", None):
        d = parse_date(a.as_of)
        if d is None:
            raise hk.UserError("--as-of 要写成 2026-03-31 这样")
        return d
    return date.today()


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = read_sheets(f, getattr(a, "sheet", None))
    got = pick_kinds(sheets, {"con", "rec", "ret"})
    if "con" not in got:
        raise hk.UserError("没认出合同台账：表头至少要有 合同号、起租日、数量 三列，表头放在前几行，别合并单元格")
    _, rows, hrow, cols = got["con"]
    cons = parse_contracts(rows, hrow, cols)
    if not cons:
        raise hk.UserError("合同表的表头认出来了，但一份合同也没读到：检查是不是从表头下面就开始空着")

    recs, rets = [], []
    if getattr(a, "receipts", None):
        rf = hk.need_file(a.receipts, ".xlsx", ".xlsm", ".csv", ".xls")
        g2 = pick_kinds(read_sheets(rf), {"rec"})
        if "rec" not in g2:
            raise hk.UserError("--receipts 这个文件里没认出收租记录：表头要有 合同号、金额")
        _, rrows, rhrow, rcols = g2["rec"]
        recs = parse_receipts(rrows, rhrow, rcols)
    elif "rec" in got:
        _, rrows, rhrow, rcols = got["rec"]
        recs = parse_receipts(rrows, rhrow, rcols)

    if getattr(a, "returns", None):
        tf = hk.need_file(a.returns, ".xlsx", ".xlsm", ".csv", ".xls")
        g3 = pick_kinds(read_sheets(tf), {"ret"})
        if "ret" not in g3:
            raise hk.UserError("--returns 这个文件里没认出退租记录：表头要有 合同号、日期、数量")
        _, trows, throw, tcols = g3["ret"]
        rets = parse_returns(trows, throw, tcols)
    elif "ret" in got:
        _, trows, throw, tcols = got["ret"]
        rets = parse_returns(trows, throw, tcols)

    asof = base_date(a)
    mult = getattr(a, "overtime_mult", None) or OT_MULT
    prorate = bool(getattr(a, "month_prorate", False))

    probs = []
    by_no = {}
    for c in cons:
        by_no.setdefault(c["no"], []).append(c)
    for c in cons:
        if c["no"] and len(by_no.get(c["no"], [])) > 1:
            rows_txt = "、".join(str(x["row"]) for x in by_no[c["no"]])
            probs.append(("✘", c["no"], c["row"], f"合同号重复（第 {rows_txt} 行）",
                          "一份合同一行；续签的用 -2 后缀，或把续签单独建一份合同"))
        if not c["no"]:
            probs.append(("⚠", "（没写合同号）", c["row"], "缺合同号",
                          "补上合同号：收租、退租都按合同号对上"))
        if not c["cust"]:
            probs.append(("⚠", c["no"], c["row"], "缺客户", "补上客户名称：对账单按客户汇总"))
    known = {c["no"] for c in cons}
    for r in recs:
        if r["no"] and r["no"] not in known:
            probs.append(("✘", r["no"], r["row"], "收租记录里的合同号在合同表里找不到",
                          "核对合同号；这条钱要算到哪份合同上"))
        if r["amount"] is None:
            probs.append(("✘", r["no"], r["row"], "金额没填或不是数字", "补上收到多少钱（只写数字）"))
        if r["date"] is None and r["date_raw"]:
            probs.append(("⚠", r["no"], r["row"], f"收款日认不出：{r['date_raw']}", "改成 2026-03-20 这样"))
    for r in rets:
        if r["no"] and r["no"] not in known:
            probs.append(("✘", r["no"], r["row"], "退租记录里的合同号在合同表里找不到", "核对合同号"))

    items = []
    for c in cons:
        crecs = [r for r in recs if r["no"] == c["no"]]
        crets = [r for r in rets if r["no"] == c["no"]]
        it, p2 = compute_contract(c, crecs, crets, asof, mult=mult, prorate=prorate)
        probs.extend(p2)
        if it:
            items.append(it)
    return f, got, cons, recs, rets, asof, items, probs


def cmd_ledger(a):
    f, got, cons, recs, rets, asof, items, probs = load(a)
    out_dir = Path(a.out_dir).expanduser() if getattr(a, "out_dir", None) else Path.cwd()
    xls = hk.new_path(out_dir / "设备租赁台账.xlsx")

    srcs = [f"{KIND_NAME[k]}「{got[k][0]}」" for k in ("con", "rec", "ret") if k in got]
    meta = [f"数据来源：{f.name}（{'、'.join(srcs)}）；默认按 {asof.isoformat()} 算，"
            f"合同表写了结算日的以合同结算日为准；表改过之后要重新跑。"]
    write_xlsx(xls, items, probs, asof, meta)

    total = q2(sum(i["total"] for i in items))
    received = q2(sum(i["received"] for i in items))
    owed = q2(sum(i["owed"] for i in items))
    deposit = q2(sum(i["deposit"] for i in items))
    damage = q2(sum(i["damage"] for i in items))
    refund = q2(sum(i["refund"] for i in items))
    refund_net = q2(sum(i["refund_net"] for i in items))
    bad = [p for p in probs if p[0] == "✘"]
    warn = [p for p in probs if p[0] == "⚠"]

    print(f"读表：{f.name}　合同 {len(cons)} 份、收租 {len(recs)} 条、退租 {len(rets)} 条"
          f"　基准日 {asof.isoformat()}（合同表有结算日的按合同结算日算）")
    print(f"\n一、租金：应收 {money(total)} 元、已收 {money(received)} 元、欠租 {money(owed)} 元")
    print(f"    押金 {money(deposit)} 元、损坏赔偿 {money(damage)} 元、"
          f"押金应退 {money(refund)} 元、再扣欠租后实退 {money(refund_net)} 元")

    print("\n二、按合同")
    rows = [[i["no"][:12], i["cust"][:8], i["dev"][:10], qty_txt(i["qty"]), MODE_TXT[i["mode"]],
             money(i["total"]), money(i["received"]), money(i["owed"]),
             str(i["ot_days"]) if i["ot_days"] else "", i["status"]] for i in items[:12]]
    if rows:
        print_table(["合同号", "客户", "设备", "台数", "计租", "应收", "已收", "欠租", "超期", "状态"], rows)
        if len(items) > 12:
            print(f"  （还有 {len(items) - 12} 份，见「台账」表）")
    else:
        print("  没有能算的合同。")

    due = sorted([i for i in items if i["owed"] > 0.004 or i["status"] == "超期未退"],
                 key=lambda x: (-x["owed"], -x["ot_days"]))
    print(f"\n三、要跟的合同（{len(due)} 份）")
    for i in due[:8]:
        tail = []
        if i["ot_days"]:
            tail.append(f"超期 {i['ot_days']} 天")
        if i["remain"] > 1e-9:
            tail.append(f"在租 {qty_txt(i['remain'])} 台")
        print(f"  {i['no']} {i['cust'] or '—'}｜{i['dev'][:14]}｜欠 {money(i['owed'])} 元"
              + ("｜" + "、".join(tail) if tail else ""))

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条" + ("（先跑 check 看怎么改）" if bad else ""))
    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：台账（一份合同一行）、对账单（按客户）、欠租清单、计租明细（每一天/每段多少台天）、异常清单")
    print("\n口径：起租日当天计租、部分退租当天不计租；超期从约定退租日次日起、到实际退租日当天，"
          "按倍率单价整体计算（不再叠加基础租金）；按月合同不满一个月按整月，可用 --month-prorate 改成按 30 天折算。")
    return 0


def cmd_check(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = read_sheets(f, getattr(a, "sheet", None))
    got = pick_kinds(sheets, {"con", "rec", "ret"})
    if "con" not in got:
        raise hk.UserError("没认出合同台账：表头至少要有 合同号、起租日、数量")
    _, rows, hrow, cols = got["con"]
    cons = parse_contracts(rows, hrow, cols)
    recs, rets = [], []
    if "rec" in got:
        _, rrows, rhrow, rcols = got["rec"]
        recs = parse_receipts(rrows, rhrow, rcols)
    if "ret" in got:
        _, trows, throw, tcols = got["ret"]
        rets = parse_returns(trows, throw, tcols)
    asof = base_date(a)

    # 复用 load 的校验：把文件重新按结构算一遍
    a2 = argparse.Namespace(file=a.file, sheet=getattr(a, "sheet", None), as_of=getattr(a, "as_of", None),
                            receipts=None, returns=None, overtime_mult=OT_MULT, month_prorate=False)
    f2, got2, cons2, recs2, rets2, asof2, items, probs = load(a2)
    bad = [p for p in probs if p[0] == "✘"]
    warn = [p for p in probs if p[0] == "⚠"]
    info = [p for p in probs if p[0] == "·"]

    print(f"租赁台账数据检查：{f.name}　合同 {len(cons)} 份、收租 {len(recs)} 条、退租 {len(rets)} 条"
          f"　基准日 {asof.isoformat()}")
    print("读到的表：" + "、".join(f"{KIND_NAME[k]}「{got[k][0]}」" for k in ("con", "rec", "ret") if k in got))
    if "rec" not in got:
        print("  ⚠ 没有收租记录：已收和欠租都按 0 算")
    if "ret" not in got:
        print("  ⚠ 没有退租记录：全部按还在租算")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, no, rn, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {no}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话租金、超期和押金都会算错")
    print()
    dump(warn, "⚠", "留意：欠租、超期、押金不够抵")
    print()
    dump(info, "·", "看情况")
    print(f"\n合计：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")

    ok, lines = selftest()
    print(f"\n内置自检：{sum(1 for x in lines if x[0])}/{len(lines)} 通过")
    for good, text in lines:
        if not good:
            print(f"  ✘ {text}")
    if bad or not ok:
        print("先把 ✘ 和自检失败处理掉，再跑 ledger；不然对账单不可信。")
        return 2
    print("✘ 没有，自检全过；可以跑 ledger 出台账和对账单。")
    return 0


# ---------- 内置自检 ----------

def _con(no, qty, price, start, agree=None, deposit=0.0, settle=None, mode="day", cust="客户A", dev="发电机"):
    return {"row": 0, "no": no, "cust": cust, "dev": dev, "qty": qty, "price": price, "mode": mode,
            "mode_raw": "", "start": start, "start_raw": "", "agree": agree, "agree_raw": "",
            "deposit": deposit, "settle": settle, "settle_raw": "", "status": "", "note": ""}


def _rec(no, d, amount):
    return {"row": 0, "no": no, "date": d, "date_raw": "", "amount": amount, "note": ""}


def _ret(no, d, qty, damage=0.0):
    return {"row": 0, "no": no, "date": d, "date_raw": "", "qty": qty, "damage": damage, "note": ""}


def selftest():
    out = []

    def chk(name, got, want):
        ok = got == want
        out.append((ok, f"{name}：得到 {got!r}，应为 {want!r}"))
        return ok

    def run(c, recs, rets, asof=None, mult=OT_MULT, prorate=False):
        try:
            it, p = compute_contract(c, recs, rets, asof or date(2026, 3, 31), mult=mult, prorate=prorate)
            return it, p
        except Exception as e:  # noqa: BLE001
            out.append((False, f"计算跑挂了：{type(e).__name__}: {e}"))
            return None, []

    # 场景一：3/1 起租 10 台、50 元/天，3/11 退 4 台，3/31 结算
    it, _ = run(_con("A", 10, 50, date(2026, 3, 1), date(2026, 3, 31), deposit=10000),
                [_rec("A", date(2026, 3, 20), 8000)],
                [_ret("A", date(2026, 3, 11), 4, damage=500)])
    if it:
        chk("台天 10×10 + 6×21 = 226", round(it["base_units"], 6), 226)
        chk("应收租金 226×50 = 11300.00", it["total"], 11300.0)
        chk("已收 8000 → 欠租 3300.00", it["owed"], 3300.0)
        chk("押金 10000 − 赔偿 500 → 押金应退 9500.00", it["refund"], 9500.0)
        chk("再扣欠租 → 实退 6200.00", it["refund_net"], 6200.0)
        chk("无超期", it["ot_days"], 0)

    # 场景二：约定 3/20 退，实际 4/5 退，6 台，超期 16 天、2 倍单价
    it2, _ = run(_con("B", 6, 50, date(2026, 3, 1), date(2026, 3, 20), deposit=5000, settle=date(2026, 4, 5)),
                 [], [_ret("B", date(2026, 4, 5), 6)])
    if it2:
        chk("超期 16 天", it2["ot_days"], 16)
        chk("超期租金 6×16×50×2 = 9600.00", it2["ot_rent"], 9600.0)
        chk("正常租金 6×20×50 = 6000.00", it2["base_rent"], 6000.0)
        chk("应收合计 15600.00", it2["total"], 15600.0)
        chk("押金 5000 不够抵 15600 → 标押金不足", "押金不足" in "；".join(it2["flags"]), True)

    # 场景三：按月计租，不满一个月按整月
    it3, _ = run(_con("C", 2, 3000, date(2026, 3, 1), agree=date(2026, 5, 31),
                      settle=date(2026, 3, 31), mode="month"), [], [])
    if it3:
        chk("按月 3/1–3/31 = 1 个月，2 台×3000 = 6000.00", it3["total"], 6000.0)
    it4, _ = run(_con("C2", 2, 3000, date(2026, 3, 1), agree=date(2026, 5, 31),
                      settle=date(2026, 3, 15), mode="month"), [], [])
    if it4:
        chk("3/1–3/15 不满一个月按整月 = 6000.00", it4["total"], 6000.0)
    it5, _ = run(_con("C3", 2, 3000, date(2026, 3, 1), agree=date(2026, 5, 31),
                      settle=date(2026, 3, 14), mode="month"), [], [], prorate=True)
    if it5:
        chk("按天折算 14/30×3000×2 = 2800.00", it5["total"], 2800.0)

    # 场景四：退租数量大于在租数量
    it6, p6 = run(_con("D", 3, 80, date(2026, 3, 5), date(2026, 3, 25), settle=date(2026, 3, 31)),
                  [], [_ret("D", date(2026, 3, 20), 5)])
    if it6:
        chk("超退按在租 3 台算，3/5–3/19 共 15 天", round(it6["base_units"], 6), 45)
        chk("超退报异常", any(p[0] == "✘" and "在租只有" in p[3] for p in p6), True)
        chk("超退后剩余 0 台", it6["remain"], 0)

    # 场景五：部分退租不影响剩余台数的天数
    it7, _ = run(_con("E", 10, 50, date(2026, 3, 1), date(2026, 3, 31)),
                 [], [_ret("E", date(2026, 3, 11), 4), _ret("E", date(2026, 3, 21), 6)])
    if it7:
        chk("两段退租：10×10 + 6×10 + 0 = 160 台天", round(it7["base_units"], 6), 160)
        chk("实际退租日 3/21 早于约定 3/31 → 无超期", it7["ot_days"], 0)

    return all(x[0] for x in out), out


def cmd_selftest(a):
    ok, lines = selftest()
    print("设备租赁内置自检（用代码里的小例子逐项断言，不读文件）")
    for good, text in lines:
        print(("  ✔ " if good else "  ✘ ") + text)
    print(f"\n{sum(1 for x in lines if x[0])}/{len(lines)} 通过")
    return 0 if ok else 2


# ---------- 示例数据 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    cons = [
        # 合同号, 客户, 设备, 数量, 单价, 计租方式, 起租日, 约定退租日, 押金, 结算日
        ("HT-2026-001", "客户 A", "发电机 50kW", 10, 50, "按天", date(2026, 3, 1), date(2026, 3, 31), 10000, date(2026, 3, 31)),
        ("HT-2026-002", "客户 B", "脚手架", 6, 50, "按天", date(2026, 3, 1), date(2026, 3, 20), 5000, date(2026, 4, 5)),
        ("HT-2026-003", "客户 C", "空压机", 2, 3000, "按月", date(2026, 3, 1), date(2026, 5, 31), 6000, date(2026, 3, 31)),
        ("HT-2026-004", "客户 D", "叉车", 3, 80, "按天", date(2026, 3, 5), date(2026, 3, 25), 2000, date(2026, 3, 31)),
        ("HT-2026-005", "客户 E", "发电车", 1, 1200, "按天", date(2026, 2, 1), date(2026, 3, 31), 10000, date(2026, 3, 31)),
    ]
    recs = [
        ("HT-2026-001", date(2026, 3, 20), 8000, "银行转账"),
        ("HT-2026-003", date(2026, 3, 5), 6000, "银行转账"),
        ("HT-2026-005", date(2026, 2, 25), 30000, "银行转账"),
    ]
    rets = [
        ("HT-2026-001", date(2026, 3, 11), 4, 500, "退租 4 台，其中 1 台机盖损坏"),
        ("HT-2026-002", date(2026, 4, 5), 6, 0, "超期 16 天退租"),
        ("HT-2026-004", date(2026, 3, 20), 5, 0, "记录写退 5 台，实际只租了 3 台"),
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "租赁台账.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "租赁台账.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    fill = PatternFill("solid", fgColor="DCE6F1")

    def sheet(title, head, rows, fmts=None, widths=None):
        ws = wb.create_sheet(title)
        for j, h in enumerate(head, 1):
            c = ws.cell(1, j, h)
            c.font = Font(bold=True)
            c.fill = fill
            c.alignment = Alignment(horizontal="center")
        for i, r in enumerate(rows, 2):
            for j, v in enumerate(r, 1):
                c = ws.cell(i, j, v)
                if fmts and j in fmts:
                    c.number_format = fmts[j]
        for j, w in enumerate(widths or [12] * len(head), 1):
            ws.column_dimensions[get_column_letter(j)].width = w

    wb.remove(wb.active)
    sheet("合同", ["合同号", "客户", "设备", "数量", "单价", "计租方式", "起租日", "约定退租日",
                  "押金", "结算日", "备注"], cons, {7: "yyyy-mm-dd", 8: "yyyy-mm-dd", 10: "yyyy-mm-dd"},
          [14, 10, 14, 7, 8, 9, 12, 12, 9, 12, 20])
    sheet("收租记录", ["合同号", "日期", "金额", "备注"], recs, {2: "yyyy-mm-dd"}, [14, 12, 10, 16])
    sheet("退租记录", ["合同号", "日期", "数量", "损坏赔偿", "备注"], rets, {2: "yyyy-mm-dd"},
          [14, 12, 7, 10, 34])
    wb.save(str(out))

    print(f"已存：{out}（3 张表：合同、收租记录、退租记录）")
    print("这份示例按题面场景造，跑 ledger 应该看到：")
    print("  客户 A（HT-2026-001）：10 台×10 天 + 6 台×21 天 = 226 台天 × 50 元 = 11,300.00 元；"
          "已收 8,000 → 欠租 3,300.00；押金 10,000 − 赔偿 500 → 应退 9,500.00")
    print("  客户 B（HT-2026-002）：约定 3/20 退、4/5 实际退 → 超期 16 天，6 台×16 天×50×2 = 9,600.00；"
          "加正常租金 6,000 → 应收 15,600.00，押金 5,000 不够抵")
    print("  客户 C（HT-2026-003）：按月 2 台 × 1 个月 × 3,000 = 6,000.00，已收 6,000 结清")
    print("  客户 D（HT-2026-004）：退租写 5 台但只租了 3 台 → 超退异常，按 3 台×15 天×80 = 3,600.00")
    print("  客户 E（HT-2026-005）：2/1–3/31 共 59 天 × 1,200 = 70,800.00，已收 30,000 → 欠 40,800.00")
    print("\n接着跑：check 租赁台账.xlsx　和　ledger 租赁台账.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读合同/收租/退租表，能写租赁台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("本技能不需要 Word、不需要联网。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="rl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("ledger", help="出租金台账、对账单和欠租清单")
    c.add_argument("file")
    c.add_argument("--sheet", help="只在某个工作表里找（默认整个工作簿自动认）")
    c.add_argument("--receipts", help="收租记录单独一个文件（合同号、日期、金额）")
    c.add_argument("--returns", help="退租记录单独一个文件（合同号、日期、数量、损坏赔偿）")
    c.add_argument("--as-of", help="合同表没写结算日时按哪天算（默认今天）")
    c.add_argument("--overtime-mult", type=float, default=OT_MULT,
                   help="超期租金按几倍单价（默认 2）")
    c.add_argument("--month-prorate", action="store_true",
                   help="按月合同不满一个月按 30 天折算（默认按整月）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查合同/收租/退租数据 + 跑内置自检")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--as-of")
    c = s.add_parser("selftest", help="只跑内置自检，不读文件")
    c = s.add_parser("sample", help="造一份 5 份合同的示例台账（故意留问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "selftest": cmd_selftest,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
