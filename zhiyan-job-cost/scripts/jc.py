"""订单成本核算：读订单表（订单号、客户、产品、数量、报价、税率）、用料表（物料、数量、单价、金额）
和工时表（工序、工时、费率），按可配的分摊规则（按人工比例 / 按工时 / 按材料 / 固定金额）算材料、
人工、制造费用、总成本、单位成本，和报价对比算毛利、毛利率，标亏损单、低毛利、成本不全和单位成本偏离；
出成本核算 Excel（订单成本、按产品、异常清单、分摊口径）。

全部在本机算，不联网、不调模型、不上传数据。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("成本按表里的用料、工时和分摊规则算：制造费用分摊是管理口径，不是会计准则口径；"
            "材料单价用不含税价、人工含不含社保公积金、折旧水电怎么摊，都要按公司自己的成本制度来。"
            "毛利按报价文件算，报价里有没有含运费、安装、质保要自己核对。")

METHODS = {"labor": "按人工比例", "hours": "按工时", "material": "按材料", "fixed": "固定金额"}

# ---------- 表头 ----------

ORDER_ALIASES = {
    "order": ("订单号", "工单号", "单号", "订单编号", "生产单号", "任务单号", "订单"),
    "customer": ("客户", "客户名称", "客户简称", "买方", "顾客"),
    "product": ("产品", "产品名称", "品名", "产品型号", "型号", "物料名称"),
    "qty": ("数量", "订单数量", "产量", "完工数量", "产出数量", "件数", "台数"),
    "quote": ("报价", "报价金额", "订单金额", "合同金额", "含税金额", "销售金额", "报价总额", "成交金额"),
    "tax": ("税率", "增值税率", "增值税", "税点"),
    "status": ("状态", "订单状态", "生产状态"),
}
ORDER_ORDER = ["order", "customer", "product", "qty", "quote", "tax", "status"]
ORDER_NAME = {"order": "订单号", "customer": "客户", "product": "产品", "qty": "数量",
              "quote": "报价", "tax": "税率", "status": "状态"}

MAT_ALIASES = {
    "order": ("订单号", "工单号", "单号", "订单编号", "生产单号", "订单"),
    "item": ("物料", "物料名称", "材料", "材料名称", "物料编码", "品名", "规格"),
    "qty": ("数量", "用量", "领用数量", "耗用数量", "消耗数量"),
    "price": ("单价", "材料单价", "不含税单价", "领用单价", "采购单价"),
    "amount": ("金额", "材料费", "材料金额", "领料金额", "成本金额", "合计金额"),
    "note": ("备注", "说明"),
}
MAT_ORDER = ["order", "item", "qty", "price", "amount", "note"]
MAT_NAME = {"order": "订单号", "item": "物料", "qty": "数量", "price": "单价", "amount": "金额", "note": "备注"}

LAB_ALIASES = {
    "order": ("订单号", "工单号", "单号", "订单编号", "生产单号", "订单"),
    "process": ("工序", "工序名称", "工艺", "环节", "工种"),
    "hours": ("工时", "工时数", "实际工时", "标准工时", "小时", "用时"),
    "rate": ("费率", "工资率", "小时费率", "人工单价", "工时单价", "元每小时"),
    "amount": ("人工费", "人工金额", "工资", "金额"),
    "note": ("备注", "说明"),
}
LAB_ORDER = ["order", "process", "hours", "rate", "amount", "note"]
LAB_NAME = {"order": "订单号", "process": "工序", "hours": "工时", "rate": "费率", "amount": "人工费",
            "note": "备注"}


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


def best_header(rows, aliases, order):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = len(cols) + (4 if "order" in cols else 0)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet 之类的参数")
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

def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    for unit in ("元", "小时", "工时", "人时", "h", "H", "时"):
        s = s.replace(unit, "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)", s)
    if not m:
        return None
    x = float(m.group(1))
    return -x if neg else x


def to_rate(v):
    """税率/比例：13、13%、0.13 都认，返回小数"""
    if v is None:
        return None
    s = str(v).strip() if not isinstance(v, (int, float)) else str(v)
    pct = "%" in s
    x = to_num(s.replace("%", ""))
    if x is None:
        return None
    if pct or x >= 1:
        x = x / 100.0
    return x if x >= 0 else None


def r2(x):
    if x is None:
        return None
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def p1(x):
    if x is None:
        return None
    return float(Decimal(str(x)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


def money(x, nd=2):
    return "—" if x is None else f"{x:,.{nd}f}"


def qty_fmt(q):
    if q is None:
        return ""
    return int(q) if float(q).is_integer() else q


def rate_fmt(cfg):
    if cfg["method"] in ("labor", "material"):
        return f"{cfg['rate'] * 100:g}%"
    if cfg["method"] == "hours":
        return f"{cfg['rate']:g} 元/小时"
    return f"{cfg['rate']:g} 元/单"


def txt(v):
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


# ---------- 解析 ----------

def parse_orders(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        nz = [str(v).strip() for v in row if str(v if v is not None else "").strip()]
        if not nz:
            continue
        if re.match(r"^(合计|小计|总计|累计)", nz[0]):
            continue
        order = txt(g("order"))
        if not order:
            continue
        out.append({"row": i + 1, "order": order, "customer": txt(g("customer")),
                    "product": txt(g("product")), "qty": to_num(g("qty")),
                    "quote": to_num(g("quote")), "tax": to_rate(g("tax")),
                    "status": txt(g("status"))})
    return out


def parse_mats(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        order = txt(g("order"))
        if not order:
            continue
        if re.match(r"^(合计|小计|总计|累计)", order):
            continue
        out.append({"row": i + 1, "order": order, "item": txt(g("item")),
                    "qty": to_num(g("qty")), "price": to_num(g("price")),
                    "amount": to_num(g("amount"))})
    return out


def parse_labs(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        order = txt(g("order"))
        if not order:
            continue
        if re.match(r"^(合计|小计|总计|累计)", order):
            continue
        out.append({"row": i + 1, "order": order, "process": txt(g("process")),
                    "hours": to_num(g("hours")), "rate": to_num(g("rate")),
                    "amount": to_num(g("amount"))})
    return out


def score_sheet(cols, kind):
    s = 2 if "order" in cols else 0
    if kind == "orders":
        s += 3 if "qty" in cols else 0
        s += 2 if "quote" in cols else 0
        s += 1 if "product" in cols else 0
        s += 1 if "customer" in cols else 0
    elif kind == "materials":
        s += 3 if "item" in cols else 0
        s += 2 if ("price" in cols or "amount" in cols) else 0
        s -= 3 if "hours" in cols else 0
    else:
        s += 4 if "hours" in cols else 0
        s -= 2 if "item" in cols else 0
    return s


def pick_sheets(sheets, a):
    """按名字认第一遍，名字认不出再按表头打分；返回 {kind: (sheet_name, rows, hrow, cols)}"""
    kinds = {"orders": (ORDER_ALIASES, ORDER_ORDER, a.orders_sheet),
             "materials": (MAT_ALIASES, MAT_ORDER, a.materials_sheet),
             "labor": (LAB_ALIASES, LAB_ORDER, a.labor_sheet)}
    picked, used, found = {}, set(), {}
    for kind, (aliases, order, want) in kinds.items():
        if want:
            hit = [s for s in sheets if s[0] == want]
            if not hit:
                raise hk.UserError(f"没有叫「{want}」的表；这个文件里有："
                                   + "、".join(s[0] for s in sheets))
            hrow, cols = best_header(hit[0][1], aliases, order)
            if hrow is None:
                raise hk.UserError(f"「{want}」这张表里找不到表头")
            found[kind] = (hit[0][0], hit[0][1], hrow, cols)
            used.add(hit[0][0])
    # 名字里带关键字
    for kind, words in (("orders", ("订单", "工单")), ("materials", ("用料", "材料", "领料")),
                        ("labor", ("工时", "人工"))):
        if kind in found:
            continue
        for name, rows in sheets:
            if name in used:
                continue
            if any(w in name for w in words):
                aliases, order, _ = kinds[kind]
                hrow, cols = best_header(rows, aliases, order)
                if hrow is not None and "order" in cols:
                    found[kind] = (name, rows, hrow, cols)
                    used.add(name)
                    break
    # 剩下的按表头打分
    for kind, (aliases, order, _) in kinds.items():
        if kind in found:
            continue
        best = (-1, None, None, None)
        for name, rows in sheets:
            if name in used:
                continue
            hrow, cols = best_header(rows, aliases, order)
            if hrow is None:
                continue
            sc = score_sheet(cols, kind)
            if sc > best[0]:
                best = (sc, name, rows, (hrow, cols))
        if best[1] is not None and best[0] > 0:
            found[kind] = (best[1], best[2], best[3][0], best[3][1])
            used.add(best[1])
    if "orders" not in found:
        raise hk.UserError("没找到订单表：给的表里要有「订单号」和「数量」两列，"
                           "或者用 --orders-sheet 指定是哪张表")
    picked = found
    picked.setdefault("materials", None)
    picked.setdefault("labor", None)
    return picked


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f)
    p = pick_sheets(sheets, a)
    _, orows, ohrow, ocols = p["orders"]
    orders = parse_orders(orows, ohrow, ocols)
    if not orders:
        raise hk.UserError("订单表里没读到数据：确认表头下面有数据行、订单号那列没空着")

    if a.materials:
        mf = hk.need_file(a.materials, ".xlsx", ".xlsm", ".csv")
        msheets = open_book(mf, a.materials_sheet)
        mrow = msheets[0]
        mh, mc = best_header(mrow[1], MAT_ALIASES, MAT_ORDER)
        if mh is None:
            raise hk.UserError(f"{mf.name} 里找不到用料表头")
        mats = parse_mats(mrow[1], mh, mc)
        mname = f"{mf.name}（{mrow[0]}）"
    elif p["materials"]:
        mats = parse_mats(p["materials"][1], p["materials"][2], p["materials"][3])
        mname = f"{f.name}（{p['materials'][0]}）"
    else:
        mats, mname = [], "没找到用料表"

    if a.labor:
        lf = hk.need_file(a.labor, ".xlsx", ".xlsm", ".csv")
        lsheets = open_book(lf, a.labor_sheet)
        lrow = lsheets[0]
        lh, lc = best_header(lrow[1], LAB_ALIASES, LAB_ORDER)
        if lh is None:
            raise hk.UserError(f"{lf.name} 里找不到工时表头")
        labs = parse_labs(lrow[1], lh, lc)
        lname = f"{lf.name}（{lrow[0]}）"
    elif p["labor"]:
        labs = parse_labs(p["labor"][1], p["labor"][2], p["labor"][3])
        lname = f"{f.name}（{p['labor'][0]}）"
    else:
        labs, lname = [], "没找到工时表"

    return {"f": f, "orders": orders, "mats": mats, "labs": labs,
            "ocols": ocols, "mcols": p["materials"][3] if p["materials"] else {},
            "lcols": p["labor"][3] if p["labor"] else {},
            "oname": f"{f.name}（{p['orders'][0]}）", "mname": mname, "lname": lname}


# ---------- 成本计算 ----------

def oh_for(cfg, mat, hours, labor):
    m = cfg["method"]
    if m == "labor":
        return None if labor is None else r2(labor * cfg["rate"])
    if m == "hours":
        return None if hours is None else r2(hours * cfg["rate"])
    if m == "material":
        return None if mat is None else r2(mat * cfg["rate"])
    return r2(cfg["rate"])


def sum_mat(rows, probs):
    if not rows:
        probs.append("没有用料记录")
        return None
    vals = []
    for m in rows:
        amt = m["amount"]
        if amt is None and m["qty"] is not None and m["price"] is not None:
            amt = r2(m["qty"] * m["price"])
        if amt is None:
            probs.append(f"用料第 {m['row']} 行缺数量和单价，料费没法算")
            return None
        vals.append(amt)
    return r2(sum(vals))


def sum_labor(rows, cfg, probs):
    if not rows:
        probs.append("没有工时记录")
        return None, None
    hours, labor = 0.0, 0.0
    for l in rows:
        if l["hours"] is None:
            probs.append(f"工时第 {l['row']} 行没填工时，人工费没法算")
            return None, None
        hours += l["hours"]
        if l["amount"] is not None:
            labor += l["amount"]
        else:
            rate = l["rate"] if l["rate"] is not None else cfg["labor_rate"]
            labor += l["hours"] * rate
    return r2(hours), r2(labor)


def cost_one(o, mat_rows, lab_rows, cfg):
    probs = []
    mat = sum_mat(mat_rows, probs)
    hours, labor = sum_labor(lab_rows, cfg, probs)
    oh = oh_for(cfg, mat, hours, labor)
    total = r2(mat + labor + oh) if (mat is not None and labor is not None and oh is not None) else None
    qty = o["qty"]
    unit = r2(total / qty) if (total is not None and qty and qty > 0) else None
    gross = o["quote"]
    tax = o.get("tax") if o.get("tax") is not None else cfg["tax"]
    net = r2(gross / (1 + tax)) if gross is not None else None
    revenue = net if cfg["basis"] == "net" else (r2(gross) if gross is not None else None)
    profit = r2(revenue - total) if (revenue is not None and total is not None) else None
    margin = p1(profit / revenue * 100) if (profit is not None and revenue and revenue > 0) else None

    status = o["status"]
    if "取消" in status or "作废" in status:
        judge = "已取消"
    elif total is None:
        judge = "成本不全"
    elif not qty or qty <= 0:
        judge = "缺数量"
    elif gross is None:
        judge = "缺报价"
    elif profit is not None and profit < 0:
        judge = "亏损单"
    elif margin is not None and margin < cfg["min_margin"]:
        judge = "低毛利"
    else:
        judge = "正常"
    return {"rec": o, "mat": mat, "hours": hours, "labor": labor, "oh": oh, "total": total,
            "unit": unit, "gross": gross, "net": net, "revenue": revenue, "profit": profit,
            "margin": margin, "judge": judge, "probs": probs}


def compute_orders(orders, mats, labs, cfg):
    by_m, by_l = {}, {}
    for m in mats:
        by_m.setdefault(m["order"], []).append(m)
    for l in labs:
        by_l.setdefault(l["order"], []).append(l)
    rows = [cost_one(o, by_m.get(o["order"], []), by_l.get(o["order"], []), cfg) for o in orders]

    # 单位成本偏离：同产品（≥2 单算得出单位成本）比中位数
    groups = {}
    for r in rows:
        if r["unit"] is not None and r["judge"] != "已取消" and r["rec"]["product"]:
            groups.setdefault(r["rec"]["product"], []).append(r)
    for prod, rs in groups.items():
        if len(rs) < 2:
            continue
        us = sorted(r["unit"] for r in rs)
        n = len(us)
        med = us[n // 2] if n % 2 else (us[n // 2 - 1] + us[n // 2]) / 2
        for r in rs:
            if med > 0:
                dev = (r["unit"] - med) / med * 100
                r["dev"] = p1(dev)
                r["dev_med"] = r2(med)
            else:
                r["dev"] = None
                r["dev_med"] = med
    for r in rows:
        r.setdefault("dev", None)
        r.setdefault("dev_med", None)
    return rows


def has_dev(r, cfg):
    return r["dev"] is not None and abs(r["dev"]) > cfg["dev"]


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def write_book(out, rows, cfg, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    grey = PatternFill("solid", fgColor="EDEDED")
    green = PatternFill("solid", fgColor="E2EFDA")
    wb = Workbook()

    def sheet(ws, title, head, rows_, widths, fills=None, note=None):
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=13)
        for j, h in enumerate(head, 1):
            c = ws.cell(3, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i, r in enumerate(rows_):
            for j, v in enumerate(r, 1):
                c = ws.cell(4 + i, j, v)
                c.alignment = Alignment(vertical="top", wrap_text=isinstance(v, str) and len(v) > 16)
                if fills and i < len(fills) and fills[i]:
                    c.fill = fills[i]
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A4"
        if note:
            ws.cell(5 + len(rows_), 1, note).font = Font(italic=True, color="808080")

    fill_of = {"亏损单": red, "成本不全": grey, "缺数量": grey, "缺报价": yellow, "低毛利": yellow}
    ordered = sorted(rows, key=lambda r: (r["judge"] == "成本不全", r["judge"] == "已取消",
                                          -(r["profit"] if r["profit"] is not None else -1e18)))
    body, fills = [], []
    for r in ordered:
        o = r["rec"]
        body.append([o["order"], o["customer"], o["product"], qty_fmt(o["qty"]), r["mat"], r["hours"],
                     r["labor"], r["oh"], r["total"], r["unit"], r["gross"], r["net"], r["revenue"],
                     r["profit"], r["margin"], r["judge"], "；".join(r["probs"])])
        fl = fill_of.get(r["judge"])
        fills.append(fl)
        if r["judge"] == "正常" and has_dev(r, cfg):
            fills[-1] = yellow
    ws = wb.active
    ws.title = "订单成本"
    sheet(ws, f"订单成本（{len(rows)} 单；分摊：{METHODS[cfg['method']]}）",
          ["订单号", "客户", "产品", "数量", "材料费", "工时", "人工费", "制造费用", "总成本",
           "单位成本", "报价（含税）", "不含税收入", "计入收入", "毛利", "毛利率%", "判定", "说明"],
          body, [14, 14, 14, 8, 11, 8, 11, 11, 11, 10, 12, 12, 12, 11, 9, 10, 42], fills,
          note=DISCLAIM)

    # 按产品
    groups = {}
    for r in rows:
        if r["judge"] in ("成本不全", "已取消", "缺数量") or r["rec"]["product"] == "":
            continue
        g = groups.setdefault(r["rec"]["product"], {"n": 0, "qty": 0.0, "mat": 0.0, "labor": 0.0,
                                                    "oh": 0.0, "total": 0.0, "rev": 0.0, "profit": 0.0})
        g["n"] += 1
        g["qty"] += r["rec"]["qty"] or 0
        for k, src in (("mat", "mat"), ("labor", "labor"), ("oh", "oh"), ("total", "total")):
            g[k] += r[src] or 0
        g["rev"] += r["revenue"] or 0
        g["profit"] += r["profit"] or 0
    body = []
    for prod, g in groups.items():
        unit = r2(g["total"] / g["qty"]) if g["qty"] else None
        margin = p1(g["profit"] / g["rev"] * 100) if g["rev"] else None
        body.append([prod, g["n"], qty_fmt(g["qty"]), r2(g["mat"]), r2(g["labor"]), r2(g["oh"]),
                     r2(g["total"]), unit, r2(g["rev"]), r2(g["profit"]), margin])
    body.sort(key=lambda x: (x[10] if x[10] is not None else -999))
    sheet(wb.create_sheet("按产品"), "按产品（只算成本算得全的单）",
          ["产品", "单数", "数量", "材料费", "人工费", "制造费用", "总成本", "平均单位成本",
           "计入收入", "毛利", "毛利率%"],
          body or [["—", "没有算得出成本的单", "", "", "", "", "", "", "", "", ""]],
          [16, 6, 9, 11, 11, 11, 11, 12, 12, 11, 9])

    # 异常清单
    body, fills = [], []
    for r in rows:
        o = r["rec"]
        if r["judge"] == "亏损单":
            body.append(["亏损单", o["order"], o["customer"], o["product"],
                         f"毛利 {money(r['profit'])}、毛利率 {r['margin']}%",
                         "这单卖了赔钱：要么报价低了，要么料工费超了，重核成本或调价"])
            fills.append(red)
        elif r["judge"] == "低毛利":
            body.append(["低毛利", o["order"], o["customer"], o["product"],
                         f"毛利率 {r['margin']}%（低于 {cfg['min_margin']:g}%）",
                         "薄利单：看能不能省料、提效或改报价，量大更要盯"])
            fills.append(yellow)
        elif r["judge"] == "成本不全":
            body.append(["成本不全", o["order"], o["customer"], o["product"],
                         "；".join(r["probs"]), "补齐用料和工时再算，别用缺数据的单报价"])
            fills.append(grey)
        elif r["judge"] == "缺数量":
            body.append(["缺数量", o["order"], o["customer"], o["product"], "数量没填或不是正数",
                         "补上产量才能算单位成本"])
            fills.append(grey)
        elif r["judge"] == "缺报价":
            body.append(["缺报价", o["order"], o["customer"], o["product"], "报价没填",
                         "补报价才能算毛利；只做成本核算的话可以不管"])
            fills.append(yellow)
        if has_dev(r, cfg):
            body.append(["单位成本偏离", o["order"], o["customer"], o["product"],
                         f"单位成本 {money(r['unit'])}，同产品中位数 {money(r['dev_med'])}，"
                         f"偏离 {r['dev']:+.1f}%",
                         "同产品差得这么远，先核对料工费和数量是不是录错；不是录错就是工艺变了"])
            fills.append(yellow)
    sheet(wb.create_sheet("异常清单"), f"异常清单（{len(body)} 条）",
          ["类型", "订单号", "客户", "产品", "数值", "怎么办"], body or [["—", "没有异常", "", "", "", ""]],
          [14, 14, 14, 14, 40, 52], fills or None)

    # 分摊口径
    body = [
        ["分摊方式", METHODS[cfg["method"]] + f"（{cfg['method']}）",
         {"labor": "制造费用 = 人工费 × 比例", "hours": "制造费用 = 工时 × 每小时费率",
          "material": "制造费用 = 材料费 × 比例", "fixed": "每单固定金额"}[cfg["method"]]],
        ["分摊费率", rate_fmt(cfg), "按人工/材料时是比例（0.2 = 20%），按工时是元/小时，固定金额是元/单"],
        ["缺省工资率", f"{cfg['labor_rate']:g} 元/小时", "工时表没填费率的行按这个算"],
        ["税率", f"{cfg['tax'] * 100:g}%", "报价含税，除以（1 + 税率）得不含税收入；单行税率优先"],
        ["毛利对比口径", "不含税收入" if cfg["basis"] == "net" else "含税报价",
         "默认和报价的不含税金额比（成本是不含税口径）；--basis gross 改成和含税报价比"],
        ["低毛利线", f"{cfg['min_margin']:g}%", "毛利率低于它就进异常清单"],
        ["单位成本偏离线", f"{cfg['dev']:g}%", "同产品单位成本偏离中位数超过它就提示核对"],
    ]
    body += [["来源", s, ""] for s in meta]
    ws = wb.create_sheet("分摊口径")
    sheet(ws, "分摊口径和参数", ["项目", "取值", "说明"], body, [16, 24, 62])
    ws.cell(5 + len(body) + 1, 1, DISCLAIM).font = Font(italic=True)

    wb.save(str(out))


# ---------- 命令 ----------

def cfg_of(a):
    method = a.oh_method
    rate = 0.2 if a.oh_rate is None else a.oh_rate
    if method in ("labor", "material") and rate > 1:
        rate = rate / 100.0
    return {"method": method, "rate": rate,
            "labor_rate": 50.0 if a.labor_rate is None else a.labor_rate,
            "tax": 0.13 if a.tax is None else (a.tax / 100.0 if a.tax >= 1 else a.tax),
            "basis": a.basis, "min_margin": 10.0 if a.min_margin is None else a.min_margin,
            "dev": 20.0 if a.dev is None else a.dev}


def cmd_cost(a):
    d = load(a)
    cfg = cfg_of(a)
    rows = compute_orders(d["orders"], d["mats"], d["labs"], cfg)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "成本核算.xlsx")
    meta = [f"订单 {d['oname']}：{len(d['orders'])} 单",
            f"用料 {d['mname']}：{len(d['mats'])} 行",
            f"工时 {d['lname']}：{len(d['labs'])} 行"]
    write_book(out, rows, cfg, meta)

    print(f"读到订单 {len(d['orders'])} 单（{d['oname']}）、用料 {len(d['mats'])} 行（{d['mname']}）、"
          f"工时 {len(d['labs'])} 行（{d['lname']}）")
    print(f"分摊口径：{METHODS[cfg['method']]} {rate_fmt(cfg)}；缺省工资率 {cfg['labor_rate']:g} 元/小时；"
          f"税率 {cfg['tax'] * 100:g}%；"
          f"毛利按{'不含税报价' if cfg['basis'] == 'net' else '含税报价'}比；低毛利线 {cfg['min_margin']:g}%")

    done = [r for r in rows if r["total"] is not None and r["judge"] != "已取消"]
    print(f"\n一、订单成本（{len(done)} 单算得出成本，按毛利从高到低）")
    show = sorted(done, key=lambda r: -(r["profit"] if r["profit"] is not None else -1e18))[:10]
    print_table(["订单号", "客户", "产品", "数量", "总成本", "单位成本", "计入收入", "毛利", "毛利率%", "判定"],
                [[r["rec"]["order"], r["rec"]["customer"][:10], r["rec"]["product"][:10],
                  qty_fmt(r["rec"]["qty"]), money(r["total"]), money(r["unit"]), money(r["revenue"]),
                  money(r["profit"]), r["margin"] if r["margin"] is not None else "—", r["judge"]]
                 for r in show])
    if not done:
        print("  （没有算得出成本的单：先补用料和工时，见下面「成本不全」）")
    if len(done) > 10:
        print(f"  （共 {len(done)} 单，其余见 Excel「订单成本」）")

    loss = [r for r in rows if r["judge"] == "亏损单"]
    print(f"\n二、亏损单（{len(loss)} 单）")
    if loss:
        for r in loss:
            print(f"  ✘ {r['rec']['order']} {r['rec']['customer']}：收入 {money(r['revenue'])}、"
                  f"总成本 {money(r['total'])}、毛利 {money(r['profit'])}、毛利率 {r['margin']}%")
    else:
        print("  没有亏损单。")

    lack = [r for r in rows if r["judge"] == "成本不全"]
    print(f"\n三、成本不全（{len(lack)} 单，没硬算）")
    if lack:
        for r in lack:
            print(f"  · {r['rec']['order']} {r['rec']['customer']}：{'；'.join(r['probs'])}")
    else:
        print("  用料、工时都齐。")

    devs = [r for r in rows if has_dev(r, cfg)]
    if devs:
        print(f"\n四、单位成本偏离（{len(devs)} 单，同产品偏离中位数超过 {cfg['dev']:g}%）")
        for r in devs:
            print(f"  ⚠ {r['rec']['order']} {r['rec']['product']}：单位成本 {money(r['unit'])}，"
                  f"同产品中位数 {money(r['dev_med'])}，偏离 {r['dev']:+.1f}%")

    ok = [r for r in rows if r["judge"] in ("正常", "低毛利", "亏损单")]
    if ok:
        mat = r2(sum(r["mat"] or 0 for r in ok))
        lab = r2(sum(r["labor"] or 0 for r in ok))
        oh = r2(sum(r["oh"] or 0 for r in ok))
        tot = r2(sum(r["total"] or 0 for r in ok))
        rev = r2(sum(r["revenue"] or 0 for r in ok))
        prof = r2(sum(r["profit"] or 0 for r in ok))
        mar = p1(prof / rev * 100) if rev else None
        print(f"\n{'五' if devs else '四'}、汇总（{len(ok)} 单）")
        print(f"  材料 {money(mat)}　人工 {money(lab)}　制造费用 {money(oh)}　总成本 {money(tot)}")
        print(f"  计入收入 {money(rev)}　毛利 {money(prof)}　毛利率 {mar if mar is not None else '—'}%")

    print("\n已生成：")
    print(f"  {out}")
    print("    4 张表：订单成本（一行一单，亏损标红、低毛利标黄、成本不全置灰）、按产品"
          "（平均单位成本、毛利）、异常清单（亏损、低毛利、成本不全、单位成本偏离）、分摊口径（参数和说明）")
    return 0


def cmd_check(a):
    print("一、内置算例自检（口径和四舍五入都要对上）")
    fails, stat = [], {"n": 0}

    def eq(what, got, want):
        stat["n"] += 1
        ok = got == want
        print(f"  {'✔' if ok else '✘'} {what}：{got}" + ("" if ok else f"（应为 {want}）"))
        if not ok:
            fails.append(what)

    def O(order, qty, quote, product="P", customer="C", tax=None, status=""):
        return {"row": 0, "order": order, "customer": customer, "product": product, "qty": qty,
                "quote": quote, "tax": tax, "status": status}

    def M(order, qty, price, row=2, amount=None):
        return {"row": row, "order": order, "item": "料", "qty": qty, "price": price, "amount": amount}

    def L(order, hours, rate=None, row=2, amount=None, process=""):
        return {"row": row, "order": order, "process": process, "hours": hours, "rate": rate,
                "amount": amount}

    base = {"method": "labor", "rate": 0.2, "labor_rate": 50.0, "tax": 0.13, "basis": "net",
            "min_margin": 10.0, "dev": 20.0}
    o1 = O("O1", 100, 1500)
    m1 = [M("O1", 100, 3.0), M("O1", 200, 1.0, row=3)]
    l1 = [L("O1", 4, 50.0), L("O1", 6, 50.0, row=3)]
    r = cost_one(o1, m1, l1, base)
    eq("O1 材料 500", r["mat"], 500.0)
    eq("O1 工时 10", r["hours"], 10.0)
    eq("O1 人工 500", r["labor"], 500.0)
    eq("O1 制造费用（人工 20%）100", r["oh"], 100.0)
    eq("O1 总成本 1100", r["total"], 1100.0)
    eq("O1 单位成本 11.00", r["unit"], 11.0)
    eq("O1 不含税收入 1327.43", r["net"], 1327.43)
    eq("O1 毛利 227.43", r["profit"], 227.43)
    eq("O1 毛利率 17.1%", r["margin"], 17.1)
    eq("O1 判定 正常", r["judge"], "正常")

    c30 = dict(base, rate=0.3)
    r30 = cost_one(o1, m1, l1, c30)
    eq("分摊率 30%：制造费用 150", r30["oh"], 150.0)
    eq("分摊率 30%：总成本 1150", r30["total"], 1150.0)
    eq("分摊率 30%：单位成本 11.50", r30["unit"], 11.5)

    rh = cost_one(o1, m1, l1, dict(base, method="hours", rate=40.0))
    eq("按工时 40 元/小时：制造费用 400", rh["oh"], 400.0)
    eq("按工时 40 元/小时：总成本 1400", rh["total"], 1400.0)
    eq("按工时 40 元/小时：单位成本 14.00", rh["unit"], 14.0)

    rm = cost_one(o1, m1, l1, dict(base, method="material", rate=0.1))
    eq("按材料 10%：制造费用 50", rm["oh"], 50.0)
    eq("按材料 10%：总成本 1050", rm["total"], 1050.0)

    rf = cost_one(o1, m1, l1, dict(base, method="fixed", rate=200.0))
    eq("固定 200 元/单：制造费用 200", rf["oh"], 200.0)
    eq("固定 200 元/单：总成本 1200", rf["total"], 1200.0)

    rg = cost_one(o1, m1, l1, dict(base, basis="gross"))
    eq("按含税报价比：收入 1500", rg["revenue"], 1500.0)
    eq("按含税报价比：毛利 400.00", rg["profit"], 400.0)
    eq("按含税报价比：毛利率 26.7%", rg["margin"], 26.7)

    net6 = cost_one(O("O1", 100, 1500), m1, l1, dict(base, tax=0.06))
    eq("税率 6%：不含税收入 1415.09", net6["net"], 1415.09)
    eq("税率 6%：毛利 315.09", net6["profit"], 315.09)

    loss = cost_one(O("O3", 100, 900), m1, l1, base)
    eq("报价 900 含税：不含税 796.46", loss["net"], 796.46)
    eq("报价 900 含税：毛利 -303.54", loss["profit"], -303.54)
    eq("毛利为负：判定 亏损单", loss["judge"], "亏损单")

    thin = cost_one(O("O4", 100, 1300), m1, l1, base)
    eq("报价 1300 含税：毛利率 4.4%", thin["margin"], 4.4)
    eq("毛利率低于 10%：判定 低毛利", thin["judge"], "低毛利")

    eq("缺工时：总成本不算", cost_one(o1, m1, [], base)["total"], None)
    eq("缺工时：判定 成本不全", cost_one(o1, m1, [], base)["judge"], "成本不全")
    eq("缺用料：总成本不算", cost_one(o1, [], l1, base)["total"], None)
    eq("缺用料：判定 成本不全", cost_one(o1, [], l1, base)["judge"], "成本不全")

    no_rate = cost_one(o1, m1, [L("O1", 10, None)], base)
    eq("工时没填费率：按缺省 50 元/小时，人工 500", no_rate["labor"], 500.0)

    three = cost_one(O("O5", 3, None), [M("O5", 1, 1100.0)], [L("O5", 0, 0.0)], base)
    eq("1100 元分 3 件：单位成本 366.67", three["unit"], 366.67)
    eq("没报价：判定 缺报价", three["judge"], "缺报价")

    noqty = cost_one(O("O6", None, 1500), m1, l1, base)
    eq("没数量：判定 缺数量", noqty["judge"], "缺数量")

    hour_amt = cost_one(o1, m1, [L("O1", 10, None, amount=650.0)], base)
    eq("直接给人工费 650 就按 650 算", hour_amt["labor"], 650.0)

    # 单位成本偏离：同产品三单 11.00 / 9.80 / 20.50，中位数 11.00 → 20.50 那单偏离 86.4%
    rows = compute_orders(
        [O("A1", 100, 1500), O("A2", 200, 3200), O("A3", 60, 1400)],
        [M("A1", 1, 500.0), M("A2", 1, 1000.0), M("A3", 1, 750.0)],
        [L("A1", 10), L("A2", 16), L("A3", 8)], base)
    by = {r["rec"]["order"]: r for r in rows}
    eq("同产品中位数 11.00", by["A3"]["dev_med"], 11.0)
    eq("A3 单位成本 20.50", by["A3"]["unit"], 20.5)
    eq("A3 偏离 86.4%", by["A3"]["dev"], 86.4)
    eq("A3 超 20% 标偏离", has_dev(by["A3"], base), True)
    eq("A2 偏离 10.9% 不标", has_dev(by["A2"], base), False)

    # 表头识别：单号 / 产品名称 / 订单数量 / 含税金额 / 增值税率
    cols = detect_columns(["单号", "客户名称", "产品名称", "订单数量", "含税金额", "增值税率"],
                          ORDER_ALIASES, ORDER_ORDER)
    eq("表头认出货：单号、数量、报价、税率",
       (cols.get("order"), cols.get("qty"), cols.get("quote"), cols.get("tax")), (0, 3, 4, 5))
    lcols = detect_columns(["单号", "工序", "实际工时", "工时单价"], LAB_ALIASES, LAB_ORDER)
    eq("工时表头认出货：工时、费率", (lcols.get("hours"), lcols.get("rate")), (2, 3))
    eq("税率写法 13% 认成 0.13", to_rate("13%"), 0.13)
    eq("工时写法 10小时 认成 10", to_num("10小时"), 10.0)
    eq("金额写法 1,000.5 认成 1000.5", to_num("1,000.5"), 1000.5)

    print("\n二、示例和口径提醒")
    print("  示例：O1 用料 500、工时 10 小时 × 50 元 = 500、制造费用按人工 20% 摊 100，总成本 1100；"
          "100 件 → 单位成本 11.00。")
    print("  报价 1500 元含税 13%，不含税 1327.43；毛利 227.43、毛利率 17.1%。分摊率改 30% 则总成本 1150、"
          "单位成本 11.50。")
    print("  缺用料或缺工时的单一律判「成本不全」，不出总成本和毛利——不拿缺数据的单报价。")
    print()
    if fails:
        print(f"✘ 自检没通过：{len(fails)} 项对不上（{'、'.join(fails)}）")
        return 2
    print(f"✔ 自检通过：{stat['n']} 项算例都对")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    path = hk.new_path(out_dir / "订单成本示例.xlsx")

    orders = [
        ("O1", "华东机械", "支架A", 100, 1500, 0.13, "已完成"),
        ("O2", "华东机械", "支架A", 200, 3200, 0.13, "已完成"),
        ("O3", "南方电器", "底座B", 50, 600, 0.13, "已完成"),
        ("O4", "南方电器", "底座B", 80, 2400, 0.13, "生产中"),
        ("O5", "恒信科技", "外壳C", 60, 1800, 0.13, "已完成"),
        ("O6", "恒信科技", "支架A", 60, 1400, 0.13, "已完成"),
    ]
    mats = [
        ("O1", "钢板", 100, 3.0, None),
        ("O1", "螺栓", 200, 1.0, None),
        ("O2", "钢板", 200, 3.0, None),
        ("O2", "螺栓", 400, 1.0, None),
        ("O3", "型材", 60, 5.0, None),
        ("O3", "螺栓", 100, 1.0, None),
        ("O4", "型材", 80, 5.0, None),
        ("O6", "钢板", 150, 3.0, None),
        ("O6", "螺栓", 300, 1.0, None),
    ]
    labs = [
        ("O1", "下料", 4, 50.0),
        ("O1", "装配", 6, 50.0),
        ("O2", "下料", 6, 50.0),
        ("O2", "装配", 10, 50.0),
        ("O3", "装配", 4, 50.0),
        ("O5", "下料", 2, 50.0),
        ("O5", "装配", 3, 50.0),
        ("O6", "下料", 3, 50.0),
        ("O6", "装配", 5, 50.0),
    ]

    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="DCE6F1")

    def put(ws, title, head, rows, widths):
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=12)
        for j, h in enumerate(head, 1):
            c = ws.cell(2, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center")
        for i, r in enumerate(rows):
            for j, v in enumerate(r, 1):
                ws.cell(3 + i, j, v)
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[chr(64 + j)].width = w
        ws.freeze_panes = "A3"

    ws = wb.active
    ws.title = "订单"
    put(ws, "订单表（一行一单；报价是含税金额）",
        ["订单号", "客户", "产品", "数量", "报价（含税）", "税率", "状态"],
        orders, [12, 14, 12, 8, 14, 8, 10])
    put(wb.create_sheet("用料"), "用料表（一行一个物料；填金额或数量×单价都行）",
        ["订单号", "物料", "数量", "单价", "金额"], mats, [12, 14, 10, 10, 12])
    put(wb.create_sheet("工时"), "工时表（一行一道工序；费率为空按缺省 50 元/小时）",
        ["订单号", "工序", "工时", "费率"], labs, [12, 14, 10, 10])
    wb.save(str(path))

    print(f"造好了：{path}")
    print("  6 单、9 行用料、9 行工时；故意留了：1 张亏损单（O3）、1 张缺工时（O4）、"
          "1 张缺用料（O5）、1 张低毛利且单位成本偏离（O6）。")
    print("\n接着跑：check　和　cost 订单成本示例.xlsx")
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
    print("CSV 用标准库读，Excel 用 openpyxl；不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="jc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("cost", help="算订单成本：出成本核算 Excel（订单成本、按产品、异常清单、分摊口径）")
    c.add_argument("file", help="订单/用料/工时放在一个 Excel 里，或者先给订单文件")
    c.add_argument("--materials", help="用料表在单独的文件里时指定")
    c.add_argument("--labor", help="工时表在单独的文件里时指定")
    c.add_argument("--orders-sheet", help="订单表是哪一张（默认自动认）")
    c.add_argument("--materials-sheet", help="用料表是哪一张")
    c.add_argument("--labor-sheet", help="工时表是哪一张")
    c.add_argument("--oh-method", choices=list(METHODS), default="labor",
                   help="制造费用分摊：labor 按人工比例（默认）、hours 按工时、material 按材料、fixed 固定金额")
    c.add_argument("--oh-rate", type=float, help="分摊费率：比例 0.2 或 20 都行；按工时是元/小时；固定是元/单")
    c.add_argument("--labor-rate", type=float, help="工时没填费率时按多少元/小时算，默认 50")
    c.add_argument("--tax", type=float, help="报价税率，默认 13（%）；单行填了税率就用单行的")
    c.add_argument("--basis", choices=("net", "gross"), default="net",
                   help="毛利和谁比：net 不含税报价（默认）、gross 含税报价")
    c.add_argument("--min-margin", type=float, help="毛利率低于多少算低毛利，默认 10（%%）")
    c.add_argument("--dev", type=float, help="同产品单位成本偏离中位数超过多少（%%）提示，默认 20")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="自检：内置算例断言料工费、单位成本、毛利和四舍五入都对")

    c = s.add_parser("sample", help="造示例：订单成本示例.xlsx（订单、用料、工时三张表，故意留问题）")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"cost": cmd_cost, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
