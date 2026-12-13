"""三单匹配：读采购订单（订单号、供应商、物料、数量、单价、金额）、入库单（订单号、物料、
入库数量、日期）和发票（发票号、订单号、物料、数量、单价、金额、税额），按订单号 + 物料匹配，
算数量、单价、金额差异和税额，标数量不符、单价不符、金额超容差、无单、未开票、重复发票；
出匹配结果 Excel 和异常说明 Markdown。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("匹配只按三张表里的数字算：金额按不含税金额、价税合计 = 金额 + 税额；容差按参数判定。"
            "差异原因是推断的，退货、折让、运费、预付款、红字发票都可能造成差异，"
            "以合同、订单变更单和入库验收单为准；涉及付款、索赔的，先让采购和财务确认。")

ISSUE_ORDER = ["无单", "未开票", "重复发票", "数量不符", "单价不符", "金额超容差", "入库异常"]

ALIASES_PO = {
    "order": ("采购订单号", "订单号", "订单编号", "采购单号", "po号", "单号", "订单"),
    "supplier": ("供应商名称", "供应商", "厂商", "供货商", "供货单位", "卖方"),
    "material": ("物料编码", "物料名称", "物料", "物料号", "料号", "品名", "货物名称", "存货编码", "存货名称"),
    "qty": ("订单数量", "采购数量", "订购数量", "数量"),
    "price": ("采购单价", "订单单价", "单价", "含税单价", "价格"),
    "amount": ("订单金额", "采购金额", "金额", "货款金额"),
}
ORDER_PO = ["order", "supplier", "material", "qty", "price", "amount"]
NAME_PO = {"order": "订单号", "supplier": "供应商", "material": "物料", "qty": "订单数量",
           "price": "订单单价", "amount": "订单金额"}

ALIASES_GRN = {
    "order": ("采购订单号", "订单号", "订单编号", "采购单号", "单号", "订单"),
    "material": ("物料编码", "物料名称", "物料", "物料号", "料号", "品名", "货物名称", "存货编码", "存货名称"),
    "qty": ("入库数量", "收货数量", "实收数量", "到货数量", "数量"),
    "date": ("入库日期", "收货日期", "到货日期", "日期", "入库时间"),
}
ORDER_GRN = ["order", "material", "qty", "date"]
NAME_GRN = {"order": "订单号", "material": "物料", "qty": "入库数量", "date": "入库日期"}

ALIASES_INV = {
    "invoice": ("发票号码", "发票号", "发票编号", "发票代码", "票据号", "发票"),
    "order": ("采购订单号", "订单号", "订单编号", "采购单号", "单号", "对应订单"),
    "material": ("物料编码", "物料名称", "物料", "物料号", "料号", "品名", "货物名称", "存货编码", "存货名称"),
    "qty": ("开票数量", "发票数量", "数量"),
    "price": ("开票单价", "发票单价", "单价", "价格"),
    "amount": ("不含税金额", "开票金额", "发票金额", "金额", "货款金额"),
    "tax": ("税额", "增值税额", "增值税", "税金", "进项税额"),
}
ORDER_INV = ["invoice", "order", "material", "qty", "price", "amount", "tax"]
NAME_INV = {"invoice": "发票号", "order": "订单号", "material": "物料", "qty": "数量",
            "price": "单价", "amount": "金额", "tax": "税额"}

EXCLUDE = ("合计", "小计", "总计", "备注", "说明", "序号", "价税合计")

DEFAULT_QTY_TOL = "0"
DEFAULT_PRICE_TOL = "0.01"
DEFAULT_AMT_TOL = "0.01"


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
            if i in used or not h or any(t in h for t in EXCLUDE):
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


def find_header(rows, aliases, order):
    best = (-1, None, {})
    for i, r in enumerate(rows[:20]):
        cols = detect_columns(r, aliases, order)
        score = len(cols) + (3 if "order" in cols else 0) + (2 if "material" in cols else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def read_rows(f, sheet, aliases, order):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError(f"{f.name} 是 CSV，没有工作表，去掉 --sheet")
        text = hk.read_text(f)
        head = text[:4000]
        import csv
        import io
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)], "CSV"
    if suffix == ".xls":
        raise hk.UserError(f"{f.name} 是老的 .xls：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"{f.name} 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        if sheet:
            if sheet not in wb.sheetnames:
                raise hk.UserError(f"{f.name} 里没有叫「{sheet}」的表；有：{'、'.join(wb.sheetnames)}")
            names = [sheet]
        else:
            names = list(wb.sheetnames)
        best = None
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if not rows:
                continue
            rows = rows[:20000]
            _, cols = find_header(rows, aliases, order)
            score = len(cols) + (3 if "order" in cols else 0) + (2 if "material" in cols else 0)
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError(f"{f.name} 是空的")
        return best[2], best[1]
    finally:
        wb.close()


DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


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
    s = str(v).strip().replace("　", " ")
    if not s:
        return None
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
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    s = s.replace("元", "").replace("整", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1))
    x *= {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def fmt_d(d):
    return "" if d is None else d.isoformat()


def money(x, dec=2):
    return "—" if x is None else f"{x:,.{dec}f}"


def pct(x, dec=2):
    return "—" if x is None else f"{x * 100:.{dec}f}%"


def key_text(v):
    """订单号、物料统一成文本：1001 和 1001.0 认成同一个"""
    if v is None:
        return ""
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, int):
        return str(v)
    return str(v).strip()


def key_of(order, material):
    return key_text(order), key_text(material)


# ---------- 容差 ----------

def parse_tol(s, default, label):
    raw = str(s).strip() if s is not None and str(s).strip() != "" else default
    try:
        if raw.endswith("%"):
            return ("rel", float(raw[:-1]) / 100)
        return ("abs", float(raw))
    except ValueError:
        raise hk.UserError(f"{label} 写成 0.01 或 1% 这样")


def exceeds(diff, spec, base=None):
    kind, v = spec
    if diff is None:
        return False
    if kind == "rel":
        if not base:
            return abs(diff) > 1e-9
        return abs(diff) / abs(base) > v + 1e-12
    return abs(diff) > v + 1e-9


def tol_text(spec, unit="元"):
    kind, v = spec
    if kind == "rel":
        return f"{v * 100:g}%"
    return "0" if v == 0 else f"{v:g} {unit}"


# ---------- 解析 ----------

def parse_po(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        order = key_text(g("order"))
        if order in ("合计", "小计", "总计") or order.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "order": order, "material": key_text(g("material")),
               "supplier": str(g("supplier") or "").strip(), "bad": []}
        rec["qty"] = to_num(g("qty"))
        rec["price"] = to_num(g("price"))
        rec["amount"] = to_num(g("amount"))
        rec["qty_raw"] = g("qty")
        rec["price_raw"] = g("price")
        rec["amount_raw"] = g("amount")
        if (not str(g("amount") or "").strip() and rec["amount"] is None
                and rec["qty"] is not None and rec["price"] is not None):
            rec["amount"] = rec["qty"] * rec["price"]
        for role, label in (("qty", "数量"), ("price", "单价"), ("amount", "金额")):
            raw = str(g(role) if g(role) is not None else "").strip()
            if raw and rec[role] is None:
                rec["bad"].append((role, "num", raw))
        out.append(rec)
    return out


def parse_grn(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        order = key_text(g("order"))
        if order in ("合计", "小计", "总计") or order.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "order": order, "material": key_text(g("material")),
               "qty": to_num(g("qty")), "date": parse_date(g("date")), "bad": []}
        rec["qty_raw"] = g("qty")
        rec["date_raw"] = g("date")
        raw = str(g("qty") if g("qty") is not None else "").strip()
        if raw and rec["qty"] is None:
            rec["bad"].append(("qty", "num", raw))
        raw = str(g("date") if g("date") is not None else "").strip()
        if raw and rec["date"] is None:
            rec["bad"].append(("date", "date", raw))
        out.append(rec)
    return out


def parse_inv(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        invoice = str(g("invoice") or "").strip()
        if invoice in ("合计", "小计", "总计") or invoice.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "invoice": invoice, "order": key_text(g("order")),
               "material": key_text(g("material")), "bad": []}
        rec["qty"] = to_num(g("qty"))
        rec["price"] = to_num(g("price"))
        rec["amount"] = to_num(g("amount"))
        rec["tax"] = to_num(g("tax"))
        rec["qty_raw"] = g("qty")
        rec["price_raw"] = g("price")
        rec["amount_raw"] = g("amount")
        rec["tax_raw"] = g("tax")
        if (not str(g("amount") or "").strip() and rec["amount"] is None
                and rec["qty"] is not None and rec["price"] is not None):
            rec["amount"] = rec["qty"] * rec["price"]
        for role, label in (("qty", "数量"), ("price", "单价"), ("amount", "金额"), ("tax", "税额")):
            raw = str(g(role) if g(role) is not None else "").strip()
            if raw and rec[role] is None:
                rec["bad"].append((role, "num", raw))
        if rec["tax"] is None:
            rec["tax"] = 0.0
        out.append(rec)
    return out


# ---------- 匹配 ----------

def aggregate(po_rows, grn_rows, inv_rows):
    po, grn, invs = {}, {}, {}
    for r in po_rows:
        k = (r["order"], r["material"])
        if k in po:
            po[k].setdefault("dups", []).append(r)
        else:
            po[k] = {"qty": r["qty"], "price": r["price"], "amount": r["amount"],
                     "supplier": r["supplier"], "row": r["row"], "dups": [], "rec": r}
    for r in grn_rows:
        k = (r["order"], r["material"])
        g = grn.setdefault(k, {"qty": 0.0, "dates": [], "rows": [], "bad": False})
        g["qty"] += r["qty"] or 0
        if r["date"]:
            g["dates"].append(r["date"])
        g["rows"].append(r["row"])
        if r["bad"]:
            g["bad"] = True
    for r in inv_rows:
        invs.setdefault((r["order"], r["material"]), []).append(r)
    return po, grn, invs


def build_match(po, grn, invs, tol):
    tq, tp, ta = tol
    keys = list(po.keys())
    for k in grn:
        if k not in po and k not in keys:
            keys.append(k)
    for k in invs:
        if k not in keys:
            keys.append(k)
    keys.sort(key=lambda k: (k[0], k[1]))

    details, issues = [], []
    for k in keys:
        p = po.get(k)
        g = grn.get(k)
        il = invs.get(k, [])
        order, material = k
        supplier = p["supplier"] if p else ""
        po_qty = p["qty"] if p else None
        po_price = p["price"] if p else None
        po_amount = p["amount"] if p else None
        grn_qty = g["qty"] if g else None
        inv_qty = sum(x["qty"] or 0 for x in il) if il else None
        inv_amount = sum(x["amount"] or 0 for x in il) if il else None
        inv_tax = sum(x["tax"] or 0 for x in il) if il else None
        prices = [x["price"] for x in il if x["price"] is not None]
        inv_price = (sum(prices) / len(prices)) if prices else None
        mixed_price = len({round(x, 6) for x in prices}) > 1
        notes, types = [], []

        if p and g and grn_qty is not None and po_qty is not None and abs(grn_qty - po_qty) > 0:
            notes.append(f"入库 {grn_qty:g}，订单 {po_qty:g}")

        if not p and not il:
            notes.append("只有入库单，采购订单里没有这个订单号 + 物料")
        elif not p:
            types.append("无单")
            if not order:
                why = "发票没填订单号"
            elif not material:
                why = f"发票没填物料，订单 {order} 对不上"
            else:
                why = f"订单号 {order} 在采购订单里没有，或订单里没有物料 {material}"
            msg = why
            notes.append(msg)
            issues.append({"type": "无单", "key": k, "supplier": supplier or "（无单）",
                           "invoice": "、".join(sorted({x["invoice"] for x in il if x["invoice"]})) or "—",
                           "diff": inv_amount or 0, "detail": f"发票 {money(inv_amount)} 元；{why}",
                           "advice": "退回发票，或让采购补订单/补订单变更；没有订单不能付款"})
        else:
            # 数量
            if il and inv_qty is not None and po_qty is not None and exceeds(inv_qty - po_qty, tq, po_qty):
                types.append("数量不符")
                extra = ""
                if grn_qty is not None and abs(inv_qty - grn_qty) > 1e-9:
                    extra = f"；入库 {grn_qty:g}"
                notes.append(f"发票数量 {inv_qty:g}，订单 {po_qty:g}（差 {inv_qty - po_qty:+g}）{extra}")
                issues.append({"type": "数量不符", "key": k, "supplier": supplier,
                               "invoice": "、".join(sorted({x["invoice"] for x in il if x["invoice"]})),
                               "diff": (inv_qty - po_qty) * (po_price or 0),
                               "detail": f"订单 {po_qty:g}，发票 {inv_qty:g}，差 {inv_qty - po_qty:+g}{extra}",
                               "advice": ("发票多开：让对方红冲重开，或补订单变更；没入库的部分先别付款"
                                          if inv_qty > po_qty else
                                          "发票少开：确认是不是分批开票，剩余部分催对方补开")})
            # 单价（逐张发票比，能指出是哪一张）
            for x in il:
                if x["price"] is None or po_price is None:
                    continue
                d = x["price"] - po_price
                rate = (d / po_price) if po_price else None
                if exceeds(d, tp, po_price):
                    types.append("单价不符")
                    notes.append(f"{x['invoice'] or '发票'} 单价 {x['price']:g}，订单 {po_price:g}"
                                 f"（{rate * 100:+.2f}%）")
                    issues.append({"type": "单价不符", "key": k, "supplier": supplier,
                                   "invoice": x["invoice"], "diff": d * (x["qty"] or 0),
                                   "detail": f"订单单价 {po_price:,.4f}，发票单价 {x['price']:,.4f}，"
                                             f"差 {d:+,.4f}（{rate * 100:+.2f}%），数量 {x['qty']:g}",
                                   "advice": "核对合同价和调价单：在容差内可放行；超出的让对方按订单价重开，"
                                             "或走价格变更审批后再付款"})
            # 金额：发票自身的 金额 要等于 数量×单价
            for x in il:
                if x["amount"] is None or x["qty"] is None or x["price"] is None:
                    continue
                expect = x["qty"] * x["price"]
                d = x["amount"] - expect
                if exceeds(d, ta, expect):
                    types.append("金额超容差")
                    notes.append(f"{x['invoice'] or '发票'} 金额 {x['amount']:g}，数量×单价 {expect:g}")
                    issues.append({"type": "金额超容差", "key": k, "supplier": supplier,
                                   "invoice": x["invoice"], "diff": d,
                                   "detail": f"发票金额 {money(x['amount'])}，数量 {x['qty']:g} × 单价 "
                                             f"{x['price']:,.4f} = {money(expect)}，差 {d:+,.2f}",
                                   "advice": "发票金额要等于数量×单价：运费、折扣、包装费单列，"
                                             "算不出来的让对方重开"})
            # 重复发票：同号同单同料多行
            seen = {}
            for x in il:
                if x["invoice"]:
                    seen.setdefault(x["invoice"], []).append(x)
            for no, xs in seen.items():
                if len(xs) > 1:
                    types.append("重复发票")
                    rows_txt = "、".join(str(x["row"]) for x in xs)
                    notes.append(f"发票号 {no} 在第 {rows_txt} 行出现 {len(xs)} 次")
                    issues.append({"type": "重复发票", "key": k, "supplier": supplier,
                                   "invoice": no, "diff": sum(x["amount"] or 0 for x in xs[1:]),
                                   "detail": f"同一发票号在订单 {order}、物料 {material} 上出现 "
                                             f"{len(xs)} 次（第 {rows_txt} 行）",
                                   "advice": "删掉重复行或改成正确的发票号；重复录入会让应付和进项税算重"})
            # 重复发票：多张发票覆盖同一订单超额
            nos = {x["invoice"] for x in il if x["invoice"]}
            if len(nos) > 1 and po_qty is not None and inv_qty is not None and \
                    exceeds(inv_qty - po_qty, tq, po_qty):
                types.append("重复发票")
                notes.append(f"{len(nos)} 张发票合计 {inv_qty:g}，超过订单 {po_qty:g}")
                issues.append({"type": "重复发票", "key": k, "supplier": supplier,
                               "invoice": "、".join(sorted(nos)),
                               "diff": (inv_qty - po_qty) * (po_price or 0),
                               "detail": f"{len(nos)} 张发票（{'、'.join(sorted(nos))}）合计开票 "
                                         f"{inv_qty:g}，超过订单 {po_qty:g}",
                               "advice": "核对是不是重复开票或把其他订单的货开到了这张订单上；"
                                         "多开的部分让对方红冲"})
            # 未开票：订单有入库、发票没开够
            if g and po_qty is not None and grn_qty is not None and \
                    grn_qty > (inv_qty or 0) + 1e-9 and \
                    exceeds(grn_qty - (inv_qty or 0), tq, grn_qty):
                short = grn_qty - (inv_qty or 0)
                types.append("未开票")
                notes.append(f"入库 {grn_qty:g}，已开票 {inv_qty or 0:g}，还差 {short:g}")
                issues.append({"type": "未开票", "key": k, "supplier": supplier,
                               "invoice": "—", "diff": short * (po_price or 0),
                               "detail": f"订单 {po_qty:g}，入库 {grn_qty:g}，已开票 {inv_qty or 0:g}，"
                                         f"未开票 {short:g}",
                               "advice": f"催供应商就未开票的 {short:g} 开票；核对入库单和验收单，"
                                         "别把未验收的货算进去"})

        status = "；".join(dict.fromkeys(types)) if types else "完全匹配"
        if not types:
            diffs = []
            if inv_qty is not None and po_qty is not None and abs(inv_qty - po_qty) > 1e-9:
                diffs.append(1)
            if inv_price is not None and po_price is not None and abs(inv_price - po_price) > 1e-9:
                diffs.append(1)
            if inv_amount is not None and po_amount is not None and abs(inv_amount - po_amount) > 1e-9:
                diffs.append(1)
            if diffs:
                status = "匹配（容差内）"
        if not p and not il and g:
            status = "入库无订单"
            notes.append("只有入库单，采购订单里没有这个订单号 + 物料")
        if p and il and not g:
            if status in ("完全匹配", "匹配（容差内）"):
                status = "未入库"
            elif "未入库" not in status:
                status += "；未入库"
            notes.append("没有入库记录（先入库验收再付款）")
        if p and not il and not g:
            status = "未执行"
            notes.append("订单下了，还没入库也没开票")
        if p and not il and g:
            status = "未开票"

        details.append({
            "key": k, "order": order, "material": material, "supplier": supplier,
            "po_qty": po_qty, "po_price": po_price, "po_amount": po_amount,
            "grn_qty": grn_qty, "grn_date": min(g["dates"]) if g and g["dates"] else None,
            "inv_qty": inv_qty, "inv_price": inv_price, "inv_amount": inv_amount,
            "inv_tax": inv_tax, "mixed_price": mixed_price,
            "invoice": "、".join(sorted({x["invoice"] for x in il if x["invoice"]})) or "",
            "qty_diff": (inv_qty - po_qty) if inv_qty is not None and po_qty is not None else None,
            "price_diff": (inv_price - po_price) if inv_price is not None and po_price is not None else None,
            "price_rate": ((inv_price - po_price) / po_price) if inv_price is not None and po_price else None,
            "amount_diff": (inv_amount - po_amount) if inv_amount is not None and po_amount is not None else None,
            "status": status, "notes": "；".join(dict.fromkeys(notes)),
            "types": list(dict.fromkeys(types)),
        })
    return details, issues


def uninvoiced(details):
    out = []
    for d in details:
        if d["po_qty"] is None or d["grn_qty"] is None:
            continue
        short = d["grn_qty"] - (d["inv_qty"] or 0)
        if short <= 1e-9:
            continue
        out.append({
            "order": d["order"], "supplier": d["supplier"], "material": d["material"],
            "po_qty": d["po_qty"], "po_price": d["po_price"], "po_amount": d["po_amount"],
            "grn_qty": d["grn_qty"], "inv_qty": d["inv_qty"] or 0, "short": short,
            "short_amount": short * (d["po_price"] or 0), "grn_date": d["grn_date"],
        })
    out.sort(key=lambda x: -x["short_amount"])
    return out


def duplicated(invs, po):
    out = []
    seen = {}
    for k, lines in invs.items():
        for x in lines:
            if x["invoice"]:
                seen.setdefault((x["invoice"], k), []).append(x)
    for (no, k), xs in sorted(seen.items()):
        if len(xs) > 1:
            out.append({"invoice": no, "order": k[0], "material": k[1], "kind": "同号重复行",
                        "count": len(xs), "rows": "、".join(str(x["row"]) for x in xs),
                        "qty": sum(x["qty"] or 0 for x in xs),
                        "amount": sum(x["amount"] or 0 for x in xs), "po_qty": None,
                        "note": f"发票号 {no} 在同一订单同一物料出现 {len(xs)} 次"})
    for k, lines in invs.items():
        nos = {x["invoice"] for x in lines if x["invoice"]}
        p = po.get(k)
        q = sum(x["qty"] or 0 for x in lines)
        if len(nos) > 1 and p and p["qty"] is not None and q > p["qty"] + 1e-9:
            out.append({"invoice": "、".join(sorted(nos)), "order": k[0], "material": k[1],
                        "kind": "多张发票覆盖", "count": len(nos),
                        "rows": "、".join(str(x["row"]) for x in lines), "qty": q,
                        "amount": sum(x["amount"] or 0 for x in lines), "po_qty": None,
                        "note": f"{len(nos)} 张发票合计开票 {q:g}"})
    return out


# ---------- 检查 ----------

def validate(po_rows, grn_rows, inv_rows, tol, po_index):
    tq, tp, ta = tol
    prob = []

    def add(lv, src, row, who, what, fix):
        prob.append((lv, src, row, who, what, fix))

    # 订单
    seen = {}
    for r in po_rows:
        wid = f"{r['order'] or '（订单号空）'} / {r['material'] or '（物料空）'}"
        for role, kind, raw in r["bad"]:
            add("✘", "采购订单", r["row"], wid, f"{NAME_PO.get(role, role)}不是数字：{raw}", "只填数字，不要写单位")
        if not r["order"]:
            add("✘", "采购订单", r["row"], wid, "订单号空着", "每一行都要写订单号：三张表靠订单号 + 物料对上")
        if not r["material"]:
            add("✘", "采购订单", r["row"], wid, "物料空着", "补上物料编码或名称；三张表写法要一致")
        if r["qty"] is not None and r["qty"] < 0:
            add("✘", "采购订单", r["row"], wid, f"订单数量是负数：{r['qty']:g}", "数量填正数；退货、红冲单独走流程")
        if r["price"] is not None and r["price"] <= 0:
            add("✘", "采购订单", r["row"], wid, f"订单单价是 {r['price']:g}", "单价必须大于 0；赠品、样品单独标零价单")
        if r["qty"] is not None and r["price"] is not None and r["amount"] is not None:
            expect = r["qty"] * r["price"]
            if exceeds(r["amount"] - expect, ta, expect):
                add("✘", "采购订单", r["row"], wid,
                    f"金额 {money(r['amount'])} 与数量×单价 {money(expect)} 对不上（差 {r['amount'] - expect:+,.2f}）",
                    "订单金额要等于数量×单价；含运费、折扣的请拆成单独行或另附费用单")
        if r["order"] and r["material"]:
            seen.setdefault((r["order"], r["material"]), []).append(r["row"])
    for (order, material), rows in seen.items():
        if len(rows) > 1:
            add("✘", "采购订单", rows[0], f"{order} / {material}",
                f"同一订单同一物料有 {len(rows)} 行（第 {'、'.join(map(str, rows))} 行）",
                "同一物料合并成一行，或分批下单用不同的订单号；重复行会让订单数量算重")

    # 入库
    for r in grn_rows:
        wid = f"{r['order'] or '（订单号空）'} / {r['material'] or '（物料空）'}"
        for role, kind, raw in r["bad"]:
            if kind == "date":
                add("✘", "入库单", r["row"], wid, f"入库日期认不出：{raw}",
                    "改成 2026-12-01 这样（或 Excel 日期格式、2026年12月1日、20261201）")
            else:
                add("✘", "入库单", r["row"], wid, f"入库数量不是数字：{raw}", "只填数字")
        if not r["order"]:
            add("✘", "入库单", r["row"], wid, "订单号空着", "补上对应的采购订单号")
        if not r["material"]:
            add("✘", "入库单", r["row"], wid, "物料空着", "补上物料编码或名称")
        if r["qty"] is not None and r["qty"] < 0:
            add("✘", "入库单", r["row"], wid, f"入库数量是负数：{r['qty']:g}", "数量填正数；退货出库单独记")
        if r["qty"] == 0:
            add("⚠", "入库单", r["row"], wid, "入库数量是 0", "确认是不是待收行；0 入库不要占一行")
        if r["order"] and r["material"] and (r["order"], r["material"]) not in po_index:
            add("⚠", "入库单", r["row"], wid, "订单号 + 物料在采购订单里找不到",
                "核对订单号和物料写法；没有订单的入库先查清来源，别直接付款")

    # 发票
    seen_inv = {}
    for r in inv_rows:
        wid = f"{r['invoice'] or '（发票号空）'} / {r['order'] or '（订单号空）'} / {r['material'] or '（物料空）'}"
        for role, kind, raw in r["bad"]:
            add("✘", "发票", r["row"], wid, f"「{NAME_INV.get(role, role)}」不是数字：{raw}",
                "只填数字，不要写「元」「%」；没有税额的留空")
        if not r["invoice"]:
            add("✘", "发票", r["row"], wid, "发票号空着", "补上发票号码：重复发票和查重都靠它")
        if not r["order"]:
            add("✘", "发票", r["row"], wid, "订单号空着", "补上这张发票对应的采购订单号；没有订单的发票不能付款")
        if not r["material"]:
            add("✘", "发票", r["row"], wid, "物料空着", "补上物料编码或名称，要和订单、入库单写法一致")
        if r["qty"] is not None and r["qty"] < 0:
            add("✘", "发票", r["row"], wid, f"数量是负数：{r['qty']:g}", "数量填正数；红字发票单独一张负数发票走流程")
        if r["qty"] == 0:
            add("⚠", "发票", r["row"], wid, "数量是 0", "确认是不是只有费用没有货；0 数量的行不要开在货品发票上")
        if r["price"] is not None and r["price"] == 0:
            add("✘", "发票", r["row"], wid, "单价是 0", "货品单价不能为 0；赠品、样品请在订单和发票上注明零价原因")
        elif r["price"] is not None and r["price"] < 0:
            add("✘", "发票", r["row"], wid, f"单价是负数：{r['price']:g}", "单价填正数；红冲用红字发票")
        if r["qty"] is not None and r["price"] is not None and r["amount"] is not None:
            expect = r["qty"] * r["price"]
            if exceeds(r["amount"] - expect, ta, expect):
                add("✘", "发票", r["row"], wid,
                    f"金额 {money(r['amount'])} 与数量×单价 {money(expect)} 对不上（差 {r['amount'] - expect:+,.2f}）",
                    "发票金额要等于数量×单价；运费、折扣、包装费要单列，不能混在货品金额里")
        if r["tax"] is not None and r["tax"] < 0:
            add("⚠", "发票", r["row"], wid, f"税额是负数：{r['tax']:g}", "红字发票单独一张；负数税额要和蓝字票对上")
        if r["invoice"] and r["order"] and r["material"]:
            k = (r["invoice"], r["order"], r["material"])
            seen_inv.setdefault(k, []).append(r["row"])
        if r["order"] and r["material"] and (r["order"], r["material"]) not in po_index:
            add("⚠", "发票", r["row"], wid, "订单号 + 物料在采购订单里找不到（无单）",
                "退回发票或让采购补订单；没有订单的发票不能付款")
    for (no, order, material), rows in seen_inv.items():
        if len(rows) > 1:
            add("⚠", "发票", rows[0], f"{no} / {order} / {material}",
                f"同一发票号 + 订单 + 物料有 {len(rows)} 行（第 {'、'.join(map(str, rows))} 行）",
                "合并重复行或改成正确的发票号；重复行会让开票数量翻倍")
    order_ = {"✘": 0, "⚠": 1}
    prob.sort(key=lambda p: (order_[p[0]], p[2]))
    return prob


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,]+(?:\.\d+)?", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

HEAD_FILL = "DCE6F1"
RED = "FFC7CE"
YELLOW = "FFEB9C"
GREEN = "C6EFCE"
GREY = "EDEDED"


def write_head(ws, head, widths, row=1, freeze=None):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    if freeze:
        ws.freeze_panes = freeze
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def match_xlsx(out, details, issues, no_inv, dups, suppliers, tol, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    red = PatternFill("solid", fgColor=RED)
    yellow = PatternFill("solid", fgColor=YELLOW)
    green = PatternFill("solid", fgColor=GREEN)
    grey = PatternFill("solid", fgColor=GREY)

    ws = wb.active
    ws.title = "匹配明细"
    head = ["订单号", "供应商", "物料", "订单数量", "订单单价", "订单金额", "入库数量", "入库日期",
            "发票号", "发票数量", "发票单价", "发票金额", "税额", "数量差异", "单价差异",
            "单价差异率", "金额差异", "匹配状态", "说明"]
    write_head(ws, head, [13, 14, 12, 9, 10, 12, 9, 11, 15, 9, 10, 12, 10, 9, 9, 10, 11, 20, 46],
               freeze="D2")
    ws.auto_filter.ref = f"A1:S{len(details) + 1}"
    for i, d in enumerate(details, 2):
        vals = [d["order"], d["supplier"] or "（无单）", d["material"], d["po_qty"], d["po_price"],
                d["po_amount"], d["grn_qty"], d["grn_date"], d["invoice"], d["inv_qty"],
                d["inv_price"], d["inv_amount"], d["inv_tax"], d["qty_diff"], d["price_diff"],
                d["price_rate"], d["amount_diff"], d["status"], d["notes"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (4, 7, 10, 14):
                c.number_format = "#,##0.####"
            elif j in (5, 11):
                c.number_format = "#,##0.00##"
            elif j in (6, 12, 13, 15, 17):
                c.number_format = "#,##0.00"
            elif j == 16:
                c.number_format = "0.00%"
            elif j == 8:
                c.number_format = "yyyy-mm-dd"
        if d["status"] == "完全匹配":
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = green
        elif d["status"] in ("匹配（容差内）",):
            ws.cell(i, 18).fill = green
        elif d["status"] in ("未开票",):
            ws.cell(i, 18).fill = yellow
        else:
            ws.cell(i, 18).fill = red

    ws2 = wb.create_sheet("差异清单")
    head = ["序号", "类型", "订单号", "物料", "供应商", "发票号", "差异金额", "说明", "怎么处理"]
    write_head(ws2, head, [5, 11, 13, 12, 14, 16, 12, 52, 60], freeze="C2")
    ws2.auto_filter.ref = f"A1:I{len(issues) + 1}"
    for i, x in enumerate(issues, 2):
        vals = [i - 1, x["type"], x["key"][0], x["key"][1], x["supplier"], x["invoice"],
                x["diff"], x["detail"], x["advice"]]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i, j, v)
            if j == 7:
                c.number_format = "#,##0.00"
            if j in (1, 2):
                c.alignment = Alignment(horizontal="center")
        if x["type"] in ("无单", "重复发票"):
            ws2.cell(i, 2).fill = red
        elif x["type"] in ("未开票", "数量不符"):
            ws2.cell(i, 2).fill = yellow

    ws3 = wb.create_sheet("未开票")
    head = ["订单号", "供应商", "物料", "订单数量", "订单单价", "订单金额", "入库数量",
            "已开票数量", "未开票数量", "未开票金额", "入库日期", "建议"]
    write_head(ws3, head, [13, 14, 12, 9, 10, 12, 9, 10, 10, 12, 11, 44], freeze="D2")
    for i, x in enumerate(no_inv, 2):
        vals = [x["order"], x["supplier"], x["material"], x["po_qty"], x["po_price"], x["po_amount"],
                x["grn_qty"], x["inv_qty"], x["short"], x["short_amount"], x["grn_date"],
                "催供应商开票；核对入库验收单，未验收的别催"]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(i, j, v)
            if j in (4, 7, 8, 9):
                c.number_format = "#,##0.####"
            elif j in (5, 6, 10):
                c.number_format = "#,##0.00"
            elif j == 11:
                c.number_format = "yyyy-mm-dd"
        ws3.cell(i, 9).fill = yellow
    if not no_inv:
        ws3.cell(2, 1, "没有未开票的订单行")

    ws4 = wb.create_sheet("重复发票")
    head = ["发票号", "订单号", "物料", "类型", "次数/张数", "折算数量", "金额合计", "涉及行号", "说明"]
    write_head(ws4, head, [24, 13, 12, 14, 9, 10, 12, 14, 46], freeze="C2")
    for i, x in enumerate(dups, 2):
        vals = [x["invoice"], x["order"], x["material"], x["kind"], x["count"], x["qty"],
                x["amount"], x["rows"], x["note"]]
        for j, v in enumerate(vals, 1):
            c = ws4.cell(i, j, v)
            if j == 6:
                c.number_format = "#,##0.####"
            elif j == 7:
                c.number_format = "#,##0.00"
        if x["kind"] == "同号重复行":
            ws4.cell(i, 4).fill = red
        else:
            ws4.cell(i, 4).fill = yellow
    if not dups:
        ws4.cell(2, 1, "没有重复发票")

    ws5 = wb.create_sheet("按供应商")
    head = ["供应商", "订单行数", "订单金额", "入库金额", "发票金额", "税额", "价税合计",
            "未开票金额", "差异笔数", "无单笔数", "结论"]
    write_head(ws5, head, [18, 9, 14, 14, 14, 12, 14, 14, 9, 9, 40], freeze="B2")
    for i, s in enumerate(suppliers, 2):
        vals = [s["supplier"], s["po_lines"], s["po_amount"], s["grn_amount"], s["inv_amount"],
                s["tax"], s["total"], s["no_inv"], s["issues"], s["no_order"], s["verdict"]]
        for j, v in enumerate(vals, 1):
            c = ws5.cell(i, j, v)
            if j in (3, 4, 5, 6, 7, 8):
                c.number_format = "#,##0.00"
            if j in (2, 9, 10):
                c.alignment = Alignment(horizontal="center")
        if s["issues"] or s["no_order"]:
            ws5.cell(i, 11).fill = yellow
        else:
            ws5.cell(i, 11).fill = green

    r = len(suppliers) + 4
    for line in meta:
        ws5.cell(r, 1, line)
        r += 1
    wb.save(str(out))


# ---------- Markdown ----------

def explain_md(out, details, issues, no_inv, dups, suppliers, tol, src):
    by_type = {}
    for x in issues:
        by_type.setdefault(x["type"], []).append(x)
    complete = [d for d in details if d["status"] == "完全匹配"]
    within = [d for d in details if d["status"] == "匹配（容差内）"]
    pending = [d for d in details if d["status"] == "未执行"]
    bad = [d for d in details if d["status"] not in ("完全匹配", "匹配（容差内）", "未执行")]
    diff_total = sum(abs(x["diff"] or 0) for x in issues)
    L = []
    L.append("# 三单匹配异常说明\n")
    L.append(f"数据来源：{src}\n")
    L.append("## 一、结论\n")
    L.append(f"- 匹配出 **{len(details)}** 个订单行（订单号 + 物料）：完全匹配 {len(complete)}、"
             f"容差内 {len(within)}、有问题 **{len(bad)}**"
             + (f"、还没入库也没开票（未执行）{len(pending)}" if pending else "") + "。")
    L.append(f"- 问题合计 **{len(issues)}** 条，差异金额（绝对值）合计 **{money(diff_total)} 元**；"
             "同一订单行的数量差、重复、未开票会分别计入，这个数只用来看量级。")
    parts = [f"{t} {len(by_type[t])}" for t in ISSUE_ORDER if t in by_type]
    if parts:
        L.append("- 分类：" + "、".join(parts) + "。")
    if no_inv:
        L.append(f"- 已入库未开票 **{len(no_inv)}** 行，未开票金额 **{money(sum(x['short_amount'] for x in no_inv))} 元**。")
    if dups:
        L.append(f"- 重复发票/超额开票 **{len(dups)}** 组，涉及金额 **{money(sum(x['amount'] for x in dups))} 元**。")
    L.append("")

    L.append("## 二、必须处理（按差异金额从大到小）\n")
    top = sorted(issues, key=lambda x: -abs(x["diff"] or 0))[:12]
    if not top:
        L.append("没有差异。\n")
    for i, x in enumerate(top, 1):
        L.append(f"{i}. **【{x['type']}】{x['key'][0]} / {x['key'][1]}**（{x['supplier']}，发票 {x['invoice']}）"
                 f"：{x['detail']}。")
        L.append(f"   处理：{x['advice']}。")
    if len(issues) > 12:
        L.append(f"\n（还有 {len(issues) - 12} 条，见「差异清单」页。）")
    L.append("")

    L.append("## 三、按类型明细\n")
    for t in ISSUE_ORDER:
        xs = by_type.get(t, [])
        if t == "未开票":
            continue
        if not xs:
            continue
        L.append(f"### {t}（{len(xs)}）\n")
        L.append("| 订单号 | 物料 | 供应商 | 发票号 | 差异金额 | 说明 |")
        L.append("|---|---|---|---|---:|---|")
        for x in sorted(xs, key=lambda y: -abs(y["diff"] or 0))[:20]:
            L.append(f"| {x['key'][0]} | {x['key'][1]} | {x['supplier']} | {x['invoice']} | "
                     f"{money(x['diff'])} | {x['detail']} |")
        L.append("")

    L.append("## 四、已入库未开票\n")
    if no_inv:
        L.append("| 订单号 | 供应商 | 物料 | 订单数量 | 入库数量 | 已开票 | 未开票数量 | 未开票金额 | 入库日期 |")
        L.append("|---|---|---|---:|---:|---:|---:|---:|---|")
        for x in no_inv:
            L.append(f"| {x['order']} | {x['supplier']} | {x['material']} | {x['po_qty']:g} | "
                     f"{x['grn_qty']:g} | {x['inv_qty']:g} | {x['short']:g} | "
                     f"{money(x['short_amount'])} | {fmt_d(x['grn_date']) or '—'} |")
    else:
        L.append("没有已入库未开票的订单行。")
    L.append("")

    L.append("## 五、重复发票和超额开票\n")
    if dups:
        L.append("| 发票号 | 订单号 | 物料 | 类型 | 次数/张数 | 数量合计 | 金额合计 | 说明 |")
        L.append("|---|---|---|---|---:|---:|---:|---|")
        for x in dups:
            L.append(f"| {x['invoice']} | {x['order']} | {x['material']} | {x['kind']} | "
                     f"{x['count']} | {x['qty']:g} | {money(x['amount'])} | {x['note']} |")
    else:
        L.append("没有重复发票或超额开票。")
    L.append("")

    L.append("## 六、按供应商\n")
    L.append("| 供应商 | 订单行数 | 订单金额 | 入库金额 | 发票金额 | 税额 | 未开票金额 | 差异笔数 | 结论 |")
    L.append("|---|---:|---:|---:|---:|---:|---:|---:|---|")
    for s in suppliers:
        L.append(f"| {s['supplier']} | {s['po_lines']} | {money(s['po_amount'])} | "
                 f"{money(s['grn_amount'])} | {money(s['inv_amount'])} | {money(s['tax'])} | "
                 f"{money(s['no_inv'])} | {s['issues']} | {s['verdict']} |")
    L.append("")

    L.append("## 七、口径和没算的\n")
    for t in [
        f"容差：数量 {tol_text(tol[0], '个')}、单价 {tol_text(tol[1])}（按订单单价算比例）、"
        f"金额 {tol_text(tol[2])}（按数量×单价算）。可用 --qty-tol / --price-tol / --amt-tol 改，写 0.01 或 1%。",
        "匹配键 = 订单号 + 物料，三张表写法要一致；物料编码统一按文本比，1001 和 1001.0 认成同一个。",
        "数量差异 = 发票数量合计 − 订单数量；单价差异按每张发票逐张比（多张发票取平均价只用于展示）；"
        "金额差异 = 发票金额合计 − 订单金额。",
        "「金额超容差」指发票自身的 金额 ≠ 数量×单价（运费、折扣、包装费混进来就会报），"
        "不是和订单金额比——和订单的差额由数量、单价两项解释。",
        "「无单」= 发票的订单号 + 物料在采购订单里找不到；「未开票」= 订单有入库、发票数量没开够；"
        "「重复发票」= 同号同单同料多行，或多张发票合计超过订单数量。",
        "税额只汇总，不校验税率：表里没有税率，价税合计 = 金额 + 税额，验税请按发票票面核对。",
        "没算的：运杂费、折扣折让、预付款、外币汇率、红字发票冲抵、应付账期；这些按合同和财务制度单独算。",
        "差异原因是推断的：退货、换货、分批到货、订单变更都会造成差异，以合同、订单变更单和入库验收单为准。",
    ]:
        L.append(f"- {t}")
    L.append("")
    L.append(f"> {DISCLAIM}")
    out.write_text("\n".join(L), encoding="utf-8")


def supplier_summary(details, issues):
    groups = {}
    for d in details:
        name = d["supplier"] or "（无单）"
        s = groups.setdefault(name, {"supplier": name, "po_lines": 0, "po_amount": 0.0,
                                     "grn_amount": 0.0, "inv_amount": 0.0, "tax": 0.0,
                                     "no_inv": 0.0, "issues": 0, "no_order": 0})
        if d["supplier"]:
            s["po_lines"] += 1
            s["po_amount"] += d["po_amount"] or 0
            s["grn_amount"] += (d["grn_qty"] or 0) * (d["po_price"] or 0)
        s["inv_amount"] += d["inv_amount"] or 0
        s["tax"] += d["inv_tax"] or 0
        if d["po_qty"] is not None and d["grn_qty"] is not None:
            s["no_inv"] += max(d["grn_qty"] - (d["inv_qty"] or 0), 0) * (d["po_price"] or 0)
    for x in issues:
        name = x["supplier"] or "（无单）"
        s = groups.setdefault(name, {"supplier": name, "po_lines": 0, "po_amount": 0.0,
                                     "grn_amount": 0.0, "inv_amount": 0.0, "tax": 0.0,
                                     "no_inv": 0.0, "issues": 0, "no_order": 0})
        s["issues"] += 1
        if x["type"] == "无单":
            s["no_order"] += 1
    out = []
    for s in groups.values():
        s["total"] = s["inv_amount"] + s["tax"]
        if not s["po_lines"]:
            s["verdict"] = "全部无单：先补订单或退票"
        elif s["issues"] == 0 and s["no_inv"] == 0:
            s["verdict"] = "三单一致，可以付款"
        elif s["issues"] == 0:
            s["verdict"] = "有已入库未开票，催票后付款"
        else:
            s["verdict"] = "有差异，处理完再付款"
        out.append(s)
    out.sort(key=lambda x: (-x["issues"], -x["inv_amount"]))
    return out


# ---------- 读入 ----------

def load_file(a, path, aliases, order, role_labels, required, label):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv", ".xls")
    rows, sheet = read_rows(f, getattr(a, "sheet", None), aliases, order)
    hrow, cols = find_header(rows, aliases, order)
    if hrow is None:
        raise hk.UserError(f"{label}没认出表头：表头放在前几行，别合并单元格")
    for role in required:
        if role not in cols:
            aliases_help = " / ".join(aliases[role][:3])
            raise hk.UserError(f"{label}没认出「{role_labels[role]}」列：表头写成 {aliases_help}")
    return f, sheet, rows, hrow, cols


def cmd_match(a):
    tol = (parse_tol(a.qty_tol, DEFAULT_QTY_TOL, "--qty-tol"),
           parse_tol(a.price_tol, DEFAULT_PRICE_TOL, "--price-tol"),
           parse_tol(a.amt_tol, DEFAULT_AMT_TOL, "--amt-tol"))
    pof, posheet, porows, poh, pcols = load_file(
        a, a.po, ALIASES_PO, ORDER_PO, NAME_PO, ["order", "material", "qty", "price"], "采购订单")
    grf, grsheet, grrows, grh, grcols = load_file(
        a, a.grn, ALIASES_GRN, ORDER_GRN, NAME_GRN, ["order", "material", "qty"], "入库单")
    invf, invsheet, invrows, invh, invcols = load_file(
        a, a.invoice, ALIASES_INV, ORDER_INV, NAME_INV,
        ["invoice", "order", "material", "qty", "price", "amount"], "发票")

    po_rows = parse_po(porows, poh, pcols)
    grn_rows = parse_grn(grrows, grh, grcols)
    inv_rows = parse_inv(invrows, invh, invcols)
    if not po_rows and not inv_rows:
        raise hk.UserError("订单和发票都是空的：检查表头下面是不是没数据")
    po, grn, invs = aggregate(po_rows, grn_rows, inv_rows)
    details, issues = build_match(po, grn, invs, tol)
    no_inv = uninvoiced(details)
    dups = duplicated(invs, po)
    suppliers = supplier_summary(details, issues)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "三单匹配结果.xlsx")
    doc = hk.new_path(out_dir / "异常说明.md")
    meta = [f"数据来源：采购订单 {pof.name}" + (f"（工作表「{posheet}」）" if posheet else "")
            + f"、入库单 {grf.name}" + (f"（工作表「{grsheet}」）" if grsheet else "")
            + f"、发票 {invf.name}" + (f"（工作表「{invsheet}」）" if invsheet else ""),
            f"容差：数量 {tol_text(tol[0], '个')}、单价 {tol_text(tol[1])}、金额 {tol_text(tol[2])}；"
            "匹配键 = 订单号 + 物料；金额按不含税金额，价税合计 = 金额 + 税额。"]
    match_xlsx(xls, details, issues, no_inv, dups, suppliers, tol, meta)
    explain_md(doc, details, issues, no_inv, dups, suppliers, tol,
               f"{pof.name} / {grf.name} / {invf.name}")

    by_type = {}
    for x in issues:
        by_type[x["type"]] = by_type.get(x["type"], 0) + 1
    complete = sum(1 for d in details if d["status"] == "完全匹配")
    within = sum(1 for d in details if d["status"] == "匹配（容差内）")
    pending = sum(1 for d in details if d["status"] == "未执行")
    bad = len(details) - complete - within - pending
    key_amount = {}
    for x in issues:
        key_amount[x["key"]] = key_amount.get(x["key"], 0) + abs(x["diff"] or 0)

    print(f"读表：采购订单 {len(po_rows)} 行（{posheet}）、入库单 {len(grn_rows)} 行（{grsheet}）、"
          f"发票 {len(inv_rows)} 行（{invsheet}）")
    print(f"匹配键：订单号 + 物料　共 {len(details)} 行　"
          f"容差：数量 {tol_text(tol[0], '个')}、单价 {tol_text(tol[1])}、金额 {tol_text(tol[2])}")
    print(f"结果：完全匹配 {complete}、容差内 {within}、有问题 {bad}"
          + (f"、未执行 {pending}" if pending else ""))
    if by_type:
        print("问题：" + "、".join(f"{t} {by_type[t]}" for t in ISSUE_ORDER if t in by_type))

    print("\n有问题的订单行（按差异金额）")
    rows = []
    for d in sorted([x for x in details if x["status"] not in ("完全匹配", "匹配（容差内）", "未执行")],
                    key=lambda x: -key_amount.get((x["order"], x["material"]), 0))[:12]:
        rows.append([d["order"], d["material"], d["supplier"] or "（无单）", d["invoice"] or "—",
                     f"{d['po_qty']:g}" if d["po_qty"] is not None else "—",
                     f"{d['inv_qty']:g}" if d["inv_qty"] is not None else "—",
                     d["status"]])
    if rows:
        print_table(["订单号", "物料", "供应商", "发票号", "订单数", "发票数", "状态"], rows)
    else:
        print("  没有，三单都对得上。")

    if no_inv:
        print(f"\n已入库未开票：{len(no_inv)} 行，未开票金额 {money(sum(x['short_amount'] for x in no_inv))} 元"
              f"（明细见 Excel「未开票」页）")
    if dups:
        print(f"重复发票/超额开票：{len(dups)} 组（明细见 Excel「重复发票」页）")

    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：匹配明细、差异清单、未开票、重复发票、按供应商汇总")
    print(f"  {doc}")
    print("    七个部分：结论、必须处理、按类型明细、已入库未开票、重复发票、按供应商、口径")
    return 0


def cmd_check(a):
    tol = (parse_tol(a.qty_tol, DEFAULT_QTY_TOL, "--qty-tol"),
           parse_tol(a.price_tol, DEFAULT_PRICE_TOL, "--price-tol"),
           parse_tol(a.amt_tol, DEFAULT_AMT_TOL, "--amt-tol"))
    pof, posheet, porows, poh, pcols = load_file(
        a, a.po, ALIASES_PO, ORDER_PO, NAME_PO, ["order", "material", "qty"], "采购订单")
    grf, grsheet, grrows, grh, grcols = load_file(
        a, a.grn, ALIASES_GRN, ORDER_GRN, NAME_GRN, ["order", "material", "qty"], "入库单")
    invf, invsheet, invrows, invh, invcols = load_file(
        a, a.invoice, ALIASES_INV, ORDER_INV, NAME_INV,
        ["invoice", "order", "material", "qty", "price", "amount"], "发票")
    po_rows = parse_po(porows, poh, pcols)
    grn_rows = parse_grn(grrows, grh, grcols)
    inv_rows = parse_inv(invrows, invh, invcols)
    po_index = {(r["order"], r["material"]) for r in po_rows}
    prob = validate(po_rows, grn_rows, inv_rows, tol, po_index)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]

    print(f"三单数据检查：采购订单 {len(po_rows)} 行（{posheet}）、入库单 {len(grn_rows)} 行（{grsheet}）、"
          f"发票 {len(inv_rows)} 行（{invsheet}）")
    print(f"容差：数量 {tol_text(tol[0], '个')}、单价 {tol_text(tol[1])}、金额 {tol_text(tol[2])}")
    print("认出 订单：" + "、".join(NAME_PO[r] for r in ORDER_PO if r in pcols)
          + "；入库：" + "、".join(NAME_GRN[r] for r in ORDER_GRN if r in grcols)
          + "；发票：" + "、".join(NAME_INV[r] for r in ORDER_INV if r in invcols))
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, src, row, who, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {src} 第 {row} 行（{who}）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话匹配结果和付款金额都不可信")
    print()
    dump(warn, "⚠", "留意：可能影响对账，但先确认业务情况")
    print(f"\n合计：✘ {len(bad)} 条，⚠ {len(warn)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 match；金额和数量对不上，匹配出来的差异说明不了问题。")
    else:
        print("✘ 没有；可以跑 match 出匹配结果和异常说明。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    fill = PatternFill("solid", fgColor=HEAD_FILL)

    def save(name, title, head, rows, widths, date_cols=(), num_cols=()):
        wb = Workbook()
        ws = wb.active
        ws.title = title
        ws["A1"] = f"示例{title}（单号、物料、金额都是编的，只用来试 check / match）"
        ws["A1"].font = Font(bold=True, size=12)
        for j, h in enumerate(head, 1):
            c = ws.cell(2, j, h)
            c.font = Font(bold=True)
            c.fill = fill
            c.alignment = Alignment(horizontal="center")
        for i, row in enumerate(rows, 3):
            for j, v in enumerate(row, 1):
                c = ws.cell(i, j, v)
                if j in date_cols:
                    c.number_format = "yyyy-mm-dd"
                elif j in num_cols:
                    c.number_format = "#,##0.00"
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "C3"
        p = hk.new_path(out_dir / name)
        wb.save(str(p))
        return p

    po_rows = [
        ["PO-2601", "华兴五金", "M-1001", 100, 50.00, 5000.00],
        ["PO-2601", "华兴五金", "M-1002", 200, 12.50, 2500.00],
        ["PO-2602", "明远电子", "E-2001", 50, 120.00, 6000.00],
        ["PO-2603", "恒达包装", "P-3001", 1000, 2.40, 2400.00],
        ["PO-2604", "华兴五金", "M-1003", 80, 30.00, 2400.00],
        ["PO-2605", "蓝天纸业", "W-5001", 300, 3.00, 900.00],
        ["PO-2606", "星河塑胶", "S-6001", 500, 4.00, 2000.00],
        ["PO-2607", "星河塑胶", "S-6002", 100, 8.00, 800.00],
        ["PO-2608", "星河塑胶", "S-6003", 50, 6.00, 300.00],
    ]
    grn_rows = [
        ["PO-2601", "M-1001", 100, date(2026, 11, 20)],
        ["PO-2601", "M-1002", 200, date(2026, 11, 21)],
        ["PO-2602", "E-2001", 50, date(2026, 11, 25)],
        ["PO-2603", "P-3001", 1000, date(2026, 12, 1)],
        ["PO-2604", "M-1003", 80, date(2026, 12, 2)],
        ["PO-2605", "W-5001", 300, date(2026, 12, 3)],
    ]
    inv_rows = [
        ["INV-2601", "PO-2601", "M-1001", 100, 50.00, 5000.00, 650.00],
        ["INV-2601", "PO-2601", "M-1002", 180, 12.50, 2250.00, 292.50],
        ["INV-2602", "PO-2602", "E-2001", 50, 120.00, 6000.00, 780.00],
        ["INV-2603", "PO-9999", "X-9001", 10, 99.00, 990.00, 128.70],
        ["INV-2604", "PO-2604", "M-1003", 80, 30.15, 2412.00, 313.56],
        ["INV-2605", "PO-2602", "E-2001", 50, 120.00, 6000.00, 780.00],
        ["INV-2601", "PO-2601", "M-1001", 100, 50.00, 5000.00, 650.00],
        ["INV-2606", "PO-2605", "W-5001", 300, 3.00, 900.00, 117.00],
        ["INV-2607", "PO-2606", "S-6001", 500, 0.00, 0.00, 0.00],
        ["INV-2608", "PO-2607", "S-6002", 100, 8.00, 900.00, 117.00],
        ["INV-2609", "PO-2608", "", 50, 6.00, 300.00, 39.00],
    ]
    p1 = save("采购订单.xlsx", "采购订单",
              ["订单号", "供应商", "物料", "数量", "单价", "金额"], po_rows,
              [12, 14, 12, 9, 10, 12], num_cols=(5, 6))
    p2 = save("入库单.xlsx", "入库单",
              ["订单号", "物料", "入库数量", "入库日期"], grn_rows,
              [12, 12, 10, 12], date_cols=(4,))
    p3 = save("发票.xlsx", "发票",
              ["发票号", "订单号", "物料", "数量", "单价", "金额", "税额"], inv_rows,
              [14, 12, 12, 9, 10, 12, 11], num_cols=(5, 6, 7))

    print(f"已存：{p1}\n      {p2}\n      {p3}")
    print(f"\n这份示例有订单 {len(po_rows)} 行、入库 {len(grn_rows)} 行、发票 {len(inv_rows)} 行，"
          "故意留了这些情况：")
    print("  1. 完全匹配：INV-2606 / PO-2605 / W-5001（数量、单价、金额都对）")
    print("  2. 数量不符：INV-2601 / PO-2601 / M-1002，订单 200、发票 180")
    print("  3. 无单：INV-2603 / PO-9999 / X-9001，订单号不存在")
    print("  4. 重复发票：INV-2601 / M-1001 同一行录了两次；INV-2605 和 INV-2602 覆盖同一张订单，合计超量")
    print("  5. 已入库未开票：PO-2603 / P-3001 入库 1000，一张发票都没有")
    print("  6. 单价差 0.5%：INV-2604 / M-1003，订单单价 30.00、发票 30.15"
          "（默认按 0.01 元判超标；--price-tol 1% 就不报了）")
    print("  7. 数据问题：INV-2607 单价 0、INV-2608 金额 900 与 100×8=800 对不上、INV-2609 物料空着")
    print("\n接着跑：check 采购订单.xlsx 入库单.xlsx 发票.xlsx"
          "\n　　　　match 采购订单.xlsx 入库单.xlsx 发票.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读三张表、能写匹配结果"
        except Exception:  # noqa: BLE001
            can, ok = "能 import，但写不了文件", False
        print(f"openpyxl {openpyxl.__version__}：{can}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import importlib
        m = importlib.import_module("hk_route")
        mod = Path(getattr(m, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(m, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    print("Markdown 和 Excel 都是本机生成，不需要额外的包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="im.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    for name, help_text in (
            ("match", "三单匹配：出匹配结果 Excel 和异常说明 Markdown"),
            ("check", "查三张表：订单号/物料空、数量负数、单价 0、金额与数量×单价对不上")):
        c = s.add_parser(name, help=help_text)
        c.add_argument("po", help="采购订单（Excel 或 CSV）")
        c.add_argument("grn", help="入库单（Excel 或 CSV）")
        c.add_argument("invoice", help="发票（Excel 或 CSV）")
        c.add_argument("--sheet", help="Excel 里第几张表（三张表同名时用）")
        c.add_argument("--qty-tol", default=DEFAULT_QTY_TOL, help="数量容差，默认 0；可写 0.5 或 1%%")
        c.add_argument("--price-tol", default=DEFAULT_PRICE_TOL, help="单价容差，默认 0.01 元；可写 1%%")
        c.add_argument("--amt-tol", default=DEFAULT_AMT_TOL, help="金额容差，默认 0.01 元；可写 1%%")
        if name == "match":
            c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例：采购订单、入库单、发票三个表，故意留 7 处情况")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    return hk.run(p, {"match": cmd_match, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
