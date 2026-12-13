"""退换货分析：读订单明细和退换货记录，算退货率（按单/按件/按金额）、换货率、退款金额和损失
（退款 + 退货运费 + 折价 + 报废），按 SKU、原因、渠道、责任方做分布和帕累托，标高退货 SKU、
高频售后买家和重复退单，出分析 Excel 和改善清单。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("退换货分析只按两张表上的单数、件数、金额和原因算：原因和责任方是登记人填的，"
            "要改口径先改表再跑；退款以财务实退为准，运费按每单固定值估，真实运费按物流账单核。")

FEE = 8.0          # 每单退换货运费（元），可用 --fee 改
MARKDOWN = 0.0     # 折价损失率（占退款金额），可用 --markdown 改，默认 0
HIGH_RATE = 0.10   # 高退货 SKU：退货率高于 10%
HIGH_MIN = 5       # 高退货 SKU：退货件数至少 5 件
BUYER_MIN = 3      # 高频售后买家：售后单数至少 3 单

BY_KEYS = {"件": "pieces", "件数": "pieces", "单": "orders", "单数": "orders",
           "金额": "refund", "钱": "refund"}

ALIASES = {
    "no": ("订单号", "订单编号", "销售单号", "订单编码", "单号", "订单"),
    "sku": ("sku", "商品编码", "货号", "商品名称", "商品", "产品", "品名", "型号", "物料编码"),
    "qty": ("数量", "销售件数", "件数", "购买数量", "售出数量", "订单数量"),
    "price": ("单价", "售价", "成交单价"),
    "amount": ("金额", "销售额", "实付金额", "订单金额", "成交金额", "含税金额", "总额"),
    "date": ("日期", "订单日期", "下单日期", "成交日期", "下单日", "付款时间"),
    "channel": ("渠道", "店铺", "平台", "销售渠道", "门店", "渠道名称", "来源"),
    "cust": ("客户", "买家", "客户名称", "买家昵称", "会员", "会员名", "收货人", "用户名"),
    "note": ("备注", "说明"),
}
ORDER_ROLES = ["no", "sku", "qty", "price", "amount", "date", "channel", "cust", "note"]
ORDER_NAME = {"no": "订单号", "sku": "SKU/商品", "qty": "数量", "price": "单价", "amount": "金额",
              "date": "日期", "channel": "渠道", "cust": "客户/买家", "note": "备注"}

RET_ALIASES = {
    "rno": ("退单号", "退货单号", "售后单号", "退换单号", "售后编号", "工单号", "编号"),
    "no": ("订单号", "原订单号", "关联订单号", "原单号", "订单编号", "关联单号"),
    "sku": ("sku", "商品编码", "货号", "商品名称", "商品", "产品", "品名", "型号"),
    "qty": ("数量", "退货件数", "退货数量", "退换数量", "件数"),
    "refund": ("退款金额", "实退金额", "退货金额", "退款", "退金额"),
    "reason": ("原因", "退货原因", "售后原因", "退换原因", "问题描述", "原因分类"),
    "duty": ("责任方", "责任部门", "责任归属", "责任", "归属", "责任人"),
    "kind": ("处理方式", "售后类型", "处理结果", "类型", "方式", "处理"),
    "date": ("日期", "申请日期", "退货日期", "售后日期", "处理日期", "发生日期"),
    "channel": ("渠道", "店铺", "平台", "销售渠道", "来源"),
    "cust": ("客户", "买家", "客户名称", "买家昵称", "会员", "会员名", "收货人"),
    "scrap": ("报废金额", "报废成本", "报废", "损耗金额"),
    "note": ("备注", "说明"),
}
RET_ROLES = ["rno", "no", "sku", "qty", "refund", "reason", "duty", "kind", "date",
             "channel", "cust", "scrap", "note"]
RET_NAME = {"rno": "退单号", "no": "订单号", "sku": "SKU/商品", "qty": "数量", "refund": "退款金额",
            "reason": "原因", "duty": "责任方", "kind": "处理方式", "date": "日期",
            "channel": "渠道", "cust": "客户/买家", "scrap": "报废金额", "note": "备注"}

KIND_RETURN = "退货"
KIND_EXCHANGE = "换货"
KIND_OTHER = "其他"

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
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


def score_order(cols):
    return len(cols) + (4 if "no" in cols else 0) + (3 if "sku" in cols else 0) \
        + (2 if "amount" in cols else 0) + (2 if "qty" in cols else 0)


def score_ret(cols):
    return len(cols) + (4 if "no" in cols else 0) + (3 if "reason" in cols else 0) \
        + (2 if "kind" in cols else 0) + (2 if "qty" in cols else 0)


def find_header(rows, kind="order", limit=15):
    aliases, order = (ALIASES, ORDER_ROLES) if kind == "order" else (RET_ALIASES, RET_ROLES)
    best = (-1, None, {})
    for i, r in enumerate(rows[:limit]):
        cols = detect_columns(r, aliases, order)
        sc = score_order(cols) if kind == "order" else score_ret(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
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


# ---------- 日期和数字 ----------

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
    for unit in ("元", "件", "个", "台", "套", "单"):
        s = s.replace(unit, "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def fmt_d(d):
    return "" if d is None else d.isoformat()


def money(x):
    return "—" if x is None else f"{x:,.0f}"


def pct(x, n=1):
    return "—" if x is None else f"{x * 100:.{n}f}%"


# ---------- 解析 ----------

def parse_orders(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") or "").strip()
        if no in ("合计", "小计", "总计") or no.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "bad": []}
        for role in ("no", "sku", "channel", "cust", "note"):
            rec[role] = str(g(role) or "").strip()
        rec["qty"] = to_num(g("qty"))
        rec["price"] = to_num(g("price"))
        amt = to_num(g("amount"))
        if amt is None and rec["qty"] is not None and rec["price"] is not None:
            amt = rec["qty"] * rec["price"]
        rec["amount"] = amt
        v = g("date")
        rec["date"] = parse_date(v)
        raw = str(v if v is not None else "").strip()
        if raw and rec["date"] is None:
            rec["bad"].append(("date", raw))
        out.append(rec)
    return out


def ret_kind(raw):
    t = norm(raw)
    if not t:
        return KIND_RETURN          # 没写处理方式的按退货算，check 里会提醒
    if "换" in t or "补发" in t or "重发" in t or "调换" in t:
        return KIND_EXCHANGE
    if "退" in t or "退款" in t:
        return KIND_RETURN
    if "修" in t or "维修" in t or "返修" in t:
        return KIND_OTHER
    return KIND_OTHER


def parse_returns(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rno = str(g("rno") or "").strip()
        if rno in ("合计", "小计", "总计") or rno.startswith("合计"):
            continue
        rec = {"row": i + 1, "bad": []}
        for role in ("rno", "no", "sku", "reason", "duty", "channel", "cust", "note"):
            rec[role] = str(g(role) or "").strip()
        rec["kind_raw"] = str(g("kind") or "").strip()
        rec["kind"] = ret_kind(rec["kind_raw"])
        rec["qty"] = to_num(g("qty"))
        rec["refund"] = to_num(g("refund")) or 0.0
        rec["scrap"] = to_num(g("scrap")) or 0.0
        v = g("date")
        rec["date"] = parse_date(v)
        if str(v if v is not None else "").strip() and rec["date"] is None:
            rec["bad"].append(("date", str(v).strip()))
        out.append(rec)
    return out


# ---------- 计算 ----------

def dedupe_orders(orders):
    by_no, no_no, dup = {}, [], []
    for o in orders:
        if not o["no"]:
            no_no.append(o)          # 没写订单号的行各算各的，不合并
            continue
        if o["no"] in by_no:
            dup.append(o)
            continue
        by_no[o["no"]] = o
    return no_no + list(by_no.values()), dup


def dedupe_returns(rets):
    seen, keep, dup = {}, [], []
    for r in rets:
        key = r["rno"] or "|".join([r["no"], r["sku"], fmt_d(r["date"]),
                                     "" if r["qty"] is None else f"{r['qty']:g}",
                                     r["reason"], r["kind_raw"]])
        if key in seen:
            dup.append((r, seen[key]))
            continue
        seen[key] = r
        keep.append(r)
    return keep, dup


def compute(orders, rets, fee=FEE, markdown=MARKDOWN, high_rate=HIGH_RATE,
            high_min=HIGH_MIN, by="件", buyer_min=BUYER_MIN):
    ods, dup_orders = dedupe_orders(orders)
    rs, dup_rets = dedupe_returns(rets)
    order_by_no = {o["no"]: o for o in ods}

    for r in rs:
        o = order_by_no.get(r["no"]) if r["no"] else None
        r["matched"] = o is not None
        if not r["sku"] and o:
            r["sku"] = o["sku"]
        if not r["channel"] and o:
            r["channel"] = o["channel"]
        if not r["cust"] and o:
            r["cust"] = o["cust"]
        r["pieces"] = r["qty"] or 0.0
        r["fr"] = fee
        r["loss"] = r["refund"] + fee + r["refund"] * markdown + r["scrap"]
        r["over"] = bool(o and o["qty"] is not None and r["qty"] is not None
                         and r["qty"] > o["qty"])

    after = [r for r in rs if r["kind"] in (KIND_RETURN, KIND_EXCHANGE)]
    only_ret = [r for r in rs if r["kind"] == KIND_RETURN]
    exch = [r for r in rs if r["kind"] == KIND_EXCHANGE]
    other = [r for r in rs if r["kind"] == KIND_OTHER]

    n_orders = len(ods)
    sales_qty = sum(o["qty"] or 0 for o in ods)
    sales_amt = sum(o["amount"] or 0 for o in ods)
    refund = sum(r["refund"] for r in after)
    scrap = sum(r["scrap"] for r in after)
    freight = len(after) * fee
    markdown_loss = refund * markdown
    loss = refund + freight + markdown_loss + scrap
    pieces = sum(r["pieces"] for r in after)

    m = {
        "orders": n_orders, "sales_qty": sales_qty, "sales_amt": sales_amt,
        "after": len(after), "ret": len(only_ret), "exch": len(exch), "other": len(other),
        "ret_pieces": sum(r["pieces"] for r in only_ret),
        "exch_pieces": sum(r["pieces"] for r in exch),
        "after_pieces": pieces,
        "refund": refund, "scrap": scrap, "freight": freight,
        "markdown_loss": markdown_loss, "loss": loss,
        "rate_orders": (len(after) / n_orders) if n_orders else None,
        "rate_exch": (len(exch) / n_orders) if n_orders else None,
        "rate_ret": (len(only_ret) / n_orders) if n_orders else None,
        "rate_pieces": (pieces / sales_qty) if sales_qty else None,
        "rate_amt": (refund / sales_amt) if sales_amt else None,
        "avg_refund": (refund / len(after)) if after else None,
    }

    # 原因帕累托
    key = BY_KEYS.get(by, "pieces")
    rmap = {}
    for r in after:
        k = r["reason"] or "（未填原因）"
        g = rmap.setdefault(k, {"reason": k, "orders": 0, "pieces": 0.0, "refund": 0.0})
        g["orders"] += 1
        g["pieces"] += r["pieces"]
        g["refund"] += r["refund"]
    reasons = sorted(rmap.values(), key=lambda x: (-x[key], -x["pieces"]))
    total_key = sum(x[key] for x in reasons) or 0
    cum = 0.0
    for x in reasons:
        x["share"] = (x[key] / total_key) if total_key else None
        cum += x["share"] or 0
        x["cum"] = cum
    m["reason_total"] = total_key
    m["reason_by"] = key

    # 按 SKU
    smap = {}
    for o in ods:
        g = smap.setdefault(o["sku"] or "（未填SKU）",
                            {"sku": o["sku"] or "（未填SKU）", "orders": 0, "sold": 0.0,
                             "amt": 0.0, "ret_orders": 0, "ret_pieces": 0.0,
                             "refund": 0.0, "loss": 0.0})
        g["orders"] += 1
        g["sold"] += o["qty"] or 0
        g["amt"] += o["amount"] or 0
    for r in after:
        k = r["sku"] or "（未填SKU）"
        g = smap.setdefault(k, {"sku": k, "orders": 0, "sold": 0.0, "amt": 0.0,
                                "ret_orders": 0, "ret_pieces": 0.0, "refund": 0.0, "loss": 0.0})
        g["ret_orders"] += 1
        g["ret_pieces"] += r["pieces"]
        g["refund"] += r["refund"]
        g["loss"] += r["loss"]
    sku_rows = list(smap.values())
    for g in sku_rows:
        g["rate"] = (g["ret_pieces"] / g["sold"]) if g["sold"] else None
        g["high"] = bool(g["rate"] is not None and g["rate"] > high_rate
                         and g["ret_pieces"] >= high_min)
    sku_rows.sort(key=lambda x: (-(x["rate"] if x["rate"] is not None else -1),
                                 -x["ret_pieces"], -x["amt"]))

    # 按渠道
    def group(rows, keyfn, sold_rows=None, pieces_key=None):
        gm, order_count = {}, {}
        for o in (sold_rows or []):
            k = keyfn(o) or "（未填）"
            order_count[k] = order_count.get(k, 0) + 1
        out = {}
        for r in rows:
            k = keyfn(r) or "（未填）"
            g = out.setdefault(k, {"name": k, "orders": 0, "pieces": 0.0, "refund": 0.0,
                                   "loss": 0.0, "all_orders": 0})
            g["orders"] += 1
            g["pieces"] += r["pieces"]
            g["refund"] += r["refund"]
            g["loss"] += r["loss"]
        for k, n in order_count.items():
            g = out.setdefault(k, {"name": k, "orders": 0, "pieces": 0.0, "refund": 0.0,
                                   "loss": 0.0, "all_orders": 0})
            g["all_orders"] = n
        return list(out.values())

    channel_rows = group(after, lambda x: x["channel"], sold_rows=ods)
    for g in channel_rows:
        g["rate"] = (g["orders"] / g["all_orders"]) if g["all_orders"] else None
        g["refund_rate"] = None
    ch_amt = {}
    for o in ods:
        ch_amt[o["channel"] or "（未填）"] = ch_amt.get(o["channel"] or "（未填）", 0) + (o["amount"] or 0)
    for g in channel_rows:
        a = ch_amt.get(g["name"], 0)
        g["refund_rate"] = (g["refund"] / a) if a else None
        g["amt"] = a
    channel_rows.sort(key=lambda x: (-(x["rate"] if x["rate"] is not None else -1), -x["refund"]))

    duty_rows = group(after, lambda x: x["duty"])
    duty_rows.sort(key=lambda x: (-x["refund"], -x["orders"]))
    duty_total = sum(g["refund"] for g in duty_rows)
    for g in duty_rows:
        g["share"] = (g["refund"] / duty_total) if duty_total else None
        g["rate"] = None
        g["all_orders"] = 0

    # 高频售后买家
    buyers = {}
    for r in after:
        k = r["cust"] or "（未填买家）"
        g = buyers.setdefault(k, {"name": k, "orders": 0, "pieces": 0.0, "refund": 0.0})
        g["orders"] += 1
        g["pieces"] += r["pieces"]
        g["refund"] += r["refund"]
    buyer_rows = sorted(buyers.values(), key=lambda x: (-x["orders"], -x["refund"]))
    for g in buyer_rows:
        g["flag"] = g["orders"] >= buyer_min and g["name"] != "（未填买家）"

    # 异常
    prob = []

    def add(lv, ref, row, what, fix):
        prob.append((lv, ref or "（未填单号）", row, what, fix))

    for o in dup_orders:
        add("✘", o["no"], o["row"], "订单号重复", "一个订单一行：合并成一行再跑，否则订单数和按单率会算重")
    for r, first in dup_rets:
        add("✘", r["rno"] or r["no"], r["row"],
            f"退单号「{r['rno'] or '空'}」和前面第 {first['row']} 行重复",
            "重复登记的退单只算第一行，这一行没进统计；确认后删掉多余的行，或换成真正的退单号")
    for o in ods:
        for role, raw in o["bad"]:
            add("⚠", o["no"], o["row"], f"「日期」认不出：{raw}",
                "改成 2026-12-05 这样（或 Excel 日期格式、20261205）；没有的留空")
        if not o["no"]:
            add("✘", "", o["row"], "缺订单号", "每行都要有订单号：退货记录靠它找回 SKU、渠道和买家")
        if not o["sku"]:
            add("⚠", o["no"], o["row"], "缺 SKU/商品", "补上商品名称或编码：按 SKU 看退货率要靠它")
        if o["qty"] is None:
            add("⚠", o["no"], o["row"], "数量没填或不是数字", "补上件数（只写数字）：按件退货率要用")
        elif o["qty"] <= 0:
            add("⚠", o["no"], o["row"], f"数量是 {o['qty']:g}，不是正数", "核对订单件数：0 或负数会把按件率算歪")
        if o["amount"] is None:
            add("⚠", o["no"], o["row"], "金额没填", "补上订单金额：按金额退款率要用；有单价和数量也能自动算")
        elif o["amount"] < 0:
            add("⚠", o["no"], o["row"], "金额是负数", "退款单别混进订单表：订单金额要写正数")
    for r in rs:
        for role, raw in r["bad"]:
            add("⚠", r["rno"] or r["no"], r["row"], f"日期认不出：{raw}",
                "改成 2026-12-05 这样；只写「12月5日」认不出，要带年份")
        if not r["no"]:
            add("⚠", r["rno"], r["row"], "缺订单号", "补上原订单号：SKU、渠道、买家都靠它从订单表带过来")
        elif not r["matched"]:
            add("⚠", r["rno"] or r["no"], r["row"], f"订单号「{r['no']}」在订单表里找不到",
                "确认是不是写错单号；找不到的仍按记录统计，但按件率和按金额率会偏高")
        if r["qty"] is None:
            add("⚠", r["rno"] or r["no"], r["row"], "退货数量没填或不是数字",
                "补上退货件数：没填的只算单数，不算件数（按件率会偏低）")
        elif r["qty"] <= 0:
            add("⚠", r["rno"] or r["no"], r["row"], f"退货数量是 {r['qty']:g}，不是正数",
                "核对件数：0 或负数不该出现在退换货记录里")
        if not r["kind_raw"]:
            add("⚠", r["rno"] or r["no"], r["row"], "处理方式没填，按「退货」算",
                "补上 退货 / 换货 / 维修：换货率只认写清楚的换货单")
        if r["kind"] == KIND_OTHER:
            add("·", r["rno"] or r["no"], r["row"], f"处理方式是「{r['kind_raw']}」，不算退换货",
                "维修、返修单独记：它不进退货率和退款，只列在处理方式分布里")
        if not r["reason"]:
            add("·", r["rno"] or r["no"], r["row"], "原因没填",
                "补上原因（尺码 / 质量 / 不喜欢 / 物流破损 / 其他）：原因帕累托要有它才有用")
        if not r["duty"]:
            add("·", r["rno"] or r["no"], r["row"], "责任方没填",
                "补上责任方（供应商 / 物流 / 客服 / 买家自身）：按责任方分摊损失要用")
        if r["over"]:
            add("⚠", r["rno"] or r["no"], r["row"],
                f"退货 {r['qty']:g} 件，多于订单 {order_by_no[r['no']]['qty']:g} 件",
                "核对是不是写错数量，或者把同一订单的多次退货合并登记了")
        if r["refund"] and r["matched"] and order_by_no[r["no"]]["amount"] is not None \
                and r["refund"] > order_by_no[r["no"]]["amount"]:
            add("⚠", r["rno"] or r["no"], r["row"],
                f"退款 {r['refund']:,.0f} 元，超过订单金额 {order_by_no[r['no']]['amount']:,.0f} 元",
                "核对退款金额：超过订单金额多半是含了运费或重复退款")
    for g in sku_rows:
        if g["high"]:
            add("⚠", g["sku"], 0, f"高退货 SKU：退货率 {pct(g['rate'])}，退货 {g['ret_pieces']:g} 件",
                "查尺码表、详情页、实物图和来料质量；改完再跑一次看有没有降下来")
    for g in buyer_rows:
        if g["flag"]:
            add("·", g["name"], 0, f"高频售后买家：{g['orders']} 单、{g['pieces']:g} 件",
                "核一下是不是试用退货或调包：退货件数和原因对不上就人工介入")

    lv_order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (lv_order[p[0]], p[2] or 0))
    return {
        "orders": ods, "returns": rs, "after": after, "metrics": m,
        "reasons": reasons, "skus": sku_rows, "channels": channel_rows,
        "duties": duty_rows, "buyers": buyer_rows, "problems": prob,
        "dup_orders": dup_orders, "dup_rets": dup_rets,
        "params": {"fee": fee, "markdown": markdown, "high_rate": high_rate,
                   "high_min": high_min, "by": by, "buyer_min": buyer_min},
    }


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+%?", str(v)) is not None))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def write_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")

    m = res["metrics"]
    wb = Workbook()

    def head_row(sh, head, row=1):
        for j, h in enumerate(head, 1):
            c = sh.cell(row, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)

    def widths(sh, ws):
        for j, w in enumerate(ws, 1):
            sh.column_dimensions[get_column_letter(j)].width = w

    # 汇总
    ws = wb.active
    ws.title = "汇总"
    ws["A1"] = "退换货分析（按订单明细和退换货记录算）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"订单 {m['orders']} 单，销售额 {money(m['sales_amt'])} 元，销售 {m['sales_qty']:,.0f} 件",
        f"退换货 {m['after']} 单（退货 {m['ret']}、换货 {m['exch']}），共 {m['after_pieces']:g} 件，"
        f"其中退货 {m['ret_pieces']:g} 件、换货 {m['exch_pieces']:g} 件",
        f"退货率（按单，含换货）{pct(m['rate_orders'])}；换货率（按单）{pct(m['rate_exch'])}；"
        f"纯退货率（按单）{pct(m['rate_ret'])}",
        f"按件退货率 {pct(m['rate_pieces'])}；按金额退款率 {pct(m['rate_amt'])}；"
        f"退款合计 {money(m['refund'])} 元，平均每单退 {money(m['avg_refund'])} 元",
        f"损失合计 {money(m['loss'])} 元 = 退款 {money(m['refund'])} + 退货运费 {money(m['freight'])}"
        f"（{m['after']} 单 × {res['params']['fee']:g} 元）+ 折价 {money(m['markdown_loss'])}"
        f"（退款 × {res['params']['markdown'] * 100:g}%）+ 报废 {money(m['scrap'])}",
    ]
    lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)

    r0 = 2 + len(lines) + 1
    ws.cell(r0, 1, "处理方式分布").font = Font(bold=True, size=12)
    head_row(ws, ["处理方式", "单数", "件数", "退款金额"], r0 + 1)
    kinds = {}
    for r in res["returns"]:
        g = kinds.setdefault(r["kind"], {"n": 0, "p": 0.0, "refund": 0.0})
        g["n"] += 1
        g["p"] += r["pieces"]
        g["refund"] += r["refund"]
    row = r0 + 2
    for k in (KIND_RETURN, KIND_EXCHANGE, KIND_OTHER):
        if k not in kinds:
            continue
        g = kinds[k]
        for j, v in enumerate([k, g["n"], g["p"], g["refund"]], 1):
            c = ws.cell(row, j, v)
            if j == 4:
                c.number_format = "#,##0"
        row += 1
    if not kinds:
        ws.cell(row, 1, "—")
        row += 1

    row += 1
    ws.cell(row, 1, "损失构成").font = Font(bold=True, size=12)
    row += 1
    head_row(ws, ["项目", "金额", "怎么算的"], row)
    row += 1
    loss_items = [
        ("退款", m["refund"], "退换货记录里的退款金额合计"),
        ("退货运费", m["freight"], f"{m['after']} 单 × {res['params']['fee']:g} 元/单（可用 --fee 改）"),
        ("折价损失", m["markdown_loss"],
         f"退款 × {res['params']['markdown'] * 100:g}%（可用 --markdown 改，默认 0）"),
        ("报废", m["scrap"], "退货记录里的报废金额合计（没有就是 0）"),
        ("合计", m["loss"], "四类相加"),
    ]
    for name, val, how in loss_items:
        ws.cell(row, 1, name)
        c = ws.cell(row, 2, val)
        c.number_format = "#,##0"
        ws.cell(row, 3, how)
        if name == "合计":
            for j in (1, 2, 3):
                ws.cell(row, j).font = Font(bold=True)
        row += 1
    widths(ws, [26, 14, 64])
    ws.column_dimensions["A"].width = 26

    # 按原因（帕累托）
    sh = wb.create_sheet("按原因")
    head = ["序号", "原因", "单数", "件数", "退款金额", "占比", "累计占比", "备注"]
    head_row(sh, head)
    widths(sh, [6, 20, 9, 9, 13, 9, 11, 30])
    sh.freeze_panes = "B2"
    by = m["reason_by"]
    for i, g in enumerate(res["reasons"], 2):
        vals = [i - 1, g["reason"], g["orders"], g["pieces"], g["refund"],
                g["share"], g["cum"],
                {"pieces": "按件数排（默认）", "orders": "按单数排", "refund": "按退款金额排"}[by]
                if i == 2 else ""]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j in (6, 7):
                c.number_format = "0.0%"
            elif j in (3, 4):
                c.number_format = "#,##0"
            elif j == 5:
                c.number_format = "#,##0"
    if not res["reasons"]:
        sh.cell(2, 2, "没有退换货记录")

    # 按 SKU
    sh = wb.create_sheet("按SKU")
    head = ["SKU/商品", "售出单数", "销售件数", "销售额", "退货单数", "退货件数",
            "退货率(按件)", "退款金额", "损失", "高退货", "建议"]
    head_row(sh, head)
    widths(sh, [24, 9, 10, 12, 9, 9, 11, 12, 12, 8, 34])
    sh.freeze_panes = "B2"
    for i, g in enumerate(res["skus"], 2):
        advice = ""
        if g["high"]:
            advice = ("退货率和件数都超标：先查尺码表和详情页，再查来料和包装；"
                      "改完两周后重跑对比")
        vals = [g["sku"], g["orders"], g["sold"], g["amt"], g["ret_orders"], g["ret_pieces"],
                g["rate"], g["refund"], g["loss"], "是" if g["high"] else "", advice]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j == 7:
                c.number_format = "0.0%"
            elif j in (2, 3, 5, 6):
                c.number_format = "#,##0"
            elif j in (4, 8, 9):
                c.number_format = "#,##0"
        if g["high"]:
            for j in (6, 7, 10):
                sh.cell(i, j).fill = red
    if not res["skus"]:
        sh.cell(2, 1, "没有订单")

    # 按渠道
    sh = wb.create_sheet("按渠道")
    head = ["渠道", "订单数", "销售额", "退换货单", "退货率(按单)", "退款金额",
            "退款率(按金额)", "损失"]
    head_row(sh, head)
    widths(sh, [18, 9, 13, 10, 13, 13, 14, 12])
    sh.freeze_panes = "B2"
    for i, g in enumerate(res["channels"], 2):
        for j, v in enumerate([g["name"], g["all_orders"], g["amt"], g["orders"], g["rate"],
                               g["refund"], g["refund_rate"], g["loss"]], 1):
            c = sh.cell(i, j, v)
            if j in (5, 7):
                c.number_format = "0.0%"
            elif j in (2, 4):
                c.number_format = "#,##0"
            elif j in (3, 6, 8):
                c.number_format = "#,##0"

    # 按责任方
    sh = wb.create_sheet("按责任方")
    head = ["责任方", "退换货单", "件数", "退款金额", "损失", "损失占比", "建议"]
    head_row(sh, head)
    widths(sh, [18, 10, 9, 13, 12, 10, 40])
    sh.freeze_panes = "B2"
    for i, g in enumerate(res["duties"], 2):
        name = g["name"]
        if name in ("供应商", "供应商/工厂", "厂家"):
            adv = "按批次抽检，连续两批不合格就换料或换供应商，索赔按合同走"
        elif name in ("物流", "快递", "承运商"):
            adv = "换包装、加缓冲，破损率高的线路换承运商，按月度账单索赔"
        elif name in ("客服", "运营", "店铺"):
            adv = "查详情页和客服话术：货不对板、承诺不一致是主因，改图文和问答"
        elif name in ("买家", "买家自身", "客户"):
            adv = "无理由退货占比高时，检查是不是试用退货，设会员黑名单或提高门槛"
        elif name == "（未填）":
            adv = "先把责任方补齐：没有责任方就分不清是货的问题还是流程的问题"
        else:
            adv = "按原因和件数逐项定责任，改完在退换货记录里回填处理结果"
        vals = [name, g["orders"], g["pieces"], g["refund"], g["loss"], g["share"], adv]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j == 6:
                c.number_format = "0.0%"
            elif j == 3:
                c.number_format = "#,##0"
            elif j in (4, 5):
                c.number_format = "#,##0"
    if not res["duties"]:
        sh.cell(2, 1, "没有退换货记录")

    # 异常清单
    sh = wb.create_sheet("异常清单")
    head = ["级别", "单号/对象", "所在行", "问题", "怎么改"]
    head_row(sh, head)
    widths(sh, [6, 18, 8, 50, 60])
    sh.freeze_panes = "A2"
    for i, (lv, ref, rn, what, fix) in enumerate(res["problems"], 2):
        for j, v in enumerate([lv, ref, rn or "", what, fix], 1):
            c = sh.cell(i, j, v)
            if lv == "✘":
                c.fill = red
            elif lv == "⚠":
                c.fill = yellow
    if not res["problems"]:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没发现问题")

    # 改善清单
    sh = wb.create_sheet("改善清单")
    head = ["优先级", "对象", "类型", "问题", "动作", "怎么验证"]
    head_row(sh, head)
    widths(sh, [7, 22, 12, 40, 46, 30])
    sh.freeze_panes = "B2"
    row = 2
    for g in res["skus"]:
        if not g["high"]:
            continue
        for j, v in enumerate([row - 1, g["sku"], "SKU",
                               f"退货率 {pct(g['rate'])}，退货 {g['ret_pieces']:g} 件，"
                               f"退款 {money(g['refund'])} 元",
                               "查尺码表/详情页/实物图，抽检来料，改包装；一周内出改法",
                               "两周后重跑，退货率是否降到 10% 以下"], 1):
            sh.cell(row, j, v)
        sh.cell(row, 1).alignment = Alignment(horizontal="center")
        row += 1
    for g in res["reasons"][:3]:
        advice = reason_advice(g["reason"])
        for j, v in enumerate([row - 1, g["reason"], "原因",
                               f"{g['pieces']:g} 件，占 {pct(g['share'])}，退款 {money(g['refund'])} 元",
                               advice, "看下一期这个原因的件数和占比是否下降"], 1):
            sh.cell(row, j, v)
        sh.cell(row, 1).alignment = Alignment(horizontal="center")
        row += 1
    for g in res["duties"][:3]:
        if g["name"] == "（未填）":
            continue
        for j, v in enumerate([row - 1, g["name"], "责任方",
                               f"{g['orders']} 单，损失 {money(g['loss'])} 元，占 {pct(g['share'])}",
                               "按原因逐项定责：写进考核，下月对比", "看下一期该责任方的单数和损失"], 1):
            sh.cell(row, j, v)
        sh.cell(row, 1).alignment = Alignment(horizontal="center")
        row += 1
    for g in res["buyers"]:
        if not g["flag"]:
            continue
        for j, v in enumerate([row - 1, g["name"], "买家",
                               f"{g['orders']} 单、{g['pieces']:g} 件，退款 {money(g['refund'])} 元",
                               "回访核实：是试用退货、调包还是商品确实有问题", "看该买家后续退货单数"], 1):
            sh.cell(row, j, v)
        sh.cell(row, 1).alignment = Alignment(horizontal="center")
        row += 1
    if row == 2:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没有要重点改的项")

    wb.save(str(out))


def reason_advice(reason):
    t = reason
    if any(k in t for k in ("尺码", "大小", "尺寸", "偏大", "偏小")):
        return "补尺码对照表和试穿数据，详情页写清版型和误差；客服主动问身高体重推荐尺码"
    if any(k in t for k in ("质量", "做工", "瑕疵", "次品", "质量差", "开线", "色差")):
        return "按批次抽检，连续两批不合格换料或换供应商；出货前加一道全检，索赔按合同走"
    if any(k in t for k in ("不喜欢", "无理由", "拍错", "不想要", "效果不好")):
        return "详情页图文和实物对齐，加买家秀和问答；把「预计到货」写清楚，减少冲动下单"
    if any(k in t for k in ("破损", "运输", "物流", "压坏", "包装")):
        return "加厚包装和缓冲，破损率高的线路换承运商，按月度账单索赔"
    if any(k in t for k in ("发错", "漏发", "少发", "错发")):
        return "仓库复核：拣货扫码、装箱拍照，错发按单追溯到人"
    return "按这个原因逐单看最近的记录，找出共同点（批次、渠道、客服）再定改法"


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "asof", None):
        d = parse_date(a.asof)
        if d is None:
            raise hk.UserError("--asof 要写成 2026-12-05 这样")
        return d
    return date.today()


def pick_sheet(sheets, kind):
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows, kind)
        if hrow is None:
            continue
        sc = score_order(cols) if kind == "order" else score_ret(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def pick_ret_sheet(sheets, skip=None):
    best = None
    for name, rows in sheets:
        if skip is not None and name == skip:
            continue
        hrow, cols = find_header(rows, "ret")
        if hrow is None or ("reason" not in cols and "kind" not in cols and "refund" not in cols):
            continue
        sc = score_ret(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    po = pick_sheet(sheets, "order")
    if po is None:
        raise hk.UserError("没认出订单表：表头至少要有 订单号 和 金额（或 数量），表头放在前几行，别合并单元格")
    _, sheet, rows, hrow, cols = po
    if "no" not in cols:
        raise hk.UserError("没认出「订单号」列：表头写上 订单号 / 订单编号")
    orders = parse_orders(rows, hrow, cols)
    if not orders:
        raise hk.UserError("表头认出来了，但一个订单也没读到：检查是不是从表头下面就开始空着")

    rets, ret_src = [], ""
    if getattr(a, "returns", None):
        rf = hk.need_file(a.returns, ".xlsx", ".xlsm", ".csv", ".xls")
        rsheets = open_book(rf)
        pr = pick_ret_sheet(rsheets)
        if pr is None:
            raise hk.UserError("--returns 这个文件里没认出退换货记录：表头要有 订单号 和 原因（或 退款金额）")
        _, rname, rrows, rhrow, rcols = pr
        rets = parse_returns(rrows, rhrow, rcols)
        ret_src = f"{rf.name} · {rname}"
    else:
        pr = pick_ret_sheet(sheets, skip=sheet)
        if pr is not None:
            _, rname, rrows, rhrow, rcols = pr
            rets = parse_returns(rrows, rhrow, rcols)
            ret_src = f"{f.name} · {rname}"
    if not rets:
        raise hk.UserError("没读到退换货记录：用 --returns 指定文件，或在同一个 Excel 里加一张"
                           "（订单号、退单号、数量、退款金额、原因、处理方式）")

    by = a.by or "件"
    if by not in BY_KEYS:
        raise hk.UserError("--by 只能写 件、单 或 金额（默认按件）")
    res = compute(orders, rets, fee=a.fee, markdown=a.markdown,
                  high_rate=a.high_rate, high_min=a.high_min, by=by,
                  buyer_min=a.buyer_min)
    res["source"] = (f, sheet, ret_src, cols, rcols)
    return res


def cmd_analyze(a):
    res = load(a)
    f, sheet, ret_src, cols, rcols = res["source"]
    m = res["metrics"]
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "退换货分析.xlsx")

    meta = [f"数据来源：{f.name}（工作表「{sheet}」），退换货记录来自 {ret_src}；"
            f"运费按 {res['params']['fee']:g} 元/单、折价率 {res['params']['markdown'] * 100:g}%；"
            f"高退货 SKU 阈值：退货率 > {res['params']['high_rate'] * 100:g}% 且 ≥ {res['params']['high_min']:g} 件。"]
    write_xlsx(xls, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）　退换货记录：{ret_src}")
    print(f"认出订单表 {len(cols)} 列：" + "、".join(ORDER_NAME[r] for r in ORDER_ROLES if r in cols))
    print(f"认出退换货表 {len(rcols)} 列：" + "、".join(RET_NAME[r] for r in RET_ROLES if r in rcols))
    print(f"\n一、总体（订单 {m['orders']} 单，销售额 {money(m['sales_amt'])} 元，销售 {m['sales_qty']:,.0f} 件）")
    print(f"  退换货 {m['after']} 单（退货 {m['ret']}、换货 {m['exch']}），共 {m['after_pieces']:g} 件，"
          f"退款 {money(m['refund'])} 元")
    print(f"  退货率（按单，含换货）{pct(m['rate_orders'])}　换货率 {pct(m['rate_exch'])}　"
          f"纯退货率 {pct(m['rate_ret'])}")
    print(f"  按件退货率 {pct(m['rate_pieces'])}　按金额退款率 {pct(m['rate_amt'])}　"
          f"平均每单退 {money(m['avg_refund'])} 元")
    print(f"  损失 {money(m['loss'])} 元 = 退款 {money(m['refund'])} + 运费 {money(m['freight'])}"
          f" + 折价 {money(m['markdown_loss'])} + 报废 {money(m['scrap'])}")

    print(f"\n二、原因帕累托（按{m['reason_by'] if m['reason_by'] == 'refund' else ('件数' if m['reason_by'] == 'pieces' else '单数')}排，"
          f"前几项累计到 80% 的就是主因）")
    rows = [[i, g["reason"][:14], g["orders"], f"{g['pieces']:g}", money(g["refund"]),
             pct(g["share"]), pct(g["cum"])] for i, g in enumerate(res["reasons"][:8], 1)]
    if rows:
        print_table(["序", "原因", "单数", "件数", "退款", "占比", "累计"], rows)
    else:
        print("  没有退换货记录。")

    print("\n三、高退货 SKU（退货率 > "
          f"{res['params']['high_rate'] * 100:g}% 且 ≥ {res['params']['high_min']:g} 件）")
    highs = [g for g in res["skus"] if g["high"]]
    if highs:
        rows = [[g["sku"][:20], g["orders"], f"{g['sold']:g}", f"{g['ret_pieces']:g}",
                 pct(g["rate"]), money(g["refund"]), money(g["loss"])] for g in highs[:10]]
        print_table(["SKU/商品", "单数", "销售件", "退货件", "退货率", "退款", "损失"], rows)
    else:
        print("  没有 SKU 同时超过两条线。")

    print("\n四、按责任方（损失从大到小）")
    rows = [[g["name"][:14], g["orders"], f"{g['pieces']:g}", money(g["refund"]),
             money(g["loss"]), pct(g["share"])] for g in res["duties"][:8]]
    if rows:
        print_table(["责任方", "单数", "件数", "退款", "损失", "占比"], rows)
    else:
        print("  没有退换货记录。")

    flag_buyers = [g for g in res["buyers"] if g["flag"]]
    if flag_buyers:
        print(f"\n五、高频售后买家（≥ {res['params']['buyer_min']} 单）")
        for g in flag_buyers[:6]:
            print(f"  {g['name']}：{g['orders']} 单、{g['pieces']:g} 件，退款 {money(g['refund'])} 元")

    bad = [p for p in res["problems"] if p[0] == "✘"]
    warn = [p for p in res["problems"] if p[0] == "⚠"]
    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条（明细见 Excel「异常清单」）")
    for p in bad[:5]:
        print(f"  ✘ {p[1]}：{p[3]}")

    print("\n已生成：")
    print(f"  {xls}")
    print("    7 张表：汇总（指标、处理方式、损失构成）、按原因（帕累托）、按SKU、按渠道、"
          "按责任方、异常清单、改善清单")
    print("\n退货率口径：按单的退货率把退货和换货都算作售后单；换货率、纯退货率单独给；"
          "按件率用件数，按金额率用退款金额 ÷ 销售额。")
    return 0


def cmd_check(a=None):
    """手算场景：1000 单、销售额 11 万、2000 件；售后 55 单（退货 40、换货 15）、60 件、退款 5500。"""
    if a is not None and getattr(a, "file", None):
        print(f"（数据检查并进了 analyze 出的「异常清单」；这里只跑内置手算自检，不看 {a.file}）\n")
    print("自检：退换货手算场景（1000 单 / 11 万元 / 2000 件，售后 55 单：退货 40、换货 15，"
          "退款 5500 元，运费 8 元/单）")

    skus = [f"SKU-{chr(65 + i)}" for i in range(20)]
    orders = []
    for i in range(1000):
        orders.append({"row": i + 1, "no": f"SO-{i + 1:04d}", "sku": skus[i % 20],
                       "qty": 2.0, "price": 55.0, "amount": 110.0,
                       "date": date(2026, 10, 1), "bad": [],
                       "channel": "天猫" if i < 500 else "抖音",
                       "cust": "买家甲" if i < 50 else f"买家{100 + (i - 50) // 10:03d}",
                       "note": ""})

    # 55 条售后：尺码 25 件、质量 20 件、不喜欢 10 件、破损 5 件；退货 40 单、换货 15 单
    spec = []
    spec += [("尺码", KIND_RETURN, 2)] * 2 + [("尺码", KIND_RETURN, 1)] * 13
    spec += [("尺码", KIND_EXCHANGE, 1)] * 8
    spec += [("质量", KIND_RETURN, 2)] * 3 + [("质量", KIND_RETURN, 1)] * 9
    spec += [("质量", KIND_EXCHANGE, 1)] * 5
    spec += [("不喜欢", KIND_RETURN, 1)] * 8 + [("不喜欢", KIND_EXCHANGE, 1)] * 2
    spec += [("物流破损", KIND_RETURN, 1)] * 5

    # SKU-A 9 条 12 件（12% > 10%，≥5 件）；SKU-B 5 条 6 件（6%，不标）
    two_idx = [i for i, s in enumerate(spec) if s[2] == 2]
    one_idx = [i for i, s in enumerate(spec) if s[2] == 1]
    sku_of = {}
    for i in two_idx[:3] + one_idx[:6]:
        sku_of[i] = "SKU-A"
    for i in two_idx[3:4] + one_idx[6:10]:
        sku_of[i] = "SKU-B"
    rest = [i for i in range(len(spec)) if i not in sku_of]
    for n, i in enumerate(rest):
        sku_of[i] = skus[2 + n % 18]

    rets = []
    for i, (reason, kind, qty) in enumerate(spec):
        rets.append({"row": i + 2, "rno": f"RT-{i + 1:03d}", "no": f"SO-{i + 1:04d}",
                     "sku": sku_of[i], "qty": float(qty), "reason": reason,
                     "duty": "供应商" if reason == "质量" else ("物流" if reason == "物流破损" else "买家"),
                     "kind_raw": kind, "kind": kind, "date": date(2026, 10, 5),
                     "channel": "", "cust": "买家甲" if i < 10 else "",
                     "scrap": 0.0, "refund": 137.5 if kind == KIND_RETURN else 0.0, "bad": []})

    res = compute(orders, rets)
    m = res["metrics"]
    t = _T()

    print("\n[1] 单数和件数")
    t.eq("订单数", m["orders"], 1000)
    t.close("销售额 = 1000 × 110", m["sales_amt"], 110000)
    t.close("销售件数 = 1000 × 2", m["sales_qty"], 2000)
    t.eq("售后单数", m["after"], 55)
    t.eq("退货单数", m["ret"], 40)
    t.eq("换货单数", m["exch"], 15)
    t.eq("售后件数", m["after_pieces"], 60)
    t.eq("退货件数（纯退货）", m["ret_pieces"], 45)

    print("\n[2] 三种率")
    t.close("退货率（按单）= 55 / 1000", m["rate_orders"], 0.055, 1e-9, "{:.3%}")
    t.close("换货率（按单）= 15 / 1000", m["rate_exch"], 0.015, 1e-9, "{:.3%}")
    t.close("纯退货率（按单）= 40 / 1000", m["rate_ret"], 0.04, 1e-9, "{:.3%}")
    t.close("按件退货率 = 60 / 2000", m["rate_pieces"], 0.03, 1e-9, "{:.3%}")
    t.close("按金额退款率 = 5500 / 110000", m["rate_amt"], 0.05, 1e-9, "{:.3%}")

    print("\n[3] 原因占比（按件数）和累计")
    by = {g["reason"]: g for g in res["reasons"]}
    t.eq("原因顺序（件数从大到小）", [g["reason"] for g in res["reasons"]],
         ["尺码", "质量", "不喜欢", "物流破损"])
    t.close("尺码 25/60", by["尺码"]["share"], 0.41667, 1e-4, "{:.2%}")
    t.close("质量 20/60", by["质量"]["share"], 0.33333, 1e-4, "{:.2%}")
    t.close("不喜欢 10/60", by["不喜欢"]["share"], 0.16667, 1e-4, "{:.2%}")
    t.close("物流破损 5/60", by["物流破损"]["share"], 0.08333, 1e-4, "{:.2%}")
    t.close("前两项累计 = 41.7% + 33.3%", by["质量"]["cum"], 0.75, 1e-6, "{:.2%}")
    t.eq("件数合计 = 60", sum(g["pieces"] for g in res["reasons"]), 60)

    print("\n[4] 损失 = 退款 + 运费 + 折价 + 报废")
    t.close("退款合计 = 40 × 137.5", m["refund"], 5500)
    t.close("退货运费 = 55 单 × 8 元", m["freight"], 440)
    t.close("折价默认 0", m["markdown_loss"], 0)
    t.close("损失合计 = 5500 + 440", m["loss"], 5940)
    res_md = compute(orders, rets, markdown=0.1)
    t.close("折价率 10% 时损失 = 5500 + 440 + 550", res_md["metrics"]["loss"], 6490)

    print("\n[5] 高退货 SKU（退货率 > 10% 且 ≥ 5 件）")
    sku = {g["sku"]: g for g in res["skus"]}
    t.close("SKU-A 卖出 100 件", sku["SKU-A"]["sold"], 100)
    t.close("SKU-A 退货 12 件", sku["SKU-A"]["ret_pieces"], 12)
    t.close("SKU-A 退货率 12%", sku["SKU-A"]["rate"], 0.12, 1e-9, "{:.1%}")
    t.eq("SKU-A 标高退货", sku["SKU-A"]["high"], True)
    t.close("SKU-B 退货率 6%", sku["SKU-B"]["rate"], 0.06, 1e-9, "{:.1%}")
    t.eq("SKU-B 不标（件数不够且率不够）", sku["SKU-B"]["high"], False)
    t.eq("其余 18 个 SKU 都不标", sum(1 for g in res["skus"] if g["high"]), 1)

    print("\n[6] 重复退单只算一次")
    dup = dict(rets[0])
    dup["row"] = 99
    res2 = compute(orders, rets + [dup])
    t.eq("重复退单号后售后单数仍是 55", res2["metrics"]["after"], 55)
    t.eq("重复退单被列出来", len(res2["dup_rets"]), 1)
    t.close("重复退单不进退款合计", res2["metrics"]["refund"], 5500)

    print("\n[7] 边界")
    t.eq("买家甲 10 单售后，标高频", [g["flag"] for g in res["buyers"] if g["name"] == "买家甲"][0], True)
    res3 = compute(orders, [])
    t.eq("没有售后记录时售后单数 0", res3["metrics"]["after"], 0)
    t.close("没有售后记录时退货率 0", res3["metrics"]["rate_orders"], 0)
    t.close("没有售后记录时损失 0", res3["metrics"]["loss"], 0)
    res4 = compute([], rets)
    t.eq("没有订单时按单率算不出（空）", res4["metrics"]["rate_orders"], None)

    print(f"\n自检结果：{'全部通过' if t.bad == 0 else f'{t.bad} 项不通过'}")
    return 0 if t.bad == 0 else 2


class _T:
    def __init__(self):
        self.bad = 0

    def eq(self, name, got, want, fmt="{}"):
        ok = got == want
        self.bad += 0 if ok else 1
        print(f"  {'✔' if ok else '✘'} {name}：" + (f"{fmt.format(got)}" if ok
              else f"算出 {fmt.format(got)}，应为 {fmt.format(want)}"))

    def close(self, name, got, want, tol=0.005, fmt="{:,.2f}"):
        ok = got is not None and abs(got - want) <= tol
        self.bad += 0 if ok else 1
        print(f"  {'✔' if ok else '✘'} {name}：" + (f"{fmt.format(got)}" if ok
              else f"算出 {got if got is None else fmt.format(got)}，应为 {fmt.format(want)}"))


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = date.today()

    def d(n):
        return today - timedelta(days=int(n))

    skus = ["轻薄羽绒服 NS-01", "加绒卫衣 HV-02", "直筒牛仔裤 DN-03", "羊毛围巾 SC-04",
            "运动鞋 RN-05", "双肩包 BP-06"]
    channels = ["天猫", "抖音", "京东"]
    buyers = ["小鹿", "阿哲", "橙子", "Momo", "老王", "琳琳", "大川", "Amy", "柚子", "阿凯"]
    orders = []
    for i in range(48):
        sku = skus[i % len(skus)]
        qty = 1 + i % 3
        price = [399, 199, 259, 129, 329, 189][i % 6]
        orders.append((f"SO-2026{i + 1:04d}", sku, qty, price * qty, d(60 - i),
                       channels[i % 3], buyers[i % len(buyers)]))

    rets = [
        ("RT-001", "SO-20260003", "加绒卫衣 HV-02", 1, 199, "尺码偏小", "供应商", "退货", d(20), "抖音", "橙子"),
        ("RT-002", "SO-20260005", "运动鞋 RN-05", 1, 329, "尺码偏大", "买家", "换货", d(19), "京东", "老王"),
        ("RT-003", "SO-20260007", "轻薄羽绒服 NS-01", 1, 399, "质量瑕疵", "供应商", "退货", d(18), "天猫", "大川"),
        ("RT-004", "SO-20260009", "直筒牛仔裤 DN-03", 2, 518, "尺码偏小", "供应商", "换货", d(17), "京东", "柚子"),
        ("RT-005", "SO-20260011", "羊毛围巾 SC-04", 1, 129, "不喜欢", "买家", "退货", d(16), "天猫", "Momo"),
        ("RT-006", "SO-20260013", "双肩包 BP-06", 1, 189, "物流破损", "物流", "退货", d(15), "抖音", "阿凯"),
        ("RT-007", "SO-20260015", "运动鞋 RN-05", 1, 329, "质量瑕疵", "供应商", "退货", d(14), "京东", "小鹿"),
        ("RT-008", "SO-20260017", "加绒卫衣 HV-02", 1, 199, "尺码偏小", "供应商", "换货", d(13), "天猫", "琳琳"),
        ("RT-009", "SO-20260019", "轻薄羽绒服 NS-01", 1, 399, "物流破损", "物流", "退货", d(12), "抖音", "阿哲"),
        ("RT-010", "SO-20260021", "直筒牛仔裤 DN-03", 1, 259, "不喜欢", "买家", "退货", d(11), "京东", "Momo"),
        # 故意留的问题
        ("RT-010", "SO-20260022", "羊毛围巾 SC-04", 1, 129, "不喜欢", "买家", "退货", d(10), "天猫", "小鹿"),
        ("RT-012", "SO-99999999", "双肩包 BP-06", 1, 189, "质量瑕疵", "供应商", "退货", d(9), "抖音", "橙子"),
        ("RT-013", "SO-20260025", "运动鞋 RN-05", None, 329, "", "物流", "退货", d(8), "京东", "老王"),
        ("RT-014", "SO-20260027", "加绒卫衣 HV-02", 1, None, "尺码偏小", "", "换货", d(7), "天猫", "阿凯"),
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "订单明细.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "订单明细.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "订单明细"
    ws["A1"] = "示例订单明细（单号、客户、金额都是编的，只用来试 analyze / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["订单号", "SKU", "数量", "金额", "下单日期", "渠道", "客户"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(orders, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 5:
                c.number_format = "yyyy-mm-dd"
            elif j == 4:
                c.number_format = "#,##0"
    # 故意重复一个订单号
    ws.append(list(orders[0]))
    for j, w in enumerate([14, 22, 7, 9, 11, 8, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("退换货记录")
    head2 = ["退单号", "订单号", "SKU", "数量", "退款金额", "原因", "责任方", "处理方式",
             "日期", "渠道", "客户"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rets, 2):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if j == 9:
                c.number_format = "yyyy-mm-dd"
            elif j in (4, 5):
                c.number_format = "#,##0"
    for j, w in enumerate([10, 14, 22, 7, 10, 12, 9, 9, 11, 8, 9], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "C2"

    wb.save(str(out))
    print(f"已存：{out}（两张表：订单明细 {len(orders) + 1} 行，含 1 行重复；退换货记录 {len(rets)} 行）")
    print("这份示例故意留了 5 处问题，用来试 check 找不找得出来：")
    print("  1. RT-010 出现两次（退单号重复，第二次不算）")
    print("  2. RT-012 的订单号 SO-99999999 在订单表里找不到")
    print("  3. RT-013 没填退货数量")
    print("  4. RT-013 没填原因；RT-014 没填责任方、没填退款金额")
    print("  5. 订单表里 SO-20260001 出现了两次（订单号重复）")
    print("\n接着跑：analyze 订单明细.xlsx　和　check")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读订单和退换货表、能写分析 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("比例、帕累托和损失只用标准库算；本技能不需要 Word，也不需要联网。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ra.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("analyze", help="出退换货分析 Excel（汇总、按原因、按SKU、按渠道、按责任方、异常、改善）")
    c.add_argument("file", help="订单明细所在的 Excel（退换货记录可以是同一文件里的另一张表）")
    c.add_argument("--returns", help="退换货记录在另一个文件里时指定它")
    c.add_argument("--sheet", help="Excel 里有多张表时指定哪一张订单表")
    c.add_argument("--fee", type=float, default=FEE, help="每单退换货运费，默认 8 元")
    c.add_argument("--markdown", type=float, default=MARKDOWN,
                   help="折价损失率（占退款金额），默认 0，写 0.1 表示 10%%")
    c.add_argument("--high-rate", type=float, default=HIGH_RATE, help="高退货 SKU 的退货率门槛，默认 0.10")
    c.add_argument("--high-min", type=float, default=HIGH_MIN, help="高退货 SKU 的退货件数门槛，默认 5")
    c.add_argument("--buyer-min", type=int, default=BUYER_MIN, help="高频售后买家的单数门槛，默认 3")
    c.add_argument("--by", choices=["件", "单", "金额"], help="原因帕累托按件、按单还是按金额排（默认按件）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="自检：用 1000 单、55 单售后的手算场景核对退货率、原因占比和损失")
    c.add_argument("file", nargs="?", help="（可选）这里只跑自检，不看数据文件")
    c = s.add_parser("sample", help="在当前目录造一份 48 行订单 + 14 行退换货记录的示例表，故意留 5 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"analyze": cmd_analyze, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
