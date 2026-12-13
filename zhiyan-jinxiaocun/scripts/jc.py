"""进销存·库存周转：读进货、销售、库存表（或一张含期初/入库/出库/期末的表），按 SKU 算
周转天数、动销率、滞销、缺货、补货建议，出带公式的库存分析 Excel 和库存报告 Word；
另查数据质量（缺列、SKU 空/重复、数量非数字、负库存、日期断档）。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import calendar
import csv
import io
import math
import re
import sys
import unicodedata
from datetime import date, datetime
from pathlib import Path

import hk_route as hk

# 开发时 hk_route 在公共目录，打包后在本技能的 scripts 里：两种情况都让 routes.json 指回本技能
if not (hk.ROOT / "references" / "routes.json").exists():
    _own = Path(__file__).resolve().parent.parent
    if (_own / "references" / "routes.json").exists():
        hk.ROOT = _own

DISCLAIM = ("库存数按表里的数算，没有盘库；补货建议只按日均销量和补货周期推，没考虑促销、季节、"
            "在途、起订量和供应商最少起送。安全库存、补货周期以公司自己的规则为准。")

DEFAULT_DAYS = 90
DEFAULT_LEAD = 7

ROLE_NAME = {"sku": "SKU", "name": "商品名称", "begin": "期初库存", "inn": "入库数量",
             "out": "出库数量", "end": "期末库存", "cost": "销售成本", "last": "最近销售日期",
             "safety": "安全库存", "lead": "补货周期"}
DISPLAY = ["sku", "name", "begin", "inn", "out", "end", "cost", "last", "safety", "lead"]
NUM_COLS = ("begin", "inn", "out", "end", "cost", "safety", "lead")
QTY_COLS = ("begin", "inn", "out", "end", "safety", "lead")

# 认列顺序：具体的先认，别让「库存」把「期初库存」「安全库存」抢走
ROLE_ORDER = ["sku", "name", "begin", "safety", "last", "lead", "cost", "inn", "out", "end"]

ALIASES = {
    "sku": ["sku编码", "sku", "商品编码", "商品编号", "商品代码", "存货编码", "存货编号", "物料编码",
            "物料编号", "货号", "编码", "条码", "商品条码", "itemcode", "productcode", "item"],
    "name": ["商品名称", "货品名称", "产品名称", "存货名称", "商品名", "品名", "名称", "商品", "产品",
             "description", "itemname"],
    "begin": ["期初库存", "期初结存", "期初数量", "期初余额", "上期结存", "上期库存", "期初库存量", "期初"],
    "inn": ["入库数量", "进货数量", "采购数量", "到货数量", "入库数", "入库量", "进货量", "采购量",
            "收入数量", "入库", "进货", "采购", "收货"],
    "out": ["出库数量", "销售数量", "出货数量", "发出数量", "销售出库", "出库数", "出库量", "销售量",
            "销量", "出库", "销售", "发出"],
    "end": ["期末库存", "期末结存", "期末数量", "现有库存", "当前库存", "库存数量", "库存余额",
            "期末库存量", "库存", "结存", "期末"],
    "cost": ["销售成本金额", "销售成本", "出库成本", "销货成本", "主营业务成本", "成本金额", "成本合计",
             "销售成本额", "成本", "cogs", "cost"],
    "last": ["最近销售日期", "最后销售日期", "最近出库日期", "最后出库日期", "最后销售日", "最近销售",
             "最后销售", "最近出库", "最后出库", "最近卖出日期", "销售日期", "出库日期", "卖出日期"],
    "safety": ["安全库存量", "安全库存", "最低库存", "警戒库存", "库存下限", "最低存量", "安全存量",
               "安全库存数"],
    "lead": ["补货周期", "补货天数", "采购周期", "采购天数", "订货周期", "到货天数", "采购提前期",
             "提前期", "补货提前期"],
}
GENERIC_QTY = ["数量", "数量合计", "实收数量", "件数", "qty", "quantity", "num", "数目"]
EXCLUDE = ("率", "占比", "比重", "备注", "说明", "序号", "周转", "天数", "单价", "均价")


# ---------- 通用小工具 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


NUMISH = re.compile(r"^\s*[+\-]?[\d,]+(\.\d+)?\s*(%|天|元|万元|亿元)?\s*$|^—$|^\d{4}-\d{2}-\d{2}$")


def print_table(head, rows):
    widths = [max(dw(h), *(dw(r[i]) for r in rows)) if rows else dw(h) for i, h in enumerate(head)]
    right = [bool(rows) and all(NUMISH.match(str(r[i])) for r in rows) for i in range(len(head))]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=right[i]) for i, v in enumerate(r)))


def fmt_num(x, nd=0):
    return "—" if x is None else f"{x:,.{nd}f}"


def fmt_money(x):
    if x is None:
        return "—"
    a = abs(x)
    if a >= 1e8:
        return f"{x / 1e8:,.2f} 亿元"
    if a >= 1e4:
        return f"{x / 1e4:,.1f} 万元"
    return f"{x:,.0f} 元"


def fmt_pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def fmt_days(x, nd=0):
    return "—" if x is None else f"{x:,.{nd}f} 天"


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def unit_of(h):
    s = str(h or "")
    if "亿元" in s:
        return 1e8
    if "千元" in s:
        return 1e3
    if "万元" in s or "万" in s:
        return 1e4
    return 1


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "").replace("$", "")
    s = s.replace("（", "(").replace("）", ")").replace("元", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    neg = neg or s.startswith("负")
    s = s.lstrip("负")
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*%", s)
    if m:
        return float(m.group(1)) / 100
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*万", s)
    if m:
        return float(m.group(1)) * 1e4
    if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s):
        return None
    x = float(s)
    return -x if neg else x


def day_of(v):
    """认日期：datetime、Excel 序列号、2025-06-29、2025/6/29、2025年6月29日、20250629、2025-06（按月末）"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        x = int(v)
        s = str(x)
        if len(s) == 8 and 19000101 <= x <= 21001231:
            try:
                return date(int(s[:4]), int(s[4:6]), int(s[6:]))
            except ValueError:
                return None
        if 20000 <= x <= 80000:
            try:
                from openpyxl.utils.datetime import from_excel
                d = from_excel(x)
                return d.date() if isinstance(d, datetime) else d
            except Exception:  # noqa: BLE001
                return None
        return None
    s = str(v).strip()
    if not s:
        return None
    s = (s.replace("年", "-").replace("月", "-").replace("日", "")
         .replace("/", "-").replace(".", "-").replace("_", "-")).strip("-")
    m = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    m = re.fullmatch(r"(\d{4})-?(\d{2})-?(\d{2})", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    m = re.fullmatch(r"(\d{4})-(\d{1,2})", s)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        if 1 <= mo <= 12:
            return date(y, mo, calendar.monthrange(y, mo)[1])
    return None


# ---------- 读表 ----------

def detect_columns(headers):
    """按表头认列：先精确匹配，再按最长别名匹配；数量列不认带「金额」「单价」的"""
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in ROLE_ORDER:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in ALIASES[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(ROLE_ORDER):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h or any(t in h for t in EXCLUDE):
                continue
            if role in QTY_COLS and ("金额" in h or "单价" in h or "合计" in h
                                     or "日期" in h or "时间" in h):
                continue
            hit = [a for a in ALIASES[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def generic_qty_index(headers):
    hs = [norm(h) for h in headers]
    for g in GENERIC_QTY:
        for i, h in enumerate(hs):
            if h == g:
                return i
    return None


def find_header(rows):
    best = (0, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        score = len(cols) + (2 if ("out" in cols or "inn" in cols) else 0) + (1 if "end" in cols else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def read_book(f, sheet=None):
    """返回 [(sheet 名, 二维表)]"""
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
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)][:20000]
            out.append((name, rows))
        if all(not any(any(c is not None and str(c).strip() != "" for c in r) for r in rows)
               for _, rows in out):
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


def read_csv(f):
    text = hk.read_text(f)
    head = text[:4000]
    delim = "\t" if head.count("\t") > head.count(",") else ","
    return [("CSV", [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)][:20000])]


def build_recs(rows, hrow, cols, units):
    """把一张表读成 {sku,name,begin,inn,out,end,cost,last,safety,lead,row}"""
    recs, bad = [], []
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx] or []
        if not any(c is not None and str(c).strip() != "" for c in r):
            continue
        first = str(r[0] if r else "").strip()
        if re.match(r"^(合\s*计|总\s*计|小\s*计|平均|汇总)", first):
            continue
        rec = {"row": idx + 1}
        for role, i in cols.items():
            v = r[i] if i < len(r) else None
            if role in NUM_COLS:
                n = to_num(v)
                rec[role] = n * units.get(role, 1) if n is not None else None
                if n is None and v is not None and str(v).strip() != "":
                    bad.append((idx + 1, ROLE_NAME[role], str(v)[:12]))
            elif role in ("sku", "name"):
                rec[role] = str(v).strip() if v is not None else ""
            elif role == "last":
                rec[role] = day_of(v)
                if rec[role] is None and v is not None and str(v).strip() != "":
                    bad.append((idx + 1, "最近销售日期", str(v)[:12]))
        if not rec.get("sku") and not rec.get("name"):
            continue
        if all(rec.get(k) is None for k in ("begin", "inn", "out", "end", "cost")):
            continue
        recs.append(rec)
    return recs, bad


def col_text(cols, headers):
    return "　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in DISPLAY if r in cols)


def sheet_kind(name, cols, headers):
    if "end" in cols or "begin" in cols:
        return "stock"
    if "out" in cols:
        return "sales"
    if "inn" in cols:
        return "purchase"
    if generic_qty_index(headers) is not None:
        if re.search(r"销售|出库|销货|发货|订单", name):
            return "sales"
        if re.search(r"进货|入库|采购|收货|到货", name):
            return "purchase"
    return None


def key_of(rec):
    return norm(rec.get("sku")) or norm(rec.get("name"))


def merge_recs(parts):
    agg = {}
    for kind, recs in parts:
        for rec in recs:
            k = key_of(rec)
            if not k:
                continue
            s = agg.setdefault(k, {"sku": "", "name": "", "begin": None, "inn": 0.0, "out": 0.0,
                                   "end": None, "cost": 0.0, "last": None, "safety": None,
                                   "lead": None, "rows": [], "row": rec["row"], "derived": []})
            s["sku"] = s["sku"] or rec.get("sku", "")
            s["name"] = s["name"] or rec.get("name", "")
            s["rows"].append(rec["row"])
            if kind == "stock":
                for f_ in ("begin", "end"):
                    if rec.get(f_) is not None:
                        s[f_] = (s[f_] or 0.0) + rec[f_]
                if rec.get("safety") is not None:
                    s["safety"] = rec["safety"]
                if rec.get("lead") is not None:
                    s["lead"] = rec["lead"]
            elif kind == "sales":
                s["out"] += rec.get("out") or 0.0
                s["cost"] += rec.get("cost") or 0.0
                if rec.get("last") and (s["last"] is None or rec["last"] > s["last"]):
                    s["last"] = rec["last"]
            elif kind == "purchase":
                s["inn"] += rec.get("inn") or 0.0
    return list(agg.values())


def merge_flat(recs):
    """单表里同一个 SKU 出现多行：数量相加、日期取最近的、安全库存取大的"""
    agg, dup = {}, 0
    for rec in recs:
        k = key_of(rec)
        s = agg.get(k)
        if s is None:
            agg[k] = dict(rec)
            continue
        dup += 1
        for f_ in ("begin", "inn", "out", "end", "cost"):
            if rec.get(f_) is not None:
                s[f_] = (s.get(f_) or 0.0) + rec[f_]
        if rec.get("last") and (not s.get("last") or rec["last"] > s["last"]):
            s["last"] = rec["last"]
        for f_ in ("safety", "lead"):
            if rec.get(f_) is not None:
                s[f_] = max(s.get(f_) or 0, rec[f_])
    return list(agg.values()), dup


def load(f, sheet, mode_note):
    """返回 (recs, info)。info: source、sheets、mode、bad、units"""
    if f.suffix.lower() == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        sheets = read_csv(f)
    elif f.suffix.lower() == ".xls":
        raise hk.UserError("老的 .xls 打不开：先用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    else:
        sheets = read_book(f, sheet)

    parsed = []
    for name, rows in sheets:
        hrow, cols = find_header(rows)
        if hrow is None or not cols:
            continue
        headers = rows[hrow]
        kind = sheet_kind(name, cols, headers)
        if kind is None:
            continue
        units = {r: unit_of(headers[i]) for r, i in cols.items() if r == "cost"}
        if kind in ("sales", "purchase") and "out" not in cols and "inn" not in cols:
            g = generic_qty_index(headers)
            if g is not None:
                cols = dict(cols)
                cols["out" if kind == "sales" else "inn"] = g
        parsed.append((name, rows, hrow, cols, kind, units, headers))

    if not parsed:
        raise hk.UserError(
            "没认出这是进销存表：表头至少要有一列「SKU」或「商品名称」，再加库存/入库/出库中的一列。"
            "常见写法：SKU、商品名称、期初库存、入库数量、出库数量、期末库存、销售成本、最近销售日期、安全库存、补货周期")

    single = [p for p in parsed if "inn" in p[3] and "out" in p[3]]
    if single:
        name, rows, hrow, cols, kind, units, headers = single[0]
        recs, bad = build_recs(rows, hrow, cols, units)
        recs, dup = merge_flat(recs)
        return recs, {"source": f"{f.name}（sheet：{name}）", "sheets": [p[0] for p in parsed],
                      "mode": "单表（期初/入库/出库/期末在同一张表里）", "bad": bad,
                      "header": hrow, "cols": cols, "headers": headers, "base_rows": rows,
                      "col_text": col_text(cols, headers), "dups": dup}

    if len(parsed) == 1:
        name, rows, hrow, cols, kind, units, headers = parsed[0]
        recs, bad = build_recs(rows, hrow, cols, units)
        if "end" not in cols and "out" not in cols and "inn" not in cols:
            raise hk.UserError("这张表里没认出库存、入库、出库任何一列，没法算库存")
        recs, dup = merge_flat(recs)
        return recs, {"source": f"{f.name}（sheet：{name}）", "sheets": [p[0] for p in parsed],
                      "mode": "单表", "bad": bad, "header": hrow, "cols": cols,
                      "headers": headers, "base_rows": rows,
                      "col_text": col_text(cols, headers), "dups": dup}

    parts, bad, rows_by_sheet, union, texts = [], [], [], {}, []
    for name, rows, hrow, cols, kind, units, headers in parsed:
        recs, b = build_recs(rows, hrow, cols, units)
        parts.append((kind, recs))
        bad += b
        union.update(cols)
        rows_by_sheet.append(f"{name}（{ {'stock': '库存', 'sales': '销售/出库', 'purchase': '进货/入库'}[kind] }）")
        texts.append(f"{name}：{col_text(cols, headers)}")
        if not recs:
            continue
    kinds = {k for k, _ in parts}
    if "stock" not in kinds:
        raise hk.UserError("有几张表，但没认出哪张是库存表：库存表要有「SKU」和「期末库存」或「库存」列")
    if "sales" not in kinds and "purchase" not in kinds:
        raise hk.UserError("有几张表，但没认出销售表（有「销售数量」或「出库数量」）或进货表")
    recs = merge_recs(parts)
    return recs, {"source": f"{f.name}（{'、'.join(rows_by_sheet)}）",
                  "sheets": [p[0] for p in parsed],
                  "mode": "多表合并（库存 " + ("有" if "stock" in kinds else "无") + "、销售 "
                          + ("有" if "sales" in kinds else "无") + "、进货 "
                          + ("有" if "purchase" in kinds else "无") + "）",
                  "bad": bad, "header": None, "cols": union, "headers": [],
                  "base_rows": [], "col_text": "；".join(texts)}


# ---------- 算库存 ----------

def compute(recs, days, lead_default):
    items, skipped, derived = [], [], []
    for r in recs:
        begin, end = r.get("begin"), r.get("end")
        inn = r.get("inn") or 0.0
        out = r.get("out") or 0.0
        if begin is None and end is None:
            skipped.append(r)
            continue
        note = ""
        if end is None:
            end = begin + inn - out
            note = "期末库存按 期初+入库−出库 推算"
        elif begin is None:
            begin = end - inn + out
            note = "期初库存按 期末−入库+出库 反推"
        if note:
            derived.append((r.get("sku") or r.get("name") or f"第 {r['row']} 行", note))

        cost = r.get("cost") or 0.0
        safety = r.get("safety")
        lead = r.get("lead") if r.get("lead") and r.get("lead") > 0 else lead_default
        unit_cost = (cost / out) if (cost > 0 and out > 0) else None
        avg_qty = (begin + end) / 2.0
        avg_val = unit_cost * avg_qty if unit_cost is not None else None
        daily = out / days if days else None

        if avg_val is not None and cost > 0:
            turn = avg_val / cost * days
        elif out > 0:
            turn = avg_qty / (out / days)
        else:
            turn = None
        turn_times = (cost / avg_val) if (avg_val and cost > 0) else None
        sell_days = (end / daily) if (daily and daily > 0) else None

        stock_val = (unit_cost * end) if unit_cost is not None else None
        gap = (safety - end) if (safety is not None and safety > 0) else None
        oos = bool(safety is not None and safety > 0 and end < safety)
        items.append({"sku": r.get("sku") or "", "name": r.get("name") or "", "row": r["row"],
                      "begin": begin, "inn": inn, "out": out, "end": end, "cost": cost,
                      "last": r.get("last"), "safety": safety, "lead": lead,
                      "unit_cost": unit_cost, "avg_qty": avg_qty, "avg_val": avg_val,
                      "daily": daily, "turn": turn, "turn_times": turn_times,
                      "sell_days": sell_days, "stock_val": stock_val, "gap": gap, "oos": oos,
                      "note": note, "derived": bool(note)})

    asof = max((i["last"] for i in items if i["last"]), default=None)
    for i in items:
        i["sl_days"] = (asof - i["last"]).days if (asof and i["last"]) else None
        i["stagnant"] = ((i["sl_days"] is not None and i["sl_days"] > days)
                         or (asof is None and i["out"] <= 0))
        i["suggest"] = (math.ceil(i["daily"] * i["lead"] - i["end"])
                        if (i["daily"] and i["daily"] > 0 and i["end"] < i["daily"] * i["lead"])
                        else 0)
        i["suggest"] = max(0, i["suggest"])
        i["suggest_val"] = (i["suggest"] * i["unit_cost"]) if i["unit_cost"] else None
        i["status"] = ("缺货·滞销" if (i["oos"] and i["stagnant"])
                       else "缺货" if i["oos"] else "滞销" if i["stagnant"] else "正常")
    return items, skipped, derived, asof


def summarize(items, days, asof, bad, skipped, derived, info):
    n = len(items)
    sold = [i for i in items if i["out"] > 0]
    cost = sum(i["cost"] for i in items)
    avg_val = sum(i["avg_val"] for i in items if i["avg_val"] is not None)
    stock_val = sum(i["stock_val"] for i in items if i["stock_val"] is not None)
    total_end = sum(i["end"] for i in items)
    stagnant = sorted([i for i in items if i["stagnant"]],
                      key=lambda i: (-(i["stock_val"] or 0), -(i["sl_days"] or 0)))
    oos = sorted([i for i in items if i["oos"]],
                 key=lambda i: (-(i["gap"] or 0), -(i["daily"] or 0)))
    repl = sorted([i for i in items if i["suggest"] > 0],
                  key=lambda i: -(i["suggest_val"] or 0))
    return {
        "n": n, "sold": len(sold),
        "sell_rate": (len(sold) / n) if n else None,
        "total_end": total_end, "stock_val": stock_val or None,
        "cost": cost, "avg_val": avg_val or None,
        "turn": (avg_val / cost * days) if (cost > 0 and avg_val) else None,
        "asof": asof, "stagnant": stagnant, "oos": oos, "repl": repl,
        "stag_val": sum(i["stock_val"] or 0 for i in stagnant) or None,
        "stag_qty": sum(i["end"] for i in stagnant),
        "repl_qty": sum(i["suggest"] for i in repl),
        "repl_val": sum(i["suggest_val"] or 0 for i in repl) or None,
        "bad": bad, "skipped": skipped, "derived": derived, "info": info,
    }


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.4)

    def run(self, p, text, size=11, font="宋体", bold=False, color=None):
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        r = p.add_run("" if text is None else str(text))
        r.font.name = "Times New Roman"
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r.font.size = Pt(size)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor(*color)
        return r

    def p(self, text="", size=11, font="宋体", bold=False, center=False, before=0, after=2, color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.4
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9.5):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


def report_docx(out, ctx):
    d = Doc()
    d.p("库存报告", 20, "黑体", True, center=True, after=2)
    d.p(f"{ctx['source']}　｜　{ctx['n']} 个 SKU　｜　统计 {ctx['days']} 天"
        + (f"　｜　参考日 {ctx['asof']:%Y-%m-%d}" if ctx["asof"] else ""),
        9.5, color=(110, 110, 110), center=True, after=10)

    d.h("一、概览")
    for t in ctx["overview"]:
        d.p(t, 11, after=3)
    d.p("", after=2)
    d.table(["指标", "数值", "怎么算"], ctx["kpi_rows"], [4.6, 4.4, 7.2])

    d.h("二、Top 滞销")
    d.p(f"口径：最近一次销售在 {ctx['days']} 天以前，或者统计期内一件没卖出去的。"
        "按估算库存金额从大到小排，金额大、放得久的先处理。", 10.5)
    if ctx["stagnant"]:
        d.table(["SKU", "商品", "期末库存", "库存金额", "最近销售", "滞销天数"], ctx["stag_rows"],
                [2.8, 4.6, 2.0, 2.4, 2.4, 2.0])
        d.hint(f"共 {len(ctx['stagnant'])} 个 SKU，{ctx['stag_text']}。"
               "先看是不是季节性、是不是断码断色，再决定降价、搭赠还是退给供应商。")
    else:
        d.p("没有滞销 SKU：所有商品最近都有销售，或者统计期内的销量都还在。", 11)

    d.h("三、Top 缺货")
    d.p("口径：期末库存低于安全库存。缺口 = 安全库存 − 期末库存；可售天数 = 期末库存 ÷ 日均销量。", 10.5)
    if ctx["oos"]:
        d.table(["SKU", "商品", "期末库存", "安全库存", "缺口", "日均销量", "可售天数"], ctx["oos_rows"],
                [2.6, 4.2, 2.0, 2.0, 1.8, 2.0, 1.6])
        d.hint(f"共 {len(ctx['oos'])} 个。可售天数是「按现在卖法还能撑几天」，比缺口更能排先后。")
    else:
        d.p("没有缺货 SKU：期末库存都不低于安全库存。", 11)

    d.h("四、补货清单")
    d.p("口径：建议补货量 = 日均销量 × 补货周期 − 现有库存，向上取整；日均销量 = 统计期出库 ÷ 统计天数。"
        "补货周期优先用表里每个 SKU 自己的，没有就用默认值。", 10.5)
    if ctx["repl"]:
        d.table(["SKU", "商品", "现有库存", "日均销量", "补货周期", "建议补货", "预计金额"], ctx["repl_rows"],
                [2.6, 4.2, 2.0, 2.0, 1.8, 1.9, 1.7])
        d.hint(f"共 {len(ctx['repl'])} 个 SKU，合计建议补 {fmt_num(ctx['repl_qty'])} 件，"
               f"按销售成本单价估约 {fmt_money(ctx['repl_val'])}。金额是成本估算，不含运费和起订量。"
               + (f"另有 {ctx['gap_only']} 个 SKU 低于安全库存但库存还够撑过一个补货周期，"
                  "没列进来——这种情况多半是安全库存定高了。" if ctx["gap_only"] else ""))
    else:
        d.p("按现在这个公式，没有 SKU 需要补货：现有库存都够撑过一个补货周期。", 11)

    d.h("五、要核实的数")
    for t in ctx["checks"]:
        d.p("· " + t)
    d.p()
    d.hint(DISCLAIM)
    d.save(out)


# ---------- Excel ----------

def report_xlsx(out, items, s, days, lead, info):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "SKU 明细"
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    cols = ["SKU", "商品名称", "期初库存", "入库数量", "出库数量", "期末库存", "销售成本", "最近销售日期",
            "安全库存", "补货周期", "平均库存", "平均库存金额", "日均销量", "可售天数", "周转天数",
            "库存金额（估算）", "滞销天数", "缺货", "滞销", "建议补货", "状态"]
    widths = [12, 26, 9, 9, 9, 9, 11, 12, 9, 9, 10, 12, 9, 9, 9, 13, 9, 7, 7, 9, 8]
    for j, h in enumerate(cols, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(j)].width = widths[j - 1]
    ws.freeze_panes = "C2"

    for r, i in enumerate(items, 2):
        ws.cell(r, 1, i["sku"])
        ws.cell(r, 2, i["name"])
        ws.cell(r, 3, i["begin"]).number_format = "#,##0"
        ws.cell(r, 4, i["inn"]).number_format = "#,##0"
        ws.cell(r, 5, i["out"]).number_format = "#,##0"
        ws.cell(r, 6, i["end"]).number_format = "#,##0"
        ws.cell(r, 7, i["cost"]).number_format = "#,##0"
        ws.cell(r, 8, i["last"].strftime("%Y-%m-%d") if i["last"] else None)
        ws.cell(r, 9, i["safety"]).number_format = "#,##0"
        ws.cell(r, 10, i["lead"]).number_format = "0"
        ws.cell(r, 11, f"=(C{r}+F{r})/2").number_format = "#,##0.0"
        ws.cell(r, 12, f'=IF(OR(E{r}<=0,G{r}<=0),"",G{r}/E{r}*K{r})').number_format = "#,##0"
        ws.cell(r, 13, f"=E{r}/参数!$B$3").number_format = "#,##0.00"
        ws.cell(r, 14, f'=IF(M{r}<=0,"",F{r}/M{r})').number_format = "#,##0.0"
        ws.cell(r, 15, f'=IF(OR(E{r}<=0,G{r}<=0),"",L{r}/G{r}*参数!$B$3)').number_format = "#,##0.0"
        ws.cell(r, 16, f'=IF(OR(E{r}<=0,G{r}<=0),"",G{r}/E{r}*F{r})').number_format = "#,##0"
        ws.cell(r, 17, i["sl_days"]).number_format = "#,##0"
        ws.cell(r, 18, f'=IF(AND(I{r}>0,F{r}<I{r}),"是","")')
        ws.cell(r, 19, f'=IF(AND(Q{r}<>"",Q{r}>参数!$B$3),"是","")')
        ws.cell(r, 20, f'=IF(AND(M{r}>0,J{r}>0,F{r}<M{r}*J{r}),ROUNDUP(M{r}*J{r}-F{r},0),0)').number_format = "#,##0"
        ws.cell(r, 21, f'=IF(AND(R{r}="是",S{r}="是"),"缺货·滞销",IF(R{r}="是","缺货",'
                       f'IF(S{r}="是","滞销","正常")))')

    # 参数
    wp = wb.create_sheet("参数")
    wp["A1"] = "参数（改这里，明细里的公式会跟着重算）"
    wp["A1"].font = Font(bold=True, size=12)
    wp["A3"], wp["B3"] = "统计天数", days
    wp["A4"], wp["B4"] = "默认补货周期（天）", lead
    wp["A5"], wp["B5"] = "参考日", s["asof"].strftime("%Y-%m-%d") if s["asof"] else "（表里没有日期）"
    wp["A6"], wp["B6"] = "滞销判定", "最近一次销售超过 B3 天，或统计期内没有出库"
    wp["A7"], wp["B7"] = "周转天数", "平均库存金额 ÷ 销售成本 × 统计天数"
    wp["A8"], wp["B8"] = "平均库存金额", "销售成本 ÷ 出库数量 × 平均库存（按销售成本单价折算）"
    wp["A9"], wp["B9"] = "建议补货", "日均销量 × 补货周期 − 现有库存，向上取整，小于 0 记 0"
    wp["A10"], wp["B10"] = "说明", "数量按表里的单位；成本、金额按原表数值（元），表头写万元会自动换算"
    wp.column_dimensions["A"].width = 20
    wp.column_dimensions["B"].width = 62
    for r in range(3, 11):
        wp.cell(r, 1).font = Font(bold=True)

    # 汇总
    ws2 = wb.create_sheet("汇总", 1)
    ws2["A1"] = "库存汇总（数值直接引用「SKU 明细」，明细改了这里跟着变）"
    ws2["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["指标", "数值", "怎么算", "注意"], 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws2.column_dimensions["A"].width = 20
    ws2.column_dimensions["B"].width = 18
    ws2.column_dimensions["C"].width = 40
    ws2.column_dimensions["D"].width = 46
    last = len(items) + 1
    D = "'SKU 明细'!"

    def rng(col):
        return f"{D}${col}$2:${col}${last}"

    rows = [
        ("SKU 数", f"=COUNTA({rng('A')})", "明细里有几个 SKU", "含没有销量的", "0"),
        ("有销量的 SKU", f'=COUNTIF({rng("E")},">0")', "出库数量 > 0 的", "统计期内卖过的", "0"),
        ("动销率", '=IF(B4=0,"",B5/B4)', "有销量的 SKU ÷ SKU 数",
         "越低说明越多样品在占货架和资金", "0.0%"),
        ("期末库存合计", f"=SUM({rng('F')})", "各 SKU 期末库存相加", "不同单位混着看时只作参考", "#,##0"),
        ("库存金额合计（估算）", f"=SUM({rng('P')})", "各 SKU 库存金额相加", "按销售成本单价估，不是账面成本", "#,##0"),
        ("销售成本合计", f"=SUM({rng('G')})", "统计期内销售成本合计", "要和财务的销货成本对得上", "#,##0"),
        ("整体周转天数", f'=IF(B9=0,"",SUM({rng("L")})/B9*参数!B3)',
         "平均库存金额合计 ÷ 销售成本合计 × 统计天数",
         "按金额加权，比平均各 SKU 的周转天数靠谱", "#,##0.0"),
        ("滞销 SKU 数", f'=COUNTIF({rng("S")},"是")', "明细里标「滞销」的", f"口径：超过 {days} 天没销量", "0"),
        ("滞销库存金额", f'=SUMIF({rng("S")},"是",{rng("P")})', "滞销 SKU 的库存金额相加",
         "这是真正压着的钱", "#,##0"),
        ("缺货 SKU 数", f'=COUNTIF({rng("R")},"是")', "明细里标「缺货」的", "期末库存低于安全库存", "0"),
        ("建议补货 SKU 数", f'=COUNTIF({rng("T")},">0")', "建议补货量 > 0 的", "", "0"),
        ("建议补货数量", f"=SUM({rng('T')})", "各 SKU 建议补货量相加", "向上取整后的数", "#,##0"),
        ("建议补货金额", f"=SUMPRODUCT({rng('T')},IFERROR({rng('G')}/{rng('E')},0))",
         "建议补货量 × 销售成本单价", "成本估算，不含运费、起订量", "#,##0"),
    ]
    r = 4
    for name, val, how, note, fmt in rows:
        ws2.cell(r, 1, name)
        c = ws2.cell(r, 2, val)
        c.number_format = fmt
        ws2.cell(r, 3, how)
        ws2.cell(r, 4, note)
        r += 1

    # 说明
    ws3 = wb.create_sheet("说明")
    ws3["A1"] = "口径和数据问题"
    ws3["A1"].font = Font(bold=True, size=12)
    ws3.column_dimensions["A"].width = 110
    notes = [
        f"数据来源：{info['source']}",
        f"读表方式：{info['mode']}",
        f"统计天数：{days} 天" + (f"，参考日 {s['asof']:%Y-%m-%d}（表里最近的一次销售）" if s["asof"]
                                  else "，表里没有日期列，滞销按「统计期内没有出库」判"),
        "周转天数 = 平均库存金额 ÷ 销售成本 × 统计天数；平均库存金额 = 销售成本 ÷ 出库数量 × 平均库存。",
        "动销率 = 有销量的 SKU ÷ SKU 总数；没有按金额加权。",
        f"滞销 = 最近一次销售超过 {days} 天（或统计期内没有出库）；缺货 = 期末库存 < 安全库存。",
        "补货建议 = 日均销量 × 补货周期 − 现有库存，向上取整；没考虑促销、季节、在途和起订量。",
        "库存金额是估算值（按销售成本单价折），不是财务账上的库存成本。",
    ]
    if s["info"].get("dups"):
        notes.append(f"表里有 {s['info']['dups']} 行和别的行是同一个 SKU，已按 SKU 合并（数量相加、"
                     "最近销售日期取最近的、安全库存取大的）：如果是重复导入，先去重再跑。")
    if s["skipped"]:
        notes.append(f"有 {len(s['skipped'])} 个 SKU 既没有期初也没有期末库存，没算进去："
                     + "、".join(str(x.get("sku") or x.get("name") or x.get("row")) for x in s["skipped"][:6]))
    if s["derived"]:
        notes.append(f"有 {len(s['derived'])} 个 SKU 的期初或期末是推算的：" +
                     "、".join(f"{a}（{b}）" for a, b in s["derived"][:4]))
    if s["bad"]:
        notes.append(f"有 {len(s['bad'])} 个格子不是数字，按缺数据算（例：第 {s['bad'][0][0]} 行"
                     f"「{s['bad'][0][1]}」=「{s['bad'][0][2]}」）")
    r = 3
    for t in notes:
        ws3.cell(r, 1, "· " + t)
        r += 1
    wb.save(str(out))


# ---------- 命令 ----------

def cmd_analyze(a):
    if a.days <= 0:
        raise hk.UserError("--days 要大于 0（统计天数，比如 90 天）")
    if a.lead < 0:
        raise hk.UserError("--lead 不能是负数（默认补货周期，单位天）")
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    recs, info = load(f, a.sheet, "")
    if not recs:
        raise hk.UserError("表里没读到 SKU：确认第一行是表头，第二行开始一行一个商品")

    items, skipped, derived, asof = compute(recs, a.days, a.lead)
    if not items:
        raise hk.UserError("每个 SKU 的期初、期末库存都是空的，没法算周转：至少要有「期末库存」一列")
    s = summarize(items, a.days, asof, info["bad"], skipped, derived, info)
    s["lead_default"] = a.lead

    cols = info["cols"]
    print(f"读到：{info['source']}")
    print(f"方式：{info['mode']}")
    print("认出：" + (info["col_text"] or "一列都没认出来"))
    print(f"统计：{a.days} 天" + (f"，参考日 {asof:%Y-%m-%d}（表里最近的一次销售）" if asof
                                 else "，表里没日期，滞销按「期内没出库」判")
          + f"，默认补货周期 {a.lead} 天，{len(items)} 个 SKU\n")

    print("== 概览 ==")
    print(f"· 期末库存合计 {fmt_num(s['total_end'])}（单位按原表），估算库存金额 {fmt_money(s['stock_val'])}。")
    print(f"· 整体周转天数 {fmt_days(s['turn'])}（平均库存金额 {fmt_money(s['avg_val'])} ÷ 销售成本 "
          f"{fmt_money(s['cost'])} × {a.days} 天）。")
    print(f"· 动销率 {fmt_pct(s['sell_rate'])}：{s['n']} 个 SKU 里有 {s['sold']} 个在统计期内卖过。")
    print(f"· 滞销 {len(s['stagnant'])} 个" + (f"，压着 {stag_text(s)}" if s["stagnant"] else "")
          + f"；缺货 {len(s['oos'])} 个，建议补货 {len(s['repl'])} 个 SKU。")

    print(f"\n== Top 滞销（最近 {a.days} 天没销量）==")
    if s["stagnant"]:
        rows = [[i["sku"], i["name"][:16], fmt_num(i["end"]), fmt_money(i["stock_val"]),
                 i["last"].strftime("%Y-%m-%d") if i["last"] else "—",
                 f"{i['sl_days']} 天" if i["sl_days"] is not None else "期内无销量"]
                for i in s["stagnant"][:10]]
        print_table(["SKU", "商品", "期末库存", "库存金额", "最近销售", "滞销天数"], rows)
        if len(s["stagnant"]) > 10:
            print(f"……还有 {len(s['stagnant']) - 10} 个，见报告和 Excel")
    else:
        print("没有：所有 SKU 最近都有销售。")

    print(f"\n== Top 缺货（期末 < 安全库存）==")
    if s["oos"]:
        rows = [[i["sku"], i["name"][:16], fmt_num(i["end"]), fmt_num(i["safety"]),
                 fmt_num(i["gap"]), fmt_num(i["daily"], 2), fmt_days(i["sell_days"])]
                for i in s["oos"][:10]]
        print_table(["SKU", "商品", "期末", "安全库存", "缺口", "日均销量", "可售天数"], rows)
    else:
        print("没有：期末库存都不低于安全库存。")

    print(f"\n== 补货清单 {len(s['repl'])} 个 ==")
    if s["repl"]:
        rows = [[i["sku"], i["name"][:16], fmt_num(i["end"]), fmt_num(i["daily"], 2),
                 f"{i['lead']:.0f} 天", fmt_num(i["suggest"]), fmt_money(i["suggest_val"])]
                for i in s["repl"][:15]]
        print_table(["SKU", "商品", "现有库存", "日均销量", "补货周期", "建议补货", "预计金额"], rows)
        if len(s["repl"]) > 15:
            print(f"……还有 {len(s['repl']) - 15} 个，见报告和 Excel")
        print(f"合计建议补 {fmt_num(s['repl_qty'])} 件，约 {fmt_money(s['repl_val'])}（按销售成本单价估）。")
        gap_only = sum(1 for i in s["oos"] if i["suggest"] <= 0)
        if gap_only:
            print(f"另有 {gap_only} 个 SKU 低于安全库存但还够撑过一个补货周期，没列进来（安全库存可能定高了）。")
    else:
        print("没有：现有库存都够撑过一个补货周期。")

    chk = build_checks(s, items, cols, a.days, asof)
    print(f"\n== 要核实的 {len(chk)} 条 ==")
    for t in chk:
        print("· " + t)

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    docx_out = hk.new_path(outdir / "库存报告.docx")
    xlsx_out = hk.new_path(outdir / "库存分析.xlsx")
    ctx = {"source": info["source"], "n": len(items), "days": a.days, "asof": asof,
           "overview": build_overview(s, a.days, asof), "kpi_rows": build_kpi_rows(s, a.days),
           "stagnant": s["stagnant"], "oos": s["oos"], "repl": s["repl"],
           "stag_rows": [[i["sku"], i["name"][:18], fmt_num(i["end"]), fmt_money(i["stock_val"]),
                          i["last"].strftime("%Y-%m-%d") if i["last"] else "—",
                          f"{i['sl_days']} 天" if i["sl_days"] is not None else "期内无销量"]
                         for i in s["stagnant"][:15]],
           "oos_rows": [[i["sku"], i["name"][:18], fmt_num(i["end"]), fmt_num(i["safety"]),
                         fmt_num(i["gap"]), fmt_num(i["daily"], 2), fmt_days(i["sell_days"])]
                        for i in s["oos"][:15]],
           "gap_only": sum(1 for i in s["oos"] if i["suggest"] <= 0),
           "repl_rows": [[i["sku"], i["name"][:18], fmt_num(i["end"]), fmt_num(i["daily"], 2),
                          f"{i['lead']:.0f} 天", fmt_num(i["suggest"]), fmt_money(i["suggest_val"])]
                         for i in s["repl"][:25]],
           "stag_val": s["stag_val"], "stag_text": stag_text(s),
           "repl_qty": s["repl_qty"], "repl_val": s["repl_val"],
           "checks": chk}
    report_docx(docx_out, ctx)
    report_xlsx(xlsx_out, items, s, a.days, a.lead, info)

    print("\n已出：")
    print(f"  {docx_out}")
    print(f"  {xlsx_out}")
    print("\n下一步：滞销的先看季节和断码，缺货的按可售天数排先后；安全库存定得对不对，要拿最近几个月的实际销量回测。")
    print("要汇报 PPT，把这份报告交给 hopkit-report-ppt。")
    print("\n" + DISCLAIM)
    return 0


def stag_text(s):
    if s["stag_val"]:
        return f"约 {fmt_money(s['stag_val'])}"
    return f"{fmt_num(s['stag_qty'])} 件（这些 SKU 没成本，估不出金额）"


def build_overview(s, days, asof):
    out = []
    out.append(f"这份数据覆盖 {s['n']} 个 SKU，期末库存合计 {fmt_num(s['total_end'])}，"
               f"按销售成本单价估值的库存金额约 {fmt_money(s['stock_val'])}。")
    if s["turn"] is not None:
        out.append(f"整体周转天数 {fmt_days(s['turn'])}：平均库存金额 {fmt_money(s['avg_val'])} ÷ 销售成本 "
                   f"{fmt_money(s['cost'])} × {days} 天。这个数是按金额加权的，"
                   f"意思是按现在的卖法，手上这批货平均要 {s['turn']:.0f} 天才能卖完一轮。")
    else:
        out.append("整体周转天数算不出来：表里缺销售成本列，或者出库数量是 0；要算周转，至少要一列销售成本。")
    out.append(f"动销率 {fmt_pct(s['sell_rate'])}：{s['n']} 个 SKU 里有 {s['sold']} 个在统计期内卖过，"
               f"{s['n'] - s['sold']} 个一件没出。")
    line = (f"滞销 {len(s['stagnant'])} 个"
            + (f"，压着 {stag_text(s)}" if s["stagnant"] else "") + f"；缺货 {len(s['oos'])} 个")
    if s["oos"]:
        line += f"（最紧的是 {s['oos'][0]['name'] or s['oos'][0]['sku']}，缺口 {fmt_num(s['oos'][0]['gap'])}）"
    line += f"；按补货周期算，{len(s['repl'])} 个 SKU 要补，约 {fmt_money(s['repl_val'])}。"
    out.append(line)
    if s["stagnant"] and s["oos"]:
        a, b = s["stagnant"][0], s["oos"][0]
        out.append(f"先动的两件事：把 {a['name'] or a['sku']} 这类压着钱的滞销货处理掉"
                   f"（降价、搭赠、退供），同时先把 {b['name'] or b['sku']} 补上——"
                   "一边压库存一边断货，是库存管理里最费钱的组合。")
    elif s["stagnant"]:
        out.append("没有缺货，问题集中在滞销：先清库存，再谈周转天数。")
    elif s["oos"]:
        out.append("没有滞销，问题集中在缺货：先补货，别让能卖的东西断在货架上。")
    else:
        out.append("滞销、缺货都没有触发规则：库存结构看起来是干净的，重点看周转天数能不能再压。")
    return out


def build_kpi_rows(s, days):
    return [
        ["SKU 数", str(s["n"]), "明细里有几个商品"],
        ["动销率", fmt_pct(s["sell_rate"]), "有销量的 SKU ÷ SKU 数"],
        ["期末库存合计", fmt_num(s["total_end"]), "各 SKU 期末库存相加"],
        ["库存金额（估算）", fmt_money(s["stock_val"]), "销售成本 ÷ 出库 × 期末，再相加"],
        ["整体周转天数", fmt_days(s["turn"]), f"平均库存金额 ÷ 销售成本 × {days} 天"],
        ["滞销", f"{len(s['stagnant'])} 个",
         f"最近 {days} 天没销量" + (f"，压着 {stag_text(s)}" if s["stagnant"] else "")],
        ["缺货", f"{len(s['oos'])} 个", "期末库存低于安全库存"],
        ["建议补货", f"{len(s['repl'])} 个 / {fmt_num(s['repl_qty'])} 件",
         f"日均销量 × 补货周期 − 现有库存，约 {fmt_money(s['repl_val'])}"],
    ]


def build_checks(s, items, cols, days, asof):
    out = []
    bad = s["bad"]
    if bad:
        out.append(f"{len(bad)} 个格子读不成数，按缺数据算（第 {bad[0][0]} 行「{bad[0][1]}」=「{bad[0][2]}」）："
                   "数字去掉「件」「元」「，」这些字符，日期统一写成 2025-06-18；空格子补 0 并写明原因。")
    if s["info"].get("dups"):
        out.append(f"表里有 {s['info']['dups']} 行和别的行是同一个 SKU，已按 SKU 合并（数量相加、"
                   "最近销售日期取最近的、安全库存取大的）：如果是重复导入，先去重再跑；"
                   "如果是多仓，建议加一列「仓库」分开看。")
    if s["skipped"]:
        out.append(f"{len(s['skipped'])} 个 SKU 期初、期末都是空的，没进分析："
                   + "、".join(str(x.get("sku") or x.get("name") or f"第 {x['row']} 行") for x in s["skipped"][:5])
                   + "。至少要有期末库存。")
    if s["derived"]:
        names = "、".join(a for a, _ in s["derived"][:4])
        out.append(f"{len(s['derived'])} 个 SKU 的期初或期末缺数，是推算的（{names}）："
                   "用 期初+入库−出库 互相倒推，如果有盘盈盘亏、退货、调拨没进表，数会对不上，要以盘点表为准。")
    if "cost" not in cols:
        out.append("表里没有销售成本列：周转天数改成按数量算（平均库存 ÷ 日均出库），库存金额、补货金额都估不了。"
                   "要按金额算周转，加一列「销售成本」。")
    if "safety" not in cols:
        out.append("表里没有安全库存列：缺货判不出来。安全库存可以先按「日均销量 × 补货周期 × 1.5」拍一个，"
                   "跑一版看看，再拿最近几个月的实际销量回测。")
    else:
        zero_safety = sum(1 for i in items if not i["safety"])
        if zero_safety:
            out.append(f"{zero_safety} 个 SKU 的安全库存是 0 或空着：这些 SKU 永远不会被判成缺货，"
                       "要补就补成具体数字。")
    if "lead" not in cols:
        out.append(f"表里没有补货周期列：补货建议统一按 {s.get('lead_default', DEFAULT_LEAD)} 天算。"
                   "不同品类到货时间差很多（本地 3 天、外地 15 天），按 SKU 填上会更准。")
    if "last" not in cols:
        out.append("表里没有最近销售日期：滞销只能按「统计期内没有出库」判，"
                   "刚停卖但以前有销量的 SKU 会被漏掉。加一列「最近销售日期」更准。")
    contra = [i for i in items if i["stagnant"] and i["out"] > 0]
    if contra:
        out.append(f"{len(contra)} 个 SKU 最近销售日期超过 {days} 天，但统计期内还有出库"
                   f"（{contra[0]['sku'] or contra[0]['name']} 等）：日期和数量对不上，"
                   "先确认这列填的是不是上次盘点日或导出日，不是真的最后一次销售。")
    no_dates = [i for i in items if i["out"] > 0 and not i["last"]]
    if "last" in cols and no_dates:
        out.append(f"{len(no_dates)} 个 SKU 有销量但没有最近销售日期（{no_dates[0]['sku'] or no_dates[0]['name']} 等）："
                   "日期断档，滞销天数和排序会偏。")
    if asof:
        out.append(f"参考日取的是表里最近的一次销售（{asof:%Y-%m-%d}），不是今天："
                   "如果这张表是上个月导的，最近的滞销天数会整体偏小。")
    neg = [i for i in items if i["end"] < 0 or i["begin"] < 0]
    if neg:
        out.append(f"{len(neg)} 个 SKU 期初或期末是负数（{neg[0]['sku'] or neg[0]['name']} 等）："
                   "负库存先查是不是先卖后录、无单出库，或者多仓数据混在一起了。")
    unbal = [i for i in items if not i["derived"]
             and abs(i["begin"] + i["inn"] - i["out"] - i["end"]) > 0.5]
    if unbal:
        u = unbal[0]
        out.append(f"{len(unbal)} 个 SKU 期初+入库−出库 对不上期末（{u['sku'] or u['name']} 差 "
                   f"{fmt_num(u['begin'] + u['inn'] - u['out'] - u['end'])} 件）："
                   "退货、调拨、盘盈盘亏、赠品出库没算进「出库」，要拿出入库流水核一遍。")
    unused = [i for i in items if i["end"] > 0 and i["out"] == 0 and not i["stagnant"]]
    if unused:
        out.append(f"{len(unused)} 个 SKU 统计期内一件没出但没有标滞销（表里没日期列）："
                   "确认是真的卖不动，还是统计期不对。")
    if not out:
        out.append("没查出明显问题：期初+入库−出库 对得上期末，数量都是数字，日期也认得出。"
                   "剩下的要靠盘点和业务事实核对。")
    out.append("另外核三条：出库数量是不是只含销售（赠品、返修、调拨、报废要分开）；"
               "销售成本含不含运费和平台佣金；期末库存含不含在途和多仓。")
    return out[:12]


# ---------- 检查 ----------

def cmd_check(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    recs, info = load(f, a.sheet, "")
    cols, headers = info["cols"], info["headers"]
    print(f"检查：{info['source']}")
    print(f"方式：{info['mode']}")
    print("认出的列：" + (info["col_text"] or "一列都没认出来"))
    print(f"读到 {len(recs)} 行有 SKU 的数据\n")
    issues = []

    # 缺列
    if "sku" not in cols:
        if "name" in cols:
            issues.append(("⚠", "没认出 SKU 列，按商品名称当主键",
                           "加一列「SKU」或「商品编码」「货号」；同名不同规格（同款不同码）会被合成一个。"))
        else:
            issues.append(("✘", "没认出 SKU，也没认出商品名称",
                           "至少加一列「SKU」或「商品名称」，一行一个商品。"))
    if "end" not in cols and "begin" not in cols:
        issues.append(("✘", "没有库存列（期末库存 / 库存 / 结存）",
                       "加一列「期末库存」，写现在仓里还有多少；有「期初库存」更好，周转天数会更准。"))
    if "out" not in cols and "inn" not in cols:
        issues.append(("✘", "没有出库（销售数量）和入库（进货数量）列",
                       "加「出库数量」或「销售数量」，没有销量的表算不了动销和补货。"))
    for role, why, fix in (
            ("out", "没认出出库/销售数量列，动销率、日均销量、补货建议都算不了",
             "加一列「出库数量」或「销售数量」，写统计期内卖出去多少（单位要和库存一致）。"),
            ("cost", "没认出销售成本列，周转天数只能按数量算、库存金额估不了",
             "加一列「销售成本」（或「成本金额」），写这批出库对应的成本金额，不是售价。"),
            ("safety", "没认出安全库存列，缺货判不出来",
             "加一列「安全库存」，每个 SKU 写低于多少就该补。没有的话先按日均销量×补货周期×1.5 拍，"
             "跑一版再回测。"),
            ("lead", "没认出补货周期列，补货建议会统一按默认天数算",
             "加一列「补货周期」（天），写从下订单到能卖要几天；同品类可以填一样的。"),
            ("last", "没认出最近销售日期列，滞销只能按「期内没出库」判",
             "加一列「最近销售日期」，写这个 SKU 最后一次卖出去是哪天（2025-06-29 或 Excel 日期格式都行）。"),
            ("begin", "没认出期初库存列，平均库存只能拿期末代替",
             "加一列「期初库存」，写统计期开始那天仓里有多少；旺淡季差别大时，只用期末会失真。")):
        if role not in cols:
            issues.append(("⚠" if role != "begin" else "·", why, fix))

    # SKU 空 / 重复
    blank = [r["row"] for r in recs if not r.get("sku")]
    if "sku" in cols and blank:
        issues.append(("⚠", f"{len(blank)} 行 SKU 是空的（第 {'、'.join(str(x) for x in blank[:6])} 行）",
                       "补上商品编码；实在没有就用「商品名称」当主键，但同名不同规格会混。"))
    seen, dup = {}, []
    for r in recs:
        k = key_of(r)
        if not k:
            continue
        if k in seen:
            dup.append((seen[k], r["row"], r.get("sku") or r.get("name")))
        else:
            seen[k] = r["row"]
    if dup:
        a1, b1, k = dup[0]
        issues.append(("✘", f"{len(dup)} 组 SKU 重复（第 {a1} 行和第 {b1} 行都是「{k}」）",
                       "一个 SKU 只能一行：把重复的行合并（数量相加、最近销售日期取最近的），"
                       "不然期末库存会算成两倍；如果是多仓，加一列「仓库」再分开看。"))

    # 数量非数字
    if info["bad"]:
        by_role = {}
        for row, role, val in info["bad"]:
            by_role.setdefault(role, []).append((row, val))
        for role, lst in by_role.items():
            if role == "最近销售日期":
                issues.append(("⚠", f"最近销售日期有 {len(lst)} 个认不出（第 "
                                     f"{'、'.join(str(x[0]) for x in lst[:5])} 行，如「{lst[0][1]}」）",
                               "统一写成 2025-06-18、2025/6/18、2025年6月18日，或者在 Excel 里设成日期格式；"
                               "认不出的行会被当成「没卖过」，滞销会排到前面，滞销天数也算不出来。"))
                continue
            issues.append(("⚠", f"{role}列有 {len(lst)} 个不是数字（第 "
                                 f"{'、'.join(str(x[0]) for x in lst[:5])} 行，如「{lst[0][1]}」）",
                           "去掉「件」「元」「，」「—」这些字符，只留数字；负数用 -12 或 (12)。"))

    # 负库存
    negs = []
    for r in recs:
        for k, label in (("begin", "期初库存"), ("end", "期末库存"), ("inn", "入库数量"), ("out", "出库数量")):
            if r.get(k) is not None and r[k] < 0:
                negs.append((r["row"], label, r[k]))
    if negs:
        r0, label, v = negs[0]
        issues.append(("⚠", f"{len(negs)} 个数量是负数（第 {r0} 行{label} {fmt_num(v)}）",
                       "负库存多半是先卖后录、无单出库、或者多仓出货没入账；先查出入库流水，"
                       "是单据没补还是录错了。补齐之前，周转天数和补货建议都会偏。"))

    # 期末不平
    unbal = []
    for r in recs:
        if None in (r.get("begin"), r.get("end")):
            continue
        diff = r["begin"] + (r.get("inn") or 0) - (r.get("out") or 0) - r["end"]
        if abs(diff) > 0.5:
            unbal.append((r["row"], r.get("sku") or r.get("name"), diff))
    if unbal:
        r0, k0, d0 = unbal[0]
        issues.append(("⚠", f"{len(unbal)} 个 SKU 的 期初+入库−出库 对不上期末（第 {r0} 行 {k0} 差 {fmt_num(d0)}）",
                       "差额就是盘点盈亏、退货、调拨、赠品、报废里没进表的部分；拿出入库流水核一遍，"
                       "差得多的单独标出来，别直接改数。"))

    # 日期
    if "last" in cols:
        asof = max((r["last"] for r in recs if r.get("last")), default=None)
        nod = [r["row"] for r in recs if r.get("last") is None and (r.get("out") or 0) > 0]
        if nod:
            issues.append(("⚠", f"{len(nod)} 行有销量但没有最近销售日期（第 {'、'.join(str(x) for x in nod[:6])} 行）",
                           "日期断档：补上最后一次出库的日期；空着会被当成「没卖过」，滞销排序会排到前面。"))
        if asof:
            future = [(r["row"], r["last"]) for r in recs if r.get("last") and r["last"] > asof]
            if future:
                issues.append(("⚠", f"{len(future)} 个日期晚于表里最晚的一天（{asof:%Y-%m-%d}）",
                               "未来日期多半是年份打错（2026 写成 2025 之类）；改过来，不然滞销天数会算成负数。"))
            dates = {r["last"] for r in recs if r.get("last")}
            if len(dates) == 1 and len(recs) > 5:
                only = next(iter(dates))
                issues.append(("·", f"所有 SKU 的最近销售日期都是 {only:%Y-%m-%d}",
                               "像是导出时统一填了导出日，不是真的最后一次销售；这样的滞销判断等于没做，"
                               "要换成按 SKU 的真实最近出库日期。"))
            old = [r for r in recs if r.get("last") and (asof - r["last"]).days > 365]
            if old:
                issues.append(("·", f"{len(old)} 个 SKU 最后一次销售在一年以前（{old[0].get('sku') or old[0].get('name')} 等）",
                               "先确认这些货还在不在仓里；还在的话，滞销按「超一年」单独列一档处理。"))

        # 同一天多行、日期跨度
        span = sorted(dates)
    else:
        issues.append(("·", "没有最近销售日期列：检查不到日期断档",
                       "补一列「最近销售日期」，check 才能查日期认不出、未来日期、日期断档。"))

    # 单位提示
    if "end" in cols:
        ev = [r["end"] for r in recs if r.get("end") is not None]
        if ev:
            import statistics
            med = statistics.median(ev)
            if 0 < med < 1:
                issues.append(("⚠", f"期末库存的中位数只有 {med:,.2f}，像是用「万件」「箱」记的",
                               "库存和出库、入库要用同一个单位；箱和件混着录，周转天数和补货量都会错。"))

    # 成本为 0 但有出库
    if "cost" in cols and "out" in cols:
        zero_cost = [r for r in recs if (r.get("out") or 0) > 0 and not (r.get("cost") or 0)]
        if zero_cost:
            issues.append(("⚠", f"{len(zero_cost)} 个 SKU 有出库但销售成本是 0 或空"
                                 f"（{zero_cost[0].get('sku') or zero_cost[0].get('name')} 等）",
                           "成本空着，周转天数算不出来、库存金额也估不了；补上成本金额（不是售价）。"))

    for lv, title, fix in issues:
        print(f"{lv} {title}")
        print(f"   怎么补：{fix}\n")
    if not issues:
        print("✔ 没查出明显问题，可以直接 analyze。")
    else:
        n_bad = sum(1 for x in issues if x[0] == "✘")
        print(f"共 {len(issues)} 条：✘ {n_bad} 条必须先改，其余留意。改完再跑：analyze {f.name}")
    return 0


# ---------- 示例 ----------

SAMPLE = [
    ("A1001", "抽纸 3 层 120 抽", 80, 320, 300, 100, 780, "2025-06-29", 40, 7, "常销"),
    ("A1002", "洗衣液 2L", 80, 400, 450, 30, 6300, "2025-06-30", 40, 7, "卖得快，期末低于安全库存"),
    ("A1003", "牙膏 120g", 30, 400, 400, 30, 2400, "2025-06-28", 60, 15, "缺货：周转慢的品类反而定了高安全库存"),
    ("A1004", "洗发水 500ml", 60, 200, 210, 50, 4620, "2025-06-26", 30, 7, "常销"),
    ("A1005", "沐浴露 750ml", 50, 150, 160, 40, 3840, "2025-06-25", 25, 7, "常销"),
    ("A1006", "洗洁精 1.5kg", 70, 180, 200, 50, 2000, "2025-06-20", 30, 7, "常销"),
    ("A1007", "一次性手套 100 只", 40, 120, 130, 30, 910, "2025-06-18", 20, 10, "常销"),
    ("A1008", "垃圾袋 45×50", 60, 300, 320, 40, 1600, "2025-06-22", 30, 7, "常销"),
    ("A1009", "保鲜膜 30cm", 35, 90, 100, 25, 800, "2025-06-15", 15, 7, "常销"),
    ("A1010", "厨房纸 2 卷装", 45, 110, 120, 35, 1080, "2025-06-12", 20, 7, "常销"),
    ("A1011", "拖鞋 男款 42-43", 30, 60, 62, 28, 1550, "2025-05-30", 15, 15, "季节尾"),
    ("A1012", "折叠雨伞", 25, 40, 35, 30, 875, "2025-06-05", 10, 15, "雨季尾巴"),
    ("A1013", "保温杯 500ml", 20, 50, 48, 22, 2400, "2025-05-20", 10, 20, "慢销但还在走"),
    ("A1014", "电蚊香液", 30, 140, 150, 20, 2250, "2025-06-27", 15, 7, "旺季"),
    ("A1015", "花露水 195ml", 40, 100, 110, 30, 990, "2025-06-19", 20, 7, "常销"),
    ("A1016", "晾衣架 不锈钢", 25, 45, 40, 30, 600, "2025-05-08", 10, 15, "慢销"),
    ("A1017", "收纳箱 60L", 18, 30, 0, 48, 0, "2025-02-12", 10, 20, "滞销：4 个月没卖，压着 48 个"),
    ("A1018", "拖把套装", 15, 20, 0, 35, 0, "2025-01-20", 8, 20, "滞销：去年进的一批，一件没出"),
    ("A1019", "空气清新剂 300ml", 50, 160, 170, 40, 1360, "2025-06-24", 25, 7, "常销"),
    ("A1020", "电热毯 双人", 12, 10, 6, 16, 720, "2025-05-02", 5, 30, "反季，补货周期长"),
]
SAMPLE_HEAD = ["SKU", "商品名称", "期初库存", "入库数量", "出库数量", "期末库存", "销售成本", "最近销售日期",
               "安全库存", "补货周期（天）", "备注"]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "进销存示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "进销存"
    ws["A1"] = "示例小店 2025 年二季度进销存（数字是编的，只用来试 analyze / check）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(SAMPLE_HEAD, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j in (3, 4, 5, 6):
                c.number_format = "#,##0"
            elif j == 7:
                c.number_format = "#,##0"
            elif j == 9:
                c.number_format = "#,##0"
            elif j == 10:
                c.number_format = "0"
    for j, w in enumerate([10, 20, 10, 10, 10, 10, 11, 14, 10, 12, 42], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"
    wb.save(str(out))
    print(f"已存：{out}")
    print("这份示例有 20 个 SKU，故意留了两个滞销、两个缺货，用来试分析能不能找出来：")
    print("  · 滞销：A1017 收纳箱（2025-02-12 之后没卖过）、A1018 拖把套装（2025-01-20 之后没卖过）")
    print("  · 缺货：A1002 洗衣液（期末 30 < 安全库存 40）、A1003 牙膏（期末 30 < 安全库存 60）")
    print("  · 其余都是正常在卖的，出库、入库、期初期末四列能对上（期初+入库−出库=期末）")
    print("\n接着跑：check 进销存示例.xlsx　和　analyze 进销存示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读进销存表、能写库存分析 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写库存报告 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="jc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("analyze", help="算周转、动销、滞销、缺货、补货，出 Word 报告和 Excel")
    c.add_argument("file")
    c.add_argument("--days", type=int, default=DEFAULT_DAYS, help="统计天数（默认 90）")
    c.add_argument("--lead", type=int, default=DEFAULT_LEAD, help="默认补货周期天数（默认 7）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--sheet", help="Excel 里指定哪张表")
    c = s.add_parser("check", help="查数据质量：缺列、SKU 空/重复、非数字、负库存、日期断档")
    c.add_argument("file")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="出一份 20 个 SKU 的示例进销存表")
    c.add_argument("--out")
    return hk.run(p, {"analyze": cmd_analyze, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
