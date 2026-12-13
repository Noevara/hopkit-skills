"""电商多店铺经营台账：读店铺流水（日期、平台、店铺、订单号、商品、数量、销售额、退款、
平台佣金、广告费、运费、成本），按平台 / 店铺 / 月汇总 GMV、净销售额、退款率、佣金率、
广告费占比、毛利和毛利率；查重复订单号、退款超过销售额、佣金率超限、成本缺失或为 0、
日期缺失或认不出、数量不是正数、销售额为负。
出经营台账、平台对比、异常清单三份 Excel。全部在本机算，不联网、不调模型。"""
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

DISCLAIM = ("台账只按表里的流水算：GMV、退款、佣金、广告费、运费、成本都是订单行上的数，"
            "平台后台的结算数、退货未入账的退款、跨月到账的佣金都没算进来；"
            "毛利是经营口径，不等于财务利润，不含人工、仓储、平台保证金和税费。")

CENT = Decimal("0.01")
ZERO = Decimal("0")
MAX_COMMISSION = Decimal("0.20")   # 佣金率上限，默认 20%
NO_DATE = "（未填日期）"
NO_PLAT = "（未填平台）"
NO_SHOP = "（未填店铺）"

# ---------- 表头 ----------

ROW_ALIASES = {
    "date": ("日期", "下单日期", "成交日期", "订单日期", "交易日期", "付款日期", "时间"),
    "platform": ("平台", "渠道", "电商平台", "销售平台", "平台名称", "所属平台"),
    "shop": ("店铺", "店铺名称", "店铺名", "门店", "店铺简称", "网店"),
    "order": ("订单号", "订单编号", "单号", "交易单号", "订单", "子订单号"),
    "item": ("商品", "商品名称", "品名", "宝贝", "产品", "商品名", "货品"),
    "qty": ("数量", "件数", "销量", "购买数量", "商品数量", "发货数量"),
    "sales": ("销售额", "成交金额", "订单金额", "销售金额", "交易金额", "金额", "实收金额"),
    "refund": ("退款", "退款金额", "退货金额", "退款额", "退货款", "退货退款"),
    "commission": ("平台佣金", "佣金", "平台扣费", "技术服务费", "扣点", "平台服务费"),
    "ad": ("广告费", "推广费", "推广支出", "广告", "营销费", "广告投放"),
    "freight": ("运费", "快递费", "物流费", "发货费", "邮费"),
    "cost": ("成本", "商品成本", "采购成本", "进货成本", "货物成本", "拿货成本"),
    "note": ("备注", "说明", "注明"),
}
ROW_ORDER = ["date", "platform", "shop", "order", "item", "qty", "sales", "refund",
             "commission", "ad", "freight", "cost", "note"]
ROW_NAME = {"date": "日期", "platform": "平台", "shop": "店铺", "order": "订单号", "item": "商品",
            "qty": "数量", "sales": "销售额", "refund": "退款", "commission": "平台佣金",
            "ad": "广告费", "freight": "运费", "cost": "成本", "note": "备注"}

CAT_ORDER = ["重复订单", "退款", "佣金率", "成本", "日期", "数量", "销售额", "其他"]

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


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


def find_header(rows, aliases, order, need):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        if not all(k in cols for k in need):
            continue
        sc = len(cols)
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


def load_rows(f, sheet):
    sheets = open_book(f, sheet)
    best = None
    for nm, rows in sheets:
        hrow, cols = find_header(rows, ROW_ALIASES, ROW_ORDER, ("sales",))
        if hrow is None:
            continue
        if best is None or len(cols) > best[0]:
            best = (len(cols), nm, rows, hrow, cols)
    if best is None:
        raise hk.UserError(f"{f.name} 里没找到店铺流水：表头至少有「销售额」，"
                           "日期、平台、店铺、订单号、退款、佣金这些列有就认；表头放前几行，别合并单元格")
    _, nm, rows, hrow, cols = best
    return nm, rows, hrow, cols


# ---------- 日期、金额 ----------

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
    m = DATE_RE.search(str(v).strip())
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None


def to_dec(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, int):
        return Decimal(v)
    if isinstance(v, float):
        return Decimal(str(v))
    s = str(v).strip()
    for ch in ("￥", "¥", "元", "RMB", "rmb", ",", "，", " ", "　"):
        s = s.replace(ch, "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    try:
        x = Decimal(s)
    except InvalidOperation:
        m = re.search(r"[+-]?\d+(?:\.\d+)?", s)
        if not m:
            return None
        x = Decimal(m.group(0))
    return -x if neg and x > 0 else x


def parse_int(v):
    d = to_dec(v)
    if d is None:
        return None
    try:
        return int(d)
    except (ValueError, OverflowError):
        return None


def order_no(v):
    if v is None or isinstance(v, bool):
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip().replace("　", " ").replace(" ", "")
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s


def raw_date(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def rate(a, b, nd=4):
    if b is None or b == 0:
        return None
    return (a / b).quantize(Decimal(1).scaleb(-nd), rounding=ROUND_HALF_UP)


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def pct(x):
    return "—" if x is None else f"{x * 100:.2f}%"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def trunc(s, n):
    s = "" if s is None else str(s)
    out, w = "", 0
    for c in s:
        cw = 2 if unicodedata.east_asian_width(c) in "WF" else 1
        if w + cw > n:
            return out + "…"
        out += c
        w += cw
    return out


# ---------- 解析 ----------

def parse_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        order = order_no(g("order"))
        item = str(g("item") or "").strip()
        if item.startswith(("合计", "小计", "总计")) or order.startswith(("合计", "小计")):
            continue
        vals = {k: to_dec(g(k)) for k in ("sales", "refund", "commission", "ad", "freight", "cost")}
        if not order and not item and all(v is None for v in vals.values()) \
                and parse_int(g("qty")) is None:
            continue
        rec = {"row": i + 1, "idx": len(out) + 1, "date": parse_date(g("date")),
               "raw_date": raw_date(g("date")),
               "platform": str(g("platform") or "").strip(),
               "shop": str(g("shop") or "").strip(),
               "order": order, "item": item, "qty": parse_int(g("qty")),
               "note": str(g("note") or "").strip(),
               "included": True, "flags": []}
        for k, v in vals.items():
            rec[k] = v
        out.append(rec)
    return out


# ---------- 计算 ----------

def metrics(rs):
    sales = q(sum((r["sales"] or ZERO) for r in rs))
    refund = q(sum((r["refund"] or ZERO) for r in rs))
    comm = q(sum((r["commission"] or ZERO) for r in rs))
    ad = q(sum((r["ad"] or ZERO) for r in rs))
    freight = q(sum((r["freight"] or ZERO) for r in rs))
    cost = q(sum((r["cost"] or ZERO) for r in rs))
    net = q(sales - refund)
    gross = q(net - comm - ad - freight - cost)
    return {"orders": len(rs), "qty": sum(r["qty"] or 0 for r in rs),
            "gmv": sales, "refund": refund, "net": net, "comm": comm, "ad": ad,
            "freight": freight, "cost": cost, "gross": gross,
            "refund_rate": rate(refund, sales), "comm_rate": rate(comm, sales),
            "ad_rate": rate(ad, sales), "gross_rate": rate(gross, net),
            "aov": rate(sales, len(rs), 2) if rs else None,
            "per_gross": rate(gross, len(rs), 2) if rs else None}


def add_metrics(g, other):
    g["orders"] += other["orders"]
    g["qty"] += other["qty"]
    for k in ("gmv", "refund", "net", "comm", "ad", "freight", "cost", "gross"):
        g[k] = q(g[k] + other[k])
    g["refund_rate"] = rate(g["refund"], g["gmv"])
    g["comm_rate"] = rate(g["comm"], g["gmv"])
    g["ad_rate"] = rate(g["ad"], g["gmv"])
    g["gross_rate"] = rate(g["gross"], g["net"])
    g["aov"] = rate(g["gmv"], g["orders"], 2) if g["orders"] else None
    g["per_gross"] = rate(g["gross"], g["orders"], 2) if g["orders"] else None
    return g


def zero_metrics():
    return {"orders": 0, "qty": 0, "gmv": ZERO, "refund": ZERO, "net": ZERO, "comm": ZERO,
            "ad": ZERO, "freight": ZERO, "cost": ZERO, "gross": ZERO, "refund_rate": None,
            "comm_rate": None, "ad_rate": None, "gross_rate": None, "aov": None,
            "per_gross": None}


def month_of(r):
    return r["date"].strftime("%Y-%m") if r["date"] else NO_DATE


def analyze(rows, max_comm=MAX_COMMISSION):
    probs = []

    def P(lv, cat, r, where, what, fix):
        probs.append({"lv": lv, "cat": cat, "row": r["row"] if r else "",
                      "where": where, "what": what, "fix": fix,
                      "platform": r["platform"] if r else "",
                      "shop": r["shop"] if r else "", "order": r["order"] if r else ""})
        return probs[-1]

    orders = {}
    for r in rows:
        if r["order"]:
            orders.setdefault(r["order"], []).append(r)
        else:
            P("·", "其他", r, f"第 {r['row']} 行", "没写订单号",
              "补订单号；没有订单号没法查重，退货、对账时也对不上")
    for order, lst in orders.items():
        if len(lst) > 1:
            first = lst[0]
            for x in lst[1:]:
                x["included"] = False
                x["flags"].append("重复订单")
            p_ = P("✘", "重复订单", first,
                   "、".join(f"第 {x['row']} 行" for x in lst),
                   f"订单号 {order} 出现 {len(lst)} 次；只按第 {first['row']} 行计入汇总，其余不计",
                   "同一订单只留一行；确认是重复导出还是拆单，拆单请用子订单号区分")
            p_["row"] = ""

    for r in rows:
        sales = r["sales"] or ZERO
        if r["refund"] is not None and r["refund"] > 0 and sales >= 0 and r["refund"] > sales:
            P("✘", "退款", r, f"第 {r['row']} 行",
              f"退款 {money(r['refund'])} 超过销售额 {money(sales)}，"
              f"净销售额会变成 {money(q(sales - r['refund']))}",
              "核对是不是退款填到了别的订单，或者退款含了上期订单；改对后再看毛利")
        if r["commission"] is not None and sales > 0:
            rt = rate(r["commission"], sales)
            if rt is not None and rt > max_comm:
                P("⚠", "佣金率", r, f"第 {r['row']} 行",
                  f"佣金 {money(r['commission'])} ÷ 销售额 {money(sales)} = {pct(rt)}，"
                  f"超过 {pct(max_comm)}",
                  "核对平台扣点比例；含推广服务费、支付手续费的，拆成单独的列")
        if r["cost"] is None:
            P("⚠", "成本", r, f"第 {r['row']} 行", "没填成本，毛利按成本 0 算，会偏高",
              "补商品成本；组合装按成本占比拆到每个商品")
        elif r["cost"] == 0:
            P("⚠", "成本", r, f"第 {r['row']} 行", "成本是 0，除非是赠品或自有库存，否则毛利偏高",
              "确认是不是赠品；正常商品的成本要按进货价填")
        if r["date"] is None:
            what_date = (f"日期「{trunc(r['raw_date'], 10)}」认不出"
                         if r["raw_date"] else "没填日期")
            P("✘", "日期", r, f"第 {r['row']} 行", what_date + "，这条进不了按月汇总",
              "写成 2026-11-05、2026/11/5、2026年11月5日 都认；补齐日期再跑")
        if r["qty"] is not None and r["qty"] <= 0:
            P("⚠", "数量", r, f"第 {r['row']} 行", f"数量是 {r['qty']}，不是正数",
              "核对是不是退货行、赠品行；赠品单独标出来，别混在销售单里")
        elif r["qty"] is None:
            P("·", "数量", r, f"第 {r['row']} 行", "没填数量，件数统计会少算", "补上数量")
        if r["sales"] is not None and r["sales"] < 0:
            P("✘", "销售额", r, f"第 {r['row']} 行", f"销售额是 {money(r['sales'])}，是负数",
              "退货、冲红单独记在退款列；销售额为负会把 GMV 和退款率都算歪")
        if r["platform"] == "" or r["shop"] == "":
            P("·", "其他", r, f"第 {r['row']} 行",
              f"没写{'平台' if not r['platform'] else '店铺'}",
              "补平台、店铺名；按平台对比、按店铺汇总都要用")

    live = [r for r in rows if r["included"]]
    by_shop, by_plat, by_month = {}, {}, {}
    for r in live:
        by_shop.setdefault((r["platform"] or NO_PLAT, r["shop"] or NO_SHOP), []).append(r)
        by_plat.setdefault(r["platform"] or NO_PLAT, []).append(r)
        by_month.setdefault(month_of(r), []).append(r)

    shops = [{"platform": k[0], "shop": k[1], **metrics(v)} for k, v in by_shop.items()]
    shops.sort(key=lambda x: (-x["gmv"], x["platform"], x["shop"]))
    plats = [{"platform": k, **metrics(v)} for k, v in by_plat.items()]
    plats.sort(key=lambda x: -x["gmv"])
    total = metrics(live)

    for s in shops:
        if s["comm_rate"] is not None and s["comm_rate"] > max_comm:
            P("⚠", "佣金率", None,
              f"{s['platform']} / {s['shop']}",
              f"按店铺汇总佣金率 {pct(s['comm_rate'])}，超过 {pct(max_comm)}",
              "看是不是某个平台整体扣点偏高，或者把广告费混进了佣金")

    months = sorted(k for k in by_month if k != NO_DATE)
    if NO_DATE in by_month:
        months.append(NO_DATE)
    mrows = [{"month": m, **metrics(by_month[m])} for m in months]

    bad = [p for p in probs if p["lv"] == "✘"]
    warn = [p for p in probs if p["lv"] == "⚠"]
    if bad:
        verdict = f"有 {len(bad)} 个必须改的问题，改完再拿去分析"
    elif warn:
        verdict = f"没有硬伤，{len(warn)} 处要留意"
    else:
        verdict = "订单、退款、佣金、成本都对得上"
    probs.sort(key=lambda p: (CAT_ORDER.index(p["cat"]) if p["cat"] in CAT_ORDER else 99,
                              p["lv"] != "✘", p["row"] or 0))
    return {"rows": rows, "live": live, "total": total, "shops": shops, "plats": plats,
            "months": mrows, "probs": probs, "bad": len(bad), "warn": len(warn),
            "info": len(probs) - len(bad) - len(warn), "verdict": verdict,
            "dups": len(rows) - len(live), "max_comm": max_comm}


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.%]+", str(v)))))
                       for i, v in enumerate(r)))


def print_summary(res):
    t = res["total"]
    print(f"\n一、总体：订单 {t['orders']} 笔（表里 {len(res['rows'])} 行"
          + (f"，重复订单 {res['dups']} 笔未计" if res["dups"] else "") + "）"
          f"　件数 {t['qty']}")
    print(f"  GMV {money(t['gmv'])}　退款 {money(t['refund'])}（{pct(t['refund_rate'])}）　"
          f"净销售额 {money(t['net'])}")
    print(f"  佣金 {money(t['comm'])}（{pct(t['comm_rate'])}）　广告 {money(t['ad'])}"
          f"（{pct(t['ad_rate'])}）　运费 {money(t['freight'])}　成本 {money(t['cost'])}")
    print(f"  毛利 {money(t['gross'])}　毛利率 {pct(t['gross_rate'])}　客单价 {money(t['aov'])}")

    print("\n二、按平台")
    if res["plats"]:
        rows = [[p["platform"], p["orders"], money(p["gmv"]), pct(p["refund_rate"]),
                 money(p["net"]), pct(p["comm_rate"]), pct(p["ad_rate"]),
                 money(p["gross"]), pct(p["gross_rate"])] for p in res["plats"]]
        print_table(["平台", "订单", "GMV", "退款率", "净销售额", "佣金率", "广告占比",
                     "毛利", "毛利率"], rows)
    else:
        print("  没有可汇总的订单。")

    print("\n三、按月")
    if res["months"]:
        rows = [[m["month"], m["orders"], money(m["gmv"]), money(m["refund"]),
                 money(m["net"]), money(m["gross"]), pct(m["gross_rate"])]
                for m in res["months"]]
        print_table(["月份", "订单", "GMV", "退款", "净销售额", "毛利", "毛利率"], rows)
    else:
        print("  没有可汇总的订单。")

    shown = [p for p in res["probs"] if p["lv"] in ("✘", "⚠")]
    print(f"\n四、数据检查：✘ {res['bad']} 条，⚠ {res['warn']} 条，· {res['info']} 条")
    for p in shown[:8]:
        print(f"  {p['lv']} {p['cat']}　{p['where']}　{trunc(p['what'], 44)}")
    if len(shown) > 8:
        print(f"  （还有 {len(shown) - 8} 条，见「异常清单」）")
    if not shown:
        print("  没发现问题。")
    print(f"\n结论：{res['verdict']}")


# ---------- Excel ----------

def _head(ws, row, head, fill, border, center, bold=True):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=bold)
        c.fill = fill
        c.alignment = center
        c.border = border


def _widths(ws, widths):
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def _style():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "bold": Font(bold=True),
        "title": Font(bold=True, size=12),
        "big": Font(bold=True, size=14),
    }


SUMMARY_HEAD = ["订单数", "件数", "GMV", "退款", "退款率", "净销售额", "佣金", "佣金率",
                "广告费", "广告占比", "运费", "成本", "毛利", "毛利率"]
SUMMARY_KEYS = ["orders", "qty", "gmv", "refund", "refund_rate", "net", "comm", "comm_rate",
                "ad", "ad_rate", "freight", "cost", "gross", "gross_rate"]
MONEY_KEYS = {"gmv", "refund", "net", "comm", "ad", "freight", "cost", "gross"}
RATE_KEYS = {"refund_rate", "comm_rate", "ad_rate", "gross_rate"}


def build_ledger_xlsx(out, res, meta):
    from openpyxl import Workbook

    st = _style()
    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    head = ["序号", "日期", "平台", "店铺", "订单号", "商品", "数量", "销售额", "退款",
            "净销售额", "佣金", "佣金率", "广告费", "运费", "成本", "毛利", "毛利率",
            "计入汇总", "备注"]
    ws.append([f"经营台账明细（{len(res['rows'])} 行，计入汇总 {len(res['live'])} 笔）　"
               f"数据来源：{meta['file']}（工作表「{meta['sheet']}」）"])
    ws["A1"].font = st["big"]
    ws.append([DISCLAIM])
    ws["A2"].alignment = st["wrap"]
    _head(ws, 3, head, st["head"], st["box"], st["center"])
    rows_bad = {}
    for p in res["probs"]:
        if p["row"]:
            rows_bad.setdefault(p["row"], set()).add(p["lv"])
    r0 = 4
    for i, r in enumerate(res["rows"]):
        sales = r["sales"] or ZERO
        refund = r["refund"] or ZERO
        net = q(sales - refund)
        comm = r["commission"] or ZERO
        ad = r["ad"] or ZERO
        fr = r["freight"] or ZERO
        cost = r["cost"] or ZERO
        gross = q(net - comm - ad - fr - cost)
        notes = list(r["flags"])
        if r["cost"] is None:
            notes.append("成本缺失，毛利按 0 计")
        if r["date"] is None:
            notes.append("日期缺失或认不出，未进按月汇总")
        if r["note"]:
            notes.append(r["note"])
        ws.append([r["idx"], fmt_d(r["date"]) or trunc(r["raw_date"], 10) or "（空）",
                   r["platform"] or NO_PLAT, r["shop"] or NO_SHOP, r["order"], r["item"],
                   r["qty"] if r["qty"] is not None else "",
                   float(sales), float(refund), float(net), float(comm),
                   float(rate(comm, sales)) if rate(comm, sales) is not None else None,
                   float(ad), float(fr), float(cost), float(gross),
                   float(rate(gross, net)) if rate(gross, net) is not None else None,
                   "是" if r["included"] else "否",
                   "；".join(dict.fromkeys(notes))])
        row = r0 + i
        for j in range(1, len(head) + 1):
            c = ws.cell(row, j)
            c.border = st["box"]
            c.alignment = st["wrap"]
            if j in (8, 9, 10, 11, 13, 14, 15, 16):
                c.number_format = "#,##0.00"
            if j in (12, 17):
                c.number_format = "0.00%"
        lv = rows_bad.get(r["row"], set())
        if "✘" in lv or not r["included"]:
            for j in range(1, len(head) + 1):
                ws.cell(row, j).fill = st["red"]
        elif "⚠" in lv:
            for j in range(1, len(head) + 1):
                ws.cell(row, j).fill = st["yellow"]
    tot = r0 + len(res["rows"])
    t = res["total"]
    ws.cell(tot, 1, "合计").font = st["bold"]
    ws.cell(tot, 2, f"{t['orders']} 笔计入").font = st["bold"]
    for j, k in ((8, "gmv"), (9, "refund"), (10, "net"), (11, "comm"), (13, "ad"),
                 (14, "freight"), (15, "cost"), (16, "gross")):
        c = ws.cell(tot, j, float(t[k]))
        c.number_format = "#,##0.00"
    for j, k in ((12, "comm_rate"), (17, "gross_rate")):
        c = ws.cell(tot, j, float(t[k]) if t[k] is not None else None)
        c.number_format = "0.00%"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = st["bold"]
        ws.cell(tot, j).fill = st["green"]
        ws.cell(tot, j).border = st["box"]
    for j, w in enumerate([6, 11, 10, 14, 18, 16, 6, 11, 10, 11, 10, 9, 10, 9, 10, 11, 9, 9, 26], 1):
        ws.column_dimensions[ws.cell(1, j).column_letter].width = w
    ws.freeze_panes = "C4"

    for name, key_cols, items, label in (
            ("按店铺", ["平台", "店铺"], res["shops"], "店铺"),
            ("按平台", ["平台"], res["plats"], "平台"),
            ("按月", ["月份"], res["months"], "月份")):
        ws2 = wb.create_sheet(name)
        ws2.append([f"{name}汇总（重复订单不计）"])
        ws2["A1"].font = st["bold"]
        head2 = key_cols + SUMMARY_HEAD
        _head(ws2, 2, head2, st["head"], st["box"], st["center"])
        r = 3
        for it in items:
            keys = [it["platform"], it["shop"]] if name == "按店铺" else \
                   ([it["platform"]] if name == "按平台" else [it["month"]])
            ws2.append(keys + [float(it[k]) if isinstance(it[k], Decimal) else it[k]
                               for k in SUMMARY_KEYS])
            for j, k in enumerate(SUMMARY_KEYS, len(key_cols) + 1):
                c = ws2.cell(r, j)
                if k in MONEY_KEYS:
                    c.number_format = "#,##0.00"
                elif k in RATE_KEYS:
                    c.number_format = "0.00%"
                c.border = st["box"]
            for j in range(1, len(key_cols) + 1):
                ws2.cell(r, j).border = st["box"]
            r += 1
        ws2.append(["合计"] + [""] * (len(key_cols) - 1) +
                   [float(res["total"][k]) if isinstance(res["total"][k], Decimal)
                    else res["total"][k] for k in SUMMARY_KEYS])
        for j, k in enumerate(SUMMARY_KEYS, len(key_cols) + 1):
            c = ws2.cell(r, j)
            if k in MONEY_KEYS:
                c.number_format = "#,##0.00"
            elif k in RATE_KEYS:
                c.number_format = "0.00%"
        for j in range(1, len(key_cols) + len(SUMMARY_KEYS) + 1):
            ws2.cell(r, j).font = st["bold"]
            ws2.cell(r, j).fill = st["green"]
            ws2.cell(r, j).border = st["box"]
        widths = ([12, 18] if name == "按店铺" else [12]) + [9, 7, 12, 10, 8, 12, 10, 8, 10, 8, 9, 10, 11, 8]
        _widths(ws2, widths)
        ws2.freeze_panes = "B3"
        if not items:
            ws2.cell(3, 1, "没有可汇总的订单")

    wb.save(str(out))
    return len(res["rows"])


def build_platform_xlsx(out, res, meta):
    from openpyxl import Workbook

    st = _style()
    wb = Workbook()
    ws = wb.active
    ws.title = "平台对比"
    head = ["平台", "订单数", "件数", "GMV", "GMV 占比", "退款", "退款率", "净销售额",
            "佣金", "佣金率", "广告费", "广告占比", "运费", "成本", "毛利", "毛利率",
            "客单价", "每单毛利"]
    ws.append([f"平台对比（{len(res['plats'])} 个平台，重复订单不计）"])
    ws["A1"].font = st["big"]
    _head(ws, 3, head, st["head"], st["box"], st["center"])
    t = res["total"]
    r0 = 4
    for i, p in enumerate(res["plats"]):
        share = rate(p["gmv"], t["gmv"]) if t["gmv"] else None
        def f_(v):
            return None if v is None else float(v)
        vals = [p["platform"], p["orders"], p["qty"], f_(p["gmv"]), f_(share),
                f_(p["refund"]), f_(p["refund_rate"]), f_(p["net"]), f_(p["comm"]),
                f_(p["comm_rate"]), f_(p["ad"]), f_(p["ad_rate"]), f_(p["freight"]),
                f_(p["cost"]), f_(p["gross"]), f_(p["gross_rate"]), f_(p["aov"]),
                f_(p["per_gross"])]
        ws.append(vals)
        r = r0 + i
        for j in range(1, len(head) + 1):
            c = ws.cell(r, j)
            c.border = st["box"]
        for j in (4, 6, 8, 9, 11, 13, 14, 15, 17, 18):
            ws.cell(r, j).number_format = "#,##0.00"
        for j in (5, 7, 10, 12, 16):
            ws.cell(r, j).number_format = "0.00%"
    r = r0 + len(res["plats"])
    ws.cell(r, 1, "合计").font = st["bold"]
    ws.cell(r, 2, t["orders"])
    ws.cell(r, 3, t["qty"])
    share_total = rate(t["gmv"], t["gmv"]) if t["gmv"] else None
    vals = [t["gmv"], share_total, t["refund"], t["refund_rate"], t["net"], t["comm"],
            t["comm_rate"], t["ad"], t["ad_rate"], t["freight"], t["cost"], t["gross"],
            t["gross_rate"], t["aov"], t["per_gross"]]
    for j, v in enumerate(vals, 4):
        c = ws.cell(r, j, float(v) if isinstance(v, Decimal) else v)
        if j in (4, 6, 8, 9, 11, 13, 14, 15, 17, 18):
            c.number_format = "#,##0.00"
        if j in (5, 7, 10, 12, 16):
            c.number_format = "0.00%"
    for j in range(1, len(head) + 1):
        ws.cell(r, j).font = st["bold"]
        ws.cell(r, j).fill = st["green"]
        ws.cell(r, j).border = st["box"]
    _widths(ws, [12, 7, 7, 11, 8, 10, 7, 11, 10, 7, 10, 7, 9, 10, 11, 7, 10, 10])
    ws.freeze_panes = "B4"

    ws2 = wb.create_sheet("平台月度")
    months = [m["month"] for m in res["months"]]
    head2 = ["平台"] + months + ["合计"]
    _head(ws2, 1, head2, st["head"], st["box"], st["center"])
    grid = {}
    for r in res["live"]:
        key = (r["platform"] or NO_PLAT, month_of(r))
        grid[key] = q(grid.get(key, ZERO) + (r["sales"] or ZERO))
    r = 2
    for p in res["plats"]:
        ws2.cell(r, 1, p["platform"])
        for j, m in enumerate(months, 2):
            c = ws2.cell(r, j, float(grid.get((p["platform"], m), ZERO)))
            c.number_format = "#,##0.00"
        c = ws2.cell(r, len(months) + 2, float(p["gmv"]))
        c.number_format = "#,##0.00"
        for j in range(1, len(months) + 3):
            ws2.cell(r, j).border = st["box"]
        r += 1
    ws2.cell(r, 1, "合计").font = st["bold"]
    for j, m in enumerate(months, 2):
        c = ws2.cell(r, j, float(sum((grid.get((p["platform"], m), ZERO) for p in res["plats"]), ZERO)))
        c.number_format = "#,##0.00"
    c = ws2.cell(r, len(months) + 2, float(t["gmv"]))
    c.number_format = "#,##0.00"
    for j in range(1, len(months) + 3):
        ws2.cell(r, j).font = st["bold"]
        ws2.cell(r, j).fill = st["green"]
        ws2.cell(r, j).border = st["box"]
    note = r + 2
    ws2.cell(note, 1, "交叉表是各平台每月的 GMV（销售额合计）；「" + NO_DATE +
             "」是日期缺失的行，单独一列，不进月份。")
    ws2.merge_cells(start_row=note, start_column=1, end_row=note, end_column=len(months) + 2)
    _widths(ws2, [14] + [12] * (len(months) + 1))

    wb.save(str(out))
    return len(res["plats"])


def build_issue_xlsx(out, res, meta):
    from openpyxl import Workbook

    st = _style()
    wb = Workbook()
    ws = wb.active
    ws.title = "异常清单"
    head = ["级别", "类别", "位置", "平台", "店铺", "订单号", "问题", "怎么改"]
    ws.append([f"异常清单：✘ {res['bad']} 条、⚠ {res['warn']} 条、· {res['info']} 条　{res['verdict']}"])
    ws["A1"].font = st["title"]
    _head(ws, 3, head, st["head"], st["box"], st["center"])
    r = 4
    for p in res["probs"]:
        ws.append([p["lv"], p["cat"], p["where"], p["platform"], p["shop"], p["order"],
                   p["what"], p["fix"]])
        fill = st["red"] if p["lv"] == "✘" else (st["yellow"] if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            c = ws.cell(r, j)
            c.border = st["box"]
            c.alignment = st["wrap"]
            if fill:
                c.fill = fill
        r += 1
    if not res["probs"]:
        ws.cell(4, 1, "没发现问题：订单号不重复、退款没超过销售额、佣金率在限内、成本都填了、"
                      "日期和数量正常。")
        ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=8)
    _widths(ws, [6, 10, 22, 12, 16, 20, 54, 46])
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("统计")
    head2 = ["类别", "✘", "⚠", "·", "合计", "结论"]
    _head(ws2, 1, head2, st["head"], st["box"], st["center"])
    r = 2
    for cat in CAT_ORDER:
        lst = [p for p in res["probs"] if p["cat"] == cat]
        if not lst:
            continue
        b = sum(1 for p in lst if p["lv"] == "✘")
        w = sum(1 for p in lst if p["lv"] == "⚠")
        i = sum(1 for p in lst if p["lv"] == "·")
        ws2.append([cat, b, w, i, len(lst), "有必须改的" if b else ("要留意" if w else "没问题")])
        for j in range(1, 7):
            ws2.cell(r, j).border = st["box"]
        r += 1
    ws2.append(["合计", res["bad"], res["warn"], res["info"], len(res["probs"]), res["verdict"]])
    for j in range(1, 7):
        ws2.cell(r, j).border = st["box"]
        ws2.cell(r, j).font = st["bold"]
        ws2.cell(r, j).fill = st["green"]
    _widths(ws2, [12, 6, 6, 6, 8, 40])

    ws3 = wb.create_sheet("口径说明")
    ws3["A1"] = "每一项是怎么判的"
    ws3["A1"].font = st["title"]
    ws3.merge_cells("A1:C1")
    _head(ws3, 3, ["类别", "级别", "判定口径"], st["head"], st["box"], st["center"])
    rules = [
        ("重复订单", "✘", "同一个订单号出现两行及以上；只按第一行计入汇总，其余行标「否」，不计 GMV 和毛利"),
        ("退款", "✘", "退款金额 > 销售额，净销售额会变成负数"),
        ("佣金率", "⚠", "单行佣金 ÷ 销售额 > --max-commission（默认 20%）；按店铺汇总的佣金率超限也提醒"),
        ("成本", "⚠", "成本没填（毛利按 0 算会虚高），或者成本正好是 0"),
        ("日期", "✘", "日期没填或认不出，这条进不了按月汇总，放在「" + NO_DATE + "」里单列"),
        ("数量", "⚠", "数量 ≤ 0（退货行、赠品行混在销售单里）"),
        ("销售额", "✘", "销售额是负数（退货、冲红应该记在退款列）"),
        ("其他", "·", "没写订单号、没写平台或店铺，不影响金额，但汇总和对账会缺维度"),
    ]
    r = 4
    for cat, lv, rule in rules:
        ws3.append([cat, lv, rule])
        for j in range(1, 4):
            ws3.cell(r, j).border = st["box"]
            ws3.cell(r, j).alignment = st["wrap"]
        r += 1
    ws3.cell(r + 1, 1, "口径：GMV = 销售额合计；净销售额 = GMV − 退款；退款率、佣金率、广告占比都除以 GMV；"
                       "毛利 = 净销售额 − 佣金 − 广告费 − 运费 − 成本；毛利率 = 毛利 ÷ 净销售额。")
    ws3.cell(r + 1, 1).alignment = st["wrap"]
    ws3.merge_cells(start_row=r + 1, start_column=1, end_row=r + 2, end_column=3)
    ws3.cell(r + 3, 1, DISCLAIM)
    ws3.cell(r + 3, 1).alignment = st["wrap"]
    ws3.merge_cells(start_row=r + 3, start_column=1, end_row=r + 4, end_column=3)
    _widths(ws3, [12, 6, 96])

    wb.save(str(out))
    return len(res["probs"])


# ---------- 命令 ----------

def cmd_ledger(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    max_comm = to_dec(a.max_commission)
    if max_comm is None:
        raise hk.UserError(f"--max-commission 的「{a.max_commission}」认不出：写 20 表示 20%，写 0.2 也认")
    if max_comm > 1:
        if max_comm > 100:
            raise hk.UserError("--max-commission 超过 100% 了，检查一下")
        max_comm = q(max_comm / 100)
    if max_comm <= 0:
        raise hk.UserError("--max-commission 要大于 0")

    nm, rows_raw, hrow, cols = load_rows(f, a.sheet)
    rows = parse_rows(rows_raw, hrow, cols)
    if not rows:
        raise hk.UserError(f"「{nm}」里只有表头，没有流水；先跑 sample 看看表该怎么填")
    res = analyze(rows, max_comm)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "经营台账.xlsx")
    x2 = hk.new_path(out_dir / "平台对比.xlsx")
    x3 = hk.new_path(out_dir / "异常清单.xlsx")
    meta = {"file": f.name, "sheet": nm}
    build_ledger_xlsx(x1, res, meta)
    build_platform_xlsx(x2, res, meta)
    build_issue_xlsx(x3, res, meta)

    print(f"读表：{f.name}（工作表「{nm}」）{len(rows)} 行")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROW_NAME[r] for r in ROW_ORDER if r in cols))
    if "date" not in cols:
        print("提示：没认出「日期」列，按月汇总会全部落到「" + NO_DATE + "」")
    print_summary(res)
    print("\n已生成：")
    print(f"  {x1}")
    print("    明细、按店铺、按平台、按月")
    print(f"  {x2}")
    print("    平台对比（含 GMV 占比、客单价）、平台月度")
    print(f"  {x3}")
    print("    异常清单、统计、口径说明")
    print("\n改过表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    if not a.files:
        return inner_check()
    return file_check(a)


def file_check(a):
    files = [hk.need_file(p, ".xlsx", ".xlsm", ".csv") for p in a.files]
    if len(files) > 1:
        raise hk.UserError("check 只看一个流水文件；多平台多店铺放在同一个表里")
    f = files[0]
    nm, rows_raw, hrow, cols = load_rows(f, a.sheet)
    rows = parse_rows(rows_raw, hrow, cols)
    if not rows:
        raise hk.UserError(f"「{nm}」里只有表头，没有流水")
    max_comm = to_dec(a.max_commission) or MAX_COMMISSION
    if max_comm > 1:
        max_comm = q(max_comm / 100)
    res = analyze(rows, max_comm)

    print("体检：")
    print(f"  {f.name}（工作表「{nm}」）{len(rows)} 行")
    print("  认出列：" + "、".join(ROW_NAME[r] for r in ROW_ORDER if r in cols))
    missing = [ROW_NAME[r] for r in ("date", "platform", "shop", "order", "refund", "commission", "cost")
               if r not in cols]
    if missing:
        print("  缺列：" + "、".join(missing) + "，相关的检查做不了（不算错，只是少看几项）")

    shown = [p for p in res["probs"] if p["lv"] in ("✘", "⚠")]
    print(f"\n发现 {len(shown)} 个问题：")
    for p in shown:
        print(f"  {p['lv']} {p['cat']}　{p['where']}　{p['what']}")
        print(f"     改法：{p['fix']}")
    if not shown:
        print("  没发现问题：订单号不重复、退款没超过销售额、佣金率在限内、成本都填了、日期正常。")
    print(f"\n体检完毕：{len(shown)} 个问题（✘ {res['bad']} 必须改、⚠ {res['warn']} 留意）。")
    print(f"佣金率上限按 {pct(max_comm)} 判；要改上限加 --max-commission。")
    return 0


def inner_check():
    print("内置例子自检（电商多店铺经营台账）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def R(idx, d, plat, shop, order, qty, sales, refund=0, comm=0, ad=0, fr=0, cost=0):
        def d_(v):
            return None if v is None else Decimal(str(v))
        return {"row": 2 + idx, "idx": idx, "date": date.fromisoformat(d) if d else None,
                "raw_date": d or "", "platform": plat, "shop": shop, "order": order,
                "item": "商品", "qty": qty, "sales": d_(sales), "refund": d_(refund),
                "commission": d_(comm), "ad": d_(ad), "freight": d_(fr), "cost": d_(cost),
                "note": "", "included": True, "flags": []}

    base = [R(1, "2026-11-03", "天猫", "天猫旗舰店", "T001", 2, 1000, 100, 50, 200, 30, 500),
            R(2, "2026-11-04", "天猫", "天猫旗舰店", "T002", 1, 500, 0, 25, 100, 20, 250)]

    print("\n例子 1：汇总口径（GMV、净销售额、退款率、佣金率、广告占比、毛利、毛利率）")
    res = analyze(base)
    t = res["total"]
    ok(t["gmv"] == Decimal("1500.00"), f"GMV = 1000 + 500 = {money(t['gmv'])}")
    ok(t["refund"] == Decimal("100.00") and t["net"] == Decimal("1400.00"),
       f"净销售额 = 1500 − 100 = {money(t['net'])}")
    ok(t["refund_rate"] == Decimal("0.0667"), f"退款率 = 100 ÷ 1500 = {pct(t['refund_rate'])}")
    ok(t["comm_rate"] == Decimal("0.0500"), f"佣金率 = 75 ÷ 1500 = {pct(t['comm_rate'])}")
    ok(t["ad_rate"] == Decimal("0.2000"), f"广告占比 = 300 ÷ 1500 = {pct(t['ad_rate'])}")
    ok(t["gross"] == Decimal("225.00"),
       f"毛利 = 1400 − 75 − 300 − 50 − 750 = {money(t['gross'])}")
    ok(t["gross_rate"] == Decimal("0.1607"), f"毛利率 = 225 ÷ 1400 = {pct(t['gross_rate'])}")
    ok(t["orders"] == 2 and t["qty"] == 3, f"订单 2 笔、件数 3（实际 {t['orders']} / {t['qty']}）")
    ok(t["aov"] == Decimal("750.00"), f"客单价 = 1500 ÷ 2 = {money(t['aov'])}")
    ok(not [p for p in res["probs"] if p["lv"] in ("✘", "⚠")], "干净数据不报问题")

    print("\n例子 2：按店铺 / 平台 / 月分组")
    two = base + [R(3, "2026-11-05", "京东", "京东自营店", "J001", 1, 300, 0, 18, 20, 8, 150),
                  R(4, "2026-12-01", "天猫", "天猫专卖店", "T101", 1, 200, 0, 10, 15, 6, 120)]
    r2 = analyze(two)
    ok(len(r2["shops"]) == 3, f"3 个店铺（实际 {len(r2['shops'])}）")
    ok([p["platform"] for p in r2["plats"]] == ["天猫", "京东"],
       f"按平台：天猫 1700 > 京东 300，按 GMV 从大到小（实际 {[p['platform'] for p in r2['plats']]}）")
    ok([m["month"] for m in r2["months"]] == ["2026-11", "2026-12"], "按月：11 月在前、12 月在后")
    ok(r2["months"][0]["gmv"] == Decimal("1800.00"), f"11 月 GMV = 1000 + 500 + 300 = {money(r2['months'][0]['gmv'])}")
    ok(r2["months"][1]["gmv"] == Decimal("200.00"), "12 月 GMV = 200")
    ok(r2["plats"][0]["gmv"] == Decimal("1700.00"), "天猫 GMV = 1500 + 200 = 1700")

    print("\n例子 3：重复订单号")
    dup = base + [R(3, "2026-11-05", "天猫", "天猫旗舰店", "T001", 2, 1000, 0, 50, 200, 30, 500)]
    r3 = analyze(dup)
    ok(any(p["cat"] == "重复订单" and p["lv"] == "✘" for p in r3["probs"]), "订单号 T001 重复 → 报 ✘")
    ok(r3["total"]["gmv"] == Decimal("1500.00"), f"重复行不计：GMV 仍是 1500（实际 {money(r3['total']['gmv'])}）")
    ok(len(r3["live"]) == 2, "计入汇总的只有 2 行")

    print("\n例子 4：退款超过销售额、佣金率超限")
    bad = [R(1, "2026-11-03", "抖音", "抖音小店", "D001", 1, 300, 450, 15, 0, 8, 150),
           R(2, "2026-11-04", "抖音", "抖音小店", "D002", 1, 200, 0, 50, 10, 6, 120)]
    r4 = analyze(bad)
    ok(any(p["cat"] == "退款" and p["lv"] == "✘" for p in r4["probs"]), "退款 450 > 销售额 300 → 报 ✘")
    ok(any(p["cat"] == "佣金率" and p["lv"] == "⚠" and "25.00%" in p["what"] for p in r4["probs"]),
       "佣金 50 ÷ 200 = 25% > 20% → 报 ⚠")
    r4b = analyze(bad, Decimal("0.30"))
    ok(not any(p["cat"] == "佣金率" and p["row"] == 3 for p in r4b["probs"]),
       "--max-commission 30% 时同样一行不再报（上限可配）")

    print("\n例子 5：成本、日期、数量、销售额")
    bad2 = [R(1, None, "天猫", "天猫旗舰店", "T009", 1, 200, 0, 12, 15, 6, 120),
            R(2, "2026-11-06", "天猫", "天猫旗舰店", "T010", 0, 50, 0, 0, 0, 6, 60),
            R(3, "2026-11-07", "天猫", "天猫旗舰店", "T011", 1, -200, 0, 0, 0, 0, 120),
            R(4, "2026-11-08", "天猫", "天猫旗舰店", "T012", 1, 200, 0, 12, 15, 6, 0),
            R(5, "2026-11-09", "天猫", "天猫旗舰店", "T013", 1, 200, 0, 12, 15, 6, 0)]
    bad2[4]["cost"] = None
    r5 = analyze(bad2)
    ok(any(p["cat"] == "成本" and "没填成本" in p["what"] for p in r5["probs"]), "成本缺失 → 报 ⚠")
    ok(any(p["cat"] == "成本" and "成本是 0" in p["what"] for p in r5["probs"]), "成本是 0 → 报 ⚠")
    ok(any(p["cat"] == "日期" and p["lv"] == "✘" for p in r5["probs"]), "日期缺失 → 报 ✘")
    ok(any(p["cat"] == "数量" and "不是正数" in p["what"] for p in r5["probs"]), "数量 0 → 报 ⚠")
    ok(any(p["cat"] == "销售额" and p["lv"] == "✘" for p in r5["probs"]), "销售额 -200 → 报 ✘")
    ok(any(m["month"] == NO_DATE for m in r5["months"]), "日期缺失的行落到「" + NO_DATE + "」")

    print("\n例子 6：金额精度（Decimal，四舍五入到分）")
    r6 = analyze([R(1, "2026-11-01", "天猫", "旗舰店", "A1", 1, "0.10", 0, "0.00", "0.00", "0.00", "0.00"),
                  R(2, "2026-11-02", "天猫", "旗舰店", "A2", 1, "0.20", 0, "0.00", "0.00", "0.00", "0.00")])
    ok(r6["total"]["gmv"] == Decimal("0.30"), "0.10 + 0.20 = 0.30（用 Decimal，不出现 0.30000000000000004）")

    print("\n例子 7：占比分母为 0 不炸")
    r7 = analyze([R(1, "2026-11-01", "天猫", "旗舰店", "A1", 1, 0, 0, 0, 0, 0, 0)])
    ok(r7["total"]["refund_rate"] is None and r7["total"]["gross_rate"] is None,
       "GMV 为 0 时退款率、毛利率显示为空，不做除零")

    print("\n例子 8：订单号归一")
    ok(order_no(20261103001.0) == "20261103001", "Excel 里的数字订单号去掉 .0")
    ok(order_no(" T001 ") == "T001", "订单号去空格")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：汇总口径、分组、重复订单、退款、佣金率、成本、日期、数量、销售额、精度都对。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    out = hk.new_path(out_dir / "店铺流水.xlsx")

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "店铺流水"
    ws["A1"] = "店铺流水（示例，数字是编的；共 21 行，故意留了 9 处问题，见「备注」）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["日期", "平台", "店铺", "订单号", "商品", "数量", "销售额", "退款",
            "平台佣金", "广告费", "运费", "成本", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    rows = [
        (date(2026, 10, 5), "天猫", "天猫旗舰店", "T20261005001", "商品A", 2, 400, 0, 20, 40, 12, 240, ""),
        (date(2026, 10, 12), "天猫", "天猫旗舰店", "T20261012002", "商品A", 1, 200, 0, 10, 20, 6, 120, ""),
        (date(2026, 10, 20), "天猫", "天猫旗舰店", "T20261020003", "商品B", 3, 900, 90, 45, 60, 18, 450, "有 90 元退款"),
        (date(2026, 11, 3), "天猫", "天猫旗舰店", "T20261103004", "商品B", 1, 300, 0, 15, 30, 8, 150, ""),
        (date(2026, 11, 11), "天猫", "天猫旗舰店", "T20261111005", "商品C", 5, 1000, 0, 50, 100, 20, 500, "双十一"),
        (date(2026, 10, 28), "天猫", "天猫旗舰店", "T20261028006", "商品A", 1, 200, 0, 50, 10, 6, 120, "佣金 50 ÷ 200 = 25%，超过 20%"),
        (date(2026, 11, 22), "天猫", "天猫旗舰店", "T20261122007", "商品A", 0, 50, 0, 0, 0, 6, 60, "数量是 0，赠品行"),
        (date(2026, 10, 11), "天猫", "天猫旗舰店", "T20261011008", "商品A", 1, -200, 0, 0, 0, 0, 120, "销售额是负数"),
        (date(2026, 10, 8), "天猫", "天猫专卖店", "T20261008011", "商品A", 1, 200, 0, 10, 15, 6, 120, ""),
        (date(2026, 11, 15), "天猫", "天猫专卖店", "T20261115012", "商品C", 2, 400, 40, 20, 30, 10, 200, ""),
        (date(2026, 10, 9), "京东", "京东自营店", "J20261009021", "商品A", 2, 400, 0, 24, 30, 12, 240, ""),
        (date(2026, 11, 9), "京东", "京东自营店", "J20261109022", "商品B", 1, 300, 0, 18, 20, 8, 150, ""),
        (date(2026, 11, 20), "京东", "京东旗舰店", "J20261120031", "商品C", 3, 600, 0, 36, 45, 15, 300, ""),
        (date(2026, 11, 8), "京东", "京东旗舰店", "J20261108032", "商品C", 1, 200, 0, 12, 15, 6, 0, "成本是 0"),
        (None, "京东", "京东旗舰店", "J20261031033", "商品A", 1, 200, 0, 12, 15, 6, 120, "日期没填"),
        (date(2026, 10, 15), "抖音", "抖音小店", "D20261015041", "商品A", 2, 400, 0, 20, 80, 12, 240, ""),
        (date(2026, 11, 5), "抖音", "抖音小店", "D20261105042", "商品B", 1, 300, 0, 15, 50, 8, 150, ""),
        (date(2026, 11, 25), "抖音", "抖音小店", "D20261125043", "商品C", 2, 400, 0, 20, 60, 10, 200, ""),
        (date(2026, 11, 18), "抖音", "抖音小店", "D20261118044", "商品A", 1, 300, 450, 15, 0, 8, 150, "退款 450 超过销售额 300"),
        (date(2026, 10, 30), "抖音", "抖音小店", "D20261030045", "商品B", 1, 300, 0, 15, 30, 8, None, "成本没填"),
        (date(2026, 10, 21), "天猫", "天猫旗舰店", "T20261020003", "商品B", 3, 900, 0, 45, 60, 18, 450, "和 T20261020003 重复，重复导出"),
    ]
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 1 and isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
            if j in (7, 8, 9, 10, 11, 12):
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 8, 14, 16, 9, 6, 11, 10, 11, 10, 8, 10, 36], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("口径")
    ws2["A1"] = "口径说明（示例表）"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "一行一笔订单；销售额按成交金额填，退款单独一列，不要用负数冲减销售额。",
        "GMV = 销售额合计；净销售额 = GMV − 退款。",
        "退款率、佣金率、广告费占比的分母都是 GMV；毛利率的分母是净销售额。",
        "毛利 = 净销售额 − 平台佣金 − 广告费 − 运费 − 成本，是经营口径，不含人工、仓储和税费。",
        "重复订单只按第一行计入汇总；日期缺失的行单独放到「（未填日期）」，不进月份。",
    ]
    for i, line in enumerate(lines, 3):
        ws2.cell(i, 1, line)
        ws2.merge_cells(start_row=i, start_column=1, end_row=i, end_column=6)
    ws2.column_dimensions["A"].width = 90

    wb.save(str(out))
    print(f"已存：{out}（工作表「店铺流水」21 行，5 个店铺：天猫旗舰店、天猫专卖店、京东自营店、"
          f"京东旗舰店、抖音小店）")
    print("手算：GMV 6,850.00、退款 580.00、净销售额 6,270.00、佣金 407.00、广告 650.00、"
          "运费 185.00、成本 3,630.00（有一行没填成本，按 0 计）、毛利 1,398.00，毛利率 22.30%。")
    print("故意留的问题：订单 T20261020003 重复 1 行、D20261118044 退款超销售额、"
          "T20261028006 佣金率 25%、J20261108032 成本 0、D20261030045 成本没填、"
          "J20261031033 日期没填、T20261122007 数量 0、T20261011008 销售额 -200。")
    print("\n接着跑：ledger 店铺流水.xlsx　和　check 店铺流水.xlsx")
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
    p = argparse.ArgumentParser(prog="ds.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("ledger", help="出经营台账、平台对比、异常清单三份 Excel")
    c.add_argument("file", help="店铺流水（xlsx/csv：日期、平台、店铺、订单号、商品、数量、销售额、退款、佣金、广告费、运费、成本）")
    c.add_argument("--sheet", help="流水在 Excel 的第几张表")
    c.add_argument("--max-commission", default="20",
                   help="佣金率上限，默认 20（写 20 表示 20%%，写 0.2 也认）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=体检流水表本身")
    c.add_argument("files", nargs="*", help="店铺流水文件")
    c.add_argument("--sheet", help="流水在 Excel 的第几张表")
    c.add_argument("--max-commission", default="20", help="佣金率上限，默认 20（%%）")

    c = s.add_parser("sample", help="造示例：店铺流水.xlsx（21 行，含问题示例）")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
