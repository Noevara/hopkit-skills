"""亚马逊店铺经营报表：读店铺日报（日期、SKU、曝光、点击、加购、订单、销售额、退款额、广告花费、
BuyBox 占比、库存、FBA 费用、成本），算 CTR、转化率、ACOS、ROAS、退款率、BuyBox 均值、库存周转天数、
毛利和毛利率，按日、按周、按月、按 SKU 汇总；查曝光为 0 有点击、转化率超 100%、退款超销售额、
库存为负、日期缺失或重复、ACOS 超 100%、成本缺失。
出店铺经营表、异常清单、汇总三份 Excel。全部在本机算，不联网、不调模型。"""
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

STOCK_DAYS = 30            # 库存周转按最近多少天算日均销量

# ---------- 表头 ----------

ALIASES = {
    "date": ("日期", "日", "统计日期", "报告日期", "日期时间", "时间", "data日期"),
    "sku": ("sku", "sku编码", "商品sku", "子sku", "msku", "商品编码", "产品编码", "货号",
            "asin", "型号", "产品",
            ),
    "imp": ("曝光", "曝光量", "展现", "展现量", "曝光次数", "曝光数", "impressions"),
    "clicks": ("点击", "点击量", "点击数", "clicks"),
    "addcart": ("加购", "加购数", "加购量", "加购次数", "加入购物车", "购物车加购"),
    "orders": ("订单", "订单数", "订单量", "销量", "成交单量", "已订购商品数", "units"),
    "sales": ("销售额", "销售金额", "营业额", "销售收入", "gmv", "订单销售额", "销售额元", "销售总额"),
    "refund": ("退款额", "退款", "退款金额", "退货金额", "退款额元", "退款总额"),
    "ad": ("广告花费", "广告费", "广告支出", "广告投入", "广告费用", "spend", "广告花费元", "广告"),
    "buybox": ("buybox占比", "buybox", "购物车占比", "黄金购物车占比", "购买按钮赢得率", "buybox占比%"),
    "stock": ("库存", "库存量", "库存数量", "可用库存", "可售库存", "fba库存", "库存数"),
    "fba": ("fba费用", "fba费", "配送费", "亚马逊配送费", "fba配送费", "亚马逊物流费用", "物流费用"),
    "cost": ("成本", "商品成本", "采购成本", "总成本", "货值", "成本元", "产品成本"),
}
ORDER = ["date", "sku", "imp", "clicks", "addcart", "orders", "sales", "refund",
         "ad", "buybox", "stock", "fba", "cost"]
CNAME = {"date": "日期", "sku": "SKU", "imp": "曝光", "clicks": "点击", "addcart": "加购",
         "orders": "订单", "sales": "销售额", "refund": "退款额", "ad": "广告花费",
         "buybox": "BuyBox占比", "stock": "库存", "fba": "FBA费用", "cost": "成本"}
SUMS = ("imp", "clicks", "addcart", "orders", "sales", "refund", "ad", "fba", "cost")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)
NUM_STRIP = re.compile(r"[^0-9.\-+]")

DISCLAIM = ("店铺经营表只按日报里的数算：比率都用合计重算（不是逐日比率的平均），BuyBox 是算术平均，"
            "库存周转按最近 30 天的订单数折日均；广告归因、退货跨期以亚马逊后台口径为准。")


# ---------- 归一化 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"\s+", "", s)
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


def score_cols(cols):
    if "date" not in cols or "sku" not in cols:
        return -1
    return len(cols) + (2 if "sales" in cols else 0) + (2 if "clicks" in cols else 0)


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, ALIASES, ORDER)
        sc = score_cols(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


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


# ---------- 日期、数字 ----------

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


def parse_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return Decimal(v)
    if isinstance(v, float):
        if v != v or v in (float("inf"), float("-inf")):
            return None
        return Decimal(str(v))
    s = str(v).strip()
    if not s:
        return None
    s2 = NUM_STRIP.sub("", s)
    if not s2 or s2 in ("-", "+", ".", "-.", "+."):
        return None
    try:
        return Decimal(s2)
    except InvalidOperation:
        return None


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Decimal("0.01"), ROUND_HALF_UP)


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def cnt(x):
    if x is None:
        return "—"
    return f"{int(x):,}" if x == x.to_integral_value() else f"{x.normalize():,}"


def pct(x):
    return "—" if x is None else f"{x * 100:.2f}%"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def div(a, b):
    if a is None or b is None or b == 0:
        return None
    return a / b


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
        sku = str(g("sku") or "").strip()
        if sku.startswith(("合计", "小计", "总计", "本页合计", "汇总")):
            continue
        if not sku and not str(g("date") or "").strip():
            continue
        rec = {"row": i + 1, "date": parse_date(g("date")), "sku": sku,
               "raw_date": str(g("date") or "").strip()}
        for f in SUMS + ("stock", "buybox"):
            rec[f] = parse_num(g(f))
        out.append(rec)
    return out


# ---------- 指标 ----------

def metrics(d):
    imp, clicks = d.get("imp"), d.get("clicks")
    orders, sales, refund, ad = d.get("orders"), d.get("sales"), d.get("refund"), d.get("ad")
    fba = d.get("fba")
    cost = d.get("cost")
    cost0 = cost if cost is not None else Decimal(0)
    profit = None
    if sales is not None:
        profit = sales - (refund or Decimal(0)) - (ad or Decimal(0)) - (fba or Decimal(0)) - cost0
    return {
        "ctr": div(clicks, imp),
        "cvr": div(orders, clicks),
        "acos": div(ad, sales),
        "roas": div(sales, ad),
        "refund_rate": div(refund, sales),
        "profit": profit,
        "margin": div(profit, sales),
        "cost_missing": cost is None,
    }


def blank():
    d = {f: None for f in SUMS + ("stock", "buybox")}
    d["n"] = 0
    return d


def add_row(g, r):
    g["n"] += 1
    for f in SUMS:
        if r.get(f) is not None:
            g[f] = (g[f] or Decimal(0)) + r[f]
    if r.get("buybox") is not None:
        bb = r["buybox"]
        g.setdefault("_bb", []).append(bb / 100 if bb > 1 else bb)
    if r.get("stock") is not None:
        g["_stk"] = r["stock"]
    return g


def finish(g):
    bb = g.pop("_bb", [])
    g["buybox"] = (sum(bb) / len(bb)) if bb else None
    g.pop("_stk", None)
    g.update(metrics(g))
    return g


def group_by(recs, keyfn):
    groups = {}
    for r in recs:
        k = keyfn(r)
        if k is None:
            continue
        groups.setdefault(k, blank())
        add_row(groups[k], r)
    return {k: finish(v) for k, v in groups.items()}


def week_label(d):
    iso = d.isocalendar()
    mon = d - timedelta(days=iso[2] - 1)
    return f"{iso[0]}-W{iso[1]:02d}", mon, mon + timedelta(days=6)


def analyze(recs):
    issues = []

    def issue(lv, row, who, what, fix):
        issues.append({"lv": lv, "row": row, "who": who, "what": what, "fix": fix})

    good, seen = [], {}
    for r in recs:
        if not r["sku"]:
            issue("✘", r["row"], f"第 {r['row']} 行", "缺 SKU", "补上 SKU：按日、按 SKU 汇总都靠它")
            r["status"] = "缺 SKU"
            continue
        if r["date"] is None:
            issue("✘", r["row"], r["sku"], f"日期认不出或为空：{r['raw_date'] or '（空）'}",
                  "改成 2026-11-05、2026/11/5、2026年11月5日、20261105 或 Excel 日期；"
                  "日期认不出的行不计入任何汇总")
            r["status"] = "缺日期"
            continue
        k = (r["date"], r["sku"])
        if k in seen:
            first = seen[k]
            issue("✘", r["row"], r["sku"],
                  f"日期重复：{r['date'].isoformat()} 这个 SKU 第 {first['row']} 行已经有了",
                  "同一 SKU 同一天只留一行（多个活动的数据先加总）；重复行已排除，不然金额会算两遍")
            r["status"] = "日期重复"
            continue
        seen[k] = r
        r["status"] = "正常"
        good.append(r)

    for r in good:
        imp, clicks = r["imp"], r["clicks"]
        orders, sales, refund, ad = r["orders"], r["sales"], r["refund"], r["ad"]
        cost, stock = r["cost"], r["stock"]
        if imp is not None and clicks is not None:
            if imp == 0 and clicks > 0:
                issue("✘", r["row"], r["sku"],
                      f"曝光为 0 却有 {cnt(clicks)} 次点击",
                      "曝光和点击不是一个口径（可能是广告位拆开抓的）；按后台同一天同 SKU 的数重填")
            elif imp > 0 and clicks > imp:
                issue("✘", r["row"], r["sku"],
                      f"点击 {cnt(clicks)} 超过曝光 {cnt(imp)}",
                      "点击不可能多于曝光；核对是不是把「加购」或「订单」填到点击列了")
            if imp == 0 and clicks == 0:
                issue("⚠", r["row"], r["sku"], "曝光和点击都是 0",
                      "确认这天是不是没在售 / 断货；长期为 0 的 SKU 要考虑清库")
        if clicks and orders is not None and orders > clicks:
            issue("✘", r["row"], r["sku"],
                  f"转化率 {pct(div(orders, clicks))}：订单 {cnt(orders)} 多于点击 {cnt(clicks)}",
                  "一个点击最多一单（多件算一单）；多半是订单列填成了件数或销量，核对后重填")
        if sales is not None and refund is not None and refund > sales:
            issue("⚠", r["row"], r["sku"],
                  f"退款 {money(refund)} 超过销售额 {money(sales)}",
                  "退款一般是前几天的单跨期退回；如果确实如此在备注说明，否则核对退款列是不是填成了累计")
        if stock is not None and stock < 0:
            issue("✘", r["row"], r["sku"], f"库存是 {cnt(stock)}，不能为负",
                  "负库存说明超卖或库存同步延迟；按后台可售库存改，同步问题找运营")
        if cost is None:
            issue("⚠", r["row"], r["sku"], "成本缺失",
                  "成本空着毛利会偏高（按 0 算）；补上单件成本 × 件数，或整行成本")
        if sales is not None and ad is not None and sales == 0 and ad > 0:
            issue("⚠", r["row"], r["sku"], f"销售额为 0 却有广告花费 {money(ad)}",
                  "ACOS 算不出来；确认是零单还是销售额漏填")
        m = metrics(r)
        if m["acos"] is not None and m["acos"] > 1:
            issue("⚠", r["row"], r["sku"],
                  f"ACOS {pct(m['acos'])} 超过 100%：广告花 {money(ad)}，卖 {money(sales)}",
                  "广告花的比卖的多；查关键词出价和否定词，或先降预算")
        if m["margin"] is not None and m["margin"] < 0:
            issue("⚠", r["row"], r["sku"],
                  f"毛利 {money(m['profit'])}，毛利率 {pct(m['margin'])}，这天是亏的",
                  "看是广告超支、退款集中还是成本偏高；单日亏损可以接受，连续亏损要调价或停投")

    # 日期断档（按整个店铺的日历看）
    days = sorted({r["date"] for r in good})
    if days:
        gaps = []
        for a, b in zip(days, days[1:]):
            if (b - a).days > 1:
                gaps.append((a, b, (b - a).days - 1))
        if gaps:
            total_gap = sum(g[2] for g in gaps)
            desc = "、".join(f"{a.isoformat()} 到 {b.isoformat()} 缺 {n} 天" for a, b, n in gaps[:3])
            issue("⚠", None, "日期",
                  f"日期不连续：{desc}" + (f"（共缺 {total_gap} 天）" if len(gaps) > 3 else ""),
                  "缺的日子是没数据还是没导出？按周、按月汇总会把缺的天数摊平，看趋势时要注意")

    # SKU 维度：库存周转
    sku_rows = {}
    for r in good:
        sku_rows.setdefault(r["sku"], []).append(r)
    max_day = max(days) if days else None
    by_sku = {}
    for sku, rs in sku_rows.items():
        g = blank()
        for r in rs:
            add_row(g, r)
        last = max(rs, key=lambda x: x["date"])
        stock = last["stock"] if last["stock"] is not None else next(
            (x["stock"] for x in sorted(rs, key=lambda x: x["date"], reverse=True)
             if x["stock"] is not None), None)
        start = max_day - timedelta(days=STOCK_DAYS - 1) if max_day else None
        sold = sum((r["orders"] for r in rs
                    if start and r["date"] >= start and r["orders"] is not None), Decimal(0))
        finish(g)
        g["stock_last"] = stock
        g["sold30"] = sold if start else None
        g["daily"] = (sold / Decimal(STOCK_DAYS)) if start else None
        g["turn"] = (stock / g["daily"]) if (stock is not None and g["daily"]) else None
        g["turn_note"] = ""
        if stock is None:
            g["turn_note"] = "库存没填"
        elif not g["daily"]:
            g["turn_note"] = "近 30 天没销量"
        elif g["turn"] is not None and g["turn"] > 90:
            g["turn_note"] = "周转超过 90 天，压货"
            issue("⚠", None, sku,
                  f"库存周转 {g['turn']:.0f} 天（库存 {cnt(stock)}，近 30 天卖 {cnt(sold)}）",
                  "超过 90 天就算压货：算算仓储费和长期仓储附加费，考虑清货或停补")
        by_sku[sku] = g

    total = blank()
    for r in good:
        add_row(total, r)
    finish(total)
    total["n"] = len(good)
    total["stock"] = sum((g["stock_last"] for g in by_sku.values() if g["stock_last"] is not None),
                         Decimal(0)) if any(g["stock_last"] is not None for g in by_sku.values()) else None

    daily = group_by(good, lambda r: r["date"])
    weekly = group_by(good, lambda r: week_label(r["date"])[0])
    monthly = group_by(good, lambda r: r["date"].strftime("%Y-%m"))

    for k, g in weekly.items():
        d0 = min(r["date"] for r in good if week_label(r["date"])[0] == k)
        lab = week_label(d0)
        g["span"] = f"{lab[1].isoformat()} ~ {lab[2].isoformat()}"

    order = {"✘": 0, "⚠": 1, "·": 2}
    issues.sort(key=lambda p: (order.get(p["lv"], 3), p["row"] or 0))
    return {"recs": recs, "good": good, "issues": issues, "total": total,
            "by_day": daily, "by_week": weekly, "by_month": monthly, "by_sku": by_sku,
            "days": days, "max_day": max_day,
            "skipped": len(recs) - len(good)}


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
        print("  ".join(pad(v, widths[i]) for i, v in enumerate(r)))


def print_issues(res, limit=15):
    for p in res["issues"][:limit]:
        where = f"第 {p['row']} 行" if p["row"] else ""
        print(f"  {p['lv']} {where}　{p['who']}：{p['what']}")
    rest = len(res["issues"]) - limit
    if rest > 0:
        print(f"  （还有 {rest} 条，见「异常清单」）")
    if not res["issues"]:
        print("  没发现问题。")


def print_overview(t, title="店铺总览"):
    print(f"\n{title}")
    print(f"  曝光 {cnt(t['imp'])}　点击 {cnt(t['clicks'])}　加购 {cnt(t['addcart'])}　订单 {cnt(t['orders'])}")
    print(f"  销售额 {money(t['sales'])}　退款 {money(t['refund'])}　广告 {money(t['ad'])}　"
          f"FBA {money(t['fba'])}　成本 {money(t['cost'])}")
    print(f"  CTR {pct(t['ctr'])}　转化率 {pct(t['cvr'])}　ACOS {pct(t['acos'])}　"
          f"ROAS {'—' if t['roas'] is None else format(t['roas'], '.2f')}")
    print(f"  退款率 {pct(t['refund_rate'])}　BuyBox 均值 {pct(t['buybox'])}　"
          f"毛利 {money(t['profit'])}　毛利率 {pct(t['margin'])}")


# ---------- Excel ----------

def _head(ws, row, head, fill, border, center, bold=True):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=bold)
        c.fill = fill
        c.alignment = center
        c.border = border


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
        "font": Font,
    }


PCT_COLS = ("CTR", "转化率", "ACOS", "退款率", "BuyBox均值", "毛利率")
INT_COLS = ("曝光", "点击", "加购", "订单", "库存", "最新库存", "近30天销量", "有数天数")
MONEY_COLS = ("销售额", "退款额", "广告花费", "FBA费用", "成本", "毛利", "日均销量")


def col_fmt(name):
    if name in PCT_COLS:
        return "0.00%"
    if name == "ROAS":
        return "0.00"
    if name in INT_COLS:
        return "#,##0"
    if name in MONEY_COLS:
        return "#,##0.00"
    if name == "库存周转天数":
        return "#,##0.0"
    if name == "日期":
        return "yyyy-mm-dd"
    return "General"


def _write_group(ws, start, rows, st, keyname="日期", with_span=False):
    names = [keyname] + (["起止日期"] if with_span else []) + [CNAME[f] for f in SUMS] + \
            ["BuyBox均值", "CTR", "转化率", "ACOS", "ROAS", "退款率", "毛利", "毛利率"]
    for i, (k, g) in enumerate(rows, start):
        vals = [k]
        if with_span:
            vals.append(g.get("span", ""))
        vals += [float(g[f]) if g[f] is not None else None for f in SUMS]
        vals += [float(g["buybox"]) if g["buybox"] is not None else None,
                 float(g["ctr"]) if g["ctr"] is not None else None,
                 float(g["cvr"]) if g["cvr"] is not None else None,
                 float(g["acos"]) if g["acos"] is not None else None,
                 float(g["roas"]) if g["roas"] is not None else None,
                 float(g["refund_rate"]) if g["refund_rate"] is not None else None,
                 float(g["profit"]) if g["profit"] is not None else None,
                 float(g["margin"]) if g["margin"] is not None else None]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.border = st["box"]
            c.number_format = col_fmt(names[j - 1])
        if g["margin"] is not None and g["margin"] < 0:
            ws.cell(i, len(vals)).fill = st["red"]
    return start + len(rows)


def build_report(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    st = _style()
    wb = Workbook()
    ws = wb.active
    ws.title = "日报"
    head = ["日期"] + [CNAME[f] for f in SUMS] + ["BuyBox均值", "CTR", "转化率", "ACOS",
                                                  "ROAS", "退款率", "毛利", "毛利率"]
    ws["A1"] = "店铺经营表（日报）"
    ws["A1"].font = st["font"](bold=True, size=12)
    _head(ws, 3, head, st["head"], st["box"], st["center"])
    rows = sorted(res["by_day"].items())
    _write_group(ws, 4, rows, st, keyname="日期")

    for name, data, keyname, span in (
            ("周报", sorted(res["by_week"].items()), "周次", True),
            ("月报", sorted(res["by_month"].items()), "月份", False)):
        w = wb.create_sheet(name)
        h = [keyname] + (["起止日期"] if span else []) + [CNAME[f] for f in SUMS] + \
            ["BuyBox均值", "CTR", "转化率", "ACOS", "ROAS", "退款率", "毛利", "毛利率"]
        w[f"A1"] = f"店铺经营表（{name}）"
        w["A1"].font = st["font"](bold=True, size=12)
        _head(w, 3, h, st["head"], st["box"], st["center"])
        _write_group(w, 4, data, st, keyname=keyname, with_span=span)

    w = wb.create_sheet("SKU")
    h = ["SKU", "有数天数", "曝光", "点击", "订单", "销售额", "退款额", "广告花费", "FBA费用",
         "成本", "CTR", "转化率", "ACOS", "ROAS", "退款率", "BuyBox均值", "毛利", "毛利率",
         "最新库存", "近30天销量", "日均销量", "库存周转天数", "备注"]
    w["A1"] = "店铺经营表（SKU）"
    w["A1"].font = st["font"](bold=True, size=12)
    _head(w, 3, h, st["head"], st["box"], st["center"])
    for i, (sku, g) in enumerate(sorted(res["by_sku"].items(), key=lambda x: -(x[1]["sales"] or 0)), 4):
        vals = [sku, g["n"]]
        vals += [float(g[f]) if g[f] is not None else None for f in
                 ("imp", "clicks", "orders", "sales", "refund", "ad", "fba", "cost")]
        vals += [float(g["ctr"]) if g["ctr"] is not None else None,
                 float(g["cvr"]) if g["cvr"] is not None else None,
                 float(g["acos"]) if g["acos"] is not None else None,
                 float(g["roas"]) if g["roas"] is not None else None,
                 float(g["refund_rate"]) if g["refund_rate"] is not None else None,
                 float(g["buybox"]) if g["buybox"] is not None else None,
                 float(g["profit"]) if g["profit"] is not None else None,
                 float(g["margin"]) if g["margin"] is not None else None,
                 float(g["stock_last"]) if g["stock_last"] is not None else None,
                 float(g["sold30"]) if g["sold30"] is not None else None,
                 float(g["daily"]) if g["daily"] is not None else None,
                 round(float(g["turn"]), 2) if g["turn"] is not None else None,
                 g["turn_note"]]
        for j, v in enumerate(vals, 1):
            c = w.cell(i, j, v)
            c.border = st["box"]
            c.number_format = col_fmt(h[j - 1])
    ws_widths = {"A": 18, "B": 10}
    for j in range(1, len(h) + 1):
        w.column_dimensions[get_column_letter(j)].width = ws_widths.get(
            get_column_letter(j), 12)

    w = wb.create_sheet("口径说明")
    w["A1"] = "每个数怎么来的"
    w["A1"].font = st["font"](bold=True, size=12)
    lines = [
        "CTR = 点击 ÷ 曝光；转化率 = 订单 ÷ 点击；ACOS = 广告花费 ÷ 销售额；ROAS = 销售额 ÷ 广告花费。",
        "退款率 = 退款额 ÷ 销售额；BuyBox 均值 = 有值行的算术平均；毛利 = 销售额 − 退款 − 广告 − FBA − 成本。",
        "毛利率 = 毛利 ÷ 销售额。汇总表里的比率都用合计重算，不是把每天的比率再平均。",
        "库存周转天数 = 最新库存 ÷ (近 30 天订单数 ÷ 30)；近 30 天以数据最后一天往前推 30 个自然日。",
        "数据不满 30 天时，近 30 天销量按现有数据合计、仍除以 30，周转天数会偏高，只看趋势。",
        "成本缺失的行按 0 计，毛利会偏高；异常清单会逐条列出来。",
        "日期缺失或重复的行不计入任何汇总，异常清单里单列。",
        DISCLAIM,
    ]
    for i, t in enumerate(lines, 3):
        w.cell(i, 1, "· " + t).alignment = st["wrap"]
    w.column_dimensions["A"].width = 108
    wb.save(str(out))


def build_issues(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    st = _style()
    wb = Workbook()
    ws = wb.active
    ws.title = "异常清单"
    ws["A1"] = "异常清单（✘ 必须改、⚠ 留意）"
    ws["A1"].font = st["font"](bold=True, size=13)
    ws["A2"] = meta["note"]
    ws["A2"].font = st["font"](size=9, italic=True)
    head = ["级别", "行号", "SKU / 对象", "什么问题", "怎么改"]
    _head(ws, 4, head, st["head"], st["box"], st["center"])
    for i, p in enumerate(res["issues"], 5):
        for j, v in enumerate([p["lv"], p["row"] or "", p["who"], p["what"], p["fix"]], 1):
            c = ws.cell(i, j, v)
            c.border = st["box"]
            c.alignment = st["wrap"]
        ws.cell(i, 1).alignment = st["center"]
        ws.cell(i, 1).fill = st["red"] if p["lv"] == "✘" else st["yellow"]
    for j, w in enumerate([6, 8, 20, 58, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"

    ws2 = wb.create_sheet("统计")
    _head(ws2, 2, ["级别", "含义", "条数"], st["head"], st["box"], st["center"])
    s = {"✘": 0, "⚠": 0, "·": 0}
    for p in res["issues"]:
        s[p["lv"]] = s.get(p["lv"], 0) + 1
    for i, (lv, mean) in enumerate((("✘", "必须改：数字自相矛盾，先改再用报表"),
                                    ("⚠", "留意：亏损、压货、缺成本，确认后处理"),
                                    ("·", "看一眼：可选字段缺失")), 3):
        for j, v in enumerate([lv, mean, s.get(lv, 0)], 1):
            c = ws2.cell(i, j, v)
            c.border = st["box"]
        ws2.cell(i, 1).fill = st["red"] if lv == "✘" else st["yellow"]
    for j, w in enumerate([8, 56, 8], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


def build_summary(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    st = _style()
    t = res["total"]
    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws["A1"] = "店铺经营汇总"
    ws["A1"].font = st["font"](bold=True, size=13)

    def kv(r, k, v, note=""):
        a = ws.cell(r, 1, k)
        a.font = st["font"](bold=True)
        b = ws.cell(r, 2, v)
        c = ws.cell(r, 3, note)
        c.alignment = st["wrap"]
        return r + 1

    r = 3
    r = kv(r, "数据来源", meta["source"])
    r = kv(r, "覆盖日期", f"{res['days'][0].isoformat()} ~ {res['days'][-1].isoformat()}"
           if res["days"] else "—", f"共 {len(res['days'])} 天")
    r = kv(r, "SKU 数", len(res["by_sku"]), f"记录 {len(res['good'])} 行"
           + (f"，另有 {res['skipped']} 行未计入" if res["skipped"] else ""))
    r += 1
    r = kv(r, "曝光", cnt(t["imp"]))
    r = kv(r, "点击", cnt(t["clicks"]), f"CTR {pct(t['ctr'])}")
    r = kv(r, "加购", cnt(t["addcart"]))
    r = kv(r, "订单", cnt(t["orders"]), f"转化率 {pct(t['cvr'])}")
    r = kv(r, "销售额", money(t["sales"]))
    r = kv(r, "退款额", money(t["refund"]), f"退款率 {pct(t['refund_rate'])}")
    r = kv(r, "广告花费", money(t["ad"]), f"ACOS {pct(t['acos'])}，ROAS "
           + ("—" if t["roas"] is None else f"{t['roas']:.2f}"))
    r = kv(r, "FBA 费用", money(t["fba"]))
    r = kv(r, "成本", money(t["cost"]))
    r = kv(r, "毛利", money(t["profit"]), f"毛利率 {pct(t['margin'])}")
    r = kv(r, "BuyBox 均值", pct(t["buybox"]), "有值行算术平均")
    r = kv(r, "库存合计", cnt(t["stock"]), "各 SKU 最后一天的库存相加")
    r += 1
    s = {"✘": 0, "⚠": 0, "·": 0}
    for p in res["issues"]:
        s[p["lv"]] = s.get(p["lv"], 0) + 1
    r = kv(r, "✘ 必须改", s.get("✘", 0))
    r = kv(r, "⚠ 留意", s.get("⚠", 0))
    r = kv(r, "结论", "数据自洽，可以看趋势" if not s.get("✘")
           else "先改 ✘ 的几行，日报、周报、月报的数才准")
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 40

    ws2 = wb.create_sheet("指标口径")
    _head(ws2, 2, ["指标", "算式", "说明"], st["head"], st["box"], st["center"])
    rows = [
        ("CTR", "点击 ÷ 曝光", "曝光为 0 时为 —，不是 0"),
        ("转化率", "订单 ÷ 点击", "超过 100% 说明订单、点击有一列填错"),
        ("ACOS", "广告花费 ÷ 销售额", "超过 100% 就是广告花得比卖得多"),
        ("ROAS", "销售额 ÷ 广告花费", "ACOS 的倒数；广告为 0 时为 —"),
        ("退款率", "退款额 ÷ 销售额", "跨期退款会让某天超过 100%"),
        ("BuyBox 均值", "有值行的算术平均", "不是按曝光加权，看趋势够用"),
        ("毛利", "销售额 − 退款 − 广告 − FBA − 成本", "成本缺失按 0 算，会偏高"),
        ("毛利率", "毛利 ÷ 销售额", "为负标红"),
        ("库存周转天数", "最新库存 ÷ (近 30 天订单数 ÷ 30)", "近 30 天以数据最后一天往前推"),
    ]
    for i, row in enumerate(rows, 3):
        for j, v in enumerate(row, 1):
            c = ws2.cell(i, j, v)
            c.border = st["box"]
            c.alignment = st["wrap"]
    for j, w in enumerate([18, 34, 44], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


# ---------- 命令 ----------

def load_rows(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_header(rows)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("没找到店铺日报：表头里要有「日期」「SKU」，"
                               "再加上销售额或点击；表头放在前几行，别合并单元格")
        name, rows = best[1]
    hrow, cols, sc = find_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到日报表头：需要「日期」「SKU」、销售额或点击；"
                           "表头放在前几行，别合并单元格")
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"「{name}」里只有表头，没有数据行；先跑 sample 看看表该怎么填")
    return f, name, rows, hrow, cols, recs


def cmd_report(a):
    f, sheet, rows, hrow, cols, recs = load_rows(a)
    res = analyze(recs)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "店铺经营表.xlsx")
    x2 = hk.new_path(out_dir / "异常清单.xlsx")
    x3 = hk.new_path(out_dir / "汇总.xlsx")
    meta = {
        "source": f"{f.name}（工作表「{sheet}」）",
        "note": (f"数据来源：{f.name}（工作表「{sheet}」）；比率按合计重算，"
                 "库存周转按最近 30 天订单数折日均。广告、退货口径以亚马逊后台为准。"),
    }
    build_report(x1, res, meta)
    build_issues(x2, res, meta)
    build_summary(x3, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(CNAME[r] for r in ORDER if r in cols))
    print(f"读到 {len(recs)} 行，计入 {len(res['good'])} 行，"
          f"{len(res['days'])} 天，{len(res['by_sku'])} 个 SKU")
    if res["days"]:
        print(f"日期范围：{res['days'][0].isoformat()} ~ {res['days'][-1].isoformat()}")

    print_overview(res["total"])
    print(f"\n按 SKU（销售额从高到低）")
    print_table(["SKU", "销售额", "订单", "CTR", "转化率", "ACOS", "退款率", "毛利", "毛利率", "周转天数"],
                [[sku, money(g["sales"]), cnt(g["orders"]), pct(g["ctr"]), pct(g["cvr"]),
                  pct(g["acos"]), pct(g["refund_rate"]), money(g["profit"]), pct(g["margin"]),
                  "—" if g["turn"] is None else f"{g['turn']:.0f} 天"]
                 for sku, g in sorted(res["by_sku"].items(), key=lambda x: -(x[1]["sales"] or 0))])
    print(f"\n按周（{len(res['by_week'])} 周）、按月（{len(res['by_month'])} 个月）、按日（{len(res['by_day'])} 天）")
    print(f"\n问题 {len(res['issues'])} 条（✘ 必须改、⚠ 留意）")
    print_issues(res)

    print("\n已生成：")
    print(f"  {x1}")
    print("    日报 / 周报 / 月报 / SKU + 口径说明")
    print(f"  {x2}")
    print("    异常清单 + 统计（✘ 必须改、⚠ 留意）")
    print(f"  {x3}")
    print("    总览（曝光→毛利全链条）+ 指标口径")
    print("\n同名文件不覆盖，会自动加 _2。")
    return 0


def _R(row, d, sku="B0CUP001", imp=None, clicks=None, addcart=None, orders=None,
       sales=None, refund=None, ad=None, buybox=None, stock=None, fba=None, cost=None):
    r = {"row": row, "date": d, "sku": sku, "raw_date": d.isoformat() if d else "",
         "imp": imp, "clicks": clicks, "addcart": addcart, "orders": orders, "sales": sales,
         "refund": refund, "ad": ad, "buybox": buybox, "stock": stock, "fba": fba, "cost": cost}
    return r


def cmd_check(a):
    if not a.file:
        print("内置例子自检（亚马逊店铺经营报表）")
        fails = []

        def ok(cond, msg):
            print(("  ✔ " if cond else "  ✘ ") + msg)
            if not cond:
                fails.append(msg)

        def has(res, needle):
            return any(needle in p["what"] for p in res["issues"])

        def dec(s):
            return Decimal(s)

        d1, d2 = date(2026, 11, 2), date(2026, 11, 3)

        print("\n例子 1：两天同一个 SKU，比率、毛利、周转手算")
        rows = [
            _R(4, d1, imp=dec("10000"), clicks=dec("500"), addcart=dec("60"), orders=dec("50"),
               sales=dec("5000"), refund=dec("250"), ad=dec("500"), buybox=dec("95"),
               stock=dec("600"), fba=dec("300"), cost=dec("2500")),
            _R(5, d2, imp=dec("8000"), clicks=dec("400"), addcart=dec("40"), orders=dec("40"),
               sales=dec("4000"), refund=dec("0"), ad=dec("400"), buybox=dec("90"),
               stock=dec("500"), fba=dec("240"), cost=dec("2000")),
        ]
        r = analyze(rows)
        t = r["total"]
        ok(t["imp"] == 18000 and t["clicks"] == 900 and t["orders"] == 90,
           f"合计：曝光 18000、点击 900、订单 90（实际 {t['imp']}/{t['clicks']}/{t['orders']}）")
        ok(abs(float(t["ctr"]) - 0.05) < 1e-9, f"CTR = 900 ÷ 18000 = {pct(t['ctr'])}（应 5.00%）")
        ok(abs(float(t["cvr"]) - 0.10) < 1e-9, f"转化率 = 90 ÷ 900 = {pct(t['cvr'])}（应 10.00%）")
        ok(abs(float(t["acos"]) - 0.10) < 1e-9, f"ACOS = 900 ÷ 9000 = {pct(t['acos'])}（应 10.00%）")
        ok(abs(float(t["roas"]) - 10) < 1e-9, f"ROAS = 9000 ÷ 900 = {t['roas']:.2f}（应 10.00）")
        ok(abs(float(t["refund_rate"]) - 250 / 9000) < 1e-9,
           f"退款率 = 250 ÷ 9000 = {pct(t['refund_rate'])}（应 2.78%）")
        ok(abs(float(t["buybox"]) - 0.925) < 1e-9,
           f"BuyBox 均值 = (95 + 90) ÷ 2 = {pct(t['buybox'])}（应 92.50%）")
        ok(t["profit"] == 2810, f"毛利 = 9000 − 250 − 900 − 540 − 4500 = {money(t['profit'])}（应 2,810.00）")
        ok(abs(float(t["margin"]) - 2810 / 9000) < 1e-9,
           f"毛利率 = 2810 ÷ 9000 = {pct(t['margin'])}（应 31.22%）")
        g = r["by_sku"]["B0CUP001"]
        ok(g["stock_last"] == 500, "最新库存取最后一天 500")
        ok(g["sold30"] == 90, "近 30 天销量 = 90")
        ok(abs(float(g["turn"]) - 500 / 3) < 1e-6,
           f"库存周转 = 500 ÷ (90 ÷ 30) = {g['turn']:.2f} 天（应 166.67）")
        ok(len(r["by_day"]) == 2, "按日汇总 2 组")

        print("\n例子 2：按周、按月汇总")
        w1, w2 = date(2026, 11, 2), date(2026, 11, 9)
        r2 = analyze([_R(4, w1, imp=dec("1000"), clicks=dec("50"), orders=dec("5"),
                        sales=dec("500"), refund=dec("0"), ad=dec("50"), fba=dec("20"), cost=dec("200")),
                      _R(5, w2, imp=dec("2000"), clicks=dec("100"), orders=dec("10"),
                        sales=dec("1000"), refund=dec("0"), ad=dec("100"), fba=dec("40"), cost=dec("400"))])
        ok(list(r2["by_week"]) == ["2026-W45", "2026-W46"],
           f"两个周一分开算两个 ISO 周：{list(r2['by_week'])}")
        ok(list(r2["by_month"]) == ["2026-11"], "同一个月合成一组")
        ok(r2["by_month"]["2026-11"]["sales"] == 1500, "月销售额 = 500 + 1000 = 1,500")
        ok(abs(float(r2["by_month"]["2026-11"]["cvr"]) - 0.10) < 1e-9,
           "月转化率按合计重算 = 15 ÷ 150 = 10.00%（不是 10% 和 10% 再平均碰巧一样）")

        print("\n例子 3：曝光为 0 有点击")
        r3 = analyze([_R(4, d1, imp=dec("0"), clicks=dec("12"), orders=dec("1"),
                         sales=dec("100"), refund=dec("0"), ad=dec("10"), fba=dec("5"), cost=dec("50"))])
        ok(has(r3, "曝光为 0 却有"), "曝光 0、点击 12 → 报 ✘")

        print("\n例子 4：转化率超过 100%")
        r4 = analyze([_R(4, d1, imp=dec("1000"), clicks=dec("20"), orders=dec("30"),
                         sales=dec("300"), refund=dec("0"), ad=dec("30"), fba=dec("10"), cost=dec("150"))])
        ok(has(r4, "转化为") or has(r4, "转化率 150.00%"), "订单 30 > 点击 20 → 报 ✘ 转化率 150%")

        print("\n例子 5：退款超过销售额")
        r5 = analyze([_R(4, d1, imp=dec("1000"), clicks=dec("50"), orders=dec("5"),
                         sales=dec("500"), refund=dec("600"), ad=dec("50"), fba=dec("20"), cost=dec("200"))])
        ok(has(r5, "退款"), "退款 600 > 销售额 500 → 报 ⚠")

        print("\n例子 6：库存为负")
        r6 = analyze([_R(4, d1, imp=dec("1000"), clicks=dec("50"), orders=dec("5"),
                         sales=dec("500"), refund=dec("0"), ad=dec("50"), stock=dec("-5"),
                         fba=dec("20"), cost=dec("200"))])
        ok(has(r6, "不能为负"), "库存 -5 → 报 ✘")

        print("\n例子 7：ACOS 超过 100%")
        r7 = analyze([_R(4, d1, imp=dec("1000"), clicks=dec("50"), orders=dec("5"),
                         sales=dec("500"), refund=dec("0"), ad=dec("600"), fba=dec("20"), cost=dec("200"))])
        ok(has(r7, "ACOS 120.00%") or has(r7, "超过 100%"), "广告 600 卖 500 → ACOS 120%，报 ⚠")

        print("\n例子 8：成本缺失")
        r8 = analyze([_R(4, d1, imp=dec("1000"), clicks=dec("50"), orders=dec("5"),
                         sales=dec("500"), refund=dec("0"), ad=dec("50"), fba=dec("20"))])
        ok(has(r8, "成本缺失"), "成本空着 → 报 ⚠，毛利按成本 0 算")
        ok(r8["total"]["profit"] == 430, f"毛利 = 500 − 0 − 50 − 20 − 0 = {money(r8['total']['profit'])}")

        print("\n例子 9：日期缺失、日期重复")
        r9 = analyze([_R(4, None, imp=dec("1000"), clicks=dec("10"), sales=dec("100")),
                      _R(5, d1, imp=dec("1000"), clicks=dec("10"), sales=dec("100")),
                      _R(6, d1, imp=dec("1000"), clicks=dec("10"), sales=dec("100"))])
        ok(has(r9, "日期认不出或为空"), "日期空着 → 报 ✘")
        ok(has(r9, "日期重复"), "同日同 SKU 第二行 → 报 ✘ 日期重复")
        ok(len(r9["good"]) == 1 and r9["by_day"][d1]["sales"] == 100,
           "重复行不计入，当天销售额只算 100")
        ok(r9["skipped"] == 2, "未计入 2 行")

        print("\n例子 10：日期断档")
        r10 = analyze([_R(4, date(2026, 11, 1), imp=dec("100"), clicks=dec("10"), sales=dec("100")),
                       _R(5, date(2026, 11, 5), imp=dec("100"), clicks=dec("10"), sales=dec("100"))])
        ok(has(r10, "日期不连续"), "11-01 到 11-05 缺 3 天 → 报 ⚠")

        print("\n例子 11：点击超过曝光")
        r11 = analyze([_R(4, d1, imp=dec("100"), clicks=dec("150"), orders=dec("5"),
                          sales=dec("500"), refund=dec("0"), ad=dec("50"), fba=dec("20"),
                          cost=dec("200"))])
        ok(has(r11, "超过曝光"), "点击 150 > 曝光 100 → 报 ✘")

        print("\n例子 12：亏损、压货")
        r12 = analyze([_R(4, d1, imp=dec("1000"), clicks=dec("50"), orders=dec("5"),
                          sales=dec("500"), refund=dec("0"), ad=dec("50"), stock=dec("3000"),
                          fba=dec("20"), cost=dec("600"))])
        ok(has(r12, "这天是亏的"), "成本 600 + 广告 50 + FBA 20 > 500 → 报毛利为负")
        ok(has(r12, "库存周转"), "库存 3000、近 30 天卖 5 → 周转 18000 天，报压货")

        print()
        if fails:
            print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
            return 1
        print("自检全部通过：CTR、转化率、ACOS、ROAS、退款率、BuyBox 均值、毛利、毛利率、库存周转、"
              "周月汇总、曝光0有点击、转化率超100%、退款超销售额、库存为负、ACOS超100%、成本缺失、"
              "日期缺失重复、断档、亏损压货都对。")
        return 0

    f, sheet, rows, hrow, cols, recs = load_rows(a)
    res = analyze(recs)
    print(f"检查 {f.name}（工作表「{sheet}」）：{len(res['good'])} 行、{len(res['days'])} 天、"
          f"{len(res['by_sku'])} 个 SKU\n")
    print_issues(res, limit=40)
    bad = sum(1 for p in res["issues"] if p["lv"] == "✘")
    warn = sum(1 for p in res["issues"] if p["lv"] == "⚠")
    print()
    if bad:
        print(f"结论：{bad} 处必须改（打 ✘ 的），{warn} 处留意；改完再跑 report 出经营表。")
        return 2
    if warn:
        print(f"结论：能出经营表，但有 {warn} 处建议先看一眼。")
        return 0
    print("结论：没问题，可以 report。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    base = parse_date(a.date_from) or date.today()
    d0 = date(base.year, base.month, 1)
    out = Path(a.out).expanduser() if a.out else Path.cwd() / "店铺日报.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "店铺日报.xlsx"
    out = hk.new_path(out)

    rows = []
    for i in range(15):
        day = d0 + timedelta(days=i)
        # SKU A：保温杯，稳定出单
        rows.append((day, "B0CUP001",
                     10000, 500, 60, 50, 5000, 250, 500, 95,
                     800 - i * 20, 300, 2500, ""))
        # SKU B：台灯，量小、广告占比高
        rows.append((day, "B0LAMP02",
                     4000, 160, 25, 12, 1200, 60, 180, 88,
                     300 - i * 12, 96, 600, ""))

    def fix(day_off, sku, **kw):
        for i, r in enumerate(rows):
            if r[0] == d0 + timedelta(days=day_off) and r[1] == sku:
                rows[i] = list(r)
                for k, v in kw.items():
                    rows[i][{"imp": 2, "clicks": 3, "addcart": 4, "orders": 5, "sales": 6,
                             "refund": 7, "ad": 8, "buybox": 9, "stock": 10, "fba": 11,
                             "cost": 12, "note": 13}[k]] = v
                rows[i] = tuple(rows[i])
                return
        raise AssertionError("sample row not found")

    # 预埋问题
    fix(4, "B0CUP001", imp=0, clicks=12, addcart=3, orders=2, sales=200, refund=10,
        ad=50, stock=720, fba=12, cost=100,
        note="故意留问题：曝光 0 却有点击 12")
    fix(6, "B0LAMP02", orders=30, clicks=20, sales=3000, refund=60, ad=450, stock=216,
        fba=240, cost=1500, note="故意留问题：订单 30 > 点击 20，转化率 150%")
    fix(8, "B0CUP001", sales=500, refund=600, ad=50, stock=640, fba=30, cost=250,
        note="故意留问题：退款 600 > 销售额 500")
    fix(11, "B0LAMP02", stock=-5, note="故意留问题：库存 -5")
    fix(12, "B0LAMP02", ad=600, sales=500, orders=5, clicks=80, refund=25, fba=40,
        cost=250, stock=156, note="故意留问题：ACOS 120%（广告 600 卖 500）")
    fix(13, "B0CUP001", cost=None, note="故意留问题：成本空着，毛利偏高")
    # 同日同 SKU 重复
    dup = [r for r in rows if r[0] == d0 + timedelta(days=9) and r[1] == "B0CUP001"][0]
    rows.append(tuple(list(dup[:13]) + ["故意留问题：和第 20 行同日同 SKU 重复"]))
    # 日期空着
    rows.append((None, "B0LAMP02", 4000, 160, 25, 12, 1200, 60, 180, 88, 120, 96, 600,
                 "故意留问题：日期空着"))

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "店铺日报"
    ws["A1"] = "亚马逊店铺日报（示例，SKU、金额都是编的，不是真实店铺数据）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["日期", "SKU", "曝光", "点击", "加购", "订单", "销售额", "退款额",
            "广告花费", "BuyBox占比(%)", "库存", "FBA费用", "成本", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            if j in (3, 4, 5, 6, 11, 12, 13):
                c.number_format = "#,##0"
            if j in (7, 8, 9):
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 12, 10, 8, 8, 8, 12, 10, 10, 12, 9, 10, 10, 46], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些问题"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "2 个 SKU × 15 天，每天一行，共 30 行基础数据；下面几行是故意改坏的。",
        "SKU A（B0CUP001 保温杯）：每天曝光 10000、点击 500、订单 50、销售额 5000、广告 500。",
        "SKU B（B0LAMP02 台灯）：每天曝光 4000、点击 160、订单 12、销售额 1200、广告 180。",
        "第 5 天 SKU A：曝光 0 却有点击 12 → 报 ✘。",
        "第 7 天 SKU B：订单 30 多于点击 20，转化率 150% → 报 ✘。",
        "第 9 天 SKU A：退款 600 超过销售额 500 → 报 ⚠。",
        "第 12 天 SKU B：库存 -5 → 报 ✘。",
        "第 13 天 SKU B：广告 600 卖 500，ACOS 120% → 报 ⚠。",
        "第 14 天 SKU A：成本空着 → 报 ⚠，毛利按成本 0 算。",
        "第 10 天 SKU A 有两行（同日同 SKU 重复）→ 报 ✘，重复行不计入。",
        "最后一行日期空着 → 报 ✘，不计入任何汇总。",
        "跑 report 店铺日报.xlsx 看经营表和异常清单；check 店铺日报.xlsx 只看问题。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 96

    wb.save(str(out))
    print(f"已存：{out}（32 行，其中 8 处预埋问题；日期从 {d0.isoformat()} 起 15 天）")
    print("故意留的：曝光0有点击、转化率150%、退款超销售额、库存负、ACOS 120%、成本缺失、"
          "同日同SKU重复、日期空着。")
    print("\n接着跑：report 店铺日报.xlsx")
    print("　　　　check 店铺日报.xlsx　（只看问题，不出文件）")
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
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="amz.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("report", help="出店铺经营表、异常清单、汇总三份 Excel")
    c.add_argument("file", help="店铺日报（xlsx/csv）")
    c.add_argument("--sheet", help="日报在 Excel 的第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="查转化率、退款、ACOS、库存、日期重复、曝光0有点击、成本缺失")
    c.add_argument("file", nargs="?", help="店铺日报（不给就自检内置例子）")
    c.add_argument("--sheet", help="日报在 Excel 的第几张表")

    c = s.add_parser("sample", help="造示例：2 个 SKU × 15 天 + 8 处预埋问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--date-from", help="示例日期按哪年哪月起排（默认今天所在月）")
    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
