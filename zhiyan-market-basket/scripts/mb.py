"""购物篮关联分析：读订单明细（订单号、商品、数量、金额、日期），先把同一订单同一商品的重复行合并成数量，
再算单品频次、商品对的支持度 / 置信度 / 提升度、三元组支持度，按最小支持度、最小置信度筛关联规则，
按提升度降序排；出购物篮分析 Excel（单品频次、关联规则、商品共现热力图、三元组、搭售建议）。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from itertools import combinations
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("购物篮只按订单明细里的「订单 + 商品」算：同一订单同一商品的多行会合并成一个商品，"
            "关联规则说明的是「常一起买」，不是「买了就一定买」，备货和陈列要结合毛利、库存和货架再定。")

DEFAULT_MIN_SUP = 0.05     # 最小支持度 5%
DEFAULT_MIN_CONF = 0.40    # 最小置信度 40%
MAX_HEAT = 30              # 共现热力图最多放多少个商品（多了看不清）

ALIASES = {
    "order": ("订单号", "订单编号", "订单单号", "单号", "交易号", "小票号", "销售单号", "销售订单号",
              "订单", "流水号", "购物单号"),
    "item": ("商品", "商品名称", "商品名", "品名", "产品", "产品名称", "货品", "单品", "sku",
             "商品编码", "货号", "物料", "物料名称"),
    "qty": ("数量", "件数", "购买数量", "销售数量", "订购数量", "销售量"),
    "price": ("单价", "售价", "零售价", "销售单价", "商品单价"),
    "amount": ("金额", "销售额", "小计", "实收金额", "应付金额", "价税合计", "交易金额", "成交金额", "合计金额"),
    "date": ("日期", "下单日期", "交易日期", "开票日期", "销售日期", "购买日期", "业务日期", "下单时间"),
}

ROLE_ORDER = ["order", "item", "qty", "price", "amount", "date"]
ROLE_NAME = {"order": "订单号", "item": "商品", "qty": "数量", "price": "单价",
             "amount": "金额", "date": "日期"}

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


def detect_columns(headers, aliases=None, order=None):
    aliases = aliases or ALIASES
    order = order or ROLE_ORDER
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


def score(cols):
    return (len(cols) + (6 if "order" in cols else 0) + (6 if "item" in cols else 0)
            + (2 if "amount" in cols else 0) + (1 if "qty" in cols else 0))


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        sc = score(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    """一次读进所有工作表，订单明细可能在文件的哪一张表里"""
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
    s = s.replace("元", "").replace("件", "").replace("个", "").replace("瓶", "").replace("盒", "")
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
    if x is None:
        return "—"
    return f"{x:,.0f}" if abs(x - round(x)) < 0.005 else f"{x:,.2f}"


def parse_rate(s, name):
    if s is None:
        return None
    t = str(s).strip()
    pct = t.endswith("%")
    v = to_num(t)
    if v is None:
        raise hk.UserError(f"{name} 要写成 0.2 或 20% 这样")
    if pct or v > 1.5:
        v = v / 100.0
    if v < 0 or v > 1:
        raise hk.UserError(f"{name} 应在 0 到 1 之间（写 0.2 或 20%）")
    return v


# ---------- 解析 ----------

def parse_lines(rows, hrow, cols):
    out, skipped = [], 0
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        order = str(g("order") or "").strip()
        item = str(g("item") or "").strip()
        if order in ("合计", "小计", "总计") or item in ("合计", "小计", "总计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        if not order or not item:
            skipped += 1
            continue
        qty = to_num(g("qty"))
        amt = to_num(g("amount"))
        price = to_num(g("price"))
        if amt is None and qty is not None and price is not None:
            amt = qty * price
        if price is None and amt is not None and qty:
            price = amt / qty
        out.append({
            "row": i + 1, "order": order, "item": item,
            "qty": 1.0 if qty is None else qty,
            "amount": 0.0 if amt is None else amt,
            "date": parse_date(g("date")),
        })
    return out, skipped


def merge_recs(recs):
    """同一订单同一商品的多行合并成一条：数量相加、金额相加，订单里只算一个商品"""
    baskets, dup = {}, 0
    for r in recs:
        b = baskets.setdefault(r["order"], {})
        cur = b.get(r["item"])
        if cur is None:
            cur = {"qty": 0.0, "amount": 0.0, "lines": 0, "date": r["date"]}
            b[r["item"]] = cur
        else:
            dup += 1
            if cur["date"] is None:
                cur["date"] = r["date"]
        cur["qty"] += r["qty"]
        cur["amount"] += r["amount"]
        cur["lines"] += 1
    return baskets, dup


# ---------- 计算 ----------

def analyze(recs, min_sup=DEFAULT_MIN_SUP, min_conf=DEFAULT_MIN_CONF):
    baskets, dup = merge_recs(recs)
    n = len(baskets)
    if n == 0:
        raise hk.UserError("一个订单也没读到：检查「订单号」和「商品」两列是不是空的")

    freq, qty_tot, amt_tot = {}, {}, {}
    sizes = {}
    for no, items in baskets.items():
        sizes[no] = len(items)
        for name, d in items.items():
            freq[name] = freq.get(name, 0) + 1
            qty_tot[name] = qty_tot.get(name, 0.0) + d["qty"]
            amt_tot[name] = amt_tot.get(name, 0.0) + d["amount"]

    pairs, triples = {}, {}
    for items in baskets.values():
        names = sorted(items)
        for combo in combinations(names, 2):
            pairs[combo] = pairs.get(combo, 0) + 1
        if len(names) >= 3:
            for combo in combinations(names, 3):
                triples[combo] = triples.get(combo, 0) + 1

    rules = []
    for (a, b), co in pairs.items():
        sup = co / n
        if sup + 1e-9 < min_sup:
            continue
        for x, y in ((a, b), (b, a)):
            conf = co / freq[x]
            lift = conf / (freq[y] / n)
            if conf + 1e-9 < min_conf:
                continue
            rules.append({
                "a": x, "b": y, "co": co, "support": sup, "conf": conf, "lift": lift,
                "na": freq[x], "nb": freq[y],
            })
    rules.sort(key=lambda r: (-round(r["lift"], 6), -round(r["support"], 6), -round(r["conf"], 6),
                              r["a"], r["b"]))

    trip_rows = []
    for combo, co in triples.items():
        sup = co / n
        if sup + 1e-9 < min_sup:
            continue
        pair_sup = [pairs.get(tuple(sorted(p)), 0) / n for p in combinations(combo, 2)]
        trip_rows.append({"combo": combo, "co": co, "support": sup,
                          "min_pair": min(pair_sup), "max_pair": max(pair_sup)})
    trip_rows.sort(key=lambda r: (-r["support"], -r["co"], r["combo"]))

    dates = [r["date"] for r in recs if r["date"] is not None]
    return {
        "n": n, "baskets": baskets, "freq": freq, "qty": qty_tot, "amt": amt_tot,
        "d0": min(dates) if dates else None, "d1": max(dates) if dates else None,
        "pairs": pairs, "triples": triples, "rules": rules, "trip_rows": trip_rows,
        "lines": len(recs), "dups": dup, "items": len(freq), "sizes": sizes,
        "min_sup": min_sup, "min_conf": min_conf,
    }


def bundle_suggestions(st):
    """每个商品取提升度最高的两条规则做搭售建议；提升度不到 1.05 的只说明各买各的，不推荐"""
    by_a = {}
    for r in st["rules"]:
        if r["lift"] >= 1.05:
            by_a.setdefault(r["a"], []).append(r)
    out = []
    for a in by_a:
        for i, r in enumerate(by_a[a][:2]):
            out.append({"type": "主推搭配" if i == 0 else "备选搭配", **r})
    out.sort(key=lambda r: (0 if r["type"] == "主推搭配" else 1,
                            -round(r["lift"], 6), -round(r["support"], 6), r["a"]))
    return out


def best_partner(st):
    best = {}
    for r in st["rules"]:
        if r["lift"] < 1.05:
            continue
        cur = best.get(r["a"])
        if cur is None or r["lift"] > cur["lift"]:
            best[r["a"]] = r
    return best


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

def write_xlsx(out, st, src, sheet):
    from openpyxl import Workbook
    from openpyxl.formatting.rule import ColorScaleRule
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    green = PatternFill("solid", fgColor="E2EFDA")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    red = PatternFill("solid", fgColor="FFC7CE")
    grey = PatternFill("solid", fgColor="EDEDED")

    def head_row(sh, row, head, widths):
        for j, h in enumerate(head, 1):
            c = sh.cell(row, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for j, w in enumerate(widths, 1):
            sh.column_dimensions[get_column_letter(j)].width = w

    wb = Workbook()

    # 1. 单品频次
    sh = wb.active
    sh.title = "单品频次"
    sh["A1"] = f"购物篮分析·单品频次（{st['n']} 张订单、{st['items']} 个商品）"
    sh["A1"].font = Font(bold=True, size=13)
    top_item = max(st["freq"], key=lambda k: st["freq"][k]) if st["freq"] else ""
    lines = [
        f"数据来源：{src}" + (f"（工作表「{sheet}」）" if sheet != "CSV" else "")
        + (f"　数据日期 {st['d0'].isoformat()} ~ {st['d1'].isoformat()}" if st["d0"] else ""),
        f"每单平均 {(sum(st['sizes'].values()) / st['n']):.2f} 个商品，"
        f"金额合计 {money(sum(st['amt'].values()))}；销量最好的单品：{top_item}（{st['freq'][top_item]} 单）",
        "出现订单数：这张商品出现在多少张订单里；出现率 = 出现订单数 ÷ 总订单数",
    ]
    for i, t in enumerate(lines, 2):
        sh.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["商品", "出现订单数", "出现率", "数量合计", "金额合计", "单均金额", "最常搭配", "搭配提升度"]
    head_row(sh, hrow, head, [24, 11, 9, 10, 12, 10, 24, 10])
    sh.freeze_panes = sh.cell(hrow + 1, 2)
    partner = best_partner(st)
    items = sorted(st["freq"], key=lambda k: (-st["freq"][k], k))
    for i, name in enumerate(items, hrow + 1):
        f = st["freq"][name]
        p = partner.get(name)
        vals = [name, f, f / st["n"], st["qty"][name], st["amt"][name],
                (st["amt"][name] / f) if f else None,
                (f"{p['b']}（{p['co']} 单）" if p else ""), (p["lift"] if p else None)]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j in (5, 6):
                c.number_format = "#,##0.00"
            elif j == 4:
                c.number_format = "#,##0.##"
            elif j == 3:
                c.number_format = "0.0%"
            elif j == 8:
                c.number_format = "0.00"
        if f >= st["n"] * 0.5:
            sh.cell(i, 2).fill = green

    # 2. 关联规则
    sh = wb.create_sheet("关联规则")
    sh["A1"] = f"关联规则（按提升度降序，共 {len(st['rules'])} 条）"
    sh["A1"].font = Font(bold=True, size=13)
    lines = [
        f"筛选条件：支持度 ≥ {st['min_sup'] * 100:.0f}%（至少 {max(2, int(st['min_sup'] * st['n'] + 0.999)):,} 单里同现）、"
        f"置信度 ≥ {st['min_conf'] * 100:.0f}%",
        "支持度 = 同现单数 ÷ 总单数；置信度 = 同现单数 ÷ 前项单数；提升度 = 置信度 ÷ 后项出现率",
        "提升度 > 1：比「后项自己出现的概率」更容易一起出现；= 1 基本各买各的；< 1 反而互相排斥",
    ]
    for i, t in enumerate(lines, 2):
        sh.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["#", "前项（买了）", "后项（常一起买）", "同现单数", "支持度", "置信度", "提升度",
            "前项单数", "后项单数", "解读"]
    head_row(sh, hrow, head, [5, 22, 22, 10, 9, 9, 9, 9, 9, 46])
    sh.freeze_panes = sh.cell(hrow + 1, 4)
    for i, r in enumerate(st["rules"], hrow + 1):
        vals = [i - hrow, r["a"], r["b"], r["co"], r["support"], r["conf"], r["lift"],
                r["na"], r["nb"],
                f"买 {r['a']} 的 {r['na']} 单里 {r['co']} 单也买了 {r['b']}"
                f"（{r['conf'] * 100:.0f}%），比全店平均高 {(r['lift'] - 1) * 100:.0f}%"]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j in (5, 6):
                c.number_format = "0.0%"
            elif j == 7:
                c.number_format = "0.00"
        if r["lift"] >= 1.5:
            sh.cell(i, 7).fill = green
        elif r["lift"] < 1:
            sh.cell(i, 7).fill = grey
        if r["support"] >= 0.2:
            sh.cell(i, 5).fill = green
    if not st["rules"]:
        sh.cell(hrow + 1, 1, "—")
        sh.cell(hrow + 1, 2, "没有达到门槛的规则：把 --min-support 或 --min-confidence 调低一点再看")

    # 3. 商品共现（热力图）
    sh = wb.create_sheet("商品共现")
    heat = items[:MAX_HEAT]
    sh["A1"] = "商品共现热力图（格子 = 两张订单里同时出现的单数，对角线 = 该商品出现的单数）"
    sh["A1"].font = Font(bold=True, size=13)
    sh.cell(2, 1, "颜色越深同现越多；空着的两件商品从没一起出现过。"
                  + (f"商品多于 {MAX_HEAT} 个，只画出现最多的 {MAX_HEAT} 个。" if len(items) > MAX_HEAT else ""))
    hrow = 3
    sh.cell(hrow, 1, "商品")
    for j, name in enumerate(heat, 2):
        c = sh.cell(hrow, j, name)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for j in range(1, len(heat) + 2):
        c = sh.cell(hrow, j)
        c.font = Font(bold=True)
        c.fill = head_fill
    sh.column_dimensions["A"].width = 20
    for j in range(2, len(heat) + 2):
        sh.column_dimensions[get_column_letter(j)].width = 11
    for i, ra in enumerate(heat, hrow + 1):
        c = sh.cell(i, 1, ra)
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="left")
        for j, rb in enumerate(heat, 2):
            if ra == rb:
                v = st["freq"][ra]
            else:
                v = st["pairs"].get(tuple(sorted((ra, rb))), 0)
            if v:
                sh.cell(i, j, v)
    if heat:
        rng = f"B{hrow + 1}:{get_column_letter(len(heat) + 1)}{hrow + len(heat)}"
        sh.conditional_formatting.add(rng, ColorScaleRule(
            start_type="min", start_color="FFFFFF", mid_type="percentile", mid_value=50,
            mid_color="FFD9D9", end_type="max", end_color="F8696B"))
    sh.freeze_panes = sh.cell(hrow + 1, 2)

    # 4. 三元组
    sh = wb.create_sheet("三元组")
    sh["A1"] = f"三件商品一起买的组合（支持度 ≥ {st['min_sup'] * 100:.0f}%，共 {len(st['trip_rows'])} 组）"
    sh["A1"].font = Font(bold=True, size=13)
    sh.cell(2, 1, "三元组支持度天然比两两组合低：三件同现的单数 ÷ 总单数；"
                  "「两两支持度」是这三件里任意两件的最低 / 最高同现率，用来看是不是只靠一对撑起来的")
    hrow = 4
    head = ["商品组合", "同现单数", "支持度", "组内两两支持度（最低）", "组内两两支持度（最高）"]
    head_row(sh, hrow, head, [40, 10, 9, 20, 20])
    sh.freeze_panes = sh.cell(hrow + 1, 2)
    for i, r in enumerate(st["trip_rows"], hrow + 1):
        vals = [" + ".join(r["combo"]), r["co"], r["support"], r["min_pair"], r["max_pair"]]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j in (3, 4, 5):
                c.number_format = "0.0%"
        if r["support"] >= 0.1:
            sh.cell(i, 3).fill = green
    if not st["trip_rows"]:
        sh.cell(hrow + 1, 1, "没有达标的三件组合（订单里三件以上一起买的不多，或支持度门槛偏高）")

    # 5. 搭售建议
    sh = wb.create_sheet("搭售建议")
    sh["A1"] = "搭售组合建议（按提升度排，重点看前几条）"
    sh["A1"].font = Font(bold=True, size=13)
    sh.cell(2, 1, "「主推」是每个商品最值得一起推的那一件；组合装、相邻陈列、满减凑单都可以照这个来；"
                  "提升度低于 1.1 的只当参考，别为它改陈列")
    hrow = 4
    head = ["建议类型", "主商品", "搭配商品", "同现单数", "支持度", "置信度", "提升度", "建议"]
    head_row(sh, hrow, head, [11, 22, 22, 10, 9, 9, 9, 52])
    sh.freeze_panes = sh.cell(hrow + 1, 3)
    sugg = bundle_suggestions(st)
    for i, r in enumerate(sugg, hrow + 1):
        vals = [r["type"], r["a"], r["b"], r["co"], r["support"], r["conf"], r["lift"],
                f"买 {r['a']} 的顾客 {r['conf'] * 100:.0f}% 会带 {r['b']}，"
                f"共现 {r['co']} 单；可以摆在一起或做成「{r['a']} + {r['b']}」组合装"]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j in (5, 6):
                c.number_format = "0.0%"
            elif j == 7:
                c.number_format = "0.00"
        if r["type"] == "主推搭配":
            sh.cell(i, 1).fill = green
    if not sugg:
        sh.cell(hrow + 1, 1, "—")
        sh.cell(hrow + 1, 2, "没有可推荐的组合：规则太少了，先放宽支持度门槛")

    wb.save(str(out))
    return {"heat": len(heat)}


# ---------- 命令 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows)
        if hrow is None or "order" not in cols or "item" not in cols:
            continue
        sc = score(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    if best is None:
        raise hk.UserError("没认出订单明细：表头至少要有「订单号」和「商品」两列，表头放在前几行，别合并单元格")
    _, sheet, rows, hrow, cols = best
    recs, skipped = parse_lines(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表头认出来了，但一条明细也没读到：检查是不是从表头下面就开始空着")
    if skipped:
        print(f"⚠ 有 {skipped} 行缺订单号或商品，没算进去；跑 check 看不出这些行，记得回表里核一下")
    min_sup = parse_rate(getattr(a, "min_support", None), "--min-support") or DEFAULT_MIN_SUP
    min_conf = parse_rate(getattr(a, "min_confidence", None), "--min-confidence") or DEFAULT_MIN_CONF
    st = analyze(recs, min_sup, min_conf)
    return f, sheet, cols, st


def cmd_rules(a):
    f, sheet, cols, st = load(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "购物篮分析.xlsx")
    src = f.name
    st_x = write_xlsx(xls, st, src, sheet)

    print(f"读表：{f.name}（工作表「{sheet}」）　{st['lines']} 行明细 → {st['n']} 张订单、"
          f"{st['items']} 个商品"
          + (f"　数据日期 {st['d0'].isoformat()} ~ {st['d1'].isoformat()}" if st["d0"] else ""))
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols)
          + (f"　同一订单同一商品合并了 {st['dups']} 组重复行" if st["dups"] else
             "　没有同一订单同一商品的重复行"))
    print(f"筛选：支持度 ≥ {st['min_sup'] * 100:.0f}%、置信度 ≥ {st['min_conf'] * 100:.0f}%")

    items = sorted(st["freq"], key=lambda k: (-st["freq"][k], k))
    print(f"\n一、单品频次（前 10，共 {st['items']} 个商品）")
    rows = [[i, name[:18], st["freq"][name], f"{st['freq'][name] / st['n'] * 100:.1f}%",
             money(st["qty"][name]), money(st["amt"][name])]
            for i, name in enumerate(items[:10], 1)]
    print_table(["#", "商品", "订单数", "出现率", "数量", "金额"], rows)

    print(f"\n二、关联规则（{len(st['rules'])} 条，按提升度降序；提升度 > 1 才算真搭配）")
    if st["rules"]:
        rows = [[i, r["a"][:14], r["b"][:14], r["co"], f"{r['support'] * 100:.1f}%",
                 f"{r['conf'] * 100:.1f}%", f"{r['lift']:.2f}"]
                for i, r in enumerate(st["rules"][:15], 1)]
        print_table(["#", "前项", "后项", "同现", "支持度", "置信度", "提升度"], rows)
        if len(st["rules"]) > 15:
            print(f"  （还有 {len(st['rules']) - 15} 条，见「关联规则」表）")
    else:
        print("  没有达到门槛的规则：把 --min-support / --min-confidence 调低再看，或者多攒几张订单")

    print(f"\n三、三件一起买（{len(st['trip_rows'])} 组）")
    if st["trip_rows"]:
        for r in st["trip_rows"][:8]:
            print(f"  {' + '.join(r['combo'])}　同现 {r['co']} 单，支持度 {r['support'] * 100:.1f}%")
        if len(st["trip_rows"]) > 8:
            print(f"  （还有 {len(st['trip_rows']) - 8} 组，见「三元组」表）")
    else:
        print("  没有三件商品同现达标：三件同现本来就少，门槛可以先按 2–3 单看")

    sugg = bundle_suggestions(st)
    print(f"\n四、搭售建议（前 6 条，共 {len(sugg)} 条）")
    if sugg:
        for r in sugg[:6]:
            print(f"  [{r['type']}] {r['a']} → {r['b']}：{r['co']} 单同现，"
                  f"置信度 {r['conf'] * 100:.0f}%，提升度 {r['lift']:.2f}")
    else:
        print("  没有可推荐的组合。")

    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：单品频次、关联规则（按提升度降序）、商品共现热力图、三元组、搭售建议")
    print(f"\n共现热力图放了出现最多的 {st_x['heat']} 个商品；订单越多，规则越稳，20 单以下的结论只当参考。")
    print(DISCLAIM)
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = date.today()
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
        today = d

    price = {"咖啡豆": 68, "手冲滤纸": 18, "燕麦奶": 26, "方糖": 12, "马克杯": 45,
             "磨豆机": 199, "保温壶": 129, "咖啡糖浆": 39, "手冲壶": 158, "清洁片": 22}
    # 每张订单买了什么；第一单故意把「咖啡豆」拆成两行，用来看重复行会不会合并
    orders = [
        [("咖啡豆", 1), ("咖啡豆", 2), ("手冲滤纸", 1)],
        [("咖啡豆", 1), ("手冲滤纸", 2), ("燕麦奶", 1)],
        [("咖啡豆", 1), ("手冲滤纸", 1), ("方糖", 1)],
        [("咖啡豆", 1), ("手冲滤纸", 1), ("手冲壶", 1)],
        [("咖啡豆", 2), ("手冲滤纸", 1), ("燕麦奶", 1)],
        [("咖啡豆", 1), ("手冲滤纸", 3)],
        [("咖啡豆", 1), ("手冲滤纸", 1), ("方糖", 2), ("燕麦奶", 1)],
        [("咖啡豆", 1), ("手冲滤纸", 1), ("手冲壶", 1)],
        [("咖啡豆", 1), ("手冲滤纸", 1), ("马克杯", 1)],
        [("咖啡豆", 2), ("手冲滤纸", 1), ("保温壶", 1)],
        [("咖啡豆", 1), ("燕麦奶", 2), ("咖啡糖浆", 1)],
        [("磨豆机", 1), ("咖啡豆", 1)],
        [("磨豆机", 1), ("咖啡豆", 2), ("清洁片", 1)],
        [("磨豆机", 1), ("咖啡豆", 1)],
        [("磨豆机", 1), ("手冲壶", 1)],
        [("手冲滤纸", 2), ("方糖", 1)],
        [("燕麦奶", 1), ("方糖", 1)],
        [("燕麦奶", 2), ("马克杯", 1)],
        [("燕麦奶", 1), ("保温壶", 1)],
        [("燕麦奶", 1), ("清洁片", 1)],
        [("方糖", 2), ("清洁片", 1)],
        [("马克杯", 2), ("保温壶", 1)],
        [("马克杯", 1), ("清洁片", 2)],
        [("保温壶", 1), ("清洁片", 1)],
        [("马克杯", 1), ("保温壶", 1), ("清洁片", 1)],
        [("手冲滤纸", 1), ("咖啡糖浆", 1)],
        [("咖啡糖浆", 2), ("燕麦奶", 1)],
        [("手冲壶", 1), ("手冲滤纸", 1)],
        [("手冲壶", 1), ("方糖", 1)],
        [("燕麦奶", 3)],
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "订单明细.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "订单明细.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "订单明细"
    ws["A1"] = "示例订单明细（订单号、商品、数量都是编的，只用来试 rules / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["订单号", "商品", "数量", "单价", "金额", "日期"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")

    r, n_rows = 3, 0
    for i, items in enumerate(orders):
        no = f"SO-{26001 + i}"
        day = today - timedelta(days=45 - i)
        for name, qty in items:
            vals = [no, name, qty, price[name], qty * price[name], day]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                if j in (4, 5):
                    c.number_format = "#,##0.00"
                elif j == 6:
                    c.number_format = "yyyy-mm-dd"
            r += 1
            n_rows += 1
    for j, w in enumerate([12, 14, 7, 9, 11, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    wb.save(str(out))
    print(f"已存：{out}（{n_rows} 行明细、{len(orders)} 张订单、{len(price)} 个商品）")
    print("第一单 SO-26001 把「咖啡豆」拆成了两行（1 件 + 2 件），用来验证重复行会合并成 3 件、只算一个商品。")
    print("数据里埋了几个明显的搭配：咖啡豆 + 手冲滤纸、磨豆机 + 咖啡豆、马克杯 + 保温壶 + 清洁片、咖啡糖浆 + 燕麦奶。")
    print("\n接着跑：rules 订单明细.xlsx　和　check")
    return 0


# ---------- 自检 ----------

class _T:
    def __init__(self):
        self.bad = 0

    def eq(self, name, got, want, fmt="{}"):
        ok = got == want
        self.bad += 0 if ok else 1
        print(f"  {'✔' if ok else '✘'} {name}：" + (f"{fmt.format(got)}" if ok
              else f"算出 {fmt.format(got)}，应为 {fmt.format(want)}"))

    def close(self, name, got, want, tol=1e-9, fmt="{:.4f}"):
        ok = abs(got - want) <= tol
        self.bad += 0 if ok else 1
        print(f"  {'✔' if ok else '✘'} {name}：" + (f"{fmt.format(got)}" if ok
              else f"算出 {fmt.format(got)}，应为 {fmt.format(want)}"))


def self_test():
    """手算场景：10 张订单，A 出现在 5 单、B 出现在 6 单、A 和 B 同在 4 单，A、B、C 同在 1 单"""
    print("自检：购物篮手算场景（10 单、A–F 六个商品）")
    rows = [
        ("S01", [("A", 2), ("A", 3), ("B", 1), ("D", 1)]),   # A 拆两行，合并成 5 件，只算一个商品
        ("S02", [("A", 1), ("B", 1), ("E", 1)]),
        ("S03", [("A", 1), ("B", 1), ("C", 1)]),
        ("S04", [("C", 1), ("D", 1)]),
        ("S05", [("A", 1), ("B", 1), ("F", 1)]),
        ("S06", [("C", 1), ("E", 1)]),
        ("S07", [("A", 1), ("D", 1)]),
        ("S08", [("E", 1), ("F", 1)]),
        ("S09", [("B", 1), ("D", 1)]),
        ("S10", [("B", 1), ("E", 1)]),
    ]
    recs = []
    for no, items in rows:
        for name, qty in items:
            recs.append({"row": 0, "order": no, "item": name, "qty": float(qty),
                         "amount": float(qty), "date": None})
    st = analyze(recs, 0.2, 0.5)
    t = _T()

    print("\n[1] 读入和合并")
    t.eq("订单数", st["n"], 10)
    t.eq("重复行合并组数", st["dups"], 1)
    t.eq("S01 里 A 的件数（两行 2+3 合并成 5 件）", st["baskets"]["S01"]["A"]["qty"], 5.0, "{:g}")
    t.eq("A 出现的订单数（重复行只算一单）", st["freq"]["A"], 5)
    t.eq("B 出现的订单数", st["freq"]["B"], 6)

    print("\n[2] 支持度 / 置信度 / 提升度")
    ab = st["pairs"][("A", "B")]
    t.eq("A 和 B 同现单数", ab, 4)
    t.close("support(A,B) = 4/10", ab / st["n"], 0.40, 1e-9, "{:.4f}")
    rule = next((r for r in st["rules"] if r["a"] == "A" and r["b"] == "B"), None)
    t.eq("A→B 入选规则", rule is not None, True, "{}")
    if rule:
        t.close("confidence(A→B) = 4/5", rule["conf"], 0.80, 1e-9, "{:.4f}")
        t.close("lift(A→B) = 0.8/0.6", rule["lift"], 0.8 / 0.6, 1e-9, "{:.4f}")
        t.close("lift 四舍五入到 2 位", round(rule["lift"], 2), 1.33, 1e-9, "{:.2f}")
    ba = next((r for r in st["rules"] if r["a"] == "B" and r["b"] == "A"), None)
    if ba:
        t.close("confidence(B→A) = 4/6", ba["conf"], 4 / 6, 1e-9, "{:.4f}")
        t.close("lift(B→A) 与 A→B 相同", ba["lift"], 0.8 / 0.6, 1e-9, "{:.4f}")

    print("\n[3] 筛选和排序")
    t.eq("A&B&C 同现单数", st["triples"][("A", "B", "C")], 1)
    t.close("三元组支持度 = 1/10", st["triples"][("A", "B", "C")] / st["n"], 0.10, 1e-9, "{:.4f}")
    t.eq("支持度 0.2 门槛下 ABC 被筛掉",
         any(r["combo"] == ("A", "B", "C") for r in st["trip_rows"]), False, "{}")
    t.eq("入选规则条数（0.2 / 0.5）", len(st["rules"]), 5)
    t.eq("第一条规则是 A→B（提升度最高、置信度也最高）",
         (st["rules"][0]["a"], st["rules"][0]["b"]), ("A", "B"), "{}")
    lifts = [round(r["lift"], 6) for r in st["rules"]]
    sups = [round(r["support"], 6) for r in st["rules"]]
    t.eq("按提升度降序", lifts == sorted(lifts, reverse=True), True, "{}")
    t.eq("提升度相同时按支持度降序",
         all(not (lifts[i] == lifts[i + 1] and sups[i] < sups[i + 1]) for i in range(len(lifts) - 1)),
         True, "{}")
    print("     规则顺序：" + "、".join(f"{r['a']}→{r['b']}" for r in st["rules"]))

    print("\n[4] 边界")
    try:
        analyze([], 0.2, 0.5)
        t.eq("空数据要报错", False, True, "{}")
    except hk.UserError:
        t.eq("空数据要报错", True, True, "{}")
    one = analyze([{"row": 0, "order": "S1", "item": "A", "qty": 1.0, "amount": 1.0, "date": None}], 0.0, 0.0)
    t.eq("只有一张单、一个商品时不出规则", len(one["rules"]), 0)
    t.eq("只有一张单时单品频次照算", one["freq"]["A"], 1)

    print(f"\n自检结果：{'全部通过' if t.bad == 0 else f'{t.bad} 项不通过'}")
    return 0 if t.bad == 0 else 2


def cmd_check(a):
    return self_test()


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读订单明细、能写购物篮分析 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("共现热力图是用 Excel 的条件格式画的，不用 matplotlib；本技能也不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="mb.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("rules", help="出购物篮分析 Excel（单品频次、关联规则、共现热力图、三元组、搭售建议）")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--min-support", help="最小支持度，写 0.05 或 5%%（默认 5%%）")
    c.add_argument("--min-confidence", help="最小置信度，写 0.4 或 40%%（默认 40%%）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="自检：用 10 单手工场景核对支持度、置信度、提升度和筛选排序")
    c = s.add_parser("sample", help="造一份 30 单的示例订单明细")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪天往前推（默认今天）")
    return hk.run(p, {"rules": cmd_rules, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
