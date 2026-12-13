"""房产持有成本与租售比测算：读房源表（城市、小区、面积、总价、首付比例、贷款利率、
贷款年限、月租金、物业费、空置月数、持有年限、预期年涨幅），按等额本息算首付、贷款额、
月供、总利息，算年租金收入、净租金回报率、租售比、持有期总成本（含契税）和盈亏平衡年涨幅，
按城市汇总均价和回报率；查租金为负、利率越界、面积为 0、总价与单价不符、首付比例越界、
空置月数超过 12。本机出测算表、城市对比、汇总三份 Excel。不联网、不调模型、不上传数据。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("持有成本测算只按表里的房价、租金、利率和费用算：等额本息按固定利率、不提前还款；"
            "不含中介费、装修、维修、空置期物业费也照付；实际以银行、税务和当地政策为准。")

D = Decimal
Z = D("0")
Q2 = D("0.01")
DEED_RATE = D("1.5")          # 契税默认 1.5%，--deed-tax 可改
MAX_RATE = D("15")            # 贷款利率超过 15% 视为填错


def q2(x):
    return x.quantize(Q2, rounding=ROUND_HALF_UP)


def money(x):
    return float(q2(x)) if x is not None else None


def wan(x):
    return float(q2(x / 10000)) if x is not None else None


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


# ---------- 表头 ----------

ALIASES = {
    "city": ("城市", "所在城市", "地区", "城市名称"),
    "community": ("小区", "楼盘", "小区名称", "房源", "项目"),
    "area": ("面积", "建筑面积", "套内面积", "房屋面积"),
    "total": ("总价万元", "总价（万元）", "总价(万元)", "总价", "房价", "房屋总价", "售价"),
    "unit": ("单价元/㎡", "单价（元/㎡）", "单价(元/㎡)", "单价元每平", "单价", "均价"),
    "down": ("首付比例%", "首付比例（%）", "首付比例(%)", "首付比例", "首付成数", "首付"),
    "rate": ("贷款利率%", "贷款利率（%）", "贷款利率(%)", "贷款利率", "利率", "年利率", "房贷利率"),
    "years": ("贷款年限", "贷款年数", "年限", "按揭年限", "贷款期限"),
    "rent": ("月租金元", "月租金（元）", "月租金", "租金", "月租"),
    "fee": ("物业费元/㎡/月", "物业费（元/㎡/月）", "物业费元每平每月", "物业费", "物业费单价"),
    "vacancy": ("空置月数/年", "空置月数（月/年）", "空置月数", "空置期", "年空置月数"),
    "hold": ("持有年限", "持有年数", "持有期", "计划持有年限"),
    "growth": ("预期年涨幅%", "预期年涨幅（%）", "预期年涨幅(%)", "预期年涨幅", "预期涨幅", "年涨幅"),
}
ORDER = ["city", "community", "area", "total", "unit", "down", "rate", "years",
         "rent", "fee", "vacancy", "hold", "growth"]
NAME = {"city": "城市", "community": "小区", "area": "面积", "total": "总价（万元）",
        "unit": "单价（元/㎡）", "down": "首付比例", "rate": "贷款利率", "years": "贷款年限",
        "rent": "月租金", "fee": "物业费", "vacancy": "空置月数/年", "hold": "持有年限",
        "growth": "预期年涨幅"}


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


def find_header(rows, need=("area", "total")):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, ALIASES, ORDER)
        if not all(k in cols for k in need):
            continue
        sc = len(cols) + (2 if "city" in cols else 0) + (2 if "rent" in cols else 0)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


# ---------- 读文件 ----------

def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    if suffix != ".xlsx":
        raise hk.UserError(f"{f.name} 不是 .xlsx 文件")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        names = list(wb.sheetnames)
        if sheet:
            if sheet not in names:
                raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(names)}")
            use = [sheet]
        else:
            use = names
        out = []
        for name in use:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return names, out
    finally:
        wb.close()


def pick_sheet(books, preferred):
    for n, rows in books:
        if n == preferred:
            return n, rows
    for pref in preferred:
        for n, rows in books:
            if pref in n:
                return n, rows
    return books[0]


def parse_num(v, percent=False):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float, Decimal)):
        x = D(str(v))
    else:
        s = str(v).strip().replace(",", "").replace("，", "")
        s = re.sub(r"(人民币|元|¥|￥|\s)", "", s)
        m = re.search(r"-?\d+(?:\.\d+)?", s)
        if not m:
            return None
        x = D(m.group())
        if percent and "%" not in str(v) and 0 < x < 1:
            return x * 100
    if percent:
        if "%" in str(v):
            return x
        if 0 < x < 1:
            return x * 100
    return x


def text(v):
    if v is None:
        return ""
    return str(v).strip()


def parse_rows(raw, hrow, cols):
    rows = []
    for i in range(hrow + 1, len(raw)):
        r = raw[i] + [None] * 16
        vals = [r[c] for c in cols.values() if c < len(r)]
        if all(v in (None, "") for v in vals):
            continue
        rows.append({
            "row": i + 1,
            "city": text(r[cols["city"]]) if "city" in cols else "",
            "community": text(r[cols["community"]]) if "community" in cols else "",
            "area": parse_num(r[cols["area"]]) if "area" in cols else None,
            "total_wan": parse_num(r[cols["total"]]) if "total" in cols else None,
            "unit_given": parse_num(r[cols["unit"]]) if "unit" in cols else None,
            "down_pct": parse_num(r[cols["down"]], percent=True) if "down" in cols else None,
            "rate": parse_num(r[cols["rate"]], percent=True) if "rate" in cols else None,
            "years": parse_num(r[cols["years"]]) if "years" in cols else None,
            "rent": parse_num(r[cols["rent"]]) if "rent" in cols else None,
            "fee": parse_num(r[cols["fee"]]) if "fee" in cols else None,
            "vacancy": parse_num(r[cols["vacancy"]]) if "vacancy" in cols else None,
            "hold": parse_num(r[cols["hold"]]) if "hold" in cols else None,
            "growth": parse_num(r[cols["growth"]], percent=True) if "growth" in cols else None,
            "issues": [],
        })
    return rows


# ---------- 计算 ----------

def add_issue(row, level, msg, how="", traps=None):
    row["issues"].append((level, msg))
    if traps is not None:
        traps.append({"where": f"第 {row['row']} 行 · {row['city'] or '（未填城市）'} "
                               f"{row['community'] or ''}".strip(),
                      "level": level, "what": msg, "how": how})


def compute(row, deed_rate=DEED_RATE):
    area = row["area"]
    total = row["total_wan"] * 10000 if row["total_wan"] is not None else None
    row["total"] = total
    down_ok = row["down_pct"] is not None and 0 < row["down_pct"] <= 100
    total_ok = total is not None and total > 0
    down = total * row["down_pct"] / 100 if total_ok and down_ok else None
    loan = total - down if total_ok and down is not None else None
    row["down"], row["loan"] = down, loan
    row["n"] = int(round(row["years"] * 12)) if row["years"] is not None else None
    row["payment"] = row["interest"] = None
    row["annual_rent"] = row["annual_fee"] = None
    row["net_yield"] = row["price_rent"] = None
    row["deed"] = row["hold_cost"] = row["break_even"] = None
    row["unit_calc"] = total / area if total is not None and area and area > 0 else None

    n = row["n"]
    rate_ok = row["rate"] is not None and 0 < row["rate"] <= MAX_RATE
    mr = (row["rate"] / 100 / 12) if rate_ok else None
    if loan is not None and n and n > 0 and rate_ok:
        if loan > 0:
            p = (1 + mr) ** n
            row["payment"] = loan * mr * p / (p - 1)
        else:
            row["payment"] = Z
    if row["payment"] is not None and loan is not None and n:
        row["interest"] = row["payment"] * n - loan

    if row["rent"] is not None and row["rent"] >= 0 and row["vacancy"] is not None:
        row["annual_rent"] = row["rent"] * (12 - row["vacancy"])
    if row["fee"] is not None and area and area > 0 and row["hold"] is not None:
        row["annual_fee"] = row["fee"] * area * 12
    if row["annual_rent"] is not None and row["annual_fee"] is not None and total_ok:
        row["net_yield"] = (row["annual_rent"] - row["annual_fee"]) / total * 100
    if row["rent"] is not None and row["rent"] > 0 and total_ok:
        row["price_rent"] = total / (row["rent"] * 12)

    if total_ok and row["down"] is not None and row["payment"] is not None \
            and n and row["annual_fee"] is not None and row["hold"] is not None and row["hold"] > 0:
        row["deed"] = total * deed_rate / 100
        row["hold_cost"] = row["down"] + row["payment"] * n + row["annual_fee"] * row["hold"] + row["deed"]
        row["break_even"] = (row["hold_cost"] / total - 1) / row["hold"] * 100
    row["complete"] = all(row.get(k) is not None for k in
                          ("total", "area", "down", "loan", "payment", "interest", "annual_rent",
                           "annual_fee", "net_yield", "price_rent", "hold_cost", "break_even")) \
        and not any(l == "✘" for l, _ in row["issues"])
    return row


def analyze(rows, deed_rate=DEED_RATE):
    traps = []
    for r in rows:
        area, total = r["area"], r["total_wan"]
        if area is None:
            add_issue(r, "✘", "面积空着，单价、物业费都算不了", "补建筑面积（㎡）。", traps)
        elif area <= 0:
            add_issue(r, "✘", f"面积是 {area:g}，必须大于 0", "按购房合同或房产证改对。", traps)
        if total is None:
            add_issue(r, "✘", "总价空着", "补总价（万元）。", traps)
        elif total <= 0:
            add_issue(r, "✘", f"总价是 {total:g} 万元，必须大于 0", "按成交价改对。", traps)
        if r["down_pct"] is None:
            add_issue(r, "✘", "首付比例空着", "补首付比例（%），比如 30。", traps)
        elif r["down_pct"] <= 0 or r["down_pct"] > 100:
            add_issue(r, "✘", f"首付比例 {r['down_pct']:g}% 不在 0–100 之间", "改到 0–100；全款写 100。", traps)
        if r["rate"] is None:
            add_issue(r, "✘", "贷款利率空着", "补年利率（%），比如 4.2。", traps)
        elif r["rate"] <= 0 or r["rate"] > MAX_RATE:
            add_issue(r, "✘", f"贷款利率 {r['rate']:g}% 不在 0–{MAX_RATE:g} 之间", "按贷款合同改；0 或超过 15 多半是填错。", traps)
        if r["years"] is None:
            add_issue(r, "✘", "贷款年限空着", "补贷款年限，比如 30。", traps)
        elif r["years"] <= 0:
            add_issue(r, "✘", f"贷款年限 {r['years']:g} 必须大于 0", "按贷款合同改。", traps)
        if r["rent"] is None:
            add_issue(r, "✘", "月租金空着，回报率和租售比算不了", "补月租金（元）；自住就写 0 并备注。", traps)
        elif r["rent"] < 0:
            add_issue(r, "✘", f"月租金是负数（{r['rent']:g}）", "改成正数。", traps)
        elif r["rent"] == 0:
            add_issue(r, "⚠", "月租金是 0，净回报率为负、租售比算不出", "自住写 0 可以，但要清楚这不是投资口径。", traps)
        if r["fee"] is None:
            add_issue(r, "⚠", "物业费空着，按 0 算", "补物业费（元/㎡/月）；不然后面的持有成本会偏低。", traps)
            r["fee"] = Z
        elif r["fee"] < 0:
            add_issue(r, "✘", f"物业费是负数（{r['fee']:g}）", "改成正数。", traps)
        if r["vacancy"] is None:
            add_issue(r, "⚠", "空置月数空着，按 0 算", "补一年空置几个月；保守可以写 1–2。", traps)
            r["vacancy"] = Z
        elif r["vacancy"] < 0:
            add_issue(r, "✘", f"空置月数是负数（{r['vacancy']:g}）", "改成 0–12。", traps)
        elif r["vacancy"] > 12:
            add_issue(r, "⚠", f"空置月数 {r['vacancy']:g} 超过 12，一年只有 12 个月", "确认是不是填成了天数或别的口径。", traps)
        if r["hold"] is None:
            add_issue(r, "✘", "持有年限空着，平衡涨幅算不了", "补计划持有几年，比如 5。", traps)
        elif r["hold"] <= 0:
            add_issue(r, "✘", f"持有年限 {r['hold']:g} 必须大于 0", "改成正数。", traps)
        if not r["city"]:
            add_issue(r, "⚠", "城市空着，城市对比会归到「未填城市」", "补城市，方便按城市汇总。", traps)
        if not r["community"]:
            add_issue(r, "⚠", "小区空着", "补小区名，方便区分房源。", traps)
        if r["growth"] is None:
            add_issue(r, "⚠", "预期年涨幅空着，没法判断能不能覆盖持有成本", "补预期年涨幅（%）；没有预期就留空，只看平衡涨幅。", traps)

        compute(r, deed_rate)

        if r["unit_given"] is not None and r["unit_calc"] is not None and r["unit_calc"] > 0:
            diff = abs(r["unit_given"] - r["unit_calc"])
            if diff > 100 and diff / r["unit_calc"] > D("0.02"):
                add_issue(r, "⚠", f"总价与单价不符：按总价 ÷ 面积是 {r['unit_calc']:,.2f} 元/㎡，"
                          f"表里写 {r['unit_given']:,.2f}", "确认是总价写错、面积写错，还是单价含车位、装修。", traps)

    # 一个都没读到
    ok = [r for r in rows if r["complete"]]
    for r in rows:
        if r["growth"] is not None and r["break_even"] is not None:
            r["covers"] = r["growth"] >= r["break_even"]
        else:
            r["covers"] = None

    cities = {}
    for r in rows:
        c = r["city"] or "（未填城市）"
        d = cities.setdefault(c, {"city": c, "n": 0, "prices": [], "yields": [], "rents": [],
                                  "payments": [], "be": [], "totals": [], "complete": 0})
        d["n"] += 1
        if r["unit_calc"] is not None:
            d["prices"].append(r["unit_calc"])
        if r["net_yield"] is not None:
            d["yields"].append(r["net_yield"])
        if r["price_rent"] is not None:
            d["rents"].append(r["price_rent"])
        if r["payment"] is not None:
            d["payments"].append(r["payment"])
        if r["break_even"] is not None:
            d["be"].append(r["break_even"])
        if r["total"] is not None:
            d["totals"].append(r["total"])
        if r["complete"]:
            d["complete"] += 1

    def avg(xs):
        return sum(xs, Z) / len(xs) if xs else None

    city_rows = []
    for d in cities.values():
        city_rows.append({
            "city": d["city"], "n": d["n"], "complete": d["complete"],
            "avg_price": avg(d["prices"]), "avg_total": avg(d["totals"]),
            "avg_yield": avg(d["yields"]), "avg_rent": avg(d["rents"]),
            "avg_payment": avg(d["payments"]), "avg_be": avg(d["be"]),
            "yield_min": min(d["yields"]) if d["yields"] else None,
            "yield_max": max(d["yields"]) if d["yields"] else None,
        })
    city_rows.sort(key=lambda c: (-(c["avg_price"] or Z), -(c["avg_yield"] or Z)))

    counts = {"✘": sum(1 for t in traps if t["level"] == "✘"),
              "⚠": sum(1 for t in traps if t["level"] == "⚠")}
    total_all = sum((r["total"] for r in rows if r["total"] is not None), Z)
    down_all = sum((r["down"] for r in rows if r["down"] is not None), Z)
    loan_all = sum((r["loan"] for r in rows if r["loan"] is not None), Z)
    pay_all = sum((r["payment"] for r in rows if r["payment"] is not None), Z)
    rent_all = sum((r["annual_rent"] for r in rows if r["annual_rent"] is not None), Z)
    cost_all = sum((r["hold_cost"] for r in rows if r["hold_cost"] is not None), Z)
    yields = [r["net_yield"] for r in rows if r["net_yield"] is not None]
    prs = [r["price_rent"] for r in rows if r["price_rent"] is not None]
    bes = [r["break_even"] for r in rows if r["break_even"] is not None]

    return {
        "rows": rows, "traps": traps, "counts": counts, "cities": city_rows,
        "n": len(rows), "complete": len(ok),
        "deed_rate": deed_rate,
        "total_all": total_all, "down_all": down_all, "loan_all": loan_all,
        "pay_all": pay_all, "rent_all": rent_all, "cost_all": cost_all,
        "avg_yield": avg(yields), "avg_price_rent": avg(prs), "avg_be": avg(bes),
        "min_yield": min(yields) if yields else None, "max_yield": max(yields) if yields else None,
    }


# ---------- Excel ----------

def _st():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "fill": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "Font": Font,
    }


def _head(ws, row, head, st):
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = st["Font"](bold=True)
        c.fill = st["fill"]
        c.alignment = st["center"]
        c.border = st["box"]


def build_calc(out, res):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    st = _st()
    wb = Workbook()
    ws = wb.active
    ws.title = "逐套测算"
    ws.append([f"房产持有成本与租售比测算（{res['n']} 套，可完整测算 {res['complete']} 套；"
               f"契税按 {res['deed_rate']:g}% 计）"])
    ws["A1"].font = st["Font"](bold=True, size=12)
    ws.append([DISCLAIM])
    ws["A2"].alignment = st["wrap"]

    head = ["序号", "城市", "小区", "面积（㎡）", "总价（万元）", "单价（元/㎡）", "首付比例（%）",
            "首付（万元）", "贷款额（万元）", "贷款利率（%）", "贷款年限", "月供（元）", "总利息（万元）",
            "月租金（元）", "空置月/年", "年租金收入（元）", "物业费（元/㎡/月）", "年物业费（元）",
            "净租金回报率（%）", "租售比（年）", "持有年限", "契税（万元）", "持有总成本（万元）",
            "平衡涨幅（%）", "预期年涨幅（%）", "能否覆盖成本", "问题标记"]
    ws.append(head)
    _head(ws, 3, head, st)
    r0 = 4
    for i, r in enumerate(res["rows"], 1):
        covers = ("能覆盖" if r["covers"] else "低于平衡涨幅") if r["covers"] is not None else ""
        ws.append([i, r["city"], r["community"], money(r["area"]), money(r["total_wan"]),
                   money(r["unit_calc"]), money(r["down_pct"]), wan(r["down"]), wan(r["loan"]),
                   money(r["rate"]), money(r["years"]), money(r["payment"]), wan(r["interest"]),
                   money(r["rent"]), money(r["vacancy"]), money(r["annual_rent"]), money(r["fee"]),
                   money(r["annual_fee"]), money(r["net_yield"]), money(r["price_rent"]),
                   money(r["hold"]), wan(r["deed"]), wan(r["hold_cost"]), money(r["break_even"]),
                   money(r["growth"]), covers, "；".join(m for _, m in r["issues"])])
        rr = r0 + i - 1
        for j in range(1, len(head) + 1):
            c = ws.cell(rr, j)
            c.border = st["box"]
            if j == 27:
                c.alignment = st["wrap"]
            if j in (4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25):
                c.number_format = "#,##0.00"
        lv = [l for l, _ in r["issues"]]
        fill = st["red"] if "✘" in lv else (st["yellow"] if "⚠" in lv else None)
        if fill:
            for j in range(1, len(head) + 1):
                ws.cell(rr, j).fill = fill
    tot = r0 + len(res["rows"])
    ws.cell(tot, 1, "合计").font = st["Font"](bold=True)
    ws.cell(tot, 2, f"{res['n']} 套（完整 {res['complete']}）").font = st["Font"](bold=True)
    for col, val in ((5, wan(res["total_all"])), (8, wan(res["down_all"])),
                     (9, wan(res["loan_all"])), (12, money(res["pay_all"])),
                     (16, money(res["rent_all"])), (23, wan(res["cost_all"]))):
        ws.cell(tot, col, val).font = st["Font"](bold=True)
        ws.cell(tot, col).number_format = "#,##0.00"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).fill = st["green"]
        ws.cell(tot, j).border = st["box"]
    widths = [6, 9, 18, 10, 12, 13, 12, 12, 12, 12, 9, 12, 13, 11, 9, 13, 14, 12, 14, 11, 9, 10, 14, 13, 13, 13, 44]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "D4"

    ws2 = wb.create_sheet("口径说明")
    ws2["A1"] = "这份测算表怎么算的"
    ws2["A1"].font = st["Font"](bold=True, size=12)
    notes = [
        ("总价", "表里的总价按万元填，计算时 × 10000 换成元；首付、贷款、利息、成本在表里仍折回万元显示"),
        ("首付", "总价 × 首付比例；贷款额 = 总价 − 首付"),
        ("月供", "等额本息：贷款额 × 月利率 × (1+月利率)^n ÷ ((1+月利率)^n − 1)；n = 贷款年限 × 12，月利率 = 年利率 ÷ 12"),
        ("总利息", "月供 × n − 贷款额；不含提前还款、转贷、罚息"),
        ("年租金收入", "月租金 × (12 − 空置月数)；空置月数/年，超过 12 会标出来"),
        ("年物业费", "物业费（元/㎡/月）× 面积 × 12；空置期也照付"),
        ("净租金回报率", "(年租金收入 − 年物业费) ÷ 总价 × 100%；不扣月供、不扣税"),
        ("租售比", "总价 ÷ (月租金 × 12)，单位是年；数字越大，靠租金回本越慢"),
        ("持有期总成本", "首付 + 月供 × n + 年物业费 × 持有年限 + 契税；契税 = 总价 × 税率（默认 1.5%，--deed-tax 可改）"),
        ("盈亏平衡年涨幅", "(持有总成本 ÷ 总价 − 1) ÷ 持有年限 × 100%；房价每年至少涨这么多，持有才不亏（按这个口径，租金收益没抵扣成本）"),
        ("能否覆盖成本", "预期年涨幅 ≥ 平衡涨幅算能覆盖；只是表内口径，不代表实际投资建议"),
        ("没算的", "中介费、契税以外的税费、装修、维修、家具家电、提前还款、利率调整、租金空置期物业费减免"),
        ("口径", "只按表里的数字算，不预测房价、不推荐买房；利率和税费以银行、税务和当地政策为准"),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws2.cell(i, 1, k).font = st["Font"](bold=True)
        ws2.cell(i, 2, v).alignment = st["wrap"]
        ws2.cell(i, 1).border = st["box"]
        ws2.cell(i, 2).border = st["box"]
    ws2.column_dimensions["A"].width = 16
    ws2.column_dimensions["B"].width = 96

    wb.save(str(out))
    return out


def build_cities(out, res):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    st = _st()
    wb = Workbook()
    ws = wb.active
    ws.title = "城市对比"
    ws.append([f"城市对比（{len(res['cities'])} 个城市，按均价从高到低排；均价相同再看净回报率）"])
    ws["A1"].font = st["Font"](bold=True, size=12)
    ws.append([DISCLAIM])
    ws["A2"].alignment = st["wrap"]
    head = ["排名", "城市", "套数", "可完整测算", "均价（元/㎡）", "套均总价（万元）",
            "平均净回报率（%）", "回报率区间（%）", "平均租售比（年）", "平均月供（元）", "平均平衡涨幅（%）"]
    ws.append(head)
    _head(ws, 3, head, st)
    for i, c in enumerate(res["cities"], 1):
        rng = ""
        if c["yield_min"] is not None:
            rng = f"{c['yield_min']:.2f}–{c['yield_max']:.2f}"
        ws.append([i, c["city"], c["n"], c["complete"], money(c["avg_price"]),
                   wan(c["avg_total"]), money(c["avg_yield"]), rng, money(c["avg_rent"]),
                   money(c["avg_payment"]), money(c["avg_be"])])
        rr = 3 + i
        for j in range(1, len(head) + 1):
            c2 = ws.cell(rr, j)
            c2.border = st["box"]
            if j in (5, 6, 7, 9, 10, 11):
                c2.number_format = "#,##0.00"
    for j, w in enumerate([6, 14, 8, 12, 15, 15, 15, 16, 15, 13, 15], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("口径说明")
    ws2["A1"] = "城市对比口径"
    ws2["A1"].font = st["Font"](bold=True, size=12)
    lines = [
        "均价 = 每个城市各套房源「总价 ÷ 面积」的简单平均，不是加权均价。",
        "套均总价 = 该城市总价合计 ÷ 套数；净回报率、租售比、月供、平衡涨幅都是简单平均。",
        "算不出的房源（面积、租金、利率等有问题）不参与对应指标的平均，表里仍保留。",
        "排序：先按均价从高到低，均价相同再按平均净回报率从高到低；排序不代表推荐。",
        DISCLAIM,
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t).alignment = st["wrap"]
        ws2.merge_cells(start_row=i, start_column=1, end_row=i, end_column=6)
    ws2.column_dimensions["A"].width = 110

    wb.save(str(out))
    return out


def build_summary(out, res):
    from openpyxl import Workbook

    st = _st()
    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws.append(["项目", "数值", "说明"])
    _head(ws, 1, ["项目", "数值", "说明"], st)
    overview = [
        ("房源套数", res["n"], "表里读到的房源行数"),
        ("可完整测算", res["complete"], "关键字段齐全、能算出全部指标的套数"),
        ("城市数", len(res["cities"]), "按城市列去重"),
        ("总价合计（万元）", wan(res["total_all"]), "所有房源总价相加"),
        ("首付合计（万元）", wan(res["down_all"]), "总价 × 首付比例后相加"),
        ("贷款合计（万元）", wan(res["loan_all"]), "总价 − 首付后相加"),
        ("月供合计（元）", money(res["pay_all"]), "等额本息月供相加"),
        ("年租金合计（元）", money(res["rent_all"]), "扣掉空置后的年租金相加"),
        ("持有总成本合计（万元）", wan(res["cost_all"]), "首付 + 月供 × n + 物业费 + 契税"),
        ("平均净回报率（%）", money(res["avg_yield"]), "各套净租金回报率的简单平均"),
        ("回报率区间（%）", (f"{res['min_yield']:.2f}–{res['max_yield']:.2f}"
                        if res["min_yield"] is not None else "—"), "最低到最高"),
        ("平均租售比（年）", money(res["avg_price_rent"]), "总价 ÷ 年租金的简单平均"),
        ("平均平衡涨幅（%）", money(res["avg_be"]), "盈亏平衡年涨幅的简单平均"),
        ("风险 ✘", res["counts"]["✘"], "必须先改：负数、越界、缺失"),
        ("提醒 ⚠", res["counts"]["⚠"], "能算但口径要留意"),
        ("契税税率（%）", money(res["deed_rate"]), "--deed-tax 可改，默认 1.5"),
    ]
    for i, (k, v, n) in enumerate(overview, 2):
        ws.cell(i, 1, k).font = st["Font"](bold=True)
        ws.cell(i, 2, v)
        ws.cell(i, 3, n).alignment = st["wrap"]
        for j in range(1, 4):
            ws.cell(i, j).border = st["box"]
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 54

    ws2 = wb.create_sheet("口径说明")
    ws2["A1"] = "汇总口径与假设"
    ws2["A1"].font = st["Font"](bold=True, size=12)
    lines = [
        "等额本息、固定利率、不提前还款；月利率 = 年利率 ÷ 12，n = 贷款年限 × 12。",
        "年租金收入 = 月租金 × (12 − 空置月数/年)；年物业费 = 物业费 × 面积 × 12。",
        "净租金回报率 = (年租金 − 年物业费) ÷ 总价；不扣月供、不扣个税和维修。",
        "租售比 = 总价 ÷ (月租金 × 12)，单位年；越大说明靠租金回本越慢。",
        "持有期总成本 = 首付 + 月供 × n + 年物业费 × 持有年限 + 契税；契税默认总价 × 1.5%。",
        "盈亏平衡年涨幅 = (持有总成本 ÷ 总价 − 1) ÷ 持有年限；按这个口径租金收益没有抵扣成本，偏保守。",
        "不含中介费、装修、维修、家具家电、提前还款、利率调整；实际以银行、税务和当地政策为准。",
        "这里只做测算，不预测房价、不构成投资建议。",
        DISCLAIM,
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t).alignment = st["wrap"]
        ws2.merge_cells(start_row=i, start_column=1, end_row=i, end_column=3)
    ws2.column_dimensions["A"].width = 110

    wb.save(str(out))
    return out


# ---------- 命令 ----------

def run_pipeline(a, verbose=False):
    f = hk.need_file(a.file, ".xlsx")
    names, books = open_book(f, getattr(a, "sheet", None))
    sheet, rows = pick_sheet(books, ["房源表", "房源", "房产", "测算"])
    hrow, cols, _ = find_header(rows)
    if hrow is None:
        raise hk.UserError("房源表里没认出表头：至少要有「面积」「总价万元」两列，"
                           "首付比例、利率、年限、租金、物业费、空置月数、持有年限也建议写")
    if "rent" not in cols:
        raise hk.UserError("没找到「月租金」列：没有租金算不出回报率和租售比")
    parsed = parse_rows(rows, hrow, cols)
    if not parsed:
        raise hk.UserError("房源表里没有数据行：表头下面要一行一套房")

    deed = parse_num(a.deed_tax) if getattr(a, "deed_tax", None) else DEED_RATE
    if deed is None or deed < 0 or deed > 10:
        raise hk.UserError("契税税率不对：--deed-tax 写百分比数字，比如 1.5，范围 0–10")

    res = analyze(parsed, deed)
    out_dir = Path(a.out_dir).expanduser() if getattr(a, "out_dir", None) else Path.cwd()
    f1 = build_calc(hk.new_path(out_dir / "测算表.xlsx"), res)
    f2 = build_cities(hk.new_path(out_dir / "城市对比.xlsx"), res)
    f3 = build_summary(hk.new_path(out_dir / "汇总.xlsx"), res)

    print(f"读表：{f.name} · 工作表「{sheet}」· 表头第 {hrow + 1} 行 · "
          f"认出 {len(cols)} 列（{'、'.join(NAME[c] for c in ORDER if c in cols)}）")
    print(f"房源 {res['n']} 套（可完整测算 {res['complete']} 套），{len(res['cities'])} 个城市")
    print(f"总价合计 {wan(res['total_all']):,.2f} 万元，首付合计 {wan(res['down_all']):,.2f} 万元，"
          f"月供合计 {res['pay_all']:,.2f} 元")
    if res["avg_yield"] is not None:
        print(f"平均净回报率 {res['avg_yield']:,.2f}%，平均租售比 {res['avg_price_rent']:,.2f} 年，"
              f"平均平衡涨幅 {res['avg_be']:,.2f}%")
    print(f"风险：✘ {res['counts']['✘']} 条、⚠ {res['counts']['⚠']} 条")
    if res["traps"]:
        print("\n前 10 条问题：")
        show = sorted(res["traps"], key=lambda t: 0 if t["level"] == "✘" else 1)[:10]
        for t in show:
            print(f"  {t['level']} {t['where']}：{t['what']}")
    print(f"\n已存：{f1}\n已存：{f2}\n已存：{f3}")
    return 0


def cmd_calc(a):
    return run_pipeline(a, verbose=False)


def cmd_check(a):
    if getattr(a, "file", None):
        return run_pipeline(a, verbose=True)
    return self_check()


# ---------- 自检 ----------

def mk(row, city, community, area, total_wan, down, rate, years, rent, fee,
       vacancy, hold, growth=None, unit_given=None):
    def d(x):
        return D(str(x)) if x is not None else None
    return {"row": row, "city": city, "community": community, "area": d(area),
            "total_wan": d(total_wan), "unit_given": d(unit_given), "down_pct": d(down),
            "rate": d(rate), "years": d(years), "rent": d(rent), "fee": d(fee),
            "vacancy": d(vacancy), "hold": d(hold), "growth": d(growth), "issues": []}


def close(a, b, tol="0.02"):
    return a is not None and b is not None and abs(a - D(str(b))) <= D(tol)


def self_check():
    print("内置例子自检（房产持有成本与租售比测算）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def find(res, text=None, level=None):
        return [t for t in res["traps"]
                if (text is None or text in t["what"]) and (level is None or t["level"] == level)]

    print("\n例子 1：300 万、首付 30%、利率 4.2%、30 年、月租 5000、空置 1 个月")
    r = analyze([mk(4, "北京", "望京", 89, 300, 30, 4.2, 30, 5000, 3, 1, 5, 3)])
    x = r["rows"][0]
    ok(x["total"] == D("3000000"), f"总价 = 300 万 × 10000 = {x['total']}（应 3000000）")
    ok(x["down"] == D("900000.00"), f"首付 = 300 万 × 30% = {x['down']}（应 900000）")
    ok(x["loan"] == D("2100000.00"), f"贷款额 = 300 万 − 90 万 = {x['loan']}（应 2100000）")
    ok(x["n"] == 360, f"n = 30 × 12 = {x['n']}（应 360）")
    ok(close(x["payment"], "10269.36", "0.01"), f"等额本息月供 = {x['payment']:.2f}（应 10269.36）")
    ok(close(x["interest"], "1596969.83", "0.02"), f"总利息 = {x['interest']:.2f}（应 1596969.83）")
    ok(x["annual_rent"] == D("55000.00"), f"年租金 = 5000 × (12 − 1) = {x['annual_rent']}（应 55000）")
    ok(x["annual_fee"] == D("3204.00"), f"年物业费 = 3 × 89 × 12 = {x['annual_fee']}（应 3204）")
    ok(close(x["net_yield"], "1.73", "0.01"), f"净回报率 = (55000 − 3204) ÷ 3000000 = {x['net_yield']:.2f}%（应 1.73%）")
    ok(x["price_rent"] == D("50.00"), f"租售比 = 300 万 ÷ 6 万 = {x['price_rent']}（应 50）")
    ok(close(x["hold_cost"], "4657989.83", "0.02"), f"持有总成本 = 90 万 + 月供 × 360 + 3204 × 5 + 4.5 万 = {x['hold_cost']:.2f}（应 4657989.83）")
    ok(close(x["break_even"], "11.05", "0.01"), f"平衡涨幅 = (总成本 ÷ 总价 − 1) ÷ 5 = {x['break_even']:.2f}%（应 11.05%）")
    ok(x["complete"], "关键字段齐全，标记为可完整测算")

    print("\n例子 2：空置 6 个月、全款、预期涨幅比较")
    r2 = analyze([mk(4, "上海", "张江", 89, 300, 30, 4.2, 30, 5000, 3, 6, 5, 3)])
    ok(r2["rows"][0]["annual_rent"] == D("30000.00"),
       f"空置 6 个月 → 年租金 5000 × 6 = {r2['rows'][0]['annual_rent']}（应 30000）")
    ok(close(r2["rows"][0]["net_yield"], "0.89", "0.01"),
       f"净回报率 = (30000 − 3204) ÷ 3000000 = {r2['rows'][0]['net_yield']:.2f}%（应 0.89%）")
    r2b = analyze([mk(4, "上海", "张江", 89, 300, 100, 4.2, 30, 5000, 3, 1, 5, 3)])
    xb = r2b["rows"][0]
    ok(xb["loan"] == 0 and xb["payment"] == 0 and xb["interest"] == 0,
       "全款：贷款额、月供、总利息都是 0")
    ok(close(xb["break_even"], "0.41", "0.01"),
       f"全款平衡涨幅 = (3061020 ÷ 3000000 − 1) ÷ 5 = {xb['break_even']:.2f}%（应 0.41%）")
    ok(xb["covers"] is True, "预期涨幅 3% ≥ 0.41% → 能覆盖成本（covers=True）")

    print("\n例子 3：租金为负、利率 0、利率 16、面积 0、首付 0、首付 110、空置 13")
    bad = mk(4, "广州", "天河", 0, 300, 0, 0, 30, -100, 3, 13, 5, 3)
    rb = analyze([bad])
    ok(len(find(rb, "面积是 0", "✘")) == 1, "面积 0 → ✘")
    ok(len(find(rb, "首付比例 0%", "✘")) == 1, "首付比例 0 → ✘")
    ok(len(find(rb, "贷款利率 0%", "✘")) == 1, "利率 0 → ✘")
    ok(len(find(rb, "月租金是负数", "✘")) == 1, "租金 -100 → ✘")
    ok(len(find(rb, "超过 12", "⚠")) == 1, "空置 13 个月 → ⚠")
    rb2 = analyze([mk(4, "广州", "天河", 89, 300, 110, 16, 30, 5000, 3, 1, 5, 3)])
    ok(len(find(rb2, "首付比例 110%", "✘")) == 1, "首付比例 110 → ✘")
    ok(len(find(rb2, "贷款利率 16%", "✘")) == 1, "利率 16 → ✘")
    ok(len(find(rb2, "贷款利率空着", "✘")) == 0, "利率 0 不算缺失，单独报越界")

    print("\n例子 4：总价与单价不符")
    r4 = analyze([mk(4, "武汉", "光谷", 89, 150, 30, 3.8, 30, 2200, 2.2, 2, 5, 2, unit_given=18000)])
    ok(len(find(r4, "总价与单价不符", "⚠")) == 1,
       f"150 万 ÷ 89 = {r4['rows'][0]['unit_calc']:,.2f}，表里 18000 → 报不符")
    r4b = analyze([mk(4, "武汉", "光谷", 89, 150, 30, 3.8, 30, 2200, 2.2, 2, 5, 2, unit_given=16854)])
    ok(not find(r4b, "总价与单价不符"), "单价 16854 与 16853.93 只差 0.07 → 不报")

    print("\n例子 5：城市汇总与排序")
    rows5 = [
        mk(4, "北京", "A", 100, 600, 30, 4.2, 30, 8000, 4, 1, 5, 3),
        mk(5, "北京", "B", 80, 400, 30, 4.2, 30, 5000, 4, 1, 5, 3),
        mk(6, "成都", "C", 100, 200, 30, 3.8, 30, 3000, 2.5, 1, 5, 2),
    ]
    r5 = analyze(rows5)
    cities = {c["city"]: c for c in r5["cities"]}
    ok(cities["北京"]["n"] == 2, "北京 2 套")
    ok(close(cities["北京"]["avg_price"], "55000", "0.01"),
       f"北京均价 = (60000 + 50000) ÷ 2 = {cities['北京']['avg_price']:,.2f}（应 55000）")
    ok(r5["cities"][0]["city"] == "北京", "按均价从高到低：北京排第一")
    ok(r5["n"] == 3 and r5["complete"] == 3, "3 套都能完整测算")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：首付、贷款、等额本息月供、总利息、年租金、物业费、净回报率、租售比、"
          "持有总成本、平衡涨幅、全款、越界校验、单价不符、城市汇总都对。")
    return 0


# ---------- 示例 ----------

SAMPLE_ROWS = [
    # (城市, 小区, 面积, 总价万元, 单价元/㎡, 首付%, 利率%, 年限, 月租, 物业费, 空置月, 持有年, 预期涨幅%)
    ("北京", "朝阳·望京", 89, 620, 69663, 35, 4.2, 30, 7500, 4.5, 1, 5, 3),
    ("北京", "海淀·中关村", 72, 580, 80556, 40, 4.1, 25, 7800, 5.0, 0.5, 5, 3.5),
    ("上海", "浦东·张江", 95, 560, 58947, 35, 4.0, 30, 7000, 4.0, 1, 5, 2.5),
    ("杭州", "西湖·文三", 88, 320, 36364, 30, 3.9, 30, 4200, 3.2, 1, 5, 2),
    ("成都", "高新·天府", 100, 180, 18000, 30, 3.7, 30, 2800, 2.5, 1, 5, 2),
    ("武汉", "光谷·关山", 89, 150, 18000, 30, 3.8, 30, 2200, 2.2, 2, 5, 2),
    ("重庆", "渝北·龙溪", 110, 120, 10000, 20, 3.6, 30, 1800, 2.0, 3, 5, 1.5),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    base = Path(a.out).expanduser() if getattr(a, "out", None) else (
        Path(a.out_dir).expanduser() if getattr(a, "out_dir", None) else Path.cwd())
    out = base if base.suffix.lower() == ".xlsx" else base / "房源表.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "房源表"
    ws["A1"] = "房源表（示例，城市、小区、价格、租金都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = "一行一套房；总价按万元填，面积按 ㎡，月租金按元，物业费按元/㎡/月。"
    head = ["城市", "小区", "面积", "总价万元", "单价元/㎡", "首付比例%", "贷款利率%",
            "贷款年限", "月租金元", "物业费元/㎡/月", "空置月数/年", "持有年限", "预期年涨幅%"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([9, 18, 8, 11, 13, 12, 12, 10, 11, 16, 13, 9, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "7 套房、5 个城市：北京 2 套，上海、杭州、成都、武汉、重庆各 1 套。",
        "北京望京 620 万 ÷ 89 ㎡ = 69662.92，表里写 69663，四舍五入对得上。",
        "武汉关山 150 万 ÷ 89 ㎡ = 16853.93，表里写 18000，总价与单价不符。",
        "重庆龙溪 120 万 ÷ 110 ㎡ = 10909.09，表里写 10000，总价与单价不符。",
        "北京中关村空置 0.5 个月，用来演示小数空置和全年租金。",
        "利率 0、租金为负、面积 0、首付越界这些数据错误，跑 check 看内置自检。",
        "跑 calc 房源表.xlsx 看测算表、城市对比、汇总。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 88

    wb.save(str(out))
    print(f"已存：{out}（房源表 7 套 + 说明）")
    print("故意留的：武汉、重庆两套总价与单价不符；北京两套、上海一套、杭州成都武汉重庆各一套，"
          "空置 0.5–3 个月。")
    print("\n接着跑：calc 房源表.xlsx　（默认契税 1.5%）")
    print("　　　　calc 房源表.xlsx --deed-tax 1　（契税按 1% 算）")
    print("　　　　check 房源表.xlsx　（同一份表，带体检输出）")
    print("　　　　check　（内置例子自检）")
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
    p = argparse.ArgumentParser(prog="fang_chan.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("calc", help="测算持有成本、租售比，出测算表、城市对比、汇总三份 Excel")
    c.add_argument("file", help="房源表.xlsx")
    c.add_argument("--sheet", help="房源在第几张表（默认找「房源表」）")
    c.add_argument("--deed-tax", help="契税税率 %%，默认 1.5，比如 1 或 3")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="带文件=体检并出表；不带=内置例子自检")
    c.add_argument("file", nargs="?", help="房源表.xlsx；不写就跑内置例子")
    c.add_argument("--sheet", help="房源在第几张表")
    c.add_argument("--deed-tax", help="契税税率 %%")
    c.add_argument("--out-dir", help="输出到哪个目录")

    c = s.add_parser("sample", help="造示例：房源表 7 套，含单价不符等 2 类问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    return hk.run(p, {"calc": cmd_calc, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
