"""需求预测与备货建议：读历史销量（SKU、日期、数量）和提前期 / 服务水平参数，按月（或周、日）
汇总，用移动平均、加权移动平均、指数平滑算未来 N 期预测，算预测误差（MAD / MAPE / RMSE），
按需求波动和提前期算安全库存和再订货点，出预测 Excel、误差对比和备货建议。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import math
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("需求预测是排产和备货的参考：移动平均、指数平滑只看历史销量，不认促销计划、竞品动作和断货；"
            "安全库存按正态假设估算，服务水平越高备货越多。结论要结合在手订单、产能和资金一起定。")

DEFAULT_WINDOW = 3
DEFAULT_WEIGHTS = "1,2,3"
DEFAULT_ALPHA = 0.5
DEFAULT_PERIODS = 3
DEFAULT_SERVICE = 0.95
DEFAULT_LEAD = 4

# 服务水平 → 安全系数（标准正态分位数，按最接近的档取）
Z_TABLE = [(0.50, 0.00), (0.60, 0.25), (0.70, 0.52), (0.75, 0.67), (0.80, 0.84),
           (0.85, 1.04), (0.90, 1.28), (0.925, 1.44), (0.95, 1.65), (0.96, 1.75),
           (0.975, 1.96), (0.98, 2.05), (0.99, 2.33), (0.995, 2.58), (0.999, 3.09)]

# ---------- 表头 ----------

SALES_ALIASES = {
    "date": ("日期", "月份", "年月", "期间", "统计期", "销售日期", "出库日期", "时间", "账期"),
    "sku": ("sku", "商品", "产品", "货号", "品名", "商品名称", "型号", "商品编码", "单品", "物料"),
    "qty": ("数量", "销量", "销售数量", "出库数量", "需求", "需求数量", "件数", "发货数量", "消耗量"),
    "stock": ("库存", "现有库存", "期末库存", "在库", "库存数量", "可用库存"),
}
SALES_ORDER = ["date", "sku", "qty", "stock"]
SALES_NAME = {"date": "日期", "sku": "SKU", "qty": "数量", "stock": "库存"}

STOCK_ALIASES = {
    "sku": ("sku", "商品", "产品", "货号", "品名", "商品名称", "型号", "商品编码", "物料"),
    "stock": ("库存", "现有库存", "期末库存", "在库", "库存数量", "可用库存"),
}
STOCK_ORDER = ["sku", "stock"]

METHODS = ("ma", "wma", "es")
METHOD_CN = {"ma": "移动平均", "wma": "加权移动平均", "es": "指数平滑"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
MONTH_RE = re.compile(r"^\s*(?P<y>\d{4})\s*[-/.年]\s*(?P<m>\d{1,2})\s*月?\s*$")
YM_RE = re.compile(r"^\s*(?P<y>\d{4})(?P<m>\d{2})\s*$")
EXCEL_EPOCH = date(1899, 12, 30)


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def norm_text(s):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(s or "")).lower())


def clean_text(v):
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


# ---------- 读表 ----------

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


def score_sales(cols):
    s = len(cols)
    if "date" not in cols:
        return 0
    s += 3
    if "qty" in cols:
        s += 4
    if "sku" in cols:
        s += 2
    return s


def score_stock(cols):
    s = len(cols)
    if "stock" not in cols:
        return 0
    s += 4
    if "sku" in cols:
        s += 2
    return s


def find_header(rows, aliases, order, scorer):
    best = (-1, None, {})
    for i, r in enumerate(rows[:20]):
        cols = detect_columns(r, aliases, order)
        sc = scorer(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet / --stock-sheet")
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
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    s = s.replace("元", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)", s)
    if not m:
        return None
    x = float(m.group(1))
    return -x if neg else x


def parse_period(v, freq):
    """返回 (排序用的键, 显示用的标签)。月份键是 (年, 月)，周和日的键是周一 / 当天日期。"""
    d = parse_date(v)
    month_only = False
    if d is None and isinstance(v, str):
        s = v.strip()
        m = MONTH_RE.match(s) or YM_RE.match(s)
        if m:
            try:
                d = date(int(m.group("y")), int(m.group("m")), 1)
                month_only = True
            except ValueError:
                d = None
    if d is None and isinstance(v, (int, float)) and not isinstance(v, bool):
        x = int(v)
        if 190001 <= x <= 210012:
            try:
                d = date(x // 100, x % 100, 1)
                month_only = True
            except ValueError:
                d = None
    if d is None:
        return None, None
    if freq == "month":
        return (d.year, d.month), f"{d.year}-{d.month:02d}"
    if month_only:      # 只写了月份，落到周/日上没法定位
        return None, None
    if freq == "week":
        mon = d - timedelta(days=d.weekday())
        iso = d.isocalendar()
        return mon, f"{iso[0]}-W{iso[1]:02d}"
    return d, d.isoformat()


def label_of(key, freq):
    if freq == "month":
        return f"{key[0]}-{key[1]:02d}"
    if freq == "week":
        iso = key.isocalendar()
        return f"{iso[0]}-W{iso[1]:02d}"
    return key.isoformat()


def next_key(key, freq):
    if freq == "month":
        y, m = key
        return (y + 1, 1) if m == 12 else (y, m + 1)
    return key + timedelta(days=7 if freq == "week" else 1)


def shift_key(key, freq, n):
    k = key
    for _ in range(n):
        k = next_key(k, freq)
    return k


def fmt_num(x, nd=2):
    return "—" if x is None else f"{x:,.{nd}f}"


def pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def clip(s, n):
    s = "" if s is None else str(s)
    return s if len(s) <= n else s[: n - 1] + "…"


# ---------- 算法 ----------

def ma_next(vals, window):
    """返回 (下一期预测, 是否用了不满 window 期)"""
    k = min(window, len(vals))
    if k <= 0:
        return None, False
    return sum(vals[-k:]) / k, k < window


def wma_next(vals, weights):
    k = min(len(weights), len(vals))
    if k <= 0:
        return None, False
    w = weights[-k:]
    s = sum(v * d for v, d in zip(vals[-k:], w))
    return s / sum(w), k < len(weights)


def es_next(vals, alpha, init=None):
    """下一期预测：F(t+1) = α × A(t) + (1 − α) × F(t)，初值默认取首期实际"""
    if not vals:
        return None
    f = float(vals[0]) if init is None else float(init)
    for v in vals[1:]:
        f = alpha * v + (1 - alpha) * f
    return f


def one_step(vals, kind, p):
    if not vals:
        return None
    if kind == "ma":
        return ma_next(vals, p["window"])[0]
    if kind == "wma":
        return wma_next(vals, p["weights"])[0]
    return es_next(vals, p["alpha"], p["init"])


def multi_step(vals, kind, p, n):
    out, work = [], list(vals)
    for _ in range(n):
        v = one_step(work, kind, p)
        out.append(v)
        work.append(v)
    return out


def backtest(vals, kind, p):
    """对每一期用之前的数据做一步预测，返回 [(期序号, 预测)]"""
    pairs = []
    for t in range(1, len(vals)):
        v = one_step(vals[:t], kind, p)
        if v is not None:
            pairs.append((t, v))
    return pairs


def errors_of(vals, pairs):
    errs = [pred - vals[t] for t, pred in pairs]
    n = len(errs)
    if not n:
        return {"n": 0, "mad": None, "mape": None, "rmse": None, "bias": None}
    mad = sum(abs(e) for e in errs) / n
    rmse = math.sqrt(sum(e * e for e in errs) / n)
    bias = sum(errs) / n
    nz = [abs(pred - vals[t]) / abs(vals[t]) for t, pred in pairs if vals[t] and abs(vals[t]) > 1e-12]
    mape = sum(nz) / len(nz) if nz else None
    return {"n": n, "mad": mad, "mape": mape, "rmse": rmse, "bias": bias}


def stdev(vals):
    n = len(vals)
    if n < 2:
        return 0.0
    mean = sum(vals) / n
    return math.sqrt(sum((v - mean) ** 2 for v in vals) / (n - 1))


def z_of(service):
    """按最接近的服务水平档取安全系数"""
    best = min(Z_TABLE, key=lambda x: abs(x[0] - service))
    return best[1]


def safety_stock(sigma, z, lead):
    return z * sigma * math.sqrt(max(lead, 0))


def lead_demand(forecasts, lead):
    """提前期内的需求 = 下一期预测 × 提前期"""
    if not forecasts or lead <= 0:
        return 0.0
    return forecasts[0] * lead


# ---------- 汇总 ----------

def build_series(recs, freq):
    groups, sku_name = {}, {}
    for rec in recs:
        sku = rec["sku"]
        groups.setdefault(sku, {})
        groups[sku][rec["key"]] = groups[sku].get(rec["key"], 0.0) + rec["qty"]
        sku_name.setdefault(sku, rec["sku_label"])
    out = []
    for sku, d in groups.items():
        keys = sorted(d)
        filled = [keys[0]]
        while filled[-1] < keys[-1] and len(filled) < 5000:
            filled.append(next_key(filled[-1], freq))
        vals = [d.get(k, 0.0) for k in filled]
        out.append({"sku": sku_name[sku] or "全部", "keys": filled,
                    "labels": [label_of(k, freq) for k in filled], "vals": vals,
                    "gaps": len(filled) - len(keys)})
    out.sort(key=lambda s: s["sku"])
    return out


def analyze_series(s, opt):
    vals = s["vals"]
    methods = {}
    for kind in METHODS:
        p = params_of(opt, kind)
        pairs = backtest(vals, kind, p)
        fc = multi_step(vals, kind, p, opt["periods"])
        need = {"ma": opt["window"], "wma": len(opt["weights"]), "es": 1}[kind]
        methods[kind] = {"forecasts": fc, "err": errors_of(vals, pairs),
                         "short": len(vals) < need, "need": need}
    best = None
    for kind in METHODS:
        e = methods[kind]["err"]
        key = (e["mape"] if e["mape"] is not None else 9.99, e["mad"] if e["mad"] is not None else 9e9)
        if best is None or key < best[0]:
            best = (key, kind)
    chosen = opt["use"] if opt["use"] != "best" else best[1]
    m = methods[chosen]
    sigma = opt["sigma"] if opt["sigma"] is not None else stdev(vals)
    z = z_of(opt["service"])
    ss = safety_stock(sigma, z, opt["lead"])
    fcs = m["forecasts"]
    ld = lead_demand(fcs, opt["lead"])
    rop = ld + ss
    return {"sku": s["sku"], "labels": s["labels"], "keys": s["keys"], "vals": vals, "gaps": s["gaps"],
            "methods": methods, "best": best[1], "chosen": chosen,
            "sigma": sigma, "z": z, "ss": ss, "lead_demand": ld, "rop": rop,
            "next": fcs[0] if fcs else None}


def params_of(opt, kind):
    return {"window": opt["window"], "weights": opt["weights"],
            "alpha": opt["alpha"], "init": opt["init"]}


def analyze(series, opt, stocks):
    out = []
    for s in series:
        r = analyze_series(s, opt)
        st = stocks.get(norm_text(r["sku"]))
        r["stock"] = st
        target = r["rop"] + (r["next"] or 0)
        r["target"] = target
        if st is None:
            r["need"] = target
            r["status"] = "未给库存，按目标库存参考"
        else:
            r["need"] = max(0.0, target - st)
            if st <= r["ss"]:
                r["status"] = "低于安全库存，尽快补"
            elif st <= r["rop"]:
                r["status"] = "低于再订货点，安排补货"
            else:
                r["status"] = "库存充足"
        out.append(r)
    return out


# ---------- 打印 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(0, n - dw(s))
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.%]+", str(v)))))
                        for i, v in enumerate(r)))


# ---------- Excel ----------

def sheet_title(ws, title, lines):
    from openpyxl.styles import Alignment, Font
    ws["A1"] = title
    ws["A1"].font = Font(bold=True, size=13)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical="top")
    return len(lines) + 3


def table(ws, row, head, data, widths=None, fills=None, fmt=None):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    fill = PatternFill("solid", fgColor="DCE6F1")
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, r in enumerate(data, row + 1):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if fmt and (j - 1) in fmt and isinstance(v, (int, float)) and not isinstance(v, bool):
                c.number_format = fmt[j - 1]
        if fills:
            mark = fills.get(i - row - 1)
            if mark:
                for j in range(1, len(head) + 1):
                    ws.cell(i, j).fill = mark
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(row + 1, 2)
    return row + len(data) + 2


def write_book(out, res, opt, meta, freq, issues=()):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="C6EFCE")

    wb = Workbook()
    ws = wb.active
    ws.title = "预测"
    lines = [f"SKU {len(res)} 个；每期 1 个周期（{ {'month': '月', 'week': '周', 'day': '日'}[freq] }）；"
             f"预测未来 {opt['periods']} 期"]
    lines += meta
    row = sheet_title(ws, "需求预测", lines)
    head = ["SKU", "期间", "类型", "实际销量", "移动平均", "加权移动平均", "指数平滑"]
    data = []
    for r in res:
        # 一行一期：历史行带一步预测，预测行只带未来
        for i, lab in enumerate(r["labels"]):
            one = [one_step(r["vals"][:i], kind, params_of(opt, kind)) if i >= 1 else None
                   for kind in METHODS]
            data.append([r["sku"], lab, "历史", r["vals"][i]] + one)
        for j, lab in enumerate(r["labels_future"]):
            data.append([r["sku"], lab, "预测", None] + [r["methods"][k]["forecasts"][j] for k in METHODS])
    table(ws, row, head, data, [16, 12, 8, 12, 12, 14, 12], None,
          {3: "#,##0.##", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00"})

    ws2 = wb.create_sheet("误差对比")
    row = sheet_title(ws2, "预测误差对比（一步预测回测，MAPE 只算实际不为 0 的期）",
                      ["MAD 是平均绝对误差，MAPE 是平均绝对百分比误差，RMSE 对大误差更敏感，"
                       "偏差为正说明系统性低估。按 MAPE 从小到大推荐。"])
    head = ["SKU", "方法", "对比期数", "MAD", "MAPE", "RMSE", "平均偏差", "推荐", "备注"]
    data = []
    for r in res:
        for kind in METHODS:
            m = r["methods"][kind]
            e = m["err"]
            note = (f"历史 {len(r['vals'])} 期，不足 {m['need']} 期，按 {min(len(r['vals']), m['need'])} 期算"
                    if m["short"] else "")
            data.append([r["sku"], METHOD_CN[kind], e["n"], e["mad"], e["mape"], e["rmse"], e["bias"],
                         "★" if kind == r["chosen"] else "", note])
    table(ws2, row, head, data, [16, 14, 9, 10, 10, 10, 10, 6, 26], None,
          {3: "#,##0", 4: "#,##0.00", 5: "0.0%", 6: "#,##0.00", 7: "#,##0.00"})

    ws3 = wb.create_sheet("备货建议")
    row = sheet_title(ws3, "安全库存与再订货点",
                      ["安全库存 = z × 需求标准差 × √提前期；再订货点 = 提前期需求 + 安全库存；"
                       "目标库存 = 再订货点 + 下一期预测，建议补货 = 目标库存 − 现有库存。"])
    head = ["SKU", "推荐方法", "下期预测", "未来各期合计", "需求标准差", "服务水平", "安全系数z",
            "提前期(期)", "提前期需求", "安全库存", "再订货点", "现有库存", "目标库存", "建议补货", "状态"]
    data = [[r["sku"], METHOD_CN[r["chosen"]], r["next"], sum(r["methods"][r["chosen"]]["forecasts"]),
             r["sigma"], opt["service"], r["z"], opt["lead"], r["lead_demand"], r["ss"], r["rop"],
             r["stock"], r["target"], r["need"], r["status"]] for r in res]
    fills = {}
    for i, r in enumerate(res):
        if r["status"].startswith("低于安全"):
            fills[i] = red
        elif r["status"].startswith("低于再订"):
            fills[i] = yellow
        elif r["status"] == "库存充足":
            fills[i] = green
    table(ws3, row, head, data, [16, 14, 10, 12, 10, 9, 9, 10, 10, 10, 10, 10, 10, 10, 22], fills,
          {2: "#,##0.##", 3: "#,##0.00", 4: "#,##0.00", 5: "0.0%", 6: "0.00", 7: "#,##0",
           8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00",
           13: "#,##0.00"})

    ws4 = wb.create_sheet("口径说明")
    lines = [
        "需求预测与备货建议 · 口径说明",
        "",
        "一、期间怎么汇总",
        "按 --period（默认 month）把销量汇总成期间序列：一个月一行、一周一行或一天一行。"
        "SKU 之间互不影响，没写 SKU 的按「全部」算一个序列。",
        "首期和末期之间的空档按 0 补（中间那个月没卖就是 0），首期之前、末期之后不补。",
        "",
        "二、三种预测方法",
        f"移动平均（MA）：下一期 = 最近 {opt['window']} 期的平均；历史不足 {opt['window']} 期时按实际期数算，并在表里标注。",
        "加权移动平均（WMA）：权重 " + "/".join(f"{w:g}" for w in opt["weights"])
        + " 从旧到新，越近的期权重越大；下一期 = Σ(销量 × 权重) ÷ Σ权重。",
        f"指数平滑（ES）：F(t+1) = α × A(t) + (1 − α) × F(t)，α 默认 {opt['alpha']:g}，"
        "初值默认取首期实际（--init 可指定）。α 越大越跟着最近一期走。",
        "多期预测：把上一期的预测值当成实际值继续迭代（MA / WMA / ES 都这么算），所以期数越多越平。",
        "",
        "三、误差",
        "对每一期都用它之前的数据做一步预测，和实际值比：MAD = 平均绝对误差；"
        "MAPE = 平均绝对百分比误差（只用实际不为 0 的期，避免除零）；RMSE = 均方根误差；"
        "平均偏差为正说明系统性高估（一直报多了），为负说明低估。推荐 MAPE 最小的那个方法，MAPE 相同再看 MAD。",
        "",
        "四、安全库存和再订货点",
        "需求标准差 σ：默认用历史各期销量的样本标准差（n − 1），--sigma 可以直接指定。",
        "安全系数 z：按服务水平查标准正态分位数，90% → 1.28、95% → 1.65、97.5% → 1.96、99% → 2.33，"
        "填了别的服务水平就取最接近的一档。",
        "安全库存 = z × σ × √提前期；提前期需求 = 下一期预测 × 提前期；"
        "再订货点 = 提前期需求 + 安全库存。",
        "目标库存 = 再订货点 + 下一期预测；建议补货 = 目标库存 − 现有库存（不给库存就填目标库存，供参考）。",
        "",
        "五、手算例子",
        "历史 1 月 100、2 月 120、3 月 140：",
        "移动平均 3 期 → 4 月 = (100 + 120 + 140) ÷ 3 = 120。",
        "加权移动平均 1/2/3 → (100×1 + 120×2 + 140×3) ÷ 6 = 760 ÷ 6 = 126.67。",
        "指数平滑 α = 0.5、初值 100：F2 = 0.5×100 + 0.5×100 = 100，F3 = 0.5×120 + 0.5×100 = 110，"
        "4 月 = 0.5×140 + 0.5×110 = 125。",
        "安全库存：z = 1.65（95%）、σ = 10、提前期 4 期 → 1.65 × 10 × √4 = 33.0；"
        "再订货点 = 4 × 120 + 33 = 513。",
        "",
        "六、注意",
        DISCLAIM,
    ]
    if issues:
        lines += ["", "七、数据问题"]
        for lv, who, what, fix in issues:
            lines.append(f"{lv} {who}：{what}。怎么改：{fix}")
    ws4["A1"] = "口径说明"
    ws4["A1"].font = Font(bold=True, size=13)
    for i, t in enumerate(lines[1:], 2):
        c = ws4.cell(i, 1, t)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    ws4.column_dimensions["A"].width = 120

    wb.save(str(out))


# ---------- 读入 ----------

def profile(sheets, aliases, order, scorer):
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows, aliases, order, scorer)
        if hrow is None:
            continue
        sc = scorer(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def parse_sales(rows, hrow, cols, freq):
    recs, issues = [], []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        nz = [str(v).strip() for v in row if str(v if v is not None else "").strip()]
        if not nz:
            continue
        if re.match(r"^(合计|小计|总计|累计|本页合计|本页小计)", nz[0]):
            continue
        key, lab = parse_period(g("date"), freq)
        if key is None:
            issues.append(("✘", "第 %d 行" % (i + 1), "日期认不出：" + clip(clean_text(g("date")), 20),
                           "日期写 2026-01-05 或 2026-01（月份），要带年份"))
            continue
        qty = to_num(g("qty")) if "qty" in cols else None
        if qty is None:
            issues.append(("✘", "第 %d 行" % (i + 1), "数量空着或认不出", "补数量（销量）列"))
            continue
        if qty < 0:
            issues.append(("⚠", "第 %d 行" % (i + 1), "数量是负数", "退货单独列出来，或者确认是不是录反了"))
        recs.append({"row": i + 1, "key": key, "label": lab,
                     "sku": norm_text(g("sku")), "sku_label": clean_text(g("sku")),
                     "qty": qty})
    return recs, issues


def parse_stock(rows, hrow, cols):
    stocks, issues = {}, []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        nz = [str(v).strip() for v in row if str(v if v is not None else "").strip()]
        if not nz:
            continue
        sku = norm_text(g("sku"))
        v = to_num(g("stock"))
        if v is None:
            issues.append(("⚠", "第 %d 行" % (i + 1), "库存空着或认不出", "填数量，或者删掉这一行"))
            continue
        stocks[sku] = v
    return stocks, issues


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    p = profile(sheets, SALES_ALIASES, SALES_ORDER, score_sales)
    if p is None:
        raise hk.UserError("没认出表头：至少要有日期和数量两列（表头写月份、销量、销售数量也认）")
    _, name, rows, hrow, cols = p
    if "date" not in cols:
        raise hk.UserError("没认出日期列：表头写成 日期 / 月份 / 期间")
    if "qty" not in cols:
        raise hk.UserError("没认出数量列：表头写成 数量 / 销量 / 销售数量")
    recs, issues = parse_sales(rows, hrow, cols, a.period)
    if not recs:
        raise hk.UserError("表头认出来了，但一行销量也没读到：检查是不是从表头下面就开始空着")

    stocks, sissues = {}, []
    if getattr(a, "stock_file", None):
        sf = hk.need_file(a.stock_file, ".xlsx", ".xlsm", ".csv", ".xls")
        ss = open_book(sf, getattr(a, "stock_sheet", None))
        sp = profile(ss, STOCK_ALIASES, STOCK_ORDER, score_stock)
        if sp is None:
            raise hk.UserError("库存表没认出表头：要 SKU 和 库存 两列")
        stocks, sissues = parse_stock(sp[2], sp[3], sp[4])
    return {"file": f, "sheet": name, "cols": cols, "recs": recs,
            "stocks": stocks, "issues": issues + sissues}


def opt_of(a):
    weights = [float(x) for x in re.split(r"[,，/\s]+", str(a.weights)) if x.strip()]
    if not weights or any(w <= 0 for w in weights):
        raise hk.UserError("--weights 要写正数，比如 1,2,3")
    if not 0 < a.alpha <= 1:
        raise hk.UserError("--alpha 在 0 到 1 之间，常用 0.2–0.5")
    if a.window < 1:
        raise hk.UserError("--window 至少 1 期")
    if a.periods < 1:
        raise hk.UserError("--periods 至少 1 期")
    if a.lead < 0:
        raise hk.UserError("--lead 不能是负数")
    if not 0.5 <= a.service < 1:
        raise hk.UserError("--service 是服务水平，写在 0.5 到 1 之间，比如 0.95")
    return {"window": a.window, "weights": weights, "alpha": a.alpha, "init": a.init,
            "periods": a.periods, "service": a.service, "lead": a.lead,
            "sigma": a.sigma, "use": a.use}


def extra_issues(res, opt):
    out = []
    for r in res:
        m = r["methods"][r["chosen"]]
        if m["short"]:
            out.append(("·", r["sku"],
                        f"历史只有 {len(r['vals'])} 期，{METHOD_CN[r['chosen']]} 要 {m['need']} 期，"
                        f"按可用的 {min(len(r['vals']), m['need'])} 期算",
                        "历史期数越多预测越稳，最好有 6 期以上"))
        if r["gaps"]:
            out.append(("·", r["sku"], f"中间有 {r['gaps']} 个期间没有销量，按 0 补",
                        "如果是断货或没上架，补 0 会拉低预测；确认后再跑"))
        if len(r["vals"]) < 3:
            out.append(("⚠", r["sku"], "历史不到 3 期，预测只能当参考",
                        "至少给 3 期数据，6–12 期更稳"))
    if opt["sigma"] is None and any(stdev(r["vals"]) == 0 for r in res):
        out.append(("·", "整表", "有 SKU 的历史销量没有波动（σ = 0），安全库存按 0 算",
                    "销量平稳是好事；如果数据太少导致 σ 为 0，再多给几期"))
    return out


# ---------- 命令 ----------

def cmd_forecast(a):
    d = load(a)
    opt = opt_of(a)
    series = build_series(d["recs"], a.period)
    res = analyze(series, opt, d["stocks"])
    issues = d["issues"] + extra_issues(res, opt)
    if d["stocks"]:
        miss = [r["sku"] for r in res if r["stock"] is None]
        if miss:
            issues.append(("⚠", "库存表", f"{len(miss)} 个 SKU 在库存表里没对上："
                           + "、".join(clip(x, 10) for x in miss[:5]),
                           "核对 SKU 写法：大小写和空格会自动统一，但中间的横线、前缀要一致"))

    freq_cn = {"month": "月", "week": "周", "day": "日"}[a.period]
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "需求预测.xlsx")
    meta = [f"数据来源：{d['file'].name}（工作表「{d['sheet']}」）{len(d['recs'])} 行，按{freq_cn}汇总成 {len(res)} 个 SKU 序列",
            f"方法：移动平均 {opt['window']} 期、加权移动平均 {'/'.join(f'{w:g}' for w in opt['weights'])}、"
            f"指数平滑 α={opt['alpha']:g}；预测 {opt['periods']} 期",
            f"服务水平 {opt['service']:.1%}（z={z_of(opt['service'])}）、提前期 {opt['lead']} 期"
            + ("、σ 用 --sigma 指定" if opt["sigma"] is not None else "、σ 用历史样本标准差")]

    # 未来期间标签
    for r in res:
        r["labels_future"] = [label_of(shift_key(r["keys"][-1], a.period, i + 1), a.period)
                              for i in range(opt["periods"])]

    write_book(out, res, opt, meta, a.period, issues)

    print(f"读表：{d['file'].name}（工作表「{d['sheet']}」）{len(d['recs'])} 行销量；"
          f"按{freq_cn}汇总成 {len(res)} 个 SKU 序列")
    print("认出列：" + "、".join(SALES_NAME[c] for c in SALES_ORDER if c in d["cols"])
          + (f"；库存 {len(d['stocks'])} 个 SKU" if d["stocks"] else ""))
    print(f"方法：MA{opt['window']} / WMA {'/'.join(f'{w:g}' for w in opt['weights'])} / "
          f"ES α={opt['alpha']:g}　预测 {opt['periods']} 期　服务水平 {opt['service']:.1%}"
          f"（z={z_of(opt['service'])}）　提前期 {opt['lead']} 期")

    print(f"\n一、下期预测（按{freq_cn}）")
    print_table(["SKU", "历史期数", "最近实际", "移动平均", "加权移动", "指数平滑", "推荐"],
                [[clip(r["sku"], 14), len(r["vals"]), fmt_num(r["vals"][-1]), fmt_num(r["methods"]["ma"]["forecasts"][0]),
                  fmt_num(r["methods"]["wma"]["forecasts"][0]), fmt_num(r["methods"]["es"]["forecasts"][0]),
                  METHOD_CN[r["chosen"]]] for r in res])

    print("\n二、误差对比（一步预测回测）")
    rows = []
    for r in res:
        for kind in METHODS:
            e = r["methods"][kind]["err"]
            rows.append([clip(r["sku"], 12), METHOD_CN[kind], e["n"], fmt_num(e["mad"]),
                         pct(e["mape"]), fmt_num(e["rmse"]), ("★" if kind == r["chosen"] else "")])
    print_table(["SKU", "方法", "期数", "MAD", "MAPE", "RMSE", "推荐"], rows)
    print("  MAPE 只算实际销量不为 0 的期；推荐 MAPE 最小的方法。")

    print("\n三、安全库存与再订货点")
    print_table(["SKU", "推荐方法", "σ", "安全库存", "提前期需求", "再订货点", "现有库存", "建议补货", "状态"],
                [[clip(r["sku"], 12), METHOD_CN[r["chosen"]], fmt_num(r["sigma"]), fmt_num(r["ss"]),
                  fmt_num(r["lead_demand"]), fmt_num(r["rop"]),
                  "—" if r["stock"] is None else fmt_num(r["stock"]), fmt_num(r["need"]), r["status"]]
                 for r in res])

    if issues:
        print(f"\n数据问题（{len(issues)} 条）")
        for lv, who, what, fix in issues[:10]:
            print(f"  {lv} {who}：{what}")
            print(f"     怎么改：{fix}")
        if len(issues) > 10:
            print(f"  （还有 {len(issues) - 10} 条，见输出表「口径说明」第七节）")

    urgent = [r for r in res if r["status"].startswith("低于")]
    if urgent:
        print(f"\n先补：{len(urgent)} 个 SKU 低于再订货点——" + "、".join(clip(r["sku"], 10) for r in urgent[:6]))

    print("\n已生成：")
    print(f"  {out}")
    print("    4 张表：预测（历史 + 未来各期，三种方法并排）、误差对比、备货建议、口径说明（含手算例子）")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    if not a.file:
        print("不带文件：用内置小例子自检预测、误差、安全库存和再订货点\n")
        return selftest()
    d = load(a)
    opt = opt_of(a)
    series = build_series(d["recs"], a.period)
    res = analyze(series, opt, d["stocks"])
    issues = d["issues"] + extra_issues(res, opt)
    bad = [p for p in issues if p[0] == "✘"]
    warn = [p for p in issues if p[0] == "⚠"]
    info = [p for p in issues if p[0] == "·"]
    print(f"需求数据检查：{d['file'].name}（工作表「{d['sheet']}」）{len(d['recs'])} 行、"
          f"{len(series)} 个 SKU 序列")
    print("认出列：" + "、".join(SALES_NAME[c] for c in SALES_ORDER if c in d["cols"]))
    print()

    def dump(items, tag, text):
        print(f"{tag} {text}（{len(items)}）")
        for i, (lv, who, what, fix) in enumerate(items, 1):
            print(f"  {i}. {who}　{what}")
            print(f"     怎么改：{fix}")

    for items, text in ((bad, "必须改：不改就算不出预测"), (warn, "留意：不补结论会偏"), (info, "看情况")):
        if items:
            dump(items, items[0][0], text)
            print()
    if not issues:
        print("没有发现问题：日期、数量都能认出来，每个 SKU 至少有 3 期数据。")
    print(f"合计：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 forecast。")
    else:
        print("✘ 没有；可以跑 forecast 出预测表和备货建议。")
    return 0


def selftest():
    cases = []

    def eq(name, got, want, tol=0.005):
        ok = (abs(got - want) <= tol) if isinstance(want, float) else got == want
        cases.append(ok)
        shown = f"{got:,.4f}" if isinstance(got, float) else str(got)
        wshown = f"{want:,.4f}" if isinstance(want, float) else str(want)
        print(f"  {'✔' if ok else '✘'} {name}：得到 {shown}，应为 {wshown}")

    def eqn(name, got, want):
        ok = (got is None and want is None) or (got is not None and want is not None and abs(got - want) <= 0.005)
        cases.append(ok)
        print(f"  {'✔' if ok else '✘'} {name}：得到 {got}，应为 {want}")

    vals = [100.0, 120.0, 140.0]
    p = {"window": 3, "weights": [1.0, 2.0, 3.0], "alpha": 0.5, "init": 100.0}

    print("算例 1：历史 1 月 100、2 月 120、3 月 140，预测 4 月")
    eq("移动平均 3 期 = (100+120+140)/3", ma_next(vals, 3)[0], 120.0)
    eq("加权移动平均 1/2/3 = 760/6", wma_next(vals, [1, 2, 3])[0], 126.6666667, tol=0.001)
    eq("指数平滑 4 月 = 0.5×140+0.5×110", es_next(vals, 0.5, 100.0), 125.0)
    eq("指数平滑 F2 = 0.5×100+0.5×100", es_next(vals[:1], 0.5, 100.0), 100.0)
    eq("指数平滑 F3 = 0.5×120+0.5×100", es_next(vals[:2], 0.5, 100.0), 110.0)
    eq("初值不填时取首期实际", es_next(vals, 0.5), 125.0)

    print("\n算例 2：多期预测迭代（MA3 连算两期）")
    fc = multi_step(vals, "ma", p, 2)
    eq("第 1 期", fc[0], 120.0)
    eq("第 2 期 = (120+140+120)/3", fc[1], 126.6666667, tol=0.001)

    print("\n算例 3：安全库存与再订货点")
    eq("95% 服务水平的安全系数 z", z_of(0.95), 1.65)
    eq("安全库存 = 1.65×10×√4", safety_stock(10.0, 1.65, 4), 33.0)
    eq("再订货点 = 4×120 + 33", 4 * 120.0 + safety_stock(10.0, 1.65, 4), 513.0)
    eq("提前期需求 = 120 × 4", lead_demand([120.0] * 3, 4), 480.0)
    eq("提前期需求 = 下期预测 × 提前期", lead_demand([120.0, 130.0], 4), 480.0)
    eq("90% 服务水平 z", z_of(0.90), 1.28)
    eq("90% 时安全库存 = 1.28×10×2", safety_stock(10.0, 1.28, 4), 25.6)

    print("\n算例 4：误差 —— MAPE 只算实际不为 0 的期")
    pairs = [(0, 110.0), (1, 50.0), (2, 100.0)]
    e = errors_of([100.0, 0.0, 120.0], pairs)
    eq("对比期数", e["n"], 3)
    eq("MAD = (10 + 50 + 20)/3", e["mad"], 26.6666667, tol=0.001)
    eq("MAPE = (10/100 + 20/120)/2", e["mape"], 0.1333333, tol=0.0005)

    print("\n算例 5：历史不够 window 期时按可用期数算并标注")
    v2 = [100.0, 120.0]
    got, short = ma_next(v2, 3)
    eq("2 期平均", got, 110.0)
    eq("标注不足", short, True)
    got3, short3 = ma_next(v2, 1)
    eq("window=1 时取最近一期", got3, 120.0)
    eq("不标注不足", short3, False)
    eq("WMA 期数不足时用最近两个权重", wma_next(v2, [1, 2, 3])[0], (100 * 2 + 120 * 3) / 5)

    print("\n算例 6：期间补零 —— 1 月和 3 月有销量，2 月按 0 补")
    recs = [{"key": (2026, 1), "label": "2026-01", "sku": "x", "sku_label": "X", "qty": 100.0},
            {"key": (2026, 3), "label": "2026-03", "sku": "x", "sku_label": "X", "qty": 140.0}]
    s = build_series(recs, "month")[0]
    eq("补出来的期数", len(s["vals"]), 3.0)
    eqn("2 月补 0", s["vals"][1], 0.0)
    eq("补了几个", s["gaps"], 1)

    print("\n算例 7：样本标准差（n − 1）")
    eq("100、120、140 的 σ", stdev(vals), 20.0)
    eq("只有 1 期时 σ 记 0", stdev([100.0]), 0.0)

    ok = sum(1 for c in cases if c)
    print(f"\n自检：{ok}/{len(cases)} 项通过")
    if ok == len(cases):
        print("算法自检通过：移动平均、加权移动、指数平滑、误差、安全库存都对得上手算。")
        return 0
    print("自检没通过，本文件的算法函数被改过？")
    return 2


def build_sample():
    rows = []

    def add(sku, ym, qty):
        rows.append({"sku": sku, "ym": ym, "qty": qty})

    # 手算场景：只有 3 个月
    for ym, q in (("2026-01", 100), ("2026-02", 120), ("2026-03", 140)):
        add("A-100", ym, q)
    # 一年数据，有缓慢上升
    a200 = [220, 240, 260, 250, 280, 320, 300, 280, 310, 330, 350, 360]
    for i, q in enumerate(a200):
        y, m = (2025, 7 + i) if 7 + i <= 12 else (2026, 7 + i - 12)
        add("A-200", f"{y}-{m:02d}", q)
    # 中间缺一个月（2026-05），演示补零
    a300 = [("2025-07", 90), ("2025-08", 95), ("2025-09", 100), ("2025-10", 105),
            ("2025-11", 110), ("2025-12", 130), ("2026-01", 120), ("2026-02", 110),
            ("2026-03", 125), ("2026-04", 130), ("2026-06", 140)]
    for ym, q in a300:
        add("A-300", ym, q)
    stocks = {"A-100": 200.0, "A-200": 600.0, "A-300": 150.0}
    return rows, stocks


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    sf = hk.new_path(out_dir / "历史销量.xlsx")
    kf = hk.new_path(out_dir / "库存.xlsx")
    rows, stocks = build_sample()

    wb = Workbook()
    ws = wb.active
    ws.title = "历史销量"
    ws["A1"] = "示例历史销量（日期、商品、数量都是编的，只用来试 forecast / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["月份", "SKU", "数量"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 3):
        for j, v in enumerate((r["ym"], r["sku"], r["qty"]), 1):
            ws.cell(i, j, v)
    for j, w in enumerate([12, 10, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(sf))

    wb2 = Workbook()
    ws = wb2.active
    ws.title = "库存"
    ws["A1"] = "示例现有库存"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(("SKU", "现有库存"), 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    for i, (sku, q) in enumerate(stocks.items(), 3):
        ws.cell(i, 1, sku)
        ws.cell(i, 2, q)
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 12
    wb2.save(str(kf))

    print(f"已存：{sf}（{len(rows)} 行、3 个 SKU）、{kf}（{len(stocks)} 个 SKU 的现有库存）")
    print("A-100 就是手算场景：1 月 100、2 月 120、3 月 140。")
    print("  移动平均 3 期 → 4 月 120；加权 1/2/3 → 126.67；指数平滑 α=0.5、初值 100 → 4 月 125。")
    print("  按移动平均：下期预测 120、历史 σ = 20，95% 服务水平（z=1.65）、提前期 4 期 →")
    print("  安全库存 1.65 × 20 × √4 = 66，再订货点 4 × 120 + 66 = 546（默认按 MAPE 推荐方法，数字会略有不同）。")
    print("A-200 有一年数据；A-300 中间缺 2026-05，会按 0 补并标注。")
    print("\n接着跑：check 历史销量.xlsx　和　forecast 历史销量.xlsx --stock 库存.xlsx")
    return 0


# ---------- 环境 ----------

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
        hk.routes()
        print("routes.json 读到了：find / list 能用")
    except Exception as e:  # noqa: BLE001
        ok = False
        print(f"routes.json 读不了：{e}")
    print("CSV 用标准库读，Excel 用 openpyxl；本技能不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="dp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c, need=True):
        if need:
            c.add_argument("file", help="历史销量（日期/月份、SKU、数量）")
        c.add_argument("--sheet", help="历史销量在 Excel 的第几张表")
        c.add_argument("--stock", dest="stock_file", help="现有库存表（SKU、库存）")
        c.add_argument("--stock-sheet", help="库存表在 Excel 的第几张表")
        c.add_argument("--period", choices=("month", "week", "day"), default="month",
                       help="按什么期间汇总，默认 month（月）")
        c.add_argument("--periods", type=int, default=DEFAULT_PERIODS, help="预测几期，默认 3")
        c.add_argument("--window", type=int, default=DEFAULT_WINDOW, help="移动平均的期数，默认 3")
        c.add_argument("--weights", default=DEFAULT_WEIGHTS, help="加权移动平均的权重，从旧到新，默认 1,2,3")
        c.add_argument("--alpha", type=float, default=DEFAULT_ALPHA, help="指数平滑的 α，默认 0.5")
        c.add_argument("--init", type=float, default=None, help="指数平滑初值，默认取首期实际")
        c.add_argument("--service", type=float, default=DEFAULT_SERVICE,
                       help="服务水平，默认 0.95（95%%）")
        c.add_argument("--lead", type=int, default=DEFAULT_LEAD, help="提前期（期），默认 4")
        c.add_argument("--sigma", type=float, default=None, help="需求标准差，默认用历史样本标准差")
        c.add_argument("--use", choices=("best",) + METHODS, default="best",
                       help="备货建议用哪个方法，默认 best（MAPE 最小）")

    c = s.add_parser("forecast", help="主命令：预测、误差对比、安全库存和备货建议，出需求预测.xlsx")
    common(c)
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件：内置小例子自检；带文件：查日期、数量、期间缺口")
    c.add_argument("file", nargs="?")
    common(c, need=False)

    c = s.add_parser("sample", help="造示例：历史销量.xlsx + 库存.xlsx（A-100 就是手算场景）")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    return hk.run(p, {"forecast": cmd_forecast, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
