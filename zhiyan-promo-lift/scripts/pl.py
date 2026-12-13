"""促销效果测算：读活动日历（活动名、起止、渠道、商品、费用、折扣方式）和销售明细
（日期、渠道、SKU、数量、金额、成本），按活动前同长度窗口做基线，算活动期销量/销售额增量、
折扣让利、增量毛利、活动费用、ROI 和边际 ROI，按渠道和 SKU 拆，标活动无效和亏本活动，
出测算 Excel 和结论。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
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

DISCLAIM = ("促销测算是事后复盘参考：增量按活动前同长度窗口的日均值推算，基线受季节、竞品、断货影响，"
            "多活动同期叠加时增量会互相污染；活动费用只算表里填的那部分，人工、赠品、平台佣金另算。"
            "结论要结合库存、履约和财务数据一起看。")

DEFAULT_MARGIN = 0.40   # 没有成本列时，按这个毛利率反推单位成本
DEFAULT_BASELINE = "prev"

# ---------- 表头 ----------

SALES_ALIASES = {
    "date": ("日期", "销售日期", "交易日期", "业务日期", "单据日期", "成交日期", "时间", "日"),
    "channel": ("渠道", "门店", "店铺", "平台", "销售渠道", "网点", "门店名称", "店铺名称", "销售平台"),
    "sku": ("sku", "商品", "产品", "货号", "品名", "商品名称", "型号", "商品编码", "单品", "款式"),
    "qty": ("数量", "销量", "销售数量", "件数", "售出数量", "台数", "出货数量", "成交量"),
    "amount": ("金额", "销售额", "销售金额", "实收金额", "收入", "成交金额", "营业额", "应收金额", "售价金额"),
    "cost": ("成本", "成本金额", "销售成本", "成本合计", "总成本", "进货成本"),
    "unit_cost": ("单位成本", "单件成本", "单件进价", "进价", "成本单价"),
    "price": ("单价", "售价", "销售单价", "吊牌价", "零售价"),
}
SALES_ORDER = ["date", "channel", "sku", "qty", "amount", "cost", "unit_cost", "price"]

ACT_ALIASES = {
    "name": ("活动名称", "活动", "活动名", "促销活动", "方案名称", "活动主题", "项目", "促销名称"),
    "start": ("开始日期", "起始日期", "活动开始", "开始", "起始日", "起日", "开始时间", "活动开始日"),
    "end": ("结束日期", "截止日期", "活动结束", "结束", "止日", "截止日", "结束时间", "活动结束日"),
    "days": ("活动天数", "天数", "持续天数", "时长"),
    "channel": ("渠道", "门店", "平台", "适用渠道", "覆盖渠道", "店铺", "网点", "参与渠道"),
    "sku": ("商品", "sku", "产品", "货号", "品名", "型号", "参与商品"),
    "fee": ("活动费用", "费用", "投入", "投放费用", "预算", "推广费", "活动成本", "费用合计", "营销费用"),
    "discount": ("折扣方式", "折扣", "折扣力度", "促销方式", "优惠方式", "活动形式", "优惠形式"),
}
ACT_ORDER = ["name", "start", "end", "days", "channel", "sku", "fee", "discount"]

SALES_NAME = {"date": "日期", "channel": "渠道", "sku": "SKU", "qty": "数量", "amount": "金额",
              "cost": "成本", "unit_cost": "单位成本", "price": "单价"}
ACT_NAME = {"name": "活动名称", "start": "开始日期", "end": "结束日期", "days": "活动天数",
            "channel": "渠道", "sku": "商品", "fee": "活动费用", "discount": "折扣方式"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)
PUNCT = re.compile(r"[\s 　，。、；：？！“”‘’（）()《》〈〉【】\[\]{}<>·…—–_/\\|@#$%^&*+=~`'\",.!?;:-]+")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def norm_text(s):
    s = unicodedata.normalize("NFKC", str(s or "")).lower()
    return PUNCT.sub("", s)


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
        s += 3
    if "amount" in cols or "price" in cols:
        s += 3
    if "sku" in cols:
        s += 2
    if "channel" in cols:
        s += 2
    if "cost" in cols or "unit_cost" in cols:
        s += 2
    return s


def score_act(cols):
    s = len(cols)
    if "start" not in cols and "end" not in cols and "days" not in cols:
        return 0
    s += 4
    if "name" in cols:
        s += 4
    if "fee" in cols:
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
            raise hk.UserError("CSV 没有工作表，去掉 --sheet / --sales-sheet / --act-sheet")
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


def fmt_d(d):
    return "" if d is None else d.isoformat()


def money(x, nd=2):
    return "—" if x is None else f"{x:,.{nd}f}"


def num(x, nd=0):
    return "—" if x is None else f"{x:,.{nd}f}"


def pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def clip(s, n):
    s = "" if s is None else str(s)
    return s if len(s) <= n else s[: n - 1] + "…"


def shift_year(d, years=-1):
    try:
        return d.replace(year=d.year + years)
    except ValueError:          # 2 月 29 日
        return d.replace(year=d.year + years, day=28)


# ---------- 计算 ----------

def text_hit(a, b):
    a, b = norm_text(a), norm_text(b)
    if not a or not b:
        return False
    return a == b or a in b or b in a


def match_scope(rec, channel, sku):
    if channel and not text_hit(rec["channel"], channel):
        return False
    if sku and not text_hit(rec["sku"], sku):
        return False
    return True


def base_window(act, days, mode):
    """活动前同样长度的窗口；mode=yoy 用去年同期同日期（数据不够时由调用方回退）"""
    if mode == "yoy":
        return shift_year(act["start"]), shift_year(act["end"])
    return act["start"] - timedelta(days=days), act["start"] - timedelta(days=1)


def scope_window(act, recs, opt, channel, sku):
    """返回 (基线起, 基线止, 基线行, 是否从去年同期回退)"""
    days = (act["end"] - act["start"]).days + 1
    b1, b2 = base_window(act, days, opt["baseline"])
    brows = [r for r in recs if b1 <= r["date"] <= b2 and match_scope(r, channel, sku)]
    fell = False
    if opt["baseline"] == "yoy" and not brows:
        b1, b2 = base_window(act, days, "prev")
        brows = [r for r in recs if b1 <= r["date"] <= b2 and match_scope(r, channel, sku)]
        fell = True
    return b1, b2, brows, fell


def measure(act, recs, opt, channel=None, sku=None):
    ch = act["channel"] if channel is None else channel
    sk = act["sku"] if sku is None else sku
    d1, d2 = act["start"], act["end"]
    days = (d2 - d1).days + 1
    b1, b2, brows, fell = scope_window(act, recs, opt, ch, sk)

    arows = [r for r in recs if d1 <= r["date"] <= d2 and match_scope(r, ch, sk)]

    g = 1 + opt["growth"]
    q1 = sum(r["qty"] for r in arows if r["qty"] is not None)
    v1 = sum(r["amount"] for r in arows if r["amount"] is not None)
    q0 = sum(r["qty"] for r in brows if r["qty"] is not None) * g
    v0 = sum(r["amount"] for r in brows if r["amount"] is not None) * g

    base_price = v0 / q0 if q0 else None

    known = [r for r in arows + brows if r["cost"] is not None and r["qty"]]
    if known:
        unit_cost = sum(r["cost"] for r in known) / sum(r["qty"] for r in known)
        cost_src = "按明细成本列"
    else:
        unit_cost = base_price * (1 - opt["margin"]) if base_price is not None else None
        cost_src = f"没有成本列，按毛利率 {opt['margin']:.0%} 反推单位成本"

    def cost_of(r):
        if r["cost"] is not None:
            return r["cost"]
        return (r["qty"] or 0) * (unit_cost or 0)

    c1 = sum(cost_of(r) for r in arows)
    c0 = sum(cost_of(r) for r in brows) * g
    gp1, gp0 = v1 - c1, v0 - c0

    d_qty = q1 - q0
    d_rev_base = d_qty * base_price if base_price is not None else None
    d_rev = v1 - v0
    give = base_price * q1 - v1 if base_price is not None else None
    d_gp = gp1 - gp0
    unit_gp = gp0 / q0 if q0 else None
    inc_units_gp = d_qty * unit_gp if unit_gp is not None else None
    fee = act["fee"] or 0.0
    net = d_gp - fee
    roi = d_gp / fee if fee > 0 else None
    base_cost = fee + (give or 0)
    mroi = d_gp / base_cost if base_cost > 0 else None
    if q0 <= 0:            # 基线没有销量：净收益和 ROI 没有意义，留空
        net = roi = mroi = None

    judge, advice = judge_of(d_qty, d_gp, fee, net, roi, q0)

    return {"act": act, "channel": ch, "sku": sk, "days": days,
            "b1": b1, "b2": b2, "fell_back": fell,
            "q1": q1, "v1": v1, "c1": c1, "gp1": gp1,
            "q0": q0, "v0": v0, "c0": c0, "gp0": gp0,
            "d_qty": d_qty, "d_rev_base": d_rev_base, "d_rev": d_rev,
            "give": give, "d_gp": d_gp, "unit_gp": unit_gp, "inc_units_gp": inc_units_gp,
            "base_price": base_price, "unit_cost": unit_cost, "cost_src": cost_src,
            "fee": fee, "net": net, "roi": roi, "mroi": mroi,
            "judge": judge, "advice": advice,
            "n_rows": len(arows), "n_base_rows": len(brows)}


def judge_of(d_qty, d_gp, fee, net, roi, q0):
    if q0 <= 0:
        return "基线无数据", "活动前同长度窗口没有销量：换更长的基线窗口或补活动前的数据再算"
    if d_qty < 0:
        return "活动无效", "活动期销量低于基线：先查断货、涨价、渠道限流和天气，别急着加预算"
    if d_gp < 0:
        return "亏本", "增量毛利为负：折扣让利吃掉了增量，下一轮收窄折扣或提到手价"
    if not fee:
        return "未填费用", "增量毛利为正，但没填活动费用，算不出 ROI；补上投放、赠品、坑位费再看值不值"
    if net < 0:
        return "不划算", "增量毛利不够付活动费用：砍费用或拉长活动期摊薄，下轮先算再投"
    if roi < 1.2:
        return "持平", "增量毛利刚盖过费用（ROI 100%–120%）：可继续但别加码，重点看复购和连带"
    return "有效", "增量毛利为正且明显盖过费用：保住折扣力度和投放时段，下次复制"


def analyze(acts, recs, opt):
    rows = []
    for act in acts:
        rows.append(measure(act, recs, opt))
    by_channel, by_sku, detail = [], [], []
    for act in acts:
        d1, d2 = act["start"], act["end"]
        b1, b2, _, _ = scope_window(act, recs, opt, act["channel"], act["sku"])
        scope = [r for r in recs if (d1 <= r["date"] <= d2 or b1 <= r["date"] <= b2)
                 and match_scope(r, act["channel"], act["sku"])]
        chans = sorted({r["channel"] for r in scope if r["channel"]}, key=norm_text)
        skus = sorted({r["sku"] for r in scope if r["sku"]}, key=norm_text)
        for c in chans:
            m = measure(act, recs, opt, channel=c)
            m["key"] = c
            by_channel.append(m)
        for s in skus:
            m = measure(act, recs, opt, sku=s)
            m["key"] = s
            by_sku.append(m)
        for c in chans:
            for s in skus:
                if not any(r["channel"] == c and r["sku"] == s for r in scope):
                    continue
                m = measure(act, recs, opt, channel=c, sku=s)
                m["key"] = f"{c} / {s}"
                detail.append(m)
    return {"rows": rows, "by_channel": by_channel, "by_sku": by_sku, "detail": detail}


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


# ---------- Excel ----------

def sheet_title(ws, title, lines, width=120):
    from openpyxl.styles import Alignment, Font
    ws["A1"] = title
    ws["A1"].font = Font(bold=True, size=13)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical="top")
    return 1 + len(lines) + 2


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


def write_book(out, acts, res, meta, opt, issues=()):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="C6EFCE")
    grey = PatternFill("solid", fgColor="EDEDED")
    fill_of = {"活动无效": red, "亏本": red, "不划算": yellow, "持平": yellow,
               "未填费用": yellow, "有效": green, "基线无数据": grey}

    wb = Workbook()
    ws = wb.active
    ws.title = "活动汇总"
    tot_fee = sum(r["fee"] for r in res["rows"])
    tot_gp = sum(r["d_gp"] for r in res["rows"])
    lines = [f"活动 {len(acts)} 个；活动费用合计 {money(tot_fee)} 元；增量毛利合计 {money(tot_gp)} 元；"
             f"净收益合计 {money(tot_gp - tot_fee)} 元"]
    lines += meta
    row = sheet_title(ws, "促销效果测算", lines)
    head = ["活动名称", "适用渠道", "商品范围", "开始", "结束", "天数", "折扣方式",
            "活动销量", "基线销量", "增量件数", "增量销售额(按基线价)", "实际销售额变化", "折扣让利",
            "活动毛利", "基线毛利", "增量毛利", "活动费用", "净收益", "ROI", "边际ROI", "判定", "建议"]
    data = [[r["act"]["name"], r["act"]["channel"] or "全部", r["act"]["sku"] or "全部",
             fmt_d(r["act"]["start"]), fmt_d(r["act"]["end"]), r["days"], r["act"]["discount"],
             r["q1"], r["q0"], r["d_qty"], r["d_rev_base"], r["d_rev"],
             r["give"], r["gp1"], r["gp0"], r["d_gp"], r["fee"],
             r["net"], r["roi"], r["mroi"], r["judge"], r["advice"]]
            for r in res["rows"]]
    fills = {i: fill_of.get(r["judge"], grey) for i, r in enumerate(res["rows"]) if r["judge"] not in ("有效",)}
    fmt = {7: "#,##0.#", 8: "#,##0.##", 9: "#,##0.##", 10: "#,##0.00", 11: "#,##0.00",
           12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "#,##0.00", 16: "#,##0.00",
           17: "#,##0.00", 18: "0.0%", 19: "0.0%"}
    table(ws, row, head, data,
          [18, 10, 10, 11, 11, 6, 10, 10, 10, 10, 18, 16, 12, 12, 12, 12, 12, 12, 9, 9, 10, 42], fills, fmt)

    ws2 = wb.create_sheet("按渠道")
    row = sheet_title(ws2, "按渠道拆（同一个活动里各渠道的增量）",
                      ["增量件数 = 活动期销量 − 基线期销量（基线 = 活动前同长度窗口，可配自然增长）"])
    head = ["活动名称", "渠道", "活动销量", "基线销量", "增量件数", "活动销售额", "基线销售额",
            "活动均价", "基线均价", "折扣让利", "增量毛利", "判定"]
    data = [[r["act"]["name"], r["key"], r["q1"], r["q0"], r["d_qty"],
             r["v1"], r["v0"], (r["v1"] / r["q1"] if r["q1"] else None),
             r["base_price"], r["give"], r["d_gp"], r["judge"]]
            for r in sorted(res["by_channel"], key=lambda x: (-x["d_gp"], x["act"]["name"]))]
    fills = {i: fill_of.get(r["judge"], grey)
             for i, r in enumerate(sorted(res["by_channel"], key=lambda x: (-x["d_gp"], x["act"]["name"])))
             if r["judge"] not in ("有效",)}
    fmt = {2: "#,##0.#", 3: "#,##0.##", 4: "#,##0.##", 5: "#,##0.00", 6: "#,##0.00",
           7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00"}
    table(ws2, row, head, data, [18, 12, 10, 10, 10, 13, 13, 10, 10, 12, 12, 10], fills, fmt)

    ws3 = wb.create_sheet("按SKU")
    row = sheet_title(ws3, "按 SKU 拆（同一个活动里各商品的增量）",
                      ["活动期销量低于基线的 SKU 标红：要么它没吃到大盘流量，要么活动价没吸引力"])
    head = ["活动名称", "SKU", "活动销量", "基线销量", "增量件数", "活动销售额", "基线销售额",
            "活动均价", "基线均价", "折扣让利", "增量毛利", "判定"]
    data = [[r["act"]["name"], r["key"], r["q1"], r["q0"], r["d_qty"],
             r["v1"], r["v0"], (r["v1"] / r["q1"] if r["q1"] else None),
             r["base_price"], r["give"], r["d_gp"], r["judge"]]
            for r in sorted(res["by_sku"], key=lambda x: (-x["d_gp"], x["act"]["name"]))]
    fills = {i: fill_of.get(r["judge"], grey)
             for i, r in enumerate(sorted(res["by_sku"], key=lambda x: (-x["d_gp"], x["act"]["name"])))
             if r["judge"] not in ("有效",)}
    fmt = {2: "#,##0.#", 3: "#,##0.##", 4: "#,##0.##", 5: "#,##0.00", 6: "#,##0.00",
           7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00"}
    table(ws3, row, head, data, [18, 12, 10, 10, 10, 13, 13, 10, 10, 12, 12, 10], fills, fmt)

    ws4 = wb.create_sheet("明细")
    row = sheet_title(ws4, "活动 × 渠道 × SKU 明细", ["毛利 = 销售额 − 成本；成本缺的按毛利率反推"])
    head = ["活动名称", "渠道", "SKU", "活动销量", "活动销售额", "活动毛利", "基线销量",
            "基线销售额", "基线毛利", "增量件数", "增量毛利", "折扣让利", "判定"]
    data = [[r["act"]["name"], r["channel"], r["sku"], r["q1"], r["v1"], r["gp1"],
             r["q0"], r["v0"], r["gp0"], r["d_qty"], r["d_gp"], r["give"], r["judge"]]
            for r in res["detail"]]
    fmt = {3: "#,##0.#", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.##", 7: "#,##0.00",
           8: "#,##0.00", 9: "#,##0.##", 10: "#,##0.00", 11: "#,##0.00"}
    table(ws4, row, head, data, [18, 12, 12, 10, 13, 12, 10, 13, 12, 10, 12, 12, 10], None, fmt)

    ws5 = wb.create_sheet("口径说明")
    lines = [
        "促销效果测算 · 口径说明",
        "",
        "一、基线",
        "基线 = 活动开始前、与活动等长的那段日期（含首尾）的销量、销售额和毛利。"
        "活动 6 月 1 日到 7 日（7 天），基线就是 5 月 25 日到 31 日。"
        "基线期没有销售记录的日子按 0 算，所以断货、停业的日子会拉低基线、抬高「增量」，看数时要注意。",
        "自然增长：--growth 5% 把基线整体上调 5%（销量、销售额、成本同比例），用来剔除大盘自然增长；"
        "--baseline yoy 改用去年同日期窗口做基线（去年同期没有数据时自动退回活动前窗口并在输出里标注）。",
        "",
        "二、增量怎么算",
        "增量件数 = 活动期销量 − 基线期销量（基线已按自然增长调整）。",
        "增量销售额（按基线价）= 增量件数 × 基线均价。它和「实际销售额变化」不同：活动降价时，"
        "实际销售额变化里混着降价因素，按基线价折算才能把「多卖了多少货」和「少收了多少钱」分开。",
        "折扣让利 = 基线均价 × 活动期销量 − 活动期销售额。注意它覆盖活动期全部销量，"
        "包括本来就会卖的那部分（基线销量），因为这部分也让了利。",
        "增量毛利 = 活动期毛利 − 基线期毛利，这是权威口径；它可以拆成"
        "「增量件数 × 基线单位毛利 − 折扣让利」（成本单价不变时两者一致，差得多说明成本结构变了）。",
        "活动净收益 = 增量毛利 − 活动费用。ROI = 增量毛利 ÷ 活动费用（100% 表示刚回本）。",
        "边际 ROI = 增量毛利 ÷（活动费用 + 折扣让利），看每投入 1 元（费用和让利都算）换回多少增量毛利。",
        "",
        "三、判定",
        "活动无效：增量件数为负（活动期卖得比基线还少）——先查断货、涨价、限流。",
        "亏本：增量件数为正但增量毛利为负——增量赚的钱不够补折扣让利。",
        "不划算：增量毛利为正但不够付活动费用（ROI < 100%，净收益为负）。"
        "持平：ROI 在 100%–120% 之间，刚够本。有效：ROI ≥ 120% 且净收益为正。"
        "未填费用：增量毛利为正但活动费用没填，算不出 ROI。",
        "基线无数据：活动前窗口没有销量，无法测算，请换基线或补数据。",
        "",
        "四、成本",
        "销售明细里有成本（总金额）或单位成本列时按明细算；一列都没有时，按"
        f"「基线均价 ×（1 − 毛利率）」反推单位成本，毛利率默认 {DEFAULT_MARGIN:.0%}，用 --margin 改。",
        "部分行缺成本时，缺的按同活动其他行的平均单位成本补，并在输出里说明。",
        "",
        "五、手算例子（sample 造的就是这一份）",
        "7 天活动，活动前 7 天日均 100 件、5,000 元（单价 50 元）；活动期 1,050 件、44,100 元（单价 42 元）；"
        "单位成本 30 元，活动费用 5,000 元。",
        "增量件数 = 1,050 − 100 × 7 = 350 件。",
        "增量销售额（按基线价）= 350 × 50 = 17,500 元；实际销售额变化 = 44,100 − 35,000 = 9,100 元。",
        "折扣让利 = 50 × 1,050 − 44,100 = 8,400 元（每件让 8 元）。",
        "活动毛利 = 44,100 − 31,500 = 12,600 元；基线毛利 = 35,000 − 21,000 = 14,000 元；增量毛利 = −1,400 元，"
        "也等于 350 × 20 − 8,400。",
        "净收益 = −1,400 − 5,000 = −6,400 元；ROI = −1,400 ÷ 5,000 = −28.0%；判定「亏本」。",
        "",
        "六、注意",
        DISCLAIM,
    ]
    if issues:
        lines += ["", "七、数据问题"]
        for lv, who, what, fix in issues:
            lines.append(f"{lv} {who}：{what}。怎么改：{fix}")
    ws5["A1"] = "口径说明"
    ws5["A1"].font = Font(bold=True, size=13)
    for i, t in enumerate(lines[1:], 2):
        c = ws5.cell(i, 1, t)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    ws5.column_dimensions["A"].width = 120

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


def parse_sales(rows, hrow, cols):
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
        d = parse_date(g("date"))
        if d is None:
            issues.append(("✘", "第 %d 行" % (i + 1), "销售日期认不出：" + clip(clean_text(g("date")), 20),
                           "日期写成 2026-06-01 或 2026/6/1，要带年份"))
            continue
        qty = to_num(g("qty")) if "qty" in cols else None
        amount = to_num(g("amount")) if "amount" in cols else None
        price = to_num(g("price")) if "price" in cols else None
        if amount is None and qty is not None and price is not None:
            amount = qty * price
        if amount is None and qty is None:
            issues.append(("✘", "第 %d 行" % (i + 1), "数量和金额都没填或认不出", "至少留一列能算，金额优先"))
            continue
        if qty is None and amount is not None and price:
            qty = amount / price
        if qty is None:
            issues.append(("✘", "第 %d 行" % (i + 1), "数量空着或认不出（金额在，件数算不出来）",
                           "补数量列，或者补单价列让脚本用金额 ÷ 单价反推"))
        if amount is None:
            issues.append(("⚠", "第 %d 行" % (i + 1), "金额空着或认不出",
                           "补金额（销售额）列，不然销售额和毛利算不出来"))
        cost = to_num(g("cost")) if "cost" in cols else None
        if cost is None and "unit_cost" in cols:
            uc = to_num(g("unit_cost"))
            cost = None if uc is None else uc * (qty or 0)
        recs.append({"row": i + 1, "date": d, "channel": clean_text(g("channel")),
                     "sku": clean_text(g("sku")), "qty": qty, "amount": amount, "cost": cost})
    return recs, issues


def parse_acts(rows, hrow, cols):
    acts, issues = [], []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        nz = [str(v).strip() for v in row if str(v if v is not None else "").strip()]
        if not nz:
            continue
        name = clean_text(g("name")) or f"活动{len(acts) + 1}"
        start = parse_date(g("start"))
        end = parse_date(g("end"))
        days = to_num(g("days"))
        if start is None:
            issues.append(("✘", "第 %d 行（%s）" % (i + 1, clip(name, 12)), "开始日期认不出",
                           "开始日期写成 2026-06-01，要带年份"))
            continue
        if end is None and days and days > 0:
            end = start + timedelta(days=int(days) - 1)
        if end is None:
            issues.append(("✘", "第 %d 行（%s）" % (i + 1, clip(name, 12)), "结束日期和活动天数都没填",
                           "填结束日期，或填活动天数"))
            continue
        if end < start:
            issues.append(("✘", "第 %d 行（%s）" % (i + 1, clip(name, 12)), "结束日期早于开始日期",
                           "把起止日期对调或改正，天数会算成负数"))
            continue
        fee = to_num(g("fee")) if "fee" in cols else None
        if fee is not None and fee < 0:
            issues.append(("⚠", "第 %d 行（%s）" % (i + 1, clip(name, 12)), "活动费用是负数",
                           "费用填正数；有返还就写净费用"))
        if fee is None:
            issues.append(("⚠", "第 %d 行（%s）" % (i + 1, clip(name, 12)), "活动费用空着",
                           "不填费用就算不出 ROI 和净收益，补上投放、赠品、坑位费"))
        acts.append({"row": i + 1, "name": name, "start": start, "end": end,
                     "channel": clean_text(g("channel")), "sku": clean_text(g("sku")),
                     "fee": fee, "discount": clean_text(g("discount"))})
    return acts, issues


def load(a):
    sf = hk.need_file(a.sales, ".xlsx", ".xlsm", ".csv", ".xls")
    af = hk.need_file(a.act, ".xlsx", ".xlsm", ".csv", ".xls")
    ss = open_book(sf, getattr(a, "sales_sheet", None))
    aa = open_book(af, getattr(a, "act_sheet", None))
    sp = profile(ss, SALES_ALIASES, SALES_ORDER, score_sales)
    ap = profile(aa, ACT_ALIASES, ACT_ORDER, score_act)
    if sp is None:
        raise hk.UserError("销售明细没认出表头：至少要有一列日期、一列数量或金额")
    if ap is None:
        raise hk.UserError("活动日历没认出表头：至少要有开始日期和结束日期（或活动天数）")
    _, sname, srows, shrow, scols = sp
    _, aname, arows, ahrow, acols = ap
    if "date" not in scols:
        raise hk.UserError("销售明细里没认出日期列：表头写成 日期 / 销售日期 / 交易日期")
    if "qty" not in scols and "amount" not in scols:
        raise hk.UserError("销售明细里数量和金额都没认出来：表头写成 数量 / 销量 / 金额 / 销售额")

    if getattr(a, "margin", None) is None:
        a.margin = DEFAULT_MARGIN
    if not 0 <= a.margin < 1:
        raise hk.UserError("--margin 是毛利率，填 0 到 1 之间，比如 0.4")
    if getattr(a, "growth", None) is None:
        a.growth = 0.0
    if a.growth <= -1:
        raise hk.UserError("--growth 是自然增长率，比如 0.05 表示 5%，不能 ≤ −100%")
    if a.baseline not in ("prev", "yoy"):
        raise hk.UserError("--baseline 只能填 prev（活动前窗口）或 yoy（去年同期）")

    sales, sissues = parse_sales(srows, shrow, scols)
    acts, aissues = parse_acts(arows, ahrow, acols)
    if not sales:
        raise hk.UserError("销售明细表头认出来了，但一行也没读到：检查是不是从表头下面就开始空着")
    if not acts:
        raise hk.UserError("活动日历表头认出来了，但一个活动也没读到")
    return {"sf": sf, "sname": sname, "scols": scols, "sales": sales,
            "af": af, "aname": aname, "acols": acols, "acts": acts,
            "issues": sissues + aissues}


def opt_of(a):
    return {"growth": a.growth, "margin": a.margin, "baseline": a.baseline}


def extra_issues(acts, sales, res, opt):
    out = []
    for act in acts:
        d1, d2 = act["start"], act["end"]
        rows = [r for r in sales if d1 <= r["date"] <= d2 and match_scope(r, act["channel"], act["sku"])]
        if not rows:
            out.append(("✘", act["name"], "活动期在这个渠道 / 商品下没有销售记录",
                        "核对渠道名和商品名写法，或确认活动是否真的开了"))
        days = (d2 - d1).days + 1
        b1, b2, brows, fell = scope_window(act, recs=sales, opt=opt,
                                           channel=act["channel"], sku=act["sku"])
        if not brows:
            out.append(("✘", act["name"], f"基线期 {fmt_d(b1)} 到 {fmt_d(b2)} 没有销售记录",
                        "基线是活动前同长度窗口，缺数据就算不出增量；换 --baseline yoy 或补数据"))
        elif fell:
            out.append(("·", act["name"], "去年同期没有数据，基线已回退到活动前窗口",
                        "要用去年同期做基线，先把去年同期的销售补进来"))
    for i, a1 in enumerate(acts):
        for a2 in acts[i + 1:]:
            if a1["end"] < a2["start"] or a2["end"] < a1["start"]:
                continue
            same_ch = (not a1["channel"] or not a2["channel"]
                       or text_hit(a1["channel"], a2["channel"]))
            same_sku = (not a1["sku"] or not a2["sku"] or text_hit(a1["sku"], a2["sku"]))
            if same_ch and same_sku:
                out.append(("⚠", f"{a1['name']} / {a2['name']}", "两个活动的日期和渠道重叠",
                            "增量会互相污染：分不开就把它们当一个活动算，或错开时间再复盘"))
    no_cost = [r for r in sales if r["cost"] is None]
    if no_cost and len(no_cost) == len(sales):
        out.append(("·", "整表", f"没有成本列，按毛利率 {opt['margin']:.0%} 反推单位成本",
                    "有成本数据就补一列「成本」，算出来的增量毛利更准；毛利率不对用 --margin 改"))
    elif no_cost:
        out.append(("⚠", "整表", f"{len(no_cost)} 行成本空着，按同活动其他行的平均单位成本补",
                    "补上这些行的成本，或这几行会偏"))
    neg = [r for r in sales if (r["qty"] or 0) < 0]
    if neg:
        out.append(("⚠", "整表", f"{len(neg)} 行数量是负数", "退货单独列出来，或者确认是不是录反了"))
    return out


# ---------- 命令 ----------

def cmd_lift(a):
    d = load(a)
    opt = opt_of(a)
    res = analyze(d["acts"], d["sales"], opt)
    issues = d["issues"] + extra_issues(d["acts"], d["sales"], res, opt)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "促销测算.xlsx")

    base_txt = ("活动前同长度窗口（prev）" if opt["baseline"] == "prev" else "去年同期窗口（yoy，缺数据回退到活动前）")
    meta = [f"数据来源：活动日历 {d['af'].name}（工作表「{d['aname']}」）{len(d['acts'])} 个活动；"
            f"销售明细 {d['sf'].name}（工作表「{d['sname']}」）{len(d['sales'])} 行",
            f"基线：{base_txt}；自然增长率 {opt['growth']:.1%}；成本："
            + (f"没有成本列，按毛利率 {opt['margin']:.0%} 反推" if all(r["cost"] is None for r in d["sales"])
               else "按明细成本列")]
    write_book(out, d["acts"], res, meta, opt, issues)

    print(f"读表：活动 {len(d['acts'])} 个（{d['af'].name}）；销售明细 {len(d['sales'])} 行（{d['sf'].name}）")
    print("认出列：销售 " + "、".join(SALES_NAME[r] for r in SALES_ORDER if r in d["scols"])
          + "；活动 " + "、".join(ACT_NAME[r] for r in ACT_ORDER if r in d["acols"]))
    print(f"基线口径：{base_txt}　自然增长率：{opt['growth']:.1%}")
    if res["rows"]:
        src = res["rows"][0]["cost_src"]
        print(f"成本口径：{src}" + (f"（--margin {opt['margin']:g} 可改）" if src.startswith("没有") else ""))

    print(f"\n一、活动总览（{len(res['rows'])} 个）")
    print_table(["活动", "天数", "活动销量", "基线销量", "增量件数", "增量毛利", "费用", "净收益", "ROI", "判定"],
                [[clip(r["act"]["name"], 16), r["days"], num(r["q1"]), num(r["q0"], 2),
                  num(r["d_qty"], 2), money(r["d_gp"]), money(r["fee"]), money(r["net"]),
                  pct(r["roi"]), r["judge"]] for r in res["rows"]])

    print("\n二、增量拆解（增量销售额按基线价折算，和实际销售额变化分开看）")
    print_table(["活动", "增量销售额(基线价)", "实际销售额变化", "折扣让利", "增量件贡献", "增量毛利", "边际ROI"],
                [[clip(r["act"]["name"], 16), money(r["d_rev_base"]), money(r["d_rev"]),
                  money(r["give"]), money(r["inc_units_gp"]), money(r["d_gp"]), pct(r["mroi"])]
                 for r in res["rows"]])

    bad = [r for r in res["rows"] if r["judge"] in ("活动无效", "亏本", "不划算")]
    print(f"\n三、要处理的（{len(bad)} 个）")
    if bad:
        for i, r in enumerate(sorted(bad, key=lambda x: x["d_gp"]), 1):
            print(f"  {i}. {clip(r['act']['name'], 18)}（{r['judge']}）　增量 {num(r['d_qty'], 2)} 件、"
                  f"毛利 {money(r['d_gp'])} 元、净收益 {money(r['net'])} 元")
            print(f"     {r['advice']}")
    else:
        print("  没有：每个活动的增量件数和增量毛利都是正的，费用也盖住了。")

    ch = sorted(res["by_channel"], key=lambda x: -x["d_gp"])[:5]
    if ch:
        print("\n四、按渠道（增量毛利前 5）")
        print_table(["活动", "渠道", "增量件数", "折扣让利", "增量毛利", "判定"],
                    [[clip(r["act"]["name"], 14), clip(r["key"], 12), num(r["d_qty"], 2),
                      money(r["give"]), money(r["d_gp"]), r["judge"]] for r in ch])

    if issues:
        print(f"\n数据问题（{len(issues)} 条）")
        for lv, who, what, fix in issues[:10]:
            print(f"  {lv} {who}：{what}")
            print(f"     怎么改：{fix}")
        if len(issues) > 10:
            print(f"  （还有 {len(issues) - 10} 条，见输出表「口径说明」第七节）")

    tot_gp = sum(r["d_gp"] for r in res["rows"])
    tot_fee = sum(r["fee"] for r in res["rows"])
    print(f"\n合计：增量毛利 {money(tot_gp)} 元，活动费用 {money(tot_fee)} 元，净收益 "
          f"{money(tot_gp - tot_fee)} 元；"
          + ("总体是赚的。" if tot_gp - tot_fee >= 0 else "总体是亏的，先砍亏本活动的折扣。"))

    print("\n已生成：")
    print(f"  {out}")
    print("    5 张表：活动汇总、按渠道、按SKU、明细（活动×渠道×SKU）、口径说明（含手算例子）")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    if not a.act and not a.sales:
        print("不带文件：用内置小例子自检测算（增量、折扣让利、增量毛利、ROI、判定）\n")
        return selftest()
    if not (a.act and a.sales):
        raise hk.UserError("查数据要同时给活动日历和销售明细：check 活动日历.xlsx 销售明细.xlsx")
    d = load(a)
    opt = opt_of(a)
    res = analyze(d["acts"], d["sales"], opt)
    issues = d["issues"] + extra_issues(d["acts"], d["sales"], res, opt)
    bad = [p for p in issues if p[0] == "✘"]
    warn = [p for p in issues if p[0] == "⚠"]
    info = [p for p in issues if p[0] == "·"]
    print(f"促销数据检查：活动日历 {d['af'].name}（{len(d['acts'])} 个活动）、"
          f"销售明细 {d['sf'].name}（{len(d['sales'])} 行）")
    print("认出列：销售 " + "、".join(SALES_NAME[r] for r in SALES_ORDER if r in d["scols"])
          + "；活动 " + "、".join(ACT_NAME[r] for r in ACT_ORDER if r in d["acols"]))
    print()

    def dump(items, tag, text):
        print(f"{tag} {text}（{len(items)}）")
        for i, (lv, who, what, fix) in enumerate(items, 1):
            print(f"  {i}. {who}　{what}")
            print(f"     怎么改：{fix}")

    for items, text in ((bad, "必须改：不改就算不准增量"), (warn, "留意：不补会让结论偏"), (info, "看情况")):
        if items:
            dump(items, items[0][0], text)
            print()
    if not issues:
        print("没有发现问题：日期、数量、金额、费用都能认出来，活动期和基线期都有数据。")
    print(f"合计：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 lift；基线没数据的活动算出来是空的。")
    else:
        print("✘ 没有；可以跑 lift 出测算表和结论。")
    return 0


def selftest():
    cases = []

    def eq(name, got, want, tol=0.005):
        ok = (abs(got - want) <= tol) if isinstance(want, float) else got == want
        cases.append(ok)
        shown = f"{got:,.2f}" if isinstance(got, float) else str(got)
        wshown = f"{want:,.2f}" if isinstance(want, float) else str(want)
        print(f"  {'✔' if ok else '✘'} {name}：得到 {shown}，应为 {wshown}")

    def approx(name, got, want, tol=0.05):
        cases.append(got is not None and abs(got - want) <= tol)
        print(f"  {'✔' if cases[-1] else '✘'} {name}：得到 {got}，应约等于 {want}")

    recs, acts = build_sample()
    opt = {"growth": 0.0, "margin": DEFAULT_MARGIN, "baseline": "prev"}

    print("算例 1：7 天活动，基线日均 100 件 / 5,000 元（单价 50），活动期 1,050 件 / 44,100 元（单价 42），"
          "单位成本 30，费用 5,000")
    m = analyze([acts[0]], [r for r in recs if r["sku"] == "A100"], opt)["rows"][0]
    eq("活动销量", m["q1"], 1050.0)
    eq("基线销量（7 天）", m["q0"], 700.0)
    eq("增量件数", m["d_qty"], 350.0)
    eq("增量销售额（按基线价 50）", m["d_rev_base"], 17500.0)
    eq("实际销售额变化", m["d_rev"], 9100.0)
    eq("折扣让利（每件 8 元 × 1,050 件）", m["give"], 8400.0)
    eq("活动毛利", m["gp1"], 12600.0)
    eq("基线毛利", m["gp0"], 14000.0)
    eq("增量毛利", m["d_gp"], -1400.0)
    eq("增量件贡献（350 × 20）", m["inc_units_gp"], 7000.0)
    eq("净收益（−1,400 − 5,000）", m["net"], -6400.0)
    eq("ROI", m["roi"], -0.28)
    eq("判定", m["judge"], "亏本")

    print("\n算例 2：同样场景但没有成本列，按毛利率 40% 反推单位成本")
    nocost = [{**r, "cost": None} for r in recs if r["sku"] == "A100"]
    m2 = analyze([acts[0]], nocost, opt)["rows"][0]
    approx("反推单位成本", m2["unit_cost"], 30.0)
    eq("增量毛利", m2["d_gp"], -1400.0)
    eq("判定", m2["judge"], "亏本")

    print("\n算例 3：活动期销量低于基线（3 天，基线 180 件 / 16,200 元，活动期 150 件 / 12,150 元）")
    m3 = analyze([acts[1]], [r for r in recs if r["sku"] == "B200"], opt)["rows"][0]
    eq("增量件数", m3["d_qty"], -30.0)
    eq("增量毛利", m3["d_gp"], -2250.0)
    eq("判定", m3["judge"], "活动无效")

    print("\n算例 4：自然增长 10% —— 基线按 1.1 倍算，增量变小")
    opt4 = {"growth": 0.10, "margin": DEFAULT_MARGIN, "baseline": "prev"}
    m4 = analyze([acts[0]], [r for r in recs if r["sku"] == "A100"], opt4)["rows"][0]
    eq("基线销量（700 × 1.1）", m4["q0"], 770.0)
    eq("增量件数（1,050 − 770）", m4["d_qty"], 280.0)
    eq("增量毛利", m4["d_gp"], -2800.0)

    print("\n算例 5：基线无数据 —— 判定「基线无数据」，不硬算")
    empty = [r for r in recs if r["sku"] == "C300" and r["date"] >= acts[2]["start"]]
    m5 = analyze([acts[2]], empty, opt)["rows"][0]
    eq("基线销量", m5["q0"], 0.0)
    eq("判定", m5["judge"], "基线无数据")

    print("\n算例 6：没有费用 —— ROI 记为空，不拿 0 当分母")
    act6 = {**acts[2], "fee": None}
    m6 = analyze([act6], [r for r in recs if r["sku"] == "C300"], opt)["rows"][0]
    eq("ROI", m6["roi"], None)
    eq("净收益 = 增量毛利", m6["net"], m6["d_gp"])

    print("\n算例 7：渠道范围生效 —— 天猫活动不把京东的销量算进来")
    m7 = analyze([acts[0]], recs, opt)["rows"][0]
    eq("活动销量（只算 A100）", m7["q1"], 1050.0)
    eq("增量件数", m7["d_qty"], 350.0)

    print("\n算例 8：折扣让利拆解自洽 —— 增量件贡献 − 让利 = 增量毛利")
    eq("拆解差额", round(m["inc_units_gp"] - m["give"] - m["d_gp"], 6), 0.0)

    ok = sum(1 for c in cases if c)
    print(f"\n自检：{ok}/{len(cases)} 项通过")
    if ok == len(cases):
        print("算法自检通过：增量、折扣让利、增量毛利、ROI 和判定都对得上手算。")
        return 0
    print("自检没通过，本文件的 measure / judge_of 被改过？")
    return 2


def build_sample():
    """示例数据：三个活动，第一个就是手算场景。返回 (销售明细记录, 活动列表)。"""
    recs = []

    def add(d1, d2, channel, sku, qty, price, cost):
        d = d1
        while d <= d2:
            recs.append({"row": len(recs) + 2, "date": d, "channel": channel, "sku": sku,
                         "qty": float(qty), "amount": float(round(qty * price, 2)),
                         "cost": float(round(qty * cost, 2))})
            d += timedelta(days=1)

    # 天猫 A100：活动前 7 天每天 100 件 × 50 元；活动期每天 150 件 × 42 元
    add(date(2026, 5, 25), date(2026, 5, 31), "天猫", "A100", 100, 50, 30)
    add(date(2026, 6, 1), date(2026, 6, 7), "天猫", "A100", 150, 42, 30)
    # 门店 B200：活动后销量反而低于基线
    add(date(2026, 6, 3), date(2026, 6, 5), "门店", "B200", 60, 90, 60)
    add(date(2026, 6, 6), date(2026, 6, 8), "门店", "B200", 50, 81, 60)
    # 京东 C300：9 折多一点，增量盖过费用
    add(date(2026, 6, 7), date(2026, 6, 9), "京东", "C300", 40, 100, 55)
    add(date(2026, 6, 10), date(2026, 6, 12), "京东", "C300", 70, 88, 55)

    acts = [
        {"row": 2, "name": "618 大促", "start": date(2026, 6, 1), "end": date(2026, 6, 7),
         "channel": "天猫", "sku": "A100", "fee": 5000.0, "discount": "8.4 折"},
        {"row": 3, "name": "门店周末促销", "start": date(2026, 6, 6), "end": date(2026, 6, 8),
         "channel": "门店", "sku": "B200", "fee": 1200.0, "discount": "9 折"},
        {"row": 4, "name": "会员日", "start": date(2026, 6, 10), "end": date(2026, 6, 12),
         "channel": "京东", "sku": "C300", "fee": 800.0, "discount": "8.8 折"},
    ]
    return recs, acts


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    sf = hk.new_path(out_dir / "销售明细.xlsx")
    af = hk.new_path(out_dir / "活动日历.xlsx")
    recs, acts = build_sample()

    wb = Workbook()
    ws = wb.active
    ws.title = "销售明细"
    ws["A1"] = "示例销售明细（日期、渠道、商品都是编的，只用来试 lift / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["日期", "渠道", "SKU", "数量", "金额", "成本"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(recs, 3):
        vals = (r["date"], r["channel"], r["sku"], r["qty"], r["amount"], r["cost"])
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            elif j in (5, 6):
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 10, 10, 8, 12, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(sf))

    wb2 = Workbook()
    ws = wb2.active
    ws.title = "活动日历"
    ws["A1"] = "示例活动日历（第一个活动就是手算场景）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["活动名称", "开始日期", "结束日期", "渠道", "商品", "活动费用", "折扣方式"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, act in enumerate(acts, 3):
        vals = (act["name"], act["start"], act["end"], act["channel"], act["sku"],
                act["fee"], act["discount"])
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (2, 3):
                c.number_format = "yyyy-mm-dd"
            elif j == 6:
                c.number_format = "#,##0.00"
    for j, w in enumerate([16, 12, 12, 10, 10, 12, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb2.save(str(af))

    print(f"已存：{af}（{len(acts)} 个活动）、{sf}（{len(recs)} 行销售）")
    print("第一个活动「618 大促」就是手算场景：")
    print("  活动 7 天，活动前 7 天日均 100 件 / 5,000 元（单价 50）；活动期 1,050 件 / 44,100 元（单价 42）；"
          "单位成本 30，费用 5,000。")
    print("  增量 350 件；折扣让利 8,400 元；增量毛利 −1,400 元；净收益 −6,400 元；ROI −28.0%，判「亏本」。")
    print("另外两个活动：门店周末促销销量低于基线（判「活动无效」）、会员日增量能盖过费用（判「有效」）。")
    print("\n接着跑：check 活动日历.xlsx 销售明细.xlsx　和　lift 活动日历.xlsx 销售明细.xlsx")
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
    p = argparse.ArgumentParser(prog="pl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c, need=True):
        if need:
            c.add_argument("act", help="活动日历（活动名称、开始日期、结束日期、渠道、商品、活动费用、折扣方式）")
            c.add_argument("sales", help="销售明细（日期、渠道、SKU、数量、金额、成本）")
        c.add_argument("--act-sheet", help="活动日历在 Excel 的第几张表")
        c.add_argument("--sales-sheet", help="销售明细在 Excel 的第几张表")
        c.add_argument("--margin", type=float, default=DEFAULT_MARGIN,
                       help="没有成本列时的毛利率，默认 0.4")
        c.add_argument("--growth", type=float, default=0.0,
                       help="自然增长率，比如 0.05 表示基线整体上调 5%%，默认 0")
        c.add_argument("--baseline", choices=("prev", "yoy"), default=DEFAULT_BASELINE,
                       help="基线窗口：prev 活动前同长度窗口（默认），yoy 去年同期")

    c = s.add_parser("lift", help="主命令：测算活动增量、折扣让利、ROI，出促销测算.xlsx")
    common(c)
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件：内置小例子自检；带文件：查日期、数量、金额、费用和基线")
    c.add_argument("act", nargs="?")
    c.add_argument("sales", nargs="?")
    common(c, need=False)

    c = s.add_parser("sample", help="造示例：活动日历.xlsx + 销售明细.xlsx（含手算场景）")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    return hk.run(p, {"lift": cmd_lift, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
