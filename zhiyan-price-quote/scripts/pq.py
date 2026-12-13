"""报价单生成：读价目表（编码、名称、规格、单位、标准价、成本、最低折扣）、客户规则（客户折扣率或
按编码的协议价）和订单明细（客户、编码、数量），按「协议价 > 客户折扣 > 阶梯数量折扣」取对客户
最优的单价，算金额、税额、毛利和毛利率；成交价低于最低价或毛利低于红线时预警；出可打印报价单、
毛利分析和预警清单。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

DISCLAIM = ("报价单只按价目表、客户规则和订单数量算：标准价、成本和最低折扣以本单位的价目表为准，"
            "协议价和折扣以双方签字的合同为准；本表是报价参考，最终成交以合同和订单为准。")

DEFAULT_TIERS = [(10.0, 2.0), (50.0, 5.0), (100.0, 8.0), (500.0, 10.0)]
DEFAULT_MIN_GP = 15.0
DEFAULT_TAX = 13.0

CUST_NONE = "（没写客户）"


ALIASES = {
    "cust": ("客户", "客户名称", "客户简称", "客户名", "买方", "购货单位", "单位名称", "订货单位"),
    "code": ("编码", "商品编码", "产品编码", "物料编码", "货号", "产品编号", "商品编号", "sku", "编号"),
    "qty": ("数量", "订购数量", "购买数量", "订单数量", "件数", "台数", "套数"),
    "name": ("名称", "产品名称", "商品名称", "品名", "物料名称", "货物名称"),
    "spec": ("规格", "规格型号", "型号"),
    "unit": ("单位", "计量单位", "包装单位"),
    "price": ("标准价", "标准价格", "目录价", "零售价", "单价", "报价", "价格", "含税价", "不含税价"),
    "cost": ("成本", "成本价", "成本单价", "采购成本", "进价", "单位成本"),
    "min_disc": ("最低折扣", "最低折扣率", "折扣下限", "底价折扣", "最低折扣%"),
    "disc": ("折扣率", "折扣", "客户折扣", "折扣%"),
    "proto": ("协议价", "协议价格", "合同价", "客户价", "特价", "约定价"),
    "note": ("备注", "说明", "备注说明"),
}

ROLE_ORDER = ["cust", "code", "qty", "name", "spec", "unit", "price", "cost", "min_disc",
              "disc", "proto", "note"]

ROLE_NAME = {
    "cust": "客户", "code": "编码", "qty": "数量", "name": "名称", "spec": "规格", "unit": "单位",
    "price": "标准价", "cost": "成本", "min_disc": "最低折扣", "disc": "折扣率",
    "proto": "协议价", "note": "备注",
}

EXCEL_EPOCH = date(1899, 12, 30)
DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def code_key(v):
    return re.sub(r"\s+", "", str(v or "")).upper()


def cust_key(v):
    return re.sub(r"\s+", "", str(v or ""))


def detect_columns(headers):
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
            if i in used or not h:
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


def score_order(cols):
    return (6 if "code" in cols else 0) + (5 if "qty" in cols else 0) \
        + (2 if "cust" in cols else 0) + len(cols)


def score_price(cols):
    return (7 if "price" in cols else 0) + (4 if "code" in cols else 0) \
        + (2 if "cost" in cols else 0) + (2 if "min_disc" in cols else 0) + len(cols) \
        - (6 if "qty" in cols else 0)


def score_rules(cols):
    if "cust" not in cols:
        return -1
    return (5 if ("disc" in cols or "proto" in cols) else 0) \
        + (3 if "disc" in cols else 0) + (3 if "proto" in cols else 0) + len(cols)


def find_header(rows, scorer):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        sc = scorer(cols)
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


# ---------- 数字 ----------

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
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def parse_pct(v):
    """85、85%、0.85 都认成 85（按标准价的 85%）；认不出返回 None"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        x = float(v)
    else:
        s = str(v).strip().replace("％", "%").replace("折", "").replace(" ", "").replace("　", "")
        if not s:
            return None
        m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)%?", s)
        if not m:
            return None
        x = float(m.group(1))
    if 0 < x <= 1:
        x *= 100
    return x


def parse_tiers(s):
    if not s:
        return list(DEFAULT_TIERS)
    out = []
    for part in re.split(r"[,，;；\s]+", str(s).strip()):
        if not part:
            continue
        m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*[:：=]\s*(\d+(?:\.\d+)?)%?", part)
        if not m:
            raise hk.UserError(f"--tiers 要写成 10:2,50:5 这样（满 10 件优惠 2%），认不出「{part}」")
        q, p = float(m.group(1)), float(m.group(2))
        if q <= 0 or not (0 <= p < 100):
            raise hk.UserError(f"--tiers 里的数量要大于 0、优惠比例要在 0–100% 之间：认不出「{part}」")
        out.append((q, p))
    out.sort()
    if not out:
        raise hk.UserError("--tiers 是空的：不想要阶梯折扣就整条去掉")
    return out


def r2(x):
    if x is None:
        return None
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def disc_txt(x):
    return "" if x is None else f"{x:g}%"


def qty_txt(x):
    if x is None:
        return ""
    return f"{x:,.0f}" if abs(x - round(x)) < 1e-9 else f"{x:,.2f}"


# ---------- 金额大写 ----------

CN_NUM = "零壹贰叁肆伍陆柒捌玖"
CN_UNIT = ["", "拾", "佰", "仟"]
CN_BIG = ["", "万", "亿", "兆"]


def _four(n):
    s, zero = "", False
    for i in range(3, -1, -1):
        d = n // 10 ** i % 10
        if d == 0:
            if s:
                zero = True
        else:
            if zero:
                s += "零"
                zero = False
            s += CN_NUM[d] + CN_UNIT[i]
    return s


def rmb_upper(amount):
    if amount is None:
        return ""
    cents = int(Decimal(str(abs(amount))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP) * 100)
    if cents == 0:
        return "零元整"
    yuan, jiao, fen = cents // 100, cents // 10 % 10, cents % 10
    s = ""
    if yuan:
        groups, n = [], yuan
        while n:
            groups.append(n % 10000)
            n //= 10000
        parts = []
        for gi in range(len(groups) - 1, -1, -1):
            g = groups[gi]
            if g == 0:
                if parts and parts[-1] != "零":
                    parts.append("零")
                continue
            if parts and parts[-1] != "零" and g < 1000:
                parts.append("零")
            parts.append(_four(g) + CN_BIG[gi])
        s = re.sub("零+", "零", "".join(parts))
        if s.endswith("零"):
            s = s[:-1]
        s += "元"
    if jiao == 0 and fen == 0:
        s += "整"
    else:
        if jiao:
            s += CN_NUM[jiao] + "角"
        elif yuan:
            s += "零"
        if fen:
            s += CN_NUM[fen] + "分"
        else:
            s += "整"
    return ("负" if amount < 0 else "") + s


# ---------- 解析 ----------

def parse_orders(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        code = str(g("code") or "").strip()
        cust = str(g("cust") or "").strip()
        if code in ("合计", "小计", "总计") or cust in ("合计", "小计", "总计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        out.append({
            "row": i + 1, "cust": cust, "code": code,
            "qty": to_num(g("qty")), "name": str(g("name") or "").strip(),
            "spec": str(g("spec") or "").strip(), "unit": str(g("unit") or "").strip(),
            "price": to_num(g("price")), "cost": to_num(g("cost")),
            "note": str(g("note") or "").strip(),
        })
    return out


def parse_prices(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        code = str(g("code") or "").strip()
        if code in ("合计", "小计", "总计") or code.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        out.append({
            "row": i + 1, "code": code, "name": str(g("name") or "").strip(),
            "spec": str(g("spec") or "").strip(), "unit": str(g("unit") or "").strip(),
            "price": to_num(g("price")), "cost": to_num(g("cost")),
            "min_disc_raw": str(g("min_disc") or "").strip(),
            "min_disc": parse_pct(g("min_disc")),
        })
    return out


def parse_rules(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        cust = str(g("cust") or "").strip()
        code = str(g("code") or "").strip()
        disc_raw = str(g("disc") or "").strip()
        proto = to_num(g("proto"))
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        if not cust or cust in ("合计", "小计", "总计"):
            continue
        out.append({
            "row": i + 1, "cust": cust, "code": code,
            "disc_raw": disc_raw, "disc": parse_pct(g("disc")),
            "proto": proto,
        })
    return out


# ---------- 计算 ----------

def tier_pct(qty, tiers):
    pct = None
    for q, p in tiers:
        if qty >= q:
            pct = p
    return pct


def build_lines(orders, prices, cust_disc, bad_disc, proto, tiers, tax, incl_tax, min_gp):
    lines, warns = [], []
    seen_bad_disc = set()

    def warn(lv, typ, o, text, fix, unit=None, std=None):
        warns.append({"lv": lv, "typ": typ, "cust": o["cust"], "code": o["code"],
                      "name": o["name"], "qty": o["qty"], "unit": unit, "standard": std,
                      "text": text, "fix": fix})

    for o in orders:
        p = prices.get(code_key(o["code"]))
        ln = {
            "cust": o["cust"], "code": o["code"], "name": o["name"], "spec": o["spec"],
            "unit": o["unit"], "qty": o["qty"], "note": o["note"], "priced": False,
            "method": "未计价", "standard": p["price"] if p else None,
            "unit_list": None, "unit_net": None, "unit_gross": None,
            "amount_net": None, "tax_amt": None, "total": None,
            "discount": None, "cost_unit": p["cost"] if p else None, "cost_total": None,
            "gp": None, "gp_rate": None, "floor": None, "below_floor": False,
            "warn": [], "fix": "",
        }
        if not o["name"] and p:
            ln["name"] = p["name"]
        if not o["spec"] and p:
            ln["spec"] = p["spec"]
        if not o["unit"] and p:
            ln["unit"] = p["unit"]

        if not o["code"]:
            warn("✘", "编码为空", o, "这一行没有编码，没法对价目表", "补上产品编码；没有编码不能报价")
            ln["note"] = ln["note"] or "缺编码，未计价"
            lines.append(ln)
            continue
        if p is None:
            warn("✘", "编码不存在", o,
                 f"订单里的编码 {o['code']} 在价目表里找不到", "核对编码，或在价目表补上这个产品；这一行没计价")
            ln["note"] = ln["note"] or "编码不在价目表，未计价"
            lines.append(ln)
            continue
        if o["qty"] is None:
            warn("✘", "数量异常", o, "数量没填或不是数字", "补上数量（只写数字）；这一行没计价")
            ln["note"] = ln["note"] or "数量没填，未计价"
            lines.append(ln)
            continue
        if o["qty"] <= 0:
            warn("✘", "数量异常", o, f"数量是 {qty_txt(o['qty'])}，不是正数",
                 "核对数量：0 或负数的行没法报价，确认是不是多录或退单")
            ln["note"] = ln["note"] or "数量不是正数，未计价"
            lines.append(ln)
            continue

        standard = p["price"]
        if standard is None or standard <= 0:
            warn("✘", "标准价异常", o,
                 f"价目表里 {o['code']} 的标准价是 {money(standard)}，不是正数",
                 "补上标准价；标准价是折扣、最低价和毛利的分母，不能为空或 0")
        ck = cust_key(o["cust"])
        cands = []
        pr = proto.get((ck, code_key(o["code"])))
        if pr is not None and pr > 0:
            cands.append((0, "协议价", pr))
            if standard is not None and standard > 0 and pr > standard + 1e-9:
                warn("⚠", "协议价高于标准价", o,
                     f"协议价 {money(pr)} 高于标准价 {money(standard)}",
                     "核对协议价：高于标准价要么是加急/小批量的加价，要么是录错了", unit=pr, std=standard)
        rate = cust_disc.get(ck)
        if rate is not None and 0 < rate <= 100 and standard is not None and standard > 0:
            cands.append((1, "客户折扣", standard * rate / 100.0))
        elif ck in bad_disc and ck not in seen_bad_disc:
            seen_bad_disc.add(ck)
            warn("⚠", "折扣认不出", o,
                 f"客户「{o['cust'] or CUST_NONE}」的折扣率「{bad_disc[ck]}」认不出或不合理",
                 "折扣率写 85 或 85%（按标准价的 85%）；认不出的按没有客户折扣算")
        pct = tier_pct(o["qty"], tiers)
        if pct is not None and standard is not None and standard > 0:
            cands.append((2, "阶梯折扣", standard * (1 - pct / 100.0)))
        if standard is not None and standard > 0:
            cands.append((3, "标准价", standard))
        if not cands:
            warn("✘", "无法定价", o, f"{o['code']} 没有任何可用的价格",
                 "补上标准价或协议价；这一行没计价")
            ln["note"] = ln["note"] or "没有可用价格，未计价"
            lines.append(ln)
            continue

        cands.sort(key=lambda x: (round(x[2], 6), x[0]))
        method, unit_list = cands[0][1], cands[0][2]
        ln["method"] = method
        ln["unit_list"] = r2(unit_list)
        if incl_tax:
            ln["unit_net"] = r2(unit_list / (1 + tax / 100.0))
            ln["unit_gross"] = r2(unit_list)
        else:
            ln["unit_net"] = r2(unit_list)
            ln["unit_gross"] = r2(unit_list * (1 + tax / 100.0))
        ln["amount_net"] = r2(ln["unit_net"] * o["qty"])
        ln["tax_amt"] = r2(ln["amount_net"] * tax / 100.0)
        ln["total"] = r2(ln["amount_net"] + ln["tax_amt"])
        if standard is not None and standard > 0:
            ln["discount"] = unit_list / standard * 100.0
        md = p["min_disc"]
        if standard is not None and standard > 0 and md is not None and 0 < md <= 100:
            ln["floor"] = r2(standard * md / 100.0)
            ln["below_floor"] = unit_list < standard * md / 100.0 - 0.005
            if ln["below_floor"]:
                warn("✘", "低于最低价", o,
                     f"成交单价 {money(ln['unit_net'])}（不含税）低于最低价 "
                     f"{money(r2(ln['floor'] / (1 + tax / 100.0) if incl_tax else ln['floor']))}"
                     f"，最低折扣 {disc_txt(md)}",
                     "要么提价到最低价以上，要么走特批；低于最低价的单要负责人签字",
                     unit=ln["unit_net"], std=standard)
        cost = p["cost"]
        if cost is not None:
            ln["cost_total"] = r2(cost * o["qty"])
            ln["gp"] = r2(ln["amount_net"] - ln["cost_total"])
            ln["gp_rate"] = (ln["gp"] / ln["amount_net"]) if ln["amount_net"] else None
            if ln["gp_rate"] is not None and ln["gp_rate"] * 100 < min_gp - 1e-9:
                warn("⚠", "毛利低于红线", o,
                     f"毛利率 {ln['gp_rate'] * 100:.1f}%，低于红线 {min_gp:g}%（毛利 {money(ln['gp'])}）",
                     "核对成本和折扣：提价、换更便宜的规格，或者这单不做",
                     unit=ln["unit_net"], std=standard)
        ln["priced"] = True
        lines.append(ln)
    return lines, warns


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

def sheet_name(cust, n):
    base = "报价单" if n == 1 else f"报价单-{cust or '未写客户'}"
    base = re.sub(r"[\[\]:*?/\\]", "", base).strip()[:31]
    return base or "报价单"


def quote_xlsx(out, lines, today, tax, seller, min_gp):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.properties import PageSetupProperties

    thin = Side(style="thin", color="A6A6A6")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    head_fill = PatternFill("solid", fgColor="DCE6F1")

    groups = {}
    for ln in lines:
        groups.setdefault(ln["cust"], []).append(ln)
    keys = sorted(groups, key=lambda c: (c == "", c))
    wb = Workbook()
    wb.remove(wb.active)

    for idx, ckey in enumerate(keys, 1):
        g = groups[ckey]
        ws = wb.create_sheet(sheet_name(ckey, len(keys)))
        cust_label = ckey or CUST_NONE
        widths = [6, 14, 24, 15, 6, 8, 12, 14, 8, 11, 14, 20]
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w

        ws.merge_cells("A1:L1")
        c = ws["A1"]
        c.value = seller or "（公司名称）"
        c.font = Font(bold=True, size=13, name="宋体")
        c.alignment = Alignment(horizontal="center")

        ws.merge_cells("A2:L2")
        c = ws["A2"]
        c.value = "报 价 单"
        c.font = Font(bold=True, size=20, name="宋体")
        c.alignment = Alignment(horizontal="center")
        ws.row_dimensions[2].height = 34

        ws.merge_cells("A3:D3")
        ws["A3"] = f"客户：{cust_label}"
        ws.merge_cells("E3:G3")
        ws["E3"] = f"报价日期：{today.isoformat()}"
        ws.merge_cells("H3:L3")
        ws["H3"] = f"报价单号：BJ{today.strftime('%Y%m%d')}-{idx:02d}"
        for ref in ("A3", "E3", "H3"):
            ws[ref].font = Font(size=11, name="宋体")

        head = ["序号", "编码", "名称", "规格", "单位", "数量", "单价（不含税）", "金额（不含税）",
                "税率", "税额", "价税合计", "备注"]
        hr = 5
        for j, h in enumerate(head, 1):
            c = ws.cell(hr, j, h)
            c.font = Font(bold=True, size=10.5, name="宋体")
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border
        ws.row_dimensions[hr].height = 30

        net = tax_sum = gross = 0.0
        r = hr
        for i, ln in enumerate(g, 1):
            r = hr + i
            note = ln["note"]
            if not ln["priced"] and not note:
                note = "未计价"
            vals = [i, ln["code"], ln["name"], ln["spec"], ln["unit"], ln["qty"],
                    ln["unit_net"], ln["amount_net"], tax / 100.0, ln["tax_amt"],
                    ln["total"], note]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                c.border = border
                c.font = Font(size=10.5, name="宋体")
                if j == 1:
                    c.alignment = Alignment(horizontal="center")
                elif j == 6:
                    c.number_format = "#,##0"
                    c.alignment = Alignment(horizontal="right")
                elif j == 9:
                    c.number_format = "0%"
                    c.alignment = Alignment(horizontal="center")
                elif j in (7, 8, 10, 11):
                    c.number_format = "#,##0.00"
                    c.alignment = Alignment(horizontal="right")
                elif j == 5:
                    c.alignment = Alignment(horizontal="center")
            if not ln["priced"]:
                ws.cell(r, 7, None)
                ws.cell(r, 8, None)
                ws.cell(r, 10, None)
                ws.cell(r, 11, None)
                for j in range(1, 13):
                    ws.cell(r, j).fill = PatternFill("solid", fgColor="EDEDED")
            else:
                net += ln["amount_net"] or 0
                tax_sum += ln["tax_amt"] or 0
                gross += ln["total"] or 0

        net, tax_sum, gross = r2(net), r2(tax_sum), r2(gross)
        total_rows = [
            ("合计（不含税）", 8, net, "#,##0.00"),
            (f"税额（税率 {tax:g}%）", 10, tax_sum, "#,##0.00"),
            ("价税合计", 11, gross, "#,##0.00"),
        ]
        for k, (label, col, val, fmt) in enumerate(total_rows, 1):
            rr = r + k
            ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=6)
            c = ws.cell(rr, 1, label)
            c.font = Font(bold=True, size=10.5, name="宋体")
            c.alignment = Alignment(horizontal="right", vertical="center")
            for j in range(1, 13):
                ws.cell(rr, j).border = border
            vc = ws.cell(rr, col, val)
            vc.number_format = fmt
            vc.font = Font(bold=True, size=10.5, name="宋体")
            vc.alignment = Alignment(horizontal="right", vertical="center")

        rr = r + 4
        ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=6)
        c = ws.cell(rr, 1, "金额大写")
        c.font = Font(bold=True, size=10.5, name="宋体")
        c.alignment = Alignment(horizontal="right", vertical="center")
        ws.merge_cells(start_row=rr, start_column=7, end_row=rr, end_column=12)
        c = ws.cell(rr, 7, "人民币" + rmb_upper(gross))
        c.font = Font(size=10.5, name="宋体")
        c.alignment = Alignment(horizontal="left", vertical="center")
        for j in range(1, 13):
            ws.cell(rr, j).border = border

        foot = r + 6
        ws.merge_cells(start_row=foot, start_column=1, end_row=foot, end_column=12)
        ws.cell(foot, 1, "报价有效期：30 天　　付款方式：　　　　交货期：　　　　报价人：")
        ws.merge_cells(start_row=foot + 1, start_column=1, end_row=foot + 1, end_column=12)
        ws.cell(foot + 1, 1,
                f"说明：单价为不含税价，税额按 {tax:g}% 计；毛利红线 {min_gp:g}%。"
                "本报价单在本机生成，最终成交价以双方确认的合同为准。")
        for rr2 in (foot, foot + 1):
            ws.cell(rr2, 1).font = Font(size=9, name="宋体")
            ws.cell(rr2, 1).alignment = Alignment(horizontal="left", vertical="center")

        ws.print_area = f"A1:L{foot + 2}"
        ws.page_setup.orientation = "portrait"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.print_options.horizontalCentered = True

    wb.save(str(out))


def margin_xlsx(out, lines, today, min_gp, tax, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")

    priced = [ln for ln in lines if ln["priced"]]
    net = r2(sum(ln["amount_net"] or 0 for ln in priced))
    cost = r2(sum(ln["cost_total"] or 0 for ln in priced if ln["cost_total"] is not None))
    gp = r2(net - cost) if any(ln["cost_total"] is not None for ln in priced) else None
    gp_rate = (gp / net) if (gp is not None and net) else None

    wb = Workbook()
    ws = wb.active
    ws.title = "毛利明细"
    ws["A1"] = f"毛利分析（报价日期 {today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines_txt = [
        f"计价 {len(priced)} 行（另有 {len(lines) - len(priced)} 行没计价）："
        f"不含税金额 {money(net)}，成本 {money(cost)}，毛利 {money(gp)}"
        + (f"，毛利率 {gp_rate * 100:.1f}%" if gp_rate is not None else "（有行没填成本，毛利率算不全）"),
        f"毛利红线 {min_gp:g}%；低于红线的行标黄，成交价低于最低价的行标红。",
    ]
    if meta:
        lines_txt += list(meta)
    for i, t in enumerate(lines_txt, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines_txt) + 1
    head = ["序号", "客户", "编码", "名称", "规格", "数量", "定价方式", "标准价", "成交单价",
            "折扣", "不含税金额", "单位成本", "成本合计", "毛利", "毛利率", "最低价",
            "是否低于最低价", "预警"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    widths = [5, 14, 13, 22, 15, 8, 10, 11, 11, 8, 13, 10, 12, 11, 9, 10, 12, 18]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for r, ln in enumerate(lines, hrow + 1):
        vals = [r - hrow, ln["cust"] or CUST_NONE, ln["code"], ln["name"], ln["spec"], ln["qty"],
                ln["method"], ln["standard"], ln["unit_net"],
                ln["discount"] / 100.0 if ln["discount"] is not None else None,
                ln["amount_net"], ln["cost_unit"], ln["cost_total"], ln["gp"],
                ln["gp_rate"], ln["floor"], "低于" if ln["below_floor"] else "",
                "；".join(ln["warn"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j == 6:
                c.number_format = "#,##0"
            elif j in (8, 9, 11, 12, 13, 14, 16):
                c.number_format = "#,##0.00"
            elif j in (10, 15):
                c.number_format = "0.0%"
            if j in (1, 17):
                c.alignment = Alignment(horizontal="center")
        if ln["below_floor"]:
            for j in (9, 10, 17):
                ws.cell(r, j).fill = red
        if ln["gp_rate"] is not None and ln["gp_rate"] * 100 < min_gp - 1e-9:
            ws.cell(r, 15).fill = yellow
    tr = hrow + 1 + len(lines)
    ws.cell(tr, 1, "合计").font = Font(bold=True)
    ws.merge_cells(start_row=tr, start_column=1, end_row=tr, end_column=5)
    for j, v in ((11, net), (13, cost), (14, gp)):
        c = ws.cell(tr, j, v)
        c.number_format = "#,##0.00"
        c.font = Font(bold=True)
    if gp_rate is not None:
        c = ws.cell(tr, 15, gp_rate)
        c.number_format = "0.0%"
        c.font = Font(bold=True)

    # 按客户
    sh = wb.create_sheet("按客户")
    head_c = ["客户", "行数", "数量", "不含税金额", "成本", "毛利", "毛利率", "低于最低价行数",
              "毛利红线以下行数"]
    for j, h in enumerate(head_c, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate([18, 8, 10, 14, 13, 13, 9, 14, 16], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    rows_c = []
    for ckey in sorted({ln["cust"] for ln in lines}):
        g = [ln for ln in lines if ln["cust"] == ckey and ln["priced"]]
        n_net = r2(sum(ln["amount_net"] or 0 for ln in g))
        n_cost = r2(sum(ln["cost_total"] or 0 for ln in g if ln["cost_total"] is not None))
        n_gp = r2(n_net - n_cost) if any(ln["cost_total"] is not None for ln in g) else None
        rows_c.append([ckey or CUST_NONE, len(g), sum(ln["qty"] or 0 for ln in g), n_net, n_cost,
                       n_gp, (n_gp / n_net) if (n_gp is not None and n_net) else None,
                       sum(1 for ln in g if ln["below_floor"]),
                       sum(1 for ln in g if ln["gp_rate"] is not None
                           and ln["gp_rate"] * 100 < min_gp - 1e-9)])
    for r, vals in enumerate(rows_c, 2):
        for j, v in enumerate(vals, 1):
            c = sh.cell(r, j, v)
            if j == 3:
                c.number_format = "#,##0"
            elif j in (4, 5, 6):
                c.number_format = "#,##0.00"
            elif j == 7:
                c.number_format = "0.0%"
    wb.save(str(out))


def alert_xlsx(out, warns, today, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")

    order = {"✘": 0, "⚠": 1, "·": 2}
    rows = sorted(warns, key=lambda w: (order.get(w["lv"], 3), w["cust"] or "", w["code"]))

    wb = Workbook()
    ws = wb.active
    ws.title = "预警清单"
    ws["A1"] = f"报价预警清单（报价日期 {today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    n_bad = sum(1 for w in warns if w["lv"] == "✘")
    n_warn = sum(1 for w in warns if w["lv"] == "⚠")
    lines = [
        f"共 {len(warns)} 条：✘ 必须处理 {n_bad} 条，⚠ 留意 {n_warn} 条。",
        "✘ 编码不存在、数量异常、低于最低价；⚠ 毛利低于红线、协议价偏高、折扣认不出。",
    ]
    if meta:
        lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "级别", "类型", "客户", "编码", "名称", "数量", "成交单价", "标准价", "说明", "建议"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    for j, w in enumerate([5, 6, 14, 16, 13, 22, 8, 11, 11, 52, 44], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for r, w in enumerate(rows, hrow + 1):
        vals = [r - hrow, w["lv"], w["typ"], w["cust"] or CUST_NONE, w["code"], w["name"],
                w["qty"], w["unit"], w["standard"], w["text"], w["fix"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j == 7:
                c.number_format = "#,##0"
            elif j in (8, 9):
                c.number_format = "#,##0.00"
            if j in (1, 2):
                c.alignment = Alignment(horizontal="center")
        fill = red if w["lv"] == "✘" else (yellow if w["lv"] == "⚠" else None)
        if fill:
            for j in (2,):
                ws.cell(r, j).fill = fill
    if not rows:
        ws.cell(hrow + 1, 1, "没有预警。")
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    from openpyxl.worksheet.properties import PageSetupProperties
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    wb.save(str(out))
    return len(rows)


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
        return d
    return date.today()


def pick_order(sheets, skip=None):
    best = None
    for name, rows in sheets:
        if skip is not None and name == skip:
            continue
        hrow, cols = find_header(rows, score_order)
        if hrow is None or "code" not in cols or "qty" not in cols:
            continue
        sc = score_order(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def pick_price(sheets, skip=None):
    best = None
    for name, rows in sheets:
        if skip is not None and name == skip:
            continue
        hrow, cols = find_header(rows, score_price)
        if hrow is None or "code" not in cols or "price" not in cols:
            continue
        sc = score_price(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def pick_rules(sheets, skip=None):
    best = None
    for name, rows in sheets:
        if skip is not None and name == skip:
            continue
        hrow, cols = find_header(rows, score_rules)
        if hrow is None or score_rules(cols) < 0 or "cust" not in cols:
            continue
        if "disc" not in cols and "proto" not in cols:
            continue
        sc = score_rules(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    ob = pick_order(sheets)
    if ob is None:
        raise hk.UserError("没认出订单表：表头至少要有 编码 和 数量 两列（客户建议也写上），"
                           "表头放在前几行，别合并单元格")
    _, osc, orows, ohrow, ocols = ob
    orders = parse_orders(orows, ohrow, ocols)
    if not orders:
        raise hk.UserError("表头认出来了，但一行订单也没读到：检查是不是从表头下面就开始空着")

    price_src, price_rows = "", []
    pb = None
    if getattr(a, "price", None):
        pf = hk.need_file(a.price, ".xlsx", ".xlsm", ".csv", ".xls")
        psheets = open_book(pf)
        pb = pick_price(psheets)
        if pb is None:
            raise hk.UserError("--price 这个文件里没认出价目表：表头要有 编码 和 标准价")
        _, psc, prows, phrow, pcols = pb
        price_rows = parse_prices(prows, phrow, pcols)
        price_src = f"{pf.name} · {psc}"
    else:
        pb = pick_price(sheets, skip=osc)
        if pb is not None:
            _, psc, prows, phrow, pcols = pb
            price_rows = parse_prices(prows, phrow, pcols)
            price_src = f"{f.name} · {psc}"

    if price_rows:
        prices = {}
        for p in price_rows:
            prices.setdefault(code_key(p["code"]), p)
    else:
        if "price" not in ocols:
            raise hk.UserError("没有价目表：用 --price 指定，或者在同一个 Excel 里加一张「价目表」"
                               "（至少要有 编码 和 标准价）；订单里也可以带 标准价 列")
        prices = {}
        for o in orders:
            if o["code"] and o["price"] is not None:
                prices.setdefault(code_key(o["code"]), {
                    "row": o["row"], "code": o["code"], "name": o["name"], "spec": o["spec"],
                    "unit": o["unit"], "price": o["price"], "cost": o["cost"],
                    "min_disc_raw": "", "min_disc": None,
                })
        price_src = f"{f.name} · {osc}（用订单里的标准价列）"

    # 客户规则：优先 --rules，再找订单文件里的表，再找价目表文件里的表
    rules_src, rule_rows = "没有客户规则（按标准价和阶梯折扣）", []
    if getattr(a, "rules", None):
        rf = hk.need_file(a.rules, ".xlsx", ".xlsm", ".csv", ".xls")
        rsheets = open_book(rf)
        rb = pick_rules(rsheets)
        if rb is None:
            raise hk.UserError("--rules 这个文件里没认出客户规则表：表头要有 客户，"
                               "再加 折扣率 或（编码 + 协议价）")
        _, rsc, rrows, rhrow, rcols = rb
        rule_rows = parse_rules(rrows, rhrow, rcols)
        rules_src = f"{rf.name} · {rsc}"
    else:
        rb = pick_rules(sheets, skip=osc)
        src_name = f.name
        if rb is None and getattr(a, "price", None):
            rb = pick_rules(psheets, skip=pb[1] if pb else None)
            if rb is not None:
                src_name = pf.name
        if rb is not None:
            _, rsc, rrows, rhrow, rcols = rb
            rule_rows = parse_rules(rrows, rhrow, rcols)
            rules_src = f"{src_name} · {rsc}"

    cust_disc, bad_disc, proto = {}, {}, {}
    for r in rule_rows:
        ck = cust_key(r["cust"])
        if not ck:
            continue
        if r["disc_raw"]:
            if r["disc"] is not None and 0 < r["disc"] <= 100:
                cust_disc.setdefault(ck, r["disc"])
            else:
                bad_disc.setdefault(ck, r["disc_raw"])
        if r["code"] and r["proto"] is not None:
            proto.setdefault((ck, code_key(r["code"])), r["proto"])

    return {
        "f": f, "sheet": osc, "cols": ocols, "orders": orders,
        "prices": prices, "price_rows": price_rows, "price_src": price_src,
        "rule_rows": rule_rows, "rules_src": rules_src,
        "cust_disc": cust_disc, "bad_disc": bad_disc, "proto": proto,
    }


def cmd_quote(a):
    d = load(a)
    today = base_date(a)
    tax = a.tax
    if tax is None:
        tax = DEFAULT_TAX
    if tax < 0 or tax >= 100:
        raise hk.UserError("--tax 是税率，写 13 表示 13%，要在 0–100 之间")
    tiers = parse_tiers(a.tiers)
    min_gp = a.min_gp if a.min_gp is not None else DEFAULT_MIN_GP

    lines, warns = build_lines(d["orders"], d["prices"], d["cust_disc"], d["bad_disc"],
                               d["proto"], tiers, tax, a.price_include_tax, min_gp)
    for ln in lines:
        ln["warn"] = [w["typ"] for w in warns if w["code"] == ln["code"] and w["cust"] == ln["cust"]]

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    qout = hk.new_path(out_dir / "报价单.xlsx")
    mout = hk.new_path(out_dir / "毛利分析.xlsx")
    aout = hk.new_path(out_dir / "预警清单.xlsx")

    meta = [f"数据来源：{d['f'].name}（工作表「{d['sheet']}」）；价目表 {d['price_src']}；"
            f"客户规则 {d['rules_src']}。"]
    quote_xlsx(qout, lines, today, tax, a.seller, min_gp)
    margin_xlsx(mout, lines, today, min_gp, tax, meta)
    alert_xlsx(aout, warns, today, meta)

    priced = [ln for ln in lines if ln["priced"]]
    net = r2(sum(ln["amount_net"] or 0 for ln in priced))
    tax_sum = r2(sum(ln["tax_amt"] or 0 for ln in priced))
    gross = r2(sum(ln["total"] or 0 for ln in priced))
    cost = r2(sum(ln["cost_total"] or 0 for ln in priced if ln["cost_total"] is not None))
    gp = r2(net - cost) if any(ln["cost_total"] is not None for ln in priced) else None
    gp_rate = (gp / net) if (gp is not None and net) else None
    n_bad = sum(1 for w in warns if w["lv"] == "✘")
    n_warn = sum(1 for w in warns if w["lv"] == "⚠")

    print(f"读表：{d['f'].name}（工作表「{d['sheet']}」）　{len(lines)} 行订单、"
          f"{len(d['prices'])} 个编码")
    print(f"价目表：{d['price_src']}")
    print(f"客户规则：{d['rules_src']}")
    print(f"报价日期 {today.isoformat()}　税率 {tax:g}%"
          + ("（价目表是含税价，已换算不含税）" if a.price_include_tax else "（价目表是不含税价）")
          + f"　阶梯折扣 " + ("、".join(f"满 {q:g} 件减 {p:g}%" for q, p in tiers) if tiers else "无"))
    print(f"合计：不含税 {money(net)}，税额 {money(tax_sum)}，价税合计 {money(gross)}"
          + (f"，毛利 {money(gp)}（{gp_rate * 100:.1f}%）" if gp_rate is not None else ""))

    print("\n一、按客户")
    rows = []
    for ckey in sorted({ln["cust"] for ln in lines}):
        g = [ln for ln in lines if ln["cust"] == ckey]
        gp_ = [ln for ln in g if ln["priced"]]
        n_net = r2(sum(ln["amount_net"] or 0 for ln in gp_))
        n_tax = r2(sum(ln["tax_amt"] or 0 for ln in gp_))
        n_gross = r2(sum(ln["total"] or 0 for ln in gp_))
        n_cost = r2(sum(ln["cost_total"] or 0 for ln in gp_ if ln["cost_total"] is not None))
        n_gp = r2(n_net - n_cost) if any(ln["cost_total"] is not None for ln in gp_) else None
        rows.append([ckey or CUST_NONE, len(g), len(gp_), money(n_net), money(n_tax),
                     money(n_gross), money(n_gp),
                     f"{n_gp / n_net * 100:.1f}%" if (n_gp is not None and n_net) else "—"])
    print_table(["客户", "行数", "计价", "不含税金额", "税额", "价税合计", "毛利", "毛利率"], rows)

    print(f"\n二、预警（✘ {n_bad} 条，⚠ {n_warn} 条）")
    if warns:
        top = [w for w in warns if w["lv"] == "✘"][:5] + [w for w in warns if w["lv"] == "⚠"][:5]
        for w in top:
            print(f"  {w['lv']} {w['typ']}｜{w['cust'] or CUST_NONE}｜{w['code']}：{w['text']}")
        if len(warns) > len(top):
            print(f"  （还有 {len(warns) - len(top)} 条，见预警清单）")
    else:
        print("  没有预警。")

    print("\n已生成：")
    print(f"  {qout}")
    print(f"    {len({ln['cust'] for ln in lines})} 张可打印报价单（按客户分表：抬头、客户、日期、"
          "明细、合计、税额、金额大写）")
    print(f"  {mout}")
    print("    2 张表：毛利明细（逐行毛利、毛利率、定价方式）、按客户")
    print(f"  {aout}")
    print(f"    {len(warns)} 条预警")
    print("\n价格或数量改过之后重新跑一次；同名文件不覆盖，旧的会加 _2 留着对比。")
    return 0


def cmd_check(a):
    d = load(a)
    prob = []

    def add(lv, who, rn, what, fix):
        prob.append((lv, who or "（没写编码）", rn, what, fix))

    price_rows = d["price_rows"]
    if price_rows:
        seen = {}
        for p in price_rows:
            if p["code"]:
                seen.setdefault(code_key(p["code"]), []).append(p)
        for p in price_rows:
            if not p["code"]:
                add("✘", p["name"], p["row"], "价目表这一行缺编码",
                    "补上编码：订单按编码对价，没编码的没法报价")
                continue
            rows_p = seen.get(code_key(p["code"]), [])
            if len(rows_p) > 1:
                rows_txt = "、".join(str(x["row"]) for x in rows_p)
                add("✘", p["code"], p["row"], f"价目表里编码 {p['code']} 重复（第 {rows_txt} 行）",
                    "一个编码一行：重复的合并，确认用哪个标准价；报价只用第一行")
            if p["price"] is None:
                add("✘", p["code"], p["row"], "标准价空着或不是数字",
                    "补上标准价：折扣、最低价和毛利都要用它")
            elif p["price"] <= 0:
                add("✘", p["code"], p["row"], f"标准价是 {money(p['price'])}，不是正数",
                    "标准价要大于 0：确认是不是把赠品或样品混进了价目表")
            if p["cost"] is not None and p["price"] is not None and p["cost"] > p["price"]:
                add("⚠", p["code"], p["row"],
                    f"成本 {money(p['cost'])} 高于标准价 {money(p['price'])}",
                    "核对成本和标准价：成本高于售价，按标准价卖就是亏的")
            if p["min_disc_raw"]:
                if p["min_disc"] is None:
                    add("✘", p["code"], p["row"],
                        f"最低折扣写的是「{p['min_disc_raw']}」，认不出",
                        "写成 80 或 80%（意思是成交价不能低于标准价的 80%）")
                elif p["min_disc"] <= 0 or p["min_disc"] > 100:
                    add("✘", p["code"], p["row"],
                        f"最低折扣是 {p['min_disc']:g}%，超出 0–100%",
                        "最低折扣要大于 0、不超过 100：120 就是允许卖得比标准价还贵，多半写错了")
            elif p["min_disc_raw"] == "" and p["code"]:
                add("·", p["code"], p["row"], "没填最低折扣",
                    "补上最低折扣：没有它就算不出「低于最低价」的预警")
    else:
        if "price" not in d["cols"]:
            add("✘", "（价目表）", 0, "没有价目表，订单表里也没有标准价列",
                "用 --price 指定价目表，或在订单表加上标准价列")

    for r in d["rule_rows"]:
        if r["disc_raw"]:
            if r["disc"] is None:
                add("✘", r["cust"], r["row"], f"客户「{r['cust']}」的折扣率「{r['disc_raw']}」认不出",
                    "写成 85 或 85%（按标准价的 85%）；「八五折」这种写法认不出")
            elif r["disc"] <= 0 or r["disc"] > 100:
                add("✘", r["cust"], r["row"],
                    f"客户「{r['cust']}」的折扣率是 {r['disc']:g}%，超出 0–100%",
                    "折扣率要在 0–100 之间：100 是不打折，120 是加价，要单独说明")
        if r["code"] and r["proto"] is not None and r["proto"] <= 0:
            add("✘", r["cust"], r["row"],
                f"协议价 {money(r['proto'])} 不是正数（客户 {r['cust']}，编码 {r['code']}）",
                "补上正的协议价；0 或负数的协议价不能用")
        if r["proto"] is not None and not r["code"]:
            add("⚠", r["cust"], r["row"], "填了协议价但没写编码",
                "协议价是按编码约定的：补上编码，或者把这行的协议价清空")

    proto_seen = {}
    for r in d["rule_rows"]:
        if r["code"] and r["proto"] is not None:
            proto_seen.setdefault((cust_key(r["cust"]), code_key(r["code"])), []).append(r)
    for (ck, ck2), rs_ in proto_seen.items():
        if len(rs_) > 1:
            rows_txt = "、".join(str(x["row"]) for x in rs_)
            add("⚠", rs_[0]["cust"], rs_[0]["row"],
                f"客户 {rs_[0]['cust']} 的编码 {rs_[0]['code']} 有多条协议价（第 {rows_txt} 行）",
                "同一客户同一编码留一条；报价只用第一条，确认哪个是有效的")

    seen_code = set(d["prices"])
    for o in d["orders"]:
        if not o["code"]:
            add("✘", o["cust"], o["row"], "订单这一行缺编码", "补上产品编码")
        elif code_key(o["code"]) not in seen_code:
            add("✘", o["cust"], o["row"], f"订单编码 {o['code']} 在价目表里找不到",
                "核对编码：可能是录错、停产或者价目表还没补上；这一行不会计价")
        if o["qty"] is None:
            add("⚠", o["cust"], o["row"], "数量没填或不是数字", "补上数量（只写数字）")
        elif o["qty"] <= 0:
            add("✘", o["cust"], o["row"], f"数量是 {qty_txt(o['qty'])}，不是正数",
                "核对数量：0 或负数不能报价，确认是不是多录或退单")
        if not o["cust"]:
            add("⚠", o["code"], o["row"], "订单没写客户",
                "补上客户：客户折扣和协议价都按客户对，不写就按标准价")
        p = d["prices"].get(code_key(o["code"]))
        if p and p["cost"] is None:
            add("·", o["code"], o["row"], f"{o['code']} 在价目表里没填成本",
                "补上成本：不然这一行的毛利和毛利率算不出来")

    order_lv = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda x: (order_lv[x[0]], x[2]))
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"报价数据检查：{d['f'].name}（工作表「{d['sheet']}」）　"
          f"{len(d['orders'])} 行订单、{len(d['price_rows'])} 行价目表、"
          f"{len(d['rule_rows'])} 条客户规则")
    print(f"价目表：{d['price_src']}；客户规则：{d['rules_src']}")
    print("认出订单列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in d["cols"]))
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, who, rn, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {who}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话单价、税额和毛利都会算错")
    print()
    dump(warn, "⚠", "留意：成本、数量或协议价对不上")
    print()
    dump(info, "·", "看情况：提前补齐，报价和毛利分析才完整")

    print(f"\n合计：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 quote；不然报价单和毛利分析都不可信。")
    else:
        print("✘ 没有；可以跑 quote 出报价单、毛利分析和预警清单。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)

    # 客户, 编码, 数量, 备注
    orders = [
        ("宏远机械", "A1001", 12, "年协客户，走客户折扣"),
        ("宏远机械", "A1002", 6, "有协议价"),
        ("宏远机械", "B2001", 200, "批量备件"),
        ("恒信装备", "A1003", 15, "折扣率写法有问题"),
        ("恒信装备", "D4003", 4, "协议价高于标准价，需核对"),
        ("恒信装备", "A1001", 0, "数量写成 0"),
        ("青云科技", "C3001", 30, ""),
        ("青云科技", "B2001", 5, "协议价低于最低价"),
        ("青云科技", "Z9999", 10, "编码不在价目表"),
        ("新元自动化", "C3002", 120, "没有客户规则，走阶梯折扣"),
    ]

    prices = [
        ("A1001", "伺服电机", "1.5kW", "台", 3200, 2400, 80),
        ("A1002", "伺服驱动器", "2.2kW", "台", 4800, 3600, 80),
        ("A1003", "减速机", "1:10", "台", 2600, 1900, 82),
        ("B2001", "联轴器", "φ25", "个", 180, 110, 75),
        ("B2002", "同步带", "800-8M", "条", 0, 60, 70),
        ("C3001", "直线导轨", "HGH20", "根", 420, 300, 78),
        ("C3002", "滚珠丝杠", "SFU1605", "根", 680, 470, 78),
        ("D4001", "控制柜", "800×600", "台", 5600, 4300, 120),
        ("D4002", "触摸屏", "10.1 寸", "台", 1850, 2100, 80),
        ("D4003", "变频器", "7.5kW", "台", 3900, 2900, 80),
        ("A1001", "伺服电机", "1.5kW", "台", 3100, 2300, 80),
    ]

    # 客户, 折扣率, 编码, 协议价
    rules = [
        ("宏远机械", 88, "", ""),
        ("恒信装备", "八五折", "", ""),
        ("青云科技", 92, "", ""),
        ("宏远机械", "", "A1002", 4000),
        ("恒信装备", "", "D4003", 4100),
        ("青云科技", "", "B2001", 120),
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "订单明细.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "订单明细.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "订单"
    ws["A1"] = "示例订单明细（客户、编码、数量都是编的，只用来试 check / quote）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["客户", "编码", "数量", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(orders, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 3:
                c.number_format = "#,##0"
    for j, w in enumerate([16, 14, 9, 32], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("价目表")
    ws2["A1"] = "示例价目表（标准价、成本都是编的）"
    ws2["A1"].font = Font(bold=True, size=12)
    head2 = ["编码", "名称", "规格", "单位", "标准价", "成本", "最低折扣(%)"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(prices, 3):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if j in (5, 6):
                c.number_format = "#,##0.00"
            elif j == 7:
                c.number_format = "0"
    for j, w in enumerate([11, 16, 14, 7, 11, 11, 13], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("客户规则")
    head3 = ["客户", "折扣率(%)", "编码", "协议价"]
    for j, h in enumerate(head3, 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rules, 2):
        for j, v in enumerate(r, 1):
            c = ws3.cell(i, j, v)
            if j == 4 and v != "":
                c.number_format = "#,##0.00"
    for j, w in enumerate([16, 12, 11, 11], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))

    print(f"已存：{out}（三张表：订单、价目表、客户规则）")
    print(f"这份示例有 {len(orders)} 行订单、{len(prices)} 行价目表、{len(rules)} 条客户规则，"
          "故意留了 6 处问题：")
    print("  1. 价目表 A1001 出现两行（编码重复，标准价还不一样）")
    print("  2. 价目表 B2002 标准价是 0")
    print("  3. 价目表 D4002 成本 2100 高于标准价 1850")
    print("  4. 价目表 D4001 最低折扣 120（超过 100%）")
    print("  5. 客户规则里恒信装备的折扣率写成「八五折」，认不出")
    print("  6. 订单里青云科技 Z9999 的编码不在价目表")
    print("  另：恒信装备 A1001 数量 0；青云科技 B2001 协议价 120 低于最低价 135；"
          "恒信装备 D4003 协议价 4100 高于标准价 3900。")
    print("\n接着跑：check 订单明细.xlsx　和　quote 订单明细.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读价目表和订单、能写报价单和毛利分析")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("金额大写是脚本内置的，只用标准库，不需要额外装包；不生成 PDF，打印用 Excel 即可。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="pq.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("quote", help="出可打印报价单、毛利分析和预警清单")
    c.add_argument("file", help="订单明细（客户、编码、数量）")
    c.add_argument("--price", help="价目表文件（编码、名称、规格、单位、标准价、成本、最低折扣）")
    c.add_argument("--rules", help="客户规则文件（客户、折扣率 或 客户+编码+协议价）")
    c.add_argument("--sheet", help="订单明细在 Excel 的第几张表")
    c.add_argument("--tax", type=float, default=DEFAULT_TAX, help="税率 %%，默认 13")
    c.add_argument("--price-include-tax", action="store_true", help="价目表是含税价，自动换算不含税")
    c.add_argument("--tiers", help="阶梯数量折扣，如 10:2,50:5,100:8（满 N 件减 M%%）")
    c.add_argument("--min-gp", type=float, default=DEFAULT_MIN_GP, help="毛利率红线 %%，默认 15")
    c.add_argument("--seller", help="报价单抬头写的公司名")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="报价日期（默认今天），试数据时用")

    c = s.add_parser("check", help="查价目表、客户规则和订单：重复、标准价、成本、折扣、编码")
    c.add_argument("file")
    c.add_argument("--price", help="价目表文件")
    c.add_argument("--rules", help="客户规则文件")
    c.add_argument("--sheet")
    c.add_argument("--today", help="报价日期（默认今天）")

    c = s.add_parser("sample", help="造一份订单 + 价目表 + 客户规则的示例表，故意留 6 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天算（默认今天）")

    return hk.run(p, {"quote": cmd_quote, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
