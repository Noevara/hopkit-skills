"""过磅记录与结算：读磅单（磅单号、车牌、货物、毛重、皮重、净重、扣杂率、单价、日期、
供应商或客户、司磅员）和可选的合同价目表（货物、供应商或客户、单价），校验净重 = 毛重 − 皮重、
按扣杂率算结算重量、按单价算结算金额，按供应商/货物/日期汇总过磅车次、毛重、净重、扣杂量、
结算重量和金额；查毛重小于皮重、净重不符、同日同车重复过磅、扣杂率超上限、单价与价目表不符、
单价 ≤ 0。出过磅汇总.xlsx、结算单.xlsx、异常清单.xlsx。全部在本机算，不联网、不调模型。"""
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

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("过磅结算是按表里的读数和扣杂率算的：重量以磅秤打印单为准，单价以合同为准，"
            "扣杂率和水分折扣以收料方的化验单为准；金额是税前参考数，不含运费、税和罚款。")

CENT = Decimal("0.01")
TOL = Decimal("0.01")          # 净重和毛重−皮重允许的差（吨）
DISC_LIMIT = Decimal("0.20")   # 扣杂率上限，超过就要问
ZERO = Decimal("0")

# ---------- 表头 ----------

TICKET_ALIASES = {
    "no": ("磅单号", "过磅单号", "磅单编号", "单据号", "单号", "票号"),
    "plate": ("车牌", "车牌号", "车号", "车辆", "车牌号码"),
    "goods": ("货物", "品名", "货物名称", "物料", "品种", "货名"),
    "gross": ("毛重", "毛重吨", "总重", "重车重"),
    "tare": ("皮重", "皮重吨", "空车重", "空车皮重"),
    "net": ("净重", "净重吨", "实际重量", "实重"),
    "disc": ("扣杂率", "扣杂", "杂质率", "扣水率", "折扣率", "扣重率", "扣减率"),
    "price": ("单价", "价格", "合同单价", "结算单价"),
    "date": ("日期", "过磅日期", "称重日期", "业务日期", "磅单日期"),
    "party": ("供应商或客户", "供应商", "客户", "供应商/客户", "往来单位", "单位", "货主"),
    "who": ("司磅员", "过磅员", "称重员", "操作员", "经办人", "磅房"),
    "note": ("备注", "说明", "摘要"),
}
TICKET_ORDER = ["no", "plate", "goods", "gross", "tare", "net", "disc", "price",
                "date", "party", "who", "note"]
TICKET_NAME = {"no": "磅单号", "plate": "车牌", "goods": "货物", "gross": "毛重",
               "tare": "皮重", "net": "净重", "disc": "扣杂率", "price": "单价",
               "date": "日期", "party": "供应商或客户", "who": "司磅员", "note": "备注"}

PRICE_ALIASES = {
    "goods": ("货物", "品名", "货物名称", "物料", "品种", "货名"),
    "party": ("供应商或客户", "供应商", "客户", "供应商/客户", "往来单位", "单位"),
    "price": ("单价", "价格", "合同单价", "结算单价", "协议价"),
    "note": ("备注", "说明", "生效日期"),
}
PRICE_ORDER = ["goods", "party", "price", "note"]
PRICE_NAME = {"goods": "货物", "party": "供应商或客户", "price": "单价", "note": "备注"}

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


def score_ticket(cols):
    if "goods" not in cols and "plate" not in cols:
        return -1
    if "gross" not in cols or "tare" not in cols:
        return -1
    return (len(cols) + (3 if "date" in cols else 0) + (2 if "price" in cols else 0)
            + (2 if "party" in cols else 0) + (2 if "net" in cols else 0))


def score_price(cols):
    if "price" not in cols or "goods" not in cols:
        return -1
    if "gross" in cols or "net" in cols or "tare" in cols:
        return -1
    if "date" not in cols and "party" not in cols and "plate" not in cols:
        return len(cols)
    return len(cols) + (1 if "party" in cols else 0)


def find_header(rows, aliases, order, scorer):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = scorer(cols)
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
    """重量、单价转 Decimal：认 32.4、32.4 吨、1,024.50、￥420。转不了返回 None。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip()
    for ch in ("￥", "¥", "元", "/吨", "元/吨", "吨", "t", "T", "kg", ",", "，", " ", "　"):
        s = s.replace(ch, "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    try:
        return Decimal(s)
    except InvalidOperation:
        return None


def to_rate(v):
    """扣杂率统一成小数：3 / 3% / 3.5 都当 3%、3.5%，0.03 当 3%。
    规则：带 % 一律除以 100；不带 % 且 ≥1 除以 100；不带 % 且小于 1 按小数。"""
    if v is None or isinstance(v, bool):
        return None, ""
    raw = str(v).strip()
    if not raw:
        return None, ""
    pct = ("%" in raw) or ("％" in raw)
    x = to_dec(raw.replace("%", "").replace("％", ""))
    if x is None:
        return None, raw
    if pct or x >= 1:
        return x / 100, raw
    return x, raw


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def dsum(xs):
    return q(sum(xs, ZERO))


def fmt_d(d):
    return "" if d is None else d.isoformat()


def tons(x):
    return "—" if x is None else f"{x:,.2f}"


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def rate_txt(x):
    return "—" if x is None else f"{x * 100:.1f}%"


# ---------- 解析 ----------

def parse_tickets(rows, hrow, cols):
    out = []
    for i, r in enumerate(rows[hrow + 1:], hrow + 2):
        def g(k):
            j = cols.get(k)
            return r[j] if j is not None and j < len(r) else None

        vals = {k: g(k) for k in TICKET_ORDER}
        if not any(str(vals[k] or "").strip() for k in TICKET_ORDER):
            continue
        rate, rate_raw = to_rate(vals["disc"])
        out.append({
            "row": i,
            "no": "" if vals["no"] is None else str(vals["no"]).strip(),
            "plate": "" if vals["plate"] is None else str(vals["plate"]).strip(),
            "goods": "" if vals["goods"] is None else str(vals["goods"]).strip(),
            "gross": to_dec(vals["gross"]),
            "tare": to_dec(vals["tare"]),
            "net": to_dec(vals["net"]),
            "rate": rate, "rate_raw": rate_raw,
            "price": to_dec(vals["price"]),
            "date": parse_date(vals["date"]),
            "date_raw": "" if vals["date"] is None else str(vals["date"]).strip(),
            "party": "" if vals["party"] is None else str(vals["party"]).strip(),
            "who": "" if vals["who"] is None else str(vals["who"]).strip(),
            "note": "" if vals["note"] is None else str(vals["note"]).strip(),
        })
    return out


def parse_prices(rows, hrow, cols):
    out = []
    for i, r in enumerate(rows[hrow + 1:], hrow + 2):
        def g(k):
            j = cols.get(k)
            return r[j] if j is not None and j < len(r) else None

        goods = "" if g("goods") is None else str(g("goods")).strip()
        party = "" if g("party") is None else str(g("party")).strip()
        price = to_dec(g("price"))
        if not goods and price is None:
            continue
        out.append({"row": i, "goods": goods, "party": party, "price": price})
    return out


# ---------- 计算 ----------

def analyze(tickets, prices, tolerance=TOL, limit=DISC_LIMIT):
    problems = []
    seen_no = {}

    def prob(lv, pos, what, fix, kind="其他"):
        problems.append({"lv": lv, "pos": pos, "what": what, "fix": fix, "kind": kind})

    price_map = {}
    for p in prices:
        key = (norm(p["goods"]), norm(p["party"]))
        if key in price_map:
            prob("⚠", f"价目表第 {p['row']} 行",
                 f"「{p['goods']} / {p['party'] or '全部'}」的单价写了两次",
                 "一个组合只留一行，后写的那行不算", "价目表")
        price_map.setdefault(key, p["price"])

    # 同一天同一台车
    groups = {}
    for t in tickets:
        if t["date"] and t["plate"]:
            groups.setdefault((t["date"], norm(t["plate"])), []).append(t)
    dup = {k for k, v in groups.items() if len(v) > 1}

    for t in tickets:
        pos = f"磅单 {t['no']}" if t["no"] else f"第 {t['row']} 行"
        t["why"] = []          # 不能结算 / 要留意的原因
        t["flags"] = []
        t["settle_w"] = None
        t["amount"] = None
        t["net_used"] = None
        t["disc_w"] = None

        if t["no"]:
            key = norm(t["no"])
            if key in seen_no:
                prob("✘", pos, f"磅单号和第 {seen_no[key]} 行重复", "磅单号是一单一个，别复制", "磅单号重复")
            else:
                seen_no[key] = t["row"]
        if t["date"] is None:
            prob("⚠", pos, f"日期「{t['date_raw'] or '空'}」认不出", "写成 2026-11-30 这种格式", "日期")
        if not t["plate"]:
            prob("⚠", pos, "车牌是空的", "补上车牌，重复过磅和结算单都要用它", "车牌")

        # ---- 净重 ----
        g, ta, n = t["gross"], t["tare"], t["net"]
        calc = (g - ta) if (g is not None and ta is not None) else None
        if g is not None and ta is not None and g < ta:
            prob("✘", pos, f"毛重 {tons(g)} 吨小于皮重 {tons(ta)} 吨",
                 "重车比空车还轻：磅秤读数或单据填反了，这一单不结算", "毛重小于皮重")
            t["why"].append("毛重小于皮重")
            t["flags"].append("毛重小于皮重")
        elif n is None and calc is not None:
            t["net_used"] = q(calc)
            t["filled"] = True
        elif n is not None and calc is not None:
            if abs(n - calc) > tolerance:
                diff = q(n - calc)
                prob("✘", pos, f"净重 {tons(n)} 吨和毛重−皮重 {tons(calc)} 吨对不上（差 {tons(abs(diff))} 吨）",
                     "按毛重−皮重结算，让司磅员确认是哪张单填错了", "净重不符")
                t["flags"].append("净重不符")
            t["net_used"] = q(calc)
        elif n is not None:
            t["net_used"] = q(n)
            prob("⚠", pos, "毛重或皮重没填，核不了净重", "补上毛重和皮重，磅单上都有", "重量缺失")
            t["flags"].append("重量缺失")
        else:
            prob("⚠", pos, "毛重、皮重、净重都没填全", "至少要有毛重和皮重，才能算出净重", "重量缺失")
            t["why"].append("重量不全")
            t["flags"].append("重量缺失")

        # ---- 扣杂 ----
        rate = t["rate"]
        if rate is None:
            rate = ZERO
            t["note_auto"] = "扣杂率没填，按 0 算"
        if rate < 0:
            prob("⚠", pos, f"扣杂率 {rate_txt(rate)} 是负数", "扣杂率不能小于 0，看看是不是填错了", "扣杂率")
            t["flags"].append("扣杂率为负")
        if rate > limit:
            prob("✘", pos, f"扣杂率 {rate_txt(rate)} 超过上限 {rate_txt(limit)}",
                 "扣杂率这么高要化验单支撑，先和收料方核对", "扣杂率超上限")
            t["flags"].append("扣杂率超上限")
        t["rate_used"] = rate

        # ---- 单价 ----
        price = t["price"]
        if price is None:
            prob("⚠", pos, "单价是空的", "补上单价，不然算不出金额", "单价")
            t["why"].append("单价没填")
            t["flags"].append("单价缺失")
        elif price <= 0:
            prob("✘", pos, f"单价 {money(price)} 元不是正数", "单价必须大于 0，这单不结算", "单价小于等于 0")
            t["why"].append("单价不是正数")
            t["flags"].append("单价≤0")
        elif prices:
            key = (norm(t["goods"]), norm(t["party"]))
            if key not in price_map:
                prob("⚠", pos, f"价目表里没有「{t['goods']} / {t['party']}」这个组合",
                     "在价目表里补一行，或者确认供应商、货物名字有没有写差", "单价不符")
                t["flags"].append("价目表缺价")
            else:
                ref = price_map[key]
                if ref is not None and abs(price - ref) > Decimal("0.005"):
                    prob("⚠", pos, f"单价 {money(price)} 元和价目表的 {money(ref)} 元不一致",
                         "按磅单单价结算，差额和合同核对；真涨价了先改价目表", "单价不符")
                    t["flags"].append("单价不符")

        # ---- 重复过磅 ----
        if t["date"] and t["plate"] and (t["date"], norm(t["plate"])) in dup:
            others = [x["no"] or f"第 {x['row']} 行" for x in groups[(t["date"], norm(t["plate"]))]
                      if x is not t]
            prob("✘", pos, f"同日同车重复过磅（{fmt_d(t['date'])} 还有 {'、'.join(others)}）",
                 "一台车一天只能有一单：多的是作废单或补录，确认后删掉一单", "重复过磅")
            t["flags"].append("重复过磅")

        # ---- 结算 ----
        if t["net_used"] is not None and price is not None and price > 0 and "毛重小于皮重" not in t["why"]:
            disc_w = q(t["net_used"] * rate)
            settle_w = q(t["net_used"] * (1 - rate))
            t["disc_w"] = disc_w
            t["settle_w"] = settle_w
            t["amount"] = q(settle_w * price)
            t["settled"] = True
        else:
            t["settled"] = False

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order.get(p["lv"], 9), p["pos"]))

    # ---- 汇总 ----
    settled = [t for t in tickets if t["settled"]]

    def agg(keyfn):
        out = {}
        for t in settled:
            k = keyfn(t)
            z = out.setdefault(k, {"n": 0, "gross": ZERO, "tare": ZERO, "net": ZERO,
                                   "disc": ZERO, "settle": ZERO, "amount": ZERO})
            z["n"] += 1
            z["gross"] += t["gross"] or ZERO
            z["tare"] += t["tare"] or ZERO
            z["net"] += t["net_used"]
            z["disc"] += t["disc_w"]
            z["settle"] += t["settle_w"]
            z["amount"] += t["amount"]
        for z in out.values():
            for k in ("gross", "tare", "net", "disc", "settle", "amount"):
                z[k] = q(z[k])
        return out

    by_party = agg(lambda t: t["party"] or "(未填)")
    by_goods = agg(lambda t: t["goods"] or "(未填)")
    by_date = agg(lambda t: t["date"])
    by_all = agg(lambda t: (t["party"] or "(未填)", t["goods"] or "(未填)", t["date"]))

    total = {
        "n": len(tickets), "settled": len(settled),
        "gross": q(sum((t["gross"] or ZERO) for t in settled)),
        "tare": q(sum((t["tare"] or ZERO) for t in settled)),
        "net": q(sum(t["net_used"] for t in settled)),
        "disc": q(sum(t["disc_w"] for t in settled)),
        "settle": q(sum(t["settle_w"] for t in settled)),
        "amount": q(sum(t["amount"] for t in settled)),
    }
    tickets.sort(key=lambda t: (t["date"] is None, t["date"] or date.min, t["no"]))

    return {"tickets": tickets, "problems": problems, "by_party": by_party,
            "by_goods": by_goods, "by_date": by_date, "by_all": by_all,
            "total": total, "tolerance": tolerance, "limit": limit}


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+\S*", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

_STYLE = None


def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head_fill": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "bold": Font(bold=True),
        "big": Font(bold=True, size=12),
    }


def _sheet(wb, title, heading, note, head, rows, widths, numfmt=None, fills=None,
           first=False, total=None):
    from openpyxl.utils import get_column_letter
    st = _STYLE
    ws = wb.active if first else wb.create_sheet(title)
    if first:
        ws.title = title
    ws.append([heading])
    ws.cell(1, 1).font = st["big"]
    ws.append([note])
    ws.append(head)
    for j in range(1, len(head) + 1):
        c = ws.cell(3, j)
        c.font = st["bold"]
        c.fill = st["head_fill"]
        c.alignment = st["center"]
        c.border = st["box"]
    for i, vals in enumerate(rows):
        ws.append(list(vals))
        r = 4 + i
        for j in range(1, len(head) + 1):
            c = ws.cell(r, j)
            c.border = st["box"]
            if numfmt and j in numfmt:
                c.number_format = numfmt[j]
        if fills and fills[i]:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = st[fills[i]]
    if total is not None:
        ws.append(list(total))
        r = 4 + len(rows)
        for j in range(1, len(head) + 1):
            c = ws.cell(r, j)
            c.font = st["bold"]
            c.fill = st["green"]
            c.border = st["box"]
            if numfmt and j in numfmt:
                c.number_format = numfmt[j]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"
    return ws


def _f(x):
    return None if x is None else float(x)


def build_xlsx(paths, res, meta):
    global _STYLE
    from openpyxl import Workbook
    _STYLE = _styles()
    t = res["total"]

    # ---------- 过磅汇总 ----------
    wb = Workbook()
    head = ["序号", "供应商/客户", "车次", "毛重（吨）", "皮重（吨）", "净重（吨）",
            "扣杂量（吨）", "结算重量（吨）", "结算金额（元）", "扣杂率", "平均单价（元/吨）"]
    rows, fills = [], []
    for i, (k, z) in enumerate(sorted(res["by_party"].items(), key=lambda kv: -kv[1]["amount"]), 1):
        rows.append([i, k, z["n"], _f(z["gross"]), _f(z["tare"]), _f(z["net"]),
                     _f(z["disc"]), _f(z["settle"]), _f(z["amount"]),
                     _f(z["disc"] / z["net"]) if z["net"] else None,
                     _f(q(z["amount"] / z["settle"])) if z["settle"] else None])
        fills.append(None)
    _sheet(wb, "按供应商",
           f"过磅汇总（按供应商/客户，{meta['start']} ～ {meta['end']}）",
           "车次只算进了结算的单；扣杂量 = 净重 × 扣杂率，结算重量 = 净重 − 扣杂量，"
           "金额 = 结算重量 × 单价。毛重小于皮重、单价 ≤ 0 的单不进合计。",
           head, rows, [5, 22, 7, 11, 11, 11, 11, 13, 14, 9, 14],
           numfmt={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00",
                   8: "#,##0.00", 9: "#,##0.00", 10: "0.0%", 11: "#,##0.00"},
           first=True,
           total=["合计", f"{len(res['by_party'])} 家", t["settled"], _f(t["gross"]), _f(t["tare"]),
                  _f(t["net"]), _f(t["disc"]), _f(t["settle"]), _f(t["amount"]),
                  _f(t["disc"] / t["net"]) if t["net"] else None,
                  _f(q(t["amount"] / t["settle"])) if t["settle"] else None])

    # 按货物
    head2 = ["货物", "车次", "毛重（吨）", "净重（吨）", "扣杂量（吨）", "结算重量（吨）",
             "结算金额（元）", "平均单价（元/吨）"]
    rows2 = []
    for k, z in sorted(res["by_goods"].items(), key=lambda kv: -kv[1]["amount"]):
        rows2.append([k, z["n"], _f(z["gross"]), _f(z["net"]), _f(z["disc"]), _f(z["settle"]),
                      _f(z["amount"]),
                      _f(q(z["amount"] / z["settle"])) if z["settle"] else None])
    _sheet(wb, "按货物", "过磅汇总（按货物）",
           "同一货物不同供应商的价不一样，平均单价只看个大概，结算按磅单单价。",
           head2, rows2, [14, 7, 11, 11, 11, 13, 14, 14],
           numfmt={3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00",
                   7: "#,##0.00", 8: "#,##0.00"},
           total=["合计", t["settled"], _f(t["gross"]), _f(t["net"]), _f(t["disc"]),
                  _f(t["settle"]), _f(t["amount"]),
                  _f(q(t["amount"] / t["settle"])) if t["settle"] else None])

    # 按日期
    head3 = ["日期", "车次", "毛重（吨）", "净重（吨）", "扣杂量（吨）", "结算重量（吨）", "结算金额（元）"]
    rows3 = []
    for k in sorted([x for x in res["by_date"] if x is not None]):
        z = res["by_date"][k]
        rows3.append([fmt_d(k), z["n"], _f(z["gross"]), _f(z["net"]), _f(z["disc"]),
                      _f(z["settle"]), _f(z["amount"])])
    if None in res["by_date"]:
        z = res["by_date"][None]
        rows3.append(["日期没填", z["n"], _f(z["gross"]), _f(z["net"]), _f(z["disc"]),
                      _f(z["settle"]), _f(z["amount"])])
    _sheet(wb, "按日期", "过磅汇总（按日期）",
           "每天过了几车、结算多少吨、多少钱，和司磅室的日报对得上就行。",
           head3, rows3, [12, 7, 11, 11, 11, 13, 14],
           numfmt={3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00"},
           total=["合计", t["settled"], _f(t["gross"]), _f(t["net"]), _f(t["disc"]),
                  _f(t["settle"]), _f(t["amount"])])

    # 供应商 × 货物 × 日期
    head4 = ["供应商/客户", "货物", "日期", "车次", "毛重（吨）", "净重（吨）", "扣杂量（吨）",
             "结算重量（吨）", "结算金额（元）"]
    rows4 = []
    for (party, goods, d) in sorted(res["by_all"],
                                    key=lambda k: (str(k[0]), str(k[1]), k[2] or date.min)):
        z = res["by_all"][(party, goods, d)]
        rows4.append([party, goods, fmt_d(d), z["n"], _f(z["gross"]), _f(z["net"]),
                      _f(z["disc"]), _f(z["settle"]), _f(z["amount"])])
    _sheet(wb, "供应商货物日期", "过磅汇总（供应商 × 货物 × 日期）",
           "最细的一层汇总：同一家、同一种货、同一天过了几车。对账就从这张表往磅单上追。",
           head4, rows4, [20, 12, 12, 7, 11, 11, 11, 13, 14],
           numfmt={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00"},
           total=["合计", "", "", t["settled"], _f(t["gross"]), _f(t["net"]),
                  _f(t["disc"]), _f(t["settle"]), _f(t["amount"])])
    wb.save(str(paths["sum"]))

    # ---------- 结算单 ----------
    wb2 = Workbook()
    head5 = ["序号", "磅单号", "日期", "车牌", "货物", "供应商/客户", "毛重（吨）", "皮重（吨）",
             "净重（吨）", "扣杂率", "扣杂量（吨）", "结算重量（吨）", "单价（元/吨）",
             "结算金额（元）", "司磅员", "备注"]
    rows5, fills5 = [], []
    for i, tk in enumerate(res["tickets"], 1):
        note = tk["note"]
        extra = []
        if tk.get("filled"):
            extra.append("净重按毛重−皮重补")
        if tk.get("note_auto"):
            extra.append(tk["note_auto"])
        if not tk["settled"]:
            extra.append("未结算：" + ("、".join(tk["why"]) or "缺数"))
        if tk["flags"]:
            extra.append("问题：" + "、".join(dict.fromkeys(tk["flags"])))
        if extra:
            note = "；".join(x for x in ([tk["note"]] if tk["note"] else []) + extra)
        rows5.append([i, tk["no"], fmt_d(tk["date"]), tk["plate"], tk["goods"], tk["party"],
                      _f(tk["gross"]), _f(tk["tare"]), _f(tk["net_used"]),
                      _f(tk["rate_used"]), _f(tk["disc_w"]), _f(tk["settle_w"]),
                      _f(tk["price"]), _f(tk["amount"]), tk["who"], note])
        fills5.append("red" if not tk["settled"] else ("yellow" if tk["flags"] else None))
    _sheet(wb2, "结算明细", "结算单（逐单）",
           f"净重和毛重−皮重差不超过 {res['tolerance']} 吨就按填的净重算，超了按毛重−皮重算。"
           "结算重量 = 净重 ×（1 − 扣杂率），金额 = 结算重量 × 单价，四舍五入到分。红行是没结算的。",
           head5, rows5, [5, 15, 12, 13, 12, 20, 11, 11, 11, 9, 11, 13, 12, 14, 10, 34],
           numfmt={7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "0.0%",
                   11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00"},
           fills=fills5, first=True,
           total=["合计", f"{t['settled']} 单", "", "", "", "", _f(t["gross"]), _f(t["tare"]),
                  _f(t["net"]), None, _f(t["disc"]), _f(t["settle"]), None, _f(t["amount"]), "", ""])

    head6 = ["供应商/客户", "车次", "净重（吨）", "扣杂量（吨）", "结算重量（吨）", "结算金额（元）"]
    rows6 = []
    for k, z in sorted(res["by_party"].items(), key=lambda kv: -kv[1]["amount"]):
        rows6.append([k, z["n"], _f(z["net"]), _f(z["disc"]), _f(z["settle"]), _f(z["amount"])])
    _sheet(wb2, "结算合计", "结算合计（按供应商/客户）",
           "拿这一页去对付款：每家应付多少、扣了多少杂，和合同、发票对一遍。",
           head6, rows6, [24, 7, 12, 12, 14, 15],
           numfmt={3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00"},
           total=["合计", t["settled"], _f(t["net"]), _f(t["disc"]), _f(t["settle"]), _f(t["amount"])])
    wb2.save(str(paths["bill"]))

    # ---------- 异常清单 ----------
    wb3 = Workbook()
    head7 = ["序号", "级别", "磅单号", "位置", "问题", "怎么改"]
    rows7, fills7 = [], []
    for i, p in enumerate(res["problems"], 1):
        rows7.append([i, p["lv"], p["pos"].replace("磅单 ", "") if p["pos"].startswith("磅单") else "",
                      p["pos"], p["what"], p["fix"]])
        fills7.append({"✘": "red", "⚠": "yellow"}.get(p["lv"]))
    _sheet(wb3, "问题清单", f"异常清单（共 {len(res['problems'])} 条）",
           "✘ 必须改　⚠ 留意。有 ✘ 的磅单不进结算合计，改完重跑一次金额才对。",
           head7, rows7, [5, 5, 15, 18, 50, 40], fills=fills7, first=True)

    kinds = {}
    for p in res["problems"]:
        z = kinds.setdefault(p["kind"], {"n": 0, "lv": p["lv"]})
        z["n"] += 1
        if p["lv"] == "✘":
            z["lv"] = "✘"
    head8 = ["问题类型", "条数", "级别", "一般怎么处理"]
    tips = {
        "毛重小于皮重": "磅秤读数或单据填反了：核地磅打印单，确认后重开单",
        "净重不符": "净重和毛重−皮重对不上：以毛重−皮重为准，让司磅员确认哪张单填错",
        "重复过磅": "一台车一天只能有一单：多的是作废单或补录，确认后删掉一单",
        "扣杂率超上限": "扣杂率高要化验单支撑：和收料方核对化验结果",
        "单价不符": "单价和价目表不一致：查合同，真调价了先改价目表",
        "单价小于等于 0": "单价必须大于 0：补上正确单价再结算",
        "单价缺失": "补单价，磅单上或合同里都有",
        "重量缺失": "毛重和皮重都要有，净重算不出来就补读数",
        "磅单号重复": "磅单号一单一个：查是不是同一张单录了两遍",
        "日期": "日期写成 2026-11-30 这种格式",
        "车牌": "补车牌，重复过磅和结算单都要用",
        "扣杂率": "扣杂率不能小于 0",
        "价目表": "一个货物 + 供应商组合只留一行单价",
        "其他": "看一眼就行",
    }
    rows8 = []
    for k, z in sorted(kinds.items(), key=lambda kv: (kv[1]["lv"] != "✘", -kv[1]["n"])):
        rows8.append([k, z["n"], z["lv"], tips.get(k, "看一眼就行")])
    _sheet(wb3, "按问题类型", "按问题类型汇总", "哪一类问题最多，先治哪一类；数据源头治好了下次就不用改。",
           head8, rows8, [16, 8, 7, 52])
    wb3.save(str(paths["bad"]))
    return paths


# ---------- 命令 ----------

def load_tables(a):
    f1 = hk.need_file(a.tickets, ".xlsx", ".xlsm", ".csv")
    sheets1 = open_book(f1, a.sheet)

    def pick(pool, aliases, order, scorer, what):
        best = (-1, None, None, None)
        for name, rows in pool:
            hrow, cols, sc = find_header(rows, aliases, order, scorer)
            if sc > best[0]:
                best = (sc, name, rows, (hrow, cols))
        if best[0] < 0:
            raise hk.UserError(f"没找到{what}：检查表头，缺了关键列")
        sc, name, rows, (hrow, cols) = best
        if hrow is None:
            raise hk.UserError(f"「{name}」里找不到{what}表头：表头放在前几行，别合并单元格")
        return name, rows, hrow, cols

    tn, trows, th, tcols = pick(sheets1, TICKET_ALIASES, TICKET_ORDER, score_ticket, "磅单")
    prices, price_name = [], ""
    pf = a.prices
    if not pf and a.price_sheet is None:
        # 磅单和价目表放在同一个文件里：其余工作表里挑最像价目表的那张
        for name, rows in sheets1:
            if name == tn:
                continue
            hrow, cols, sc = find_header(rows, PRICE_ALIASES, PRICE_ORDER, score_price)
            if hrow is not None and sc >= 0:
                price_name = name
                pf = str(f1)
                a.price_sheet = name
                break
    if pf:
        f2 = hk.need_file(pf, ".xlsx", ".xlsm", ".csv")
        pool = open_book(f2, a.price_sheet)
        pn, prows, ph, pcols = pick(pool, PRICE_ALIASES, PRICE_ORDER, score_price, "价目表")
        prices = parse_prices(prows, ph, pcols)
        price_name = f"{f2.name}（表「{pn}」）"
    tickets = parse_tickets(trows, th, tcols)
    if not tickets:
        raise hk.UserError(f"「{tn}」里只有表头，没有磅单；先跑 sample 看看表该怎么填")
    return {"file": f1.name, "sheet": tn, "tickets": tickets, "prices": prices,
            "price_name": price_name, "tcols": tcols}


def _run(a):
    data = load_tables(a)
    res = analyze(data["tickets"], data["prices"],
                  to_dec(a.tolerance) or TOL, (to_dec(a.limit) / 100 if a.limit and to_dec(a.limit) else DISC_LIMIT))
    return data, res


def print_head(data, res):
    print(f"读表：{data['file']}（表「{data['sheet']}」，{len(data['tickets'])} 张磅单）"
          + (f" + 价目表 {data['price_name']}（{len(data['prices'])} 条）" if data["prices"] else "（没给价目表，不核单价）"))
    print("磅单认出 " + str(len(data["tcols"])) + " 列："
          + "、".join(TICKET_NAME[r] for r in TICKET_ORDER if r in data["tcols"]))
    ds = sorted({t["date"] for t in data["tickets"] if t["date"]})
    if ds:
        print(f"过磅日期：{fmt_d(ds[0])} ～ {fmt_d(ds[-1])}")


def _tables(res):
    print(f"\n一、按供应商/客户（{len(res['by_party'])} 家，{res['total']['settled']} 车结算）")
    rows = []
    for k, z in sorted(res["by_party"].items(), key=lambda kv: -kv[1]["amount"]):
        rows.append([k, z["n"], tons(z["gross"]), tons(z["net"]), tons(z["disc"]),
                     tons(z["settle"]), money(z["amount"])])
    print_table(["供应商/客户", "车次", "毛重", "净重", "扣杂量", "结算重量", "金额"], rows)

    print("\n二、按货物")
    rows = []
    for k, z in sorted(res["by_goods"].items(), key=lambda kv: -kv[1]["amount"]):
        rows.append([k, z["n"], tons(z["gross"]), tons(z["net"]), tons(z["disc"]),
                     tons(z["settle"]), money(z["amount"])])
    print_table(["货物", "车次", "毛重", "净重", "扣杂量", "结算重量", "金额"], rows)

    print("\n三、按日期")
    rows = []
    for k in sorted([x for x in res["by_date"] if x is not None]):
        z = res["by_date"][k]
        rows.append([fmt_d(k), z["n"], tons(z["net"]), tons(z["disc"]), tons(z["settle"]),
                     money(z["amount"])])
    print_table(["日期", "车次", "净重", "扣杂量", "结算重量", "金额"], rows)

    t = res["total"]
    print(f"\n四、合计：{t['n']} 张磅单，{t['settled']} 单结算；毛重 {tons(t['gross'])} 吨，"
          f"净重 {tons(t['net'])} 吨，扣杂 {tons(t['disc'])} 吨，"
          f"结算重量 {tons(t['settle'])} 吨，金额 {money(t['amount'])} 元")


def cmd_ledger(a):
    data, res = _run(a)
    print_head(data, res)
    _tables(res)
    n_bad = sum(1 for p in res["problems"] if p["lv"] == "✘")
    n_warn = sum(1 for p in res["problems"] if p["lv"] == "⚠")
    print(f"\n五、问题 {len(res['problems'])} 条（✘ {n_bad}、⚠ {n_warn}）")
    for p in res["problems"][:8]:
        print(f"  {p['lv']} {p['pos']}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见异常清单）")
    if not res["problems"]:
        print("  没发现问题。")

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    paths = {"sum": hk.new_path(out_dir / "过磅汇总.xlsx"),
             "bill": hk.new_path(out_dir / "结算单.xlsx"),
             "bad": hk.new_path(out_dir / "异常清单.xlsx")}
    ds = sorted({t["date"] for t in data["tickets"] if t["date"]})
    meta = {"start": fmt_d(ds[0]) if ds else "—", "end": fmt_d(ds[-1]) if ds else "—"}
    build_xlsx(paths, res, meta)
    print("\n已生成：")
    print(f"  {paths['sum']}　（按供应商、按货物、按日期、供应商货物日期）")
    print(f"  {paths['bill']}　（结算明细、结算合计）")
    print(f"  {paths['bad']}　（问题清单、按问题类型）")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    if not a.tickets:
        if (Path.cwd() / "磅单.xlsx").is_file():
            a.tickets = "磅单.xlsx"
            if not a.prices and (Path.cwd() / "价格表.xlsx").is_file():
                a.prices = "价格表.xlsx"
        else:
            raise hk.UserError("check 要磅单文件：check 磅单.xlsx 价格表.xlsx；没有的话先跑 sample")
    data, res = _run(a)
    print_head(data, res)
    n_bad = sum(1 for p in res["problems"] if p["lv"] == "✘")
    n_warn = sum(1 for p in res["problems"] if p["lv"] == "⚠")
    print(f"\n数据检查：{len(res['problems'])} 条问题（✘ {n_bad}、⚠ {n_warn}）")
    for p in res["problems"]:
        print(f"  {p['lv']} {p['pos']}　{p['what']}")
        print(f"      怎么改：{p['fix']}")
    if not res["problems"]:
        print("  没发现问题：净重、扣杂率、单价、重复过磅都对得上。")
    t = res["total"]
    print(f"\n顺手核一下：{t['n']} 张磅单，{t['settled']} 单结算，净重 {tons(t['net'])} 吨，"
          f"结算重量 {tons(t['settle'])} 吨，金额 {money(t['amount'])} 元。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    end = parse_date(a.end) or date.today()
    start = end - timedelta(days=6)

    def d(k):
        return start + timedelta(days=k)

    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if out_dir.suffix.lower() == ".xlsx":
        out_dir = out_dir.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    ft = hk.new_path(out_dir / "磅单.xlsx")
    fp = hk.new_path(out_dir / "价格表.xlsx")

    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "磅单"
    ws["A1"] = "过磅单（示例，车牌、磅单号、金额都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    hhead = ["磅单号", "车牌", "货物", "毛重", "皮重", "净重", "扣杂率", "单价",
             "日期", "供应商或客户", "司磅员", "备注"]
    for j, h in enumerate(hhead, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = st["head_fill"]
        c.alignment = Alignment(horizontal="center")
    # (磅单号, 车牌, 货物, 毛重, 皮重, 净重, 扣杂率, 单价, 第几天, 供应商, 司磅员, 备注)
    T = [
        ("BD-2026-0001", "冀A·12345", "铁精粉", 32.4, 12.4, 20.0, 3, 420, 0, "源盛矿业", "王磊", ""),
        ("BD-2026-0002", "冀A·22345", "石灰石", 48.6, 16.6, 32.0, 0, 90, 0, "兴隆商贸", "王磊", ""),
        ("BD-2026-0003", "冀B·55667", "煤炭", 45.8, 15.8, 30.0, 2, 650, 0, "兴隆商贸", "李强", ""),
        ("BD-2026-0004", "冀A·12345", "铁精粉", 33.0, 12.4, 20.6, 3, 420, 1, "源盛矿业", "王磊", ""),
        ("BD-2026-0005", "冀B·77889", "石灰石", 50.0, 16.0, 34.0, 0, 88, 1, "恒通建材", "李强", ""),
        ("BD-2026-0006", "冀C·33445", "铁精粉", 31.2, 12.2, 19.0, 2.5, 415, 2, "恒通建材", "赵红", ""),
        ("BD-2026-0007", "冀A·12345", "煤炭", 44.5, 14.5, 30.0, 1, 645, 2, "源盛矿业", "王磊", ""),
        ("BD-2026-0008", "冀C·99001", "铁精粉", 34.0, 12.0, 22.0, 3, 420, 3, "源盛矿业", "赵红", ""),
        ("BD-2026-0009", "冀B·55667", "石灰石", 49.2, 16.2, 33.0, 0, 90, 3, "兴隆商贸", "李强", ""),
        ("BD-2026-0010", "冀D·11002", "煤炭", 46.0, 15.0, 31.0, 2, 650, 3, "兴隆商贸", "王磊", ""),
        ("BD-2026-0011", "冀A·22345", "铁精粉", 32.8, 12.8, 20.0, 4, 420, 4, "源盛矿业", "李强", ""),
        ("BD-2026-0012", "冀B·77889", "石灰石", 47.5, 16.5, 31.0, 0, 88, 4, "恒通建材", "赵红", ""),
        ("BD-2026-0013", "冀C·33445", "煤炭", 43.6, 14.6, 29.0, 1.5, 645, 4, "源盛矿业", "王磊", ""),
        ("BD-2026-0014", "冀A·12345", "石灰石", 45.0, 15.0, 30.0, 0, 90, 5, "兴隆商贸", "王磊", ""),
        ("BD-2026-0015", "冀D·11002", "铁精粉", 32.0, 12.0, 20.0, 3, 420, 5, "源盛矿业", "赵红", ""),
        ("BD-2026-0016", "冀B·55667", "煤炭", 45.0, 15.0, 30.0, 2, 650, 5, "兴隆商贸", "李强", ""),
        ("BD-2026-0017", "冀C·99001", "石灰石", 48.0, 16.0, 32.0, 0, 88, 6, "恒通建材", "王磊", ""),
        ("BD-2026-0018", "冀A·22345", "铁精粉", 33.5, 13.5, 20.0, 3, 415, 6, "恒通建材", "赵红", ""),
        # 下面 6 张是故意埋的问题单
        ("BD-2026-0019", "冀E·55001", "煤炭", 12.0, 14.8, None, 1, 650, 1, "兴隆商贸", "王磊",
         "毛重比皮重还轻，故意留的"),
        ("BD-2026-0020", "冀F·66002", "石灰石", 50.0, 16.0, 35.5, 0, 88, 2, "恒通建材", "李强",
         "净重填 35.5，毛重−皮重只有 34.0"),
        ("BD-2026-0021", "冀D·11002", "铁精粉", 32.2, 12.2, 20.0, 3, 420, 5, "源盛矿业", "李强",
         "和 BD-2026-0015 同日同车，重复过磅"),
        ("BD-2026-0022", "冀G·77003", "煤炭", 46.5, 15.5, 31.0, 25, 650, 3, "兴隆商贸", "赵红",
         "扣杂率 25%，超过 20% 上限"),
        ("BD-2026-0023", "冀H·88004", "铁精粉", 33.0, 13.0, 20.0, 3, 480, 4, "源盛矿业", "王磊",
         "单价 480，价目表是 420"),
        ("BD-2026-0024", "冀J·99005", "石灰石", 47.0, 15.0, 32.0, 0, 0, 6, "恒通建材", "李强",
         "单价写成 0"),
    ]
    for i, r in enumerate(T, 4):
        vals = [r[0], r[1], r[2], r[3], r[4], r[5], f"{r[6]}%", r[7],
                d(r[8]), r[9], r[10], r[11]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 9:
                c.number_format = "yyyy-mm-dd"
            if j in (4, 5, 6):
                c.number_format = "#,##0.00"
            if j == 8:
                c.number_format = "#,##0.00"
    for j, w in enumerate([15, 13, 12, 9, 9, 9, 9, 9, 12, 16, 10, 34], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "价格表"
    ws2["A1"] = "合同价目表（示例，按货物 + 供应商定单价）"
    ws2["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["货物", "供应商或客户", "单价", "备注"], 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = st["head_fill"]
        c.alignment = Alignment(horizontal="center")
    P = [("铁精粉", "源盛矿业", 420, "2026 年框架协议"),
         ("铁精粉", "恒通建材", 415, ""),
         ("石灰石", "恒通建材", 88, ""),
         ("石灰石", "兴隆商贸", 90, ""),
         ("煤炭", "兴隆商贸", 650, "含运费"),
         ("煤炭", "源盛矿业", 645, "")]
    for i, r in enumerate(P, 4):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if j == 3:
                c.number_format = "#,##0.00"
    for j, w in enumerate([14, 18, 10, 20], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(ft))
    wb2.save(str(fp))

    print(f"已存：{ft}（{len(T)} 张磅单）、{fp}（{len(P)} 条价目）")
    print(f"磅单覆盖 {d(0)} ～ {d(6)}，3 家供应商、3 种货物（铁精粉、石灰石、煤炭）。")
    print("埋进去的情况：")
    print("  · BD-2026-0001 毛重 32.4、皮重 12.4、净重 20 吨，扣杂 3% → 结算 19.40 吨 × 420 = 8148.00 元")
    print("  · BD-2026-0019 毛重 12.0 小于皮重 14.8 → 不结算")
    print("  · BD-2026-0020 净重填 35.5，毛重−皮重只有 34.0 → 按 34.0 算，差额标出来")
    print("  · BD-2026-0015 和 BD-2026-0021 同日同车（冀D·11002）→ 重复过磅")
    print("  · BD-2026-0022 扣杂率 25% 超过 20% 上限")
    print("  · BD-2026-0023 单价 480 和价目表的 420 不一致；BD-2026-0024 单价是 0")
    print("\n接着跑：ledger 磅单.xlsx 价格表.xlsx　和　check 磅单.xlsx 价格表.xlsx")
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
        if _D("19.982").quantize(_D("0.01")) != _D("19.98"):
            ok = False
            print("四舍五入算得不对，Python 环境有问题")
    except Exception:  # noqa: BLE001
        ok = False
        print("标准库 decimal 用不了")
    print("只用 openpyxl 和标准库（decimal 算重量和金额），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="weigh_ticket.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    for name, help_txt in (
            ("ledger", "出过磅汇总、结算单、异常清单三个 Excel"),
            ("check", "数据检查：毛重小于皮重、净重不符、重复过磅、扣杂率、单价")):
        c = s.add_parser(name, help=help_txt)
        c.add_argument("tickets", nargs="?" if name == "check" else None,
                       help="磅单文件（xlsx/csv）" if name != "check" else "磅单文件（不给就找当前目录的）")
        c.add_argument("prices", nargs="?", help="价目表（xlsx/csv），不给就不核单价")
        c.add_argument("--prices", dest="prices_opt", help="价目表文件（写 --prices 也行）")
        c.add_argument("--sheet", help="磅单在第几张工作表")
        c.add_argument("--price-sheet", dest="price_sheet", help="价目表在第几张工作表")
        c.add_argument("--tolerance", default=str(TOL), help=f"净重和毛重−皮重允许差多少吨，默认 {TOL}")
        c.add_argument("--limit", default=str(DISC_LIMIT * 100),
                       help=f"扣杂率上限（百分数），默认 {DISC_LIMIT * 100}")
        if name == "ledger":
            c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例：磅单 + 价格表（埋了 6 类问题单）")
    c.add_argument("--out", help="存到哪个文件或哪个目录")
    c.add_argument("--end", help="示例数据最后一天（默认今天）")

    a = p.parse_args(argv)
    if a.cmd in ("ledger", "check") and getattr(a, "prices_opt", None) and not a.prices:
        a.prices = a.prices_opt
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
