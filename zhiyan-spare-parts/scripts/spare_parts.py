"""备件库存台账：读备件台账（备件号、名称、规格、单位、期初数量、本期入库、本期出库、安全库存、
最高库存、单价、库位、最后出库日）和领用记录（日期、备件号、领用人、设备、数量、工单号），
算结存、库存金额、周转天数，判断缺件、超储、呆滞，按设备和库位汇总领用量与金额；
查负库存、备件号重复、领用超过账面可用、领用无工单号、单价为 0。
出库存台账、补货清单、呆滞清单三个 Excel。全部在本机算，不联网、不调模型、不上传数据。"""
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

DISCLAIM = ("备件库存台账只按表里的数量算：结存、库存金额、周转天数都是账面数，和实物盘点还要对一遍；"
            "安全库存、最高库存按单位自己的定额，脚本只做比较和提示。")

DEFAULT_DAYS = 90     # 没有领用记录时，期间天数按 90 天算
STALE_DAYS = 90       # 超过多少天没出库算呆滞
CENT = Decimal("0.01")

# ---------- 表头 ----------

PARTS_ALIASES = {
    "code": ("备件号", "备件编号", "物料号", "物料编号", "料号", "物料编码", "备件编码", "品号", "编号"),
    "name": ("名称", "备件名称", "物料名称", "品名", "货物名称"),
    "spec": ("规格", "规格型号", "型号", "规格及型号", "图号"),
    "unit": ("单位", "计量单位", "基本单位"),
    "open": ("期初数量", "期初", "期初库存", "上期结存", "上期结转", "期初结存"),
    "in": ("本期入库", "入库", "入库数量", "本期入库数量", "收入数量", "购入数量"),
    "out": ("本期出库", "出库", "出库数量", "本期出库数量", "发出数量", "领用数量合计"),
    "safe": ("安全库存", "最低库存", "安全存量", "最低存量", "最低库存量", "安全库存量"),
    "max": ("最高库存", "最高存量", "最大库存", "最高储备", "最大库存量", "库存上限"),
    "price": ("单价", "价格", "单位成本", "计划单价", "成本单价", "单价元"),
    "loc": ("库位", "库位号", "仓位", "货位", "存放位置", "存放地点"),
    "last": ("最后出库日", "最近出库日", "最后领用日", "最后出库日期", "最近领用日", "最后出库"),
    "note": ("备注", "说明"),
}
PARTS_ORDER = ["code", "name", "spec", "unit", "open", "in", "out", "safe", "max",
               "price", "loc", "last", "note"]
PARTS_NAME = {"code": "备件号", "name": "名称", "spec": "规格", "unit": "单位",
              "open": "期初数量", "in": "本期入库", "out": "本期出库", "safe": "安全库存",
              "max": "最高库存", "price": "单价", "loc": "库位", "last": "最后出库日",
              "note": "备注"}

ISSUE_ALIASES = {
    "date": ("日期", "领用日期", "出库日期", "领料日期", "发生日期", "领用时间"),
    "code": ("备件号", "备件编号", "物料号", "物料编码", "料号", "品号"),
    "person": ("领用人", "领料人", "领用者", "使用人", "经办人", "领取人"),
    "device": ("设备", "设备名称", "使用设备", "机台", "所属设备", "设备编号"),
    "qty": ("数量", "领用数量", "出库数量", "领料数量", "本次数量", "领取数量"),
    "wo": ("工单号", "工单", "工单编号", "维修工单", "领料单号", "单据号"),
    "note": ("备注", "说明"),
}
ISSUE_ORDER = ["date", "code", "person", "device", "qty", "wo", "note"]
ISSUE_NAME = {"date": "日期", "code": "备件号", "person": "领用人", "device": "设备",
              "qty": "数量", "wo": "工单号", "note": "备注"}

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


def score_parts(cols):
    if "code" not in cols:
        return -1
    if not any(k in cols for k in ("open", "in", "out")):
        return -1
    return (len(cols) + (3 if "safe" in cols else 0) + (2 if "price" in cols else 0)
            + (2 if "max" in cols else 0))


def score_issues(cols):
    if "code" not in cols or "qty" not in cols:
        return -1
    return len(cols) + (3 if "date" in cols else 0) + (2 if "person" in cols else 0)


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


def load_table(path, aliases, order, scorer, sheet, what):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, None)
    pick = None
    if sheet:
        for name, rows in sheets:
            if name == sheet:
                pick = (name, rows)
                break
        if pick is None:
            raise hk.UserError(f"{f.name} 里没有叫「{sheet}」的表；这个文件里有："
                               f"{'、'.join(n for n, _ in sheets)}")
    else:
        best = (-1, None)
        for name, rows in sheets:
            _, _, sc = find_header(rows, aliases, order, scorer)
            if sc > best[0]:
                best = (sc, (name, rows))
        if best[0] < 0:
            raise hk.UserError(f"{f.name} 里没找到{what}：表头至少要有「备件号」和数量列"
                               "（领用表要有「备件号」和「数量」）")
        pick = best[1]
    name, rows = pick
    hrow, cols, _ = find_header(rows, aliases, order, scorer)
    if hrow is None:
        raise hk.UserError(f"{f.name}「{name}」里没找到表头，表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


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
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip()
    for ch in ("个", "件", "台", "套", "条", "只", "桶", "元", "￥", "¥", "RMB", "rmb",
               ",", "，", " ", " ", "　"):
        s = s.replace(ch, "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    try:
        x = Decimal(s)
    except InvalidOperation:
        return None
    return -x if neg else x


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def dsum(xs):
    return q(sum(xs, Decimal("0")))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def num(x):
    return "—" if x is None else f"{x:,.2f}"


def num0(x):
    return "—" if x is None else f"{x:,.0f}" if x == x.to_integral_value() else f"{x:,.2f}"


def fmt_d(d):
    return "" if d is None else d.isoformat()


# ---------- 解析 ----------

def parse_parts(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(g("code") or g("name") or "").strip()
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        out.append({
            "row": i + 1,
            "code": str(g("code") or "").strip(),
            "name": str(g("name") or "").strip(),
            "spec": str(g("spec") or "").strip(),
            "unit": str(g("unit") or "").strip(),
            "open": to_dec(g("open")),
            "in": to_dec(g("in")),
            "out": to_dec(g("out")),
            "safe": to_dec(g("safe")),
            "max": to_dec(g("max")),
            "price": to_dec(g("price")),
            "loc": str(g("loc") or "").strip(),
            "last": parse_date(g("last")),
            "raw_last": g("last"),
            "note": str(g("note") or "").strip(),
        })
    return out


def parse_issues(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(g("code") or g("person") or "").strip()
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        out.append({
            "row": i + 1,
            "date": parse_date(g("date")),
            "raw_date": g("date"),
            "code": str(g("code") or "").strip(),
            "person": str(g("person") or "").strip(),
            "device": str(g("device") or "").strip(),
            "qty": to_dec(g("qty")),
            "raw_qty": g("qty"),
            "wo": str(g("wo") or "").strip(),
            "note": str(g("note") or "").strip(),
        })
    return out


# ---------- 计算 ----------

def analyze(parts, issues, today, days_default=DEFAULT_DAYS, stale_days=STALE_DAYS):
    rows = [dict(p) for p in parts]
    iss = [dict(x) for x in issues]
    problems = []

    def add(lv, who, row, what, fix, src="备件"):
        problems.append({"lv": lv, "who": who, "row": row, "what": what, "fix": fix, "src": src})

    def add_use(lv, who, row, what, fix):
        add(lv, who, row, what, fix, src="领用")

    # 期间天数：领用记录最早到最晚
    dates = [x["date"] for x in iss if x["date"] is not None]
    if dates:
        d0, d1 = min(dates), max(dates)
        days = (d1 - d0).days
        period = f"{fmt_d(d0)} ~ {fmt_d(d1)}，共 {days} 天"
        if days <= 0:
            days = int(days_default)
            period = f"{fmt_d(d0)} 一天，按缺省 {days} 天算"
    else:
        days, period = int(days_default), f"没有领用记录，按缺省 {days_default} 天算"

    # 1. 台账逐行
    seen = {}
    by_code = {}
    for e in rows:
        e["who"] = e["name"] or e["code"] or "备件"
        e["open"] = q(e["open"] or Decimal("0"))
        e["in"] = q(e["in"] or Decimal("0"))
        e["out"] = q(e["out"] or Decimal("0"))
        e["safe"] = q(e["safe"]) if e["safe"] is not None else None
        e["max"] = q(e["max"]) if e["max"] is not None else None
        e["price"] = q(e["price"]) if e["price"] is not None else None
        e["close"] = q(e["open"] + e["in"] - e["out"])
        e["amount"] = q(e["close"] * (e["price"] or Decimal("0")))
        e["avg"] = q((e["open"] + e["close"]) / Decimal("2"))
        e["daily"] = (e["out"] / Decimal(days)) if days else Decimal("0")  # 不提前四舍五入
        e["turn"] = q(e["avg"] / e["daily"]) if e["daily"] > 0 else None
        e["flags"] = []
        e["issue_qty"] = Decimal("0")
        e["issue_amt"] = Decimal("0")
        e["issue_n"] = 0

        if not e["code"]:
            add("✘", e["who"], e["row"], "备件号是空的",
                "每一行都要有备件号（物料号/料号）：领用记录和库存汇总全靠它对上")
        elif e["code"] in seen:
            add("✘", e["who"], e["row"],
                f"备件号「{e['code']}」和第 {seen[e['code']]} 行重复",
                "一个备件号只能有一行：重了会算两遍库存金额、领用也不知道算哪一行；"
                "合并成一行，或者用不同的备件号区分规格")
        else:
            seen[e["code"]] = e["row"]
            by_code[e["code"]] = e

        if e["close"] < 0:
            add("✘", e["who"], e["row"],
                f"结存是 {num(e['close'])}（期初 {num(e['open'])} + 入库 {num(e['in'])} − 出库 {num(e['out'])}），是负数",
                "先查是出库多记了、入库漏记了，还是期初抄错了；负库存的账不能再下单领用")
        if e["price"] is None or e["price"] <= 0:
            add("✘", e["who"], e["row"],
                f"单价是 {'空的' if e['price'] is None else num(e['price'])}",
                "补上单价（元）：库存金额、领用金额、呆滞损失都靠它算；确实没价的先按最近采购价填")
        if e["safe"] is None:
            add("⚠", e["who"], e["row"], "没填安全库存",
                "安全库存是缺件判断的基准，空着就永远不报缺件；按用量和采购周期填一个")
        if e["max"] is None:
            add("⚠", e["who"], e["row"], "没填最高库存",
                "最高库存是超储和补货量的基准（建议补货量 = 最高库存 − 结存），空着没法给补货建议")
        if e["safe"] is not None and e["max"] is not None and e["max"] < e["safe"]:
            add("⚠", e["who"], e["row"],
                f"最高库存 {num(e['max'])} 比安全库存 {num(e['safe'])} 还低",
                "定额填反了：最高库存应该大于安全库存，否则一到安全线就同时算缺件和超储")

        # 缺件 / 超储
        if e["safe"] is not None and e["close"] < e["safe"]:
            e["flags"].append("缺件")
            e["restock"] = q((e["max"] if e["max"] is not None else e["safe"]) - e["close"])
        else:
            e["restock"] = None
        if e["max"] is not None and e["close"] > e["max"]:
            e["flags"].append("超储")

        # 呆滞：超过 N 天没出库，或本期无出库（最后出库日能算出天数的先说天数）
        e["stale_days"] = (today - e["last"]).days if e["last"] is not None else None
        e["stale_why"] = ""
        if e["stale_days"] is not None and e["stale_days"] > stale_days:
            e["flags"].append("呆滞")
            e["stale_why"] = f"最后出库距今 {e['stale_days']} 天"
        elif e["out"] <= 0:
            e["flags"].append("呆滞")
            e["stale_why"] = "本期无出库"
        elif e["last"] is None:
            e["flags"].append("呆滞")
            e["stale_why"] = "没填最后出库日"
        if e["close"] < 0:
            e["flags"].insert(0, "负库存")

    # 2. 领用记录
    for u in iss:
        u["who"] = u["person"] or u["code"] or "领用"
        if u["date"] is None:
            add_use("✘", u["who"], u["row"],
                    f"日期认不出：{u['raw_date'] if u['raw_date'] is not None else '（空）'}",
                    "改成 2026-12-05、2026/12/5 这种写法；日期用来算周转天数和呆滞天数")
        if u["qty"] is None:
            add_use("✘", u["who"], u["row"],
                    f"数量认不出：{u['raw_qty'] if u['raw_qty'] is not None else '（空）'}",
                    "只写数字（5、2.5）；领料单上的「若干」「一批」要先折成数量")
        elif u["qty"] <= 0:
            add_use("✘", u["who"], u["row"], f"数量是 {num(u['qty'])}，不是正数",
                    "领用数量一律写正数；退货、冲销的领用要单独记并说明")
        if not u["wo"]:
            add_use("⚠", u["who"], u["row"], "领用没写工单号",
                    "补上工单号（维修工单/领料单号）：按设备核成本、查重复领用都靠它")
        if u["code"] and u["code"] not in by_code:
            add_use("✘", u["who"], u["row"],
                    f"备件号「{u['code']}」在备件台账里找不到",
                    "核对备件号是不是抄错了；台账里没有的备件，领用和库存都对不上")

    # 每个备件号的领用合计、累计超账面可用
    bycode_issues = {}
    for u in iss:
        if u["code"]:
            bycode_issues.setdefault(u["code"], []).append(u)
    for code, us in bycode_issues.items():
        p = by_code.get(code)
        if p is None:
            continue
        us.sort(key=lambda x: (x["date"] or date(1900, 1, 1), x["row"]))
        cum = Decimal("0")
        avail = q(p["open"] + p["in"])
        for u in us:
            if u["qty"] is None or u["qty"] <= 0:
                continue
            cum = q(cum + u["qty"])
            if cum > avail:
                add_use("✘", u["who"], u["row"],
                        f"领用后这个备件累计领用 {num(cum)}，超过账面可用 {num(avail)}"
                        f"（期初 {num(p['open'])} + 入库 {num(p['in'])}）",
                        "要么入库漏记了、要么领用多记了：先查入库单和领料单；"
                        "账面对不上的领用不能算进结存")
        total = dsum(u["qty"] for u in us if u["qty"] is not None and u["qty"] > 0)
        if abs(total - p["out"]) > Decimal("0.001"):
            add("⚠", p["who"], p["row"],
                f"台账本期出库 {num(p['out'])}，领用记录合计 {num(total)}，差 {num(total - p['out'])}",
                "两边必须一致：台账的「本期出库」要么按领用记录合计填，要么在备注里说明差额（报废、调拨）",
                src="备件")

    # 领用汇总（只算台账里第一行那个备件号）
    for u in iss:
        p = by_code.get(u["code"])
        if p is None or u["qty"] is None or u["qty"] <= 0:
            continue
        p["issue_n"] += 1
        p["issue_qty"] = q(p["issue_qty"] + u["qty"])
        p["issue_amt"] = q(p["issue_amt"] + u["qty"] * (p["price"] or Decimal("0")))

    # 3. 按设备、按库位汇总
    by_dev, by_loc = {}, {}
    for u in iss:
        p = by_code.get(u["code"])
        if p is None or u["qty"] is None or u["qty"] <= 0:
            continue
        amt = q(u["qty"] * (p["price"] or Decimal("0")))
        dev = u["device"] or "未填设备"
        d = by_dev.setdefault(dev, {"qty": Decimal("0"), "amt": Decimal("0"), "n": 0, "codes": set()})
        d["qty"] = q(d["qty"] + u["qty"])
        d["amt"] = q(d["amt"] + amt)
        d["n"] += 1
        d["codes"].add(u["code"])
        loc = p["loc"] or "未填库位"
        lo = by_loc.setdefault(loc, {"qty": Decimal("0"), "amt": Decimal("0"), "n": 0,
                                     "codes": set(), "stock": Decimal("0"), "value": Decimal("0")})
        lo["qty"] = q(lo["qty"] + u["qty"])
        lo["amt"] = q(lo["amt"] + amt)
        lo["n"] += 1
        lo["codes"].add(u["code"])

    for e in rows:
        loc = e["loc"] or "未填库位"
        lo = by_loc.setdefault(loc, {"qty": Decimal("0"), "amt": Decimal("0"), "n": 0,
                                     "codes": set(), "stock": Decimal("0"), "value": Decimal("0")})
        lo["stock"] = q(lo["stock"] + e["close"])
        lo["value"] = q(lo["value"] + e["amount"])
        if e["code"]:
            lo["codes"].add(e["code"])

    for e in rows:
        if e["safe"] is not None and e["close"] < e["safe"]:
            if e["close"] < 0:
                add("·", e["who"], e["row"],
                    f"缺件（结存是负数 {num(e['close'])}，安全库存 {num(e['safe'])}）",
                    "结存为负说明账实不符：先查负库存，补货量等账对上了再定", src="备件")
            else:
                add("·", e["who"], e["row"],
                    f"缺件：结存 {num(e['close'])}，安全库存 {num(e['safe'])}，"
                    f"建议补货 {num(e['restock'])}",
                    "见「补货清单」；按采购周期提前下单，别等停机了再买", src="备件")
        if "超储" in e["flags"]:
            add("·", e["who"], e["row"],
                f"超储：结存 {num(e['close'])}，最高库存 {num(e['max'])}，"
                f"多出 {num(e['close'] - e['max'])}",
                "暂停采购，先消化库存；金额压在库存里也是成本", src="备件")
        if "呆滞" in e["flags"]:
            add("·", e["who"], e["row"],
                f"呆滞：{e['stale_why']}，结存 {num(e['close'])}、金额 {money(e['amount'])}",
                "见「呆滞清单」；超过 90 天没动过的，考虑调拨、退库或处置", src="备件")

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    total = {
        "n": len(rows),
        "close": dsum(e["close"] for e in rows),
        "amount": dsum(e["amount"] for e in rows),
        "issue_qty": dsum(e["issue_qty"] for e in rows),
        "issue_amt": dsum(e["issue_amt"] for e in rows),
        "lack": len([e for e in rows if "缺件" in e["flags"]]),
        "over": len([e for e in rows if "超储" in e["flags"]]),
        "stale": len([e for e in rows if "呆滞" in e["flags"]]),
    }
    restock = [e for e in rows if "缺件" in e["flags"] and e["close"] >= 0]
    restock.sort(key=lambda e: (e["restock"] or 0) * -1)
    over = [e for e in rows if "超储" in e["flags"]]
    over.sort(key=lambda e: (e["close"] - (e["max"] or 0)) * -1)
    stale = [e for e in rows if "呆滞" in e["flags"]]
    stale.sort(key=lambda e: ((0, -(e["stale_days"] or 0)) if e["stale_days"] is not None
                              else (1, 0), e["code"]))

    return {
        "rows": rows, "issues": iss, "problems": problems, "by_code": by_code,
        "by_dev": by_dev, "by_loc": by_loc, "total": total, "today": today,
        "days": days, "period": period, "days_default": days_default,
        "stale_days": stale_days, "restock": restock, "over": over, "stale": stale,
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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def build_stock(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    grey = PatternFill("solid", fgColor="EDEDED")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "库存台账"
    head = ["序号", "备件号", "名称", "规格", "单位", "期初", "入库", "出库", "结存",
            "安全库存", "最高库存", "单价", "库存金额", "周转天数",
            "状态", "库位", "最后出库日", "本期领用", "备注"]
    ws.append([f"备件库存台账（基准日 {meta['today']}，期间 {meta['period']}）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    for j, _ in enumerate(head, 1):
        c = ws.cell(3, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    r0 = 4
    for i, e in enumerate(res["rows"], 1):
        state = "、".join(e["flags"]) if e["flags"] else "正常"
        ws.append([i, e["code"], e["name"], e["spec"], e["unit"],
                   float(e["open"]), float(e["in"]), float(e["out"]), float(e["close"]),
                   float(e["safe"]) if e["safe"] is not None else None,
                   float(e["max"]) if e["max"] is not None else None,
                   float(e["price"]) if e["price"] is not None else None,
                   float(e["amount"]), float(e["turn"]) if e["turn"] is not None else "无出库",
                   state, e["loc"], fmt_d(e["last"]), float(e["issue_qty"]) if e["issue_qty"] else None,
                   e["note"]])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
        for j in range(6, 14):
            ws.cell(r, j).number_format = "#,##0.00"
        if "负库存" in e["flags"]:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = red
        elif e["flags"]:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = yellow
    t = res["total"]
    tot = r0 + len(res["rows"])
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 2, f"{t['n']} 种").font = Font(bold=True)
    ws.cell(tot, 9, float(t["close"])).number_format = "#,##0.00"
    ws.cell(tot, 13, float(t["amount"])).number_format = "#,##0.00"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = Font(bold=True)
        ws.cell(tot, j).fill = green
        ws.cell(tot, j).border = box
    for j, w in enumerate([6, 12, 18, 16, 7, 9, 9, 9, 9, 10, 10, 10, 13, 11, 16, 9, 12, 10, 18], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    # 领用汇总
    ws2 = wb.create_sheet("领用汇总")
    head2 = ["备件号", "名称", "规格", "单位", "领用笔数", "领用数量", "领用金额", "单价", "结存"]
    ws2.append(["按备件号汇总本期领用（只算台账里登记过的备件号）"])
    ws2["A1"].font = Font(bold=True, size=12)
    ws2.append(head2)
    for j in range(1, len(head2) + 1):
        c = ws2.cell(2, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    used = [e for e in res["rows"] if e["issue_n"] > 0]
    used.sort(key=lambda e: (-e["issue_amt"], e["code"]))
    for i, e in enumerate(used, 3):
        ws2.append([e["code"], e["name"], e["spec"], e["unit"], e["issue_n"],
                    float(e["issue_qty"]), float(e["issue_amt"]),
                    float(e["price"]) if e["price"] is not None else None, float(e["close"])])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
        for j in (6, 7, 8, 9):
            ws2.cell(i, j).number_format = "#,##0.00"
    r = 3 + len(used)
    ws2.cell(r, 1, "合计").font = Font(bold=True)
    ws2.cell(r, 5, sum(e["issue_n"] for e in used)).font = Font(bold=True)
    for col, val in ((6, res["total"]["issue_qty"]), (7, res["total"]["issue_amt"])):
        c = ws2.cell(r, col, float(val))
        c.number_format = "#,##0.00"
        c.font = Font(bold=True)
        c.fill = green
    for j in range(1, len(head2) + 1):
        ws2.cell(r, j).border = box
        ws2.cell(r, j).fill = green
        ws2.cell(r, j).font = Font(bold=True)
    for j, w in enumerate([12, 18, 16, 7, 10, 11, 13, 10, 9], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    # 按设备
    ws3 = wb.create_sheet("按设备")
    head3 = ["设备", "领用笔数", "涉及备件数", "领用数量", "领用金额"]
    ws3.append(["按设备汇总本期领用（金额 = 领用数量 × 单价）"])
    ws3["A1"].font = Font(bold=True, size=12)
    ws3.append(head3)
    for j in range(1, len(head3) + 1):
        c = ws3.cell(2, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    devs = sorted(res["by_dev"].items(), key=lambda kv: (-kv[1]["amt"], kv[0]))
    for i, (name, v) in enumerate(devs, 3):
        ws3.append([name, v["n"], len(v["codes"]), float(v["qty"]), float(v["amt"])])
        for j in range(1, len(head3) + 1):
            ws3.cell(i, j).border = box
        ws3.cell(i, 4).number_format = "#,##0.00"
        ws3.cell(i, 5).number_format = "#,##0.00"
    r = 3 + len(devs)
    ws3.cell(r, 1, "合计").font = Font(bold=True)
    ws3.cell(r, 2, sum(v["n"] for _, v in devs)).font = Font(bold=True)
    for col, val in ((4, res["total"]["issue_qty"]), (5, res["total"]["issue_amt"])):
        c = ws3.cell(r, col, float(val))
        c.number_format = "#,##0.00"
    for j in range(1, len(head3) + 1):
        ws3.cell(r, j).border = box
        ws3.cell(r, j).fill = green
        ws3.cell(r, j).font = Font(bold=True)
    for j, w in enumerate([20, 10, 12, 12, 14], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    # 按库位
    ws4 = wb.create_sheet("按库位")
    head4 = ["库位", "备件数", "结存数量", "库存金额", "领用笔数", "领用数量", "领用金额"]
    ws4.append(["按库位汇总库存与领用"])
    ws4["A1"].font = Font(bold=True, size=12)
    ws4.append(head4)
    for j in range(1, len(head4) + 1):
        c = ws4.cell(2, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    locs = sorted(res["by_loc"].items(), key=lambda kv: (-kv[1]["value"], kv[0]))
    for i, (name, v) in enumerate(locs, 3):
        ws4.append([name, len(v["codes"]), float(v["stock"]), float(v["value"]),
                    v["n"], float(v["qty"]), float(v["amt"])])
        for j in range(1, len(head4) + 1):
            ws4.cell(i, j).border = box
        for j in (3, 4, 6, 7):
            ws4.cell(i, j).number_format = "#,##0.00"
    r = 3 + len(locs)
    ws4.cell(r, 1, "合计").font = Font(bold=True)
    for col, val in ((3, res["total"]["close"]), (4, res["total"]["amount"]),
                     (6, res["total"]["issue_qty"]), (7, res["total"]["issue_amt"])):
        c = ws4.cell(r, col, float(val))
        c.number_format = "#,##0.00"
    for j in range(1, len(head4) + 1):
        ws4.cell(r, j).border = box
        ws4.cell(r, j).fill = green
        ws4.cell(r, j).font = Font(bold=True)
    for j, w in enumerate([14, 9, 12, 14, 10, 12, 14], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w

    # 异常清单
    ws5 = wb.create_sheet("异常清单")
    head5 = ["级别", "位置", "对象", "问题", "怎么改"]
    ws5.append(head5)
    for j, _ in enumerate(head5, 1):
        c = ws5.cell(1, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for i, p in enumerate(res["problems"], 2):
        pos = f"{p['src']}表第 {p['row']} 行" if p["row"] else "汇总"
        ws5.append([p["lv"], pos, p["who"], p["what"], p["fix"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, len(head5) + 1):
            ws5.cell(i, j).border = box
            ws5.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                ws5.cell(i, j).fill = fill
    for j, w in enumerate([6, 16, 16, 46, 52], 1):
        ws5.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return len(res["rows"])


def build_restock(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    green = PatternFill("solid", fgColor="E2EFDA")
    red = PatternFill("solid", fgColor="FFC7CE")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "补货清单"
    head = ["序号", "备件号", "名称", "规格", "单位", "结存", "安全库存", "最高库存",
            "建议补货量", "单价", "预计金额", "库位", "备注"]
    ws.append([f"补货清单（基准日 {meta['today']}，结存低于安全库存的备件）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    for j, _ in enumerate(head, 1):
        c = ws.cell(3, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    total = Decimal("0")
    for i, e in enumerate(res["restock"], 4):
        amt = q(e["restock"] * (e["price"] or Decimal("0")))
        total = q(total + amt)
        ws.append([i - 3, e["code"], e["name"], e["spec"], e["unit"], float(e["close"]),
                   float(e["safe"]) if e["safe"] is not None else None,
                   float(e["max"]) if e["max"] is not None else None,
                   float(e["restock"]),
                   float(e["price"]) if e["price"] is not None else None,
                   float(amt), e["loc"], "结存低于安全库存"])
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
        for j in (6, 7, 8, 9, 10, 11):
            ws.cell(i, j).number_format = "#,##0.00"
    r = 4 + len(res["restock"])
    if res["restock"]:
        ws.cell(r, 1, "合计").font = Font(bold=True)
        ws.cell(r, 9, float(dsum(e["restock"] for e in res["restock"]))).number_format = "#,##0.00"
        ws.cell(r, 11, float(total)).number_format = "#,##0.00"
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
            ws.cell(r, j).fill = green
            ws.cell(r, j).font = Font(bold=True)
    else:
        ws.cell(4, 1, "没有结存低于安全库存的备件。")
        ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=13)
    for j, w in enumerate([6, 12, 18, 16, 7, 9, 10, 10, 12, 10, 12, 9, 22], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    # 超储
    ws2 = wb.create_sheet("超储")
    head2 = ["序号", "备件号", "名称", "规格", "单位", "结存", "最高库存", "超出数量",
             "单价", "占压金额", "库位", "备注"]
    ws2.append(["超储清单（结存高于最高库存的备件，暂停采购、先消化库存）"])
    ws2["A1"].font = Font(bold=True, size=12)
    ws2.append(head2)
    for j in range(1, len(head2) + 1):
        c = ws2.cell(2, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for i, e in enumerate(res["over"], 3):
        extra = q(e["close"] - (e["max"] or Decimal("0")))
        ws2.append([i - 2, e["code"], e["name"], e["spec"], e["unit"], float(e["close"]),
                    float(e["max"]) if e["max"] is not None else None, float(extra),
                    float(e["price"]) if e["price"] is not None else None,
                    float(q(extra * (e["price"] or Decimal("0")))), e["loc"],
                    "超过最高库存"])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
        for j in (6, 7, 8, 9, 10):
            ws2.cell(i, j).number_format = "#,##0.00"
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).fill = red
    if not res["over"]:
        ws2.cell(3, 1, "没有结存超过最高库存的备件。")
        ws2.merge_cells(start_row=3, start_column=1, end_row=3, end_column=12)
    for j, w in enumerate([6, 12, 18, 16, 7, 9, 10, 10, 10, 13, 9, 18], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))
    return len(res["restock"])


def build_stale(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "呆滞清单"
    head = ["序号", "备件号", "名称", "规格", "单位", "结存", "库存金额", "最后出库日",
            "呆滞天数", "呆滞原因", "库位", "处理建议"]
    ws.append([f"呆滞清单（基准日 {meta['today']}，超过 {meta['stale_days']} 天没出库或本期无出库）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    for j, _ in enumerate(head, 1):
        c = ws.cell(3, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for i, e in enumerate(res["stale"], 4):
        advice = ("先盘点实物，确认账实一致后清理" if e["close"] <= 0 else
                  "金额小、通用性强的设最低库存继续留用；专用备件联系设备厂家退换或调拨")
        if e["close"] > 0 and e["amount"] >= Decimal("2000"):
            advice = "占压金额大：优先调拨给在用设备，或和使用部门确认后降级/处置"
        ws.append([i - 3, e["code"], e["name"], e["spec"], e["unit"], float(e["close"]),
                   float(e["amount"]), fmt_d(e["last"]),
                   e["stale_days"] if e["stale_days"] is not None else "—",
                   e["stale_why"], e["loc"], advice])
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
            ws.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
        ws.cell(i, 6).number_format = "#,##0.00"
        ws.cell(i, 7).number_format = "#,##0.00"
    r = 4 + len(res["stale"])
    if res["stale"]:
        ws.cell(r, 1, "合计").font = Font(bold=True)
        ws.cell(r, 6, float(dsum(e["close"] for e in res["stale"]))).number_format = "#,##0.00"
        ws.cell(r, 7, float(dsum(e["amount"] for e in res["stale"]))).number_format = "#,##0.00"
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
            ws.cell(r, j).fill = green
            ws.cell(r, j).font = Font(bold=True)
    else:
        ws.cell(4, 1, "没有呆滞备件。")
        ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=12)
    for j, w in enumerate([6, 12, 18, 16, 7, 9, 12, 12, 10, 20, 9, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))
    return len(res["stale"])


# ---------- 命令 ----------

def looks_parts(cols):
    """备件台账一定有期初/入库/出库、安全库存、单价、库位这类列；只有数量的是领用表"""
    return any(k in cols for k in ("open", "in", "out", "safe", "max", "price", "loc", "last"))


def load_all(a):
    def as_parts(path, sheet):
        return load_table(path, PARTS_ALIASES, PARTS_ORDER, score_parts, sheet, "备件台账")

    def as_issue(path, sheet):
        return load_table(path, ISSUE_ALIASES, ISSUE_ORDER, score_issues, sheet, "领用记录")

    if Path(a.parts).expanduser().resolve() == Path(a.issues).expanduser().resolve():
        raise hk.UserError("备件台账和领用记录给成了同一个文件：这是两张表，要分开")
    try:
        pp = as_parts(a.parts, a.parts_sheet)
        iu = as_issue(a.issues, a.issues_sheet)
        swap = (not looks_parts(pp[4])) and looks_parts(as_parts(a.issues, a.issues_sheet)[4])
    except hk.UserError:
        swap = True
    if swap:
        pp = as_parts(a.issues, a.issues_sheet)
        iu = as_issue(a.parts, a.parts_sheet)
        print("两个文件像是给反了：前面那个更像领用记录、后面那个更像备件台账，已自动对调。")
    pf, pname, prows, phrow, pcols = pp
    uf, uname, urows, uhrow, ucols = iu
    parts = parse_parts(prows, phrow, pcols)
    if not parts:
        raise hk.UserError(f"「{pname}」里只有表头，没有备件")
    iss = parse_issues(urows, uhrow, ucols)
    return (pf, pname, pcols, parts), (uf, uname, ucols, iss)


def run_ledger(a):
    today = parse_date(a.today) or date.today()
    (pf, pname, pcols, parts), (uf, uname, ucols, iss) = load_all(a)
    res = analyze(parts, iss, today, int(a.days), int(a.stale_days))

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    meta = {
        "today": today.isoformat(),
        "period": res["period"],
        "stale_days": int(a.stale_days),
        "note": f"数据来源：{pf.name}（工作表「{pname}」）{len(parts)} 种备件；"
                f"{uf.name}（工作表「{uname}」）{len(iss)} 笔领用。"
                f"结存 = 期初 + 入库 − 出库；周转天数 = 期间平均库存 ÷ 日均出库"
                f"（期间 {res['days']} 天）；超过 {int(a.stale_days)} 天没出库或本期无出库算呆滞。",
    }
    x1 = hk.new_path(out_dir / "库存台账.xlsx")
    x2 = hk.new_path(out_dir / "补货清单.xlsx")
    x3 = hk.new_path(out_dir / "呆滞清单.xlsx")
    build_stock(x1, res, meta)
    build_restock(x2, res, meta)
    build_stale(x3, res, meta)

    print(f"读表：{pf.name}（工作表「{pname}」）{len(parts)} 种备件；"
          f"{uf.name}（工作表「{uname}」）{len(iss)} 笔领用")
    print("备件认出 " + str(len(pcols)) + " 列：" + "、".join(PARTS_NAME[r] for r in PARTS_ORDER if r in pcols))
    print("领用认出 " + str(len(ucols)) + " 列：" + "、".join(ISSUE_NAME[r] for r in ISSUE_ORDER if r in ucols))
    print_summary(res)
    print("\n已生成：")
    print(f"  {x1}")
    print("    5 张表：库存台账（结存、金额、周转天数、缺件/超储/呆滞）、领用汇总、按设备、按库位、异常清单")
    print(f"  {x2}")
    print("    2 张表：补货清单（结存低于安全库存，含建议补货量和预计金额）、超储（结存高于最高库存）")
    print(f"  {x3}")
    print("    呆滞清单（超过 90 天没出库或本期无出库，含处理建议）")
    print("\n改过数据重新跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def print_summary(res):
    t = res["total"]
    print(f"\n一、库存（期间 {res['period']}）")
    print(f"  {t['n']} 种备件　结存合计 {num(t['close'])}　库存金额 {money(t['amount'])}")
    lack_note = (f"（{len(res['restock'])} 种进了补货清单，另 {t['lack'] - len(res['restock'])} 种"
                 f"结存为负，先查账）" if len(res["restock"]) < t["lack"] else "")
    print(f"  缺件 {t['lack']} 种{lack_note}　超储 {t['over']} 种　呆滞 {t['stale']} 种　"
          f"本期领用 {num(t['issue_qty'])}、金额 {money(t['issue_amt'])}")

    print("\n二、缺件（结存 < 安全库存）")
    if res["restock"]:
        rows = [[e["code"], e["name"], num0(e["close"]), num0(e["safe"]), num0(e["max"]),
                 num0(e["restock"]), money(q(e["restock"] * (e["price"] or Decimal("0"))))]
                for e in res["restock"][:10]]
        rows.append(["合计", "", "", "", "", num0(dsum(e["restock"] for e in res["restock"])),
                     money(dsum(q(e["restock"] * (e["price"] or Decimal("0"))) for e in res["restock"]))])
        print_table(["备件号", "名称", "结存", "安全库存", "最高库存", "建议补货", "预计金额"], rows)
        if len(res["restock"]) > 10:
            print(f"  （还有 {len(res['restock']) - 10} 种，见「补货清单」）")
    else:
        print("  没有缺件。")

    print("\n三、按设备领用")
    devs = sorted(res["by_dev"].items(), key=lambda kv: (-kv[1]["amt"], kv[0]))
    if devs:
        rows = [[k, v["n"], num0(v["qty"]), money(v["amt"])] for k, v in devs[:8]]
        rows.append(["合计", sum(v["n"] for _, v in devs),
                     num0(t["issue_qty"]), money(t["issue_amt"])])
        print_table(["设备", "笔数", "领用数量", "领用金额"], rows)
    else:
        print("  没有领用记录。")

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n四、数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条（共 {len(res['problems'])}）")
    for p in res["problems"][:8]:
        where = f"{p['src']}表第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见「异常清单」）")
    if not res["problems"]:
        print("  没发现问题。")


def cmd_ledger(a):
    return run_ledger(a)


def cmd_check(a):
    files = [f for f in (a.files or []) if f]
    if not files:
        return selftest()
    if len(files) > 2:
        raise hk.UserError("check 最多给两个文件：备件台账 领用记录")
    today = parse_date(a.today) or date.today()
    a.parts = files[0]
    a.issues = files[1] if len(files) > 1 else None
    if a.issues:
        (pf, pname, pcols, parts), (uf, uname, ucols, iss) = load_all(a)
    else:
        pf, pname, prows, phrow, pcols = load_table(
            a.parts, PARTS_ALIASES, PARTS_ORDER, score_parts, a.parts_sheet, "备件台账")
        parts = parse_parts(prows, phrow, pcols)
        iss = []
        print("只给了备件台账，没给领用记录：周转天数、按设备汇总、呆滞都会按「本期无出库」算。")
    res = analyze(parts, iss, today, int(a.days), int(a.stale_days))
    print(f"校验：{pf.name}（工作表「{pname}」）{len(parts)} 种备件"
          + (f"；{uf.name}（工作表「{uname}」）{len(iss)} 笔领用" if iss else ""))
    print_summary(res)
    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    if bad:
        print(f"\n有 {len(bad)} 条 ✘ 必须先改，改完再跑 ledger。")
        return 1
    print("\n没有 ✘ 级问题，可以直接跑 ledger 出台账。")
    return 0


def selftest():
    print("内置例子自检（备件库存台账）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def P(n, code, name="备件", open_=0, in_=0, out=0, safe=0, max_=0, price=10,
          loc="A-01", last=None):
        return {"row": n, "code": code, "name": name, "spec": "S", "unit": "个",
                "open": Decimal(str(open_)), "in": Decimal(str(in_)), "out": Decimal(str(out)),
                "safe": Decimal(str(safe)) if safe is not None else None,
                "max": Decimal(str(max_)) if max_ is not None else None,
                "price": Decimal(str(price)) if price is not None else None,
                "loc": loc, "last": last, "raw_last": last, "note": ""}

    def I(n, d, code, qty, device="冲压机", wo="WO-1"):
        return {"row": n, "date": date.fromisoformat(d) if d else None, "raw_date": d,
                "code": code, "person": "张三", "device": device,
                "qty": Decimal(str(qty)) if qty is not None else None,
                "raw_qty": qty, "wo": wo, "note": ""}

    today = date(2026, 12, 6)

    print("\n例子 1：结存 = 期初 + 入库 − 出库；金额 = 结存 × 单价")
    r = analyze([P(1, "SP-1", open_=100, in_=50, out=30, safe=60, max_=200, price=25)], [], today)
    e = r["rows"][0]
    ok(e["close"] == Decimal("120.00"), f"100 + 50 − 30 = {num0(e['close'])}（应 120）")
    ok(e["amount"] == Decimal("3000.00"), f"120 × 25 = {money(e['amount'])}（应 3,000.00）")

    print("\n例子 2：周转天数 = 期间平均库存 ÷ 日均出库")
    r2 = analyze([P(1, "SP-1", open_=12, in_=0, out=8, safe=5, max_=15, price=350)],
                 [I(1, "2026-09-06", "SP-1", 5), I(2, "2026-12-06", "SP-1", 3)], today)
    e = r2["rows"][0]
    ok(r2["days"] == 91, f"期间按领用记录最早到最晚算 {r2['days']} 天（9-06 到 12-06）")
    ok(abs(e["avg"] - Decimal("8.00")) < Decimal("0.01"), f"平均库存 = (12 + 4) ÷ 2 = {num0(e['avg'])}")
    ok(abs(e["turn"] - Decimal("91.00")) < Decimal("0.01"),
       f"周转天数 = 平均库存 8 ÷ 日均出库 8/91 = {num(e['turn'])} 天（应 91.00）")
    r2b = analyze([P(1, "SP-1", open_=12, in_=0, out=8, safe=5, max_=15, price=350)],
                  [I(1, "2026-09-06", "SP-1", 8)], today)
    ok(r2b["days"] == 90, f"只有一天领用记录时按缺省 {r2b['days']} 天算（--days 可改）")

    print("\n例子 3：没有出库 → 周转天数标「无出库」")
    r3 = analyze([P(1, "SP-2", open_=8, in_=0, out=0, safe=10, max_=20, price=0)], [], today)
    ok(r3["rows"][0]["turn"] is None, "本期出库 0 → 周转天数算不出来，报表里写「无出库」")
    ok(r3["rows"][0]["amount"] == Decimal("0.00"), f"单价 0 → 库存金额 {money(r3['rows'][0]['amount'])}")

    print("\n例子 4：缺件、建议补货量、超储")
    r4 = analyze([P(1, "SP-1", open_=8, in_=0, out=0, safe=10, max_=20, price=5),
                  P(2, "SP-2", open_=4, in_=0, out=0, safe=2, max_=3, price=5)], [], today)
    ok(r4["rows"][0]["restock"] == Decimal("12.00"),
       f"SP-1 结存 8 < 安全 10，补货 = 最高 20 − 结存 8 = {num0(r4['rows'][0]['restock'])}")
    ok("超储" in r4["rows"][1]["flags"], "SP-2 结存 4 > 最高 3 → 超储")

    print("\n例子 5：呆滞 = 超过 90 天没出库，或本期无出库")
    r5 = analyze([P(1, "SP-1", out=10, safe=1, max_=100, last=date(2026, 8, 1)),
                  P(2, "SP-2", out=0, safe=1, max_=100, last=date(2026, 12, 1)),
                  P(3, "SP-3", out=5, safe=1, max_=100, last=date(2026, 11, 20))], [], today)
    ok("呆滞" in r5["rows"][0]["flags"] and r5["rows"][0]["stale_days"] == 127,
       f"8-01 最后出库到 12-06 是 {r5['rows'][0]['stale_days']} 天 → 呆滞")
    ok("呆滞" in r5["rows"][1]["flags"] and r5["rows"][1]["stale_why"] == "本期无出库",
       "本期无出库 → 呆滞（即使最后出库日很近）")
    ok("呆滞" not in r5["rows"][2]["flags"], "11-20 出过库、天数没超 → 不算呆滞")

    print("\n例子 6：负库存、备件号重复、单价为 0、无工单")
    r6 = analyze([P(1, "SP-1", open_=40, out=60, safe=20, max_=80, price=8),
                  P(2, "SP-1", open_=0, out=0, safe=0, max_=0, price=8),
                  P(3, "SP-2", open_=1, out=0, safe=1, max_=2, price=0)],
                 [I(1, "2026-11-01", "SP-1", 30, wo=""), I(2, "2026-11-02", "SP-1", 30)], today)
    lv = {(p["lv"], p["what"]) for p in r6["problems"]}
    ok(any(lv_ == "✘" and "是负数" in w for lv_, w in lv), "结存 −20 → 报 ✘ 负库存")
    ok(any(lv_ == "✘" and "重复" in w for lv_, w in lv), "SP-1 两行 → 报 ✘ 备件号重复")
    ok(any(lv_ == "✘" and "单价" in w for lv_, w in lv), "单价 0 → 报 ✘")
    ok(any(lv_ == "⚠" and "工单号" in w for lv_, w in lv), "领用没写工单号 → 报 ⚠")
    ok(any(lv_ == "✘" and "超过账面可用" in w for lv_, w in lv),
       "累计领用 60 > 期初 + 入库 40 → 报 ✘ 领用超过账面可用")

    print("\n例子 7：按设备、按库位汇总")
    r7 = analyze([P(1, "SP-1", open_=100, out=10, safe=1, max_=200, price=25, loc="A-01"),
                  P(2, "SP-2", open_=50, out=5, safe=1, max_=100, price=8, loc="A-01")],
                 [I(1, "2026-11-01", "SP-1", 10, device="冲压机"),
                  I(2, "2026-11-02", "SP-2", 5, device="空压机")], today)
    ok(r7["by_dev"]["冲压机"]["amt"] == Decimal("250.00")
       and r7["by_dev"]["空压机"]["amt"] == Decimal("40.00"),
       f"设备金额：冲压机 10×25 = {money(r7['by_dev']['冲压机']['amt'])}、"
       f"空压机 5×8 = {money(r7['by_dev']['空压机']['amt'])}")
    ok(r7["by_loc"]["A-01"]["amt"] == Decimal("290.00"),
       f"库位 A-01 领用金额 = 250 + 40 = {money(r7['by_loc']['A-01']['amt'])}")
    ok(r7["by_loc"]["A-01"]["stock"] == Decimal("135.00"),
       f"库位 A-01 结存 = 90 + 45 = {num0(r7['by_loc']['A-01']['stock'])}")
    ok(r7["total"]["issue_amt"] == dsum(v["amt"] for v in r7["by_dev"].values()),
       "按设备合计 = 按库位合计 = 领用金额合计")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：结存、库存金额、周转天数、无出库、缺件补货、超储、呆滞、负库存、"
          "重复备件号、单价为 0、无工单、超过账面可用、按设备和库位汇总都对。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(a.today) or date.today()

    def d(n):
        return today + timedelta(days=int(n))

    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if out_dir.suffix.lower() == ".xlsx":
        out_dir = out_dir.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    f1 = hk.new_path(out_dir / "parts.xlsx")
    f2 = hk.new_path(out_dir / "issues.xlsx")

    head_fill = PatternFill("solid", fgColor="DCE6F1")

    wb = Workbook()
    ws = wb.active
    ws.title = "备件台账"
    ws["A1"] = "备件台账（示例数据，数字是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = ("结存 = 期初数量 + 本期入库 − 本期出库；缺件看安全库存，超储看最高库存；"
                "最后出库日空着或超过 90 天算呆滞。")
    head = ["备件号", "名称", "规格", "单位", "期初数量", "本期入库", "本期出库",
            "安全库存", "最高库存", "单价", "库位", "最后出库日", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    prows = [
        ("SP-1001", "深沟球轴承", "6205", "个", 100, 50, 30, 60, 200, 25, "A-01", d(-1), "正常"),
        ("SP-1002", "骨架油封", "40×62×8", "个", 40, 0, 60, 20, 80, 8, "A-01", d(-10), "出库比期初多，结存是负的"),
        ("SP-1003", "三相异步电机", "Y100L-4 3kW", "台", 5, 0, 1, 2, 3, 1800, "B-02", d(-70), "结存超过最高库存"),
        ("SP-1004", "O 型圈", "30×3.1", "个", 8, 0, 0, 10, 20, 0, "C-03", None, "单价没填，本期没出库"),
        ("SP-1005", "交流接触器", "CJX2-2510", "个", 30, 20, 0, 15, 60, 120, "B-02", d(-95), "95 天没出库"),
        ("SP-1006", "光电传感器", "E3Z-D62", "个", 12, 0, 8, 5, 15, 350, "C-03", d(-30), "结存低于安全库存"),
        ("SP-1007", "三角皮带", "B-1800", "条", 20, 30, 5, 10, 40, 45, "A-02", d(-40), "结存超过最高库存"),
        ("SP-1007", "三角皮带", "B-1800", "条", 0, 0, 0, 0, 0, 45, "A-02", None, "和第 7 行备件号重复"),
        ("SP-1008", "空压机滤芯", "030", "个", 60, 0, 25, 30, 100, 60, "D-01", d(-20), ""),
        ("SP-1009", "液压油", "46#", "桶", 15, 10, 12, 20, 30, 420, "D-01", d(-15), "结存低于安全库存"),
        ("SP-1010", "变频器", "VFD-M 2.2kW", "台", 2, 0, 2, 1, 4, 2600, "B-02", d(-5), "结存 0，低于安全库存"),
    ]
    for i, r in enumerate(prows, 5):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 12:
                c.number_format = "yyyy-mm-dd"
            if j in (5, 6, 7, 8, 9, 10):
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 16, 16, 6, 10, 10, 10, 10, 10, 10, 8, 12, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "领用记录"
    ws2["A1"] = "领用记录（示例数据，数字是编的）"
    ws2["A1"].font = Font(bold=True, size=12)
    ws2["A2"] = "一行一笔；工单号尽量填，没填的会在检查里提示。"
    head2 = ["日期", "备件号", "领用人", "设备", "数量", "工单号", "备注"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    irows = [
        (d(-91), "SP-1001", "张三", "冲压机1#", 8, "WO-1001", ""),
        (d(-60), "SP-1001", "李四", "冲压机2#", 10, "WO-1002", ""),
        (d(-1), "SP-1001", "王五", "冲压机1#", 12, "", "没写工单号"),
        (d(-85), "SP-1002", "赵六", "空压机A", 30, "WO-1010", ""),
        (d(-10), "SP-1002", "赵六", "空压机A", 30, "WO-1011", "领用超过账面可用"),
        (d(-70), "SP-1003", "张三", "输送线", 1, "WO-1020", ""),
        (d(-30), "SP-1006", "李四", "包装机", 8, "WO-1030", ""),
        (d(-40), "SP-1007", "王五", "叉车", 5, "WO-1040", ""),
        (d(-50), "SP-1008", "赵六", "包装机", 10, "WO-1050", ""),
        (d(-20), "SP-1008", "张三", "包装机", 15, "WO-1051", ""),
        (d(-45), "SP-1009", "李四", "注塑机", 7, "WO-1060", ""),
        (d(-15), "SP-1009", "王五", "注塑机", 5, "", "没写工单号"),
        (d(-5), "SP-1010", "张三", "输送线", 2, "WO-1070", ""),
    ]
    for i, r in enumerate(irows, 5):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            if j == 5:
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 12, 10, 12, 8, 12, 22], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A5"

    wb.save(str(f1))
    wb2.save(str(f2))
    print(f"已存：{f1}（工作表「备件台账」{len(prows)} 行）")
    print(f"已存：{f2}（工作表「领用记录」{len(irows)} 笔）")
    print("手算口径（结存 = 期初 + 入库 − 出库）：")
    print("  SP-1001 100 + 50 − 30 = 120，120 × 25 = 3,000.00；周转 (100+120)/2 ÷ (30/90) = 330 天")
    print("  SP-1002 40 + 0 − 60 = −20（负库存）；SP-1006 12 − 8 = 4，低于安全库存 5，补货 15 − 4 = 11")
    print("  SP-1007 20 + 30 − 5 = 45 > 最高库存 40（超储）；SP-1005 95 天没出库（呆滞）")
    print("  库存金额合计 27,025.00；缺件 4 种、超储 2 种、呆滞 3 种；本期领用 143 件、金额 17,795.00")
    print("\n接着跑：ledger parts.xlsx issues.xlsx　和　check")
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
    print("只用 openpyxl 和标准库（decimal 算金额），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="spare_parts.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("ledger", help="出库存台账、补货清单、呆滞清单三个 Excel")
    c.add_argument("parts", help="备件台账文件（xlsx/csv）")
    c.add_argument("issues", help="领用记录文件（xlsx/csv）")
    c.add_argument("--parts-sheet", help="备件台账在 Excel 的第几张表")
    c.add_argument("--issues-sheet", help="领用记录在 Excel 的第几张表")
    c.add_argument("--days", type=int, default=DEFAULT_DAYS,
                   help="没有领用记录时期间天数，默认 90")
    c.add_argument("--stale-days", type=int, default=STALE_DAYS,
                   help="超过多少天没出库算呆滞，默认 90")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="基准日（默认今天），算呆滞天数用")

    c = s.add_parser("check", help="校验输入并打印问题清单；不给文件就跑内置自检")
    c.add_argument("files", nargs="*", help="备件台账 [领用记录]，最多两个")
    c.add_argument("--parts-sheet", help="备件台账在 Excel 的第几张表")
    c.add_argument("--issues-sheet", help="领用记录在 Excel 的第几张表")
    c.add_argument("--days", type=int, default=DEFAULT_DAYS, help="没有领用记录时期间天数，默认 90")
    c.add_argument("--stale-days", type=int, default=STALE_DAYS, help="超过多少天没出库算呆滞，默认 90")
    c.add_argument("--today", help="基准日（默认今天）")

    c = s.add_parser("sample", help="造示例：parts.xlsx（备件台账）+ issues.xlsx（领用记录）")
    c.add_argument("--out", help="存到哪个目录")
    c.add_argument("--today", help="示例日期按哪天往前排（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
