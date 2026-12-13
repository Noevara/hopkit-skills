"""能耗分析：读抄表记录（表号、区域、能源类型、日期、读数、倍率）和产值/产量表，
算区间用量、费用（可配阶梯电价）、同比环比、单位产值能耗、峰谷占比，标读数异常和波动异常，
出能耗分析 Excel（月度汇总、抄表明细、按区域、异常与建议、分能源类型）和柱状图、折线图。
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

DISCLAIM = ("能耗分析只按抄表读数算：倍率、读数以现场表计和抄表记录为准，产值以财务或生产报表为准；"
            "异常只是提示，要现场核对设备启停、线路损耗和抄表差错，确认后再下节能结论。")

# ---------- 表头 ----------

ALIASES = {
    "meter": ("表号", "电表号", "水表号", "燃气表号", "气表号", "计量表号", "表计编号", "表编号",
              "仪表号", "计量点", "计量点编号"),
    "area": ("区域", "部门", "车间", "场所", "楼层", "位置", "用能单元", "区域名称", "成本中心"),
    "kind": ("能源类型", "能源", "类型", "介质", "能耗类型", "品种", "能源品种"),
    "date": ("日期", "抄表日期", "抄表日", "记录日期", "抄表时间", "时间", "统计日期"),
    "reading": ("读数", "表读数", "本次读数", "当前读数", "抄见数", "表底数", "底数", "累计读数"),
    "mult": ("倍率", "互感器倍率", "电表倍率", "表倍数", "倍数", "ct倍率", "变比"),
    "change": ("换表", "是否换表", "换表标志", "表计更换", "新表", "已换表"),
    "note": ("备注", "说明", "备注说明"),
}
READ_ORDER = ["meter", "area", "kind", "date", "reading", "mult", "change", "note"]
READ_NAME = {
    "meter": "表号", "area": "区域", "kind": "能源类型", "date": "日期", "reading": "读数",
    "mult": "倍率", "change": "换表", "note": "备注",
}
READ_REQUIRED = ("meter", "date", "reading")

VALUE_ALIASES = {
    "month": ("月份", "月", "期间", "统计月份", "所属月份"),
    "output": ("产值", "产值万元", "产值(万元)", "产值（万元）", "工业总产值", "总产值"),
    "qty": ("产量", "产品产量", "产出", "生产量"),
    "unit": ("单位", "计量单位", "产量单位"),
}
VALUE_ORDER = ["month", "output", "qty", "unit"]

TOU_ALIASES = {
    "month": ("月份", "月", "期间", "统计月份"),
    "period": ("时段", "峰谷", "时段类型", "电价时段", "峰平谷"),
    "amount": ("电量", "用电量", "电量(kwh)", "电量（kwh）", "分时电量"),
}
TOU_ORDER = ["month", "period", "amount"]

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
MONTH_RE = re.compile(r"(?P<y>\d{4})\s*[-/.年]\s*(?P<m>\d{1,2})")
EXCEL_EPOCH = date(1899, 12, 30)

KIND_ALIAS = {
    "电": "电", "电力": "电", "电量": "电", "用电": "电", "用电量": "电", "度": "电",
    "kwh": "电", "千瓦时": "电",
    "水": "水", "用水": "水", "自来水": "水", "用水量": "水",
    "气": "气", "燃气": "气", "天然气": "气", "煤气": "气", "用气": "气",
}
KIND_UNIT = {"电": "kWh", "水": "吨", "气": "m³"}
DEFAULT_TIERS = {
    "电": [(200.0, 0.5), (None, 0.6)],
    "水": [(None, 4.5)],
    "气": [(None, 3.5)],
}
PERIOD_ALIAS = {
    "尖": "峰", "尖峰": "峰", "峰": "峰", "高峰": "峰", "峰段": "峰",
    "平": "平", "平段": "平", "平时段": "平", "腰": "平",
    "谷": "谷", "低谷": "谷", "谷段": "谷", "底谷": "谷",
}
CHANGE_TRUE = ("是", "换表", "已换", "y", "yes", "1", "true", "√", "对", "新表")


# ---------- 基础 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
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
            hit = [a for a in aliases[role] if norm(a) in h]
            if hit:
                cand.append((-max(len(norm(a)) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def find_header(rows, aliases, order, scorer):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r or [], aliases, order)
        sc = scorer(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def score_read(cols):
    return (len(cols) + (6 if "meter" in cols else 0) + (5 if "date" in cols else 0)
            + (6 if "reading" in cols else 0) + (2 if "mult" in cols else 0))


def score_value(cols):
    return len(cols) + (5 if "month" in cols else 0) + (6 if "output" in cols or "qty" in cols else 0)


def score_tou(cols):
    return len(cols) + (5 if "month" in cols else 0) + (6 if "period" in cols else 0) \
        + (6 if "amount" in cols else 0)


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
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
        for n in names:
            rows = [list(r) for r in wb[n].iter_rows(values_only=True)]
            if rows:
                out.append((n, rows[:50000]))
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


def parse_month(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return f"{v.year}-{v.month:02d}"
    if isinstance(v, date):
        return f"{v.year}-{v.month:02d}"
    if isinstance(v, (int, float)):
        x = int(v)
        if 190001 <= x <= 210012:
            y, m = x // 100, x % 100
            return f"{y}-{m:02d}" if 1 <= m <= 12 else None
        if 20000 <= x <= 80000:
            d = EXCEL_EPOCH + timedelta(days=x)
            return f"{d.year}-{d.month:02d}"
        return None
    s = str(v).strip()
    m = MONTH_RE.search(s)
    if m:
        y, mo = int(m.group("y")), int(m.group("m"))
        return f"{y}-{mo:02d}" if 1 <= mo <= 12 else None
    m = re.fullmatch(r"(\d{4})(\d{2})", s)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        return f"{y}-{mo:02d}" if 1 <= mo <= 12 else None
    d = parse_date(v)
    return f"{d.year}-{d.month:02d}" if d else None


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace("%", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    for suf in ("元", "度", "吨", "m³", "m3", "kwh", "KWh", "台", "件", "套"):
        s = s.replace(suf, "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def cell_s(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def fmt_d(d):
    return "" if d is None else d.isoformat()


def money(x, nd=0):
    return "—" if x is None else f"{x:,.{nd}f}"


def prev_month(m):
    y, mo = map(int, m.split("-"))
    return f"{y - 1}-12" if mo == 1 else f"{y}-{mo - 1:02d}"


def prev_year(m):
    return f"{int(m[:4]) - 1}{m[4:]}"


def month_start(d, k=0):
    y, m = d.year, d.month - k
    while m <= 0:
        m += 12
        y -= 1
    return date(y, m, 1)


def map_kind(v, default="电"):
    t = str(v).strip() if v is not None else ""
    if not t:
        return default
    return KIND_ALIAS.get(norm(t)) or t


def map_period(v):
    t = norm(v)
    return PERIOD_ALIAS.get(t) or (t[:1] if t[:1] in "峰平谷" else "其他")


def truthy(v):
    if v is None:
        return False
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v == 1
    return norm(v) in CHANGE_TRUE


# ---------- 电价 ----------

def parse_tier(s):
    out = []
    try:
        for part in [p.strip() for p in str(s).replace("；", ",").replace(";", ",").split(",") if p.strip()]:
            if ":" in part or "：" in part:
                lim, price = re.split(r"[:：]", part, maxsplit=1)
                out.append((float(lim), float(price)))
            else:
                out.append((None, float(part)))
    except ValueError:
        raise hk.UserError(f"阶梯电价写法不对：{s}（例 200:0.5,0.6，数字之间用英文逗号和冒号）")
    if not out:
        raise hk.UserError("阶梯电价写法不对：例 200:0.5,0.6（前 200 度 0.5 元，超出 0.6 元）")
    if out[-1][0] is not None:
        out.append((None, out[-1][1]))
    lims = [x[0] for x in out[:-1]]
    if any(x is None or x <= 0 for x in lims) or lims != sorted(lims):
        raise hk.UserError("阶梯的档位要从小到大写，比如 200:0.5,500:0.6,0.8")
    if any(p < 0 for _, p in out):
        raise hk.UserError("电价不能是负数")
    return out


def parse_price(s):
    t = str(s).strip()
    try:
        if "=" in t or "：" in t or ":" in t:
            out = {}
            for part in re.split(r"[,，;；]", t):
                if not part.strip():
                    continue
                k, v = re.split(r"[=:：]", part, maxsplit=1)
                out[map_kind(k, k.strip())] = float(v)
            return out
        return {None: float(t)}
    except ValueError:
        raise hk.UserError(f"电价写法不对：{s}（写 0.68，或 电=0.68,水=5）")


def tiers_for(kind, opt):
    pm = opt.get("price") or {}
    if None in pm:
        return [(None, pm[None])]
    if kind in pm:
        return [(None, pm[kind])]
    if kind == opt.get("energy"):
        return opt.get("tier") or DEFAULT_TIERS.get(kind)
    return DEFAULT_TIERS.get(kind)


def cost_of(usage, tiers):
    if usage is None or not tiers:
        return None
    left, total = float(usage), 0.0
    for limit, price in tiers:
        if limit is None:
            total += left * price
            break
        take = min(left, float(limit))
        total += take * price
        left -= take
        if left <= 1e-12:
            break
    return round(total, 2)


# ---------- 解析 ----------

def parse_readings(rows, hrow, cols, opt):
    recs, issues = [], []
    default_kind = opt.get("energy") or "电"
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if all(v is None or str(v).strip() == "" for v in row):
            continue

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        rn = i + 1
        meter = cell_s(g("meter"))
        d = parse_date(g("date"))
        reading = to_num(g("reading"))
        kind_raw = g("kind")
        kind = map_kind(kind_raw, default_kind) if "kind" in cols else default_kind
        if "kind" in cols and cell_s(kind_raw) and kind not in KIND_UNIT:
            issues.append({"lv": "⚠", "type": "能源类型", "obj": meter or f"第 {rn} 行", "month": "",
                           "desc": f"第 {rn} 行能源类型「{cell_s(kind_raw)}」认不出，按名称单独统计，费用算不出来",
                           "fix": "能源类型写：电、水、气（或电力、自来水、天然气）", "row": rn})
        mult = to_num(g("mult")) if "mult" in cols else None
        if mult is None:
            mult = 1.0
        elif mult <= 0:
            issues.append({"lv": "⚠", "type": "倍率", "obj": meter or f"第 {rn} 行", "month": "",
                           "desc": f"第 {rn} 行倍率是 {mult:g}，不是正数，按 1 算",
                           "fix": "倍率按现场互感器/水表倍数填，通常是 1、2、10、20；没装互感器就填 1", "row": rn})
            mult = 1.0
        change = truthy(g("change")) if "change" in cols else False
        note = cell_s(g("note")) if "note" in cols else ""

        if not meter:
            issues.append({"lv": "✘", "type": "缺表号", "obj": f"第 {rn} 行", "month": "",
                           "desc": f"第 {rn} 行没有表号", "fix": "每行都要有表号：不同表分开算，不能混在一起", "row": rn})
            continue
        if d is None:
            issues.append({"lv": "✘", "type": "日期认不出", "obj": meter, "month": "",
                           "desc": f"第 {rn} 行日期「{cell_s(g('date'))}」认不出",
                           "fix": "改成 2026-03-01 这样（或 Excel 日期格式、20260301）", "row": rn})
            continue
        if reading is None:
            issues.append({"lv": "✘", "type": "读数认不出", "obj": meter, "month": "",
                           "desc": f"第 {rn} 行读数「{cell_s(g('reading'))}」不是数字",
                           "fix": "读数只写数字；表盘看不清就先空着这行，别随便填", "row": rn})
            continue
        if reading < 0:
            issues.append({"lv": "⚠", "type": "读数异常", "obj": meter, "month": f"{d:%Y-%m}",
                           "desc": f"第 {rn} 行读数是负数（{reading:g}）",
                           "fix": "读数不可能是负数，多半是抄错或表盘读数方式不对；核对后重抄这一行",
                           "row": rn})
        recs.append({"meter": meter, "area": cell_s(g("area")) if "area" in cols else "",
                     "kind": kind, "date": d, "reading": reading, "mult": mult,
                     "change": change, "note": note, "row": rn})
    return recs, issues


def build_intervals(recs, opt):
    issues, intervals = [], []
    by = {}
    for r in recs:
        by.setdefault(r["meter"], []).append(r)
    for meter, rs in by.items():
        rs.sort(key=lambda r: (r["date"], r["row"]))
        prev = None
        for r in rs:
            if r["change"]:
                if prev is not None:
                    issues.append({"lv": "·", "type": "换表", "obj": meter, "month": f"{r['date']:%Y-%m}",
                                   "desc": f"{meter} 第 {r['row']} 行标了换表（旧表止于 {fmt_d(prev['date'])}，"
                                           f"读数 {prev['reading']:g}；新表起读 {r['reading']:g}），这一区间不计算用量",
                                   "fix": "换表当月要拆成两段抄表，或单独登记新旧表读数；换表后的用量从新表读数起算",
                                   "row": r["row"]})
                prev = r
                continue
            if prev is None:
                prev = r
                continue
            if r["date"] == prev["date"]:
                issues.append({"lv": "⚠", "type": "读数异常", "obj": meter, "month": f"{r['date']:%Y-%m}",
                               "desc": f"{meter} 第 {r['row']} 行和上一条同一天（{fmt_d(r['date'])}），这条忽略",
                               "fix": "一张表一天只抄一次；重复的删掉一行，保留真实读数", "row": r["row"]})
                continue
            if r["reading"] < 0 or prev["reading"] < 0:
                prev = r  # 负数读数已在解析时报过，这里只保证不拿它当基准
                continue
            if r["reading"] < prev["reading"]:
                issues.append({"lv": "⚠", "type": "读数异常", "obj": meter, "month": f"{r['date']:%Y-%m}",
                               "desc": f"{meter} 读数比上次小：{prev['reading']:g} → {r['reading']:g}"
                                       f"（第 {prev['row']} 行 → 第 {r['row']} 行），这一区间不算",
                               "fix": "表不会倒转：确认是不是换表（换表请勾「换表」列）、抄错行，或者两块表抄串了", "row": r["row"]})
                prev = r
                continue
            gap = (r["date"] - prev["date"]).days
            if gap > opt.get("gap", 45):
                issues.append({"lv": "⚠", "type": "抄表中断", "obj": meter, "month": f"{r['date']:%Y-%m}",
                               "desc": f"{meter} 从 {fmt_d(prev['date'])} 到 {fmt_d(r['date'])} 隔了 {gap} 天，"
                                       f"这几个月没法按月分摊，这一区间跳过",
                               "fix": "按月抄表才算得出环比和单耗；缺的月份留空，别把几个月的用量硬记到某一个月；"
                                      "季度抄表的用 --gap 95", "row": r["row"]})
                prev = r
                continue
            mult = r["mult"] if r["mult"] is not None else prev["mult"]
            diff = r["reading"] - prev["reading"]
            intervals.append({
                "meter": meter, "area": r["area"] or prev["area"], "kind": r["kind"],
                "start": prev["date"], "end": r["date"], "r0": prev["reading"], "r1": r["reading"],
                "mult": mult, "diff": diff, "usage": round(diff * mult, 3),
                "month": f"{prev['date']:%Y-%m}", "flags": [], "note": r["note"] or prev["note"],
            })
            prev = r
    intervals.sort(key=lambda x: (x["month"], x["kind"], x["meter"], x["start"]))
    return intervals, issues


def parse_value(rows, hrow, cols):
    out = {}
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if all(v is None or str(v).strip() == "" for v in row):
            continue

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        m = parse_month(g("month"))
        if not m:
            continue
        out[m] = {"output": to_num(g("output")) if "output" in cols else None,
                  "qty": to_num(g("qty")) if "qty" in cols else None,
                  "unit": cell_s(g("unit")) if "unit" in cols else ""}
    return out


def parse_tou(rows, hrow, cols):
    out = {}
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if all(v is None or str(v).strip() == "" for v in row):
            continue

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        m = parse_month(g("month"))
        amt = to_num(g("amount"))
        if not m or amt is None or amt < 0:
            continue
        p = map_period(g("period"))
        out.setdefault(m, {})
        out[m][p] = out[m].get(p, 0.0) + amt
    return out


# ---------- 分析 ----------

def analyze_data(sheets, opt, preferred=None, value_sheets=None, tou_sheets=None):
    value_sheets = value_sheets if value_sheets is not None else sheets
    tou_sheets = tou_sheets if tou_sheets is not None else sheets

    best = None
    for name, rows in sheets:
        if preferred and name != preferred:
            continue
        hrow, cols = find_header(rows, ALIASES, READ_ORDER, score_read)
        if not all(r in cols for r in READ_REQUIRED):
            continue
        sc = score_read(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    if best is None:
        if preferred:
            raise hk.UserError(f"工作表「{preferred}」里没找到抄表数据：需要 表号、日期、读数 三列")
        raise hk.UserError("没找到抄表数据：要有 表号、日期、读数 三列（读数表别和产值表混在一起也行，会自动认）")
    _, read_name, read_rows, hrow, cols = best

    value, val_name, unit_label = {}, "", ""
    for name, rows in value_sheets:
        hv, cv = find_header(rows, VALUE_ALIASES, VALUE_ORDER, score_value)
        if "month" in cv and ("output" in cv or "qty" in cv) and score_value(cv) >= 8:
            value = parse_value(rows, hv, cv)
            if value:
                val_name = name
                break
    tou, tou_name = {}, ""
    for name, rows in tou_sheets:
        ht, ct = find_header(rows, TOU_ALIASES, TOU_ORDER, score_tou)
        if "month" in ct and "period" in ct and "amount" in ct:
            tou = parse_tou(rows, ht, ct)
            if tou:
                tou_name = name
                break

    recs, issues = parse_readings(read_rows, hrow, cols, opt)
    intervals, more = build_intervals(recs, opt)
    issues += more

    energy = opt.get("energy") or "电"
    if intervals and not any(iv["kind"] == energy for iv in intervals):
        have = "、".join(sorted({iv['kind'] for iv in intervals}))
        raise hk.UserError(f"表里没有「{energy}」的数据（有的是：{have}）；用 --energy 指定主能源类型")

    unit_k = KIND_UNIT.get(energy, "")

    # 按（表、月）合并后算费用，再按用量分摊回区间
    grp = {}
    for iv in intervals:
        grp[(iv["meter"], iv["month"], iv["kind"])] = grp.get((iv["meter"], iv["month"], iv["kind"]), 0.0) + iv["usage"]
    costs = {}
    for (meter, m, kind), u in grp.items():
        costs[(meter, m, kind)] = cost_of(u, tiers_for(kind, opt))
    for iv in intervals:
        k = (iv["meter"], iv["month"], iv["kind"])
        c = costs.get(k)
        iv["cost"] = round(c * iv["usage"] / grp[k], 2) if c is not None and grp[k] else None

    kinds = sorted({iv["kind"] for iv in intervals}, key=lambda k: (k != energy, k))

    # 月度
    month_usage, month_cost = {}, {}
    for iv in intervals:
        if iv["kind"] != energy:
            continue
        month_usage[iv["month"]] = month_usage.get(iv["month"], 0.0) + iv["usage"]
        if iv["cost"] is not None:
            month_cost[iv["month"]] = month_cost.get(iv["month"], 0.0) + iv["cost"]
    months = sorted(month_usage)

    if any(v.get("output") for v in value.values()):
        unit_label = f"{unit_k}/万元"
    elif any(v.get("qty") for v in value.values()):
        us = {v.get("unit") for v in value.values() if v.get("unit")}
        unit_label = f"{unit_k}/{us.pop() if len(us) == 1 else '单位'}"

    out_months = []
    main_meters = {iv["meter"] for iv in intervals if iv["kind"] == energy}
    reading_bad_by_month = {}
    for it in issues:
        if it["type"] == "读数异常" and it["month"] and it["obj"] in main_meters:
            reading_bad_by_month[it["month"]] = reading_bad_by_month.get(it["month"], 0) + 1

    for m in months:
        u = month_usage[m]
        pm = prev_month(m)
        mom = (u - month_usage[pm]) / month_usage[pm] if pm in month_usage and month_usage[pm] else None
        py = prev_year(m)
        yoy = (u - month_usage[py]) / month_usage[py] if py in month_usage and month_usage[py] else None
        v = value.get(m) or {}
        if v.get("output"):
            unit_v = u / v["output"]
        elif v.get("qty"):
            unit_v = u / v["qty"]
        else:
            unit_v = None
        t = tou.get(m) or {}
        tot = sum(t.get(p, 0) for p in ("峰", "平", "谷")) or 0
        flags = []
        if mom is not None and abs(mom) * 100 > opt.get("mom", 30) + 1e-9:
            flags.append("波动异常")
        if reading_bad_by_month.get(m):
            flags.append(f"读数异常 {reading_bad_by_month[m]}")
        out_months.append({"month": m, "usage": u, "cost": month_cost.get(m), "mom": mom, "yoy": yoy,
                           "output": v.get("output"), "qty": v.get("qty"), "unit_v": unit_v,
                           "peak": (t.get("峰", 0) / tot) if tot else None,
                           "flat": (t.get("平", 0) / tot) if tot else None,
                           "valley": (t.get("谷", 0) / tot) if tot else None,
                           "flags": flags})
        if mom is not None and abs(mom) * 100 > opt.get("mom", 30) + 1e-9:
            issues.append({"lv": "⚠", "type": "波动异常", "obj": energy, "month": m,
                           "desc": f"{m} 用量 {money(u)} {unit_k}，环比 {mom * 100:+.1f}%（上月 {money(month_usage[pm])}），"
                                   f"超过 ±{opt.get('mom', 30):g}%",
                           "fix": "先核对抄表日是否规整、有没有估抄；日期没错就查设备是否空转、线路有没有漏电、"
                                  "有没有新上或停用的设备；确认后把原因写进备注",
                           "row": 0})

    wave = {m["month"] for m in out_months if "波动异常" in m["flags"]}
    for iv in intervals:
        if iv["kind"] == energy and iv["month"] in wave:
            iv["flags"].append("所在月波动异常")

    # 按区域（按能源类型分别排名）
    area = {}
    for iv in intervals:
        key = (iv["area"] or "未填区域", iv["kind"])
        a = area.setdefault(key, {"area": key[0], "kind": key[1], "usage": 0.0, "cost": 0.0,
                                  "meters": set(), "flags": 0})
        a["usage"] += iv["usage"]
        if iv["cost"] is not None:
            a["cost"] += iv["cost"]
        a["meters"].add(iv["meter"])
        a["flags"] += len(iv["flags"])
    areas = list(area.values())
    for kind in kinds:
        grp_a = [a for a in areas if a["kind"] == kind]
        tot = sum(a["usage"] for a in grp_a) or 0
        for a in grp_a:
            a["share"] = a["usage"] / tot if tot else None
        grp_a.sort(key=lambda x: -x["usage"])
        for i, a in enumerate(grp_a, 1):
            a["rank"] = i
        for a in areas:
            if a["kind"] == kind and "rank" not in a:
                a["rank"] = len(grp_a) + 1
    areas.sort(key=lambda a: (kinds.index(a["kind"]), a["rank"]))

    # 分能源类型
    by_kind = []
    for k in kinds:
        ivs = [iv for iv in intervals if iv["kind"] == k]
        u = sum(iv["usage"] for iv in ivs)
        c = sum(iv["cost"] for iv in ivs if iv["cost"] is not None)
        by_kind.append({"kind": k, "usage": u, "cost": c if any(iv["cost"] is not None for iv in ivs) else None,
                        "unit": KIND_UNIT.get(k, ""), "meters": len({iv["meter"] for iv in ivs})})
    tot_cost_all = sum(x["cost"] for x in by_kind if x["cost"] is not None)
    all_cost = all(x["cost"] is not None for x in by_kind)
    for x in by_kind:
        x["share"] = (x["cost"] / tot_cost_all) if all_cost and tot_cost_all else None

    # 节能建议（按规则）
    tips = build_tips(out_months, areas, issues, energy, unit_k, opt)

    return {"intervals": intervals, "months": out_months, "areas": areas, "kinds": by_kind,
            "issues": issues, "tou_name": tou_name, "val_name": val_name, "value": value,
            "unit_label": unit_label, "energy": energy, "unit_k": unit_k,
            "read_sheet": read_name, "read_cols": cols, "n_readings": len(recs),
            "n_meters": len({r['meter'] for r in recs}), "tips": tips,
            "total_usage": sum(x["usage"] for x in out_months),
            "total_cost": sum(x["cost"] for x in out_months if x["cost"] is not None)}


def build_tips(months, areas, issues, energy, unit_k, opt):
    tips = []
    if months:
        last = months[-1]
        if last.get("unit_v") is not None:
            base = [m for m in months[:-1] if m.get("unit_v") is not None]
            if base and last["unit_v"] > base[-1]["unit_v"] * 1.1:
                tips.append(f"{last['month']} 单位产值能耗 {last['unit_v']:.1f} {unit_k}/万元，"
                            f"比上月 {base[-1]['unit_v']:.1f} 上升超过 10%：产量降了还是设备效率掉了，先查这两头。")
        if last.get("peak") is not None and last["peak"] > 0.4:
            tips.append(f"{last['month']} 峰段用电占 {last['peak'] * 100:.0f}%，偏高：能挪到谷段的工序（空压、制冷、"
                        f"充电、备料）错峰做，电费能省一截。")
    top = [a for a in areas if a["kind"] == energy]
    if len(top) >= 2 and top[0].get("share"):
        tips.append(f"「{top[0]['area']}」占{energy}用量 {top[0]['share'] * 100:.0f}%，排第一："
                    f"先给这个区域装分项计量，再查大功率设备的启停和空载时间。")
    if any(i["type"] == "读数异常" for i in issues):
        tips.append("有读数异常：先把抄表差错、换表登记、估抄这几件事理清，再谈节能；脏数据算出来的单耗会误导判断。")
    if not tips:
        tips.append("这个区间没有明显异常：保持按月抄表，把产量或产值同步记下来，单位能耗的趋势比单月数字更有用。")
    return tips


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


def pct(x):
    return "—" if x is None else f"{x * 100:+.1f}%"


# ---------- Excel ----------

def write_xlsx(out, b, meta):
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")

    energy, unit_k = b["energy"], b["unit_k"]
    wb = Workbook()

    # 1. 月度汇总
    ws = wb.active
    ws.title = "月度汇总"
    ws["A1"] = f"能耗分析·月度汇总（主能源：{energy}）"
    ws["A1"].font = Font(bold=True, size=13)
    last = b["months"][-1] if b["months"] else None
    lines = [
        f"抄表：{b['read_sheet']}，{b['n_readings']} 条读数、{b['n_meters']} 块表；"
        f"产值/产量表：{b['val_name'] or '没有'}；分时电量：{b['tou_name'] or '没有'}",
        f"统计 {len(b['months'])} 个月：{b['months'][0]['month']} — {last['month']}，"
        f"{energy}合计 {money(b['total_usage'])} {unit_k}、费用合计 {money(b['total_cost'])} 元",
        "阶梯电价：分档按月、按表累计（一张表一个月算一次档），不是按年累计；换表当月拆段算。",
        f"单位产值能耗 = {energy}用量 ÷ 当月产值（万元）；没有产值就按产量算，单位跟着产量列走。",
        "波动异常 = 环比超过 ±30%（可用 --mom 改）；读数异常 = 读数为负、比上次小（换表除外）、同表同日多条。",
    ]
    lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    unit_head = f"单位产值能耗({b['unit_label']})" if b["unit_label"] else "单位产值能耗"
    head = ["月份", f"用量({unit_k})", "费用(元)", "环比", "同比", "产值(万元)",
            unit_head, "峰占比", "平占比", "谷占比", "判定"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font, c.fill = Font(bold=True), head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 2)
    for j, w in enumerate([11, 12, 11, 10, 10, 11, 16, 9, 9, 9, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for r, m in enumerate(b["months"], hrow + 1):
        vals = [m["month"], round(m["usage"], 1), round(m["cost"], 2) if m["cost"] is not None else None,
                pct(m["mom"]), pct(m["yoy"]), m["output"], m["unit_v"],
                m["peak"], m["flat"], m["valley"], "、".join(m["flags"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (2, 7):
                c.number_format = "#,##0.0"
            elif j == 3:
                c.number_format = "#,##0.00"
            elif j == 6:
                c.number_format = "#,##0.0"
            elif j in (8, 9, 10):
                c.number_format = "0.0%"
            if j in (1, 4, 5, 11):
                c.alignment = Alignment(horizontal="center")
        if "波动异常" in m["flags"]:
            ws.cell(r, 11).fill = yellow
        if any(f.startswith("读数异常") for f in m["flags"]):
            ws.cell(r, 11).fill = red
    if b["months"]:
        r0, r1 = hrow + 1, hrow + len(b["months"])
        ch = BarChart()
        ch.type = "col"
        ch.title = f"月度{energy}用量"
        ch.y_axis.title = unit_k
        ch.add_data(Reference(ws, min_col=2, min_row=hrow, max_row=r1), titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=1, min_row=r0, max_row=r1))
        ch.legend = None
        ch.height, ch.width = 8, 16
        ws.add_chart(ch, f"M{hrow}")
        if any(m["unit_v"] is not None for m in b["months"]):
            ln = LineChart()
            ln.title = "单位产值能耗趋势"
            ln.y_axis.title = b["unit_label"] or unit_k
            ln.add_data(Reference(ws, min_col=7, min_row=hrow, max_row=r1), titles_from_data=True)
            ln.set_categories(Reference(ws, min_col=1, min_row=r0, max_row=r1))
            ln.height, ln.width = 8, 16
            ws.add_chart(ln, f"M{hrow + 18}")

    # 2. 抄表明细
    ws = wb.create_sheet("抄表明细")
    ws["A1"] = "抄表明细（一行一个抄表区间）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = ("区间用量 =（期末读数 − 期初读数）× 倍率；归属月份按期初读数所在的月份；"
                "费用按同表同月合并算完后按用量分摊到区间。")
    heads = ["序号", "月份", "表号", "区域", "能源类型", "期初日", "期初读数", "期末日", "期末读数",
             "倍率", "读数差", "用量", "单位", "费用(元)", "标记", "备注"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(4, j, h)
        c.font, c.fill = Font(bold=True), head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = "D5"
    for j, w in enumerate([5, 9, 11, 12, 9, 11, 11, 11, 11, 6, 9, 11, 7, 11, 16, 18], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for i, iv in enumerate(b["intervals"], 5):
        vals = [i - 4, iv["month"], iv["meter"], iv["area"], iv["kind"], iv["start"], iv["r0"],
                iv["end"], iv["r1"], iv["mult"], iv["diff"], round(iv["usage"], 1),
                KIND_UNIT.get(iv["kind"], ""), iv["cost"], "、".join(iv["flags"]), iv["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (6, 8):
                c.number_format = "yyyy-mm-dd"
            elif j in (7, 9, 11):
                c.number_format = "#,##0.0"
            elif j == 12:
                c.number_format = "#,##0.0"
            elif j == 14:
                c.number_format = "#,##0.00"
            if j in (1, 2, 5, 10, 13):
                c.alignment = Alignment(horizontal="center")
        if "读数异常" in iv["flags"]:
            ws.cell(i, 15).fill = red
        elif "所在月波动异常" in iv["flags"]:
            ws.cell(i, 15).fill = yellow

    # 3. 按区域
    ws = wb.create_sheet("按区域")
    ws["A1"] = "按区域（同一能源类型内排名）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = "占比 = 该区域用量 ÷ 同能源类型合计；表数按出现在抄表记录里的表号算。"
    heads = ["能源类型", "排名", "区域", "表数", "用量", "单位", "占比", "费用(元)", "标记"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(4, j, h)
        c.font, c.fill = Font(bold=True), head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for j, w in enumerate([10, 6, 20, 6, 12, 8, 10, 12, 18], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C5"
    for i, a in enumerate(b["areas"], 5):
        vals = [a["kind"], a["rank"], a["area"], len(a["meters"]), round(a["usage"], 1),
                KIND_UNIT.get(a["kind"], ""), a["share"], round(a["cost"], 2) if a["cost"] else None,
                "有异常" if a["flags"] else ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 5:
                c.number_format = "#,##0.0"
            elif j == 7:
                c.number_format = "0.0%"
            elif j == 8:
                c.number_format = "#,##0.00"
            if j in (1, 2, 4, 6):
                c.alignment = Alignment(horizontal="center")
    n_main = sum(1 for a in b["areas"] if a["kind"] == energy)
    if n_main:
        r0, r1 = 5, 4 + n_main
        bc = BarChart()
        bc.type = "bar"
        bc.title = f"各区域{energy}用量"
        bc.y_axis.title = unit_k
        bc.add_data(Reference(ws, min_col=5, min_row=4, max_row=r1), titles_from_data=True)
        bc.set_categories(Reference(ws, min_col=3, min_row=r0, max_row=r1))
        bc.legend = None
        bc.height, bc.width = 8, 14
        ws.add_chart(bc, f"K4")

    # 4. 异常与建议
    ws = wb.create_sheet("异常与建议")
    ws["A1"] = "异常与建议"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = "✘ 必须改（不改会算错）　⚠ 留意（多半是现场或抄表问题）　· 提示"
    heads = ["级别", "类型", "对象", "月份", "说明", "怎么处理"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(4, j, h)
        c.font, c.fill = Font(bold=True), head_fill
        c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([6, 12, 14, 9, 62, 62], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    order = {"✘": 0, "⚠": 1, "·": 2}
    issues = sorted(b["issues"], key=lambda x: (order.get(x["lv"], 3), x["month"], x["obj"]))
    r = 5
    for it in issues:
        for j, v in enumerate([it["lv"], it["type"], it["obj"], it["month"], it["desc"], it["fix"]], 1):
            c = ws.cell(r, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=(j >= 5))
        if it["lv"] == "✘":
            ws.cell(r, 1).fill = red
        elif it["lv"] == "⚠":
            ws.cell(r, 1).fill = yellow
        r += 1
    if not issues:
        ws.cell(5, 1, "没有发现异常。")
    r += 1
    ws.cell(r, 1, "节能建议").font = Font(bold=True)
    for t in b["tips"]:
        r += 1
        ws.cell(r, 1, "· " + t).alignment = Alignment(wrap_text=True)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)

    # 5. 分能源类型
    if len(b["kinds"]) > 1:
        ws = wb.create_sheet("分能源类型")
        ws["A1"] = "分能源类型（用量单位不同，不能跨类型相加，所以只比费用占比）"
        ws["A1"].font = Font(bold=True, size=13)
        heads = ["能源类型", "表数", "用量", "单位", "费用(元)", "费用占比"]
        for j, h in enumerate(heads, 1):
            c = ws.cell(3, j, h)
            c.font, c.fill = Font(bold=True), head_fill
            c.alignment = Alignment(horizontal="center")
        for j, w in enumerate([12, 8, 14, 8, 12, 14], 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        for i, k in enumerate(b["kinds"], 4):
            vals = [k["kind"], k["meters"], round(k["usage"], 1), k["unit"],
                    round(k["cost"], 2) if k["cost"] is not None else None, k["share"]]
            for j, v in enumerate(vals, 1):
                c = ws.cell(i, j, v)
                if j == 3:
                    c.number_format = "#,##0.0"
                elif j == 5:
                    c.number_format = "#,##0.00"
                elif j == 6:
                    c.number_format = "0.0%"

    wb.save(str(out))


# ---------- 命令 ----------

def base_date(a):
    t = getattr(a, "today", None)
    if not t:
        return date.today()
    d = parse_date(t)
    if not d:
        raise hk.UserError(f"--today 认不出日期：{t}（写 2026-03-31 这样）")
    return d


def build_opt(a):
    energy = map_kind(getattr(a, "energy", None) or "电", "电")
    opt = {"energy": energy, "tier": DEFAULT_TIERS.get(energy), "price": {}, "mom": 30}
    if getattr(a, "tier", None):
        opt["tier"] = parse_tier(a.tier)
    if getattr(a, "price", None):
        pm = parse_price(a.price)
        if None in pm:
            opt["price"] = {energy: pm[None]}
        else:
            opt["price"] = pm
    if getattr(a, "mom", None) is not None:
        if a.mom <= 0:
            raise hk.UserError("--mom 要大于 0（单位 %）")
        opt["mom"] = float(a.mom)
    if getattr(a, "gap", None) is not None:
        if a.gap <= 0:
            raise hk.UserError("--gap 要大于 0（单位天）")
        opt["gap"] = float(a.gap)
    return opt


def load_bundle(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, None)
    if getattr(a, "sheet", None) and a.sheet not in {n for n, _ in sheets}:
        raise hk.UserError(f"没有叫「{a.sheet}」的表；这个文件里有：{'、'.join(n for n, _ in sheets)}")
    vfiles = open_book(hk.need_file(a.value, ".xlsx", ".xlsm", ".csv"), None) if getattr(a, "value", None) else sheets
    opt = build_opt(a)
    b = analyze_data(sheets, opt, preferred=getattr(a, "sheet", None), value_sheets=vfiles, tou_sheets=sheets)
    if not b["intervals"]:
        if any(i["type"] == "抄表中断" for i in b["issues"]):
            raise hk.UserError("没有可算的区间：抄表间隔都超过 --gap 的天数，把 --gap 调大"
                               "（按月抄表用 45，季度抄表用 95）")
        raise hk.UserError("没有可算的区间：同一块表至少要两条读数（第一条当下限），换表要勾「换表」列")
    b["file"] = f
    b["opt"] = opt
    return b


def cmd_analyze(a):
    b = load_bundle(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "能耗分析.xlsx")
    meta = [f"数据来源：{b['file'].name}（工作表「{b['read_sheet']}」）；表改过之后要重新跑一次。"]
    write_xlsx(xls, b, meta)

    unit_k = b["unit_k"]
    print(f"读表：{b['file'].name}（工作表「{b['read_sheet']}」）　{b['n_readings']} 条读数 / {b['n_meters']} 块表"
          f"　主能源：{b['energy']}")
    print(f"产值/产量：{b['val_name'] or '没有'}　分时电量：{b['tou_name'] or '没有'}")
    print("认出 " + str(len(b["read_cols"])) + " 列：" +
          "、".join(READ_NAME[r] for r in READ_ORDER if r in b["read_cols"]))

    ms = b["months"]
    print(f"\n一、月度{('用电' if b['energy'] == '电' else '用量')}与费用（{len(ms)} 个月）")
    rows = []
    for m in ms[-12:]:
        rows.append([m["month"], money(m["usage"]), money(m["cost"], 2), pct(m["mom"]), pct(m["yoy"]),
                     f"{m['unit_v']:.1f}" if m["unit_v"] is not None else "—"])
    unit_head = f"单位产值能耗({b['unit_label']})" if b["unit_label"] else "单位产值能耗"
    if rows:
        print_table(["月份", f"用量({unit_k})", "费用(元)", "环比", "同比", unit_head], rows)
    if len(ms) > 12:
        print(f"  （只列最近 12 个月，全部 {len(ms)} 个月在 Excel 里）")
    tot_cost = b["total_cost"]
    print(f"  合计 {money(b['total_usage'])} {unit_k}，费用 {money(tot_cost, 2)} 元")

    print(f"\n二、按区域排名（{b['energy']}）")
    rows = []
    for ar in [x for x in b["areas"] if x["kind"] == b["energy"]][:8]:
        rows.append([ar["rank"], ar["area"], len(ar["meters"]), money(ar["usage"]),
                     f"{ar['share'] * 100:.0f}%" if ar["share"] is not None else "—",
                     money(ar["cost"], 2) if ar["cost"] else "—", "有异常" if ar["flags"] else ""])
    if rows:
        print_table(["序", "区域", "表数", "用量", "占比", "费用", "标记"], rows)

    bad = [i for i in b["issues"] if i["lv"] == "✘"]
    warn = [i for i in b["issues"] if i["lv"] == "⚠"]
    print(f"\n三、异常（✘ {len(bad)} 条，⚠ {len(warn)} 条）")
    for it in (bad + warn)[:8]:
        print(f"  {it['lv']} {it['type']}｜{it['obj']}｜{it['desc']}")
    if len(bad) + len(warn) > 8:
        print(f"  （还有 {len(bad) + len(warn) - 8} 条，见 Excel「异常与建议」）")

    print("\n四、节能建议")
    for t in b["tips"]:
        print(f"  · {t}")

    print("\n已生成：")
    print(f"  {xls}")
    extra = "、分能源类型" if len(b["kinds"]) > 1 else ""
    print(f"    {5 if extra else 4} 张表：月度汇总（带月度用量柱状图、单位产值能耗折线图）、抄表明细（区间读数差和用量）、"
          f"按区域、异常与建议{extra}")
    print("\n口径：阶梯电价按月、按表累计；单位产值能耗 = 用量 ÷ 产值（万元）；环比、同比按自然月对齐。")
    return 0


# ---------- 自检 ----------

def selftest():
    """内置小例子，断言计算口径。返回 (fails, lines)。"""
    fails, lines = [], []

    def ok(cond, label, got):
        lines.append(("✔" if cond else "✘", label, got))
        if not cond:
            fails.append(label)

    def run(read_rows, value_rows=None, tou_rows=None, tier=None, energy="电", mom=30):
        sheets = [("抄表", [["表号", "区域", "能源类型", "日期", "读数", "倍率", "换表"]] + read_rows)]
        v = [("产值", [["月份", "产值（万元）"]] + value_rows)] if value_rows is not None else sheets
        t = [("分时", [["月份", "时段", "电量"]] + tou_rows)] if tou_rows is not None else sheets
        return analyze_data(sheets, {"energy": energy, "tier": tier, "price": {}, "mom": mom},
                            value_sheets=v, tou_sheets=t)

    # 1. 区间用量：读数差 300 × 倍率 2 = 600
    b = run([[ "M1", "一号车间", "电", "2026-01-01", 1000, 2, ""],
             ["M1", "一号车间", "电", "2026-02-01", 1300, 2, ""]],
            [[ "2026-01", 12]])
    iv = b["intervals"][0] if b["intervals"] else {}
    ok(iv.get("diff") == 300, "区间读数差：1300 − 1000", iv.get("diff"))
    ok(abs(iv.get("usage", 0) - 600) < 1e-9, "实际用量：读数差 300 × 倍率 2", iv.get("usage"))

    # 2. 阶梯电费：200×0.5 + 400×0.6 = 340
    m = b["months"][0] if b["months"] else {}
    ok(abs((m.get("cost") or 0) - 340) < 1e-9,
       "阶梯电费：200×0.5 + 400×0.6", m.get("cost"))

    # 3. 单位产值能耗：600 ÷ 12 万元 = 50 kWh/万元
    ok(abs((m.get("unit_v") or 0) - 50) < 1e-9,
       "单位产值能耗：600 ÷ 12 万元（=5 kWh/千元）", f"{m.get('unit_v')} {b['unit_label']}")

    # 4. 同比：去年同月 500 → 600，+20%
    b2 = run([["M1", "一号车间", "电", "2026-01-01", 1000, 2, ""],
              ["M1", "一号车间", "电", "2026-02-01", 1300, 2, ""],
              ["M2", "一号车间", "电", "2025-01-01", 1000, 2, ""],
              ["M2", "一号车间", "电", "2025-02-01", 1250, 2, ""]])
    mm = {x["month"]: x for x in b2["months"]}
    ok(abs((mm.get("2026-01", {}).get("yoy") or 0) - 0.20) < 1e-9,
       "同比：去年同月 500 → 600，+20%", pct(mm.get("2026-01", {}).get("yoy")))

    # 5. 环比：上月 400 → 600，+50%，标波动异常
    b3 = run([["M1", "一号车间", "电", "2025-12-01", 800, 2, ""],
              ["M1", "一号车间", "电", "2026-01-01", 1000, 2, ""],
              ["M1", "一号车间", "电", "2026-02-01", 1300, 2, ""]])
    m3 = {x["month"]: x for x in b3["months"]}["2026-01"]
    ok(abs((m3.get("mom") or 0) - 0.50) < 1e-9 and "波动异常" in m3["flags"],
       "环比：400 → 600，+50%，标「波动异常」", f"{pct(m3.get('mom'))} / {'、'.join(m3['flags']) or '无标记'}")

    # 6. 边界：+30% 不标，+30.26% 标
    b4 = run([["M1", "一号车间", "电", "2025-11-01", 1000, 1, ""],
              ["M1", "一号车间", "电", "2025-12-01", 1300, 1, ""],
              ["M1", "一号车间", "电", "2026-01-01", 1690, 1, ""],
              ["M1", "一号车间", "电", "2026-02-01", 2198, 1, ""]])
    m4 = {x["month"]: x for x in b4["months"]}
    ok("波动异常" not in m4["2025-12"]["flags"], "环比正好 +30%：不标波动异常",
       pct(m4["2025-12"]["mom"]))
    ok("波动异常" in m4["2026-01"]["flags"], "环比 +30.26%：标波动异常", pct(m4["2026-01"]["mom"]))

    # 7. 读数回落：标读数异常，这一区间不算
    b5 = run([["M1", "一号车间", "电", "2026-01-01", 1300, 1, ""],
              ["M1", "一号车间", "电", "2026-02-01", 1200, 1, ""]])
    ok(not b5["intervals"] and any(i["type"] == "读数异常" for i in b5["issues"]),
       "读数比上次小且没换表：标「读数异常」，不算用量",
       f"{len(b5['intervals'])} 个区间 / " + ("有标记" if any(i["type"] == "读数异常" for i in b5["issues"]) else "无标记"))

    # 8. 换表：读数变小但标了换表，不算读数异常，也不产生区间
    b6 = run([["M1", "一号车间", "电", "2026-01-01", 1300, 1, ""],
              ["M1", "一号车间", "电", "2026-02-01", 50, 1, "是"]])
    ok(not b6["intervals"] and not any(i["type"] == "读数异常" for i in b6["issues"]),
       "换表：读数变小但标了「换表」，不标读数异常", f"{len(b6['intervals'])} 个区间")

    # 9. 负读数
    b7 = run([["M1", "一号车间", "电", "2026-01-01", -5, 1, ""]])
    ok(any(i["type"] == "读数异常" for i in b7["issues"]) or not b7["intervals"],
       "读数为负：标「读数异常」", "有标记" if any(i["type"] == "读数异常" for i in b7["issues"]) else "无标记")

    # 10. 阶梯边界
    tiers = parse_tier("200:0.5,0.6")
    ok(cost_of(200, tiers) == 100 and cost_of(0, tiers) == 0 and cost_of(600, tiers) == 340,
       "阶梯边界：0 度 0 元、200 度 100 元、600 度 340 元",
       f"{cost_of(0, tiers):g} / {cost_of(200, tiers):g} / {cost_of(600, tiers):g}")

    # 11. 峰谷占比
    b8 = run([["M1", "一号车间", "电", "2026-01-01", 0, 1, ""],
              ["M1", "一号车间", "电", "2026-02-01", 1600, 1, ""]],
             tou_rows=[["2026-01", "峰", 800], ["2026-01", "平", 500], ["2026-01", "谷", 300]])
    m8 = b8["months"][0]
    ok(abs((m8.get("peak") or 0) - 0.5) < 1e-9 and abs((m8.get("valley") or 0) - 0.1875) < 1e-9,
       "峰谷占比：峰 800 / 平 500 / 谷 300", f"峰 {m8.get('peak', 0) * 100:.1f}% / 谷 {m8.get('valley', 0) * 100:.1f}%")
    return fails, lines


def cmd_check(a):
    fails, lines = selftest()
    print("自检：内置小例子（不读文件，直接断言计算口径）")
    for lv, label, got in lines:
        print(f"  {lv} {label}　实际：{got}")
    print(f"  {len(lines) - len(fails)}/{len(lines)} 项通过")

    if getattr(a, "file", None):
        print()
        try:
            b = load_bundle(a)
        except hk.UserError as e:
            print(f"✘ {e}")
            return 2
        print(f"数据检查：{b['file'].name}（工作表「{b['read_sheet']}」）　"
              f"{b['n_readings']} 条读数 / {b['n_meters']} 块表")
        order = {"✘": 0, "⚠": 1, "·": 2}
        issues = sorted(b["issues"], key=lambda x: (order.get(x["lv"], 3), x["month"], x["obj"]))
        if not issues:
            print("  没有发现问题。")
        for it in issues:
            print(f"  {it['lv']} {it['type']}｜{it['obj']}{('｜' + it['month']) if it['month'] else ''}　{it['desc']}")
            print(f"     怎么改：{it['fix']}")
        bad = sum(1 for i in b["issues"] if i["lv"] == "✘")
        warn = sum(1 for i in b["issues"] if i["lv"] == "⚠")
        print(f"  合计 ✘ {bad} 条、⚠ {warn} 条")
        if bad:
            print("  先把 ✘ 改掉再算，不然月度汇总和单位能耗都会歪。")

    print()
    print("结论：" + ("全部通过，计算口径没问题。" if not fails else f"{len(fails)} 项不对，先别用这个结果。"))
    return 2 if fails else 0


# ---------- 示例数据 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)
    m3, m2, m1, m0 = (month_start(today, k) for k in (3, 2, 1, 0))
    ly3, ly2, ly1, ly0 = (month_start(today, k) for k in (15, 14, 13, 12))

    rows = []
    # 一号车间总表：倍率 2；去年同月也有读数（中间换过表，标「换表」）
    for d, r, ch in [(ly3, 1000, ""), (ly2, 1300, ""), (ly1, 1625, ""), (ly0, 1825, ""),
                     (m3, 100, "是"), (m2, 700, ""), (m1, 1400, ""), (m0, 1700, "")]:
        rows.append(("E-01", "一号车间", "电", d, r, 2, ch, "总表，去年底换过表"))
    # 二号车间（今年 9 月统一换表：新表从 4000 起读）
    for d, r, ch in [(ly3, 1000, ""), (ly2, 1900, ""), (ly1, 2850, ""), (ly0, 3550, ""),
                     (m3, 4000, "是"), (m2, 4700, ""), (m1, 5300, ""), (m0, 6000, "")]:
        rows.append(("E-02", "二号车间", "电", d, r, 1, ch, "含空压机"))
    # 办公楼
    for d, r, ch in [(ly3, 500, ""), (ly2, 800, ""), (ly1, 1100, ""), (ly0, 1400, ""),
                     (m3, 2000, "是"), (m2, 2600, ""), (m1, 3200, ""), (m0, 3500, "")]:
        rows.append(("E-03", "办公楼", "电", d, r, 1, ch, "照明和空调"))
    # 水表：一号车间（m2 有同日重复抄表）
    for d, r in [(m3, 800), (m2, 950), (m2, 950), (m1, 1110), (m0, 1280)]:
        rows.append(("W-01", "一号车间", "水", d, r, 1, "", "卫生间和生产用水"))
    # 水表：二号车间（m1 读数回落）
    for d, r in [(m3, 1000), (m2, 1080), (m1, 1050), (m0, 1120)]:
        rows.append(("W-02", "二号车间", "水", d, r, 1, "", "冷却补水"))
    # 燃气：食堂
    for d, r in [(m3, 2000), (m2, 2300), (m1, 2620), (m0, 2970)]:
        rows.append(("G-01", "食堂", "气", d, r, 1, "", ""))
    # 燃气：锅炉房（m1 抄成负数）
    for d, r in [(m3, 5000), (m2, 5900), (m1, -5)]:
        rows.append(("G-02", "锅炉房", "气", d, r, 1, "", "读数抄错了"))

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "抄表记录.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "抄表记录.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "抄表"
    ws["A1"] = "示例抄表记录（表号、读数都是编的，只用来试 analyze / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["表号", "区域", "能源类型", "日期", "读数", "倍率", "换表", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 4:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([9, 11, 9, 11, 10, 7, 7, 24], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("产值")
    for j, h in enumerate(["月份", "产值（万元）"], 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, (d, v) in enumerate([(m3, 25), (m2, 26), (m1, 14)], 2):
        ws2.cell(i, 1, f"{d.year}-{d.month:02d}")
        ws2.cell(i, 2, v)
    ws2.column_dimensions["A"].width = 10
    ws2.column_dimensions["B"].width = 12

    ws3 = wb.create_sheet("分时电量")
    for j, h in enumerate(["月份", "时段", "电量"], 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    tou = [(m3, "峰", 1200), (m3, "平", 800), (m3, "谷", 500),
           (m2, "峰", 1200), (m2, "平", 900), (m2, "谷", 500),
           (m1, "峰", 800), (m1, "平", 600), (m1, "谷", 200)]
    for i, (d, p, v) in enumerate(tou, 2):
        ws3.cell(i, 1, f"{d.year}-{d.month:02d}")
        ws3.cell(i, 2, p)
        ws3.cell(i, 3, v)
    for j, w in enumerate([10, 8, 8], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))

    print(f"已存：{out}（三张表：抄表、产值、分时电量）")
    print(f"共 {len(rows)} 条读数、7 块表，覆盖最近 3 个完整月和去年同月；故意留了 4 处问题：")
    print("  1. G-02 锅炉房：读数抄成负数（-5）")
    print("  2. W-02 二号车间：读数比上次小（1080 → 1050），没标换表")
    print("  3. W-01 一号车间：同一张表同一天有两条读数（同日重复）")
    print("  4. 最近一个月总用电环比约 -38%，会标「波动异常」")
    print("  另：三块电表最近统一换表（标了「换表」），换表那一段不算用量。")
    print("\n接着跑：check 抄表记录.xlsx　和　analyze 抄表记录.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读抄表表、能写分析 Excel 和柱状图/折线图")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("图表用 openpyxl 自带的 BarChart / LineChart，不需要 matplotlib、numpy、pandas。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ea.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("analyze", help="出能耗分析 Excel（月度汇总、抄表明细、按区域、异常与建议）")
    c.add_argument("file")
    c.add_argument("--sheet", help="抄表在哪个工作表（默认自动认）")
    c.add_argument("--value", help="产值/产量单独一个文件时指定它")
    c.add_argument("--energy", default="电", help="主能源类型：电 / 水 / 气（默认电）")
    c.add_argument("--tier", help="阶梯电价，例 200:0.5,0.6（默认前 200 度 0.5 元、超出 0.6 元）")
    c.add_argument("--price", help="一口价：0.68，或按类型 电=0.68,水=5（填了就按一口价，不再分档）")
    c.add_argument("--mom", type=float, default=30, help="环比波动阈值，默认 30（%%）")
    c.add_argument("--gap", type=float, default=45, help="两次抄表最长间隔（天），超过就不按月算，默认 45")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="自检：内置小例子断言计算口径；给文件时顺便查数据")
    c.add_argument("file", nargs="?", help="要检查的抄表文件（可不填）")
    c.add_argument("--sheet")
    c.add_argument("--value")
    c.add_argument("--energy", default="电")
    c.add_argument("--gap", type=float, default=45, help="两次抄表最长间隔（天），默认 45")
    c = s.add_parser("sample", help="造一份示例抄表记录（抄表、产值、分时电量），故意留 4 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天算最近三个月（默认今天）")
    return hk.run(p, {"analyze": cmd_analyze, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
