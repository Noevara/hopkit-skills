"""消防设施台账：读设施台账（编号、类型、位置/区域、规格、生产日期、上次检查日、检查周期、
压力状态、有效期）和可选的检查记录（编号、检查日期、结果），算下次检查日、剩余天数、报废日和
换药/更换到期，标压力不足、过期需报废、检查超期、数据不完整；按区域和类型汇总数量与状态；
出消防设施台账 Excel、检查到期清单、检查提醒日历和更换预算。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import hashlib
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

DISCLAIM = ("台账只按表里的日期和状态算：生产日期、上次检查日、检查周期由维护人填，现场压力和外观以实检为准；"
            "报废年限、换药周期和单价按厂家说明书、当地消防规定和采购价确认，这里只是默认口径。")

LIFE_YEARS = 10      # 生产日期 + 10 年 → 过期需报废（--life-years 可改）
CYCLE_DEFAULT = 30   # 表里没写检查周期时的默认值（天）
SOON_DAYS = 30       # 下次检查日 30 天内到期 → 进日历提醒
PRICE = 120.0        # 换药/更换单价（元/台）

# ---------- 表头 ----------

ALIASES = {
    "no": ("设施编号", "器材编号", "设备编号", "资产编号", "灭火器编号", "设施号", "编号", "位号"),
    "type": ("设施类型", "器材类型", "设备类型", "类型", "类别", "品种"),
    "spec": ("规格型号", "规格", "型号", "容量", "充装量"),
    "area": ("所属区域", "区域", "分区", "片区", "责任区", "楼栋"),
    "loc": ("安装位置", "存放位置", "具体位置", "位置描述", "位置", "地点", "点位"),
    "prod": ("生产日期", "出厂日期", "制造日期", "生产年月", "出厂年月", "生产时间"),
    "last": ("上次检查日", "上次检查日期", "最近检查日", "上次巡检日", "上次巡检日期",
             "上次检验日", "上次点检日", "上次检查"),
    "cycle": ("检查周期", "巡检周期", "点检周期", "检查间隔", "周期"),
    "pressure": ("压力表状态", "压力状态", "压力指示", "压力表", "压力", "表压状态"),
    "expiry": ("有效期至", "换药有效期", "检验有效期至", "有效截止日", "下次换药日", "有效期"),
    "note": ("备注", "说明"),
}

ROLE_ORDER = ["no", "type", "spec", "area", "loc", "prod", "last", "cycle",
              "pressure", "expiry", "note"]

ROLE_NAME = {
    "no": "编号", "type": "类型", "spec": "规格", "area": "区域", "loc": "位置",
    "prod": "生产日期", "last": "上次检查日", "cycle": "检查周期", "pressure": "压力状态",
    "expiry": "有效期至", "note": "备注",
}

DATE_FIELDS = {"prod": "生产日期", "last": "上次检查日", "expiry": "有效期至"}

CHECK_ALIASES = {
    "no": ("设施编号", "器材编号", "编号", "位号"),
    "date": ("检查日期", "检查时间", "巡检日期", "点检日期", "检查日"),
    "result": ("检查结果", "检查结论", "结论", "结果"),
    "who": ("检查人", "检查员", "点检人"),
}

CHECK_ORDER = ["no", "date", "result", "who"]

LOW_WORDS = ("不足", "偏低", "欠压", "低压", "红区", "失效", "指针红", "无压", "漏气", "空")
OK_WORDS = ("正常", "良好", "绿区", "合格", "够", "满")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s\u00a0]+", "", s)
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


def score_facility(cols):
    return (len(cols) + (4 if "no" in cols else 0) + (3 if "last" in cols else 0)
            + (3 if "prod" in cols else 0) + (1 if "loc" in cols else 0)
            + (1 if "pressure" in cols else 0))


def score_check(cols):
    return (4 if "no" in cols else 0) + (4 if "date" in cols else 0) + len(cols)


def find_header(rows, kind="facility"):
    al = ALIASES if kind == "facility" else CHECK_ALIASES
    order = ROLE_ORDER if kind == "facility" else CHECK_ORDER
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, al, order)
        sc = score_facility(cols) if kind == "facility" else score_check(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    """一次读进所有工作表：设施台账和检查记录可能就在同一个文件里"""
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
    s = s.replace("元", "").replace("台", "").replace("具", "").replace("个", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def add_years(d, n):
    if d is None:
        return None
    try:
        return d.replace(year=d.year + n)
    except ValueError:      # 2 月 29 日
        return date(d.year + n, 2, 28)


def pressure_kind(v):
    s = norm(v)
    if not s:
        return ""
    if any(w in s for w in LOW_WORDS):
        return "low"
    if any(w in s for w in OK_WORDS):
        return "ok"
    return "?"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def money(x):
    return "—" if x is None else f"{x:,.0f}"


def derive_area(loc):
    if not loc:
        return ""
    m = re.match(r"^([A-Za-z0-9\u4e00-\u9fa5]{1,6}?区)", loc)
    return m.group(1) if m else ""


# ---------- 解析 ----------

def parse_facility(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") or "").strip()
        if no in ("合计", "小计", "总计") or no.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "baddates": []}
        for role in ("no", "type", "spec", "area", "loc", "note"):
            rec[role] = str(g(role) or "").strip()
        rec["pressure_raw"] = str(g("pressure") or "").strip()
        rec["pressure"] = pressure_kind(rec["pressure_raw"])
        for role, label in DATE_FIELDS.items():
            v = g(role)
            rec[role] = parse_date(v)
            raw = str(v if v is not None else "").strip()
            if raw and rec[role] is None:
                rec["baddates"].append((role, raw))
        rec["cycle"] = to_num(g("cycle"))
        if not rec["area"]:
            rec["area"] = derive_area(rec["loc"])
        rec["check_fail"] = False
        rec["checks"] = 0
        out.append(rec)
    return out


def parse_checks(rows, hrow, cols):
    out = {}
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") or "").strip()
        if not no or no in ("合计", "小计", "总计"):
            continue
        d = parse_date(g("date"))
        if d is None:
            continue
        res = str(g("result") or "").strip()
        out.setdefault(no, []).append((d, res))
    return out


def apply_checks(items, checks):
    """检查记录表：同一编号取最近一次检查日期当上次检查日；最近一次不合格就标出来"""
    for d in items:
        recs = checks.get(d["no"])
        if not recs:
            continue
        recs = sorted(recs)
        d["checks"] = len(recs)
        last_date, last_res = recs[-1]
        if d["last"] is None or last_date > d["last"]:
            d["last"] = last_date
            d["last_from"] = "检查记录"
        if "不合格" in last_res or "异常" in last_res or "不通过" in last_res:
            d["check_fail"] = True
            d["check_fail_date"] = last_date


# ---------- 计算 ----------

def enrich(rec, base, cfg):
    d = dict(rec)
    d["life"] = cfg["life_years"]
    d["expire_date"] = add_years(d["prod"], d["life"])
    d["expired"] = bool(d["expire_date"] and d["expire_date"] <= base)
    d["expired_days"] = (base - d["expire_date"]).days if d["expired"] else None

    cyc = d["cycle"] if (d["cycle"] is not None and d["cycle"] > 0) else cfg["cycle"]
    d["cycle_used"] = cyc
    d["next_check"] = d["last"] + timedelta(days=int(cyc)) if (d["last"] and cyc) else None
    d["left"] = (d["next_check"] - base).days if d["next_check"] else None
    d["overdue"] = 0
    if d["left"] is None:
        d["check_state"] = "未知"
    elif d["left"] < 0:
        d["check_state"] = "检查超期"
        d["overdue"] = -d["left"]
    elif d["left"] <= cfg["soon"]:
        d["check_state"] = "即将到期"
    else:
        d["check_state"] = "正常"

    d["expiry_past"] = bool(d["expiry"] and d["expiry"] < base)
    d["incomplete"] = not (d["no"] and d["type"] and d["spec"] and d["loc"])
    d["pressure_low"] = d["pressure"] == "low"

    d["replace_why"] = []
    if d["expired"]:
        d["replace_why"].append(f"生产日期 + {d['life']} 年到期（{fmt_d(d['expire_date'])}）")
    if d["pressure_low"]:
        d["replace_why"].append(f"压力{d['pressure_raw'] or '不足'}")
    if d["expiry_past"]:
        d["replace_why"].append(f"有效期已过（{fmt_d(d['expiry'])}）")
    d["need_swap"] = bool(d["replace_why"])
    d["swap_kind"] = "更换" if d["expired"] else ("换药" if (d["pressure_low"] or d["expiry_past"]) else "")

    flags = []
    if d["pressure_low"]:
        flags.append("压力不足")
    if d["expired"]:
        flags.append("过期需报废")
    if d["check_state"] == "检查超期":
        flags.append(f"检查超期 {d['overdue']} 天")
    elif d["check_state"] == "即将到期":
        flags.append(f"{d['left']} 天后到期")
    if d["expiry_past"]:
        flags.append("有效期已过")
    if d["incomplete"]:
        flags.append("数据不完整")
    if d["check_fail"]:
        flags.append(f"上次检查不合格（{fmt_d(d['check_fail_date'])}）")
    d["flags"] = flags
    # 「即将到期」是提醒，不是异常；异常只算真出问题的
    d["bad"] = (d["pressure_low"] or d["expired"] or d["check_state"] == "检查超期"
                or d["expiry_past"] or d["incomplete"] or d["check_fail"])
    return d


def region_stat(rows):
    return {
        "n": len(rows),
        "bad": sum(1 for d in rows if d["bad"]),
        "low": sum(1 for d in rows if d["pressure_low"]),
        "expired": sum(1 for d in rows if d["expired"]),
        "overdue": sum(1 for d in rows if d["check_state"] == "检查超期"),
        "soon": sum(1 for d in rows if d["check_state"] == "即将到期"),
        "incomplete": sum(1 for d in rows if d["incomplete"]),
        "swap": sum(1 for d in rows if d["need_swap"]),
    }


def swap_list(items):
    rows = [d for d in items if d["need_swap"]]
    rows.sort(key=lambda d: (d["expired"] is False, d["no"]))
    return rows


def budget(items, price):
    return sum(price for _ in swap_list(items))


def validate(items, base, cfg):
    prob = []

    def add(lv, d, what, fix):
        prob.append((lv, d["no"] or "（没写编号）", d["row"], what, fix))

    seen = {}
    for d in items:
        if d["no"]:
            seen.setdefault(d["no"], []).append(d)

    for d in items:
        for role, raw in d["baddates"]:
            add("✘", d, f"「{DATE_FIELDS[role]}」认不出日期：{raw}",
                "改成 2026-12-10 这样（或 Excel 日期格式、2026年12月10日、20261210）；确实没有的留空")
        if not d["no"]:
            add("✘", d, "缺编号", "每一台设施都要有唯一编号，按编号排检查计划、写检查记录都靠它")
        elif len(seen.get(d["no"], [])) > 1:
            rows = "、".join(str(x["row"]) for x in seen[d["no"]])
            add("✘", d, f"编号「{d['no']}」重复（第 {rows} 行）",
                "一台设施一行：重复的合并，换过新具的给新编号并注明旧编号")
        if d["prod"] and d["prod"] > base:
            add("✘", d, f"生产日期 {fmt_d(d['prod'])} 晚于基准日",
                "生产日期不可能在未来：多半是年份写错，改对之后报废日才算得准")
        if d["last"] and d["last"] > base:
            add("✘", d, f"上次检查日 {fmt_d(d['last'])} 晚于基准日",
                "检查日期不可能在未来：确认是不是写成了计划检查日")
        if d["cycle"] is not None and d["cycle"] <= 0:
            add("⚠", d, f"检查周期是 {d['cycle']:g} 天，不是正数", "按制度填天数，比如 30（每月）或 90（每季）")
        if not d["type"]:
            add("⚠", d, "缺类型", "写上 干粉灭火器 / 二氧化碳灭火器 / 消火栓 等，按类型汇总要用")
        if not d["loc"]:
            add("⚠", d, "缺位置", "写上具体的楼层和方位（如 A区-3F 东侧楼梯口），检查时才找得到")
        if not d["spec"]:
            add("⚠", d, "缺规格", "写上规格型号和容量（如 MFZ/ABC4 4kg），换药和采购按规格下单")
        if d["pressure"] == "?":
            add("⚠", d, f"压力状态写的是「{d['pressure_raw']}」，认不出",
                "只能写 正常 / 不足（偏低、欠压也认）；没有压力表的设施这列留空")
        if d["prod"] is None and not any(b[0] == "prod" for b in d["baddates"]):
            add("⚠", d, "缺生产日期", f"报废按生产日期 + {d['life']} 年算，没日期就判不出过期")
        if d["last"] is None and not any(b[0] == "last" for b in d["baddates"]):
            add("⚠", d, "缺上次检查日", "补上最近一次检查日期，下次检查日和到期提醒才算得出来")
        if d["expired"]:
            add("·", d, f"生产日期 {fmt_d(d['prod'])} 已满 {d['life']} 年（{fmt_d(d['expire_date'])} 到期）",
                "列入更换清单：到期灭火器按厂家说明报废，不能只换药继续用")
        if d["pressure_low"]:
            add("·", d, "压力不足", "当天安排换药或更换，并在表里记下处理日期")
        if d["check_state"] == "检查超期":
            add("·", d, f"检查超期 {d['overdue']} 天（上次 {fmt_d(d['last'])}，周期 {d['cycle_used']:g} 天）",
                "马上补检并记检查记录；超期期间按制度升级上报")

    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[2]))
    return prob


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

def write_ledger(out, items, base, meta, cfg, price):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")

    n = len(items)
    st_all = region_stat(items)
    states = {s: sum(1 for d in items if d["check_state"] == s) for s in ("检查超期", "即将到期", "正常", "未知")}
    swaps = swap_list(items)
    total = budget(items, price)

    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    ws["A1"] = f"消防设施台账（基准日 {base.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"共 {n} 台设施：区域 {len({d['area'] for d in items if d['area']})} 个、"
        f"类型 {len({d['type'] for d in items if d['type']})} 种；"
        f"异常 {st_all['bad']} 台（{st_all['bad'] / n * 100:.0f}%）" if n else "没有读到设施",
        f"检查状态：检查超期 {states['检查超期']}、{cfg['soon']} 天内到期 {states['即将到期']}、"
        f"正常 {states['正常']}" + (f"、算不出 {states['未知']}" if states["未知"] else ""),
        f"压力：不足 {st_all['low']}、正常 {sum(1 for d in items if d['pressure'] == 'ok')}、"
        f"没填 {sum(1 for d in items if d['pressure'] == '')}",
        f"生产日期 + {cfg['life_years']} 年到期需报废 {st_all['expired']} 台；数据不完整 {st_all['incomplete']} 台",
        f"更换/换药清单 {len(swaps)} 台，单价 {price:,.0f} 元，预算合计 {total:,.0f} 元",
    ]
    if meta:
        lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "编号", "类型", "区域", "位置", "规格", "生产日期", "上次检查日", "检查周期(天)",
            "下次检查日", "剩余天数", "检查状态", "压力状态", "报废日", "是否过期", "有效期至",
            "异常标记", "处理建议"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 4)
    for j, w in enumerate([5, 15, 16, 8, 20, 18, 11, 11, 10, 11, 8, 10, 10, 11, 9, 11, 26, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    rows = sorted(items, key=lambda d: (d["area"] or "zzz", d["no"]))
    for r, d in enumerate(rows, hrow + 1):
        advice = ""
        if d["expired"]:
            advice = f"到期报废：换新具（{fmt_d(d['expire_date'])} 已满 {d['life']} 年）"
        elif d["pressure_low"]:
            advice = "压力不足：安排换药或更换"
        elif d["check_state"] == "检查超期":
            advice = f"检查超期 {d['overdue']} 天：马上补检并记录"
        elif d["incomplete"]:
            advice = "补全位置和规格后再排检查计划"
        elif d["check_state"] == "即将到期":
            advice = f"{d['left']} 天内到期：按计划检查"
        vals = [None, d["no"], d["type"], d["area"], d["loc"], d["spec"], d["prod"], d["last"],
                d["cycle_used"], d["next_check"], d["left"], d["check_state"],
                d["pressure_raw"] or ("正常" if d["pressure"] == "ok" else ""),
                d["expire_date"], "是" if d["expired"] else "", d["expiry"],
                "；".join(d["flags"]), advice]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (7, 8, 10, 14, 16):
                c.number_format = "yyyy-mm-dd"
            elif j in (1, 9, 11, 12, 15):
                c.alignment = Alignment(horizontal="center")
        ws.cell(r, 1, r - hrow)
        if d["check_state"] == "检查超期":
            for j in (10, 11, 12, 17):
                ws.cell(r, j).fill = red
        elif d["check_state"] == "即将到期":
            for j in (10, 11, 12):
                ws.cell(r, j).fill = yellow
        elif d["check_state"] == "正常":
            ws.cell(r, 12).fill = green
        if d["expired"]:
            for j in (14, 15):
                ws.cell(r, j).fill = red
        if d["pressure_low"]:
            ws.cell(r, 13).fill = red
        if d["incomplete"]:
            for j in (4, 5, 6):
                ws.cell(r, j).fill = grey

    def sheet(title, head, rows_, widths_, pct_cols=(), num_cols=(), h_col=(), date_cols=()):
        sh = wb.create_sheet(title)
        for j, h in enumerate(head, 1):
            c = sh.cell(1, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        sh.freeze_panes = "B2"
        for j, w in enumerate(widths_, 1):
            sh.column_dimensions[get_column_letter(j)].width = w
        for r, vals in enumerate(rows_, 2):
            for j, v in enumerate(vals, 1):
                c = sh.cell(r, j, v)
                if j in pct_cols:
                    c.number_format = "0.0%"
                elif j in num_cols:
                    c.number_format = "#,##0"
                elif j in date_cols:
                    c.number_format = "yyyy-mm-dd"
                if j in h_col:
                    c.alignment = Alignment(horizontal="center")

    # 按区域
    head_r = ["区域", "台数", "正常", "异常", "异常率", "压力不足", "过期需报废", "检查超期",
              "30 天内到期", "数据不完整", "需更换台数", "更换预算(元)"]
    rows_r = []
    areas = sorted({d["area"] for d in items if d["area"]})
    if any(not d["area"] for d in items):
        areas.append("（未填区域）")
    for a in areas:
        g = [d for d in items if (d["area"] == a or (a == "（未填区域）" and not d["area"]))]
        s = region_stat(g)
        rows_r.append([a, s["n"], s["n"] - s["bad"], s["bad"], (s["bad"] / s["n"]) if s["n"] else 0,
                       s["low"], s["expired"], s["overdue"], s["soon"], s["incomplete"],
                       s["swap"], s["swap"] * price])
    sheet("按区域", head_r, rows_r, [14, 8, 8, 8, 9, 9, 11, 9, 11, 10, 10, 13],
          pct_cols=(5,), num_cols=(12,), h_col=(2, 3, 4, 6, 7, 8, 9, 10, 11))

    # 按类型
    head_t = ["类型", "台数", "异常", "异常率", "压力不足", "过期需报废", "检查超期", "即将到期",
              "最快到期日", "需更换台数", "更换预算(元)"]
    rows_t = []
    types = sorted({d["type"] for d in items if d["type"]})
    if any(not d["type"] for d in items):
        types.append("（未填类型）")
    for t in types:
        g = [d for d in items if (d["type"] == t or (t == "（未填类型）" and not d["type"]))]
        s = region_stat(g)
        nxt = [d["next_check"] for d in g if d["next_check"]]
        rows_t.append([t, s["n"], s["bad"], (s["bad"] / s["n"]) if s["n"] else 0,
                       s["low"], s["expired"], s["overdue"], s["soon"],
                       min(nxt) if nxt else None, s["swap"], s["swap"] * price])
    sheet("按类型", head_t, rows_t, [18, 8, 7, 9, 9, 11, 9, 9, 12, 10, 13],
          pct_cols=(4,), num_cols=(11,), h_col=(2, 3, 5, 6, 7, 8, 10), date_cols=(9,))

    # 检查到期清单
    sh = wb.create_sheet("检查到期清单")
    head_d = ["编号", "类型", "区域", "位置", "上次检查日", "检查周期(天)", "下次检查日",
              "剩余天数", "状态", "建议"]
    for j, h in enumerate(head_d, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "C2"
    for j, w in enumerate([15, 16, 10, 22, 12, 11, 12, 9, 11, 34], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    due = sorted([d for d in items if d["next_check"] and d["left"] is not None and d["left"] <= cfg["soon"]],
                 key=lambda d: (d["left"], d["no"]))
    for r, d in enumerate(due, 2):
        if d["left"] < 0:
            adv = f"已超期 {d['overdue']} 天：当天补检，超期期间按制度上报"
        else:
            adv = f"{d['left']} 天内到期：排进本月检查计划"
        vals = [d["no"], d["type"], d["area"], d["loc"], d["last"], d["cycle_used"], d["next_check"],
                d["left"], d["check_state"], adv]
        for j, v in enumerate(vals, 1):
            c = sh.cell(r, j, v)
            if j in (5, 7):
                c.number_format = "yyyy-mm-dd"
            if j in (8, 9):
                c.alignment = Alignment(horizontal="center")
        if d["left"] < 0:
            for j in (7, 8, 9):
                sh.cell(r, j).fill = red
        else:
            for j in (7, 8, 9):
                sh.cell(r, j).fill = yellow
    if not due:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, f"没有 {cfg['soon']} 天内到期的设施")

    # 更换/换药清单
    sh = wb.create_sheet("更换清单")
    head_s = ["序号", "编号", "类型", "区域", "位置", "规格", "原因", "处理", "单价(元)", "金额(元)", "依据"]
    for j, h in enumerate(head_s, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "C2"
    for j, w in enumerate([5, 15, 16, 10, 22, 18, 34, 8, 10, 11, 34], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    for r, d in enumerate(swaps, 2):
        basis = (f"厂家说明与消防规定：灭火器报废年限一般按出厂日期起 {d['life']} 年；"
                 "压力不足的换药，超期的整具更换")
        vals = [r - 1, d["no"], d["type"], d["area"], d["loc"], d["spec"],
                "；".join(d["replace_why"]), d["swap_kind"], price, price, basis]
        for j, v in enumerate(vals, 1):
            c = sh.cell(r, j, v)
            if j in (9, 10):
                c.number_format = "#,##0"
        if d["expired"]:
            sh.cell(r, 8).fill = red
    if not swaps:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没有需要更换或换药的设施")
    else:
        tr = len(swaps) + 2
        sh.cell(tr, 7, "合计").font = Font(bold=True)
        sh.cell(tr, 8, f"{len(swaps)} 台")
        c = sh.cell(tr, 10, total)
        c.font = Font(bold=True)
        c.number_format = "#,##0"

    wb.save(str(out))
    return {"states": states, "swaps": swaps, "total": total, "st": st_all}


# ---------- 日历 ----------

def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def ics_fold(line):
    """按 75 字节折行（UTF-8 一个汉字 3 字节），续行以一个空格开头"""
    if len(line.encode("utf-8")) <= 75:
        return line
    out, cur, n = [], "", 0
    for ch in line:
        bl = len(ch.encode("utf-8"))
        if n + bl > 73:
            out.append(cur)
            cur, n = "", 1
        cur += ch
        n += bl
    out.append(cur)
    return "\r\n ".join(out)


def ics_uid(kind, no, day):
    raw = f"{kind}|{no}|{day.isoformat()}"
    return hashlib.md5(raw.encode("utf-8")).hexdigest()[:24] + "@hopkit"


def write_ics(out, events):
    stamp = datetime.now().strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Hopkit//消防设施检查 提醒//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:消防设施检查提醒"]
    seen = set()
    for ev in events:
        d = ev["date"]
        uid = ics_uid(ev["kind"], ev["no"], d)
        if uid in seen:
            continue
        seen.add(uid)
        lines += [
            "BEGIN:VEVENT",
            f"UID:{uid}",
            f"DTSTAMP:{stamp}",
            f"DTSTART;VALUE=DATE:{d.strftime('%Y%m%d')}",
            f"DTEND;VALUE=DATE:{(d + timedelta(days=1)).strftime('%Y%m%d')}",
            f"SUMMARY:{ics_esc(ev['summary'])}",
            f"DESCRIPTION:{ics_esc(ev['desc'])}",
            f"CATEGORIES:{ics_esc(ev['kind'])}",
            "TRANSP:TRANSPARENT",
            "BEGIN:VALARM",
            "ACTION:DISPLAY",
            "TRIGGER:PT9H",
            f"DESCRIPTION:{ics_esc(ev['summary'])}",
            "END:VALARM",
            "END:VEVENT",
        ]
    lines.append("END:VCALENDAR")
    out.write_bytes(("\r\n".join(ics_fold(x) for x in lines) + "\r\n").encode("utf-8"))


def build_events(items, base, soon):
    """下次检查日在 [基准日, 基准日+30] 内的：在下次检查日当天放一条日历"""
    ev = []
    for d in items:
        if not d["next_check"] or d["left"] is None:
            continue
        if d["left"] < 0 or d["left"] > soon:
            continue
        ev.append({
            "kind": "消防检查", "no": d["no"], "date": d["next_check"],
            "summary": f"消防检查：{d['no']} {d['type'] or ''} {d['loc'] or ''}".strip()
                       + (f"（还剩 {d['left']} 天）" if d["left"] else "（今天到期）"),
            "desc": (f"区域 {d['area'] or '—'}｜规格 {d['spec'] or '—'}｜上次检查 {fmt_d(d['last'])}"
                     f"｜周期 {d['cycle_used']:g} 天｜压力 {d['pressure_raw'] or '未填'}。"
                     "检查时看压力表指针是否在绿区、铅封和喷管是否完好。"),
        })
    ev.sort(key=lambda x: (x["date"], x["no"]))
    return ev


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
        return d
    return date.today()


def cfg_of(a):
    life = getattr(a, "life_years", None)
    soon = getattr(a, "soon", None)
    cycle = getattr(a, "cycle", None)
    price = getattr(a, "price", None)
    return {
        "life_years": int(life) if life else LIFE_YEARS,
        "soon": int(soon) if soon is not None else SOON_DAYS,
        "cycle": float(cycle) if cycle else CYCLE_DEFAULT,
        "price": float(price) if price is not None else PRICE,
    }


def pick_facility(sheets):
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows, "facility")
        if hrow is None:
            continue
        sc = score_facility(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def pick_checks(sheets, skip=None):
    best = None
    for name, rows in sheets:
        if skip is not None and name == skip:
            continue
        hrow, cols = find_header(rows, "check")
        if hrow is None or "no" not in cols or "date" not in cols:
            continue
        if "检查" not in name and "result" not in cols:
            continue
        sc = score_check(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def load(a, base):
    cfg = cfg_of(a)
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    best = pick_facility(sheets)
    if best is None:
        raise hk.UserError("没认出设施台账：表头至少要有 编号 和 上次检查日（或生产日期）两列，表头放在前几行，别合并单元格")
    _, sheet, rows, hrow, cols = best
    if "no" not in cols:
        raise hk.UserError("没认出「编号」列：表头写上 编号 / 设施编号 / 器材编号")
    recs = parse_facility(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表头认出来了，但一台设施也没读到：检查是不是从表头下面就开始空着")

    checks, checks_src = {}, ""
    if getattr(a, "checks", None):
        cf = hk.need_file(a.checks, ".xlsx", ".xlsm", ".csv", ".xls")
        cs = pick_checks(open_book(cf))
        if cs is None:
            raise hk.UserError("--checks 这个文件里没认出检查记录：表头要有 编号 和 检查日期")
        _, cname, crows, chrow, ccols = cs
        checks = parse_checks(crows, chrow, ccols)
        checks_src = f"{cf.name} · {cname}"
    else:
        cs = pick_checks(sheets, skip=sheet)
        if cs is not None:
            _, cname, crows, chrow, ccols = cs
            checks = parse_checks(crows, chrow, ccols)
            checks_src = f"{f.name} · {cname}"
    if checks:
        apply_checks(recs, checks)

    items = [enrich(r, base, cfg) for r in recs]
    prob = validate(items, base, cfg)
    return f, sheet, cols, items, prob, base, cfg, checks_src


def cmd_ledger(a):
    cfg = cfg_of(a)
    f, sheet, cols, items, prob, base, cfg, checks_src = load(a, base_date(a))
    price = cfg["price"]
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "消防设施台账.xlsx")
    ics = hk.new_path(out_dir / "检查提醒.ics")

    meta = [f"数据来源：{f.name}（工作表「{sheet}」）" +
            (f"，检查记录来自 {checks_src}" if checks_src else "，没有检查记录表") +
            f"；按 {base.isoformat()} 算，表改过之后重新跑一次。",
            f"口径：下次检查日 = 上次检查日 + 检查周期；报废日 = 生产日期 + {cfg['life_years']} 年；"
            f"更换/换药单价 {price:,.0f} 元。"]
    st = write_ledger(xls, items, base, meta, cfg, price)
    events = build_events(items, base, cfg["soon"])
    write_ics(ics, events)

    n = len(items)
    states = st["states"]
    swaps = st["swaps"]
    total = st["total"]
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]

    print(f"读表：{f.name}（工作表「{sheet}」）　{n} 台设施"
          + (f"　检查记录：{checks_src}" if checks_src else "　没有检查记录表"))
    print(f"基准日 {base.isoformat()}　报废年限 {cfg['life_years']} 年　默认检查周期 {cfg['cycle']:g} 天")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))

    print(f"\n一、设施与状态（异常 {st['st']['bad']} 台，{st['st']['bad'] / n * 100:.0f}%）")
    print(f"  检查：超期 {states['检查超期']}、{cfg['soon']} 天内到期 {states['即将到期']}、正常 {states['正常']}"
          + (f"、算不出 {states['未知']}" if states["未知"] else ""))
    print(f"  压力：不足 {st['st']['low']}、正常 {sum(1 for d in items if d['pressure'] == 'ok')}、"
          f"没填 {sum(1 for d in items if d['pressure'] == '')}")
    print(f"  过期需报废 {st['st']['expired']}（生产日期 + {cfg['life_years']} 年）　"
          f"数据不完整 {st['st']['incomplete']}")

    print("\n二、按区域")
    rows = []
    areas = sorted({d["area"] for d in items if d["area"]})
    if any(not d["area"] for d in items):
        areas.append("（未填）")
    for a_ in areas:
        g = [d for d in items if (d["area"] == a_ or (a_ == "（未填）" and not d["area"]))]
        s = region_stat(g)
        rate = f"{s['bad'] / s['n'] * 100:.0f}%" if s["n"] else "—"
        rows.append([a_, s["n"], s["n"] - s["bad"], s["bad"], rate, s["low"], s["expired"],
                     s["overdue"], s["swap"]])
    print_table(["区域", "台数", "正常", "异常", "异常率", "压力不足", "过期", "检查超期", "需更换"], rows)

    print("\n三、按类型")
    rows = []
    types = sorted({d["type"] for d in items if d["type"]})
    for t in types:
        g = [d for d in items if d["type"] == t]
        s = region_stat(g)
        rows.append([t, s["n"], s["bad"], s["low"], s["expired"], s["overdue"], s["swap"]])
    if rows:
        print_table(["类型", "台数", "异常", "压力不足", "过期", "检查超期", "需更换"], rows)

    print(f"\n四、更换/换药清单（{len(swaps)} 台 × {price:,.0f} 元 = 预算 {total:,.0f} 元）")
    if swaps:
        rows = [[d["no"], d["type"][:8], d["area"], (d["loc"] or "—")[:14], d["swap_kind"],
                 "；".join(d["replace_why"])] for d in swaps]
        print_table(["编号", "类型", "区域", "位置", "处理", "原因"], rows)
        print(f"  分项：压力不足换药 {sum(1 for d in swaps if d['pressure_low'])} 台、"
              f"超年限报废更换 {sum(1 for d in swaps if d['expired'])} 台、"
              f"有效期已过换药 {sum(1 for d in swaps if d['expiry_past'])} 台")
    else:
        print("  没有需要更换或换药的设施。")

    od = sorted([d for d in items if d["check_state"] == "检查超期"], key=lambda d: -d["overdue"])
    print(f"\n五、检查超期（{len(od)} 台，先补检这几台）")
    if od:
        for d in od[:8]:
            print(f"  {d['no']} {d['area']}｜{d['loc'] or '—'}｜上次 {fmt_d(d['last'])}"
                  f"｜周期 {d['cycle_used']:g} 天｜超期 {d['overdue']} 天")
    else:
        print("  没有超期的。")

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条")
    for lv, no, rn, what, fix in (bad + warn)[:6]:
        print(f"  {lv} {no}（第 {rn} 行）{what}")
        print(f"     怎么改：{fix}")
    if len(bad) + len(warn) > 6:
        print(f"  （还有 {len(bad) + len(warn) - 6} 条，明细里都标了）")
    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：明细（一台一行，带下次检查日、剩余天数、报废日、异常标记）、按区域、按类型、"
          "检查到期清单、更换清单（含预算合计）")
    print(f"  {ics}")
    print(f"    {len(events)} 条日历：下次检查日落在 {cfg['soon']} 天内的，在到期当天提醒")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    """内置小例子自检：把 SKILL.md 里写的手算场景跑一遍，断言结果对得上"""
    cfg = {"life_years": 10, "soon": 30, "cycle": 30, "price": 120.0}
    base = date(2026, 12, 6)
    fails = []

    def want(label, got, expect):
        good = got == expect
        if not good:
            fails.append(label)
        print(f"  {'✔' if good else '✘'} {label}：{got}" + ("" if good else f"（应为 {expect}）"))

    def mk(**kw):
        rec = {"row": 2, "baddates": [], "no": "T-001", "type": "干粉灭火器", "spec": "MFZ/ABC4 4kg",
               "area": "A区", "loc": "A区-1F 东侧", "note": "", "prod": date(2022, 6, 1),
               "last": date(2026, 11, 1), "cycle": 30, "pressure_raw": "正常", "pressure": "ok",
               "expiry": None, "check_fail": False, "checks": 0}
        rec.update(kw)
        return enrich(rec, base, cfg)

    print("消防设施台账自检（基准日 2026-12-06）")

    print("\n1. 下次检查日 = 上次检查日 + 检查周期，剩余天数按基准日算")
    d = mk(last=date(2026, 9, 7), cycle=30)
    want("下次检查日", fmt_d(d["next_check"]), "2026-10-07")
    want("剩余天数", d["left"], -60)
    want("判定", d["check_state"], "检查超期")
    want("逾期天数", d["overdue"], 60)

    print("\n2. 生产日期 + 10 年 → 过期需报废（年限可配）")
    want("2016-03-01 生产已满 10 年", mk(prod=date(2016, 3, 1))["expired"], True)
    want("2020-06-01 生产未满 10 年", mk(prod=date(2020, 6, 1))["expired"], False)
    want("报废日", fmt_d(mk(prod=date(2016, 3, 1))["expire_date"]), "2026-03-01")
    cfg12 = dict(cfg)
    cfg12["life_years"] = 12
    want("改成 12 年后 2016-03-01 不过期",
         enrich({"row": 2, "baddates": [], "no": "T", "type": "干粉灭火器", "spec": "4kg", "area": "A区",
                 "loc": "A区-1F", "note": "", "prod": date(2016, 3, 1), "last": date(2026, 11, 1),
                 "cycle": 30, "pressure_raw": "正常", "pressure": "ok", "expiry": None,
                 "check_fail": False, "checks": 0}, base, cfg12)["expired"], False)

    print("\n3. 压力表状态认得出「不足」「正常」，认不出就标出来")
    want("不足", pressure_kind("不足"), "low")
    want("偏低", pressure_kind("压力偏低"), "low")
    want("正常", pressure_kind("正常"), "ok")
    want("空 → 没填", pressure_kind(""), "")
    want("乱写 → 认不出", pressure_kind("待查"), "?")

    print("\n4. 更换/换药清单：压力不足 3 + 过期 2 = 5 台 × 120 元 = 600 元")
    items = []
    for i in range(3):
        items.append(mk(no=f"P-{i}", pressure_raw="不足", pressure="low"))
    for i in range(2):
        items.append(mk(no=f"E-{i}", prod=date(2014 + i, 5, 1)))
    for i in range(45):
        items.append(mk(no=f"N-{i}"))
    want("清单台数", len(swap_list(items)), 5)
    want("预算", budget(items, cfg["price"]), 600.0)
    want("压力不足换药", sum(1 for d in swap_list(items) if d["swap_kind"] == "换药"), 3)
    want("超年限更换", sum(1 for d in swap_list(items) if d["swap_kind"] == "更换"), 2)

    print("\n5. 按区域汇总：A 区 20 台其中异常 3 台 → 15%")
    a_zone = [mk(no=f"A-{i}", last=date(2026, 11, 20)) for i in range(20)]
    a_zone[0] = mk(no="A-00", last=date(2026, 11, 20), pressure_raw="不足", pressure="low")
    a_zone[1] = mk(no="A-01", last=date(2026, 11, 20), prod=date(2014, 5, 1))
    a_zone[2]["incomplete"] = a_zone[2]["bad"] = True
    s = region_stat(a_zone)
    want("A 区台数", s["n"], 20)
    want("A 区异常台数", s["bad"], 3)
    want("A 区异常率", f"{s['bad'] / s['n'] * 100:.0f}%", "15%")

    print("\n6. 30 天内到期进日历，超期的和还早的不进")
    ev = build_events([mk(no="D-0", last=date(2026, 11, 7), cycle=30),      # 还剩 1 天
                       mk(no="D-1", last=date(2026, 11, 6), cycle=30),      # 今天到期
                       mk(no="D-2", last=date(2026, 11, 5), cycle=30),      # 已超期
                       mk(no="D-3", last=date(2026, 10, 1), cycle=90)],     # 还有 25 天
                      base, 30)
    want("日历条数", len(ev), 3)
    want("最早一条的日期", fmt_d(ev[0]["date"]), "2026-12-06")

    print("\n7. 日期认得出常见写法")
    want("2026-12-06", fmt_d(parse_date("2026-12-06")), "2026-12-06")
    want("2026/12/6", fmt_d(parse_date("2026/12/6")), "2026-12-06")
    want("2026年12月6日", fmt_d(parse_date("2026年12月6日")), "2026-12-06")
    want("20261206", fmt_d(parse_date("20261206")), "2026-12-06")
    want("乱写 → 空", parse_date("下个月"), None)

    print("\n8. 有效期已过 → 换药；数据不完整认得出")
    want("有效期已过", mk(expiry=date(2026, 1, 1))["swap_kind"], "换药")
    want("缺位置算不完整", mk(loc="")["incomplete"], True)
    want("位置规格都有", mk()["incomplete"], False)

    print()
    if fails:
        print(f"✘ 自检没通过：{len(fails)} 项不对 —— " + "、".join(fails))
        print("计算口径改过就要同步改这里，别让示例和代码对不上。")
        return 2
    print("✔ 自检通过：8 组计算都对得上，可以放心用。")
    print("手算场景见 SKILL.md「怎么算的」，示例数据跑 sample 就能复现。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    base = base_date(a)
    specs = [("干粉灭火器", "MFZ/ABC4 4kg"), ("二氧化碳灭火器", "MT/3 3kg"), ("水基灭火器", "MSWJ/3 3L")]
    plan = [
        ("A区", 20, {2: "low", 7: "low", 11: "expired"}),
        ("B区", 15, {4: "low", 1: "overdue", 7: "overdue", 10: "overdue", 13: "incomplete"}),
        ("C区", 10, {3: "expired", 5: "overdue"}),
        ("D区", 5, {2: "overdue"}),
    ]
    sides = ["东侧楼梯口", "西侧通道", "电梯厅", "仓库门口", "办公区走廊", "配电室门口", "车间北门", "食堂入口"]

    rows, checks = [], []
    gi = 0
    for area, cnt, special in plan:
        letter = area[0]
        for i in range(cnt):
            gi += 1
            kind = special.get(i, "")
            typ, spec = specs[gi % 3]
            no = f"MFZ-{letter}-{i + 1:02d}"
            loc = f"{area}-{1 + i % 5}F {sides[i % len(sides)]}"
            if kind == "incomplete":
                loc = ""
            if kind in ("expired",):
                prod = add_years(base, -(11 + (gi % 2)))
            else:
                prod = add_years(base, -(2 + i % 4))
            if kind == "overdue":
                last = base - timedelta(days=90)
                cycle = 30
            elif area in ("A区", "B区"):
                last = base - timedelta(days=3 + (i * 3) % 18)
                cycle = 30
            else:
                last = base - timedelta(days=20 + (i * 5) % 40)
                cycle = 90
            pressure = "不足" if kind == "low" else "正常"
            expiry = add_years(base, 1 + i % 3)
            rows.append([no, typ, spec, area, loc, prod, last, cycle, pressure, expiry, ""])
            res = "不合格" if (area == "B区" and i == 4) else "合格"
            checks.append([no, last, res, "李建国" if i % 2 else "王芳"])

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "设施台账示例.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "设施台账示例.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "设施台账"
    ws["A1"] = "示例消防设施台账（编号、位置都是编的，只用来试 check / ledger）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["编号", "类型", "规格", "区域", "位置", "生产日期", "上次检查日", "检查周期(天)",
            "压力状态", "有效期至", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (6, 7, 10):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([14, 16, 18, 8, 24, 12, 12, 12, 10, 12, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("检查记录")
    for j, h in enumerate(["编号", "检查日期", "检查结果", "检查人"], 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, (no, dt, res, who) in enumerate(checks, 2):
        ws2.cell(i, 1, no)
        c = ws2.cell(i, 2, dt)
        c.number_format = "yyyy-mm-dd"
        ws2.cell(i, 3, res)
        ws2.cell(i, 4, who)
    for j, w in enumerate([14, 12, 10, 10], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))

    print(f"已存：{out}（两张表：设施台账 50 台、检查记录 {len(checks)} 条）")
    print("这份示例按 SKILL.md 的手算场景造的，跑 ledger 应该得到：")
    print("  1. 压力：不足 3 台、正常 47 台")
    print(f"  2. 生产日期 + 10 年到期需报废 2 台（表里写的 {add_years(base, -11)} 和 {add_years(base, -12)}）")
    print("  3. 检查超期 5 台：上次检查 90 天前、周期 30 天 → 逾期 60 天")
    print("  4. 数据不完整 1 台（缺位置）")
    print("  5. 更换/换药清单 5 台（压力不足 3 + 过期 2）× 120 元 = 预算 600 元")
    print("  6. A 区 20 台、异常 3 台 → 异常率 15%")
    print("  另：MFZ-B-05 最近一次检查结果「不合格」，会单独标出来。")
    print("\n接着跑：check（自检）　和　ledger 设施台账示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读台账、能写 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("日历 .ics 是手写的，只用标准库，不需要额外装包；本技能不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="fe.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("ledger", help="出台账 Excel、检查到期清单、检查提醒日历和更换预算")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--checks", help="单独的检查记录表（编号、检查日期、结果）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天），试数据时用")
    c.add_argument("--life-years", type=float, help="报废年限，默认 10 年（生产日期 + 年限）")
    c.add_argument("--soon", type=int, help="多少天内到期算「即将到期」并进日历，默认 30")
    c.add_argument("--cycle", type=float, help="表里没写检查周期时的默认天数，默认 30")
    c.add_argument("--price", type=float, help="换药/更换单价，默认 120 元")

    c = s.add_parser("check", help="自检：内置小例子断言计算正确，不用传文件")
    c = s.add_parser("sample", help="造一份 50 台设施 + 检查记录的示例表")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天算（默认今天）")

    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
