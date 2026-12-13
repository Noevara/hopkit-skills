"""考勤异常统计：读打卡表（工号、姓名、日期、上班打卡、下班打卡，或上1/下1/上2/下2 四列）
和可选的请假表（工号、日期、类型），按规则（上下班时间、迟到宽限、午休）算迟到、早退、缺卡、
旷工、加班、实际工时和出勤天数，按人按月汇总、按日汇总，出考勤统计 Excel 和异常清单。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, time, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 hk_route 从 ../_common 导入，根目录会指到 skills/；打包后它在 scripts/ 里。
# 这里把根目录改回本技能目录，find/list 才能读到自己的 references/routes.json。
_SKILL_DIR = Path(__file__).resolve().parent.parent
if not (hk.ROOT / "references" / "routes.json").is_file() \
        and (_SKILL_DIR / "references" / "routes.json").is_file():
    hk.ROOT = _SKILL_DIR

WEEKDAY_CN = ("一", "二", "三", "四", "五", "六", "日")

DEFAULT_START = "09:00"
DEFAULT_END = "18:00"
DEFAULT_LATE = 5
DEFAULT_BREAK = 60

MAX_DAYS = 800

ATT_ALIASES = {
    "emp": ("工号", "员工工号", "员工编号", "人员编号", "人员工号", "员工号", "考勤号", "编号", "员工代码"),
    "name": ("姓名", "员工姓名", "人员姓名", "名字", "员工"),
    "date": ("日期", "考勤日期", "打卡日期", "出勤日期", "当日", "上班日期", "日期时间"),
    "in1": ("上班打卡", "上班时间", "上班", "签到时间", "签到", "上班卡", "第一次上班",
            "上午上班", "上1", "上班1", "上班时间1", "上班打卡1"),
    "out1": ("下班打卡", "下班时间", "下班", "签退时间", "签退", "下班卡", "第一次下班",
             "上午下班", "下1", "下班1", "下班时间1", "下班打卡1"),
    "in2": ("上2", "上班2", "下午上班", "第二次上班", "上班打卡2", "上班时间2"),
    "out2": ("下2", "下班2", "下午下班", "第二次下班", "下班打卡2", "下班时间2"),
}
ATT_ORDER = ["emp", "name", "date", "in1", "out1", "in2", "out2"]
ATT_NAME = {"emp": "工号", "name": "姓名", "date": "日期", "in1": "上班打卡", "out1": "下班打卡",
            "in2": "上2", "out2": "下2"}

LEAVE_ALIASES = {
    "emp": ("工号", "员工工号", "员工编号", "人员编号", "人员工号", "员工号", "编号"),
    "name": ("姓名", "员工姓名", "人员姓名", "名字"),
    "date": ("日期", "请假日期", "开始日期", "当日", "休假日期"),
    "ltype": ("类型", "请假类型", "假期类型", "假别", "请假类别", "假种", "休假类型"),
    "note": ("备注", "说明", "原因"),
}
LEAVE_ORDER = ["emp", "name", "date", "ltype", "note"]

ROSTER_ALIASES = {
    "emp": ("工号", "员工工号", "员工编号", "人员编号", "人员工号", "员工号", "编号"),
    "name": ("姓名", "员工姓名", "人员姓名", "名字"),
    "dept": ("部门", "所属部门", "科室", "车间", "班组"),
}
ROSTER_ORDER = ["emp", "name", "dept"]

LEAVE_TYPES = {
    "事假", "病假", "年假", "调休", "补休", "婚假", "产假", "陪产假", "丧假", "公假",
    "工伤假", "哺乳假", "探亲假", "育儿假", "无薪假", "例假", "其他", "法定假", "休息",
}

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


def find_header(rows, aliases, order, min_roles):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        if not all(k in cols for k in min_roles):
            continue
        sc = len(cols) * 2
        sc += 4 * sum(1 for k in min_roles if k in cols)
        sc += 2 * (1 if "emp" in cols else 0) + 2 * (1 if "date" in cols else 0)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f):
    suffix = f.suffix.lower()
    if suffix == ".csv":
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
        out = []
        for name in wb.sheetnames:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


# ---------- 日期、时间、数字 ----------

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


def parse_time(v):
    """返回 0:00 起的分钟数；认不出返回 None"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.hour * 60 + v.minute
    if isinstance(v, time):
        return v.hour * 60 + v.minute
    if isinstance(v, date):
        return None
    if isinstance(v, (int, float)):
        x = float(v)
        if 0 <= x < 1:
            return int(round(x * 1440)) % 1440
        if x.is_integer() and 1 <= x <= 24:
            return int(x) * 60
        if x.is_integer() and 100 <= x <= 2400:
            h, mi = int(x) // 100, int(x) % 100
            if h <= 23 and mi <= 59:
                return h * 60 + mi
        return None
    s = str(v).strip()
    if not s:
        return None
    pm = any(k in s for k in ("下午", "晚上", "傍晚", "晚间", "夜里"))
    m = re.search(r"(?<!\d)(\d{1,2})\s*[:：]\s*(\d{1,2})(?:\s*[:：]\s*(\d{1,2}))?(?![0-9A-Za-z])", s)
    if m:
        h, mi = int(m.group(1)), int(m.group(2))
    else:
        m = re.search(r"(?<!\d)(\d{1,2})\s*[点时時]\s*(半|(\d{1,2})\s*分?)?", s)
        if not m:
            m = re.fullmatch(r"(\d{3,4})", s)
            if not m:
                return None
            x = int(m.group(1))
            h, mi = x // 100, x % 100
        else:
            h = int(m.group(1))
            mi = 30 if m.group(2) == "半" else int(m.group(3) or 0)
    if pm and h < 12:
        h += 12
    if h > 23 or mi > 59:
        return None
    return h * 60 + mi


def hm(mins):
    if mins is None:
        return ""
    return f"{mins // 60:02d}:{mins % 60:02d}"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def hours(mins):
    return None if mins is None else round(mins / 60.0, 2)


# ---------- 解析 ----------

def parse_att(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        emp = str(g("emp") or "").strip()
        name = str(g("name") or "").strip()
        rec = {"row": i + 1, "emp": emp, "name": name, "bad": []}
        raw_date = g("date")
        rec["date"] = parse_date(raw_date)
        rec["date_raw"] = "" if raw_date is None else str(raw_date).strip()
        if rec["date"] is None and rec["date_raw"]:
            rec["bad"].append(("date", rec["date_raw"]))
        for role in ("in1", "out1", "in2", "out2"):
            raw = g(role)
            rec[role] = parse_time(raw)
            rec[role + "_raw"] = "" if raw is None else str(raw).strip()
            if rec[role + "_raw"] and rec[role] is None:
                rec["bad"].append((role, rec[role + "_raw"]))
        ins = [rec[r] for r in ("in1", "in2") if rec[r] is not None]
        outs = [rec[r] for r in ("out1", "out2") if rec[r] is not None]
        rec["t_in"] = min(ins) if ins else None
        rec["t_out"] = max(outs) if outs else None
        out.append(rec)
    return out


def parse_leave(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "emp": str(g("emp") or "").strip(),
               "name": str(g("name") or "").strip(),
               "ltype": str(g("ltype") or "").strip(),
               "note": str(g("note") or "").strip(), "bad": []}
        raw_date = g("date")
        rec["date"] = parse_date(raw_date)
        rec["date_raw"] = "" if raw_date is None else str(raw_date).strip()
        if rec["date"] is None and rec["date_raw"]:
            rec["bad"].append(("date", rec["date_raw"]))
        out.append(rec)
    return out


def parse_roster(rows, hrow, cols):
    out = {}
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        emp = str(g("emp") or "").strip()
        if not emp:
            continue
        out[emp] = {"name": str(g("name") or "").strip(),
                    "dept": str(g("dept") or "").strip()}
    return out


# ---------- 选表 ----------

def score_att(cols):
    return (6 if "emp" in cols else 0) + (6 if "date" in cols else 0) \
        + (3 if "in1" in cols else 0) + (3 if "out1" in cols else 0) \
        + (1 if "in2" in cols else 0) + (1 if "out2" in cols else 0) \
        + (1 if "name" in cols else 0) + len(cols)


def pick_att(sheets, only=None):
    best = None
    for name, rows in sheets:
        if only and name != only:
            continue
        hrow, cols = find_header(rows, ATT_ALIASES, ATT_ORDER, ("emp", "date"))
        if hrow is None or not any(k in cols for k in ("in1", "out1", "in2", "out2")):
            continue
        sc = score_att(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def pick_leave(sheets, skip=()):
    best = None
    for name, rows in sheets:
        if name in skip:
            continue
        hrow, cols = find_header(rows, LEAVE_ALIASES, LEAVE_ORDER, ("emp", "date", "ltype"))
        if hrow is None:
            continue
        sc = len(cols) * 2 + 4
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def pick_roster(sheets, skip=()):
    best = None
    for name, rows in sheets:
        if name in skip:
            continue
        hrow, cols = find_header(rows, ROSTER_ALIASES, ROSTER_ORDER, ("emp", "name"))
        if hrow is None:
            continue
        sc = len(cols) * 2
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


# ---------- 计算 ----------

def add_days(start, end):
    d = start
    while d <= end:
        yield d
        d += timedelta(days=1)


def workdays_in(start, end, y, m):
    n = 0
    for d in add_days(start, end):
        if d.year == y and d.month == m and d.weekday() < 5:
            n += 1
    return n


def build_days(emps, punches, leaves, start, end, rules):
    by_key = {}
    for r in punches:
        if r["date"] is None or not r["emp"]:
            continue
        key = (r["emp"], r["date"])
        if key in by_key:
            continue
        by_key[key] = r
    leave_map = {}
    for r in leaves:
        if r["date"] is None or not r["emp"]:
            continue
        leave_map.setdefault((r["emp"], r["date"]), []).append(r["ltype"] or "未写类型")

    days = []
    for emp in emps:
        for d in add_days(start, end):
            key = (emp, d)
            p = by_key.get(key)
            lv = leave_map.get(key)
            rec = {"emp": emp, "date": d, "weekday": d.weekday(), "name": "",
                   "status": "", "late": 0, "early": 0, "ot": 0, "work": None,
                   "attendance": False, "leave": False, "absent": False,
                   "missing": False, "anom": [], "note": ""}
            t_in = p["t_in"] if p else None
            t_out = p["t_out"] if p else None
            has_time = t_in is not None or t_out is not None
            rec["t_in"], rec["t_out"] = t_in, t_out

            if d.weekday() >= 5:
                if has_time and t_in is not None and t_out is not None and t_out > t_in:
                    span = t_out - t_in
                    rec["ot"] = span - rules["brk"] if span > rules["brk"] else span
                    rec["status"] = "周末加班"
                    rec["note"] = f"周末上班 {hm(t_in)}-{hm(t_out)}，{rec['ot']} 分钟计入加班"
                elif lv:
                    rec["status"] = "周末（请假）"
                    rec["note"] = "；".join(lv)
                else:
                    rec["status"] = "周末"
                days.append(rec)
                continue

            if lv:
                rec["leave"] = True
                rec["status"] = "请假（" + "、".join(dict.fromkeys(lv)) + "）"
                if has_time:
                    rec["note"] = "请假当天仍有打卡，确认是半天假还是全天假"
                    rec["anom"].append(("请假有打卡", rec["note"], "确认半天/全天；半天假要在规则里单独约定"))
                days.append(rec)
                continue

            if p is None:
                rec["absent"] = True
                rec["status"] = "旷工"
                rec["anom"].append(("旷工", "当天没有打卡，也不是周末或请假", "确认是漏打卡还是请假没录入；漏打卡走补卡单"))
                days.append(rec)
                continue

            if not has_time:
                rec["absent"] = True
                rec["status"] = "旷工"
                rec["note"] = "这一行没有认得出的打卡时间"
                rec["anom"].append(("旷工", "这一行没有认得出的打卡时间，按无打卡处理", "先把打卡时间改成 09:00 这样，再重新跑"))
                days.append(rec)
                continue

            rec["attendance"] = True
            if t_in is not None and t_out is not None and t_out <= t_in:
                rec["status"] = "时间倒挂"
                rec["note"] = f"下班 {hm(t_out)} 不晚于上班 {hm(t_in)}"
                rec["anom"].append(("时间倒挂", rec["note"], "核对打卡时间；确实打错的补卡，别手改"))
                days.append(rec)
                continue

            late = early = 0
            if t_in is not None and t_in > rules["start"] + rules["late"]:
                late = t_in - rules["start"]
            if t_out is not None and t_out < rules["end"]:
                early = rules["end"] - t_out
            rec["late"], rec["early"] = late, early

            if t_in is None:
                rec["missing"] = True
                rec["status"] = "缺卡（缺上班卡）"
                rec["anom"].append(("缺卡", "只有下班卡，缺上班卡", "补上班卡或说明原因；当月缺卡过多按制度处理"))
                if early:
                    rec["anom"].append(("早退", f"下班 {hm(t_out)}，早 {early} 分钟", "确认是否请假或外出"))
            elif t_out is None:
                rec["missing"] = True
                rec["status"] = "缺卡（缺下班卡）"
                rec["anom"].append(("缺卡", "只有上班卡，缺下班卡", "补下班卡或说明原因；当月缺卡过多按制度处理"))
                if late:
                    rec["anom"].append(("迟到", f"上班 {hm(t_in)}，晚 {late} 分钟（规定 {hm(rules['start'])}，宽限 {rules['late']} 分钟）",
                                       "按考勤制度处理；经常迟到的单独谈"))
            else:
                if late and early:
                    rec["status"] = "迟到+早退"
                elif late:
                    rec["status"] = "迟到"
                elif early:
                    rec["status"] = "早退"
                else:
                    rec["status"] = "正常"
                rec["work"] = t_out - t_in - rules["brk"] if (t_out - t_in) > rules["brk"] else t_out - t_in
                if t_out > rules["end"]:
                    rec["ot"] = t_out - rules["end"]
                if late:
                    rec["anom"].append(("迟到", f"上班 {hm(t_in)}，晚 {late} 分钟（规定 {hm(rules['start'])}，宽限 {rules['late']} 分钟）",
                                       "按考勤制度处理；经常迟到的单独谈"))
                if early:
                    rec["anom"].append(("早退", f"下班 {hm(t_out)}，早 {early} 分钟（规定 {hm(rules['end'])}）",
                                       "确认是否请假或外出；没请假的按早退处理"))
            days.append(rec)
    return days


def summarize(days, emps, start, end, names):
    rows = []
    for emp in emps:
        mine = [d for d in days if d["emp"] == emp]
        months = sorted({(d["date"].year, d["date"].month) for d in mine})
        for y, m in months:
            sub = [d for d in mine if (d["date"].year, d["date"].month) == (y, m)]
            workdays = workdays_in(start, end, y, m)
            att = sum(1 for d in sub if d["attendance"])
            leave = sum(1 for d in sub if d["leave"])
            absent = sum(1 for d in sub if d["absent"])
            miss = sum(1 for d in sub if d["missing"])
            late_n = sum(1 for d in sub if d["late"])
            late_min = sum(d["late"] for d in sub)
            early_n = sum(1 for d in sub if d["early"])
            early_min = sum(d["early"] for d in sub)
            ot = sum(d["ot"] for d in sub)
            work = sum(d["work"] for d in sub if d["work"] is not None)
            anom = sum(len(d["anom"]) for d in sub)
            rows.append({
                "emp": emp, "name": names.get(emp, ""), "month": f"{y}-{m:02d}",
                "expect": workdays, "att": att, "leave": leave, "absent": absent,
                "miss": miss, "late_n": late_n, "late_min": late_min,
                "early_n": early_n, "early_min": early_min, "ot": ot,
                "work": work, "anom": anom,
            })
    return rows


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+%?", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def write_xlsx(out, days, people, start, end, rules, src):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    grey = PatternFill("solid", fgColor="EDEDED")

    wb = Workbook()
    ws = wb.active
    ws.title = "按人"
    ws["A1"] = f"考勤统计（{start.isoformat()} 至 {end.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"规则：上班 {hm(rules['start'])}、下班 {hm(rules['end'])}；迟到宽限 {rules['late']} 分钟；午休 {rules['brk']} 分钟；周六周日为休息日。",
        f"来源：{src}；共 {len(people)} 人、{len(days)} 个自然日记录（含周末）。",
        "出勤天数 = 工作日有打卡且非请假；请假天数、旷工天数按工作日算；周末打卡只计加班，不计出勤和工时。",
        "缺卡次数 = 只打了上班或只打下班的天数；上下班时间倒挂单独列在异常清单里。",
    ]
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["工号", "姓名", "部门", "月份", "应出勤天数", "出勤天数", "请假天数", "旷工天数",
            "缺卡次数", "迟到次数", "迟到分钟", "早退次数", "早退分钟", "加班分钟", "实际工时(小时)", "异常次数"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 4)
    for j, w in enumerate([10, 10, 12, 9, 11, 10, 10, 10, 9, 9, 10, 9, 10, 10, 13, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    for r, p in enumerate(people, hrow + 1):
        vals = [p["emp"], p["name"], p["dept"], p["month"], p["expect"], p["att"], p["leave"],
                p["absent"], p["miss"], p["late_n"], p["late_min"], p["early_n"],
                p["early_min"], p["ot"], hours(p["work"]), p["anom"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j == 15:
                c.number_format = "0.00"
            elif j in (5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 16):
                c.alignment = Alignment(horizontal="center")
        if p["absent"]:
            ws.cell(r, 8).fill = red
        if p["miss"]:
            ws.cell(r, 9).fill = yellow
        if p["late_min"] or p["early_min"]:
            ws.cell(r, 11).fill = yellow
    if not people:
        ws.cell(hrow + 1, 1, "—")

    sh = wb.create_sheet("按日")
    head2 = ["日期", "星期", "工号", "姓名", "部门", "上班打卡", "下班打卡", "状态",
             "迟到分钟", "早退分钟", "实际工时(小时)", "加班分钟", "说明"]
    for j, h in enumerate(head2, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "C2"
    for j, w in enumerate([11, 6, 10, 10, 12, 10, 10, 18, 9, 9, 13, 10, 36], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    day_by_key = {(d["emp"], d["date"]): d for d in days}
    for r, d in enumerate(days, 2):
        sh.cell(r, 1, d["date"]).number_format = "yyyy-mm-dd"
        sh.cell(r, 2, WEEKDAY_CN[d["weekday"]])
        sh.cell(r, 3, d["emp"])
        sh.cell(r, 4, d["name"])
        sh.cell(r, 5, d["dept"])
        p = day_by_key.get((d["emp"], d["date"]))
        # 打卡时间从原始记录里取不准的部分已在状态里说明，这里放整点时间
        sh.cell(r, 6, hm(d.get("t_in")) if d.get("t_in") is not None else "")
        sh.cell(r, 7, hm(d.get("t_out")) if d.get("t_out") is not None else "")
        sh.cell(r, 8, d["status"])
        sh.cell(r, 9, d["late"] or None)
        sh.cell(r, 10, d["early"] or None)
        c = sh.cell(r, 11, hours(d["work"]) if d["work"] is not None else None)
        c.number_format = "0.00"
        sh.cell(r, 12, d["ot"] or None)
        sh.cell(r, 13, d["note"])
        if d["absent"]:
            for j in (8, 13):
                sh.cell(r, j).fill = red
        elif d["missing"]:
            for j in (8, 13):
                sh.cell(r, j).fill = yellow
        elif d["status"] in ("周末", "周末（请假）"):
            for j in range(1, len(head2) + 1):
                sh.cell(r, j).fill = grey
        elif d["status"] == "周末加班":
            for j in (8, 12):
                sh.cell(r, j).fill = yellow
        elif d["late"] or d["early"]:
            for j in (9, 10):
                sh.cell(r, j).fill = yellow
    if not days:
        sh.cell(2, 1, "—")

    sh = wb.create_sheet("异常清单")
    head3 = ["序号", "日期", "工号", "姓名", "类型", "详情", "处理建议"]
    for j, h in enumerate(head3, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "C2"
    for j, w in enumerate([6, 11, 10, 10, 16, 48, 44], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    n = 0
    for d in days:
        for typ, detail, advice in d["anom"]:
            n += 1
            r = n + 1
            sh.cell(r, 1, n)
            sh.cell(r, 2, d["date"]).number_format = "yyyy-mm-dd"
            sh.cell(r, 3, d["emp"])
            sh.cell(r, 4, d["name"])
            sh.cell(r, 5, typ)
            sh.cell(r, 6, detail)
            sh.cell(r, 7, advice)
            if typ in ("旷工", "时间倒挂"):
                for j in range(1, 8):
                    sh.cell(r, j).fill = red
            elif typ in ("缺卡", "迟到", "早退"):
                for j in (5, 6):
                    sh.cell(r, j).fill = yellow
    if not n:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没有异常")

    wb.save(str(out))


# ---------- 数据检查 ----------

def validate(punches, leaves, roster, roster_src, names):
    prob = []

    def add(lv, row, who, what, fix):
        prob.append((lv, row, who, what, fix))

    seen = {}
    reported = set()
    no_roster = set()
    for r in punches:
        if r["emp"] and r["date"] is not None:
            seen.setdefault((r["emp"], r["date"]), []).append(r)

    for r in punches:
        who = r["emp"] or r["name"] or "（没写工号）"
        key = (r["emp"], r["date"])
        if r["date"] is not None and r["emp"] and len(seen.get(key, [])) > 1 and key not in reported:
            reported.add(key)
            rows = "、".join(str(x["row"]) for x in seen[key])
            add("✘", r["row"], who, f"{fmt_d(r['date'])} 重复打卡（第 {rows} 行）",
                "同一人同一天只留一行；两段班用上1/下1/上2/下2 四列，别拆成两行")
        if not r["emp"]:
            add("✘", r["row"], who, "缺工号", "每一行都要有工号：按人汇总、对请假都靠它")
        if not r["date_raw"]:
            add("✘", r["row"], who, "缺日期", "每一行都要有日期，写 2026-11-03 这样")
        for role, raw in r["bad"]:
            if role == "date":
                add("✘", r["row"], who, f"日期认不出：{raw}",
                    "改成 2026-11-03（或 2026/11/3、2026年11月3日、20261103）；只写「11月3日」认不出，要带年份")
            else:
                add("✘", r["row"], who, f"「{ATT_NAME[role]}」时间认不出：{raw}",
                    "改成 09:00、18:30 这样；24 小时制，别写「9点半以后」「下班」这种文字")
        if r["t_in"] is not None and r["t_out"] is not None:
            if r["t_out"] < r["t_in"]:
                add("✘", r["row"], who, f"下班 {hm(r['t_out'])} 早于上班 {hm(r['t_in'])}",
                    "核对打卡时间：多半是上/下班填反了，或者把次日凌晨打成了当天")
            elif r["t_out"] == r["t_in"]:
                add("⚠", r["row"], who, f"上班和下班都是 {hm(r['t_in'])}",
                    "确认只打了一次卡还是复制错了；这行会按 0 工时算")
        if r["date"] is not None and r["emp"] and roster_src != "打卡表推导" \
                and r["emp"] not in roster and r["emp"] not in no_roster:
            no_roster.add(r["emp"])
            add("✘", r["row"], who, f"工号「{r['emp']}」不在人员表",
                "核对工号是不是录错、是不是离职人员；不在人员表的要补进人员表或从打卡表删掉")
        if r["date"] is not None and r["date"].weekday() >= 5 \
                and r["t_in"] is not None and r["t_out"] is not None:
            add("·", r["row"], who, f"{fmt_d(r['date'])} 是周末，有完整打卡",
                "周末不计出勤，工时会算进加班；确认是不是值班或调休上班")
        if r["date"] is not None and r["emp"] and roster.get(r["emp"]) and r["name"] \
                and roster[r["emp"]]["name"] and r["name"] != roster[r["emp"]]["name"]:
            add("⚠", r["row"], who, f"姓名「{r['name']}」和人员表「{roster[r['emp']]['name']}」不一致",
                "以人员表为准改过来，不然按人汇总会出现两个名字")

    lv_seen = {}
    for r in leaves:
        who = r["emp"] or r["name"] or "（没写工号）"
        if not r["emp"]:
            add("✘", r["row"], who, "请假记录缺工号", "补上工号，不然抵扣不到任何人的旷工")
        if not r["date_raw"]:
            add("⚠", r["row"], who, "请假记录缺日期", "补上日期；请假不写日期就没法抵扣")
        for role, raw in r["bad"]:
            if role == "date":
                add("✘", r["row"], who, f"请假日期认不出：{raw}",
                    "改成 2026-11-03 这样；只写「11月3日」认不出，要带年份")
        if r["ltype"] and r["ltype"] not in LEAVE_TYPES:
            add("⚠", r["row"], who, f"请假类型「{r['ltype']}」认不出",
                "写成：事假、病假、年假、调休、补休、婚假、产假、丧假、公假、工伤假、其他")
        if r["date"] is not None and r["emp"]:
            lv_seen.setdefault((r["emp"], r["date"]), []).append(r)
            if roster_src != "打卡表推导" and r["emp"] not in roster:
                add("✘", r["row"], who, f"请假记录的工号「{r['emp']}」不在人员表",
                    "核对工号；不在人员表的请假抵扣不到人，旷工会多算")
    for (emp, d), rs in lv_seen.items():
        if len(rs) > 1:
            rows = "、".join(str(x["row"]) for x in rs)
            add("⚠", rs[0]["row"], emp, f"{fmt_d(d)} 有 {len(rs)} 条请假记录（第 {rows} 行）",
                "同一天请两种假就写一条、类型用「、」分开，别拆成多行")

    if roster_src != "打卡表推导":
        active = {r["emp"] for r in punches if r["emp"] and r["date"] is not None} \
            | {r["emp"] for r in leaves if r["emp"] and r["date"] is not None}
        for emp, info in roster.items():
            if emp and emp not in active:
                add("⚠", 0, f"{emp} {info['name']}".strip(),
                    "人员表里有，但统计期间一条打卡、一条请假都没有",
                    "确认是不是新入职、离职或整月请假；不在本期的从人员表里去掉，否则会整天算旷工")

    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[1]))
    return prob


# ---------- 命令 ----------

def rules_from(a):
    start = parse_time(a.start)
    end = parse_time(a.end)
    if start is None:
        raise hk.UserError("--start 要写成 09:00 这样")
    if end is None:
        raise hk.UserError("--end 要写成 18:00 这样")
    if end <= start:
        raise hk.UserError("--end 要晚于 --start")
    if a.late < 0:
        raise hk.UserError("--late 不能是负数")
    if a.brk < 0:
        raise hk.UserError("--break 不能是负数")
    if end - start <= a.brk:
        raise hk.UserError("上班到下班的时间不够扣午休：检查 --start、--end、--break")
    return {"start": start, "end": end, "late": a.late, "brk": a.brk}


def load(a, need_people=True):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f)
    pick = pick_att(sheets, getattr(a, "sheet", None))
    if pick is None:
        if getattr(a, "sheet", None):
            raise hk.UserError(f"没有叫「{a.sheet}」的表；这个文件里有："
                               + "、".join(n for n, _ in sheets))
        raise hk.UserError("没认出打卡表：表头至少要有 工号、日期，以及上班打卡/下班打卡"
                           "（或上1/下1/上2/下2）中的至少一列")
    _, sheet, rows, hrow, cols = pick
    if "emp" not in cols:
        raise hk.UserError("没认出「工号」列：表头写 工号 / 员工编号 / 人员编号")
    if "date" not in cols:
        raise hk.UserError("没认出「日期」列：表头写 日期 / 考勤日期 / 打卡日期")
    if not any(k in cols for k in ("in1", "out1", "in2", "out2")):
        raise hk.UserError("没认出打卡时间列：表头写 上班打卡、下班打卡，或上1/下1/上2/下2")
    punches = parse_att(rows, hrow, cols)
    if not punches:
        raise hk.UserError("表头认出来了，但一行打卡也没读到：检查是不是从表头下面就开始空着")

    leave_src, leaves = "", []
    if getattr(a, "leave", None):
        lf = hk.need_file(a.leave, ".xlsx", ".xlsm", ".csv", ".xls")
        lp = pick_leave(open_book(lf))
        if lp is None:
            raise hk.UserError("--leave 这个文件里没认出请假表：表头要有 工号、日期、类型")
        _, lname, lrows, lhrow, lcols = lp
        leaves = parse_leave(lrows, lhrow, lcols)
        leave_src = f"{lf.name} · {lname}"
    else:
        lp = pick_leave(sheets, skip=(sheet,))
        if lp is not None:
            _, lname, lrows, lhrow, lcols = lp
            leaves = parse_leave(lrows, lhrow, lcols)
            leave_src = f"{f.name} · {lname}"

    roster_src = "打卡表推导"
    roster = {}
    if getattr(a, "roster", None):
        rf = hk.need_file(a.roster, ".xlsx", ".xlsm", ".csv", ".xls")
        rp = pick_roster(open_book(rf))
        if rp is None:
            raise hk.UserError("--roster 这个文件里没认出人员表：表头要有 工号、姓名，部门可选")
        _, rname, rrows, rhrow, rcols = rp
        roster = parse_roster(rrows, rhrow, rcols)
        roster_src = f"{rf.name} · {rname}"
    else:
        rp = pick_roster(sheets, skip=(sheet,) + ((lname,) if leave_src.startswith(f.name) else ()))
        if rp is not None:
            _, rname, rrows, rhrow, rcols = rp
            roster = parse_roster(rrows, rhrow, rcols)
            roster_src = f"{f.name} · {rname}"

    names = {}
    for r in punches:
        if r["emp"] and r["name"] and r["emp"] not in names:
            names[r["emp"]] = r["name"]
    for r in leaves:
        if r["emp"] and r["name"] and r["emp"] not in names:
            names[r["emp"]] = r["name"]
    for emp, info in roster.items():
        if info["name"]:
            names[emp] = info["name"]

    if not need_people:
        return f, sheet, cols, punches, leaves, roster, roster_src, names, leave_src

    dates = [r["date"] for r in punches if r["date"] is not None] + \
            [r["date"] for r in leaves if r["date"] is not None]
    if not dates:
        raise hk.UserError("一行日期也没认出来：把日期改成 2026-11-03 这样再跑")
    start, end = min(dates), max(dates)
    if (end - start).days + 1 > MAX_DAYS:
        raise hk.UserError(f"日期跨度 {((end - start).days + 1)} 天，太长了："
                           "确认日期列没认错（是不是把 2026 认成了别的年份）")
    emps = sorted(set(roster) | {r["emp"] for r in punches if r["emp"]} |
                  {r["emp"] for r in leaves if r["emp"]})
    return (f, sheet, cols, punches, leaves, roster, roster_src, names, leave_src,
            start, end, emps)


def finish_load(a):
    f, sheet, cols, punches, leaves, roster, roster_src, names, leave_src, start, end, emps = load(a)
    rules = rules_from(a)
    days = build_days(emps, punches, leaves, start, end, rules)
    for d in days:
        info = roster.get(d["emp"], {})
        d["name"] = names.get(d["emp"], "")
        d["dept"] = info.get("dept", "")
    people = summarize(days, emps, start, end, names)
    for p in people:
        p["dept"] = roster.get(p["emp"], {}).get("dept", "")
    prob = validate(punches, leaves, roster, roster_src, names)
    return f, sheet, cols, punches, leaves, roster, roster_src, names, leave_src, \
        start, end, emps, rules, days, people, prob


def cmd_report(a):
    (f, sheet, cols, punches, leaves, roster, roster_src, names, leave_src,
     start, end, emps, rules, days, people, prob) = finish_load(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "考勤统计.xlsx")
    src = f"{f.name}（工作表「{sheet}」）" + (f"，请假来自 {leave_src}" if leave_src else "，没有请假表") \
        + (f"，人员表 {roster_src}" if roster_src != "打卡表推导" else "，人员表按打卡记录推导")
    write_xlsx(xls, days, people, start, end, rules, src)

    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    att = sum(p["att"] for p in people)
    leave = sum(p["leave"] for p in people)
    absent = sum(p["absent"] for p in people)
    miss = sum(p["miss"] for p in people)
    ot = sum(p["ot"] for p in people)
    late_min = sum(p["late_min"] for p in people)
    early_min = sum(p["early_min"] for p in people)
    work = sum(p["work"] for p in people)

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(punches)} 行打卡")
    print(f"  请假表：{leave_src}" if leave_src else "  请假表：没有")
    print(f"  人员表：{roster_src}" if roster_src != "打卡表推导" else "  人员表：没有，按打卡记录推导")
    print(f"期间 {start.isoformat()} 至 {end.isoformat()}　人数 {len(emps)}　"
          f"工作日 {sum(1 for d in add_days(start, end) if d.weekday() < 5)} 天")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ATT_NAME[r] for r in ATT_ORDER if r in cols))

    print(f"\n一、出勤概况（合计）")
    print(f"  出勤 {att} 人日、请假 {leave} 人日、旷工 {absent} 人日、缺卡 {miss} 次")
    print(f"  迟到 {sum(p['late_n'] for p in people)} 次 {late_min} 分钟；"
          f"早退 {sum(p['early_n'] for p in people)} 次 {early_min} 分钟；"
          f"加班 {ot} 分钟（{ot / 60:.1f} 小时）；实际工时 {work / 60:.1f} 小时")

    rows = [[p["emp"], p["name"][:8], p["month"], p["expect"], p["att"], p["leave"], p["absent"],
             p["miss"], p["late_n"], p["late_min"], p["early_n"], p["early_min"], p["ot"],
             hours(p["work"]), p["anom"]] for p in people[:15]]
    if rows:
        print(f"\n二、按人（前 {len(rows)} 人）")
        print_table(["工号", "姓名", "月份", "应出勤", "出勤", "请假", "旷工", "缺卡",
                     "迟到次", "迟到分", "早退次", "早退分", "加班分", "工时", "异常"], rows)
        if len(people) > 15:
            print(f"  （还有 {len(people) - 15} 人，见「按人」表）")

    by_type = {}
    for d in days:
        for typ, _, _ in d["anom"]:
            by_type[typ] = by_type.get(typ, 0) + 1
    print(f"\n三、异常构成（{sum(by_type.values())} 条）")
    if by_type:
        for typ, n in sorted(by_type.items(), key=lambda x: -x[1]):
            print(f"  {typ} {n} 条")
    else:
        print("  没有异常。")

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条" + ("（先跑 check 看怎么改）" if bad else ""))
    print("\n已生成：")
    print(f"  {xls}")
    print("    3 张表：按人（按人按月汇总）、按日（每人每天的状态、迟到早退、工时、加班）、"
          "异常清单（迟到、早退、缺卡、旷工、时间倒挂，带处理建议）")
    return 0


def cmd_check(a):
    (f, sheet, cols, punches, leaves, roster, roster_src, names, leave_src,
     start, end, emps, rules, days, people, prob) = finish_load(a)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"考勤数据检查：{f.name}（工作表「{sheet}」）　{len(punches)} 行打卡　"
          f"期间 {start.isoformat()} 至 {end.isoformat()}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ATT_NAME[r] for r in ATT_ORDER if r in cols))
    for role in ("emp", "date"):
        if role not in cols:
            print(f"  ✘ 缺列：{ATT_NAME[role]}")
    if not leave_src:
        print("  ⚠ 没有请假表：请假的人会被算成旷工（可以在同一个文件里加一张：工号、日期、类型）")
    if roster_src == "打卡表推导":
        print("  ⚠ 没有人员表：工号打错、离职人员查不出来（加一张：工号、姓名、部门）")
    print()

    def dump(items, tag, head):
        if not items:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items)}）")
        for i, (lv, rn, who, what, fix) in enumerate(items, 1):
            pos = f"第 {rn} 行" if rn else "人员表"
            print(f"  {i}. {who}（{pos}）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话出勤、旷工和加班都会算错")
    print()
    dump(warn, "⚠", "留意：类型、姓名或人员对不上")
    print()
    dump(info, "·", "看情况：提前知道总比月底被追问好")
    print(f"\n合计：{len(punches)} 行打卡、{len(leaves)} 条请假，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 report；不然考勤统计和异常清单都不可信。")
    else:
        print("✘ 没有；可以跑 report 出考勤统计和异常清单。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    d0 = date(2026, 11, 2)
    days = [d0 + timedelta(days=i) for i in range(12)]  # 11-02 .. 11-13
    weekdays = [d for d in days if d.weekday() < 5]

    people = [
        ("E001", "王芳", "生产部"), ("E002", "李强", "生产部"), ("E003", "张敏", "生产部"),
        ("E004", "刘洋", "质检部"), ("E005", "陈静", "质检部"), ("E006", "赵磊", "仓储部"),
        ("E007", "孙悦", "仓储部"), ("E008", "周涛", "行政部"),
    ]

    def normal(emp, name, day):
        return [emp, name, day, "09:00", "18:00"]

    rows = []
    for emp, name, dept in people[:3]:
        for d in weekdays:
            rows.append(normal(emp, name, d))
    for emp, name, dept in people[3:]:
        for d in weekdays:
            rows.append(normal(emp, name, d))

    def patch(emp, day, col, val):
        for r in rows:
            if r[0] == emp and r[2] == day:
                r[col] = val
                return
        raise AssertionError((emp, day))

    # E001：迟到 12 分钟、早退 30 分钟、两次加班、11-06 病假（请假在另一张表）
    patch("E001", date(2026, 11, 3), 3, "09:12")
    patch("E001", date(2026, 11, 4), 4, "19:30")
    patch("E001", date(2026, 11, 10), 4, "17:30")
    patch("E001", date(2026, 11, 12), 4, "18:20")
    rows = [r for r in rows if not (r[0] == "E001" and r[2] == date(2026, 11, 6))]
    # E002：11-04 重复一行；11-11 迟到 30 分钟
    patch("E002", date(2026, 11, 11), 3, "09:30")
    rows.append(["E002", "李强", date(2026, 11, 4), "08:58", "18:05"])
    # E003：11-03 只打上班卡；11-05 日期写成「11月5日」（认不出）
    patch("E003", date(2026, 11, 3), 4, None)
    patch("E003", date(2026, 11, 5), 2, "11月5日")
    # E004：11-05 下班 08:30 早于上班 09:00；11-10 只打下班卡
    patch("E004", date(2026, 11, 5), 4, "08:30")
    patch("E004", date(2026, 11, 10), 3, None)
    # E005：11-03、11-09 旷工
    rows = [r for r in rows if not (r[0] == "E005" and r[2] in (date(2026, 11, 3), date(2026, 11, 9)))]
    # E006：两次加班；11-04 上班卡写成「09:0O」（字母 O，认不出）
    patch("E006", date(2026, 11, 2), 4, "21:00")
    patch("E006", date(2026, 11, 3), 4, "20:00")
    patch("E006", date(2026, 11, 4), 3, "09:0O")
    # E007：周六 11-07 加班 4 小时
    rows.append(["E007", "孙悦", date(2026, 11, 7), "09:00", "13:00"])
    # E008：11-09、11-10 年假（请假表），11-06 类型写「私事」（认不出）
    rows = [r for r in rows if not (r[0] == "E008" and r[2] in (date(2026, 11, 6), date(2026, 11, 9), date(2026, 11, 10)))]
    # E009：不在人员表
    rows.append(["E009", "吴迪", date(2026, 11, 3), "09:00", "18:00"])
    rows.append(["E009", "吴迪", date(2026, 11, 4), "09:00", "18:00"])

    rows.sort(key=lambda r: (str(r[0]), r[2] if isinstance(r[2], date) else date(2026, 11, 30)))

    leaves = [
        ["E001", "王芳", date(2026, 11, 6), "病假", "发烧"],
        ["E008", "周涛", date(2026, 11, 6), "私事", "家里有事"],
        ["E008", "周涛", date(2026, 11, 9), "年假", ""],
        ["E008", "周涛", date(2026, 11, 10), "年假", ""],
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "考勤打卡.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "考勤打卡.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "打卡记录"
    ws["A1"] = "示例打卡表（工号、姓名、日期都是编的，只用来试 check / report）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["工号", "姓名", "日期", "上班打卡", "下班打卡"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 3 and isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([10, 10, 12, 12, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("请假")
    for j, h in enumerate(["工号", "姓名", "日期", "类型", "备注"], 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, (emp, name, d, typ, note) in enumerate(leaves, 2):
        ws2.cell(i, 1, emp)
        ws2.cell(i, 2, name)
        c = ws2.cell(i, 3, d)
        c.number_format = "yyyy-mm-dd"
        ws2.cell(i, 4, typ)
        ws2.cell(i, 5, note)
    for j, w in enumerate([10, 10, 12, 10, 20], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("人员")
    for j, h in enumerate(["工号", "姓名", "部门"], 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, (emp, name, dept) in enumerate(people, 2):
        ws3.cell(i, 1, emp)
        ws3.cell(i, 2, name)
        ws3.cell(i, 3, dept)
    for j, w in enumerate([10, 10, 12], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))

    print(f"已存：{out}（三张表：打卡记录、请假、人员）")
    print(f"期间 2026-11-02 至 2026-11-13，{len(rows)} 行打卡，故意留了 6 处问题：")
    print("  1. E003 11-05：日期写成「11月5日」，没年份，认不出")
    print("  2. E006 11-04：上班打卡写成「09:0O」（字母 O），时间格式错")
    print("  3. E002 11-04：同一人同一天有两行（重复打卡）")
    print("  4. E009 吴迪：打卡表里有，人员表里没有")
    print("  5. E004 11-05：下班 08:30 早于上班 09:00（时间倒挂）")
    print("  6. E008 11-06：请假类型写成「私事」，认不出")
    print("  另：E005 11-03/11-09 旷工；E003 11-03、E004 11-10、E006 11-04 缺卡；"
          "E001 迟到 12 分钟、早退 30 分钟、加班 110 分钟；E007 周六加班 4 小时（算 180 分钟）。")
    print("\n接着跑：check 考勤打卡.xlsx　和　report 考勤打卡.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读打卡表、能写考勤统计 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("本技能只用标准库和 openpyxl；不读 Word、不联网、不用 Key。")
    print("这个技能在本机运行：不联网、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ac.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c, people=False):
        c.add_argument("--sheet", help="打卡表在第几张工作表（默认自动认）")
        c.add_argument("--leave", help="单独的请假表文件（工号、日期、类型）")
        c.add_argument("--roster", help="单独的人员表文件（工号、姓名、部门）")
        c.add_argument("--start", default=DEFAULT_START, help=f"上班时间，默认 {DEFAULT_START}")
        c.add_argument("--end", default=DEFAULT_END, help=f"下班时间，默认 {DEFAULT_END}")
        c.add_argument("--late", type=int, default=DEFAULT_LATE, help=f"迟到宽限分钟，默认 {DEFAULT_LATE}")
        c.add_argument("--break", dest="brk", type=int, default=DEFAULT_BREAK,
                       help=f"午休分钟，默认 {DEFAULT_BREAK}")
        if people:
            c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("report", help="出考勤统计 Excel（按人、按日、异常清单）")
    c.add_argument("file")
    common(c, people=True)
    c = s.add_parser("check", help="数据检查：日期、时间、重复行、工号、倒挂、请假类型")
    c.add_argument("file")
    common(c)
    c = s.add_parser("sample", help="造一份打卡 + 请假 + 人员的示例表，故意留 6 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
