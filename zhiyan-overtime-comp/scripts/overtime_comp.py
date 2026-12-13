"""加班调休台账：读加班记录（工号、姓名、部门、日期、类型、开始时间、结束时间、时长、审批状态）
和调休使用记录（工号、调休日期、调休时长、对应加班单号），算每人的累计加班小时、折算可调休小时、
已调休小时、当前余额、已过期小时；按类型折算（工作日 1.5、休息日 2、节假日 3 倍，可配），
按有效期（默认 180 天）逐笔先进先出冲抵、过期清零；查超 12 小时、待审批/驳回、调休超余额、
同一加班单重复冲抵、调休早于加班。出加班台账、调休余额表、到期提醒三个 Excel。
全部在本机算，不联网、不调模型、不上传数据。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, time, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("加班调休台账只按表里的记录算：加班要审批通过才计入调休额度，折算倍数和有效期按单位制度，"
            "调休以实际休假记录为准；余额是账面数，和考勤、请假单还要对一遍。")

VALID_DAYS = 180          # 调休有效期（天）
WARN_DAYS = 30            # 到期前几天提醒
MAX_DAILY = Decimal("12")  # 单日加班上限（小时）
CENT = Decimal("0.01")

KIND_NAME = {"workday": "工作日", "rest": "休息日", "holiday": "节假日"}
DEFAULT_MULT = {"工作日": Decimal("1.5"), "休息日": Decimal("2"), "节假日": Decimal("3")}

# ---------- 表头 ----------

OT_ALIASES = {
    "id": ("单号", "加班单号", "申请单号", "加班申请单号", "单据号", "编号", "单号编号"),
    "emp": ("工号", "员工号", "员工编号", "职工号", "人员编号", "员工工号", "人员工号"),
    "name": ("姓名", "员工姓名", "人员姓名", "名字"),
    "dept": ("部门", "所属部门", "科室", "部门名称", "班组"),
    "date": ("日期", "加班日期", "考勤日期", "发生日期", "申请日期"),
    "kind": ("类型", "加班类型", "日期类型", "假日类型", "加班类别", "班次类型"),
    "start": ("开始时间", "起始时间", "开始", "加班开始", "起", "上班时间"),
    "end": ("结束时间", "截止时间", "结束", "加班结束", "止", "下班时间"),
    "hours": ("时长", "加班时长", "小时数", "加班小时", "时长小时", "小时", "工时", "时长（小时）"),
    "status": ("审批状态", "状态", "审批", "审核状态", "审批结果", "审批情况"),
    "note": ("备注", "说明"),
}
OT_ORDER = ["id", "emp", "name", "dept", "date", "kind", "start", "end", "hours", "status", "note"]
OT_NAME = {"id": "单号", "emp": "工号", "name": "姓名", "dept": "部门", "date": "日期",
           "kind": "类型", "start": "开始时间", "end": "结束时间", "hours": "时长",
           "status": "审批状态", "note": "备注"}

USE_ALIASES = {
    "emp": ("工号", "员工号", "员工编号", "职工号", "人员编号", "人员工号"),
    "name": ("姓名", "员工姓名", "人员姓名"),
    "date": ("调休日期", "日期", "休假日期", "使用日期", "调休时间", "请假日期"),
    "hours": ("调休时长", "时长", "小时数", "调休小时", "时长小时", "小时", "调休（小时）"),
    "ot": ("对应加班单号", "加班单号", "关联加班单号", "加班申请单号", "对应加班单", "原加班单号", "单号"),
    "note": ("备注", "说明"),
}
USE_ORDER = ["emp", "name", "date", "hours", "ot", "note"]
USE_NAME = {"emp": "工号", "name": "姓名", "date": "调休日期", "hours": "调休时长",
            "ot": "对应加班单号", "note": "备注"}

KIND_HOLIDAY = ("节假日", "法定节假日", "法定假日", "假日", "节日", "春节", "国庆", "元旦", "中秋", "清明", "端午")
KIND_REST = ("休息日", "周末", "双休日", "公休", "周六", "周日", "非工作日", "休班")
KIND_WORK = ("工作日", "平日", "平时", "正常工作日", "工作日加班")

ST_OK = ("已审批", "审批通过", "已批准", "通过", "已审核", "审批完成", "已完成", "同意", "已同意")
ST_PENDING = ("待审批", "审批中", "待审核", "未审批", "待批", "已提交", "提交", "待处理")
ST_REJECT = ("驳回", "已驳回", "不通过", "未通过", "拒绝", "退回", "审批未过")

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


def score_ot(cols):
    if "date" not in cols:
        return -1
    if not any(k in cols for k in ("hours", "start", "end")):
        return -1
    return (len(cols) + (3 if "emp" in cols or "name" in cols else 0)
            + (2 if "status" in cols else 0) + (2 if "kind" in cols else 0))


def score_use(cols):
    if "date" not in cols or "hours" not in cols:
        return -1
    return len(cols) + (3 if "emp" in cols or "name" in cols else 0)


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
            raise hk.UserError(f"{f.name} 里没找到{what}：表头至少要有「日期」和「时长」（或开始、结束时间）"
                               "（调休表要有「调休日期」和「调休时长」）")
        pick = best[1]
    name, rows = pick
    hrow, cols, _ = find_header(rows, aliases, order, scorer)
    if hrow is None:
        raise hk.UserError(f"{f.name}「{name}」里没找到表头，表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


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
    """认 18:00、18：00、1800、18.30、18时30分、Excel 时间（0.75）"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.time().replace(second=0, microsecond=0)
    if isinstance(v, time):
        return v.replace(second=0, microsecond=0)
    if isinstance(v, (int, float)):
        x = float(v)
        if 0 <= x < 1:
            mins = int(round(x * 1440)) % 1440
            return time(mins // 60, mins % 60)
        if 0 < x < 24 and abs(x - round(x)) > 1e-9:
            h = int(x)
            return time(h, int(round((x - h) * 60)) % 60)
        n = int(round(x))
        if 0 <= n <= 2359:
            h, mi = n // 100, n % 100
            if h < 24 and mi < 60:
                return time(h, mi)
        return None
    s = str(v).strip()
    if not s:
        return None
    m = re.search(r"(\d{1,2})\s*[:：时点\.]\s*(\d{1,2})", s)
    if m:
        h, mi = int(m.group(1)), int(m.group(2))
        if h < 24 and mi < 60:
            return time(h, mi)
    m = re.search(r"(\d{1,2})\s*[:：时点]", s)
    if m and int(m.group(1)) < 24:
        return time(int(m.group(1)), 0)
    m = re.fullmatch(r"(\d{3,4})", s)
    if m:
        n = int(m.group(1))
        h, mi = n // 100, n % 100
        if h < 24 and mi < 60:
            return time(h, mi)
    return None


def to_dec(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip()
    for ch in ("小时", "钟头", "个", "h", "H", "hr", "HR", "hrs", "￥", "¥", "元", "RMB", "rmb",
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


def hours(x):
    return "—" if x is None else f"{x:,.2f}"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def fmt_t(t):
    return "" if t is None else f"{t.hour:02d}:{t.minute:02d}"


def kind_of(text):
    t = norm(text)
    if not t:
        return None
    if any(k in t for k in KIND_HOLIDAY):
        return "holiday"
    if any(k in t for k in KIND_REST):
        return "rest"
    if any(k in t for k in KIND_WORK):
        return "workday"
    return None


def status_of(text):
    t = norm(text)
    if not t:
        return None
    if t in ST_OK or any(k in t for k in ST_OK):
        return "ok"
    if t in ST_REJECT or any(k in t for k in ST_REJECT):
        return "reject"
    if t in ST_PENDING or any(k in t for k in ST_PENDING):
        return "pending"
    return None


def span_hours(start, end):
    """结束 − 开始（小时）；结束早于开始按跨零点算次日，相等返回 None"""
    a = start.hour * 60 + start.minute
    b = end.hour * 60 + end.minute
    if b > a:
        return q(Decimal(b - a) / Decimal(60)), False
    if b < a:
        return q(Decimal(24 * 60 - a + b) / Decimal(60)), True
    return None, False


# ---------- 解析 ----------

def parse_ot(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(g("name") or g("emp") or g("id") or g("date") or "").strip()
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        out.append({
            "row": i + 1,
            "id": str(g("id") or "").strip(),
            "emp": str(g("emp") or "").strip(),
            "name": str(g("name") or "").strip(),
            "dept": str(g("dept") or "").strip(),
            "date": parse_date(g("date")),
            "raw_date": g("date"),
            "k_raw": g("kind"),
            "start": parse_time(g("start")),
            "end": parse_time(g("end")),
            "raw_start": g("start"),
            "raw_end": g("end"),
            "h_raw": to_dec(g("hours")),
            "raw_h": g("hours"),
            "s_raw": g("status"),
            "note": str(g("note") or "").strip(),
        })
    return out


def parse_use(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(g("name") or g("emp") or g("date") or "").strip()
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        out.append({
            "row": i + 1,
            "emp": str(g("emp") or "").strip(),
            "name": str(g("name") or "").strip(),
            "date": parse_date(g("date")),
            "raw_date": g("date"),
            "h_raw": to_dec(g("hours")),
            "raw_h": g("hours"),
            "ot": str(g("ot") or "").strip(),
            "note": str(g("note") or "").strip(),
        })
    return out


# ---------- 计算 ----------

def analyze(ots, usages, today, valid_days=VALID_DAYS, warn_days=WARN_DAYS, mult=None):
    mult = mult or dict(DEFAULT_MULT)
    rows = [dict(o) for o in ots]
    us = [dict(u) for u in usages]
    problems = []

    def add(lv, who, row, what, fix, src="加班"):
        problems.append({"lv": lv, "who": who, "row": row, "what": what, "fix": fix, "src": src})

    # 1. 逐笔核加班记录：时长、类型、审批
    seen_id = {}
    for n, e in enumerate(rows, 1):
        e["who"] = e["name"] or e["emp"] or "加班记录"
        if not e["id"]:
            e["id"] = f"OT{n:03d}"
            e["auto_id"] = True
        else:
            e["auto_id"] = False
        if e["id"] in seen_id:
            add("⚠", e["who"], e["row"],
                f"加班单号「{e['id']}」和第 {seen_id[e['id']]} 行重复",
                "一张加班单一行：单号重了，调休冲抵时分不清是冲哪一笔；改成唯一编号")
        else:
            seen_id[e["id"]] = e["row"]

        e["counted"] = False
        e["used"] = Decimal("0")
        e["quota"] = Decimal("0")
        e["rem"] = Decimal("0")
        e["expiry"] = None
        e["mult"] = None
        e["hours"] = None
        e["computed"] = None
        e["cross"] = False
        e["kind"] = kind_of(e["k_raw"])
        e["status"] = status_of(e["s_raw"])

        if e["date"] is None:
            add("✘", e["who"], e["row"],
                f"日期认不出：{e['raw_date'] if e['raw_date'] is not None else '（空）'}",
                "改成 2026-12-05、2026/12/5、2026年12月5日、20261205 或 Excel 日期；"
                "日期用来算有效期和先进先出，不能空着")

        given = e["h_raw"]
        if given is not None:
            e["hours"] = q(given)
        if e["start"] is not None and e["end"] is not None:
            calc, cross = span_hours(e["start"], e["end"])
            e["computed"], e["cross"] = calc, cross
            if e["hours"] is None and calc is not None:
                e["hours"] = calc
            if calc is not None and cross:
                add("⚠", e["who"], e["row"],
                    f"结束时间 {fmt_t(e['end'])} 早于开始时间 {fmt_t(e['start'])}，按跨零点（次日）"
                    f"算 {hours(calc)} 小时",
                    "跨零点的班次请把结束时间写成次日的时间；如果其实不是跨零点（填反了），改正后再跑")
            if calc is None:
                add("✘", e["who"], e["row"],
                    f"结束时间 {fmt_t(e['end'])} 和开始时间 {fmt_t(e['start'])} 一样，算不出时长",
                    "结束时间要晚于开始时间；确实跨零点的写成次日的时间；也可以直接在「时长」列填小时")
            if e["hours"] is not None and calc is not None and abs(e["hours"] - calc) > Decimal("0.25"):
                add("⚠", e["who"], e["row"],
                    f"填的时长是 {hours(e['hours'])} 小时，按 {fmt_t(e['start'])}–{fmt_t(e['end'])} 算是 "
                    f"{hours(calc)} 小时，差了 {hours(abs(e['hours'] - calc))} 小时",
                    "以哪个为准要和加班审批单核一下：时长按审批单，起止时间按考勤记录，两边对不上要问清楚")
        elif e["hours"] is None:
            if e["start"] is None and e["end"] is None:
                add("✘", e["who"], e["row"], "时长是空的，开始、结束时间也没填",
                    "至少填一样：要么填「时长」是多少小时，要么填开始和结束时间让脚本自己算")
            elif e["start"] is None:
                add("✘", e["who"], e["row"], "缺开始时间，时长也没填",
                    "补上开始时间（18:00 或 18 点），或者直接在「时长」列填小时数")
            else:
                add("✘", e["who"], e["row"], "缺结束时间，时长也没填",
                    "补上结束时间（21:30 或 21 点 30 分），或者直接在「时长」列填小时数")

        if e["hours"] is not None and e["hours"] <= 0:
            add("✘", e["who"], e["row"], f"时长是 {hours(e['hours'])} 小时，不是正数",
                "时长一律写正数（3、7.5）；填 0 或负数的这笔不计入额度")

        if e["kind"] is None:
            add("✘", e["who"], e["row"],
                f"加班类型认不出：{e['k_raw'] if e['k_raw'] is not None else '（空）'}",
                "类型只能写三个：工作日、休息日、节假日（也认 平时/周末/法定假日）；"
                "类型决定折算倍数，认不出就没法算额度")
        if e["status"] is None:
            add("✘", e["who"], e["row"],
                f"审批状态认不出：{e['s_raw'] if e['s_raw'] is not None else '（空）'}",
                "审批状态只能写三个：已审批、待审批、驳回；认不出的这笔没有计入调休额度")
        elif e["status"] == "pending":
            add("⚠", e["who"], e["row"],
                f"加班 {hours(e['hours'])} 小时还是待审批，没有计入调休额度",
                "等审批通过再重跑；急着用额度的先催审批，别先记调休")
        elif e["status"] == "reject":
            add("⚠", e["who"], e["row"],
                f"加班 {hours(e['hours'])} 小时已驳回，没有计入调休额度",
                "驳回的加班不能调休；如果确实是加了班，先补审批单再重跑")

        if e["hours"] is not None and e["hours"] > MAX_DAILY:
            add("✘", e["who"], e["row"],
                f"这一笔加班 {hours(e['hours'])} 小时，超过单日 12 小时上限",
                "先核考勤和审批单：要么时长填错了（比如 13 写成 130），要么是连着的工作日没分开记；"
                "超过 12 小时的要走例外审批")

        good = (e["hours"] is not None and e["hours"] > 0 and e["kind"] is not None
                and e["status"] == "ok" and e["date"] is not None)
        if good:
            m = mult[KIND_NAME[e["kind"]]]
            e["mult"] = m
            e["quota"] = q(e["hours"] * m)
            e["rem"] = e["quota"]
            e["expiry"] = e["date"] + timedelta(days=int(valid_days))
            e["counted"] = True

    # 同一人同一天加起来超过 12 小时
    byday = {}
    for e in rows:
        if e["counted"]:
            byday.setdefault((e["emp"] or e["name"], e["date"]), []).append(e)
    for (_who, d), es in byday.items():
        tot = dsum(x["hours"] for x in es)
        if tot > MAX_DAILY and len(es) > 1 and not any(x["hours"] > MAX_DAILY for x in es):
            last = es[-1]
            add("⚠", last["who"], last["row"],
                f"{fmt_d(d)} 这一天几笔加班加起来 {hours(tot)} 小时，超过单日 12 小时",
                "按天合计超过 12 小时的要核一下是不是跨天记重了，或者本来就该拆成两天")

    # 2. 调休冲抵：按调休日期先后，逐笔先进先出
    by_id = {e["id"]: e for e in rows}

    def add_use(lv, who, row, what, fix):
        add(lv, who, row, what, fix, src="调休")
    for u in us:
        u["who"] = u["name"] or u["emp"] or "调休记录"
        u["alloc"] = []
        u["used"] = Decimal("0")
        u["short"] = Decimal("0")
        u["hours"] = q(u["h_raw"]) if u["h_raw"] is not None else None
        if u["date"] is None:
            add_use("✘", u["who"], u["row"],
                f"调休日期认不出：{u['raw_date'] if u['raw_date'] is not None else '（空）'}",
                "改成 2026-12-05、2026/12/5 这种写法；日期用来排序和判断有效期")
        if u["hours"] is None:
            add_use("✘", u["who"], u["row"],
                f"调休时长认不出：{u['raw_h'] if u['raw_h'] is not None else '（空）'}",
                "只写数字（4、7.5），单位是小时")
        elif u["hours"] <= 0:
            add_use("✘", u["who"], u["row"], f"调休时长是 {hours(u['hours'])} 小时，不是正数",
                "调休时长一律写正数")

    us.sort(key=lambda u: (u["date"] or date(1900, 1, 1), u["row"]))
    ref_count = {}
    for u in us:
        if u["date"] is None or u["hours"] is None or u["hours"] <= 0:
            continue
        # 「同一加班单被重复冲抵」：同一张单被多笔调休指到
        if u["ot"]:
            ref_count.setdefault(u["ot"], []).append(u)
            if len(ref_count[u["ot"]]) > 1:
                first = ref_count[u["ot"]][0]
                add_use("⚠", u["who"], u["row"],
                    f"加班单「{u['ot']}」已经被调休表第 {first['row']} 行冲过，这一笔又指到同一张单",
                    "先确认是不是重复记了调休（同一次休假填了两行）；确实分两次休的，"
                    "在备注里写清每次休的是什么时段，别都挂一张单")

        left = u["hours"]
        person = u["emp"] or u["name"]

        def take(t, amount):
            nonlocal left
            if amount <= 0 or t["rem"] <= 0:
                return Decimal("0")
            got = min(amount, t["rem"])
            t["rem"] = q(t["rem"] - got)
            t["used"] = q(t["used"] + got)
            u["used"] = q(u["used"] + got)
            left = q(left - got)
            u["alloc"].append((t["id"], got, t["date"]))
            return got

        ok_pool = []
        blocked = ""  # 指定单号本身就有问题：已经单独报过，不再重复报「没有额度」

        def pool_ok(t):
            return (t["counted"] and t["rem"] > 0 and (t["emp"] or t["name"]) == person
                    and t["date"] is not None and t["date"] <= u["date"]
                    and t["expiry"] is not None and t["expiry"] >= u["date"])

        if u["ot"]:
            t = by_id.get(u["ot"])
            if t is None:
                add_use("✘", u["who"], u["row"],
                    f"对应加班单号「{u['ot']}」在加班记录里找不到",
                    "核对单号是不是抄错了；找不到加班单的调休，没法冲额度，只能算超余额")
                blocked = "找不到单号"
            elif (t["emp"] or t["name"]) != person:
                add_use("✘", u["who"], u["row"],
                    f"加班单「{u['ot']}」是 {(t['name'] or t['emp'])} 的，和调休人 {(u['name'] or u['emp'])} 不一致",
                    "调休只能冲自己的加班；核对是不是把别人的加班单号填进来了")
                blocked = "不是本人的单"
            elif not t["counted"]:
                add_use("⚠", u["who"], u["row"],
                    f"加班单「{u['ot']}」没有计入额度（"
                    f"{'待审批' if t['status'] == 'pending' else '驳回' if t['status'] == 'reject' else '数据异常'}），不能冲抵",
                    "等这张加班单审批通过再记调休；没批下来的加班先别给调休")
                blocked = "单号未计入额度"
            elif t["date"] is not None and t["date"] > u["date"]:
                add_use("✘", u["who"], u["row"],
                    f"调休日期 {fmt_d(u['date'])} 早于加班日期 {fmt_d(t['date'])}（加班单「{u['ot']}」）",
                    "先加班后调休：核对调休日期是不是写错了，或者把加班单号换成更早的那张")
                blocked = "调休早于加班"
            elif t["expiry"] < u["date"]:
                add_use("✘", u["who"], u["row"],
                    f"加班单「{u['ot']}」{fmt_d(t['expiry'])} 就过期了，{fmt_d(u['date'])} 才调休",
                    "过期额度已经清零，这笔调休没有额度可冲；要么改成事假/年假，要么核对调休日期")
                blocked = "单号已过期"
            else:
                take(t, left)
                ok_pool = [x for x in rows if x is not t]
        else:
            ok_pool = rows

        if left > 0 and not blocked:
            cands = sorted([x for x in ok_pool if pool_ok(x)],
                           key=lambda x: (x["date"], x["row"]))
            for t in cands:
                if left <= 0:
                    break
                take(t, left)

        u["short"] = left
        if left > 0 and not blocked:
            add_use("✘", u["who"], u["row"],
                f"调休 {hours(u['hours'])} 小时，只冲抵了 {hours(u['used'])} 小时，"
                f"还差 {hours(left)} 小时没有额度",
                "调休不能超过剩余额度：看「调休余额表」里这个人的当前余额，"
                "额度不够要么是加班没记全、要么是调休记多了；过期清零的额度不能再用")

    # 3. 有效期：过期未用的清零
    expiring = []
    for e in rows:
        if not e["counted"] or e["rem"] <= 0:
            continue
        days = (e["expiry"] - today).days
        e["days_left"] = days
        if days < 0:
            e["state"] = "expired"
            add("⚠", e["who"], e["row"],
                f"加班单「{e['id']}」{fmt_d(e['expiry'])} 到期，还剩 {hours(e['rem'])} 小时没用，已过期清零",
                "过期就不能再调休了。额度一般是给得晚、休得慢：把快到期的先排休，"
                "有效期天数用 --valid-days 按单位制度改")
        elif days <= warn_days:
            e["state"] = "expiring"
            expiring.append(e)
            add("·", e["who"], e["row"],
                f"加班单「{e['id']}」还有 {days} 天到期（{fmt_d(e['expiry'])}），剩 {hours(e['rem'])} 小时",
                "排休提醒：到期没休就清零，先把这个人的假排上")
        else:
            e["state"] = "valid"
    for e in rows:
        if "days_left" not in e:
            e["days_left"] = None
        if "state" not in e:
            if not e["counted"]:
                e["state"] = "skipped"
            else:
                e["state"] = "usedup"

    # 4. 按人汇总
    people = {}
    for e in rows:
        key = e["emp"] or e["name"] or "未填工号"
        p = people.setdefault(key, {
            "emp": e["emp"], "name": e["name"], "dept": e["dept"],
            "n_ot": 0, "hours": Decimal("0"), "quota": Decimal("0"),
            "used": Decimal("0"), "bal": Decimal("0"), "expired": Decimal("0"),
            "pending": Decimal("0"), "reject": Decimal("0"), "short": Decimal("0"),
            "next_expiry": None, "next_rem": Decimal("0"), "ids": [],
        })
        if e["dept"] and not p["dept"]:
            p["dept"] = e["dept"]
        if e["counted"]:
            p["n_ot"] += 1
            p["hours"] = q(p["hours"] + e["hours"])
            p["quota"] = q(p["quota"] + e["quota"])
            p["used"] = q(p["used"] + e["used"])
            p["ids"].append(e["id"])
            if e["state"] == "expired":
                p["expired"] = q(p["expired"] + e["rem"])
            else:
                p["bal"] = q(p["bal"] + e["rem"])
            if e["rem"] > 0 and e["state"] in ("valid", "expiring"):
                if p["next_expiry"] is None or e["expiry"] < p["next_expiry"]:
                    p["next_expiry"] = e["expiry"]
                    p["next_rem"] = e["rem"]
        elif e["hours"] is not None and e["hours"] > 0:
            if e["status"] == "pending":
                p["pending"] = q(p["pending"] + e["hours"])
            elif e["status"] == "reject":
                p["reject"] = q(p["reject"] + e["hours"])

    for u in us:
        if u["date"] is None or u["hours"] is None:
            continue
        key = u["emp"] or u["name"] or "未填工号"
        p = people.setdefault(key, {
            "emp": u["emp"], "name": u["name"], "dept": "", "n_ot": 0,
            "hours": Decimal("0"), "quota": Decimal("0"), "used": Decimal("0"),
            "bal": Decimal("0"), "expired": Decimal("0"), "pending": Decimal("0"),
            "reject": Decimal("0"), "short": Decimal("0"), "next_expiry": None,
            "next_rem": Decimal("0"), "ids": [], "orphan": True,
        })
        p["short"] = q(p["short"] + u["short"])

    for key, p in people.items():
        if not any((e["emp"] or e["name"]) == key for e in rows):
            add("⚠", p["name"] or p["emp"] or key, None,
                f"调休记录里的「{p['name'] or p['emp'] or key}」在加班记录里找不到",
                "核对工号：要么加班没记，要么调休记到别人名下了", src="")

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    total = {
        "hours": dsum(p["hours"] for p in people.values()),
        "quota": dsum(p["quota"] for p in people.values()),
        "used": dsum(p["used"] for p in people.values()),
        "bal": dsum(p["bal"] for p in people.values()),
        "expired": dsum(p["expired"] for p in people.values()),
        "short": dsum(p["short"] for p in people.values()),
        "pending": dsum(p["pending"] for p in people.values()),
        "reject": dsum(p["reject"] for p in people.values()),
    }
    expiring.sort(key=lambda e: (e["expiry"], e["emp"]))
    return {
        "rows": rows, "usages": us, "people": people, "problems": problems,
        "expiring": expiring, "today": today, "valid_days": valid_days,
        "warn_days": warn_days, "mult": mult, "total": total,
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

def build_ledger(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "加班明细"
    head = ["序号", "加班单号", "工号", "姓名", "部门", "日期", "类型", "开始", "结束",
            "时长", "倍数", "折算可调休", "审批状态", "已冲抵", "剩余额度", "有效期至", "状态", "备注"]
    ws.append([f"加班台账明细（基准日 {meta['today']}，有效期 {meta['valid_days']} 天）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    for j, _ in enumerate(head, 1):
        c = ws.cell(3, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    state_txt = {"valid": "有效", "expiring": "即将到期", "expired": "已过期清零",
                 "usedup": "已用完", "skipped": "不计入"}
    r0 = 4
    for i, e in enumerate(res["rows"], 1):
        st = state_txt.get(e["state"], "")
        if e["state"] == "skipped":
            if e["status"] == "pending":
                st = "不计入（待审批）"
            elif e["status"] == "reject":
                st = "不计入（驳回）"
            else:
                st = "不计入（数据异常）"
        note = e["note"]
        if e["auto_id"]:
            note = ("单号是自动编的" + ("；" + note if note else ""))
        ws.append([i, e["id"], e["emp"], e["name"], e["dept"], fmt_d(e["date"]),
                   KIND_NAME.get(e["kind"], str(e["k_raw"] or "")),
                   fmt_t(e["start"]), fmt_t(e["end"]),
                   float(e["hours"]) if e["hours"] is not None else None,
                   float(e["mult"]) if e["mult"] is not None else None,
                   float(e["quota"]) if e["counted"] else None,
                   {"ok": "已审批", "pending": "待审批", "reject": "驳回"}.get(e["status"], "认不出"),
                   float(e["used"]) if e["used"] else None,
                   float(e["rem"]) if e["counted"] else None,
                   fmt_d(e["expiry"]), st, note])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
        for j in (10, 11, 12, 14, 15):
            ws.cell(r, j).number_format = "#,##0.00"
        if e["state"] == "expired":
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = red
        elif e["state"] == "expiring":
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = yellow
        elif e["state"] == "skipped":
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = PatternFill("solid", fgColor="EDEDED")
    tot = r0 + len(res["rows"])
    t = res["total"]
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 2, f"{len([e for e in res['rows'] if e['counted']])} 笔计入").font = Font(bold=True)
    ws.cell(tot, 10, float(t["hours"])).number_format = "#,##0.00"
    ws.cell(tot, 12, float(t["quota"])).number_format = "#,##0.00"
    ws.cell(tot, 14, float(t["used"])).number_format = "#,##0.00"
    ws.cell(tot, 15, float(t["bal"] + t["expired"])).number_format = "#,##0.00"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = Font(bold=True)
        ws.cell(tot, j).fill = green
        ws.cell(tot, j).border = box
    for j, w in enumerate([6, 13, 10, 10, 12, 11, 9, 8, 8, 9, 7, 12, 11, 10, 11, 12, 15, 18], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    # 调休冲抵
    ws2 = wb.create_sheet("调休冲抵")
    head2 = ["序号", "调休日期", "工号", "姓名", "调休时长", "对应加班单号",
             "冲到哪几笔（加班单号:小时）", "已冲抵", "未冲抵", "备注"]
    ws2.append(["调休冲抵明细（按调休日期先后，逐笔先进先出）"])
    ws2["A1"].font = Font(bold=True, size=12)
    ws2.append(head2)
    for j, _ in enumerate(head2, 1):
        c = ws2.cell(2, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for i, u in enumerate(res["usages"], 1):
        detail = "；".join(f"{a[0]}:{hours(a[1])}" for a in u["alloc"])
        ws2.append([i, fmt_d(u["date"]), u["emp"], u["name"],
                    float(u["hours"]) if u["hours"] is not None else None,
                    u["ot"] or "（先进先出）", detail,
                    float(u["used"]) if u["used"] else None,
                    float(u["short"]) if u["short"] else None, u["note"]])
        r = 2 + i
        for j in range(1, len(head2) + 1):
            ws2.cell(r, j).border = box
            ws2.cell(r, j).alignment = Alignment(vertical="top", wrap_text=True)
        for j in (5, 8, 9):
            ws2.cell(r, j).number_format = "#,##0.00"
        if u["short"] > 0:
            for j in range(1, len(head2) + 1):
                ws2.cell(r, j).fill = red
    for j, w in enumerate([6, 12, 10, 10, 11, 16, 30, 10, 10, 18], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    # 异常清单
    ws3 = wb.create_sheet("异常清单")
    head3 = ["级别", "位置", "对象", "问题", "怎么改"]
    ws3.append(head3)
    for j, _ in enumerate(head3, 1):
        c = ws3.cell(1, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for i, p in enumerate(res["problems"], 2):
        pos = f"{p['src']}表第 {p['row']} 行" if p["row"] else "汇总"
        ws3.append([p["lv"], pos, p["who"], p["what"], p["fix"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, len(head3) + 1):
            ws3.cell(i, j).border = box
            ws3.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                ws3.cell(i, j).fill = fill
    for j, w in enumerate([6, 16, 14, 46, 52], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return len(res["rows"])


def build_balance(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    green = PatternFill("solid", fgColor="E2EFDA")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "调休余额表"
    head = ["工号", "姓名", "部门", "计入额度笔数", "累计加班小时", "折算可调休小时",
            "已调休小时", "当前余额", "已过期小时", "待审批小时", "驳回小时",
            "未冲抵调休", "最近到期日", "最快到期还剩", "备注"]
    ws.append([f"调休余额表（基准日 {meta['today']}，有效期 {meta['valid_days']} 天，"
               f"折算 工作日×{res['mult']['工作日']}、休息日×{res['mult']['休息日']}、"
               f"节假日×{res['mult']['节假日']}）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    for j, _ in enumerate(head, 1):
        c = ws.cell(3, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    people = sorted(res["people"].values(), key=lambda p: (p["emp"] or p["name"] or ""))
    for i, p in enumerate(people, 4):
        note = ""
        if p["expired"] > 0:
            note = f"有 {hours(p['expired'])} 小时已过期清零"
        if p["short"] > 0:
            note = (note + "；" if note else "") + f"有 {hours(p['short'])} 小时调休没有额度可冲"
        if p["pending"] + p["reject"] > 0:
            note = (note + "；" if note else "") + "有待审批/驳回的加班没计入"
        if not note:
            note = "正常"
        ws.append([p["emp"], p["name"], p["dept"], p["n_ot"],
                   float(p["hours"]), float(p["quota"]), float(p["used"]), float(p["bal"]),
                   float(p["expired"]), float(p["pending"]), float(p["reject"]),
                   float(p["short"]), fmt_d(p["next_expiry"]),
                   float(p["next_rem"]) if p["next_rem"] else None, note])
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
        for j in range(5, 13):
            ws.cell(i, j).number_format = "#,##0.00"
        if p["expired"] > 0 or p["short"] > 0:
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = yellow
    t = res["total"]
    r = len(people) + 4
    ws.cell(r, 1, "合计").font = Font(bold=True)
    ws.cell(r, 4, sum(p["n_ot"] for p in people)).font = Font(bold=True)
    for col, val in ((5, t["hours"]), (6, t["quota"]), (7, t["used"]), (8, t["bal"]),
                     (9, t["expired"]), (10, t["pending"]), (11, t["reject"]), (12, t["short"])):
        c = ws.cell(r, col, float(val))
        c.number_format = "#,##0.00"
        c.font = Font(bold=True)
        c.fill = green
    for j in range(1, len(head) + 1):
        ws.cell(r, j).fill = green
        ws.cell(r, j).font = Font(bold=True)
        ws.cell(r, j).border = box
    for j, w in enumerate([10, 10, 12, 11, 12, 14, 11, 10, 11, 11, 10, 11, 12, 12, 34], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"
    ws.cell(r + 1, 1, "口径：折算可调休 = 已审批加班 × 倍数；当前余额 + 已过期 + 已调休 = 折算可调休。"
                      "已过期小时是到期没休、已经清零的部分，不能再调休。")
    ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=15)
    wb.save(str(out))
    return len(people)


def build_expiry(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "到期提醒"
    head = ["序号", "工号", "姓名", "部门", "加班单号", "加班日期", "有效期至",
            "剩余小时", "还剩几天", "提醒"]
    ws.append([f"到期提醒（基准日 {meta['today']}，{meta['warn_days']} 天内到期的额度）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    for j, _ in enumerate(head, 1):
        c = ws.cell(3, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for i, e in enumerate(res["expiring"], 4):
        days = e["days_left"]
        warn = ("马上到期：先安排这个人休" if days <= 7 else
                "尽快排休：过期就清零了")
        ws.append([i - 3, e["emp"], e["name"], e["dept"], e["id"], fmt_d(e["date"]),
                   fmt_d(e["expiry"]), float(e["rem"]), days, warn])
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
        ws.cell(i, 8).number_format = "#,##0.00"
        if days <= 7:
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = yellow
    if not res["expiring"]:
        ws.cell(4, 1, f"没有 {meta['warn_days']} 天内到期的调休额度。")
        ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=10)
    for j, w in enumerate([6, 10, 10, 12, 13, 12, 12, 11, 10, 28], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))
    return len(res["expiring"])


# ---------- 命令 ----------

def parse_mult(s):
    d = dict(DEFAULT_MULT)
    if not s:
        return d
    for part in re.split(r"[,，;；\s]+", str(s).strip()):
        if not part:
            continue
        k, v = None, None
        for sep in ("=", ":", "："):
            if sep in part:
                k, v = part.split(sep, 1)
                break
        if k is None:
            raise hk.UserError("折算倍数写成「工作日=1.5,休息日=2,节假日=3」这样")
        kind = kind_of(k)
        if kind is None:
            raise hk.UserError(f"认不出的加班类型「{k}」：只能写工作日、休息日、节假日")
        x = to_dec(v)
        if x is None or x < 0:
            raise hk.UserError(f"「{KIND_NAME[kind]}」的倍数认不出：{v}")
        d[KIND_NAME[kind]] = q(x)
    return d


def looks_ot(cols):
    """加班表一定有类型/审批状态，或者有起止时间；只有日期和时长的是调休表"""
    return any(k in cols for k in ("kind", "status", "start", "end"))


def load_all(a):
    def as_ot(path, sheet):
        return load_table(path, OT_ALIASES, OT_ORDER, score_ot, sheet, "加班记录")

    def as_use(path, sheet):
        return load_table(path, USE_ALIASES, USE_ORDER, score_use, sheet, "调休记录")

    if Path(a.overtime).expanduser().resolve() == Path(a.usage).expanduser().resolve():
        raise hk.UserError("加班记录和调休记录给成了同一个文件：这是两张表，要分开")
    try:
        o = as_ot(a.overtime, a.ot_sheet)
        u = as_use(a.usage, a.usage_sheet)
        swap = (not looks_ot(o[4])) and looks_ot(as_ot(a.usage, a.usage_sheet)[4])
    except hk.UserError:
        swap = True
    if swap:
        o = as_ot(a.usage, a.usage_sheet)
        u = as_use(a.overtime, a.ot_sheet)
        print("两个文件像是给反了：前面那个更像调休记录、后面那个更像加班记录，已自动对调。")
    of, oname, orows, ohrow, ocols = o
    uf, uname, urows, uhrow, ucols = u
    ots = parse_ot(orows, ohrow, ocols)
    if not ots:
        raise hk.UserError(f"「{oname}」里只有表头，没有加班记录")
    us = parse_use(urows, uhrow, ucols)
    return (of, oname, ocols, ots), (uf, uname, ucols, us)


def run_ledger(a):
    today = parse_date(a.today) or date.today()
    mult = parse_mult(a.mult)
    (of, oname, ocols, ots), (uf, uname, ucols, us) = load_all(a)
    res = analyze(ots, us, today, int(a.valid_days), int(a.warn_days), mult)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    meta = {
        "today": today.isoformat(),
        "valid_days": int(a.valid_days),
        "warn_days": int(a.warn_days),
        "note": f"数据来源：{of.name}（工作表「{oname}」）{len(ots)} 笔加班；"
                f"{uf.name}（工作表「{uname}」）{len(us)} 笔调休。"
                f"只计「已审批」的加班；有效期 {int(a.valid_days)} 天，"
                f"按加班日期逐笔先进先出冲抵，过期清零。",
    }
    x1 = hk.new_path(out_dir / "加班台账.xlsx")
    x2 = hk.new_path(out_dir / "调休余额表.xlsx")
    x3 = hk.new_path(out_dir / "到期提醒.xlsx")
    build_ledger(x1, res, meta)
    build_balance(x2, res, meta)
    build_expiry(x3, res, meta)

    print(f"读表：{of.name}（工作表「{oname}」）{len(ots)} 笔加班；"
          f"{uf.name}（工作表「{uname}」）{len(us)} 笔调休")
    print("加班认出 " + str(len(ocols)) + " 列：" + "、".join(OT_NAME[r] for r in OT_ORDER if r in ocols))
    print("调休认出 " + str(len(ucols)) + " 列：" + "、".join(USE_NAME[r] for r in USE_ORDER if r in ucols))
    print_summary(res)
    print("\n已生成：")
    print(f"  {x1}")
    print("    3 张表：加班明细（逐笔折算、已冲抵、剩余额度、有效期）、调休冲抵（先进先出冲到哪几笔）、异常清单")
    print(f"  {x2}")
    print("    调休余额表：按人的累计加班、折算可调休、已调休、当前余额、已过期")
    print(f"  {x3}")
    print(f"    到期提醒：{int(a.warn_days)} 天内将过期的额度")
    print("\n改过数据重新跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def print_summary(res):
    t = res["total"]
    print(f"\n一、总账（有效期 {res['valid_days']} 天，折算 工作日×{res['mult']['工作日']}、"
          f"休息日×{res['mult']['休息日']}、节假日×{res['mult']['节假日']}）")
    print(f"  已审批加班 {hours(t['hours'])} 小时　折算可调休 {hours(t['quota'])} 小时")
    print(f"  已调休 {hours(t['used'])} 小时　当前余额 {hours(t['bal'])} 小时　"
          f"已过期 {hours(t['expired'])} 小时")
    ok = abs((t["used"] + t["bal"] + t["expired"]) - t["quota"]) <= Decimal("0.01")
    print(f"  核对：已调休 + 当前余额 + 已过期 = {hours(t['used'] + t['bal'] + t['expired'])}"
          f"　{'✔ 和折算可调休对得上' if ok else '✘ 对不上，看异常清单'}")
    if t["pending"] + t["reject"] > 0:
        print(f"  另有待审批 {hours(t['pending'])} 小时、驳回 {hours(t['reject'])} 小时没计入额度")
    if t["short"] > 0:
        print(f"  有 {hours(t['short'])} 小时调休没有额度可冲（超出余额或加班单不可用）")

    print("\n二、按人")
    people = sorted(res["people"].values(), key=lambda p: (p["emp"] or p["name"] or ""))
    rows = [[p["emp"] or "", p["name"] or "", p["dept"] or "", p["n_ot"],
             hours(p["hours"]), hours(p["quota"]), hours(p["used"]), hours(p["bal"]),
             hours(p["expired"])] for p in people]
    rows.append(["合计", "", "", sum(p["n_ot"] for p in people), hours(t["hours"]),
                 hours(t["quota"]), hours(t["used"]), hours(t["bal"]), hours(t["expired"])])
    print_table(["工号", "姓名", "部门", "笔数", "累计加班", "折算", "已调休", "余额", "已过期"], rows)

    print(f"\n三、到期提醒：{len(res['expiring'])} 笔")
    for e in res["expiring"][:10]:
        print(f"  {e['name'] or e['emp']}　{e['id']}　{fmt_d(e['expiry'])} 到期　"
              f"剩 {hours(e['rem'])} 小时　还有 {e['days_left']} 天")
    if not res["expiring"]:
        print("  没有快到期的额度。")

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
        raise hk.UserError("check 最多给两个文件：加班记录 调休记录")
    today = parse_date(a.today) or date.today()
    mult = parse_mult(a.mult)
    a.overtime = files[0]
    a.usage = files[1] if len(files) > 1 else None
    if a.usage:
        (of, oname, ocols, ots), (uf, uname, ucols, us) = load_all(a)
    else:
        of, oname, orows, ohrow, ocols = load_table(
            a.overtime, OT_ALIASES, OT_ORDER, score_ot, a.ot_sheet, "加班记录")
        ots = parse_ot(orows, ohrow, ocols)
        us = []
        print("只给了加班记录，没给调休记录：只查加班这边的数据问题。")
    res = analyze(ots, us, today, int(a.valid_days), int(a.warn_days), mult)
    print(f"校验：{of.name}（工作表「{oname}」）{len(ots)} 笔加班"
          + (f"；{uf.name}（工作表「{uname}」）{len(us)} 笔调休" if us else ""))
    print_summary(res)
    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    if bad:
        print(f"\n有 {len(bad)} 条 ✘ 必须先改，改完再跑 ledger。")
        return 1
    print("\n没有 ✘ 级问题，可以直接跑 ledger 出台账。")
    return 0


def selftest():
    print("内置例子自检（加班调休台账）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def O(n, d, kind, s, e, h=None, status="已审批", emp="E001", name="张三"):
        return {"row": n, "id": f"T{n:02d}", "emp": emp, "name": name, "dept": "生产部",
                "date": date.fromisoformat(d), "raw_date": d, "k_raw": kind,
                "start": parse_time(s), "end": parse_time(e), "raw_start": s, "raw_end": e,
                "h_raw": Decimal(str(h)) if h is not None else None, "raw_h": h,
                "s_raw": status, "note": ""}

    def U(n, d, h, ot="", emp="E001", name="张三"):
        return {"row": n, "emp": emp, "name": name, "date": date.fromisoformat(d),
                "raw_date": d, "h_raw": Decimal(str(h)), "raw_h": h, "ot": ot, "note": ""}

    today = date(2026, 12, 6)

    print("\n例子 1：时长为空按 结束−开始 算；跨零点按次日")
    r = analyze([O(1, "2026-12-01", "工作日", "18:00", "21:00"),
                 O(2, "2026-12-02", "工作日", "19:00", "02:00")], [], today)
    ok(r["rows"][0]["hours"] == Decimal("3.00"), f"18:00–21:00 = {hours(r['rows'][0]['hours'])} 小时（应 3.00）")
    ok(r["rows"][1]["hours"] == Decimal("7.00"), f"19:00–02:00 = {hours(r['rows'][1]['hours'])} 小时（应 7.00，跨零点）")
    ok(r["rows"][1]["cross"] is True, "结束早于开始被标成跨零点并提示")

    print("\n例子 2：结束=开始 → 异常，不计入额度")
    r2 = analyze([O(1, "2026-12-01", "工作日", "10:00", "10:00")], [], today)
    ok(any(p["lv"] == "✘" and "算不出时长" in p["what"] for p in r2["problems"]), "10:00–10:00 报 ✘")
    ok(r2["total"]["quota"] == Decimal("0.00"), "这一笔折算 0")

    print("\n例子 3：折算倍数 工作日 1.5、休息日 2、节假日 3")
    r3 = analyze([O(1, "2026-12-01", "工作日", "", "", 8),
                  O(2, "2026-11-29", "休息日", "", "", 8),
                  O(3, "2026-11-20", "节假日", "", "", 8)], [], today)
    got = [e["quota"] for e in r3["rows"]]
    ok(got == [Decimal("12.00"), Decimal("16.00"), Decimal("24.00")],
       f"8 小时 → 工作日 {hours(got[0])}、休息日 {hours(got[1])}、节假日 {hours(got[2])}")

    print("\n例子 4：先进先出冲抵 + 部分冲抵")
    base = [O(1, "2026-11-01", "工作日", "", "", 4),    # 6 小时额度
            O(2, "2026-11-10", "工作日", "", "", 4)]    # 6 小时额度
    r4 = analyze(base, [U(1, "2026-11-20", 4)], today)
    ok(r4["rows"][0]["rem"] == Decimal("2.00") and r4["rows"][1]["rem"] == Decimal("6.00"),
       f"调休 4 小时先冲 11-01 那张：剩 {hours(r4['rows'][0]['rem'])}、{hours(r4['rows'][1]['rem'])}"
       "（应 2.00、6.00）")
    ok(r4["total"]["bal"] == Decimal("8.00") and r4["total"]["used"] == Decimal("4.00"),
       f"已调休 {hours(r4['total']['used'])}、余额 {hours(r4['total']['bal'])}（应 4.00、8.00）")

    print("\n例子 5：有效期 180 天，过期清零")
    r5 = analyze([O(1, "2026-06-01", "工作日", "", "", 2)], [], today)
    ok(r5["total"]["expired"] == Decimal("3.00") and r5["total"]["bal"] == Decimal("0.00"),
       f"6-01 的 3 小时额度到 12-06 已过期：过期 {hours(r5['total']['expired'])}、余额 {hours(r5['total']['bal'])}")
    r5b = analyze([O(1, "2026-06-01", "工作日", "", "", 2)], [], today, valid_days=365)
    ok(r5b["total"]["expired"] == Decimal("0.00") and r5b["total"]["bal"] == Decimal("3.00"),
       "--valid-days 365 时同一条不过期（有效期可配）")

    print("\n例子 6：调休超过余额 → ✘")
    r6 = analyze([O(1, "2026-11-01", "工作日", "", "", 4)],
                 [U(1, "2026-11-20", 8)], today)
    ok(any(p["lv"] == "✘" and "没有额度" in p["what"] for p in r6["problems"]),
       "额度 6 小时调休 8 小时 → 报 ✘ 超过余额")

    print("\n例子 7：同一加班单被重复冲抵、调休早于加班 → 报出来")
    r7 = analyze([O(1, "2026-11-10", "工作日", "", "", 8), O(2, "2026-11-01", "工作日", "", "", 8)],
                 [U(1, "2026-11-20", 2, "T01"), U(2, "2026-11-21", 2, "T01"),
                  U(3, "2026-11-05", 1, "T01")], today)
    ok(any("重复" in p["what"] or "又指到同一张单" in p["what"] for p in r7["problems"]),
       "两笔调休都指 T01 → 报重复冲抵")
    ok(any("早于加班日期" in p["what"] for p in r7["problems"]),
       "11-05 调休指 11-10 的加班单 → 报调休早于加班")

    print("\n例子 8：待审批 / 驳回 不计入额度；超 12 小时报 ✘")
    r8 = analyze([O(1, "2026-11-01", "工作日", "", "", 8, "待审批"),
                  O(2, "2026-11-02", "休息日", "", "", 8, "驳回"),
                  O(3, "2026-11-03", "节假日", "", "", 13)], [], today)
    ok(r8["total"]["pending"] == Decimal("8.00") and r8["total"]["reject"] == Decimal("8.00"),
       f"待审批 {hours(r8['total']['pending'])} 小时、驳回 {hours(r8['total']['reject'])} 小时没计入")
    ok(r8["total"]["quota"] == Decimal("39.00"), f"只算已审批的 13×3 = {hours(r8['total']['quota'])}（应 39.00）")
    ok(any("超过单日 12 小时" in p["what"] for p in r8["problems"]), "13 小时 → 报 ✘ 超过单日 12 小时")

    print("\n例子 9：折算 = 已调休 + 余额 + 已过期（恒等式）")
    r9 = analyze([O(1, "2026-06-01", "工作日", "", "", 4), O(2, "2026-11-01", "休息日", "", "", 5)],
                 [U(1, "2026-06-10", 3), U(2, "2026-12-01", 6)], today)
    ok(r9["total"]["expired"] == Decimal("3.00") and r9["total"]["bal"] == Decimal("4.00"),
       f"6-01 那张 11-28 到期，剩余 {hours(r9['total']['expired'])} 小时已过期；"
       f"当前余额 {hours(r9['total']['bal'])} 小时（应 3.00、4.00）")
    ok(r9["total"]["quota"] == r9["total"]["used"] + r9["total"]["bal"] + r9["total"]["expired"],
       f"{hours(r9['total']['quota'])} = {hours(r9['total']['used'])} + "
       f"{hours(r9['total']['bal'])} + {hours(r9['total']['expired'])}")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：时长计算、跨零点、结束=开始、折算倍数、先进先出、部分冲抵、过期清零、"
          "超余额、重复冲抵、调休早于加班、未审批不计入都算对了。")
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
    f1 = hk.new_path(out_dir / "overtime.xlsx")
    f2 = hk.new_path(out_dir / "comp_usage.xlsx")

    head_fill = PatternFill("solid", fgColor="DCE6F1")

    wb = Workbook()
    ws = wb.active
    ws.title = "加班记录"
    ws["A1"] = "加班记录（示例数据，数字是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = ("类型写 工作日/休息日/节假日；时长为空就按 结束−开始 算，跨零点的按次日；"
                "只有「已审批」的加班计入调休额度。")
    head = ["单号", "工号", "姓名", "部门", "日期", "类型", "开始时间", "结束时间",
            "时长（小时）", "审批状态", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ot_rows = [
        ("JB-2601", "E1001", "张伟", "生产部", d(-200), "工作日", "18:00", "21:00", None, "已审批", "正常，但已过 180 天有效期"),
        ("JB-2602", "E1001", "张伟", "生产部", d(-30), "休息日", "09:00", "17:00", 8, "已审批", "周末加班"),
        ("JB-2603", "E1002", "李娜", "品质部", d(-60), "工作日", "18:30", "21:30", None, "已审批", ""),
        ("JB-2604", "E1002", "李娜", "品质部", d(-25), "休息日", "08:00", "20:00", None, "已审批", "全天"),
        ("JB-2605", "E1003", "王强", "设备部", d(-160), "工作日", "18:00", "20:00", None, "已审批", "20 天后到期"),
        ("JB-2606", "E1003", "王强", "设备部", d(-15), "节假日", "09:00", "22:00", None, "已审批", "13 小时，超过单日 12 小时"),
        ("JB-2607", "E1003", "王强", "设备部", d(-12), "工作日", "19:00", "02:00", None, "已审批", "跨零点"),
        ("JB-2608", "E1003", "王强", "设备部", d(-8), "工作日", "18:00", "20:00", None, "待审批", "还没批，不计入额度"),
        ("JB-2609", "E1003", "王强", "设备部", d(-6), "休息日", "09:00", "12:00", None, "驳回", "驳回，不计入额度"),
        ("JB-2610", "E1003", "王强", "设备部", d(-4), "工作日", "10:00", "10:00", None, "已审批", "起止时间一样，算不出时长"),
        ("JB-2611", "E1004", "陈静", "行政部", d(-40), "工作日", "19:00", "21:00", None, "已审批", ""),
        ("JB-2612", "E1004", "陈静", "行政部", d(-35), "工作日", "18:00", "19:30", 2, "已审批", "填的 2 小时和起止时间对不上"),
        ("JB-2613", "E1003", "王强", "设备部", d(-170), "工作日", "18:00", "19:00", None, "已审批", "10 天后到期"),
    ]
    for i, r in enumerate(ot_rows, 5):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 5:
                c.number_format = "yyyy-mm-dd"
            if j == 9:
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 10, 10, 11, 12, 10, 11, 11, 12, 11, 34], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "调休记录"
    ws2["A1"] = "调休记录（示例数据，数字是编的）"
    ws2["A1"].font = Font(bold=True, size=12)
    ws2["A2"] = "「对应加班单号」可以不填，不填就按加班日期先进先出冲最早的那笔。"
    head2 = ["工号", "姓名", "调休日期", "调休时长（小时）", "对应加班单号", "备注"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    use_rows = [
        ("E1001", "张伟", d(-100), 2, "", "不填单号，冲最早那笔 JB-2601"),
        ("E1001", "张伟", d(-10), 6, "JB-2602", "部分冲抵"),
        ("E1002", "李娜", d(-50), 4.5, "JB-2603", "全额冲抵"),
        ("E1002", "李娜", d(-20), 20, "", "先进先出，冲 JB-2604"),
        ("E1002", "李娜", d(-5), 6, "", "只有 4 小时额度，超 2 小时"),
        ("E1003", "王强", d(-10), 5, "JB-2606", ""),
        ("E1003", "王强", d(-9), 5, "JB-2606", "同一张单重复冲抵"),
        ("E1003", "王强", d(-14), 2, "JB-2607", "调休日期早于加班日期"),
        ("E1004", "陈静", d(-30), 6, "", "先进先出，两张单刚好冲完"),
    ]
    for i, r in enumerate(use_rows, 5):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if j == 3:
                c.number_format = "yyyy-mm-dd"
            if j == 4:
                c.number_format = "#,##0.00"
    for j, w in enumerate([10, 10, 12, 16, 16, 36], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A5"

    wb.save(str(f1))
    wb2.save(str(f2))
    print(f"已存：{f1}（工作表「加班记录」{len(ot_rows)} 笔）")
    print(f"已存：{f2}（工作表「调休记录」{len(use_rows)} 笔）")
    print("手算口径：")
    print("  张伟 加班 3+8 = 11 小时，折算 4.5+16 = 20.5，调休 2+6 = 8，余额 10（另有 2.5 已过期）")
    print("  李娜 加班 3+12 = 15 小时，折算 4.5+24 = 28.5，调休 4.5+20+4 = 28.5，余额 0，超 2 小时")
    print("  王强 已审批 2+13+7+1 = 23 小时，折算 3+39+10.5+1.5 = 54，调休 10，余额 44")
    print("  陈静 加班 2+2 = 4 小时，折算 3+3 = 6，调休 6，余额 0")
    print("  合计：折算 109.00 = 已调休 52.50 + 当前余额 54.00 + 已过期 2.50")
    print("  故意留了：超 12 小时、待审批、驳回、结束=开始、时长与起止不符、超余额、重复冲抵、调休早于加班。")
    print("\n接着跑：ledger overtime.xlsx comp_usage.xlsx　和　check")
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
    print("只用 openpyxl 和标准库（decimal 算小时），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="overtime_comp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("ledger", help="出加班台账、调休余额表、到期提醒三个 Excel")
    c.add_argument("overtime", help="加班记录文件（xlsx/csv）")
    c.add_argument("usage", help="调休使用记录文件（xlsx/csv）")
    c.add_argument("--ot-sheet", help="加班记录在 Excel 的第几张表")
    c.add_argument("--usage-sheet", help="调休记录在 Excel 的第几张表")
    c.add_argument("--valid-days", type=int, default=VALID_DAYS,
                   help="调休有效期天数，默认 180")
    c.add_argument("--warn-days", type=int, default=WARN_DAYS,
                   help="到期前几天提醒，默认 30")
    c.add_argument("--mult", help="折算倍数，默认 工作日=1.5,休息日=2,节假日=3")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算有效期（默认今天）")

    c = s.add_parser("check", help="校验输入并打印问题清单；不给文件就跑内置自检")
    c.add_argument("files", nargs="*", help="加班记录 [调休记录]，最多两个")
    c.add_argument("--ot-sheet", help="加班记录在 Excel 的第几张表")
    c.add_argument("--usage-sheet", help="调休记录在 Excel 的第几张表")
    c.add_argument("--valid-days", type=int, default=VALID_DAYS, help="调休有效期天数，默认 180")
    c.add_argument("--warn-days", type=int, default=WARN_DAYS, help="到期前几天提醒，默认 30")
    c.add_argument("--mult", help="折算倍数，默认 工作日=1.5,休息日=2,节假日=3")
    c.add_argument("--today", help="按哪天算有效期（默认今天）")

    c = s.add_parser("sample", help="造示例：overtime.xlsx（加班记录）+ comp_usage.xlsx（调休记录）")
    c.add_argument("--out", help="存到哪个目录")
    c.add_argument("--today", help="示例日期按哪天往前排（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
