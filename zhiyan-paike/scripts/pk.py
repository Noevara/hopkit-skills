"""排课·课时管理：读课表（Excel/CSV：老师、学生、教室、星期、开始/结束时间），查同一老师、同一学生、
同一教室在同一时段撞课，老师连堂超过 4 节、单日课时超过上限、时段不在营业时间；算每位老师的周课时和
课时费，出《周课表.xlsx》《课时统计.xlsx》《冲突清单.docx》。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, time, timedelta
from pathlib import Path

import hk_route as hk

# ---------- 常量 ----------

WEEK = {1: "周一", 2: "周二", 3: "周三", 4: "周四", 5: "周五", 6: "周六", 7: "周日"}

DEFAULT_OPEN = "08:00"
DEFAULT_CLOSE = "21:00"
DEFAULT_RATE = 120.0
DEFAULT_MAX_DAILY = 6
GAP = 10          # 两节课间隔不超过 10 分钟算连堂
CHAIN_LIMIT = 4   # 连堂超过 4 节要提醒

ALIASES = {
    "teacher": ["老师", "教师", "授课教师", "任课教师", "授课老师", "主讲老师", "讲师", "教练", "teacher"],
    "student": ["学生", "学员", "学生姓名", "学员姓名", "姓名", "student"],
    "classroom": ["教室", "场地", "教室名称", "上课地点", "地点", "课室", "room", "classroom"],
    "weekday": ["星期", "周几", "星期几", "上课星期", "上课日", "weekday", "day"],
    "start": ["开始时间", "上课时间", "起始时间", "开始时刻", "开始", "时间", "start"],
    "end": ["结束时间", "下课时间", "截止时间", "结束时刻", "结束", "end"],
    "course": ["课程", "科目", "课程名称", "科目名称", "课名", "班型", "course", "subject"],
    "date": ["日期", "上课日期", "date"],
}
ROLE_ORDER = ["teacher", "student", "classroom", "weekday", "start", "end", "course", "date"]
ROLE_NAME = {"teacher": "老师", "student": "学生", "classroom": "教室", "weekday": "星期",
             "start": "开始时间", "end": "结束时间", "course": "课程", "date": "日期"}

KIND_NAME = {"teacher_conflict": "老师撞课", "student_conflict": "学生撞课", "room_conflict": "教室撞课",
             "chain": "连堂过长", "daily": "单日超限", "hours": "营业时间外"}

DISCLAIM = ("冲突只按这份课表里的时间算；调课前还要跟老师、学生或家长确认。课时费只按课时数 × 单价算，"
            "不含满勤奖、试听、请假扣减。")


# ---------- 通用小工具 ----------

def dw(s):
    """显示宽度：中文算 2"""
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max(dw(h), *(dw(r[i]) for r in rows)) if rows else dw(h) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0)) for i, v in enumerate(r)))


def fmt_yuan(x):
    x = float(x or 0)
    return f"{x:,.0f}" if abs(x - round(x)) < 1e-6 else f"{x:,.2f}"


def fmt_num(x, nd=0):
    return "—" if x is None else f"{x:,.{nd}f}"


def hm(m):
    if m is None:
        return "—"
    return f"{m // 60:02d}:{m % 60:02d}"


def rng(a, b):
    return f"{hm(a)}–{hm(b)}"


def disp(v, fallback="（未填）"):
    v = (v or "").strip()
    return v or fallback


def dl(L):
    """星期 + 日期（有日期才带）"""
    s = WEEK.get(L.get("day"), "—")
    if L.get("date"):
        s += f" {L['date']:%Y-%m-%d}"
    return s


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers):
    """按表头认列：先精确匹配，再按最长别名匹配"""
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


def find_header(rows):
    """在前 15 行里找最像表头的一行：要有开始时间，并且至少有老师或学生"""
    best = None
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r or [])
        if "start" not in cols and "teacher" not in cols:
            continue
        if "teacher" not in cols and "student" not in cols:
            continue
        score = len(cols) + (2 if "end" in cols else 0) + (1 if ("weekday" in cols or "date" in cols) else 0)
        if best is None or score > best[0]:
            best = (score, i, cols)
    return (best[1], best[2]) if best else (None, {})


# ---------- 读文件 ----------

def read_rows(f, sheet=None):
    """读成二维表；返回 (行, sheet 名, 类型)"""
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)], "CSV", "csv"
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：先用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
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
        best = None
        for name in names:
            ws = wb[name]
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            if len(rows) > 20000:
                rows = rows[:20000]
            if not rows:
                continue
            _, cols = find_header(rows)
            if not cols:
                continue
            score = len(cols) + (2 if "start" in cols else 0) + (1 if "teacher" in cols else 0)
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError("这个 Excel 是空的，或者没有一张表像课表（要有老师/学生、开始时间这类列）")
        return best[2], best[1], "xlsx"
    finally:
        wb.close()


# ---------- 时间、星期、日期 ----------

CN_DIGITS = {"零": 0, "〇": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4,
             "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}

PERIODS = (("上午", 0), ("早上", 0), ("早晨", 0), ("清晨", 0), ("凌晨", 0), ("中午", 12),
           ("下午", 12), ("傍晚", 12), ("晚上", 12), ("晚间", 12), ("夜里", 12), ("晚", 12))

WD_CH = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "日": 7, "天": 7, "七": 7,
         "1": 1, "2": 2, "3": 3, "4": 4, "5": 5, "6": 6, "7": 7, "0": 7}
WD_EN = {"mon": 1, "monday": 1, "tue": 2, "tues": 2, "tuesday": 2, "wed": 3, "weds": 3, "wednesday": 3,
         "thu": 4, "thur": 4, "thurs": 4, "thursday": 4, "fri": 5, "friday": 5,
         "sat": 6, "saturday": 6, "sun": 7, "sunday": 7}


def cn_to_int(s):
    if not s:
        return None
    if s.isdigit():
        return int(s)
    if s == "十":
        return 10
    if "十" in s:
        a, _, b = s.partition("十")
        tens = CN_DIGITS.get(a, 1) if a else 1
        ones = CN_DIGITS.get(b, 0) if b else 0
        return tens * 10 + ones
    return CN_DIGITS.get(s) if len(s) == 1 else None


def parse_time(v):
    """容错认时间：9:00、09:00、9点、上午9点、下午2点半、9点30分、九点、Excel 时间格式都行。
    返回从 0 点起的分钟数；认不出返回 None。"""
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.hour * 60 + v.minute
    if isinstance(v, time):
        return v.hour * 60 + v.minute
    if isinstance(v, timedelta):
        return int(round(v.total_seconds() / 60)) % 1440
    if isinstance(v, (int, float)):
        f = float(v)
        if 0 <= f < 1:
            return int(round(f * 1440)) % 1440
        frac = f - int(f)
        if frac > 1e-9:
            return int(round(frac * 1440)) % 1440
        if 0 <= f <= 24:
            return int(f * 60)
        return None

    s = unicodedata.normalize("NFKC", str(v)).strip()
    if not s:
        return None
    s = (s.replace("：", ":").replace("．", ".").replace("。", ".")
         .replace("时", "点").replace("點", "点").replace("–", "-").replace("—", "-").replace("～", "~"))
    if re.search(r"[-~至到]", s):
        s = re.split(r"[-~至到]", s)[0].strip()

    add = None
    low = s.lower()
    for k, a in PERIODS:
        if low.startswith(k):
            add, s = a, s[len(k):].strip()
            break
    if add is None:
        m = re.search(r"(am|pm)$", low)
        if m:
            add = 0 if m.group(1) == "am" else 12
            s = s[:m.start()].strip()
    if not s:
        return None

    h = mi = None
    m = re.match(r"^(\d{1,2})\s*:\s*(\d{1,2})", s)
    if m:
        h, mi = int(m.group(1)), int(m.group(2))
    else:
        m = re.match(r"^(\d{1,2})\s*点?\s*(半|一刻|三刻|\d{1,2}|[一二三四五六七八九十]{1,3})?\s*分?", s)
        if m:
            h = int(m.group(1))
            g = m.group(2)
            if not g:
                mi = 0
            elif g == "半":
                mi = 30
            elif g == "一刻":
                mi = 15
            elif g == "三刻":
                mi = 45
            else:
                n = cn_to_int(g)
                if n is None:
                    return None
                mi = n
        else:
            m = re.match(r"^([一二三四五六七八九十两零〇]{1,3})\s*点\s*(半|一刻|三刻|[一二三四五六七八九十]{1,3})?\s*分?",
                         s)
            if not m:
                return None
            h = cn_to_int(m.group(1))
            g = m.group(2)
            if not g:
                mi = 0
            elif g == "半":
                mi = 30
            elif g == "一刻":
                mi = 15
            elif g == "三刻":
                mi = 45
            else:
                mi = cn_to_int(g)
            if h is None or mi is None:
                return None

    if not (0 <= h <= 24 and 0 <= mi < 60):
        return None
    if h == 24 and mi:
        return None
    if add == 12 and h < 12:
        h += 12
    elif add == 0 and h == 12:
        h = 0
    return h * 60 + mi


def split_range(v):
    """「09:00-10:30」「9点至10点半」拆成两段；拆不开返回 None"""
    s = unicodedata.normalize("NFKC", str(v or "")).strip()
    parts = re.split(r"\s*(?:[-~至到]|to)\s*", s, maxsplit=1)
    if len(parts) == 2 and parts[0].strip() and parts[1].strip():
        return parts[0].strip(), parts[1].strip()
    return None


def has_time_range(rows, hrow, cols):
    """只有一列时间、写成 09:00-10:30 的课表也算有开始和结束"""
    i = cols.get("start")
    if i is None:
        return False
    for r in rows[hrow + 1:]:
        v = r[i] if i < len(r) else None
        if isinstance(v, str) and split_range(v):
            return True
    return False


def parse_weekday(v):
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.isoweekday()
    if isinstance(v, date):
        return v.isoweekday()
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        n = int(v)
        if 1 <= n <= 7:
            return n
        return 7 if n == 0 else None
    s = unicodedata.normalize("NFKC", str(v)).strip().lower()
    if not s:
        return None
    m = re.search(r"(?:周|星期|礼拜)\s*([一二三四五六日天七0-7])", s)
    if m:
        return WD_CH.get(m.group(1))
    if s in WD_EN:
        return WD_EN[s]
    if len(s) == 1 and s in WD_CH:
        return WD_CH[s]
    if s.isdigit():
        n = int(s)
        return n if 1 <= n <= 7 else (7 if n == 0 else None)
    return None


def parse_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = str(v or "").strip()
    if not s:
        return None
    s = s.replace("年", "-").replace("月", "-").replace("日", "").replace("/", "-").replace(".", "-")
    m = re.search(r"(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if not m:
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


# ---------- 解析课表 ----------

def clean(v):
    if v is None:
        return ""
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def parse_schedule(rows, hrow, cols):
    """返回 (课, 行级问题, 完全重复的行)。
    行级问题：{"level","row","what","fix","skip"}；skip=True 表示这行没排进课表。"""
    lessons, problems, dups = [], [], []
    seen = {}
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx] or []
        if all(c is None or str(c).strip() == "" for c in r):
            continue
        rn = idx + 1

        def get(role):
            i = cols.get(role)
            if i is None or i >= len(r):
                return None
            return r[i]

        first = str(r[0] if r else "").strip()
        if re.match(r"^(合\s*计|总\s*计|小\s*计)", first) or re.match(r"^(合\s*计|总\s*计|小\s*计)", clean(get("teacher"))):
            continue

        teacher = clean(get("teacher"))
        student = clean(get("student"))
        room = clean(get("classroom"))
        course = clean(get("course"))
        raw_s, raw_e = get("start"), get("end")

        if ("end" not in cols or parse_time(raw_e) is None) and isinstance(raw_s, str):
            parts = split_range(raw_s)
            if parts:
                raw_s, raw_e = parts

        s, e = parse_time(raw_s), parse_time(raw_e)
        if s is None or e is None:
            problems.append({"level": "✘", "row": rn, "skip": True,
                             "what": f"时间认不出：开始「{clean(raw_s) or '空'}」结束「{clean(raw_e) or '空'}」",
                             "fix": "改成 9:00、09:00、上午9点、下午2点半、9点30分 这类写法；开始和结束分两列写。"})
            continue

        dt = parse_date(get("date")) if "date" in cols else None
        wd = parse_weekday(get("weekday")) if "weekday" in cols else None
        if dt is not None:
            if wd is not None and wd != dt.isoweekday():
                problems.append({"level": "⚠", "row": rn, "skip": False,
                                 "what": f"星期写「{WEEK.get(wd)}」，日期 {dt:%Y-%m-%d} 是{WEEK[dt.isoweekday()]}",
                                 "fix": "两个统一一下；plan 按日期算星期。"})
            wd = dt.isoweekday()
        if wd is None:
            problems.append({"level": "✘", "row": rn, "skip": True,
                             "what": f"星期认不出：{clean(get('weekday')) or '空'}",
                             "fix": "写周一、星期二、周3 都行；没有星期列就加一列「日期」，按日期推星期。"})
            continue
        if e <= s:
            problems.append({"level": "✘", "row": rn, "skip": True,
                             "what": f"起止颠倒：{hm(s)} 开始、{hm(e)} 结束",
                             "fix": "把结束时间改到晚于开始时间；跨午夜的课拆成两行，分别写两天。"})
            continue

        if not teacher:
            problems.append({"level": "⚠", "row": rn, "skip": False,
                             "what": "老师空着", "fix": "补上老师姓名，不然查不了老师撞课，课时费也没法算。"})
        if not student:
            problems.append({"level": "⚠", "row": rn, "skip": False,
                             "what": "学生空着", "fix": "补上学生姓名，不然查不了学生撞课。"})
        if "classroom" not in cols:
            pass
        elif not room:
            problems.append({"level": "⚠", "row": rn, "skip": False,
                             "what": "教室空着", "fix": "补上教室，不然查不了教室撞课，周课表里这一格也没法排。"})

        key = (teacher, student, room, wd, s, e, course)
        if key in seen:
            dups.append((rn, seen[key]))
            continue
        seen[key] = rn

        lessons.append({"row": rn, "teacher": teacher, "student": student, "room": room,
                        "course": course, "day": wd, "start": s, "end": e,
                        "date": dt, "daykey": f"d{dt.isoformat()}" if dt else f"w{wd}",
                        "raw_start": clean(raw_s), "raw_end": clean(raw_e)})
    return lessons, problems, dups


# ---------- 查冲突 ----------

def overlap(a, b):
    return a["daykey"] == b["daykey"] and a["start"] < b["end"] and b["start"] < a["end"]


def free_slot(L, lessons, open_m, close_m):
    """给 L 找一个老师、学生、教室都空着的时段；同一天的同一时刻优先，再逐半小时往后找。
    返回 (星期标签, 开始分钟)；找不到返回 None。"""
    dur = max(L["end"] - L["start"], 30)
    for k in range(1, 8):
        if L.get("date"):
            nd = L["date"] + timedelta(days=k)
            d, key, label = nd.isoweekday(), f"d{nd.isoformat()}", f"{WEEK[nd.isoweekday()]} {nd:%Y-%m-%d}"
        else:
            d = (L["day"] - 1 + k) % 7 + 1
            key, label = f"w{d}", WEEK[d]
        cands = [L["start"]] + [t for t in range(open_m, close_m - dur + 1, 30) if t != L["start"]]
        for t in cands:
            if t < open_m or t + dur > close_m:
                continue
            busy = False
            for o in lessons:
                if o is L or o["daykey"] != key:
                    continue
                if not (o["start"] < t + dur and t < o["end"]):
                    continue
                if ((L["teacher"] and o["teacher"] == L["teacher"])
                        or (L["student"] and o["student"] == L["student"])
                        or (L["room"] and o["room"] == L["room"])):
                    busy = True
                    break
            if not busy:
                return label, t
    return None


def free_room(L, lessons):
    for r in sorted({o["room"] for o in lessons if o["room"]}):
        if r == L["room"]:
            continue
        if not any(o is not L and o["room"] == r and o["daykey"] == L["daykey"]
                   and o["start"] < L["end"] and L["start"] < o["end"] for o in lessons):
            return r
    return None


def ldesc(L):
    return (f"{disp(L['teacher'])} 的{L['course'] or '课'}（{disp(L['student'])}，{disp(L['room'])}）"
            f"排在 {dl(L)} {rng(L['start'], L['end'])}，课表第 {L['row']} 行")


def build_conflict(kind, name, a, b, lessons, open_m, close_m):
    day = WEEK.get(a["day"], "—")
    if a.get("date"):
        day += f" {a['date']:%Y-%m-%d}"
    ov = min(a["end"], b["end"]) - max(a["start"], b["start"])
    start, end = min(a["start"], b["start"]), max(a["end"], b["end"])

    if kind == "teacher":
        title = "老师撞课"
        what = (f"{name} 同一时段要上两节课：① {rng(a['start'], a['end'])} {disp(a['student'])}·{a['course'] or '课'}"
                f"（{disp(a['room'])}）　② {rng(b['start'], b['end'])} {disp(b['student'])}·{b['course'] or '课'}"
                f"（{disp(b['room'])}），重叠 {ov} 分钟。")
        who = (f"{name}（老师）；学生 {disp(a['student'])}、{disp(b['student'])}；"
               f"教室 {disp(a['room'])}、{disp(b['room'])}；课表第 {a['row']}、{b['row']} 行")
        who_short = f"{name}（老师）"
        move, dur = b, b["end"] - b["start"]
        slot = free_slot(move, lessons, open_m, close_m)
        if slot:
            fix = (f"把 ② {disp(b['student'])} 的{b['course'] or '课'}（{rng(b['start'], b['end'])}）挪到 "
                   f"{slot[0]} {rng(slot[1], slot[1] + dur)}：那个时段 {name}、{disp(b['student'])}、"
                   f"{disp(b['room'])} 都空着。或者把 ① 提前、② 推后，两节之间留 10 分钟课间。")
        else:
            fix = (f"本周找不到 {name} 同时空着的时段：换一位老师带其中一节，或者把其中一节停一次、改到下周。")
    elif kind == "student":
        title = "学生撞课"
        what = (f"{name} 同一时段被排了两节课：① {rng(a['start'], a['end'])} {disp(a['teacher'])}·"
                f"{a['course'] or '课'}（{disp(a['room'])}）　② {rng(b['start'], b['end'])} {disp(b['teacher'])}·"
                f"{b['course'] or '课'}（{disp(b['room'])}），重叠 {ov} 分钟。")
        who = (f"{name}（学生）；老师 {disp(a['teacher'])}、{disp(b['teacher'])}；"
               f"教室 {disp(a['room'])}、{disp(b['room'])}；课表第 {a['row']}、{b['row']} 行")
        who_short = f"{name}（学生）"
        move, dur = b, b["end"] - b["start"]
        slot = free_slot(move, lessons, open_m, close_m)
        if slot:
            fix = (f"把 ② {disp(b['teacher'])} 的{b['course'] or '课'}（{rng(b['start'], b['end'])}）挪到 "
                   f"{slot[0]} {rng(slot[1], slot[1] + dur)}：那个时段 {name}、{disp(b['teacher'])}、"
                   f"{disp(b['room'])} 都不冲突。也可以让家长在两节里选一节。")
        else:
            fix = (f"本周找不到 {name} 同时空着的时段：跟家长确认取消哪一节，或者把其中一节改成线上/补课。")
    else:
        title = "教室撞课"
        what = (f"{name} 同一时段排了两节课：① {rng(a['start'], a['end'])} {disp(a['teacher'])}·"
                f"{a['course'] or '课'}（{disp(a['student'])}）　② {rng(b['start'], b['end'])} "
                f"{disp(b['teacher'])}·{b['course'] or '课'}（{disp(b['student'])}），重叠 {ov} 分钟。")
        who = (f"{name}（教室）；老师 {disp(a['teacher'])}、{disp(b['teacher'])}；"
               f"学生 {disp(a['student'])}、{disp(b['student'])}；课表第 {a['row']}、{b['row']} 行")
        who_short = f"{name}（教室）"
        other = free_room(b, lessons)
        dur = b["end"] - b["start"]
        if other:
            fix = (f"同一时段 {other} 空着：把 ② {disp(b['teacher'])} 的{b['course'] or '课'}换到 {other}，"
                   f"时间不用动。或者把 ① 换到 {other}，看哪位老师更方便。")
        else:
            slot = free_slot(b, lessons, open_m, close_m)
            if slot:
                fix = (f"这个时段没有空教室，把 ② 挪到 {slot[0]} {rng(slot[1], slot[1] + dur)}："
                       f"教室、老师和学生都空着。")
            else:
                fix = "这个时段没有空教室、本周也找不到别的空档：跟老师商量换时间，或者加开一间教室。"

    return {"kind": f"{kind}_conflict", "level": "✘", "title": title, "day": a["day"],
            "day_label": day, "start": start, "end": end, "what": what, "who": who,
            "who_short": who_short, "fix": fix, "refs": [a, b]}


def conflict_issues(lessons, kind, open_m, close_m):
    out = []
    groups = {}
    for L in lessons:
        v = L.get(kind)
        if v:
            groups.setdefault(v, []).append(L)
    for name, ls in groups.items():
        ls = sorted(ls, key=lambda x: (x["daykey"], x["start"], x["end"]))
        for i, a in enumerate(ls):
            for b in ls[i + 1:]:
                if b["daykey"] != a["daykey"]:
                    break
                if b["start"] >= a["end"]:
                    break
                out.append(build_conflict(kind, name, a, b, lessons, open_m, close_m))
    return out


def chain_issues(lessons):
    out = []
    groups = {}
    for L in lessons:
        if L["teacher"]:
            groups.setdefault(L["teacher"], []).append(L)
    for teacher, ls in groups.items():
        by_day = {}
        for L in ls:
            by_day.setdefault(L["daykey"], []).append(L)
        for _, day_ls in by_day.items():
            day_ls.sort(key=lambda x: (x["start"], x["end"]))
            chain = []
            def flush():
                if len(chain) <= CHAIN_LIMIT:
                    return
                first, last = chain[0], chain[-1]
                out.append({
                    "kind": "chain", "level": "⚠", "title": "连堂过长", "day": first["day"],
                    "day_label": dl(first), "start": first["start"], "end": last["end"],
                    "what": (f"{teacher} 在{dl(first)}从 {hm(first['start'])} 到 {hm(last['end'])} 连着 "
                             f"{len(chain)} 节，中间没有 10 分钟以上休息。"),
                    "who": f"{teacher}（老师）；连着的课：" + "、".join(
                        f"{rng(x['start'], x['end'])} {disp(x['student'])}·{x['course'] or '课'}" for x in chain)
                           + f"；课表第 {'、'.join(str(x['row']) for x in chain)} 行",
                    "who_short": f"{teacher}（老师）",
                    "fix": (f"把第 {CHAIN_LIMIT + 1} 节（{disp(chain[CHAIN_LIMIT]['student'])}·"
                            f"{chain[CHAIN_LIMIT]['course'] or '课'}，{hm(chain[CHAIN_LIMIT]['start'])}）"
                            f"挪到本周别的时段；老师连堂最多 {CHAIN_LIMIT} 节，第 4 节之后至少空一节课。"),
                    "refs": list(chain)})
            for L in day_ls:
                if chain and L["start"] - chain[-1]["end"] <= GAP:
                    chain.append(L)
                else:
                    flush()
                    chain = [L]
            flush()
    return out


def daily_issues(lessons, max_daily):
    out = []
    counts = {}
    for L in lessons:
        if L["teacher"]:
            counts.setdefault((L["teacher"], L["daykey"]), []).append(L)
    for (teacher, _), ls in counts.items():
        if len(ls) <= max_daily:
            continue
        ls.sort(key=lambda x: x["start"])
        cur = ls[0]["day"]
        # 老师本周别的哪天课最少，建议往哪挪（不算当天）
        per_day = {}
        for x in lessons:
            if x["teacher"] == teacher and x["day"] != cur:
                per_day[x["day"]] = per_day.get(x["day"], 0) + 1
        if per_day:
            target = min(per_day, key=lambda d: (per_day[d], d))
            tail = f"把当天后 {len(ls) - max_daily} 节挪到{WEEK[target]}（那天现在只有 {per_day[target]} 节），或者调给别的老师。"
        else:
            tail = f"把当天后 {len(ls) - max_daily} 节调给别的老师，或者另开一个上课日。"
        out.append({
            "kind": "daily", "level": "⚠", "title": "单日超限", "day": ls[0]["day"],
            "day_label": dl(ls[0]), "start": ls[0]["start"], "end": ls[-1]["end"],
            "what": (f"{teacher} 在{dl(ls[0])}排了 {len(ls)} 节，超过单日上限 {max_daily} 节"
                     f"（{rng(ls[0]['start'], ls[-1]['end'])}）。"),
            "who": f"{teacher}（老师）；当天课时：" + "、".join(
                f"{hm(x['start'])} {disp(x['student'])}" for x in ls) + f"；课表第 {'、'.join(str(x['row']) for x in ls)} 行",
            "who_short": f"{teacher}（老师）",
            "fix": tail,
            "refs": list(ls)})
    return out


def hours_issues(lessons, open_m, close_m):
    out = []
    for L in lessons:
        if L["start"] >= open_m and L["end"] <= close_m:
            continue
        out.append({
            "kind": "hours", "level": "✘", "title": "营业时间外", "day": L["day"],
            "day_label": dl(L), "start": L["start"], "end": L["end"],
            "what": (f"{ldesc(L)}，不在营业时间 {rng(open_m, close_m)} 内。"),
            "who": f"{disp(L['teacher'])}（老师）；{disp(L['student'])}；{disp(L['room'])}；课表第 {L['row']} 行",
            "who_short": f"{disp(L['teacher'])}（老师）",
            "fix": (f"跟老师和家长确认后改到 {rng(open_m, close_m)} 之内；如果确实要加早班/晚班，"
                    f"把营业时间放宽后重跑：plan 课表.xlsx --open 07:00 --close 22:00。"),
            "refs": [L]})
    return out


def make_issues(lessons, open_m, close_m, max_daily):
    issues = []
    issues += conflict_issues(lessons, "teacher", open_m, close_m)
    issues += conflict_issues(lessons, "student", open_m, close_m)
    issues += conflict_issues(lessons, "room", open_m, close_m)
    issues += chain_issues(lessons)
    issues += daily_issues(lessons, max_daily)
    issues += hours_issues(lessons, open_m, close_m)
    issues.sort(key=lambda it: (it["day"], it["start"], ["teacher_conflict", "student_conflict", "room_conflict",
                                                          "chain", "daily", "hours"].index(it["kind"])))
    return issues


# ---------- 课时统计 ----------

def teacher_stats(lessons):
    st = {}
    for L in lessons:
        k = L["teacher"] or "（未填）"
        s = st.setdefault(k, {"n": 0, "days": set(), "students": set(), "rooms": set(),
                              "start": None, "end": None})
        s["n"] += 1
        s["days"].add(L["daykey"])
        if L["student"]:
            s["students"].add(L["student"])
        if L["room"]:
            s["rooms"].add(L["room"])
        s["start"] = L["start"] if s["start"] is None else min(s["start"], L["start"])
        s["end"] = L["end"] if s["end"] is None else max(s["end"], L["end"])
    return st


def issues_by_teacher(issues):
    """一条问题里涉及到的老师各计 1 次（同一冲突不重复计）"""
    cnt = {}
    for it in issues:
        for name in {L["teacher"] for L in it.get("refs", []) if L["teacher"]}:
            cnt[name] = cnt.get(name, 0) + 1
    return cnt


# ---------- 周课表.xlsx ----------

def week_xlsx(out, lessons, issues, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    conf_ids = {id(L) for it in issues for L in it.get("refs", [])}
    conf_count = sum(1 for it in issues if it["kind"].endswith("_conflict"))
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    wb = Workbook()
    ws = wb.active
    ws.title = "周课表"
    ws.merge_cells("A1:H1")
    ws["A1"] = f"周课表｜{len(lessons)} 节课｜撞课 {conf_count} 处（红底）"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24

    for j, h in enumerate(["时段"] + [WEEK[d] for d in range(1, 8)], 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    starts = sorted({L["start"] for L in lessons})
    row = 3
    for st in starts:
        row_lessons = [L for L in lessons if L["start"] == st]
        end = max(L["end"] for L in row_lessons)
        c = ws.cell(row, 1, rng(st, end))
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
        height = 20
        for d in range(1, 8):
            cell_lessons = sorted([L for L in row_lessons if L["day"] == d],
                                  key=lambda x: (x["end"], x["teacher"]))
            c = ws.cell(row, d + 1, "")
            c.border = border
            c.alignment = Alignment(vertical="center", wrap_text=True)
            if cell_lessons:
                c.value = "\n".join(
                    f"{disp(L['teacher'])}·{disp(L['student'])}\n{L['course'] or '（课程空）'}｜{disp(L['room'])}"
                    for L in cell_lessons)
                height = max(height, 30 * len(cell_lessons))
                if any(id(L) in conf_ids for L in cell_lessons):
                    c.fill = PatternFill("solid", fgColor="FFC7CE")
                    c.font = Font(color="9C0006", bold=True)
        ws.row_dimensions[row].height = height
        row += 1

    ws.cell(row + 1, 1, "红底 = 这段有撞课；一格多节 = 同一时段排了不止一节。").font = Font(color="808080", size=9)
    ws.column_dimensions["A"].width = 15
    for j in range(2, 9):
        ws.column_dimensions[get_column_letter(j)].width = 24
    ws.freeze_panes = "B3"

    # 冲突明细
    ws2 = wb.create_sheet("冲突明细")
    for j, h in enumerate(["序号", "类型", "星期", "时段", "涉及谁", "撞在哪", "怎么调"], 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center")
    for i, it in enumerate(issues, 2):
        vals = [i - 1, it["title"], it["day_label"], rng(it["start"], it["end"]),
                it["who_short"], it["what"], it["fix"]]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=(j >= 5))
            if it["level"] == "✘" and j == 2:
                c.font = Font(color="9C0006", bold=True)
    for j, w in enumerate([6, 12, 18, 14, 18, 58, 58], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"

    # 说明
    ws3 = wb.create_sheet("说明")
    lines = [
        ("周课表说明", True),
        (f"课表来源：{meta['source']}", False),
        (f"统计范围：{meta['period']}", False),
        ("", False),
        ("· 行是开始时间，列是星期几；一格里的写法是「老师·学生／课程｜教室」。", False),
        ("· 红底格表示这一格至少有一节课和别人撞了老师、学生或教室，详见「冲突明细」。", False),
        ("· 如果课表里带「日期」且跨了多周，这里按星期几合并展示；查冲突是按具体日期分别算的。", False),
        ("· 这张表只按课表里的时间排，不判断老师能力、教室容量、学生水平。", False),
        (DISCLAIM, False),
    ]
    for i, (t, bold) in enumerate(lines, 1):
        c = ws3.cell(i, 1, t)
        c.font = Font(bold=bold, size=12 if bold else 10)
        c.alignment = Alignment(vertical="top", wrap_text=True)
    ws3.column_dimensions["A"].width = 100

    wb.save(str(out))


# ---------- 课时统计.xlsx ----------

def stats_xlsx(out, lessons, issues, stats, rate, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "老师课时"
    head = ["老师", "课时数", "课时费（元）", "上课天数", "日均课时", "最早开始", "最晚结束",
            "学生数", "教室数", "问题数"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    cnt = issues_by_teacher(issues)
    order = sorted(stats.items(), key=lambda kv: (-kv[1]["n"], kv[0]))
    for i, (name, s) in enumerate(order, 2):
        days = len(s["days"])
        ws.cell(i, 1, name)
        ws.cell(i, 2, s["n"])
        ws.cell(i, 3, round(s["n"] * rate, 2)).number_format = "#,##0.00"
        ws.cell(i, 4, days)
        ws.cell(i, 5, round(s["n"] / days, 1) if days else 0)
        ws.cell(i, 6, hm(s["start"]))
        ws.cell(i, 7, hm(s["end"]))
        ws.cell(i, 8, len(s["students"]))
        ws.cell(i, 9, len(s["rooms"]))
        ws.cell(i, 10, cnt.get(name, 0))
        for j in range(1, 11):
            ws.cell(i, j).alignment = Alignment(horizontal="center" if j > 1 else "left")
    total_row = len(order) + 2
    ws.cell(total_row, 1, "合计").font = Font(bold=True)
    ws.cell(total_row, 2, len(lessons)).font = Font(bold=True)
    ws.cell(total_row, 3, round(len(lessons) * rate, 2)).number_format = "#,##0.00"
    ws.cell(total_row, 3).font = Font(bold=True)
    ws.cell(total_row, 4, len({L["daykey"] for L in lessons})).font = Font(bold=True)
    ws.cell(total_row, 10, len(issues)).font = Font(bold=True)
    for j, w in enumerate([12, 9, 13, 10, 10, 10, 10, 9, 9, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    # 按星期
    ws2 = wb.create_sheet("按星期")
    for j, h in enumerate(["老师"] + [WEEK[d] for d in range(1, 8)] + ["合计"], 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, (name, s) in enumerate(order, 2):
        ws2.cell(i, 1, name)
        tot = 0
        for d in range(1, 8):
            n = sum(1 for L in lessons if (L["teacher"] or "（未填）") == name and L["day"] == d)
            ws2.cell(i, d + 1, n or None)
            tot += n
        ws2.cell(i, 9, tot).font = Font(bold=True)
        for j in range(1, 10):
            ws2.cell(i, j).alignment = Alignment(horizontal="center" if j > 1 else "left")
    for j, w in enumerate([12] + [8] * 7 + [8], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "B2"

    # 课时明细
    ws3 = wb.create_sheet("课时明细")
    head3 = ["星期", "日期", "开始", "结束", "时长（分钟）", "老师", "学生", "教室", "课程", "课时费（元）"]
    for j, h in enumerate(head3, 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, L in enumerate(sorted(lessons, key=lambda x: (x["day"], x["start"], x["teacher"])), 2):
        vals = [WEEK[L["day"]], f"{L['date']:%Y-%m-%d}" if L["date"] else "", hm(L["start"]), hm(L["end"]),
                L["end"] - L["start"], disp(L["teacher"]), disp(L["student"]), disp(L["room"]),
                L["course"], round(rate, 2)]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(i, j, v)
            c.alignment = Alignment(horizontal="center" if j in (1, 2, 3, 4, 5, 10) else "left")
            if j == 10:
                c.number_format = "#,##0.00"
    for j, w in enumerate([8, 12, 8, 8, 12, 10, 10, 10, 16, 12], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ws3.freeze_panes = "A2"

    # 说明
    ws4 = wb.create_sheet("说明")
    lines = [
        ("课时统计说明", True),
        (f"课表来源：{meta['source']}", False),
        (f"统计范围：{meta['period']}", False),
        (f"课时费：每节 {fmt_yuan(rate)} 元 × 课时数（合计 {fmt_yuan(len(lessons) * rate)} 元）。", False),
        ("· 一节课算 1 课时，按课表行数统计；同一天同一老师多节就多加几节。", False),
        ("· 不含满勤奖、试听、请假扣减、路补；有这些要另算。", False),
        ("· 问题数 = 这份课表里跟这位老师有关的冲突、连堂、超限条数（同一冲突计 1 条）。", False),
        (DISCLAIM, False),
    ]
    for i, (t, bold) in enumerate(lines, 1):
        c = ws4.cell(i, 1, t)
        c.font = Font(bold=bold, size=12 if bold else 10)
        c.alignment = Alignment(vertical="top", wrap_text=True)
    ws4.column_dimensions["A"].width = 100

    wb.save(str(out))


# ---------- 冲突清单.docx ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.4)

    def run(self, p, text, size=11, font="宋体", bold=False, color=None):
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        r = p.add_run("" if text is None else str(text))
        r.font.name = "Times New Roman"
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r.font.size = Pt(size)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor(*color)
        return r

    def p(self, text="", size=11, font="宋体", bold=False, center=False, before=0, after=2, color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.4
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9.5):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


def conflict_docx(out, lessons, issues, stats, rate, meta, open_m, close_m, problems):
    d = Doc()
    d.p("排课冲突清单", 20, "黑体", True, center=True, after=2)
    d.p(f"{meta['period']}　｜　{len(lessons)} 节课　｜　{len(issues)} 条问题　｜　数据来源：{meta['source']}",
        9.5, color=(110, 110, 110), center=True, after=10)

    conf = [it for it in issues if it["kind"].endswith("_conflict")]
    other = [it for it in issues if not it["kind"].endswith("_conflict")]

    d.h("一、总览")
    n_teacher = len({L["teacher"] for L in lessons if L["teacher"]})
    n_student = len({L["student"] for L in lessons if L["student"]})
    n_room = len({L["room"] for L in lessons if L["room"]})
    total_h = sum(L["end"] - L["start"] for L in lessons) / 60
    d.p(f"这份课表有 {len(lessons)} 节课、{total_h:.1f} 小时，涉及 {n_teacher} 位老师、{n_student} 位学生、"
        f"{n_room} 间教室。", 11, after=3)
    if conf:
        kinds = {}
        for it in conf:
            kinds[it["title"]] = kinds.get(it["title"], 0) + 1
        d.p("撞课 " + f"{len(conf)} 处：" + "、".join(f"{k} {v}" for k, v in kinds.items()) + "。", 11, after=3)
    else:
        d.p("没有撞课：同一老师、同一学生、同一教室都没有在同一时段被排两节。", 11, after=3)
    if other:
        kinds = {}
        for it in other:
            kinds[it["title"]] = kinds.get(it["title"], 0) + 1
        d.p("另有规则提醒 " + f"{len(other)} 条：" + "、".join(f"{k} {v}" for k, v in kinds.items()) + "。", 11, after=3)
    else:
        d.p(f"也没有连堂超过 {CHAIN_LIMIT} 节、单日超过 {meta['max_daily']} 节、落在营业时间外的情况。", 11, after=3)
    d.p(f"课时费按每节 {fmt_yuan(rate)} 元算，合计 {fmt_yuan(len(lessons) * rate)} 元。", 11, after=3)

    d.h("二、问题总览")
    if issues:
        rows = [[str(i), it["title"], it["day_label"], rng(it["start"], it["end"]), it["who_short"]]
                for i, it in enumerate(issues, 1)]
        d.table(["序号", "类型", "星期", "时段", "涉及谁"], rows, [1.2, 3.0, 2.6, 3.2, 6.2])
        d.hint("✘ 是必须改的；⚠ 是尽量改的。每条的做法见第三部分。")
    else:
        d.p("没有问题，这份课表可以直接用。")

    d.h("三、逐条说明（撞在哪、涉及谁、怎么调）")
    if issues:
        for i, it in enumerate(issues, 1):
            d.p(f"{i}. {it['title']}｜{it['day_label']} {rng(it['start'], it['end'])}", 11.5, "黑体", True,
                before=8, after=2)
            d.p("撞在哪：" + it["what"], 11, after=1)
            d.p("涉及谁：" + it["who"], 11, after=1)
            d.p("怎么调：" + it["fix"], 11, after=1)
    else:
        d.p("没有撞课，不用调。")

    if problems:
        d.h("四、数据问题（这些行要补要改）")
        rows = [[str(p["row"]), p["level"], p["what"]] for p in problems]
        d.table(["行号", "级别", "问题"], rows, [1.4, 1.4, 13.4])
        d.p("上面这些行要么没排进课表、要么按「未填」算了；改好原表再跑一次 plan，冲突和课时才会准。", 11)
        for p in problems:
            d.p(f"第 {p['row']} 行怎么补：{p['fix']}", 10.5, after=1)
    else:
        d.h("四、数据问题")
        d.p("没有：老师、学生、教室、星期、时间都读到了。", 11)

    d.h("五、老师课时")
    order = sorted(stats.items(), key=lambda kv: (-kv[1]["n"], kv[0]))
    if order:
        rows = []
        for name, s in order:
            rows.append([name, str(s["n"]), fmt_yuan(s["n"] * rate), str(len(s["days"])),
                         hm(s["start"]), hm(s["end"])])
        rows.append(["合计", str(len(lessons)), fmt_yuan(len(lessons) * rate),
                     str(len({L["daykey"] for L in lessons})), hm(min(L["start"] for L in lessons)),
                     hm(max(L["end"] for L in lessons))])
        d.table(["老师", "课时", "课时费（元）", "上课天数", "最早开始", "最晚结束"], rows,
                [3.6, 2.0, 3.0, 2.6, 2.6, 2.6])
        d.hint(f"课时费 = 课时数 × {fmt_yuan(rate)} 元/节；不含满勤、试听、请假扣减。")
    else:
        d.p("没有读到有效课时。")

    d.h("六、说明")
    for t in (f"营业时间按 {rng(open_m, close_m)} 算，单日上限 {meta['max_daily']} 节，"
              f"连堂判定是两节之间间隔不超过 {GAP} 分钟、超过 {CHAIN_LIMIT} 节提醒。",
              "冲突只按这份课表里的时间算；调课还要跟老师、学生或家长确认，再看教室设备、老师专长。",
              "同一天有多周日期时，撞课按具体日期分别算，不跨周合并。",
              "本技能只读你指定的这份课表，不上传、不联网、不调模型。"):
        d.p("· " + t)
    d.p()
    d.hint(DISCLAIM)
    d.save(out)


# ---------- 命令 ----------

def parse_hhmm(s, name):
    m = parse_time(s)
    if m is None:
        raise hk.UserError(f"{name}「{s}」认不出，写成 08:00 或 8点 这种")
    return m


def load_schedule(f, sheet):
    if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv", ".xls"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；老的 .xls 先用 Excel 或 WPS 另存为 .xlsx")
    rows, sheetname, _ = read_rows(f, sheet)
    hrow, cols = find_header(rows)
    if hrow is None:
        raise hk.UserError("没找到表头：第一行写列名（老师、学生、教室、星期、开始时间、结束时间），第二行开始写课")
    headers = rows[hrow]
    if "start" not in cols:
        raise hk.UserError("没认出开始时间列。表头写「开始时间」或「开始」，值写 9:00、上午9点 都行")
    if "end" not in cols and not has_time_range(rows, hrow, cols):
        raise hk.UserError("没认出结束时间列。表头写「结束时间」或「结束」；时间写在一列的话，"
                           "写成 09:00-10:30 这样用 - 连起来也行")
    if "weekday" not in cols and "date" not in cols:
        raise hk.UserError("没认出星期列，也没有日期列。加一列「星期」（周一/星期一/周1）或「日期」，再跑")
    if "teacher" not in cols:
        raise hk.UserError("没认出老师列。表头写「老师」「教师」「授课教师」之一，再跑")
    lessons, problems, dups = parse_schedule(rows, hrow, cols)
    if not lessons:
        raise hk.UserError("课表里没读到有效的课：看看开始/结束时间、星期是不是都写得出来（9:00、周一）")
    return headers, cols, lessons, problems, dups, sheetname, hrow


def cmd_plan(a):
    f = hk.need_file(a.file)
    rate = float(a.rate)
    if rate < 0:
        raise hk.UserError("--rate 不能是负数")
    if a.max_daily < 1:
        raise hk.UserError("--max-daily 至少是 1")
    open_m = parse_hhmm(a.open, "--open")
    close_m = parse_hhmm(a.close, "--close")
    if close_m <= open_m:
        raise hk.UserError("营业结束时间要晚于开始时间")

    headers, cols, lessons, problems, dups, sheetname, hrow = load_schedule(f, a.sheet)
    lessons.sort(key=lambda L: (L["day"], L["start"], L["teacher"]))

    issues = make_issues(lessons, open_m, close_m, a.max_daily)
    stats = teacher_stats(lessons)

    dates = sorted({L["date"] for L in lessons if L["date"]})
    if dates:
        period = f"{dates[0]:%Y-%m-%d} 至 {dates[-1]:%Y-%m-%d}" if dates[0] != dates[-1] else f"{dates[0]:%Y-%m-%d}"
    else:
        period = "按周课表（周一–周日）"

    print(f"读到：{f.name}（sheet：{sheetname}，表头第 {hrow + 1} 行，{len(lessons)} 节课）")
    print("认出：" + "　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in ROLE_ORDER if r in cols))
    print(f"期间：{period}")
    print(f"营业时间：{rng(open_m, close_m)}；单日上限 {a.max_daily} 节；"
          f"课时费 {fmt_yuan(rate)} 元/节（--rate 可改）")
    skipped = [p for p in problems if p["skip"]]
    if dups:
        print(f"跳过 {len(dups)} 行完全重复的课（第 {dups[0][0]} 行和第 {dups[0][1]} 行一样，按一节算）")
    if skipped:
        print(f"跳过 {len(skipped)} 行时间认不出的课（第 {skipped[0]['row']} 行：{skipped[0]['what']}），"
              f"用 check 看全部")
    warns = [p for p in problems if not p["skip"]]
    if warns:
        print(f"提醒 {len(warns)} 条：{'；'.join(p['what'] for p in warns[:3])}"
              + ("　…" if len(warns) > 3 else ""))

    conf = [it for it in issues if it["kind"].endswith("_conflict")]
    total_h = sum(L["end"] - L["start"] for L in lessons) / 60
    print("\n== 概览 ==")
    print(f"· {len(lessons)} 节课、{total_h:.1f} 小时；{len({L['teacher'] for L in lessons if L['teacher']})} 位老师、"
          f"{len({L['student'] for L in lessons if L['student']})} 位学生、"
          f"{len({L['room'] for L in lessons if L['room']})} 间教室。")
    print(f"· 课时费合计 {fmt_yuan(len(lessons) * rate)} 元。")
    if conf:
        kinds = {}
        for it in conf:
            kinds[it["title"]] = kinds.get(it["title"], 0) + 1
        print(f"· 撞课 {len(conf)} 处：" + "、".join(f"{k} {v}" for k, v in kinds.items()) + "。")
    else:
        print("· 撞课 0 处：老师、学生、教室都没有同一时段撞。")
    other = [it for it in issues if not it["kind"].endswith("_conflict")]
    if other:
        kinds = {}
        for it in other:
            kinds[it["title"]] = kinds.get(it["title"], 0) + 1
        print(f"· 规则提醒 {len(other)} 条：" + "、".join(f"{k} {v}" for k, v in kinds.items()) + "。")

    print(f"\n== 问题清单 {len(issues)} 条 ==")
    if issues:
        for i, it in enumerate(issues, 1):
            print(f"{it['level']} {i}. {it['title']}｜{it['day_label']} {rng(it['start'], it['end'])}")
            print(f"   撞在哪：{it['what']}")
            print(f"   涉及谁：{it['who']}")
            print(f"   怎么调：{it['fix']}")
    else:
        print("没有撞课，也没有连堂、超限、营业时间外的问题。")

    print("\n== 老师课时 ==")
    rows = []
    for name, s in sorted(stats.items(), key=lambda kv: (-kv[1]["n"], kv[0])):
        rows.append([name, str(s["n"]), fmt_yuan(s["n"] * rate), str(len(s["days"])),
                     hm(s["start"]), hm(s["end"])])
    rows.append(["合计", str(len(lessons)), fmt_yuan(len(lessons) * rate),
                 str(len({L["daykey"] for L in lessons})),
                 hm(min(L["start"] for L in lessons)), hm(max(L["end"] for L in lessons))])
    print_table(["老师", "课时", "课时费(元)", "天数", "最早", "最晚"], rows)

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    meta = {"source": f"{f.name}（sheet：{sheetname}）", "period": period, "max_daily": a.max_daily}
    week_out = hk.new_path(outdir / "周课表.xlsx")
    stats_out = hk.new_path(outdir / "课时统计.xlsx")
    doc_out = hk.new_path(outdir / "冲突清单.docx")
    week_xlsx(week_out, lessons, issues, meta)
    stats_xlsx(stats_out, lessons, issues, stats, rate, meta)
    conflict_docx(doc_out, lessons, issues, stats, rate, meta, open_m, close_m,
                  [p for p in problems if p["skip"]] + [p for p in problems if not p["skip"]])

    print("\n已出：")
    print(f"  {week_out}")
    print(f"  {stats_out}")
    print(f"  {doc_out}")
    print("\n下一步：按「怎么调」把课表改好，再跑一次 plan 复核；改完的课表要发家长群，"
          "用 hopkit-poster 做成图片。")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    f = hk.need_file(a.file)
    if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv", ".xls"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；老的 .xls 先用 Excel 或 WPS 另存为 .xlsx")
    rows, sheetname, _ = read_rows(f, a.sheet)
    hrow, cols = find_header(rows)
    if hrow is None:
        raise hk.UserError("没找到表头：第一行写列名（老师、学生、教室、星期、开始时间、结束时间），第二行开始写课")
    headers = rows[hrow]
    data_n = sum(1 for r in rows[hrow + 1:] if r and any(c is not None and str(c).strip() for c in r))
    print(f"检查：{f.name}（sheet：{sheetname}，表头第 {hrow + 1} 行，数据 {data_n} 行）")
    print("认出的列：" + ("　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in ROLE_ORDER if r in cols)
                          or "一列都没认出来"))
    print()

    issues = []  # (level, what, fix)

    if hrow > 0:
        print(f"· 表头在第 {hrow + 1} 行，前面 {hrow} 行当作标题跳过了；如果是两行表头，合并成一行更稳。\n")

    if "teacher" not in cols:
        issues.append(("✘", "没认出老师列，查不了老师撞课，课时费也没法算",
                       "加一列，表头写「老师」「教师」「授课教师」之一，一行写一个老师。"))
    if "student" not in cols:
        issues.append(("✘", "没认出学生列，查不了学生撞课",
                       "加一列「学生」或「学员」，一行写一个学生。"))
    if "classroom" not in cols:
        issues.append(("⚠", "没认出教室列，查不了教室撞课",
                       "有固定教室就加一列「教室」或「场地」；没有固定教室可以不管，但周课表里也不会有教室。"))
    if "weekday" not in cols and "date" not in cols:
        issues.append(("✘", "没认出星期列，也没有日期列",
                       "加一列「星期」，写周一、星期二、周3 都行；或者加「日期」，按日期推星期。"))
    if "start" not in cols:
        issues.append(("✘", "没认出开始时间列",
                       "加一列「开始时间」或「开始」，值写 9:00、09:00、上午9点、下午2点半 都行。"))
    if "end" not in cols and not has_time_range(rows, hrow, cols):
        issues.append(("✘", "没认出结束时间列",
                       "加一列「结束时间」或「结束」；时间写在一列的话，写成 09:00-10:30 这样用 - 连起来。"))
    if "course" not in cols:
        issues.append(("⚠", "没认出课程列（可选）",
                       "想在上课表里看到上什么课，就加一列「课程」或「科目」。"))

    row_issues, dups = [], []
    if "start" in cols and ("end" in cols or has_time_range(rows, hrow, cols)) \
            and ("weekday" in cols or "date" in cols):
        _, row_issues, dups = parse_schedule(rows, hrow, cols)
        open_m, close_m = parse_hhmm(DEFAULT_OPEN, "--open"), parse_hhmm(DEFAULT_CLOSE, "--close")
        for p in row_issues:
            issues.append((p["level"], f"第 {p['row']} 行：{p['what']}", p["fix"]))
        for rn, first in dups:
            issues.append(("⚠", f"第 {rn} 行和第 {first} 行完全一样（老师、学生、教室、星期、时间、课程都相同）",
                           "删掉重复的那行；如果确实有两节一样的课，把其中一节的开始时间改掉。"))

        lessons = [L for L in parse_schedule(rows, hrow, cols)[0]]
        for L in lessons:
            if L["start"] < open_m or L["end"] > close_m:
                issues.append(("⚠", f"第 {L['row']} 行 {L['start'] // 60:02d}:{L['start'] % 60:02d}–"
                                    f"{L['end'] // 60:02d}:{L['end'] % 60:02d} 不在默认营业时间 "
                                    f"{rng(open_m, close_m)} 内",
                               "确认是不是早班/晚班；不是的话改时间，是的话跑 plan 时加 --open / --close。"))
                break
    else:
        print("列还没齐，行级检查先跳过：把上面的列补齐，再跑一次 check。\n")

    if issues:
        for level, what, fix in issues:
            print(f"{level} {what}")
            print(f"   怎么补：{fix}")
        print()
        err = sum(1 for x in issues if x[0] == "✘")
        warn = len(issues) - err
        print(f"检查结果：{err} 个必须改的，{warn} 个提醒。")
        print("先按上面改，改完再跑一次 check；没问题了再跑 plan。")
    else:
        print("没发现问题：列齐、时间都认得、没有空老师/学生、没有重复行、时段也没颠倒。")
        print("可以直接跑：plan 课表.xlsx")

    print("\n说明：check 只看数据本身对不对，撞课和课时费要跑 plan 才算。")
    return 0


SAMPLE = [
    ("周一", "09:00", "10:00", "王老师", "张小明", "A101", "数学"),
    ("周一", "9:30", "10:30", "王老师", "周然", "C303", "语文"),
    ("周一", "11:00", "12:00", "王老师", "李小雨", "A101", "数学"),
    ("周一", "下午2点", "下午3点", "陈老师", "赵一", "B202", "英语"),
    ("周一", "15:10", "16:10", "陈老师", "赵一", "B202", "英语"),
    ("周一", "16:30", "17:30", "刘老师", "孙二", "C303", "美术"),
    ("周二", "09:00", "10:00", "陈老师", "李小雨", "B202", "英语"),
    ("周二", "14:00", "15:00", "王老师", "李小雨", "A101", "数学"),
    ("周二", "下午2点半", "下午3点半", "陈老师", "李小雨", "B202", "英语"),
    ("周二", "16:00", "17:00", "刘老师", "周然", "C303", "美术"),
    ("周三", "10:00", "11:00", "刘老师", "孙二", "C303", "美术"),
    ("周三", "16:00", "17:00", "陈老师", "赵一", "A101", "英语"),
    ("周三", "16:30", "17:30", "王老师", "张小明", "A101", "数学"),
    ("周三", "19:00", "20:00", "王老师", "周然", "B202", "语文"),
    ("周四", "09:00", "10:00", "王老师", "孙二", "C303", "数学"),
    ("周四", "10:10", "11:10", "王老师", "张小明", "C303", "数学"),
    ("周四", "11:20", "12:20", "王老师", "李小雨", "C303", "数学"),
    ("周四", "14:00", "15:00", "陈老师", "周然", "B202", "英语"),
    ("周四", "15:10", "16:10", "陈老师", "周然", "B202", "英语"),
    ("周五", "09:00", "10:00", "刘老师", "张小明", "A101", "美术"),
    ("周五", "10:10", "11:10", "刘老师", "赵一", "A101", "美术"),
    ("周五", "14:00", "15:00", "王老师", "周然", "B202", "语文"),
    ("周五", "15:10", "16:10", "王老师", "孙二", "B202", "语文"),
    ("周五", "16:20", "17:20", "王老师", "张小明", "B202", "语文"),
    ("周六", "09:00", "10:00", "陈老师", "张小明", "B202", "英语"),
    ("周六", "10:10", "11:10", "陈老师", "孙二", "B202", "英语"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "课表示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "课表"
    ws["A1"] = "示例课表（机构一周的排课，数字是编的，只用来试 check / plan）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["星期", "开始时间", "结束时间", "老师", "学生", "教室", "课程"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j in (2, 3):
                c.number_format = "@"
    for j, w in enumerate([8, 10, 10, 10, 10, 9, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(out))
    print(f"已存：{out}")
    print("这份示例里故意留了 3 处撞课，用来试 plan 能不能找出来：")
    print("  · 老师撞课：王老师 周一 09:00–10:00 和 09:30–10:30 各有一节")
    print("  · 学生撞课：李小雨 周二 14:00–15:00 和 14:30–15:30 各有一节")
    print("  · 教室撞课：A101 周三 16:00–17:00 和 16:30–17:30 都有课")
    print("\n时间故意写了几种：09:00、9:30、下午2点、下午2点半，plan 都能认。")
    print("\n接着跑：check 课表示例.xlsx　和　plan 课表示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读课表、能写周课表和课时统计")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写冲突清单")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="pk.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("plan", help="读课表，查冲突，出周课表、课时统计和冲突清单")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--max-daily", type=int, default=DEFAULT_MAX_DAILY, help="每位老师单日课时上限（默认 6 节）")
    c.add_argument("--rate", type=float, default=DEFAULT_RATE, help="每节课时费（元，默认 120）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--open", default=DEFAULT_OPEN, help="营业开始时间（默认 08:00）")
    c.add_argument("--close", default=DEFAULT_CLOSE, help="营业结束时间（默认 21:00）")
    c = s.add_parser("check", help="查课表数据：缺列、时间认不出、老师/学生空、重复行、起止颠倒")
    c.add_argument("file")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="出一份带 3 处冲突的示例课表")
    c.add_argument("--out")
    return hk.run(p, {"plan": cmd_plan, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
