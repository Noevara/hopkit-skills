"""企业培训执行：读培训需求表和学员名单，按优先级和时长排课程表、算课时人天和预算，
出 培训排期.xlsx、签到表.xlsx、评估问卷.docx（柯氏四级）、培训档案.xlsx。
全部本机算：不联网、不调模型，只读你指定的两个表，输出写到当前目录。
"""
from __future__ import annotations

import argparse
import math
import re
import sys
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# ---------- 口径 ----------

SLOT_NAME = ("上午", "下午")
SLOT_START = ("09:00", "14:00")
SLOT_HOURS = 3.0          # 每个时段 3 小时（上午 9–12，下午 14–17）
LESSON_MIN = 45           # 1 课时 = 45 分钟
HOURS_PER_DAY = 8.0       # 人天按 8 小时折算
WEEK = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")

FEE_TEACH = 2000          # 讲师费：每个时段（半天）
FEE_ROOM = 800            # 场地费：每个时段（半天）
FEE_MEAL = 50             # 餐费：每人每个上课日
BUDGET_WARN = 1.0         # 预计费用超过总预算 → 提醒
BUDGET_BAD = 1.2          # 超过总预算 20% → 报问题

PRIO = {"高": 3, "中": 2, "低": 1}
PRIO_ALIAS = {
    "高": ("高", "紧急", "重要", "最高", "优先做", "急", "必须", "p1", "3"),
    "中": ("中", "一般", "普通", "常规", "正常", "p2", "2"),
    "低": ("低", "不急", "次要", "可选", "延后", "p3", "1"),
}

COLS = {
    "dept": ("部门", "所属部门", "部门名称", "事业部", "单位"),
    "post": ("岗位", "职位", "职务", "工种"),
    "topic": ("需求主题", "培训主题", "课程名称", "课程", "主题", "培训内容", "培训项目"),
    "people": ("人数", "参训人数", "需求人数", "报名人数"),
    "hours": ("期望时长", "时长", "学时", "培训时长", "小时", "期望学时"),
    "prio": ("优先级", "紧急度", "重要程度", "优先"),
    "budget": ("预算", "预算金额", "费用预算", "培训预算", "预算总额"),
}
COLS_NEED = ("dept", "topic", "people", "hours")
ROSTER_COLS = {
    "name": ("姓名", "名字", "员工姓名", "学员"),
    "dept": ("部门", "所属部门", "部门名称", "事业部", "单位"),
    "post": ("岗位", "职位", "职务", "工种"),
    "must": ("是否必训", "必训", "是否必修", "必修", "是否必须"),
}
ROSTER_NEED = ("name", "dept")

HDR_FILL = "2E5A7A"
SUB_FILL = "E8EEF4"
WARN_FILL = "FCE4D6"


# ---------- 小工具 ----------

def _norm(s):
    """表头归一：去括号里的单位、去空白、全角括号换半角。"""
    s = "" if s is None else str(s).strip()
    s = s.replace("（", "(").replace("）", ")").replace("：", ":")
    s = re.sub(r"\(.*?\)", "", s)
    s = re.sub(r"\s+", "", s)
    return s


def fmt(x, nd=0):
    if x is None or x == "":
        return ""
    try:
        x = float(x)
    except (TypeError, ValueError):
        return str(x)
    if abs(x - round(x)) < 1e-9:
        return f"{int(round(x)):,}"
    return f"{x:,.{nd}f}"


def hours_txt(h):
    return f"{h:g}" if abs(h - round(h)) < 1e-9 else f"{h:.1f}"


def lesson_txt(h):
    v = round(h * 60 / LESSON_MIN, 2)
    return f"{v:g}"


def _add_min(t, mins):
    h, m = str(t).split(":")
    total = int(h) * 60 + int(m) + int(mins)
    return f"{total // 60:02d}:{total % 60:02d}"


def _num(v, default=None):
    if v is None:
        return default
    if isinstance(v, bool):
        return default
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "")
    if not s:
        return default
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(m.group()) if m else None


def _hours(v):
    """期望时长：小时；写「1天」按 8 小时、「半天」按 4 小时。"""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    s = str(v or "").strip().replace("小时", "").replace("个", "")
    s = s.replace("h", "").replace("H", "")
    if not s:
        return None
    if "半天" in s or s in ("半天", "半"):
        return 4.0
    mult = 1.0
    if "天" in s:
        mult = HOURS_PER_DAY
        s = s.replace("天", "")
        if "半" in s:
            return 4.0
    m = re.search(r"\d+(?:\.\d+)?", s)
    return float(m.group()) * mult if m else None


def _prio(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        n = int(round(v))
        return ({3: ("高", 3), 2: ("中", 2), 1: ("低", 1)}.get(n) or (None, 0))
    s = _norm(v).lower()
    if not s:
        return (None, 2)  # 空着按「中」排，check 会提醒
    for k, al in PRIO_ALIAS.items():
        for a in al:
            if s == a or a in s:
                return (k, PRIO[k])
    return (None, 0)


def _parse_date(s):
    raw = str(s).strip()
    t = raw.replace("/", "-").replace(".", "-")
    t = re.sub(r"[年月]", "-", t).replace("日", "")
    try:
        return datetime.strptime(t, "%Y-%m-%d").date()
    except ValueError:
        raise hk.UserError(f"--start 不是合法日期：{raw}，要写成 2026-03-02 这种格式") from None


def _next_monday(today=None):
    t = today or date.today()
    n = (7 - t.weekday()) % 7 or 7
    return t + timedelta(days=n)


def _biz_days(start, n):
    out, d = [], start
    while len(out) < n:
        if d.weekday() < 5:
            out.append(d)
        d += timedelta(days=1)
    return out


# ---------- 读表 ----------

def _rows(f, prefer=None):
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"{f.name} 打不开：{type(e).__name__}，确认是 xlsx 不是 xls 或改名过的文件") from None
    ws = None
    if prefer and prefer in wb.sheetnames:
        ws = wb[prefer]
    elif wb.sheetnames:
        ws = wb.worksheets[0]
    if ws is None:
        raise hk.UserError(f"{f.name} 里一张表都没有")
    return [list(r) for r in ws.iter_rows(values_only=True)], wb.sheetnames


def _map_header(row, cols):
    got = {}
    for j, v in enumerate(row):
        n = _norm(v)
        if not n:
            continue
        for k, al in cols.items():
            if k in got:
                continue
            if n in al or any(a in n for a in al):
                got[k] = j
                break
    return got


def _find_header(rows, cols, need):
    best, bi = {}, -1
    for i, r in enumerate(rows[:10]):
        m = _map_header(r, cols)
        if len(m) > len(best):
            best, bi = m, i
    miss = [k for k in need if k not in best]
    return best, bi, miss


def load_req(path, sheet=None):
    rows, names = _rows(path, sheet or "培训需求")
    head, hi, miss = _find_header(rows, COLS, COLS_NEED)
    if hi < 0 or not head:
        raise hk.UserError(f"{path.name} 第一张表里认不出表头，要有：部门、需求主题、人数、期望时长")
    if miss:
        cn = {"dept": "部门", "topic": "需求主题", "people": "人数", "hours": "期望时长"}
        raise hk.UserError(f"{path.name} 缺列：" + "、".join(cn[k] for k in miss)
                           + f"。表头认这些写法：{'、'.join(cn[k] for k in COLS_NEED)}")
    hint = {}
    for j, v in enumerate(rows[hi]):
        n = _norm(v)
        if j == head.get("hours") and "课时" in n:
            hint["hours_is_lesson"] = True
    out = []
    for i in range(hi + 1, len(rows)):
        r = rows[i]
        if not any(str(c).strip() for c in r if c is not None):
            continue

        def g(k):
            j = head.get(k)
            return r[j] if j is not None and j < len(r) else None

        out.append({
            "row": i + 1,
            "dept": str(g("dept") or "").strip(),
            "post": str(g("post") or "").strip(),
            "topic": str(g("topic") or "").strip(),
            "people_raw": g("people"),
            "people": _num(g("people")),
            "hours_raw": g("hours"),
            "hours": _hours(g("hours")),
            "prio_txt": _norm(g("prio")),
            "prio_pair": _prio(g("prio")),
            "budget_raw": g("budget"),
            "budget": _num(g("budget"), 0.0) or 0.0,
        })
    if not out:
        raise hk.UserError(f"{path.name} 里没有数据行：表头下面至少要有 1 门课。先跑 sample 看格式")
    return out, hint, names


def load_roster(path):
    rows, names = _rows(path, "学员名单")
    head, hi, miss = _find_header(rows, ROSTER_COLS, ROSTER_NEED)
    if hi < 0 or not head:
        raise hk.UserError(f"{path.name} 第一张表里认不出表头，至少要有：姓名、部门")
    if miss:
        cn = {"name": "姓名", "dept": "部门"}
        raise hk.UserError(f"{path.name} 缺列：" + "、".join(cn[k] for k in miss))
    people = []
    for i in range(hi + 1, len(rows)):
        r = rows[i]
        if not any(str(c).strip() for c in r if c is not None):
            continue

        def g(k):
            j = head.get(k)
            return r[j] if j is not None and j < len(r) else None

        must = _norm(g("must"))
        people.append({
            "row": i + 1,
            "name": str(g("name") or "").strip(),
            "dept": str(g("dept") or "").strip(),
            "post": str(g("post") or "").strip(),
            "must": "否" if must in ("否", "不", "选训", "n", "no", "0") else "是",
        })
    if not people:
        raise hk.UserError(f"{path.name} 里没有学员：表头下面至少要有 1 个人")
    depts = {}
    for p in people:
        if p["dept"]:
            depts.setdefault(p["dept"], []).append(p)
    return people, depts


# ---------- 校验 ----------

def validate(reqs, roster, depts, hint):
    issues = []

    def bad(kind, text):
        issues.append({"level": "bad", "kind": kind, "text": text})

    def warn(kind, text):
        issues.append({"level": "warn", "kind": kind, "text": text})

    if hint.get("hours_is_lesson"):
        warn("data", "表头写的是「课时」，本技能按小时算（1 课时 = 45 分钟）；"
                     "若你填的是课时数，请把表头改成「期望时长」并按小时填")

    seen = {}
    for c in reqs:
        r = c["row"]
        if not c["topic"]:
            bad("data", f"第 {r} 行：需求主题空着，签到表和档案里就没名字了，补一个课程名")
        if not c["dept"]:
            bad("data", f"第 {r} 行：部门空着，没法跟学员名单对上，也没法排「同部门不撞日」")
        elif c["dept"] not in depts:
            have = "、".join(sorted(depts)[:8]) or "（名单是空的）"
            bad("data", f"第 {r} 行：部门「{c['dept']}」在学员名单里没有，检查是不是写错了；名单里的部门有：{have}")
        if c["people"] is None:
            bad("data", f"第 {r} 行：人数「{c['people_raw']}」不是数字，填阿拉伯数字，比如 12")
        elif c["people"] <= 0:
            bad("data", f"第 {r} 行：人数是 {fmt(c['people'])}，得大于 0")
        elif c["dept"] in depts and c["people"] > len(depts[c["dept"]]):
            bad("data", f"第 {r} 行：需求人数 {fmt(c['people'])} 超过学员名单里「{c['dept']}」的 "
                        f"{len(depts[c['dept']])} 人，先把名单补全或把人数改小")
        if c["hours"] is None:
            bad("data", f"第 {r} 行：期望时长「{c['hours_raw']}」不是数字，按小时填，比如 6 或 1.5")
        elif c["hours"] <= 0:
            bad("data", f"第 {r} 行：期望时长是 {hours_txt(c['hours'])}，时长为 0 排不出课，至少 1 小时（可写 0.5）")
        elif c["hours"] > 40:
            warn("data", f"第 {r} 行：期望时长 {hours_txt(c['hours'])} 小时，超过一周，建议拆成几个单元分开排")
        if c["prio_pair"][0] is None:
            if c["prio_txt"]:
                warn("data", f"第 {r} 行：优先级「{c['prio_txt']}」认不出，按「中」排；写 高 / 中 / 低")
            else:
                warn("data", f"第 {r} 行：优先级空着，按「中」排")
        if c["budget"] <= 0:
            warn("data", f"第 {r} 行：预算没填或为 0，预算对比时这门课算 0 元，建议补上")
        key = (c["dept"], c["topic"])
        if key in seen:
            warn("data", f"第 {r} 行和第 {seen[key]} 行是同一门课（{c['dept']}·{c['topic']}），确认要不要合并")
        else:
            seen[key] = r

    names = {}
    for p in roster:
        if not p["name"]:
            warn("data", f"学员名单第 {p['row']} 行：姓名空着，签到表会少一行")
        elif p["name"] in names:
            warn("data", f"学员名单第 {p['row']} 行：姓名「{p['name']}」和第 {names[p['name']]} 行重名，"
                         "如果是两个人请在姓名后加部门或工号区分")
        else:
            names[p["name"]] = p["row"]
        if not p["dept"]:
            bad("data", f"学员名单第 {p['row']} 行：部门空着，这门人排不进任何部门的签到表")

    budget_total = sum(c["budget"] for c in reqs)
    try:
        courses = build_courses(reqs)
        if courses:
            _schedule(courses, _next_monday())
            dup = _conflicts(courses)
            for t in dup:
                bad("plan", t)
            total = sum(_cost(c)["total"] for c in courses)
            if budget_total > 0:
                rate = total / budget_total
                if rate > BUDGET_BAD:
                    bad("budget", f"预算超支：按口径预计 {fmt(total)} 元，总预算 {fmt(budget_total)} 元，"
                                  f"超 {fmt((rate - 1) * 100)}%（超过 20% 就建议先砍课或换场地），"
                                  "改需求表的预算或缩短时长后再排")
                elif rate > BUDGET_WARN:
                    warn("budget", f"预计费用 {fmt(total)} 元已超总预算 {fmt(budget_total)} 元 "
                                   f"{fmt((rate - 1) * 100)}%，还没到 20%，注意控制")
            else:
                warn("budget", "需求表里没填预算，没法做超支判断")
    except hk.UserError as e:
        bad("plan", str(e))
    return issues


# ---------- 排期 ----------

def build_courses(reqs):
    cs = []
    for i, c in enumerate(reqs, start=1):
        if not c["topic"] or c["people"] is None or c["hours"] is None or c["hours"] <= 0 or c["people"] <= 0:
            continue
        p, ps = c["prio_pair"]
        cs.append({
            "no": i,
            "dept": c["dept"],
            "post": c["post"],
            "topic": c["topic"],
            "people": int(round(c["people"])),
            "hours": float(c["hours"]),
            "prio": ps or 2,
            "prio_txt": p or "中",
            "budget": c["budget"],
            "row": c["row"],
            "slots": max(1, int(math.ceil(c["hours"] / SLOT_HOURS - 1e-9))),
        })
    # 优先级高的先排，同一优先级里时长长的先排（占位大，先排不容易留碎空档）
    cs.sort(key=lambda x: (-x["prio"], -x["hours"], x["no"]))
    for k, c in enumerate(cs, start=1):
        c["seq"] = k
    return cs


def _schedule(courses, start, max_days=400):
    days = _biz_days(start, max_days)
    used = {d: [None, None] for d in days}
    dept = {d: set() for d in days}
    for c in courses:
        k = c["slots"]
        done = False
        for i, d in enumerate(days):
            if c["dept"] in dept[d]:
                continue
            if k > 1 and used[d][0] is not None:
                continue  # 占两个以上时段的课从上午开，不从半天中间插进去
            picked, j, s = [], i, 0
            while len(picked) < k and j < len(days):
                dd = days[j]
                if used[dd][s] is not None:
                    s += 1
                    if s >= 2:
                        j, s = j + 1, 0
                    continue
                if picked and c["dept"] in dept[dd]:
                    j, s = j + 1, 0
                    continue
                picked.append((dd, s))
                s += 1
                if s >= 2:
                    j, s = j + 1, 0
            if len(picked) < k:
                continue
            for dd, ss in picked:
                used[dd][ss] = c
                dept[dd].add(c["dept"])
            c["at"] = picked
            done = True
            break
        if not done:
            raise hk.UserError(f"排不下：「{c['topic']}」在 {max_days} 个工作日内找不到空档，"
                               "把课程拆成几段或减少门数再试")
    for c in courses:
        rem = float(c["hours"])
        c["sess"] = []
        for d, s in c["at"]:
            h = min(SLOT_HOURS, rem)
            rem = round(rem - h, 4)
            c["sess"].append({
                "date": d, "slot": s, "start": SLOT_START[s],
                "end": _add_min(SLOT_START[s], int(round(h * 60))),
                "hours": h, "lesson": h * 60 / LESSON_MIN,
            })
        c["days"] = len({d for d, _ in c["at"]})
        c["days_all"] = sorted({d for d, _ in c["at"]})
    for c in courses:
        c["cost"] = _cost(c)
    # 排完之后按实际上课顺序重新编号：课程表、签到表、档案都按这个顺序看
    courses.sort(key=lambda c: (c["sess"][0]["date"], c["sess"][0]["slot"]))
    for k, c in enumerate(courses, start=1):
        c["seq"] = k
    return courses


def _conflicts(courses):
    """同一天同一部门两门课、同一天同一时段两门课，都算日期冲突。"""
    out = []
    day_dept = {}
    slot = {}
    for c in courses:
        for s in c.get("sess", []):
            d = s["date"]
            if s["slot"] in slot.get((d,), {}):
                out.append(f"日期冲突：{d:%Y-%m-%d} 同时段有两门课（{c['topic']}）")
            slot.setdefault(d, {})[s["slot"]] = c
            day_dept.setdefault(d, {})
            if c["dept"] in day_dept[d] and day_dept[d][c["dept"]] is not c:
                out.append(f"日期冲突：{d:%Y-%m-%d}「{c['dept']}」有两门课"
                           f"（{day_dept[d][c['dept']]['topic']}、{c['topic']}）")
            day_dept[d][c["dept"]] = c
    return list(dict.fromkeys(out))


def _cost(c):
    slots = len(c["at"])
    teach = FEE_TEACH * slots
    room = FEE_ROOM * slots
    meal = FEE_MEAL * c["people"] * c["days"]
    return {"slots": slots, "teach": teach, "room": room, "meal": meal,
            "total": teach + room + meal, "days": c["days"],
            "md": c["people"] * c["hours"] / HOURS_PER_DAY}


def totals(courses):
    return {
        "courses": len(courses),
        "slots": sum(len(c["at"]) for c in courses),
        "hours": sum(c["hours"] for c in courses),
        "lesson": sum(c["hours"] for c in courses) * 60 / LESSON_MIN,
        "md": sum(c["cost"]["md"] for c in courses),
        "teach": sum(c["cost"]["teach"] for c in courses),
        "room": sum(c["cost"]["room"] for c in courses),
        "meal": sum(c["cost"]["meal"] for c in courses),
        "total": sum(c["cost"]["total"] for c in courses),
    }


# ---------- 写 Excel ----------

def _open_wb():
    from openpyxl import Workbook
    return Workbook()


def _sheet(wb, title, header, rows, widths, first=False, note=None, freeze="A2", money=()):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    ws = wb.active if first else wb.create_sheet()
    ws.title = title
    for j, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(j)].width = w
    r0 = 1
    if note:
        ws.cell(1, 1, note).font = Font(size=9, color="777777")
        r0 = 2
    for j, h in enumerate(header, start=1):
        c = ws.cell(r0, j, h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=HDR_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    side = Side(style="thin", color="D6DEE6")
    for i, row in enumerate(rows, start=r0 + 1):
        for j, v in enumerate(row, start=1):
            c = ws.cell(i, j, v)
            c.border = Border(bottom=side)
            c.alignment = Alignment(vertical="center", wrap_text=isinstance(v, str) and len(str(v)) > 12)
            if j in money and isinstance(v, (int, float)):
                c.number_format = "#,##0"
    if freeze:
        ws.freeze_panes = f"A{r0 + 1}"
    return ws


def write_schedule(out, courses, t, budget_total, start):
    wb = _open_wb()
    _sheet(wb, "课程表",
           ["序号", "日期", "星期", "时段", "开始", "结束", "小时", "课时", "课程", "部门", "岗位", "人数", "优先级"],
           [[c["seq"], f"{s['date']:%Y-%m-%d}", WEEK[s["date"].weekday()], SLOT_NAME[s["slot"]],
             s["start"], s["end"], round(s["hours"], 2), round(s["lesson"], 2),
             c["topic"], c["dept"], c["post"], c["people"], c["prio_txt"]] for c in courses for s in c["sess"]],
           [6, 12, 7, 7, 8, 8, 7, 7, 30, 12, 14, 7, 8], first=True,
           note=f"按优先级从高到低排，同级里时长长的先排；每天上午 9:00–12:00、下午 14:00–17:00 两个时段；"
                f"同一部门尽量不排在同一天。起始日期 {start:%Y-%m-%d}。")

    rows, acc = [], {"teach": 0, "room": 0, "meal": 0, "total": 0}
    for c in courses:
        k = c["cost"]
        for f in acc:
            acc[f] += k[f]
        rows.append([c["seq"], c["topic"], c["dept"], c["people"], round(c["hours"], 2),
                     k["slots"], k["days"], k["teach"], k["room"], k["meal"], k["total"]])
    rows.append(["", "合计", "", "", round(t["hours"], 2),
                 t["slots"], "", acc["teach"], acc["room"], acc["meal"], acc["total"]])
    ws = _sheet(wb, "预算",
                ["序号", "课程", "部门", "人数", "小时", "时段数", "天数",
                 "讲师费", "场地费", "餐费", "小计"], rows,
                [6, 34, 14, 8, 8, 8, 7, 11, 11, 11, 12],
                note=f"口径：讲师费 {FEE_TEACH} 元/时段（半天），场地费 {FEE_ROOM} 元/时段，"
                     f"餐费 {FEE_MEAL} 元/人/天；一门课跨几天就按几天算餐费。",
                money=(8, 9, 10, 11))
    from openpyxl.styles import Font
    for cell in ws[len(rows) + 2]:
        cell.font = Font(bold=True)
    r = len(rows) + 4  # 说明行 + 表头 + 数据行 + 空一行
    for i, (k, v) in enumerate([("总预算（需求表）", budget_total), ("预计费用", acc["total"]),
                                ("差额（预算−预计）", budget_total - acc["total"])]):
        ws.cell(r + i, 2, k).font = Font(bold=True)
        c = ws.cell(r + i, 3, v)
        c.font = Font(bold=True)
        c.number_format = "#,##0"
    rate = acc["total"] / budget_total if budget_total else 0
    ws.cell(r + 3, 2, "预算执行率").font = Font(bold=True)
    ws.cell(r + 3, 3, f"{rate * 100:.0f}%" if budget_total else "—")

    by = {}
    for c in courses:
        d = by.setdefault(c["dept"], {"n": 0, "people": 0, "hours": 0.0, "md": 0.0, "cost": 0.0, "budget": 0.0})
        d["n"] += 1
        d["people"] += c["people"]
        d["hours"] += c["hours"]
        d["md"] += c["cost"]["md"]
        d["cost"] += c["cost"]["total"]
        d["budget"] += c["budget"]
    drows = [[d, v["n"], v["people"], round(v["hours"], 2), round(v["hours"] * 60 / LESSON_MIN, 1),
              round(v["md"], 1), v["cost"], v["budget"], v["budget"] - v["cost"]]
             for d, v in sorted(by.items(), key=lambda x: -x[1]["cost"])]
    _sheet(wb, "按部门统计",
           ["部门", "课程数", "人数合计", "总小时", "总课时", "人天", "预计费用", "预算", "差额"], drows,
           [16, 8, 10, 9, 9, 9, 12, 12, 12],
           note="人天 = 人数 × 小时 ÷ 8；人数合计是各课人数相加，同一人上两门课会算两次。",
           money=(7, 8, 9))
    wb.save(str(out))


def write_roster_check(out, courses, depts):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    wb = _open_wb()
    first = True
    for c in courses:
        # 先同岗位、再必训，取够人数为止；人不够就留空行给人现场补
        pool = sorted(depts.get(c["dept"], []),
                      key=lambda p: (0 if (c["post"] and p["post"] == c["post"]) else 1,
                                     0 if p["must"] == "是" else 1, p["row"]))
        people = pool[:c["people"]]
        uses = []
        for s in c["sess"]:
            uses.append(f"{s['date']:%m-%d} {SLOT_NAME[s['slot']]} {s['start']}–{s['end']}")
        title = f"{c['seq']:02d}-{c['sess'][0]['date']:%m%d}-{c['topic']}"
        title = re.sub(r"[\[\]:*?/\\]", "", title)[:28] or f"{c['seq']:02d}"
        ws = wb.active if first else wb.create_sheet()
        first = False
        ws.title = title
        for j, w in enumerate([6, 14, 14, 14, 9, 8, 8, 16, 18], start=1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws["A1"] = f"《{c['topic']}》签到表"
        ws["A1"].font = Font(bold=True, size=14)
        ws.merge_cells("A1:I1")
        ws["A1"].alignment = Alignment(horizontal="center")
        info = [("课程", c["topic"]), ("部门 / 岗位", f"{c['dept']} / {c['post'] or '—'}"),
                ("日期与时段", "；".join(uses)), ("小时 / 课时", f"{hours_txt(c['hours'])} 小时 / {lesson_txt(c['hours'])} 课时"),
                ("应到 / 实到", f"{c['people']} 人 / ______ 人")]
        r = 3
        for k, v in info:
            ws.cell(r, 1, k).font = Font(bold=True)
            ws.cell(r, 3, v)
            ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=9)
            r += 1
        head = ["序号", "姓名", "部门", "岗位", "是否必训", "应到", "实到", "签名", "备注"]
        ws.cell(r + 1, 1, "讲师签字：__________").font = Font(size=10)
        ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=4)
        ws.cell(r + 1, 6, "组织人：__________").font = Font(size=10)
        ws.merge_cells(start_row=r + 1, start_column=6, end_row=r + 1, end_column=9)
        r += 2
        hdr = r
        for j, h in enumerate(head, start=1):
            cell = ws.cell(hdr, j, h)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor=HDR_FILL)
            cell.alignment = Alignment(horizontal="center", vertical="center")
        i = 0
        for p in people:
            i += 1
            ws.cell(hdr + i, 1, i)
            ws.cell(hdr + i, 2, p["name"])
            ws.cell(hdr + i, 3, p["dept"])
            ws.cell(hdr + i, 4, p["post"])
            ws.cell(hdr + i, 5, p["must"])
            ws.cell(hdr + i, 6, "✓")
        extra = max(0, c["people"] - len(people))
        for k in range(extra):
            i += 1
            ws.cell(hdr + i, 1, i)
            ws.cell(hdr + i, 2, f"（名单外 {k + 1}）")
            ws.cell(hdr + i, 3, c["dept"])
            ws.cell(hdr + i, 6, "✓")
        base = hdr + i + 1
        ws.cell(base, 1, "实到合计").font = Font(bold=True)
        ws.merge_cells(start_row=base, start_column=1, end_row=base, end_column=5)
        ws.cell(base + 1, 1, f"出勤率 = 实到 ÷ 应到（{c['people']} 人）：______%").font = Font(size=10)
        ws.merge_cells(start_row=base + 1, start_column=1, end_row=base + 1, end_column=9)
        ws.cell(base + 2, 1, "备注：迟到、早退、请假写在这边，必修缺席的记下姓名交 HR。").font = Font(size=10)
        ws.merge_cells(start_row=base + 2, start_column=1, end_row=base + 2, end_column=9)
        for rr in range(hdr + 1, base):
            ws.cell(rr, 1).alignment = Alignment(horizontal="center")
            for cc in range(1, 10):
                ws.cell(rr, cc).border = Border(bottom=Side(style="thin", color="D6DEE6"))
    wb.save(str(out))


def write_archive(out, courses, t):
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = _open_wb()
    head = ["序号", "课程", "部门", "岗位", "日期", "时段", "小时", "课时", "人数", "人天", "讲师",
            "费用合计", "应到", "实到", "出勤率", "反应分(1-5)", "学习分(前测)", "学习分(后测)",
            "行为分(1-5)", "结果分(1-5)", "评估人", "评估日期", "备注"]
    rows = []
    for c in courses:
        span = "；".join(f"{s['date']:%m-%d} {SLOT_NAME[s['slot']]}" for s in c["sess"])
        rows.append([c["seq"], c["topic"], c["dept"], c["post"], f"{c['sess'][0]['date']:%Y-%m-%d}", span,
                     round(c["hours"], 2), round(c["hours"] * 60 / LESSON_MIN, 1), c["people"],
                     round(c["cost"]["md"], 2), "", c["cost"]["total"], c["people"], "", "", "", "", "", "", "", "", "", ""])
    _sheet(wb, "培训档案", head, rows,
           [6, 30, 12, 14, 12, 22, 7, 7, 7, 8, 10, 11, 7, 7, 8, 11, 11, 11, 11, 11, 11, 12, 16], first=True,
           note="一门课一行，评过分就填进去；空着的是还没评。出勤率 = 实到 ÷ 应到，四级的分数按柯氏四级评（见评估问卷.docx）。",
           money=(12,))
    _sheet(wb, "怎么填",
           ["字段", "怎么填"],
           [["日期 / 时段", "按排期表填；跨天的课写「03-02 上午；03-03 上午」"],
            ["应到 / 实到", "应到填排期人数，实到按签到表数；出勤率填 0–1 或百分数"],
            ["反应分", "满意度问卷 5 题的平均分，1–5 分"],
            ["学习分", "前测、后测的平均分，百分制；没做前测就写后测一项"],
            ["行为分", "回岗 30 天观察表各项的平均分，1–5 分"],
            ["结果分", "结果层指标的达成度，1–5 分（达成 100% 记 5 分）"],
            ["评估人 / 评估日期", "谁评的、哪天评的；跨季度复盘要看这两个字段"]],
           [18, 66], note="这张表是年度培训计划、审计和复盘时要说清楚的东西，一门课漏一行都补不回来。")
    wb.save(str(out))


# ---------- 写 Word ----------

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

    def table(self, head, rows, widths, size=9):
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


def write_survey(out, courses, t, start):
    d = Doc()
    d.p("企业培训效果评估问卷（柯氏四级）", 18, "黑体", True, center=True, after=2)
    d.p(f"{start.year} 年 {start.month} 月起 · 共 {t['courses']} 门课 · {hours_txt(t['hours'])} 小时",
        10.5, center=True, color=(110, 110, 110))
    d.p(after=6)
    d.p("这份问卷按柯氏四级（Kirkpatrick）组织：一级反应看学员满不满意，二级学习看学没学会，"
        "三级行为看回岗后做没做到，四级结果看业务指标变没变。四级不必每门课都做，"
        "但「反应 + 学习」每门必做，「行为 + 结果」挑重点课做。")
    d.hint("填法：一级在课程结束前 5 分钟发，二级用前后测，三级由直属主管在第 7 天和第 30 天各填一次，"
           "四级在培训后 60–90 天取数。")

    d.h("一、反应层：学员满意度（每门课现场填）")
    d.p("1.1 五道通用题，1 = 很不满意，5 = 很满意，请在对应格子里打勾。", 10)
    d.table(["题号", "问题", "1", "2", "3", "4", "5"],
            [["1", "内容跟我的岗位工作对得上，学完能用", "□", "□", "□", "□", "□"],
             ["2", "讲师讲得清楚，案例和练习贴近我们的实际", "□", "□", "□", "□", "□"],
             ["3", "时长和节奏合适，重点讲透了", "□", "□", "□", "□", "□"],
             ["4", "场地、设备、资料准备到位", "□", "□", "□", "□", "□"],
             ["5", "我愿意把这门课推荐给同岗位的同事", "□", "□", "□", "□", "□"]],
            [1.2, 9.4, 1.1, 1.1, 1.1, 1.1, 1.1])
    d.p("1.2 一句话建议（可选）：________________________________________________", 10)
    d.p(after=2)
    d.p("1.3 分课程汇总（课后由组织人汇总，平均分低于 4.0 的课要在 30 天内复盘）", 10)
    d.table(["课程", "部门", "内容实用", "讲师专业", "节奏时长", "场地资料", "平均分"],
            [[c["topic"], c["dept"], "", "", "", "", ""] for c in courses],
            [4.6, 2.6, 2.2, 2.2, 2.2, 2.2, 2.2])

    d.h("二、学习层：前后测（每门课开课前 10 分钟 + 结课 10 分钟）")
    d.p("2.1 命题建议：每门课出 8–10 题，三种题型各占三分之一——", 10)
    d.p("· 概念判断：这门课里最关键的三个概念，判断对错并说明理由；", 10)
    d.p("· 情景选择：给一个岗位上的真实场景，选最合适的做法；", 10)
    d.p("· 操作步骤：把课上练过的流程按顺序写出来（或现场做一遍）。", 10)
    d.hint("题从课件的目标里出，别考记忆性的边角料；前后测用同一套题，难度才可比。")
    d.p("2.2 成绩登记（百分制；提升 = 后测均分 − 前测均分，合格线建议 80 分）", 10)
    d.table(["课程", "应到人数", "前测均分", "后测均分", "提升", "合格人数", "合格率"],
            [[c["topic"], c["people"], "", "", "", "", ""] for c in courses],
            [5.2, 2.4, 2.4, 2.4, 2.2, 2.2, 2.2])

    d.h("三、行为层：回岗 30 天观察表（直属主管填）")
    d.p("培训后第 7 天、第 30 天各看一次，同一行为看两次，才算看出有没有变。1 = 没做到，5 = 稳定做到。", 10)
    rows = []
    for c in courses:
        rows.append([c["topic"], "课上讲的方法用起来了", "近两周至少用过 2 次，能说出用在哪件事上", "", "", "工作记录/周报", ""])
        rows.append(["", "遇到问题先按课上的流程走", "独立处理，不第一时间找人代做", "", "", "工单/处理记录", ""])
    d.table(["课程", "观察项", "行为标准", "第7天", "第30天", "佐证材料", "主管签字"], rows,
            [3.0, 3.2, 4.4, 1.4, 1.4, 1.9, 1.5])

    d.h("四、结果层：指标对比（培训后 60–90 天取数）")
    d.p("每门课挑 1–2 个硬指标，能从系统里取到数的那种；取不到数的先别写，写了也没人信。", 10)
    d.table(["课程", "建议指标（按岗位定）", "培训前", "培训后", "变化", "数据来源", "负责人"],
            [[c["topic"], "本岗位核心产出/质量/效率指标", "", "", "", "", ""] for c in courses],
            [3.6, 4.6, 1.8, 1.8, 1.6, 2.2, 1.6])

    d.h("五、四级怎么合起来看")
    d.p("· 反应高、学习低：课讲得热闹但没教会，换讲师或加练习；", 10)
    d.p("· 学习高、行为低：学会了没用上，问题在岗位和主管，不在课；", 10)
    d.p("· 行为高、结果低：做对了但指标没动，多半是选了无关的指标，或者周期太短；", 10)
    d.p("· 四级都低：需求本身就定错了，回去重做培训需求调研。", 10)
    d.p(after=4)
    d.p("统计口径", 11, "黑体", True)
    d.p(f"本次共 {t['courses']} 门课、{t['slots']} 个时段、{hours_txt(t['hours'])} 小时"
        f"（{t['lesson']:.0f} 课时，1 课时 = 45 分钟），合计 {t['md']:.1f} 人天。", 10)
    d.hint("课时 1 课时按 45 分钟折算；人天 = 人数 × 小时 ÷ 8。评估结果回填到 培训档案.xlsx。")
    d.save(str(out))


# ---------- 命令 ----------

def _roster_path(a):
    if getattr(a, "roster", None):
        return hk.need_file(a.roster, ".xlsx")
    req = Path(a.file).expanduser()
    p = req.parent / "学员名单.xlsx"
    if not p.is_file():
        raise hk.UserError(f"没找到学员名单：{p}。把它放在需求表同一个目录，或用 --roster 指定")
    return p


def cmd_plan(a):
    req_f = hk.need_file(a.file, ".xlsx")
    roster_f = _roster_path(a)
    start = _parse_date(a.start) if a.start else _next_monday()
    if start.weekday() >= 5:
        shift = 7 - start.weekday()
        print(f"⚠ {start:%Y-%m-%d} 是周末，顺延到 {start + timedelta(days=shift):%Y-%m-%d} 开始")
        start = start + timedelta(days=shift)

    reqs, hint, _ = load_req(req_f, a.sheet)
    roster, depts = load_roster(roster_f)
    issues = validate(reqs, roster, depts, hint)
    blockers = [i for i in issues if i["level"] == "bad" and i["kind"] == "data"]
    if blockers:
        for i in blockers[:8]:
            print(f"✘ {i['text']}")
        raise hk.UserError(f"需求表还有 {len(blockers)} 处要改的地方，改完先跑 check，再跑 plan")
    for i in issues:
        mark = "✘ " if (i["level"] == "bad" and i["kind"] == "data") else "⚠ "
        print(mark + i["text"])
    if issues:
        print()

    courses = build_courses(reqs)
    _schedule(courses, start)
    t = totals(courses)
    budget_total = sum(c["budget"] for c in reqs)

    print(f"读到 {req_f.name}：{len(reqs)} 门课；{roster_f.name}：{len(roster)} 人、{len(depts)} 个部门")
    print(f"排期从 {start:%Y-%m-%d} 起，共 {t['courses']} 门、{t['slots']} 个时段、"
          f"{len({d for c in courses for d in c['days_all']})} 个上课日"
          f"（{hours_txt(t['hours'])} 小时 / {t['lesson']:.0f} 课时 / {t['md']:.1f} 人天）\n")
    for c in courses:
        print(f"{c['seq']:02d} {c['dept']}/{c['post'] or '—'}  {c['topic']}  "
              f"{c['people']} 人 · {hours_txt(c['hours'])} 小时（{lesson_txt(c['hours'])} 课时）· 优先级{c['prio_txt']}")
        for s in c["sess"]:
            print(f"     {s['date']:%m-%d} {WEEK[s['date'].weekday()]} {SLOT_NAME[s['slot']]} "
                  f"{s['start']}–{s['end']}  {hours_txt(s['hours'])} 小时")
    print(f"\n费用：讲师 {fmt(t['teach'])} + 场地 {fmt(t['room'])} + 餐费 {fmt(t['meal'])} = {fmt(t['total'])} 元")
    if budget_total:
        rate = t["total"] / budget_total
        flag = "超支" if rate > 1 else "余"
        print(f"预算：{fmt(budget_total)} 元，执行率 {rate * 100:.0f}%，{flag} {fmt(abs(budget_total - t['total']))} 元")
        if rate > BUDGET_BAD:
            print(f"⚠ 超出 20% 以上，建议先跟需求部门确认再执行")
    else:
        print("预算：需求表里没填预算")
    conf = _conflicts(courses)
    print("日期冲突：" + ("无" if not conf else ""))
    for x in conf:
        print(f"  ✘ {x}")

    out_dir = Path(a.out_dir or ".").expanduser()
    files = [("培训排期.xlsx", lambda p: write_schedule(p, courses, t, budget_total, start)),
             ("签到表.xlsx", lambda p: write_roster_check(p, courses, depts)),
             ("评估问卷.docx", lambda p: write_survey(p, courses, t, start)),
             ("培训档案.xlsx", lambda p: write_archive(p, courses, t))]
    print("\n输出：")
    for name, fn in files:
        p = hk.new_path(out_dir / name)
        fn(p)
        print(f"  {p}")
    print("\n下一步：签到表按课分发，评估问卷随课下发；培训结束后把分数回填到 培训档案.xlsx。")
    return 0


def cmd_check(a):
    req_f = hk.need_file(a.file, ".xlsx")
    roster_f = _roster_path(a)
    reqs, hint, _ = load_req(req_f, a.sheet)
    roster, depts = load_roster(roster_f)
    issues = validate(reqs, roster, depts, hint)

    print(f"读到 {req_f.name}：{len(reqs)} 门课")
    print(f"读到 {roster_f.name}：{len(roster)} 人、{len(depts)} 个部门（"
          + "、".join(f"{k} {len(v)}" for k, v in sorted(depts.items())) + "）")
    budget_total = sum(c["budget"] for c in reqs)
    print(f"预算合计：{fmt(budget_total)} 元；期望总时长 {hours_txt(sum(c['hours'] or 0 for c in reqs))} 小时\n")

    if a.plan:
        pf = hk.need_file(a.plan, ".xlsx")
        issues += _audit_plan(pf)

    oks = [i for i in issues if i["level"] == "ok"]
    bads = [i for i in issues if i["level"] == "bad"]
    warns = [i for i in issues if i["level"] == "warn"]
    for i in oks:
        print(f"✔ {i['text']}")
    if not bads and not warns:
        print("✔ 没发现问题：部门都能对上，人数、时长、预算都正常，试排没有冲突。可以跑 plan。")
        return 0
    for i in bads:
        print(f"✘ {i['text']}")
    for i in warns:
        print(f"⚠ {i['text']}")
    if bads:
        print(f"\n共 {len(bads)} 个问题、{len(warns)} 个提醒。✘ 的必须改，改完再跑 check，通过后再 plan。")
        return 2
    print(f"\n没有硬伤，{len(warns)} 个提醒看过就行，可以直接 plan。")
    return 0


def _audit_plan(f):
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), data_only=True)
    except Exception as e:  # noqa: BLE001
        return [{"level": "bad", "kind": "plan", "text": f"{f.name} 打不开：{type(e).__name__}"}]
    if "课程表" not in wb.sheetnames:
        return [{"level": "bad", "kind": "plan",
                 "text": f"{f.name} 里没有「课程表」这张表，是不是不是本技能生成的排期表"}]
    ws = wb["课程表"]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    head, hi, _ = _find_header(rows, {"date": ("日期",), "slot": ("时段",), "dept": ("部门",), "topic": ("课程",)}, ())
    out = []
    seen = {}
    dday = {}
    for i in range(hi + 1, len(rows)):
        r = rows[i]
        if not r or not r[head.get("date", 0)]:
            continue
        d = str(r[head["date"]])[:10]
        s = str(r[head.get("slot", 1)] or "")
        dp = str(r[head.get("dept", 3)] or "")
        tp = str(r[head.get("topic", 0)] or "")
        k = (d, s)
        if k in seen:
            out.append({"level": "bad", "kind": "plan",
                        "text": f"日期冲突：{d} {s} 有两门课（{seen[k]}、{tp}），同一个时段排不下"})
        seen[k] = tp
        if (d, dp) in dday and dday[(d, dp)] != tp:
            out.append({"level": "warn", "kind": "plan",
                        "text": f"同日同部门：{d}「{dp}」有 {dday[(d, dp)]} 和 {tp} 两门课，确认人能分开"})
        dday[(d, dp)] = tp
        try:
            if datetime.strptime(d, "%Y-%m-%d").weekday() >= 5:
                out.append({"level": "warn", "kind": "plan", "text": f"{d} 是周末，确认要不要排课"})
        except ValueError:
            out.append({"level": "warn", "kind": "plan", "text": f"日期「{d}」认不出，应该是 2026-03-02 这种"})
    if not out:
        out.append({"level": "ok", "kind": "plan", "text": "排期表里没有日期冲突"})
    return out


def _write_sheet_rows(ws, rows, start_row, head):
    from openpyxl.styles import Alignment, Font, PatternFill
    for j, h in enumerate(head, start=1):
        c = ws.cell(start_row - 1, j, h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=HDR_FILL)
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(rows, start=start_row):
        for j, v in enumerate(row, start=1):
            ws.cell(i, j, v)


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from pathlib import Path as _P
    out_dir = _P(a.out_dir or ".").expanduser()

    REQ = [
        ("销售部", "销售代表", "大客户谈判与议价", 12, 6, "高", 9000),
        ("销售部", "销售主管", "团队目标拆解与过程管理", 4, 6, "中", 6000),
        ("生产部", "班组长", "现场安全管理与隐患排查", 18, 4.5, "高", 7000),
        ("生产部", "操作工", "设备点检与日常保养", 24, 3, "中", 5000),
        ("客服部", "客服专员", "投诉处理与情绪安抚", 10, 6, "高", 7000),
        ("人力资源部", "招聘专员", "结构化面试与人才评估", 6, 4.5, "中", 4500),
        ("财务部", "会计", "发票与税务合规要点", 8, 3, "低", 3000),
        ("技术部", "研发工程师", "新产品开发流程与评审", 15, 7.5, "中", 10000),
    ]
    wb = Workbook()
    ws = wb.active
    ws.title = "培训需求"
    head = ["部门", "岗位", "需求主题", "人数", "期望时长", "优先级", "预算"]
    for j, h in enumerate(head, start=1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=HDR_FILL)
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(REQ, start=2):
        for j, v in enumerate(row, start=1):
            ws.cell(i, j, v)
    for j, w in enumerate([14, 14, 30, 8, 10, 9, 10], start=1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws2 = wb.create_sheet("怎么填")
    _write_sheet_rows(ws2, [
        ["部门", "跟学员名单里的部门一字不差；对不上 check 会报「部门在名单里没有」"],
        ["岗位", "写这一批人共同的岗位，几门课混在一起时用得上"],
        ["需求主题", "课程名，会出现在课程表、签到表、档案里，写清楚"],
        ["人数", "这门课计划来多少人；超过名单里该部门的人数，check 会拦"],
        ["期望时长", "按小时填：6 = 6 小时，1.5 = 1.5 小时；也可写「1天」（按 8 小时）"],
        ["优先级", "高 / 中 / 低；高的先排，同一优先级里时长长的先排"],
        ["预算", "这门课能花的钱（元），所有课加起来跟预计费用比，超 20% 会报"],
    ], 2, ["字段", "怎么填"])
    for j, w in enumerate([14, 78], start=1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    p1 = hk.new_path(out_dir / "培训需求.xlsx")
    wb.save(str(p1))

    ROSTER = [("销售部", "销售代表", 14), ("销售部", "销售主管", 4),
              ("生产部", "操作工", 20), ("生产部", "班组长", 6),
              ("客服部", "客服专员", 12),
              ("人力资源部", "招聘专员", 5), ("人力资源部", "培训专员", 3),
              ("财务部", "会计", 6), ("财务部", "出纳", 3),
              ("技术部", "研发工程师", 16)]
    SUR = "王李张刘陈杨黄赵吴周徐孙马朱胡郭何高林罗郑梁谢宋唐许韩冯邓曹彭曾"
    GIV = ("志强", "丽娜", "建国", "晓雯", "海涛", "静怡", "文博", "雪梅", "明轩", "佳琪",
           "立新", "雨桐", "子涵", "玉兰", "俊杰", "梦瑶", "国庆", "婉清", "浩宇", "思远")
    names, used = [], set()
    for s in SUR:
        for g in GIV:
            n = s + g
            if n not in used:
                used.add(n)
                names.append(n)
    wb = Workbook()
    ws = wb.active
    ws.title = "学员名单"
    head = ["姓名", "部门", "岗位", "是否必训"]
    for j, h in enumerate(head, start=1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=HDR_FILL)
        c.alignment = Alignment(horizontal="center")
    k = 0
    for dept, post, n in ROSTER:
        for i in range(n):
            k += 1
            ws.cell(k + 1, 1, names[k - 1])
            ws.cell(k + 1, 2, dept)
            ws.cell(k + 1, 3, post)
            ws.cell(k + 1, 4, "是" if i < n - max(1, n // 5) else "否")
    for j, w in enumerate([12, 14, 16, 10], start=1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws2 = wb.create_sheet("怎么填")
    _write_sheet_rows(ws2, [
        ["姓名", "一个人的全名，同名要加区分（部门或工号）"],
        ["部门", "跟培训需求里的部门一致；签到表按部门拆人，对不上就分不到人"],
        ["岗位", "会印在签到表上，方便讲师认人"],
        ["是否必训", "是 / 否；是 = 必修，出勤要考核；否 = 选训，自愿报名"],
    ], 2, ["字段", "怎么填"])
    for j, w in enumerate([14, 66], start=1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    p2 = hk.new_path(out_dir / "学员名单.xlsx")
    wb.save(str(p2))

    print(f"造好两份示例表（{len(REQ)} 门课、{k} 名学员）：")
    print(f"  {p1}")
    print(f"  {p2}")
    if p1.name != "培训需求.xlsx":
        print("（当前目录已有同名文件，新的加了 _2，跑后面命令时用新文件名）")
    print("\n下一步：")
    print(f"  check {p1.name}")
    print(f"  plan {p1.name}")
    return 0


def doctor():
    import platform
    ok = True
    print(f"Python {platform.python_version()}（{platform.system()}）")
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：读写 Excel 要用")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：写评估问卷要用")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print(f"排期口径：每天 2 个时段（上午 9:00–12:00、下午 14:00–17:00，各 3 小时），"
          f"1 课时 = {LESSON_MIN} 分钟，人天按 {HOURS_PER_DAY:g} 小时折算")
    print(f"费用口径：讲师 {FEE_TEACH} 元/时段，场地 {FEE_ROOM} 元/时段，餐费 {FEE_MEAL} 元/人/天")
    print("这个技能在本机算：不联网、不用 Key、不上传，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="tw.py", description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("sample", help="造 培训需求.xlsx 和 学员名单.xlsx 示例")
    c.add_argument("--out-dir", help="写到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="校验需求表和名单：缺列、部门对不上、人数超、时长为 0、冲突、超预算")
    c.add_argument("file")
    c.add_argument("--roster", help="学员名单.xlsx（默认跟需求表同一个目录）")
    c.add_argument("--sheet", help="需求表在 Excel 里的表名（默认 培训需求，没有就用第一张）")
    c.add_argument("--plan", help="顺便查一份已有的 培训排期.xlsx 有没有日期冲突")

    c = s.add_parser("plan", help="排期并出 培训排期.xlsx、签到表.xlsx、评估问卷.docx、培训档案.xlsx")
    c.add_argument("file")
    c.add_argument("--roster", help="学员名单.xlsx（默认跟需求表同一个目录）")
    c.add_argument("--sheet", help="需求表在 Excel 里的表名")
    c.add_argument("--start", help="起始日期 YYYY-MM-DD（默认下周一）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")

    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "plan": cmd_plan}, argv)


if __name__ == "__main__":
    sys.exit(main())
