"""学习规划：给定学习目标、截止日和每周可用时间，在本机把目标拆成「打基础 / 强化 / 冲刺 / 复盘」
四个阶段，排到周、分到天，出《学习计划.xlsx》（阶段总览、周计划、每日任务、任务清单、进度表）、
《学习计划.ics》（每个学习日一条日历）和《计划说明.docx》。全部本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import math
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# 打包后 hk_route.py 就在 scripts/ 里，ROOT 已是技能目录；开发时用 PYTHONPATH 指向 _common，
# ROOT 会落到上一级，这里按本文件位置校正一次，让 find / list 能找到 references/routes.json。
_SKILL_DIR = Path(__file__).resolve().parent.parent
if (_SKILL_DIR / "references" / "routes.json").is_file():
    hk.ROOT = _SKILL_DIR

WEEK_CN = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
PHASES = ["打基础", "强化", "冲刺", "复盘"]
RATIO_NORMAL = [4, 4, 1, 1]        # 基础 ≤ 70 分时的阶段比例
RATIO_ADVANCED = [2, 5, 2, 1]      # 基础 > 70 分：打基础缩短，强化加长
DAY_MIN, DAY_MAX = 30, 120         # 每格任务时长上下限（分钟）
STEP = 5                           # 分钟按 5 分钟取整
MAX_WEEKS = 156                    # 超过 3 年基本是截止日填错了

FOCUS = {
    "打基础": ["搭框架", "概念吃透", "基础题型", "章节自测"],
    "强化": ["高频专题", "易错点", "限时训练", "综合题"],
    "冲刺": ["真题模考", "时间分配", "高频考点", "错题订正"],
    "复盘": ["错题回炉", "框架默写", "考前清单", "状态调整"],
}

WEEK_TASKS = {
    "打基础": [
        "通读「{s}」本周对应章节，边读边记笔记",
        "做「{s}」基础题一组，错题当天记进错题本",
        "整理「{s}」框架图 / 公式表，合上资料自己默一遍",
        "回看本周笔记，把没懂的点列成问题清单",
        "用 10 道小题自测，正确率记进进度表",
    ],
    "强化": [
        "做「{s}」专题练习 2 组，限时完成后逐题订正",
        "重做错题本上本周对应的错题，做对的划掉",
        "把「{s}」易错点收成 5 条以内的清单",
        "做一次小测，正确率记进进度表",
        "对照考纲 / 大纲，标出还没练到的题型",
    ],
    "冲刺": [
        "限时做「{s}」真题或模拟卷 1 套，掐表",
        "订正真题错题，按错因分类：不会 / 粗心 / 没时间",
        "整理「{s}」高频考点和必背清单",
        "按考试时间做半套卷，练时间分配",
        "把最近三次的错题再重做一遍",
    ],
    "复盘": [
        "错题本回炉：重做「{s}」错题，做对的划掉",
        "默写「{s}」知识框架，缺的地方回资料补",
        "把考前 1 页纸（公式 / 易错 / 流程）定稿",
        "按考试流程完整走一遍，找状态和节奏",
    ],
}

DAY_TASKS = {
    "打基础": [
        "精读{s}一章并做笔记",
        "做{s}章节基础题并订正",
        "画{s}思维导图 / 整理公式",
        "背记{s}核心概念",
        "回看上次笔记和错题",
    ],
    "强化": [
        "做{s}专题练习一组并订正",
        "重做{s}错题本上的题",
        "限时训练（{s}）",
        "梳理{s}易错点并写总结",
        "做{s}小测并记录正确率",
    ],
    "冲刺": [
        "限时真题一套（{s}）",
        "订正真题错题并回炉",
        "背记{s}高频考点",
        "按考试节奏做半套卷",
        "整理考前清单 / 公式表",
    ],
    "复盘": [
        "重做错题本（{s}）",
        "默写{s}知识框架",
        "薄弱点专项练习",
        "看错题原因，微调计划",
        "复述{s}核心考点",
    ],
}


# ---------- 日期 / 数字 / 星期 ----------

def parse_date(v, what="日期"):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = str(v if v is not None else "").strip()
    if not s:
        raise hk.UserError(f"{what}没填")
    t = (s.replace("年", "-").replace("月", "-").replace("日", "")
         .replace("/", "-").replace(".", "-").strip("-"))
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})$", t)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            raise hk.UserError(f"{what}「{s}」不是有效日期（写到日，比如 2026-03-15）")
    m = re.match(r"^(\d{4})(\d{2})(\d{2})$", t)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            raise hk.UserError(f"{what}「{s}」不是有效日期")
    m = re.match(r"^(\d{1,2})-(\d{1,2})$", t)
    if m:
        today = date.today()
        try:
            d = date(today.year, int(m.group(1)), int(m.group(2)))
        except ValueError:
            raise hk.UserError(f"{what}「{s}」不是有效日期")
        if d < today - timedelta(days=30):
            d = date(today.year + 1, d.month, d.day)
        return d
    raise hk.UserError(f"{what}「{s}」认不出来：写成 2026-03-15 或 2026/3/15")


def to_num(v, what="数字"):
    if v is None or v == "":
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").replace("，", "").replace(" ", "").replace("小时", "").replace("h", "")
    if s in ("", "-", "—", "–"):
        return None
    try:
        return float(s)
    except ValueError:
        raise hk.UserError(f"「{v}」不是数字（{what}要填数字）")


_DNUM = {"一": 0, "二": 1, "三": 2, "四": 3, "五": 4, "六": 5, "日": 6, "天": 6,
         "1": 0, "2": 1, "3": 2, "4": 3, "5": 4, "6": 5, "7": 6}


def parse_days(s):
    """「周一、周三、周五」/「1,3,5」/「工作日」/「周一至周五」→ [0,2,4]（周一=0）。"""
    t = str(s if s is not None else "").strip()
    if not t:
        return []
    t = t.replace("星期", "周").replace("礼拜", "周").replace("周天", "周日")
    if re.search(r"每天|天天|全周|一周七天|7\s*天", t):
        return list(range(7))
    out = set()
    for p in re.split(r"[、,，;；/／\s]+", t):
        p = p.strip()
        if not p:
            continue
        if p in ("工作日", "上班日"):
            out |= {0, 1, 2, 3, 4}
            continue
        if p in ("周末", "双休"):
            out |= {5, 6}
            continue
        m = re.match(r"^周?([一二三四五六日天1-7])(?:[至到\-~－]周?([一二三四五六日天1-7]))?$", p)
        if not m:
            raise hk.UserError(f"「可用的星期几」认不出「{p}」：写成「周一、周三、周五」或「1,3,5」")
        a = _DNUM[m.group(1)]
        b = _DNUM[m.group(2)] if m.group(2) else a
        out |= set(range(a, b + 1)) if a <= b else (set(range(a, 7)) | set(range(0, b + 1)))
    return sorted(out)


def parse_clock(s):
    t = str(s).strip().replace("：", ":")
    m = re.match(r"^(\d{1,2}):?(\d{2})$", t)
    if not m or int(m.group(1)) > 23 or int(m.group(2)) > 59:
        raise hk.UserError(f"--at「{s}」不是时间：写成 19:30")
    return int(m.group(1)) * 60 + int(m.group(2))


def next_monday():
    t = date.today()
    return t + timedelta(days=((7 - t.weekday()) % 7) or 7)


def weeks_between(start, deadline):
    return max(1, math.ceil(((deadline - start).days + 1) / 7))


def fmt_d(d):
    return f"{d:%Y-%m-%d}"


def fmt_md(d):
    return f"{d:%m-%d}"


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n):
    s = str(s)
    return s + " " * max(0, n - dw(s))


def week_span(ph):
    """第 5–9 周 / 第 11 周（只有一周时不写成 11–11）。"""
    if ph["week_from"] == ph["week_to"]:
        return f"第 {ph['week_from']} 周"
    return f"第 {ph['week_from']}–{ph['week_to']} 周"


# ---------- 阶段与时间分配 ----------

def phase_counts(weeks, base):
    """四个阶段各占几周：总和 = weeks，每个阶段尽量 ≥ 1 周。"""
    weeks = int(weeks)
    ratio = RATIO_NORMAL if base <= 70 else RATIO_ADVANCED
    if weeks < 4:
        if weeks == 3:
            return [1, 1, 1, 0] if base <= 70 else [0, 2, 1, 0]
        if weeks == 2:
            return [0, 1, 1, 0]
        return [0, 0, 1, 0]
    tot, cum, prev, counts = sum(ratio), 0, 0, []
    for r in ratio:
        cum += r
        c = int(round(weeks * cum / tot)) - prev
        prev += c
        counts.append(c)
    while min(counts) < 1:
        i = counts.index(max(counts))
        j = counts.index(min(counts))
        counts[i] -= 1
        counts[j] += 1
    return counts


def split_minutes(total, n, lo=DAY_MIN, hi=DAY_MAX, step=STEP):
    """把 total 分钟分到 n 天：每天 lo–hi、5 分钟一档、总和 ≤ total；装不下就少用几天。"""
    total = int(round(total))
    if total <= 0 or n <= 0:
        return []
    if total < lo:
        return []
    if total < lo * n:
        k = max(1, min(n, total // lo))
        return split_minutes(total, k, lo, hi, step)
    per = min(hi, max(lo, total / n))
    per = int(round(per / step) * step)
    mins = [per] * n
    cur = sum(mins)
    while cur > total:
        i = max(range(len(mins)), key=lambda x: mins[x])
        if mins[i] - step < lo:
            break
        mins[i] -= step
        cur -= step
    while cur + step <= total:
        i = min(range(len(mins)), key=lambda x: mins[x])
        if mins[i] + step > hi:
            break
        mins[i] += step
        cur += step
    return mins


def clock_str(at_min, minutes, end=False):
    m = at_min + (minutes if end else 0)
    if m > 24 * 60 - 1:
        m = 24 * 60 - 1
    return f"{m // 60:02d}:{m % 60:02d}"


def ics_time(d, minutes_of_day):
    return f"{d:%Y%m%d}T{minutes_of_day // 60:02d}{minutes_of_day % 60:02d}00"


# ---------- 读表 ----------

ALIAS = [
    ("学习目标", "goal"), ("目标名称", "goal"), ("计划名称", "goal"), ("目标", "goal"), ("项目", "goal"),
    ("科目/主题", "subject"), ("科目 / 主题", "subject"), ("科目", "subject"),
    ("主题", "subject"), ("内容", "subject"),
    ("截止日期", "deadline"), ("截止日", "deadline"), ("考试日期", "deadline"),
    ("目标日期", "deadline"), ("期限", "deadline"),
    ("每周可用小时数", "hours"), ("每周可用小时", "hours"), ("每周小时", "hours"),
    ("周小时数", "hours"), ("每周投入", "hours"),
    ("可用的星期几", "days"), ("可用星期几", "days"), ("学习日", "days"),
    ("星期几", "days"), ("可用时间", "days"),
    ("当前基础", "base"), ("基础分", "base"), ("当前水平", "base"), ("现状分数", "base"),
    ("目标分数", "target"), ("目标分", "target"),
    ("每周可休息日", "rest"), ("休息日", "rest"), ("每周休息", "rest"),
    ("备注", "note"),
]
ALIAS.sort(key=lambda x: -len(x[0]))


def nh(s):
    t = str(s if s is not None else "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t)


def header_map(cells):
    hit = {}
    for j, c in enumerate(cells):
        h = nh(c)
        if not h:
            continue
        for alias, key in ALIAS:
            if key in hit:
                continue
            if h == nh(alias) or h.startswith(nh(alias)):
                hit[key] = j
                break
    return hit


def read_rows(f):
    """返回 (表头下标, 表头列映射, 数据行)；支持 .xlsx 和 .csv。"""
    if f.suffix.lower() == ".csv":
        text = hk.read_text(f)
        rows = [r for r in csv.reader(io.StringIO(text))]
        for i, r in enumerate(rows[:12]):
            cols = header_map(r)
            if "deadline" in cols and ("subject" in cols or "goal" in cols):
                return i, cols, rows[i + 1:]
        raise hk.UserError(f"{f.name} 里没认出表头：至少要「科目/主题」和「截止日期」两列")
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx 和 .csv")
    try:
        for ws in wb.worksheets:
            rows = [list(r) for r in ws.iter_rows(max_row=12, values_only=True)]
            for i, r in enumerate(rows):
                cols = header_map(r)
                if "deadline" in cols and ("subject" in cols or "goal" in cols):
                    data = [list(r) for r in ws.iter_rows(min_row=i + 2, values_only=True)]
                    return i, cols, data
    finally:
        wb.close()
    raise hk.UserError(f"{f.name} 里没认出表头：至少要「科目/主题」和「截止日期」两列")


def load_goals(f):
    hrow, cols, rows = read_rows(f)

    def g(r, k):
        j = cols.get(k)
        return r[j] if j is not None and j < len(r) else None

    out = []
    for ri, r in enumerate(rows, start=hrow + 2):
        if not any(v not in (None, "") for v in r):
            continue
        subject = str(g(r, "subject") or "").strip()
        goal = str(g(r, "goal") or "").strip() or subject
        if not subject and not goal:
            continue
        try:
            deadline = parse_date(g(r, "deadline"), "截止日期")
            hours = to_num(g(r, "hours"), "每周可用小时数")
            base = to_num(g(r, "base"), "当前基础")
            target = to_num(g(r, "target"), "目标分数")
            rest = to_num(g(r, "rest"), "每周可休息日")
            days = parse_days(g(r, "days"))
        except hk.UserError as ex:
            raise hk.UserError(f"{f.name} 第 {ri} 行（{subject or goal}）：{ex}")
        if hours is None:
            raise hk.UserError(f"{f.name} 第 {ri} 行（{subject or goal}）：缺「每周可用小时数」，"
                               f"填一个大于 0 的数（比如 8）")
        out.append({
            "row": ri, "goal": goal or subject, "subject": subject or goal,
            "deadline": deadline, "hours": hours,
            "days": days, "base": 0.0 if base is None else base,
            "target": 90.0 if target is None else target,
            "rest": 1 if rest is None else int(rest),
            "base_given": base is not None, "days_given": bool(days),
        })
    if not out:
        raise hk.UserError(f"{f.name} 里没有数据行：从第 {hrow + 2} 行往下填目标")
    if len(out) > 12:
        raise hk.UserError(f"{f.name} 里有 {len(out)} 个目标，一次最多排 12 个；"
                           f"建议先排 1–3 个，多了顾不过来")
    return out


def prepare(g, start):
    """补默认值、按休息日砍掉多余的学习日，返回 (错误, 提醒)。"""
    errs, warns = [], []

    if not g.get("days_given") or not g["days"]:
        errs.append("「可用的星期几」没填或认不出来：填「周一、周三、周五」或「1,3,5」")
    if not g.get("base_given"):
        warns.append("没填「当前基础」，按 0 分算（阶段比例会按基础 ≤ 70 分走）")
    if g["rest"] < 0 or g["rest"] > 7:
        errs.append(f"「每周可休息日」{g['rest']} 不在 0–7 之间")
    elif g["days"] and len(g["days"]) > 7 - g["rest"]:
        keep = 7 - g["rest"]
        dropped = g["days"][keep:]
        g["days"] = g["days"][:keep]
        warns.append("每周休息 {} 天，学习日改成 {}（去掉 {}）".format(
            g["rest"], "、".join(WEEK_CN[i] for i in g["days"]),
            "、".join(WEEK_CN[i] for i in dropped)))

    if g["deadline"] < start:
        errs.append(f"截止日 {fmt_d(g['deadline'])} 早于开始日 {fmt_d(start)}："
                    f"把截止日改到 {fmt_d(start)} 之后，或者用 --start 指定一个更早的开始日")
    if g["hours"] is None or g["hours"] != g["hours"] or g["hours"] <= 0:
        errs.append(f"每周可用小时数是 {g['hours']:g}：没有可用时间就排不出计划，先填一个大于 0 的数（比如 5）")
    elif g["hours"] > 60:
        warns.append(f"每周 {g['hours']:g} 小时（每天 8 小时以上）：长期很难坚持，建议先按 20–25 小时排")
    if not (0 <= g["base"] <= 100):
        errs.append(f"当前基础 {g['base']:g} 不在 0–100 之间：按百分制填（比如 55）")
    if not (0 <= g["target"] <= 100):
        errs.append(f"目标分数 {g['target']:g} 不在 0–100 之间：按百分制填（比如 85）")
    elif g["target"] < g["base"]:
        errs.append(f"目标分数 {g['target']:g} 低于当前基础 {g['base']:g}："
                    f"目标分要高于基础分才排得出提升计划")
    elif g["target"] == g["base"]:
        warns.append(f"目标分和基础分都是 {g['base']:g}：没有提升目标，阶段目标分不会变")
    if g["deadline"] == start:
        warns.append("开始日和截止日是同一天：只能排 1 天，四阶段压缩成「冲刺」")
    if not errs:
        w = weeks_between(start, g["deadline"])
        if w > MAX_WEEKS:
            errs.append(f"从 {fmt_d(start)} 到截止日有 {w} 周，超过 3 年：截止日像是填错了")
        elif w > 52:
            warns.append(f"总共有 {w} 周（一年以上）：周计划表会比较长，建议按季度拆成几个目标")
        elif w < 4 and g["deadline"] != start:
            warns.append(f"总共只有 {w} 周：四阶段会压缩（先砍打基础、再砍复盘），按要求排")
        if g["days"]:
            per = g["hours"] * 60 / len(g["days"])
            if per > DAY_MAX:
                warns.append(f"每周 {g['hours']:g} 小时分到 {len(g['days'])} 天，每天超过 120 分钟："
                             f"计划按每天最多 120 分钟排，装不下的时间用来做整卷模考")
            if per < DAY_MIN:
                warns.append(f"每周 {g['hours']:g} 小时分到 {len(g['days'])} 天，每天不到 30 分钟："
                             f"会集中到更少的几天，其余天休息")
    return errs, warns


# ---------- 排计划 ----------

def build_plan(g, start, at_min):
    weeks_n = weeks_between(start, g["deadline"])
    counts = phase_counts(weeks_n, g["base"])
    names_present = [PHASES[i] for i, c in enumerate(counts) if c > 0]
    gap = g["target"] - g["base"]

    end_frac = {"打基础": 0.40, "强化": 0.85, "冲刺": 1.00, "复盘": 1.00}
    if "冲刺" not in names_present:
        end_frac["强化"] = 1.00

    phases, wk_phase, prev_score = [], {}, g["base"]
    wi0 = 0
    for i, c in enumerate(counts):
        if c <= 0:
            continue
        name = PHASES[i]
        display = name
        if name == "冲刺" and "复盘" not in names_present:
            display = "冲刺（含复盘）"
        p_start = start + timedelta(days=7 * wi0)
        p_end = min(start + timedelta(days=7 * (wi0 + c) - 1), g["deadline"])
        to_score = round(g["base"] + gap * end_frac[name])
        if to_score < prev_score:
            to_score = prev_score
        if to_score > g["target"]:
            to_score = g["target"]
        ph = {
            "name": name, "display": display, "weeks": c, "week_from": wi0 + 1,
            "week_to": wi0 + c, "start": p_start, "end": p_end,
            "from_score": prev_score, "to_score": to_score,
        }
        ph["goal"] = phase_goal_text(g, ph)
        ph["output"] = PHASE_OUTPUT[name]
        ph["accept"] = PHASE_ACCEPT[name].format(t=ph["to_score"])
        phases.append(ph)
        for w in range(wi0, wi0 + c):
            wk_phase[w] = ph
        prev_score = to_score
        wi0 += c

    week_rows, notes = [], []
    budget = int(round(g["hours"] * 60))
    for wi in range(weeks_n):
        w_start = start + timedelta(days=7 * wi)
        w_end = min(w_start + timedelta(days=6), g["deadline"])
        ph = wk_phase[wi]
        dates = [w_start + timedelta(days=(d - w_start.weekday()) % 7) for d in g["days"]]
        dates = [d for d in dates if start <= d <= g["deadline"]]
        n = len(dates)
        cap = DAY_MAX * n
        total = min(budget, cap) if n else 0
        mins = split_minutes(total, n)
        used = dates[:len(mins)]
        rested = dates[len(mins):]
        k = wi - (ph["week_from"] - 1)
        focus = FOCUS[ph["name"]][k % len(FOCUS[ph["name"]])]
        theme = f"{ph['display']}：{focus}"
        cnt = 3 if total < 120 else (5 if total >= 480 else 4)
        tasks = [t.format(s=g["subject"]) for t in WEEK_TASKS[ph["name"]][:cnt]]
        note = ""
        spent = round(sum(mins) / 60, 2)
        if n == 0:
            note = "这周没有可用的学习日（已到截止日或剩余天数不够），不排任务"
        else:
            why = []
            if len(dates) < len(g["days"]):
                why.append(f"这一周只到 {fmt_md(w_end)}，只有 {n} 个学习日（开始日 / 截止日卡在周中）")
            if budget > cap:
                why.append(f"每天最多 120 分钟，{n} 天最多装 {cap / 60:g} 小时，"
                           f"可用 {g['hours']:g} 小时装不下")
            elif len(mins) < n:
                why.append(f"每周 {g['hours']:g} 小时分不到每天 30 分钟，集中到 {len(mins)} 天，"
                           f"其余 {n - len(mins)} 天休息")
            if why:
                note = "；".join(why) + f"，本周排 {spent:g} 小时"
                if budget > sum(mins):
                    note += "，没排下的时间建议做整卷模考"
        if note:
            notes.append(f"第 {wi + 1} 周（{fmt_md(w_start)}~{fmt_md(w_end)}）：{note}")
        week_rows.append({
            "week_no": wi + 1, "start": w_start, "end": w_end, "phase": ph["display"],
            "theme": theme, "focus": f"{g['subject']} · {focus} · {len(tasks)} 项任务",
            "tasks": tasks, "hours": round(sum(mins) / 60, 2),
            "avail_hours": g["hours"], "avail_days": n, "note": note,
            "dates": dates, "mins": mins, "used": used, "rested": rested,
        })

    days = []
    for w in week_rows:
        for j, (dt, mi) in enumerate(zip(w["used"], w["mins"])):
            pool = DAY_TASKS[wk_phase[w["week_no"] - 1]["name"]]
            task = pool[(w["week_no"] + j) % len(pool)].format(s=g["subject"])
            s_min = at_min if at_min + mi <= 24 * 60 - 1 else max(0, 24 * 60 - 1 - mi)
            days.append({
                "date": dt, "weekday": WEEK_CN[dt.weekday()], "week_no": w["week_no"],
                "phase": w["phase"], "theme": w["theme"], "goal": g["goal"],
                "subject": g["subject"], "task": task, "minutes": mi,
                "start": clock_str(s_min, 0), "end": clock_str(s_min, mi, True),
                "start_min": s_min,
            })

    return {
        "g": g, "start": start, "weeks": week_rows, "phases": phases,
        "days": days, "notes": notes, "total_hours": round(sum(d["minutes"] for d in days) / 60, 2),
        "weeks_n": weeks_n, "counts": counts,
    }


PHASE_OUTPUT = {
    "打基础": "章节笔记 + 思维导图 + 基础题正确率记录",
    "强化": "专题练习记录 + 错题本 + 易错点清单",
    "冲刺": "真题 / 模拟卷 + 时间分配方案 + 高频考点表",
    "复盘": "错题回炉清单 + 考前 1 页纸",
}
PHASE_ACCEPT = {
    "打基础": "基础题正确率 ≥ 80%，能不看资料讲出整体框架；阶段自测到 {t} 分",
    "强化": "专题题正确率 ≥ 85%，错题本每题能说出错因；阶段自测到 {t} 分",
    "冲刺": "整卷模考得分 ≥ {t} 分，时间分配不超时",
    "复盘": "错题重做正确率 ≥ 90%，考前 1 页纸能默写；自测稳在 {t} 分",
}


def phase_goal_text(g, ph):
    s = g["subject"]
    if ph["name"] == "打基础":
        return f"把{s}的基础打牢：从 {ph['from_score']:g} 分带到 {ph['to_score']:g} 分，通读资料、建立框架"
    if ph["name"] == "强化":
        return f"把{s}的分数从 {ph['from_score']:g} 分提到 {ph['to_score']:g} 分：按专题突破，错题成册"
    if ph["name"] == "冲刺":
        return f"把{s}从 {ph['from_score']:g} 分提到 {ph['to_score']:g} 分：真题模考，按考试节奏走"
    return f"把{s}稳在 {ph['to_score']:g} 分：错题回炉、查漏补缺，考前不丢分"


# ---------- Excel ----------

def write_xlsx(out, plans, at_min):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    HDR = PatternFill("solid", fgColor="DCE6F1")
    HDR2 = PatternFill("solid", fgColor="E2EFDA")
    HDR3 = PatternFill("solid", fgColor="FFF2CC")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    wrap = Alignment(vertical="top", wrap_text=True)

    wb = Workbook()

    def head(ws, row, cols, fill=HDR):
        for j, h in enumerate(cols, 1):
            c = ws.cell(row, j, h)
            c.font = Font(bold=True)
            c.fill = fill
            c.alignment = center
        ws.row_dimensions[row].height = 30

    def widths(ws, ws_widths):
        for j, w in enumerate(ws_widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w

    # 1. 阶段总览
    ws = wb.active
    ws.title = "阶段总览"
    ws["A1"] = "学习计划 · 阶段总览"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = (f"开始 {fmt_d(plans[0]['start'])}　共 {len(plans)} 个目标　"
                f"本机排，不联网、不上传；改目标请改原表后重跑 plan")
    ws["A2"].font = Font(size=9, color="787878")
    head(ws, 4, ["序号", "目标", "科目/主题", "截止日期", "总周数", "基础分", "目标分", "提升",
                 "阶段", "起止日期", "周数", "阶段目标分", "阶段目标", "产出物", "验收标准"])
    r = 5
    for i, p in enumerate(plans, 1):
        g = p["g"]
        for ph in p["phases"]:
            vals = [i, g["goal"], g["subject"], fmt_d(g["deadline"]), p["weeks_n"],
                    round(g["base"], 1), round(g["target"], 1), round(g["target"] - g["base"], 1),
                    ph["display"], f"{fmt_md(ph['start'])}~{fmt_md(ph['end'])}", ph["weeks"],
                    ph["to_score"], ph["goal"], ph["output"], ph["accept"]]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                c.alignment = center if j in (1, 4, 5, 6, 7, 8, 9, 11, 12) else wrap
                if j >= 13:
                    c.font = Font(size=9)
            ws.cell(r, 9).font = Font(bold=True)
            r += 1
        r += 1
    ws.cell(r, 1, "阶段比例：打基础 4 : 强化 4 : 冲刺 1 : 复盘 1；当前基础 > 70 分时改为 2 : 5 : 2 : 1"
                  "（底子好，少花时间打基础，多花在强化和冲刺）。总周数不足 4 周时先砍打基础、再砍复盘。")
    ws.cell(r, 1).font = Font(size=9, color="787878")
    ws.freeze_panes = "A5"
    widths(ws, [6, 24, 16, 12, 8, 8, 8, 7, 14, 15, 6, 11, 40, 30, 40])

    # 2. 周计划
    ws = wb.create_sheet("周计划")
    ws["A1"] = "学习计划 · 周计划"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = "「预计小时」永远 ≤ 「可用小时」：超了就按每天最多 120 分钟缩减，缩减原因写在备注里"
    ws["A2"].font = Font(size=9, color="787878")
    head(ws, 4, ["目标", "科目/主题", "周次", "起止日期", "阶段", "本周主题", "重点",
                 "任务清单", "预计小时", "可用小时", "可用天数", "备注"], HDR2)
    r = 5
    for p in plans:
        g = p["g"]
        for w in p["weeks"]:
            tasks = "\n".join(f"{i}. {t}" for i, t in enumerate(w["tasks"], 1))
            vals = [g["goal"], g["subject"], f"第 {w['week_no']} 周",
                    f"{fmt_md(w['start'])}~{fmt_md(w['end'])}", w["phase"], w["theme"], w["focus"],
                    tasks, w["hours"], w["avail_hours"], w["avail_days"], w["note"]]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                c.alignment = wrap if j in (8, 12) else center
                if j == 8:
                    c.font = Font(size=9)
            ws.cell(r, 9).number_format = "0.0"
            ws.cell(r, 10).number_format = "0.0"
            ws.row_dimensions[r].height = 16 * (len(w["tasks"]) + 1)
            r += 1
    ws.freeze_panes = "A5"
    widths(ws, [22, 14, 8, 14, 12, 20, 24, 40, 9, 9, 9, 40])

    # 3. 每日任务（日历格子）
    ws = wb.create_sheet("每日任务")
    ws["A1"] = "学习计划 · 每日任务（每格 = 任务 + 时长；不排学习的那天写「休息」）"
    ws["A1"].font = Font(bold=True, size=13)
    r = 3
    for i, p in enumerate(plans, 1):
        g = p["g"]
        ws.cell(r, 1, f"【{i}】{g['goal']} — {g['subject']}（{fmt_d(p['start'])} → "
                      f"{fmt_d(g['deadline'])}，每周 {g['hours']:g} 小时，学习日："
                      f"{'、'.join(WEEK_CN[d] for d in g['days'])}）")
        ws.cell(r, 1).font = Font(bold=True, size=11)
        r += 1
        head(ws, r, ["周次（起止）"] + WEEK_CN, HDR3)
        r += 1
        cellmap = {}
        for d in p["days"]:
            cellmap[(d["week_no"], d["date"].weekday())] = f"{d['task']}（{d['minutes']} 分钟）"
        for w in p["weeks"]:
            ws.cell(r, 1, f"第 {w['week_no']} 周（{fmt_md(w['start'])}~{fmt_md(w['end'])}）")
            ws.cell(r, 1).alignment = center
            for wd in range(7):
                c = ws.cell(r, 2 + wd)
                day = w["start"] + timedelta(days=(wd - w["start"].weekday()) % 7)
                v = cellmap.get((w["week_no"], wd))
                if v:
                    c.value = v
                elif day > g["deadline"]:
                    c.value = "—（已过截止日）"
                elif day < p["start"]:
                    c.value = "—（还没开始）"
                elif wd in g["days"]:
                    if w["rested"] and day in w["rested"]:
                        c.value = "休息（本周时间不足，集中到其他天）"
                    else:
                        c.value = "休息"
                else:
                    c.value = "休息"
                c.alignment = Alignment(wrap_text=True, vertical="top")
                c.font = Font(size=9)
                if v:
                    c.fill = PatternFill("solid", fgColor="E2EFDA")
            ws.row_dimensions[r].height = 42
            r += 1
        r += 1
    widths(ws, [20, 26, 26, 26, 26, 26, 22, 22])

    # 4. 任务清单（扁平，和 .ics 一一对应）
    ws = wb.create_sheet("任务清单")
    ws["A1"] = "学习计划 · 任务清单（每行 = 日历里的一条；.ics 按这张表生成）"
    ws["A1"].font = Font(bold=True, size=13)
    head(ws, 3, ["日期", "星期", "周次", "阶段", "目标", "科目/主题", "任务", "时长（分钟）",
                 "开始", "结束"], HDR2)
    r = 4
    for p in plans:
        for d in p["days"]:
            vals = [fmt_d(d["date"]), d["weekday"], f"第 {d['week_no']} 周", d["phase"],
                    d["goal"], d["subject"], d["task"], d["minutes"], d["start"], d["end"]]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                c.alignment = wrap if j == 7 else center
            r += 1
    ws.freeze_panes = "A4"
    widths(ws, [12, 8, 9, 16, 24, 14, 38, 12, 8, 8])

    # 5. 进度表
    ws = wb.create_sheet("进度表")
    ws["A1"] = "学习计划 · 进度表（每周末打勾、填实际小时；偏差超过 20% 就回上周补）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = "「完成」列打 ✔ / ✘；「实际小时」按实际投入填（留空表示还没填）"
    ws["A2"].font = Font(size=9, color="787878")
    head(ws, 4, ["周次", "起止日期", "阶段", "目标", "计划小时", "计划任务",
                 "完成（打勾）", "实际小时", "偏差（实际−计划）", "备注"], HDR2)
    r = 5
    for p in plans:
        g = p["g"]
        for w in p["weeks"]:
            first = w["tasks"][0] if w["tasks"] else ""
            vals = [f"第 {w['week_no']} 周", f"{fmt_md(w['start'])}~{fmt_md(w['end'])}",
                    w["phase"], g["goal"], w["hours"],
                    f"{len(w['tasks'])} 条 · {first}", "", "", "", w["note"]]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                c.alignment = wrap if j in (6, 10) else center
            ws.cell(r, 5).number_format = "0.0"
            ws.cell(r, 8).number_format = "0.0"
            ws.cell(r, 9, None)
            r += 1
    ws.freeze_panes = "A5"
    widths(ws, [9, 14, 16, 24, 10, 40, 10, 10, 16, 36])

    wb.save(str(out))


# ---------- .ics ----------

def _ics_escape(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;")
            .replace(",", "\\,").replace("\r", "").replace("\n", "\\n"))


def _ics_fold(line):
    """按 RFC 5545 折行：每行不超过 75 个字节（中文按 UTF-8 算 3 字节）。"""
    if len(line.encode("utf-8")) <= 75:
        return line
    out, cur, size = [], "", 0
    for ch in line:
        n = len(ch.encode("utf-8"))
        if size + n > 75:
            out.append(cur)
            cur, size = " ", 1
        cur += ch
        size += n
    out.append(cur)
    return "\r\n".join(out)


def write_ics(out, plans, at_min):
    stamp = datetime.now().strftime("%Y%m%dT%H%M%S")
    lines = [
        "BEGIN:VCALENDAR", "VERSION:2.0",
        "PRODID:-//Hopkit//zhiyan-study-plan//CN", "CALSCALE:GREGORIAN",
        "METHOD:PUBLISH", "X-WR-CALNAME:学习计划", "X-WR-TIMEZONE:Asia/Shanghai",
    ]
    for gi, p in enumerate(plans):
        for j, d in enumerate(p["days"]):
            start = d["start_min"]
            end = start + d["minutes"]
            if end > 24 * 60 - 1:
                start = max(0, 24 * 60 - 1 - d["minutes"])
                end = start + d["minutes"]
            desc = (f"目标：{d['goal']}\n科目：{d['subject']}\n阶段：{d['phase']}"
                    f"（第 {d['week_no']} 周）\n本周主题：{d['theme']}\n时长：{d['minutes']} 分钟")
            lines += [
                "BEGIN:VEVENT",
                f"UID:{d['date']:%Y%m%d}-{gi}-{j}@hopkit-study-plan",
                f"DTSTAMP:{stamp}Z",
                f"DTSTART:{ics_time(d['date'], start)}",
                f"DTEND:{ics_time(d['date'], end)}",
                f"SUMMARY:{_ics_escape(d['subject'] + '｜' + d['task'])}",
                f"DESCRIPTION:{_ics_escape(desc)}",
                "TRANSP:OPAQUE",
                "END:VEVENT",
            ]
    lines.append("END:VCALENDAR")
    text = "\r\n".join(_ics_fold(x) for x in lines) + "\r\n"
    out.write_bytes(text.encode("utf-8"))


# ---------- Word ----------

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


def write_docx(out, plans, at_min):
    d = Doc()
    d.p("学习计划说明", 20, "黑体", True, center=True, after=2)
    end = max(p["g"]["deadline"] for p in plans)
    d.p(f"{fmt_d(plans[0]['start'])} → {fmt_d(end)}　｜　{len(plans)} 个目标　｜　"
        f"本机排，不联网、不上传", 9.5, color=(110, 110, 110), center=True, after=10)

    d.h("一、目标与周期")
    rows = []
    for p in plans:
        g = p["g"]
        rows.append([g["goal"], g["subject"], fmt_d(g["deadline"]), f"{p['weeks_n']} 周",
                     f"{g['base']:g} → {g['target']:g}",
                     f"{g['hours']:g} 小时 / 周",
                     "、".join(WEEK_CN[x] for x in g["days"])])
    d.table(["目标", "科目 / 主题", "截止日期", "总周数", "基础分 → 目标分", "每周可用", "学习日"],
            rows, [3.6, 2.6, 2.2, 1.5, 2.6, 2.4, 3.4], 9)
    for p in plans:
        for w in p["g"].get("warns", []):
            d.hint(f"· {p['g']['goal']}：{w}")

    d.h("二、阶段怎么划")
    d.p("按「当前基础 → 目标分」的差值，把整个周期分成四段：打基础、强化、冲刺、复盘。"
        "默认比例 4 : 4 : 1 : 1 —— 前面的时间用来搭框架、补基础，中间按专题突破，"
        "最后两周留给真题模考和考前复盘。", after=3)
    d.p("当前基础高于 70 分时改成 2 : 5 : 2 : 1：底子已经够，少花时间打基础，多花在强化和冲刺上。"
        "总周数不足 4 周时，先砍打基础、再砍复盘（时间不够只能先保分数）。", after=4)
    for i, p in enumerate(plans, 1):
        d.p(f"{i}. {p['g']['goal']}（{p['g']['subject']}，共 {p['weeks_n']} 周）", 11, bold=True, before=4)
        rows = [[ph["display"], week_span(ph),
                 f"{fmt_md(ph['start'])}~{fmt_md(ph['end'])}",
                 f"{ph['from_score']:g} → {ph['to_score']:g}",
                 ph["goal"], ph["output"], ph["accept"]] for ph in p["phases"]]
        d.table(["阶段", "周次", "起止", "阶段目标分", "这段要干什么", "产出物", "验收标准"],
                rows, [1.9, 2.0, 2.0, 1.8, 4.6, 3.2, 4.0], 8.5)

    d.h("三、周计划怎么排")
    d.p("每周一个主题、一句重点、3–5 条任务，预计小时数按「每周可用小时 ÷ 可用天数」分到每天。"
        "两条硬规矩：① 每周预计小时不超过你填的可用小时；② 每天的任务不超过 120 分钟、不低于 30 分钟。"
        "可用时间多到每天超过 120 分钟时，多出来的时间不硬塞，建议拿去做整卷模考。", after=3)
    d.p("每周排几项任务跟时间走：可用不到 2 小时排 3 项，2–8 小时排 4 项，8 小时以上排 5 项。", after=4)
    notes = [(p["g"]["goal"], n) for p in plans for n in p["notes"] if n]
    if notes:
        d.p("这次排下来有这些周做了缩减（原因都在这里，照着调整就行）：", 10.5, bold=True)
        for goal, n in notes[:40]:
            d.hint(f"· {goal}：{n}")
        if len(notes) > 40:
            d.hint(f"· 另有 {len(notes) - 40} 条见《学习计划.xlsx》的「周计划」备注列")
    else:
        d.p("每个学习日都排得下，没有需要缩减的周。", 10.5)

    d.h("四、每天怎么练")
    d.p(f"每个学习日一条，默认从 {clock_str(at_min, 0)} 开始，时长按当天的任务走"
        f"（30–120 分钟）。日历文件《学习计划.ics》就是这个安排：每个学习日一条，"
        f"标题是任务、备注里是目标和阶段，导进手机日历或电脑日历就能提醒。", after=3)
    d.p("没排学习的那天是休息日——休息不是浪费，是计划的一部分。可用时间少到每天不足 30 分钟时，"
        "会集中到更少的几天，其余天明确写「休息」，不留空档让你自己猜。", after=3)

    d.h("五、进度怎么跟")
    d.p("《学习计划.xlsx》的「进度表」按周一行：每周末做两件事——① 完成了打 ✔，没完成打 ✘ 并写原因；"
        "② 填「实际小时」。偏差（实际 − 计划）超过 20% 就不要硬追：低于计划就把下一周的任务砍一条，"
        "高于计划说明估少了，把后面的任务往前挪。", after=3)
    d.p("连续两周完成率低于 70%，问题不在执行力，在计划本身：要么每周可用小时填高了，"
        "要么阶段目标定猛了，回到表里改数字重跑一次 plan。", after=3)

    d.h("六、规矩")
    d.p("1. 只按你表里的目标和时间排，不替你编基础分、不虚报进度。", after=2)
    d.p("2. 不联网、不上传、不调模型，目标和分数都只在本机。", after=2)
    d.p("3. 每周可用时间是自己填的，填高了计划一定崩：宁可按 70% 的时间排。", after=2)
    d.p("4. 计划是草稿，跑两周就要按实际完成率改一次，改完重跑 plan 出新的表和日历。", after=2)
    d.save(out)


# ---------- 命令 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "学习目标示例.xlsx")
    today = date.today()
    rows = [
        ["通过中级会计职称（财务管理）", "中级财务管理", today + timedelta(days=84),
         7, "周二、周四、周六、周日", 55, 85, 1, "工作日晚 1 小时，周末各 2–3 小时"],
        ["英语六级过线 500 分", "英语六级", today + timedelta(days=56),
         6, "周一、周三、周五", 62, 90, 2, "只放三天，其余天休息"],
    ]
    wb = Workbook()
    ws = wb.active
    ws.title = "学习目标"
    ws["A1"] = "学习目标（示例，数字是编的；改成自己的目标和时间，再跑 check / plan）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["目标", "科目/主题", "截止日期", "每周可用小时数", "可用的星期几",
            "当前基础（0–100 分）", "目标分数（0–100 分）", "每周可休息日", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.row_dimensions[2].height = 32
    for i, row in enumerate(rows, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 3:
                c.number_format = "yyyy-mm-dd"
            if j in (4, 6, 7, 8):
                c.number_format = "0"
            c.alignment = Alignment(vertical="center", wrap_text=j in (1, 5, 9))
        ws.row_dimensions[i].height = 30
    for j, w in enumerate([26, 16, 13, 15, 22, 17, 17, 13, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("填表说明")
    for i, t in enumerate([
        "目标：这次要达成的结果，写清楚（例：通过中级会计职称（财务管理））。一次排 1–3 个最稳。",
        "科目/主题：具体学什么，会出现在每天的任务里（例：中级财务管理）。",
        "截止日期：考试日 / 交稿日，写到日（例：2026-03-15）。早于开始日的排不出来。",
        "每周可用小时数：一周真正能挤出来的小时数，别按理想值填（例：10）。填 0 排不出来。",
        "可用的星期几：填「周二、周四、周六、周日」或「2,4,6,7」，也认「工作日」「周末」「每天」。",
        "当前基础（0–100 分）：现在大概能考多少分，会决定阶段比例（>70 分少排打基础）。",
        "目标分数（0–100 分）：想到多少分，必须高于当前基础；不填按 90 算。",
        "每周可休息日：一周至少留几天休息（例：1）。学习日多于 7 减休息日时，会自动去掉靠后的日子。",
        "改完表先跑 check，全 ✔ 再跑 plan。",
    ], 1):
        ws2.cell(i, 1, t)
        ws2.cell(i, 1).alignment = Alignment(wrap_text=True, vertical="top")
        ws2.row_dimensions[i].height = 30
    ws2.column_dimensions["A"].width = 96
    wb.save(str(out))
    print(f"已存：{out}")
    print(f"{len(rows)} 个目标（截止日分别是 12 周和 8 周后）：")
    print("  · 通过中级会计职称（财务管理）：每周 7 小时，四个学习日，基础 55 → 目标 85")
    print("  · 英语六级过线 500 分：每周 6 小时，三个学习日，基础 62 → 目标 90")
    print("\n接着跑：check 学习目标示例.xlsx　然后　plan 学习目标示例.xlsx")
    return 0


def cmd_check(a):
    if a.file:
        f = hk.need_file(a.file, ".xlsx", ".csv")
        goals = load_goals(f)
        start = parse_date(a.start, "开始日") if a.start else next_monday()
        if a.hours is not None:
            for g in goals:
                g["hours"] = float(a.hours)
        print(f"检查 {f.name}：{len(goals)} 个目标，开始日 {fmt_d(start)}\n")
        bad = 0
        for i, g in enumerate(goals, 1):
            errs, warns = prepare(g, start)
            head = f"  {'✘' if errs else '✔'} 第 {i} 个（{g['goal']} / {g['subject']}）"
            print(head + f"：基础 {g['base']:g} → 目标 {g['target']:g}，"
                         f"截止 {fmt_d(g['deadline'])}，每周 {g['hours']:g} 小时，"
                         f"学习日 {'、'.join(WEEK_CN[x] for x in g['days']) or '—'}")
            for e in errs:
                print(f"      ✘ {e}")
            for w in warns:
                print(f"      ⚠ {w}")
            if errs:
                bad += 1
        print()
        if bad:
            print(f"结论：{bad} 个目标排不出计划，按上面的 ✘ 改表，改完再 check。")
            return 2
        print("结论：都能排。接着跑 plan 出学习计划、日历和说明。")
        return 0

    print("参数校验：用已知算例检查阶段划分和每日分钟分配")
    bad = 0
    for weeks in list(range(1, 61)) + [78, 104, 156]:
        for base in (0, 40, 55, 70, 71, 90):
            c = phase_counts(weeks, base)
            if sum(c) != weeks:
                print(f"  ✘ {weeks} 周 / 基础 {base}：阶段合计 {sum(c)} ≠ {weeks}")
                bad += 1
            if weeks >= 4 and min(c) < 1:
                print(f"  ✘ {weeks} 周 / 基础 {base}：有阶段是 0 周 {c}")
                bad += 1
            if any(x < 0 for x in c):
                print(f"  ✘ {weeks} 周 / 基础 {base}：出现负数 {c}")
                bad += 1
    cases = [(0, 3, []), (25, 1, [25]) if False else (30, 1, [30]), (30, 4, [30]), (60, 4, [30, 30]),
             (100, 4, [30, 35, 35]), (200, 2, [100, 100]), (240, 4, [60, 60, 60, 60]),
             (500, 2, [120, 120]), (240, 5, [45, 45, 50, 50, 50]), (720, 6, [120] * 6)]
    for total, n, want in cases:
        got = split_minutes(total, n)
        if sum(got) > total or any(not (DAY_MIN <= x <= DAY_MAX) for x in got) or len(got) > n:
            print(f"  ✘ {total} 分钟分 {n} 天：得到 {got}（超出上限或越界）")
            bad += 1
        if want and got != want:
            print(f"  ✘ {total} 分钟分 {n} 天：得到 {got}，应为 {want}")
            bad += 1
    for total, n in [(45, 4), (75, 3), (170, 4), (300, 7), (5, 3)]:
        got = split_minutes(total, n)
        if any(not (DAY_MIN <= x <= DAY_MAX) for x in got) or (total >= DAY_MIN and not got):
            print(f"  ✘ {total} 分钟分 {n} 天：得到 {got}")
            bad += 1
    for weeks, base, want in [(12, 55, [5, 5, 1, 1]), (12, 80, [2, 6, 3, 1]),
                              (4, 55, [1, 1, 1, 1]), (2, 55, [0, 1, 1, 0]),
                              (3, 80, [0, 2, 1, 0])]:
        got = phase_counts(weeks, base)
        if got != want:
            print(f"  ✘ {weeks} 周 / 基础 {base}：得到 {got}，应为 {want}")
            bad += 1
    days_cases = [("周一、周三、周五", [0, 2, 4]), ("1,3,5", [0, 2, 4]),
                  ("工作日", [0, 1, 2, 3, 4]), ("周末", [5, 6]), ("每天", list(range(7))),
                  ("周二至周四", [1, 2, 3]), ("周日", [6])]
    for s, want in days_cases:
        got = parse_days(s)
        if got != want:
            print(f"  ✘ 星期「{s}」：得到 {got}，应为 {want}")
            bad += 1
    if bad:
        print(f"结论：{bad} 个算例不对，先别用。")
        return 2
    print(f"  ✔ 阶段划分 {len(list(range(1, 61)) + [78, 104, 156]) * 6} 组、"
          f"分钟分配 {len(cases) + 5} 组、星期解析 {len(days_cases)} 组，全部对得上")
    print("结论：引擎正常，可以 plan。")
    print("（阶段比例 4:4:1:1，基础 >70 分改 2:5:2:1；每天 30–120 分钟，5 分钟一档）")
    return 0


def cmd_plan(a):
    f = hk.need_file(a.file, ".xlsx", ".csv")
    goals = load_goals(f)
    start = parse_date(a.start, "开始日") if a.start else next_monday()
    if a.hours is not None:
        if a.hours <= 0:
            raise hk.UserError(f"--hours 要大于 0（现在是 {a.hours:g}）")
        for g in goals:
            g["hours"] = float(a.hours)
    at_min = parse_clock(a.at)

    errs = []
    for g in goals:
        e, w = prepare(g, start)
        g["warns"] = w
        if e:
            errs.append(f"· {g['goal']}：{'；'.join(e)}")
    if errs:
        raise hk.UserError(f"这 {len(errs)} 个目标排不出计划，先改表：\n" + "\n".join(errs))

    plans = [build_plan(g, start, at_min) for g in goals]

    print("学习计划（本机排，不联网、不上传）\n")
    for i, p in enumerate(plans, 1):
        g = p["g"]
        print(f"【{i}】{g['goal']} — {g['subject']}")
        print(f"  周期 {fmt_d(p['start'])} → {fmt_d(g['deadline'])}（{p['weeks_n']} 周）；"
              f"每周 {g['hours']:g} 小时；学习日 "
              f"{'、'.join(WEEK_CN[x] for x in g['days'])}；基础 {g['base']:g} → 目标 {g['target']:g}")
        print("  阶段：" + " / ".join(f"{ph['display']} {ph['weeks']} 周" for ph in p["phases"]))
        shown = p["weeks"][:16]
        for w in shown:
            print(f"    第 {w['week_no']:>2} 周 {fmt_md(w['start'])}~{fmt_md(w['end'])}  "
                  f"{pad(w['phase'], 12)} {pad(w['theme'][:22], 26)} {w['hours']:>4.1f} 小时")
        if len(p["weeks"]) > len(shown):
            print(f"    …… 其余 {len(p['weeks']) - len(shown)} 周见《学习计划.xlsx》「周计划」")
        print(f"  共 {len(p['days'])} 个学习日，计划 {p['total_hours']:g} 小时")
        for w in g["warns"]:
            print(f"  提示：{w}")
        print()

    d = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_x = hk.new_path(d / "学习计划.xlsx")
    out_i = hk.new_path(d / "学习计划.ics")
    out_d = hk.new_path(d / "计划说明.docx")
    write_xlsx(out_x, plans, at_min)
    write_ics(out_i, plans, at_min)
    write_docx(out_d, plans, at_min)
    print(f"已存：{out_x}")
    print(f"已存：{out_i}（{sum(len(p['days']) for p in plans)} 条日程，导进手机/电脑日历就能提醒）")
    print(f"已存：{out_d}")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读目标表、能写计划 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写计划说明 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("内置：阶段比例 4:4:1:1（基础 >70 分改 2:5:2:1）、每天 30–120 分钟分配、六种星期写法")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="sp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def add_common(c, default_file=None):
        c.add_argument("file", nargs="?", default=default_file,
                       help="学习目标表（.xlsx / .csv，默认 学习目标示例.xlsx）")
        c.add_argument("--start", help="开始日（默认下周一，写成 2026-01-05）")
        c.add_argument("--hours", type=float, help="覆盖表里的每周可用小时数（所有目标都按这个排）")

    c = s.add_parser("plan", help="排阶段、周计划和每日任务，出 Excel、.ics 和 Word 说明")
    add_common(c, "学习目标示例.xlsx")
    c.add_argument("--at", default="19:30", help="学习从几点开始（默认 19:30，日历按这个时间）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")
    c = s.add_parser("check", help="校验目标表（截止日、可用小时、基础分、目标分）；不带文件时自检引擎")
    add_common(c)
    c = s.add_parser("sample", help="造一份 2 个目标的示例表")
    c.add_argument("--out")
    return hk.run(p, {"plan": cmd_plan, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
