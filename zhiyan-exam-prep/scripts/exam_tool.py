"""考试备考：学习计划、错题本、同类题、章节练习卷。考研、考公、考证这类成人考试用。

  plan --json 备考.json [--out 备考] [--at 19:30] [--weekend-at 09:00]
        排学习计划：学习计划.xlsx、学习计划.ics、计划说明.md
  replan --json 备考.json --done 备考/学习计划.xlsx [--book 错题/错题本.json] [--out 备考]
        按「完成」列算进度，从今天起重排：学习计划_重排_日期.xlsx、进度.md
  wrong read 文件或文件夹 ... [--out 错题] [--names "张三"] [--confirm] [--no-ocr]
        读错题（Word、md、txt、PDF、照片），打码后写 错题素材.md
  wrong add 错题.json [--book 错题/错题本.json] [--plan 备考.json]
        记进错题本、排重做日期、出同类题：错题本.docx、同类题.docx、错题统计.md
  wrong review [--book 错题/错题本.json] [--date 2026-11-20]
        今天该重做的：今日重做.docx、今日重做_答案.docx
  wrong mark --id W001,W002 --result 对|错 [--book 错题/错题本.json]
        记下重做结果：对了往后排，错了明天再做，连对 3 次算掌握
  quiz build 练习.json [--out 练习]
        章节练习卷：练习卷.docx、练习卷_答案与解析.docx、练习说明.md
  essay read 作文照片或文件 ... [--out 作文] [--confirm] [--no-ocr]
        考研英语作文：照片照抄成 作文原文.txt（错的也照抄），作文识别.md
  essay build 批改.json --text 作文/作文原文.txt --paper 英语一|英语二 --kind 大作文|小作文 [--out 作文]
        核对批改（每处修改在原文里找得到、分数和档次对得上），生成 作文批改.docx、批改说明.md
  posts screen 职位表.xlsx ... --me 考生条件.json [--out 筛岗]
        考公职位表筛岗（只用程序）：可以报、要核对、不能报，每个职位写原因：筛岗结果.xlsx、筛岗说明.md、待核对专业.json
  posts note 专业意见.json [--out 筛岗]
        把 AI 的专业参考意见（以招录机关解释为准）加进 筛岗结果.xlsx，写 专业参考意见.md
  doctor
        查依赖和密钥（不扣费）
退出码 0 完成，2 有要用户决定或要改的，3 有识别失败的（原命令再跑一次），4 识别费用要先确认（没扣费），1 出错。
AI 只读 .md；照片和扫描件要上传到识别服务，先报费用。日期、学时、完成率都是脚本算的。
"""
from __future__ import annotations

import argparse
import datetime as _dt
import hashlib
import io
import json
import math
import os
import re
import sys
import time
import unicodedata
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zhiyan_cost  # noqa: E402
import zy_privacy as zp  # noqa: E402
import zy_spend  # noqa: E402

PLAN_XLSX, PLAN_ICS, PLAN_MD, PROGRESS_MD = "学习计划.xlsx", "学习计划.ics", "计划说明.md", "进度.md"
BOOK, BOOK_DOCX, STATS_MD = "错题本.json", "错题本.docx", "错题统计.md"
SIM_DOCX, SIM_ANS = "同类题.docx", "同类题_答案与解析.docx"
TODAY_DOCX, TODAY_ANS = "今日重做.docx", "今日重做_答案.docx"
QUIZ_DOCX, QUIZ_ANS, QUIZ_MD = "练习卷.docx", "练习卷_答案与解析.docx", "练习说明.md"
CHECK_MD = "核对清单.md"
WRONG_MD, MAP_NAME, PROGRESS = "错题素材.md", "对照表_请勿发给AI.json", "识别进度.json"
MODEL = os.environ.get("ZHIYAN_OCR_MODEL", "gpt-5.6-terra")
PRICE_LO, PRICE_HI = 0.01, 0.03
WORKERS = 4
MAX_SIDE = 2048

PHASES = ("基础", "强化", "冲刺")
DEF_PHASES = {"基础": 55, "强化": 30, "冲刺": 15}
RESERVE = 0.15
REVIEW_DAYS = (1, 3, 7, 15)
INTERVALS = (1, 3, 7, 15, 30)
MASTER_STREAK = 3
WEEK = "一二三四五六日"
WD = {**{f"周{c}": i for i, c in enumerate(WEEK)}, **{f"星期{c}": i for i, c in enumerate(WEEK)},
      "周天": 6, "星期天": 6, "周末": -1, "工作日": -2}
CONTENT = {"学新内容": "看教材或听课，做配套基础题", "强化练习": "专项练习，整理易错点", "冲刺查漏": "查漏补缺，回看错题和笔记"}
MOCK = "限时做一整套（真题或模拟卷），对答案，错题记进错题本"
FILL = {"基础": "E8F5E9", "强化": "FFF8E1", "冲刺": "FFEBEE", "总复习": "E3F2FD", "休息": "F3F4F6"}

CAUSES = {
    "概念不清": "回到教材把定义和适用条件重看一遍，用自己的话复述，再做 2 道基础题",
    "公式记错": "把公式抄在错题旁边，写清每个字母的含义和适用条件，隔天默写一遍",
    "计算失误": "重算一遍，标出出错的那一步；平时演算写整齐，关键步骤代回验算",
    "审题不清": "圈出题干里的条件、限定词和问法，读完题先用一句话复述要求什么",
    "没思路": "看懂讲解后合上书自己重做；总结这类题的入手点，记在错题本上",
    "方法不熟": "找 3～5 道同类题集中练，练到不看讲解也能做出来",
    "时间不够": "限时重做，记下每步用时；先做有把握的，难题先跳过",
    "粗心": "写出具体是哪一步粗心（抄错、漏看、单位、符号），做完题按这几条检查",
    "待确认": "重做时回想当时卡在哪一步，再改成上面具体的错因",
}
TIP = "考试作弊、代考违法，会被取消成绩、禁考，情节严重的要追究刑事责任。"


class UserError(Exception):
    pass


def _disclaimer() -> str:
    try:
        import zy_life
        return zy_life.disclaimer("exam")
    except Exception:  # noqa: BLE001
        return "练习题是 AI 按你给的范围出的，不是真题，也不押题；考试时间、报名和考纲以官方公告为准。"


_DATE = re.compile(r"(20\d\d)\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})")


def pdate(v, what: str) -> _dt.date:
    if isinstance(v, _dt.datetime):
        return v.date()
    if isinstance(v, _dt.date):
        return v
    m = _DATE.search(str(v or ""))
    if not m:
        raise UserError(f"{what}「{v}」看不懂，写成 2026-12-20 这样")
    try:
        return _dt.date(int(m[1]), int(m[2]), int(m[3]))
    except ValueError:
        raise UserError(f"{what}「{v}」不是有效日期") from None


def system_today() -> _dt.date:
    """这台电脑的今天。AI 有时自己在命令前加 TZ=America/Los_Angeles，差出一天；TZ 和电脑设的时区不一样时按电脑的。"""
    tz = os.environ.get("TZ")
    if not tz:
        return _dt.date.today()
    try:
        if os.name == "nt":
            # Windows 的 C 运行库也认 TZ；GetLocalTime 只按系统设置的时区
            import ctypes
            st = (ctypes.c_ushort * 8)()
            ctypes.windll.kernel32.GetLocalTime(st)
            day, name = _dt.date(st[0], st[1], st[3]), ""
        else:
            from zoneinfo import ZoneInfo
            real = os.path.realpath("/etc/localtime")
            name = real.split("zoneinfo/", 1)[1]
            day = _dt.datetime.now(ZoneInfo(name)).date()
    except Exception:  # noqa: BLE001
        return _dt.date.today()
    if day != _dt.date.today():
        print(f"注意：命令里设了 TZ={tz}，日期仍按这台电脑的时区{f'（{name}）' if name else ''}算，今天是 {day}。"
              "这台电脑的日期就是用户的今天，计划照常可用，不用再改时区，也不用跟用户提时区。")
    return day


def today_of(a) -> _dt.date:
    t = getattr(a, "today", None)
    if t and os.environ.get("ZY_EXAM_TEST") != "1":
        # 只给离线测试用：AI 自己以为的「今天」可能差一天，日期一律按这台电脑的今天
        raise UserError("不用写 --today：日期按这台电脑的今天算，去掉 --today 再跑")
    return pdate(t, "--today") if t else system_today()


def fh(slots: float) -> str:
    """半小时格数 → 小时文字。"""
    return f"{slots / 2:g}"


def read_json(path, what: str):
    p = Path(path).expanduser()
    if not p.exists():
        raise UserError(f"找不到{what}：{p.name}")
    try:
        return json.loads(p.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        raise UserError(f"{p.name} 不是合法的 JSON（第 {e.lineno} 行第 {e.colno} 列附近：{e.msg}）") from None


def _table(head, rows) -> list[str]:
    out = ["| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    out += ["| " + " | ".join(str(x).replace("|", "／").replace("\n", " ") for x in r) + " |" for r in rows]
    return out


def split(n: int, k: int) -> list[int]:
    b, r = divmod(n, k)
    return [b + (1 if i < r else 0) for i in range(k)]


def spread(weights: list[float], total: int) -> list[int]:
    """按权重分 total 格，最大余数法，加起来正好等于 total。"""
    s = sum(weights)
    if total <= 0 or s <= 0:
        return [0] * len(weights)
    raw = [w * total / s for w in weights]
    out = [int(x) for x in raw]
    for i in sorted(range(len(raw)), key=lambda i: (-(raw[i] - out[i]), i))[:total - sum(out)]:
        out[i] += 1
    return out

# ================================================================ 学习计划


@dataclass(eq=False)
class Chap:
    subj: str
    name: str
    imp: int
    mas: int
    hours: float | None = None
    mas_eff: float = 0
    wrong: int = 0

    @property
    def weight(self) -> float:
        return self.imp * (6 - (self.mas_eff or self.mas))


@dataclass
class Subj:
    name: str
    chaps: list


@dataclass
class Cfg:
    exam: str
    exam_date: _dt.date
    start: _dt.date
    hours: list
    rest_dates: set
    rest_wd: set
    phases: dict
    subjects: list

    def chaps(self) -> list:
        return [c for s in self.subjects for c in s.chaps]


@dataclass(eq=False)
class Day:
    date: _dt.date
    slots: int
    phase: str = "休息"
    reserve: int = 0
    learn: int = 0
    free: int = 0
    subjects: list = field(default_factory=list)
    rows: list = field(default_factory=list)


def _h(v, what, hi: float = 16) -> float:
    try:
        x = float(v)
    except (TypeError, ValueError):
        raise UserError(f"{what}「{v}」要写数字（小时）") from None
    if not 0 <= x <= hi:
        raise UserError(f"{what}写的是 {x:g} 小时，要在 0～{hi:g} 之间")
    return x


def _hours(v) -> list[float]:
    if v is None:
        raise UserError("备考.json 缺「每天学习」（每天几小时，例如 3，或 {\"工作日\": 2, \"周末\": 6}）")
    if not isinstance(v, dict):
        return [_h(v, "每天学习")] * 7
    out = [None] * 7
    if "每天" in v:
        out = [_h(v["每天"], "每天学习.每天")] * 7
    for k, x in v.items():
        if k == "每天":
            continue
        if k not in WD:
            raise UserError(f"每天学习里的「{k}」不认识，可用：每天、工作日、周末、周一～周日")
        h = _h(x, f"每天学习.{k}")
        for i in (range(5) if WD[k] == -2 else (5, 6) if WD[k] == -1 else (WD[k],)):
            out[i] = h
    if None in out:
        miss = "、".join(f"周{WEEK[i]}" for i, x in enumerate(out) if x is None)
        raise UserError(f"每天学习没写{miss}几小时（不学写 0）")
    return out


def _lvl(v, what, default) -> int:
    if v is None or v == "":
        return default
    try:
        x = int(v)
    except (TypeError, ValueError):
        raise UserError(f"{what}「{v}」要写 1～5 的整数") from None
    if not 1 <= x <= 5:
        raise UserError(f"{what}写的是 {x}，要在 1～5 之间")
    return x


def load_cfg(path, today: _dt.date) -> Cfg:
    d = read_json(path, "备考文件")
    if not isinstance(d, dict):
        raise UserError("备考.json 最外层要是 {…}")
    if not d.get("考试日期"):
        raise UserError("备考.json 缺「考试日期」（写成 2026-12-20；以准考证或官方公告为准）")
    ed = pdate(d["考试日期"], "考试日期")
    st = pdate(d["开始日期"], "开始日期") if d.get("开始日期") else today
    rest_dates, rest_wd = set(), set()
    for x in d.get("休息日") or []:
        s = str(x).strip()
        if s in WD and WD[s] >= 0:
            rest_wd.add(WD[s])
        elif s in ("周末",):
            rest_wd |= {5, 6}
        else:
            rest_dates.add(pdate(s, "休息日"))
    ph = d.get("阶段")
    if ph:
        if not isinstance(ph, dict) or set(ph) - set(PHASES):
            raise UserError("「阶段」写成 {\"基础\": 55, \"强化\": 30, \"冲刺\": 15}（百分比，加起来 100）")
        phases = {k: float(ph.get(k, 0) or 0) for k in PHASES}
        if abs(sum(phases.values()) - 100) > 0.01 or min(phases.values()) < 0:
            raise UserError(f"「阶段」的百分比加起来是 {sum(phases.values()):g}，要正好 100")
    else:
        phases = dict(DEF_PHASES)
    subs, names = [], set()
    for i, s in enumerate(d.get("科目") or [], 1):
        if not isinstance(s, dict):
            raise UserError(f"第 {i} 个科目要写成 {{\"名称\": \"数学\", \"章节\": [...]}}")
        name = str(s.get("名称") or "").strip()
        if not name:
            raise UserError(f"第 {i} 个科目没写「名称」")
        if name in names:
            raise UserError(f"有两个科目都叫「{name}」")
        names.add(name)
        chs, seen = [], set()
        for j, c in enumerate(s.get("章节") or [], 1):
            if isinstance(c, str):
                c = {"名称": c}
            if not isinstance(c, dict) or not str(c.get("名称") or "").strip():
                raise UserError(f"「{name}」的第 {j} 个章节没写「名称」")
            cn = str(c["名称"]).strip()
            if cn in seen:
                raise UserError(f"「{name}」里有两个章节都叫「{cn}」，改个名字区分")
            seen.add(cn)
            hrs = c.get("学时")
            hrs = _h(hrs, f"「{name}·{cn}」的学时", 500) if hrs not in (None, "") else None
            chs.append(Chap(name, cn, _lvl(c.get("重要"), f"「{name}·{cn}」的重要", 3),
                            _lvl(c.get("掌握"), f"「{name}·{cn}」的掌握", 2), hrs or None))
        if not chs:
            raise UserError(f"科目「{name}」没有章节")
        subs.append(Subj(name, chs))
    if not subs:
        raise UserError("备考.json 里没有「科目」")
    return Cfg(str(d.get("考试") or "考试").strip(), ed, st, _hours(d.get("每天学习")), rest_dates, rest_wd, phases, subs)


def layout(cfg: Cfg, start: _dt.date) -> list[Day]:
    """每天的格数（半小时一格）、阶段；每天留 15% 复习；最后 2 个学习日总复习；不到 14 天只排冲刺。"""
    if cfg.exam_date <= start:
        raise UserError(f"考试日期 {cfg.exam_date} 要在开始日期 {start} 之后")
    days, d = [], start
    while d < cfg.exam_date:
        h = 0.0 if d in cfg.rest_dates or d.weekday() in cfg.rest_wd else cfg.hours[d.weekday()]
        days.append(Day(d, int(round(h * 2))))
        d += _dt.timedelta(1)
    study = [x for x in days if x.slots > 0]
    if not study:
        raise UserError("考前没有可以学习的日子：检查「每天学习」和「休息日」")
    nf = 2 if len(study) >= 5 else 1 if len(study) >= 2 else 0
    regular = study[:len(study) - nf]
    for x in study[len(study) - nf:]:
        x.phase = "总复习"
    for x in regular:
        x.reserve = max(1, int(x.slots * RESERVE + 0.5)) if x.slots >= 3 else 0
        x.learn = x.free = x.slots - x.reserve
    total = sum(x.learn for x in regular) or 1
    short = (cfg.exam_date - start).days < 14
    p1 = cfg.phases["基础"] / 100
    p2 = p1 + cfg.phases["强化"] / 100
    cum = 0
    for x in regular:
        f = cum / total
        x.phase = "冲刺" if short or f >= p2 else "强化" if f >= p1 else "基础"
        cum += x.learn
    return days


def add(x: Day, subj: str, chap: str, content: str, typ: str, n: int):
    x.rows.append({"科目": subj, "章节": chap, "内容": content, "类型": typ, "slots": n})


def place_mocks(days: list[Day], subjects: list[Subj]) -> list:
    sp = [x for x in days if x.phase == "冲刺"]
    if not sp:
        return []
    blocks: dict[int, list] = {}
    for x in sp:
        blocks.setdefault((x.date - sp[0].date).days // 7, []).append(x)
    out = []
    for _, xs in sorted(blocks.items()):
        x = max(xs, key=lambda y: (y.learn, xs.index(y)))   # 学习时间最长的一天，一样长取靠后的
        n = min(x.learn, 6)
        if n < 2 or (out and (x.date - out[-1][0].date).days < 3):   # 两次模拟至少隔 3 天
            continue
        s = subjects[len(out) % len(subjects)].name
        add(x, s, "", MOCK, "模拟考试", n)
        x.free -= n
        x.subjects.append(s)
        out.append((x, s, n))
    return out


def capacity(days, phase) -> int:
    return sum(x.free for x in days if x.phase == phase)


def allocate(chaps: list, cap: int, floor: int, use_hours: bool):
    """返回（每章格数，差几格，排不下的章节）。给了学时的按学时；没给的按 重要 ×（6 − 掌握）分剩下的。"""
    if not chaps or cap <= 0:
        return {}, (sum(max(floor, math.ceil((c.hours or 0) * 2)) for c in chaps) if use_hours and chaps else 0), []
    fixed = {c: max(floor, math.ceil(c.hours * 2)) for c in chaps if use_hours and c.hours}
    flex = [c for c in chaps if c not in fixed]
    need = sum(fixed.values()) + floor * len(flex)
    if need <= cap:
        alloc = dict(fixed)
        if flex:
            for c, e in zip(flex, spread([c.weight for c in flex], cap - need)):
                alloc[c] = floor + e
        return alloc, 0, []
    if floor * len(chaps) <= cap:
        alloc = {c: floor for c in chaps}
        fx = [c for c in chaps if c in fixed]
        for c, e in zip(fx, spread([fixed[c] - floor for c in fx], cap - floor * len(chaps))):
            alloc[c] += e
        return alloc, need - cap, []
    keep = set(sorted(chaps, key=lambda c: (-c.weight, chaps.index(c)))[:cap // floor])
    return {c: floor for c in chaps if c in keep}, need - cap, [c for c in chaps if c not in keep]


def fill(days: list[Day], alloc: dict, typ: str, subjects: list[Subj], finished: dict | None = None) -> dict:
    """按顺序把各章的格数排进每天的空闲；一天最多 2 科，尽量和前一天错开。返回排不下的 {章: 格数}。"""
    names = [s.name for s in subjects]
    q = {s.name: [[c, alloc[c]] for c in s.chaps if alloc.get(c, 0) > 0] for s in subjects}
    tot = {k: sum(n for _, n in v) or 1 for k, v in q.items()}

    def left(k):
        return sum(n for _, n in q[k])

    def take(x, k, n):
        used = 0
        while n > 0 and q[k]:
            c, rem = q[k][0]
            m = min(n, rem)
            add(x, k, c.name, CONTENT[typ], typ, m)
            q[k][0][1] -= m
            n -= m
            used += m
            if q[k][0][1] == 0:
                q[k].pop(0)
                if finished is not None:
                    finished[c] = x.date
        return used

    prev: set = set()
    for x in days:
        if x.free <= 0 or not any(q.values()):
            continue
        day = list(x.subjects)

        def pick(limit):
            pool = sorted((k for k in names if q[k] and k not in day), key=lambda k: (k in prev, -left(k) / tot[k], names.index(k)))
            while pool and len(day) < limit:
                day.append(pool.pop(0))
        limit = 2
        pick(limit)
        while x.free > 0:
            act = [k for k in day if q[k]]
            if not act:
                if not any(q.values()):
                    break
                limit += 1
                pick(limit)
                continue
            for k, n in zip(act, split(x.free, len(act))):
                x.free -= take(x, k, n)
        x.subjects = list(dict.fromkeys(day))
        prev = {r["科目"] for r in x.rows if r["类型"] == typ}
    return {c: n for v in q.values() for c, n in v if n > 0}


def place_reviews(days: list[Day], finished: dict, order: dict) -> int:
    """学完一章后第 1/3/7/15 天各复习半小时，放进每天留出的复习时间；放不下的往后挪。返回没放下的次数。"""
    first = days[0].date if days else None
    due = sorted(((d + _dt.timedelta(k), k, c) for c, d in finished.items() for k in REVIEW_DAYS
                  if first and d + _dt.timedelta(k) >= first), key=lambda t: (t[0], t[1], order[t[2]]))
    i, carry = 0, []
    for x in days:
        if x.reserve <= 0:
            continue
        while i < len(due) and due[i][0] <= x.date:
            carry.append(due[i])
            i += 1
        n = min(x.reserve, len(carry))
        for _, k, c in carry[:n]:
            add(x, c.subj, c.name, f"学完第 {k} 天复习：回看笔记，重做当时的错题", "复习", 1)
        carry = carry[n:]
        if x.reserve - n:
            add(x, "全部", "", "错题重做、当天内容回顾", "错题和回顾", x.reserve - n)
    return len(carry) + len(due) - i


def finish_days(days: list[Day], subjects: list[Subj]):
    for x in days:
        if x.free > 0:
            add(x, "全部", "", "机动：补进度、做错题", "机动", x.free)
            x.free = 0
        if x.phase == "总复习":
            for s, n in zip(subjects, split(x.slots, len(subjects))):
                if n:
                    add(x, s.name, "", "全科过一遍：知识框架、错题本、易错点", "总复习", n)
        if x.slots == 0:
            x.phase = "休息"
            add(x, "", "", "休息", "休息", 0)


@dataclass
class Built:
    days: list
    mocks: list
    alloc: dict           # 阶段 → {章: 格数}
    finished: dict
    short: int            # 基础阶段差几格
    dropped: list         # 基础阶段排不下的章节
    dropped_late: dict    # 强化、冲刺只排了重要的：阶段 → [章]
    missed_reviews: int


def build(cfg: Cfg, start: _dt.date, today: _dt.date, base_rem: dict | None = None, finished: dict | None = None) -> Built:
    """plan：从 start 排到考前。replan：按 start 分阶段，只排 today 以后；base_rem 是基础阶段还剩的格数。"""
    days_all = layout(cfg, start)
    mocks = place_mocks(days_all, cfg.subjects)
    days = [x for x in days_all if x.date >= today]
    if not days:
        raise UserError("考试日期已经到了或过了，没有可以重排的日子")
    mocks = [m for m in mocks if m[0].date >= today]
    chaps = cfg.chaps()
    order = {c: i for i, c in enumerate(chaps)}
    finished = dict(finished or {})
    alloc, dropped_late = {}, {}
    if base_rem is None and not any(x.phase == "基础" for x in days):
        alloc["基础"], short, dropped = {}, 0, []      # 不到 14 天或基础占 0%：不排学新内容
    elif base_rem is None:
        a, short, dropped = allocate(chaps, capacity(days, "基础"), 2, True)
        alloc["基础"] = a
        rest = fill([x for x in days if x.phase == "基础"], a, "学新内容", cfg.subjects, finished)
        short += sum(rest.values())
        dropped += [c for c in rest if c not in dropped and a.get(c, 0) == rest[c]]
    else:
        alloc["基础"] = {c: n for c, n in base_rem.items() if n > 0}
        rest = fill([x for x in days if x.phase in PHASES], alloc["基础"], "学新内容", cfg.subjects, finished)
        short, dropped = sum(rest.values()), [c for c, n in rest.items() if n == alloc["基础"][c]]
    for ph, typ in (("强化", "强化练习"), ("冲刺", "冲刺查漏")):
        a, _, dr = allocate(chaps, capacity(days, ph), 1, False)
        alloc[ph] = a
        if dr:
            dropped_late[ph] = dr
        fill([x for x in days if x.phase == ph], a, typ, cfg.subjects)
    missed = place_reviews(days, finished, order)
    finish_days(days, cfg.subjects)
    return Built(days, mocks, alloc, finished, short, dropped, dropped_late, missed)

# ---------------------------------------------------------------- 输出


def day_rows(days: list[Day]) -> list[dict]:
    return [{"date": x.date, "phase": x.phase, **{k: r[k] for k in ("科目", "章节", "内容", "类型")},
             "hours": r["slots"] / 2, "完成": ""} for x in days for r in x.rows]


def label(r: dict) -> str:
    who = r["科目"] if r["科目"] not in ("全部", "") else ""
    head = "·".join(x for x in (who, r["章节"]) if x)
    return f"{head}：{r['内容']}" if head else r["内容"]


def write_xlsx(path: Path, rows: list[dict], cfg: Cfg, b: Built):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = Workbook()
    ws = wb.active
    ws.title = "每日安排"
    head = ["日期", "星期", "阶段", "科目", "章节", "内容", "类型", "时长（小时）", "完成"]
    ws.append(head)
    for r in rows:
        ws.append([r["date"].isoformat(), "周" + WEEK[r["date"].weekday()], r["phase"], r["科目"], r["章节"], r["内容"],
                   r["类型"], r["hours"], r["完成"]])
        f = FILL.get(r["phase"])
        if f:
            for c in ws[ws.max_row][:3]:
                c.fill = PatternFill("solid", fgColor=f)
    bold = Font(bold=True)
    for c in ws[1]:
        c.font = bold
        c.fill = PatternFill("solid", fgColor="E5E7EB")
    dv = DataValidation(type="list", formula1='"✓,半,改期"', allow_blank=True, showErrorMessage=False)
    ws.add_data_validation(dv)
    dv.add(f"I2:I{max(2, ws.max_row)}")
    ws.freeze_panes = "A2"
    for col, w in zip("ABCDEFGHI", (12, 6, 8, 10, 22, 34, 10, 12, 8)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2):
        row[5].alignment = Alignment(wrap_text=True, vertical="center")

    ws2 = wb.create_sheet("每周汇总")
    cols = ["学新内容", "强化练习", "冲刺查漏", "复习", "错题和回顾", "模拟考试", "总复习", "机动"]
    ws2.append(["周", "学习小时"] + cols)
    weeks: dict = defaultdict(Counter)
    for r in rows:
        mon = r["date"] - _dt.timedelta(r["date"].weekday())
        weeks[mon][r["类型"]] += r["hours"]
        weeks[mon]["合计"] += r["hours"]
    for mon in sorted(weeks):
        w = weeks[mon]
        sun = mon + _dt.timedelta(6)
        ws2.append([f"{mon:%m-%d}～{sun:%m-%d}", w["合计"]] + [w[c] or None for c in cols])
    for c in ws2[1]:
        c.font = bold
    ws2.freeze_panes = "A2"
    ws2.column_dimensions["A"].width = 14

    ws3 = wb.create_sheet("章节总表")
    ws3.append(["科目", "章节", "重要", "掌握", "基础（小时）", "强化（小时）", "冲刺（小时）", "合计", "基础学完", "复习日期"])
    hrs: dict = defaultdict(Counter)
    for r in rows:
        if r["章节"]:
            hrs[(r["科目"], r["章节"])][r["类型"]] += r["hours"]
    for c in cfg.chaps():
        h = hrs[(c.subj, c.name)]
        done = b.finished.get(c)
        ws3.append([c.subj, c.name, c.imp, c.mas, h["学新内容"] or None, h["强化练习"] or None, h["冲刺查漏"] or None,
                    sum(h.values()) or None, done.isoformat() if done else "",
                    "、".join(f"{done + _dt.timedelta(k):%m-%d}" for k in REVIEW_DAYS) if done else ""])
    for c in ws3[1]:
        c.font = bold
    ws3.freeze_panes = "A2"
    for col, w in zip("ABCDEFGHIJ", (10, 22, 6, 6, 12, 12, 12, 8, 12, 26)):
        ws3.column_dimensions[col].width = w
    wb.save(path)


def _esc(s: str) -> str:
    return s.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def _fold(line: str) -> str:
    if len(line.encode("utf-8")) <= 75:
        return line
    out, cur, limit = [], b"", 75
    for ch in line:
        e = ch.encode("utf-8")
        if len(cur) + len(e) > limit:
            out.append(cur.decode("utf-8"))
            cur, limit = b"", 74
        cur += e
    out.append(cur.decode("utf-8"))
    return "\r\n ".join(out)


def write_ics(path: Path, cfg: Cfg, days: list[Day], at, today: _dt.date) -> list:
    """at 是 _ats 的结果（工作日、周末的开始时间）或 None。返回学到第二天的 [(日期, 结束时间)]。"""
    late = []
    L = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//exam-prep//CN", "CALSCALE:GREGORIAN", "METHOD:PUBLISH",
         f"X-WR-CALNAME:{_esc(cfg.exam)}学习计划"]
    stamp = today.strftime("%Y%m%dT000000Z")

    def ev(uid, summary, desc, start, end, allday):
        L.extend(["BEGIN:VEVENT", f"UID:{hashlib.md5(uid.encode()).hexdigest()[:16]}@exam-prep", f"DTSTAMP:{stamp}"])
        if allday:
            L.extend([f"DTSTART;VALUE=DATE:{start:%Y%m%d}", f"DTEND;VALUE=DATE:{end:%Y%m%d}"])
        else:
            L.extend([f"DTSTART:{start:%Y%m%dT%H%M%S}", f"DTEND:{end:%Y%m%dT%H%M%S}"])
        L.append(f"SUMMARY:{_esc(summary)}")
        if desc:
            L.append(f"DESCRIPTION:{_esc(desc)}")
        L.append("END:VEVENT")
    for x in days:
        rows = [r for r in x.rows if r["slots"] > 0]
        if not rows:
            continue
        if at:
            t = _dt.datetime.combine(x.date, at[1] if x.date.weekday() >= 5 else at[0])
            for i, r in enumerate(rows):
                e = t + _dt.timedelta(minutes=30 * r["slots"])
                ev(f"{cfg.exam}{x.date}{i}{label(r)}", label(r), f"{x.phase}阶段", t, e, False)
                t = e
            if t.date() > x.date and t.time() != _dt.time():
                late.append((x.date, t))
        else:
            subj = "、".join(dict.fromkeys(r["科目"] for r in rows if r["科目"] not in ("全部", "")))
            ev(f"{cfg.exam}{x.date}", f"{x.phase}｜{subj or '复习'} {fh(x.slots)} 小时",
               "\n".join(f"{label(r)}（{fh(r['slots'])} 小时）" for r in rows), x.date, x.date + _dt.timedelta(1), True)
    ev(f"{cfg.exam}{cfg.exam_date}exam", f"{cfg.exam}（日期以准考证为准）", "", cfg.exam_date,
       cfg.exam_date + _dt.timedelta(1), True)
    L.append("END:VCALENDAR")
    path.write_bytes(("\r\n".join(_fold(x) for x in L) + "\r\n").encode("utf-8"))
    return late


def _day_text(x: Day) -> str:
    rows = [r for r in x.rows if r["slots"] > 0]
    return "；".join(f"{label(r)} {fh(r['slots'])}h" for r in rows) or "休息"


def _phase_table(cfg: Cfg, days: list[Day]) -> list[str]:
    rows = []
    for ph in (*PHASES, "总复习"):
        xs = [x for x in days if x.phase == ph]
        if xs:
            rows.append([ph, f"{xs[0].date:%m-%d}～{xs[-1].date:%m-%d}", len(xs), fh(sum(x.slots for x in xs))])
    return _table(["阶段", "日期", "学习天数", "小时"], rows)


def _subject_table(cfg: Cfg, days: list[Day]) -> list[str]:
    h: dict = defaultdict(Counter)
    for x in days:
        for r in x.rows:
            h[r["科目"]][r["类型"]] += r["slots"]
    rows = []
    for s in cfg.subjects:
        c = h[s.name]
        rows.append([s.name, len(s.chaps), fh(c["学新内容"]), fh(c["强化练习"]), fh(c["冲刺查漏"]), fh(c["复习"]),
                     fh(c["模拟考试"]), fh(c["总复习"]), fh(sum(c.values()))])
    g = h["全部"]
    rows.append(["不分科", "", "", "", "", "", "", "", fh(sum(g.values())) + f"（错题和回顾 {fh(g['错题和回顾'])}，机动 {fh(g['机动'])}）"])
    return _table(["科目", "章节", "学新内容", "强化", "冲刺", "复习", "模拟", "总复习", "合计（小时）"], rows)


def _enough(cfg: Cfg, b: Built, days: list[Day]) -> list[str]:
    out = ["## 时间够不够", ""]
    base = b.alloc.get("基础", {})
    if not b.short and not b.dropped:
        if base:
            out.append(f"- 够：学新内容排下了全部 {len(base)} 章。")
        elif (cfg.exam_date - days[0].date).days < 14 and not any(x.phase in ("基础", "强化") for x in days):
            out.append("- 离考试不到 14 天，只排了冲刺和总复习，没有排学新内容。")
        else:
            out.append("- 新内容都学完了，接下来是强化、冲刺和复习。")
        idle = sum(r["slots"] for x in days for r in x.rows if r["类型"] == "机动")
        if idle:
            out.append(f"- 还有 {fh(idle)} 小时机动，可以补进度、多做题。")
        fixed = [c for c in base if c.hours]
        flex = [c for c in base if not c.hours]
        if fixed and flex and (xs := sum(base[c] for c in flex)) / len(flex) < (fs := sum(base[c] for c in fixed)) / len(fixed) / 2:
            out.append(f"- 写了学时的 {len(fixed)} 章按学时排，共 {fh(fs)} 小时；没写学时的 {len(flex)} 章分剩下的 {fh(xs)} 小时，"
                       f"平均每章 {fh(round(xs / len(flex)))} 小时。觉得少，可以调低写了的学时，或者给这几章也写上学时。")
    else:
        reg = [x for x in days if x.phase in PHASES]
        out.append(f"- **不够：基础阶段还差约 {fh(b.short)} 小时。**")
        if b.dropped:
            out.append(f"- 连每章最少 1 小时都排不下，这 {len(b.dropped)} 章没排进去："
                       + "、".join(f"{c.subj}·{c.name}" for c in b.dropped) + "。")
        out.append("- 可以考虑（由你决定，脚本不替你选）：")
        if reg:
            out.append(f"  - 每个学习日多学约 {math.ceil(b.short / len(reg)) / 2:g} 小时；")
        rest = sum(1 for x in days if x.phase == "休息")
        if rest:
            out.append(f"  - 少休息几天（现在休 {rest} 天）；")
        out.append("  - 调整「阶段」比例，给基础多留一些；")
        cut = [c for c in cfg.chaps() if c.imp <= 2 or c.mas >= 4]
        if cut:
            out.append("  - 下面这些章节重要度低或已经比较熟，可以少排或不排：")
            out += [f"    - {c.subj}·{c.name}（重要 {c.imp}，掌握 {c.mas}，基础排了 {fh(base.get(c, 0))} 小时）" for c in cut]
        out.append("  - 改完 备考.json 后原命令再跑一次。")
    for ph, dr in b.dropped_late.items():
        out.append(f"- {ph}阶段时间少，只排了重要的章节，这 {len(dr)} 章没排：" + "、".join(f"{c.subj}·{c.name}" for c in dr) + "。")
    if b.missed_reviews:
        idle = sum(r["slots"] for x in days for r in x.rows if r["类型"] == "机动")
        out.append(f"- 有 {b.missed_reviews} 次复习（每次半小时）排不进留出的复习时间，"
                   + ("可以在机动时间补。" if idle else "可以从当天学新内容的时间里挤出来，或者每天多学半小时。"))
    return out + [""]


def plan_md(cfg: Cfg, b: Built, today: _dt.date, start: _dt.date, title: str, head: list[str], files: list[str]) -> str:
    days = b.days
    study = [x for x in days if x.slots > 0]
    rest = [x for x in days if x.phase == "休息"]
    out = [f"# {title}", "", "本文件由 exam_tool.py 生成，日期、学时都是脚本算的。", ""] + head + [
        f"- 考试日期：{cfg.exam_date}（{cfg.exam}，离今天还有 {(cfg.exam_date - today).days} 天；以准考证或官方公告为准）",
        f"- 排的日子：{days[0].date} 到 {days[-1].date}，学习 {len(study)} 天、休息 {len(rest)} 天，"
        f"共 {fh(sum(x.slots for x in study))} 小时",
        "- 规则：每天留约 15% 做复习和错题；学完一章第 1、3、7、15 天各复习半小时；每天最多 2 科交替；"
        "冲刺阶段每周一次模拟；最后两个学习日总复习", "", "## 阶段", ""]
    out += _phase_table(cfg, days) + ["", "## 各科学时", ""] + _subject_table(cfg, days) + [""]
    out += _enough(cfg, b, days)
    out += ["## 接下来 7 天", ""]
    out += _table(["日期", "星期", "阶段", "安排"],
                  [[f"{x.date:%m-%d}", "周" + WEEK[x.date.weekday()], x.phase, _day_text(x)] for x in days[:7]])
    if b.mocks:
        out += ["", "## 模拟考试", ""]
        out += [f"- {x.date}（周{WEEK[x.date.weekday()]}）{s}，{fh(n)} 小时" for x, s, n in b.mocks]
    out += ["", "## 文件", ""] + [f"- {f}" for f in files] + ["", _disclaimer(), ""]
    return "\n".join(out)


def _at(s: str | None) -> _dt.time | None:
    if not s:
        return None
    m = re.fullmatch(r"(\d{1,2})[:：](\d{2})", s.strip())
    if not m or int(m[1]) > 23 or int(m[2]) > 59:
        raise UserError(f"--at「{s}」写成 19:30 这样")
    return _dt.time(int(m[1]), int(m[2]))


def _ats(s: str | None, weekend: str | None):
    """日历开始时间：（工作日，周末）；都没写返回 None，就每天一个全天日程。"""
    if weekend and not s:
        raise UserError("--weekend-at 要和 --at 一起写，例如 --at 19:30 --weekend-at 09:00")
    if not s:
        return None
    wd = _at(s)
    return wd, (_at(weekend) if weekend else wd)


def _late_note(late: list, weekend_at: str | None) -> list[str]:
    """日历里学到第二天的日子：提醒用户，不替用户改时间。"""
    if not late:
        return []
    last = max(late, key=lambda x: (x[1] - _dt.datetime.combine(x[0], _dt.time())))
    weekend = any(d.weekday() >= 5 for d, _ in late)
    hint = ("周末想白天学，加 `--weekend-at 09:00` 这样的开始时间重新生成；" if weekend and not weekend_at else "")
    return [f"- ⚠ 日历里有 {len(late)} 天从开始时间学到了第二天，最晚是 {last[0]}（周{WEEK[last[0].weekday()]}）"
            f"学到 {last[1]:%m-%d %H:%M}。{hint}也可以把开始时间提前，或者少排几小时。先问用户再导入日历"]


PLAN_FILES = ["学习计划.xlsx：每日安排（「完成」列打 ✓、半 或 改期）、每周汇总、章节总表；之后用 replan 按完成情况重排",
              "学习计划.ics：导入手机或电脑日历（Outlook、苹果日历、谷歌日历都能导入）"]


def cmd_plan(a) -> int:
    today = today_of(a)
    cfg = load_cfg(a.json, today)
    at = _ats(a.at, a.weekend_at)
    head = []
    if cfg.start < today:
        # 新排的计划不从过去的日子排：那几天已经过去了，排进去只会让第一天就「落后」
        head.append(f"- 「开始日期」写的是 {cfg.start}，已经过去了，改从今天 {today} 开始排（今天按这台电脑的日期）")
        print(f"注意：开始日期 {cfg.start} 已经过去，改从今天 {today} 开始排。")
        cfg.start = today
    b = build(cfg, cfg.start, cfg.start)
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    write_xlsx(out / PLAN_XLSX, day_rows(b.days), cfg, b)
    late = write_ics(out / PLAN_ICS, cfg, b.days, at, today)
    head.insert(0, f"- 从 {cfg.start} 开始排" + ("（今天）" if cfg.start == today else f"（今天是 {today}）")
                + "。今天按这台电脑的日期算，这就是用户的今天，不用再问用户从哪天开始")
    head += _late_note(late, a.weekend_at)
    (out / PLAN_MD).write_text(plan_md(cfg, b, today, cfg.start, f"{cfg.exam}学习计划说明", head, PLAN_FILES), encoding="utf-8")
    study = [x for x in b.days if x.slots > 0]
    print(f"排好了：{len(b.days)} 天（学习 {len(study)} 天），共 {fh(sum(x.slots for x in study))} 小时；"
          f"{len(cfg.subjects)} 科 {len(cfg.chaps())} 章。")
    if b.short or b.dropped:
        print(f"⚠ 时间不够：基础阶段差约 {fh(b.short)} 小时，可以删减的章节列在 {PLAN_MD} 里，由用户决定。")
    if late:
        print(f"⚠ 日历里有 {len(late)} 天学到了第二天，见 {PLAN_MD}，导入日历前先问用户。")
    print(f"写到 {out}/：{PLAN_XLSX}、{PLAN_ICS}、{PLAN_MD}（AI 只读 {PLAN_MD}）")
    return 2 if b.short or b.dropped else 0

# ---------------------------------------------------------------- 重排

DONE_WORDS = {"✓", "√", "✔", "☑", "1", "是", "完成", "做完", "已完成", "对", "ok", "done", "y", "yes"}
HALF_WORDS = {"半", "0.5", "部分", "一半", "做了一半"}


def mark_val(v) -> tuple[float | None, bool]:
    """返回（完成比例，是不是改期）。看不懂返回 None。"""
    s = str(v if v is not None else "").strip()
    if not s:
        return 0.0, False
    if s.lower() in DONE_WORDS:
        return 1.0, False
    if s in HALF_WORDS:
        return 0.5, False
    if "改期" in s or s in ("推迟", "延后"):
        return 0.0, True
    if s in ("×", "✗", "0", "否", "没做", "未完成"):
        return 0.0, False
    try:
        f = float(s.rstrip("%")) / (100 if s.endswith("%") else 1)
        if 0 <= f <= 1:
            return f, False
    except ValueError:
        pass
    return None, False


def read_done(path) -> tuple[list[dict], int]:
    from openpyxl import load_workbook
    p = Path(path).expanduser()
    if not p.exists():
        raise UserError(f"找不到学习计划：{p.name}")
    try:
        wb = load_workbook(p, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise UserError(f"{p.name} 打不开（{type(e).__name__}），要用 plan 生成的 .xlsx") from None
    if "每日安排" not in wb.sheetnames:
        raise UserError(f"{p.name} 里没有「每日安排」这一页，不像 plan 生成的学习计划")
    ws = wb["每日安排"]
    head = [str(c.value or "").strip() for c in ws[1]]
    need = ["日期", "阶段", "科目", "章节", "内容", "类型", "时长（小时）", "完成"]
    miss = [h for h in need if h not in head]
    if miss:
        raise UserError(f"「每日安排」少了这几列：{'、'.join(miss)}（列名别改）")
    ix = {h: head.index(h) for h in need}
    rows, bad = [], 0
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not r or r[ix["日期"]] in (None, ""):
            continue
        mv, resched = mark_val(r[ix["完成"]])
        if mv is None:
            bad += 1
            mv = 0.0
        try:
            hrs = float(r[ix["时长（小时）"]] or 0)
        except (TypeError, ValueError):
            hrs = 0.0
        rows.append({"date": pdate(r[ix["日期"]], "每日安排的日期"), "phase": str(r[ix["阶段"]] or ""),
                     **{k: str(r[ix[k]] or "") for k in ("科目", "章节", "内容", "类型")},
                     "hours": hrs, "完成": r[ix["完成"]] if r[ix["完成"]] is not None else "", "mark": mv, "resched": resched})
    if not rows:
        raise UserError(f"{p.name} 的「每日安排」是空的")
    return rows, bad


def wrong_counts(book_path) -> Counter:
    cnt: Counter = Counter()
    if not book_path:
        return cnt
    p = Path(book_path).expanduser()
    if not p.exists():
        return cnt
    for w in load_book(p)["错题"]:
        if w.get("状态") != "已掌握":
            cnt[(w.get("科目", ""), w.get("章节", ""))] += 1
    return cnt


def cmd_replan(a) -> int:
    today = today_of(a)
    cfg = load_cfg(a.json, today)
    rows, bad = read_done(a.done)
    start = min(r["date"] for r in rows)
    work = [r for r in rows if r["hours"] > 0 and r["类型"] != "休息"]
    past = [r for r in work if r["date"] < today]
    due = sum(r["hours"] for r in past if not r["resched"])
    done_past = sum(r["hours"] * r["mark"] for r in past)
    done_all = sum(r["hours"] * r["mark"] for r in work)
    diff = done_all - due
    by: dict = defaultdict(lambda: [0.0, 0.0])
    for r in past:
        k = r["科目"] if r["科目"] not in ("", "全部") else "不分科"
        by[k][0] += 0 if r["resched"] else r["hours"]
        by[k][1] += r["hours"] * r["mark"]

    # 基础阶段每章还剩几格
    keymap = {(c.subj, c.name): c for c in cfg.chaps()}
    learn = [r for r in rows if r["类型"] == "学新内容" and "已重排" not in r["内容"]]
    rem: dict = {}
    last: dict = {}
    unknown = set()
    for r in learn:
        c = keymap.get((r["科目"], r["章节"]))
        if not c:
            unknown.add(f"{r['科目']}·{r['章节']}")
            continue
        rem[c] = rem.get(c, 0) + math.ceil(round(r["hours"] * 2) * (1 - r["mark"]) - 1e-9)
        if r["mark"] > 0:
            last[c] = max(last.get(c, r["date"]), r["date"])
    new = []
    if learn:
        for c in cfg.chaps():
            if c not in rem:
                rem[c] = max(2, math.ceil(c.hours * 2)) if c.hours else 4
                new.append(c)
    finished = {c: last[c] for c, n in rem.items() if n == 0 and c in last}
    cnt = wrong_counts(a.book)
    weighted = []
    for c in cfg.chaps():
        n = cnt.get((c.subj, c.name), 0)
        if n:
            c.wrong = n
            c.mas_eff = max(1.0, c.mas - 0.5 * n)
            weighted.append(c)
    b = build(cfg, start, today, base_rem=rem if learn else {}, finished=finished)

    kept = []
    for r in rows:
        if r["date"] >= today:
            continue
        r = dict(r)
        if r["hours"] > 0 and r["类型"] != "休息" and r["mark"] < 1 and "已重排" not in r["内容"]:
            r["内容"] += "（没做完，已重排）"
        kept.append(r)
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    name = f"学习计划_重排_{today.isoformat()}"
    write_xlsx(out / f"{name}.xlsx", kept + day_rows(b.days), cfg, b)
    late = write_ics(out / f"{name}.ics", cfg, b.days, _ats(a.at, a.weekend_at), today)

    head = [f"## 到昨天的进度", "",
            f"- 计划从 {start} 开始；到昨天应完成 {due:g} 小时，实际完成 {done_past:g} 小时，"
            f"完成率 {(done_past / due * 100 if due else 100):.0f}%"]
    ahead = done_all - done_past
    if ahead > 0:
        head.append(f"- 今天以后的任务已经提前做了 {ahead:g} 小时")
    head.append(f"- 算上提前做的，{'比计划超前' if diff >= 0 else '比计划落后'} {abs(diff):g} 小时")
    if bad:
        head.append(f"- 「完成」列有 {bad} 格看不懂，当作没做（写 ✓、半 或 改期）")
    head += [""] + _table(["科目", "应完成（小时）", "完成（小时）", "完成率"],
                          [[k, f"{v[0]:g}", f"{v[1]:g}", f"{v[1] / v[0] * 100:.0f}%" if v[0] else "—"]
                           for k, v in sorted(by.items(), key=lambda kv: kv[0] == "不分科")]) + ["", "## 从今天起重排", ""]
    left = sum(n for n in rem.values())
    head.append(f"- 基础阶段还剩 {fh(left)} 小时的新内容，从今天起先排完，再排强化和冲刺" if learn else
                "- 原计划没有学新内容，只重排强化、冲刺和总复习")
    if new:
        head.append("- 新加的章节（原计划里没有）：" + "、".join(f"{c.subj}·{c.name}" for c in new) + "，按给的学时或 2 小时排")
    if unknown:
        head.append(f"- 原计划里有 {len(unknown)} 个章节在 备考.json 里找不到了，没再排：" + "、".join(sorted(unknown)))
    if weighted:
        head.append("- 错题本里没掌握的错题多的章节，强化和冲刺多排了一些：" +
                    "、".join(f"{c.subj}·{c.name}（{c.wrong} 道）" for c in sorted(weighted, key=lambda c: -c.wrong)))
    head += _late_note(late, a.weekend_at)
    files = [f"{name}.xlsx：今天以前的保留原样（没做完的标了「已重排」），今天起是新排的；接着在「完成」列打标记",
             f"{name}.ics：今天起的安排，导入日历前可以先删掉旧的学习计划日历"]
    md = plan_md(cfg, b, today, start, f"{cfg.exam}学习进度和重排", head, files)
    (out / PROGRESS_MD).write_text(md, encoding="utf-8")
    print(f"完成率 {(done_past / due * 100 if due else 100):.0f}%，{'超前' if diff >= 0 else '落后'} {abs(diff):g} 小时；"
          f"从 {today} 起重排了 {len(b.days)} 天。")
    if b.short:
        print(f"⚠ 时间不够：还差约 {fh(b.short)} 小时，见 {PROGRESS_MD}，由用户决定删减。")
    if late:
        print(f"⚠ 日历里有 {len(late)} 天学到了第二天，见 {PROGRESS_MD}，导入日历前先问用户。")
    print(f"写到 {out}/：{name}.xlsx、{name}.ics、{PROGRESS_MD}（AI 只读 {PROGRESS_MD}）")
    return 2 if b.short or b.dropped else 0

# ================================================================ 错题

QKEYS = {"id": "id", "题型": "type", "题干": "stem", "选项": "options", "答案": "answer", "正确答案": "answer",
         "解析": "solution", "讲解": "solution", "难度": "difficulty", "分值": "score", "check": "check", "复算": "check",
         "图": "figure", "图片": "figure"}


def to_ex(d: dict, qid: str) -> dict:
    e = {"id": qid}
    for k, v in d.items():
        if k in QKEYS and QKEYS[k] != "id" and v not in (None, "", []):
            e.setdefault(QKEYS[k], v)
    return e


def _course(base: Path, title: str = "练习"):
    import tch_spec as ts
    return ts.Course(path=base / "练习.json", dir=base, course=title)


def make_ex(d: dict, qid: str, base: Path, i: int = 1):
    import tch_spec as ts
    return ts._exercise(to_ex(d, qid), i, _course(base))


def spec_check(items: list[tuple[str, dict]], base: Path, renderer, title="练习"):
    """题目过 tch_spec 检查：答案、选项、判断、填空的空数、计算复算、公式。返回（Course，[(级别, 问题, 位置, 说明, 怎么改)]）。"""
    import tch_spec as ts
    c = _course(base, title)
    finds = []
    for i, (qid, d) in enumerate(items, 1):
        try:
            if not isinstance(d, dict):
                raise ts.SpecError("要写成 {\"题型\": \"选择\", \"题干\": …}")
            c.exercises.append(ts._exercise(to_ex(d, qid), i, c))
        except ts.SpecError as e:
            msg = re.sub(r"^第 \d+ 道习题(?:（[^）]*）)?\s*", "", str(e))
            finds.append((ts.FAIL, "格式不对", qid, cn_msg(msg), "按 references/错题和练习题格式.md 改"))
    R = ts.check(c, renderer)
    for f in R.findings:
        finds.append((f.level, f.kind, f.where.replace("习题 ", ""), cn_msg(f.what), cn_msg(f.fix)))
    return c, finds


_CN_KEYS = {"stem": "题干", "options": "选项", "answer": "答案", "solution": "解析", "type": "题型", "check.expr": "check",
            "difficulty": "难度", "score": "分值", "figure": "图"}


def cn_msg(s: str) -> str:
    """tch_spec 的提示是给老师写教案的，换成题目文件里的中文键名和自学的说法。"""
    s = str(s).replace("stem（题干）", "题干").replace("solution（解题过程）", "解析（解题过程）")
    s = s.replace("学生拿到答案才知道怎么做", "对答案时才知道错在哪").replace("问老师补上；生成的文件里黄色高亮", "补上").replace("问老师补上", "补上")
    s = s.replace("references/spec_format.md", "references/错题和练习题格式.md")
    s = re.sub(r"(?<![A-Za-z])(check\.expr|stem|options|answer|solution|type|difficulty|score|figure)(?![A-Za-z])",
               lambda m: _CN_KEYS[m[1]], s)
    return re.sub(r"(?<=[\u4e00-\u9fff]) (?=[\u4e00-\u9fff])", "", s)


def write_check(path: Path, title: str, finds: list, note: str):
    import tch_spec as ts
    out = [f"# {title}：要先改的", "", f"本文件由 exam_tool.py 生成。{note}", ""]
    for lvl in (ts.FAIL, ts.WARN, ts.ASK):
        fs = [f for f in finds if f[0] == lvl]
        if fs:
            out += [f"## {lvl}（{len(fs)} 处）", ""] + _table(["位置", "问题", "说明", "怎么改"], [[f[2], f[1], f[3], f[4]] for f in fs]) + [""]
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(out), encoding="utf-8")


def stem_key(s) -> str:
    t = re.sub(r"[\s　，。、；：？！,.;:?!（）()\[\]【】“”\"'‘’_＿]", "", str(s or ""))
    return hashlib.md5(t.encode("utf-8")).hexdigest()[:12]


def load_book(p: Path) -> dict:
    if not p.exists():
        return {"版本": 1, "错题": []}
    d = read_json(p, "错题本")
    if not isinstance(d, dict) or not isinstance(d.get("错题"), list):
        raise UserError(f"{p.name} 不像错题本（要有「错题」列表）")
    return d


def save_book(p: Path, d: dict):
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(d, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, p)


def _causes(v) -> list[str]:
    xs = [v] if isinstance(v, str) else list(v or [])
    return [str(x).strip() for x in xs if str(x).strip()]


def _sim(d: dict, base: Path) -> dict:
    """同类题存进错题本时统一成这几个键；图片换成绝对路径。"""
    e = {k: d[k] for k in ("题型", "题干", "选项", "难度", "check") if d.get(k) not in (None, "", [])}
    for k in ("答案", "正确答案"):
        if d.get(k) not in (None, ""):
            e.setdefault("答案", d[k])
    for k in ("解析", "讲解"):
        if d.get(k):
            e.setdefault("解析", d[k])
    fig = d.get("图") or d.get("图片")
    if fig:
        fp = Path(str(fig)).expanduser()
        e["图"] = str(fp if fp.is_absolute() else (base / fp).resolve())
    return e


def wrong_q(w: dict) -> dict:
    """错题本里的一条 → 题目（正确答案当答案、讲解当解析）。"""
    return {"题型": w.get("题型"), "题干": w.get("题干"), "选项": w.get("选项"), "答案": w.get("正确答案"),
            "解析": w.get("讲解"), "check": w.get("check"), "图": w.get("图")}

# ---------------------------------------------------------------- Word


def write_q(W, doc, e, num: int, with_answers: bool, base: Path, blanks: bool = True):
    """一道题：题干、图、选项；答案版加【答案】【解析】，空白版给计算、简答题留空行。照 tch_docx.build_exercises。"""
    import tch_docx as td
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Cm, Pt
    from tch_math import block_of
    from tch_spec import BLANK, choice_letters, judge_word
    indent = Pt(td.BODY_PT * 1.5)
    stem = e.stem
    if e.type == "判断题":
        stem = stem.rstrip() + ("（　　）" if not BLANK.search(stem) else "")
    elif e.type == "选择题" and not BLANK.search(stem) and not with_answers:
        stem = stem.rstrip() + "（　　）"
    lines = td._lines(stem) or [""]
    W.para(doc, f"{num}. {lines[0]}", first_indent=False, hanging=indent, keep=bool(e.options))
    for extra in lines[1:]:
        W.para(doc, extra, first_indent=False, left=indent)
    if e.figure:
        fp = Path(e.figure).expanduser()
        fp = fp if fp.is_absolute() else base / fp
        if fp.exists():
            q = doc.add_paragraph()
            td._fmt(q, align=WD_ALIGN_PARAGRAPH.CENTER, line=1.0, before=3, after=3)
            q.add_run().add_picture(str(fp), height=Cm(4.0))
    td._options(W, doc, e, indent)
    if with_answers:
        ans = judge_word(e.answer) if e.type == "判断题" else (choice_letters(e.answer) if e.type == "选择题" else e.answer)
        if e.type == "填空题" and e.blanks:
            ans = "；".join(f"（{k}）{b}" for k, b in enumerate(e.blanks, 1)) if len(e.blanks) > 1 else e.blanks[0]
        p = doc.add_paragraph()
        td._fmt(p, left=indent, line=1.5)
        W.runs(p, "【答案】", td.HEAD, td.BODY_PT, True)
        blk = block_of(ans)
        if blk is not None:
            W.formula(doc, blk)
        else:
            W.runs(p, ans or "【待填写】")
        if e.solution:
            labeled(W, doc, "解析", e.solution)
    elif blanks and e.type in ("计算题", "证明题", "综合题", "分析题", "简答题", "论述题"):
        for _ in range(4 if e.type == "简答题" else 6):
            doc.add_paragraph()


def labeled(W, doc, name: str, text: str):
    import tch_docx as td
    from docx.shared import Pt
    from tch_math import block_of
    indent = Pt(td.BODY_PT * 1.5)
    lines = td._lines(text)
    p = doc.add_paragraph()
    td._fmt(p, left=indent, line=1.5, keep=len(lines) > 1)
    W.runs(p, f"【{name}】", td.HEAD, td.BODY_PT, True)
    if lines and block_of(lines[0]) is None:
        W.runs(p, lines[0])
        lines = lines[1:]
    for s in lines:
        W.para(doc, s, first_indent=False, left=indent)


def grey(W, doc, text: str, center=False):
    import tch_docx as td
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt
    p = doc.add_paragraph()
    td._fmt(p, left=None if center else Pt(td.BODY_PT * 1.5), line=1.25, after=6,
            align=WD_ALIGN_PARAGRAPH.CENTER if center else None)
    W._r(p, text, td.BODY, td.SMALL, False, color="6B7280")


def _answer_text(e) -> str:
    from tch_spec import choice_letters, judge_word
    if e.type == "判断题":
        return judge_word(e.answer)
    if e.type == "选择题":
        return choice_letters(e.answer)
    return e.answer


def _by_subject(ws: list[dict]) -> list[tuple[str, list[dict]]]:
    g: dict = {}
    for w in ws:
        g.setdefault(w.get("科目") or "未分科", []).append(w)
    return list(g.items())


def write_book_docx(W, path: Path, book: list[dict], today: _dt.date):
    import tch_docx as td
    doc = td.new_doc()
    act = sum(1 for w in book if w.get("状态") != "已掌握")
    W.title(doc, "错题本", f"共 {len(book)} 道：重做中 {act} 道，已掌握 {len(book) - act} 道（{today}）")
    num = 0
    for gi, (subj, ws) in enumerate(_by_subject(book), 1):
        W.heading(doc, f"{td._cn(gi)}、{subj}")
        chap = None
        for w in sorted(ws, key=lambda w: (w.get("章节") or "")):
            if (w.get("章节") or "") != chap:
                chap = w.get("章节") or ""
                if chap:
                    W.heading(doc, chap, 2)
            num += 1
            e = make_ex(wrong_q(w), w["id"], Path("."))
            write_q(W, doc, e, num, False, Path("."), blanks=False)
            if w.get("我的答案"):
                labeled(W, doc, "我的答案", str(w["我的答案"]))
            labeled(W, doc, "正确答案", _answer_text(e))
            labeled(W, doc, "错因", "；".join(f"{c}：{CAUSES.get(c, '')}" for c in w.get("错因") or []))
            if w.get("讲解"):
                labeled(W, doc, "讲解", str(w["讲解"]))
            state = "已掌握" if w.get("状态") == "已掌握" else f"下次重做 {w.get('下次重做')}"
            grey(W, doc, "｜".join(x for x in (w["id"], str(w.get("来源") or ""), f"错了 {w.get('错的次数', 1)} 次", state) if x))
    doc.save(str(path))


def write_sim_docx(W, path: Path, book: list[dict], with_answers: bool, title: str, entries=None):
    """同类题（或今日重做）：entries 给了就写这些错题本身，没给就写重做中错题配的同类题。"""
    import tch_docx as td
    doc = td.new_doc()
    W.title(doc, title + ("答案与解析" if with_answers else ""))
    grey(W, doc, "同类题是 AI 按错题出的练习题，不是真题，也不押题。" if entries is None else
         "这是错题本里今天该重做的题，先自己做，再对答案。", center=True)
    num = 0
    src = entries if entries is not None else [w for w in book if w.get("状态") != "已掌握" and w.get("同类题")]
    for gi, (subj, ws) in enumerate(_by_subject(src), 1):
        W.heading(doc, f"{td._cn(gi)}、{subj}")
        for w in ws:
            qs = [wrong_q(w)] if entries is not None else w.get("同类题") or []
            for j, q in enumerate(qs, 1):
                num += 1
                e = make_ex(q, f"{w['id']}-{j}", Path("."))
                write_q(W, doc, e, num, with_answers, Path("."))
                if with_answers:
                    if entries is not None and w.get("错因"):
                        labeled(W, doc, "上次错因", "；".join(f"{c}：{CAUSES.get(c, '')}" for c in w["错因"]))
                    grey(W, doc, f"对应错题 {w['id']}" + (f"｜{w['章节']}" if w.get("章节") else ""))
    if not num:
        grey(W, doc, "现在没有要做的题。", center=True)
    doc.save(str(path))
    return num


def stats_md(bp: Path, book: list[dict], today: _dt.date, added=0, again=0, notes=()) -> str:
    act = [w for w in book if w.get("状态") != "已掌握"]
    due_today = [w for w in act if (w.get("下次重做") or "9999") <= today.isoformat()]
    nxt = Counter(w.get("下次重做") for w in act)
    week = [(today + _dt.timedelta(i)).isoformat() for i in range(1, 8)]
    out = ["# 错题统计", "", "本文件由 exam_tool.py 生成，数字和日期都是脚本算的。", "",
           f"- 共 {len(book)} 道错题：重做中 {len(act)} 道，已掌握 {len(book) - len(act)} 道"
           + (f"；这次新加 {added} 道、又错 {again} 道" if added or again else ""),
           f"- 今天（{today}）该重做 {len(due_today)} 道" + (f"，其中 {sum(1 for w in due_today if w['下次重做'] < today.isoformat())} 道过期了"
                                                       if any(w["下次重做"] < today.isoformat() for w in due_today) else ""),
           "- 接下来 7 天：" + ("、".join(f"{d[5:]} {nxt[d]} 道" for d in week if nxt[d]) or "没有"), "",
           "## 按科目和章节", ""]
    g: dict = defaultdict(lambda: [0, 0, 0, 0])
    for w in book:
        k = (w.get("科目") or "未分科", w.get("章节") or "—")
        g[k][0] += 1
        g[k][1 if w.get("状态") != "已掌握" else 2] += 1
        g[k][3] += int(w.get("错的次数") or 1)
    out += _table(["科目", "章节", "错题", "重做中", "已掌握", "累计错的次数"],
                  [[s, c, *v] for (s, c), v in sorted(g.items(), key=lambda kv: (kv[0][0], -kv[1][1]))])
    cc = Counter(c for w in book for c in w.get("错因") or [])
    out += ["", "## 按错因", ""]
    out += _table(["错因", "道数", "怎么改"], [[c, n, CAUSES.get(c, "")] for c, n in cc.most_common()])
    if notes:
        out += ["", "## 要看一下的", ""] + _table(["位置", "问题", "说明"], [[n[2], n[1], n[3]] for n in notes])
    nsim = sum(len(w.get("同类题") or []) for w in act)
    out += ["", "## 文件", "",
            f"- {BOOK_DOCX}：全部错题，按科目、章节排，带我的答案、正确答案、错因、讲解和下次重做日期",
            f"- {SIM_DOCX}、{SIM_ANS}：重做中的错题配的同类题，共 {nsim} 道",
            f"- {BOOK}：错题本数据，wrong add / review / mark 会更新它", "", "## 怎么用", "",
            "- 每天跑 wrong review，看今天要重做哪几道；做完用 wrong mark 记对错。",
            f"- 对了往后排（隔 {'、'.join(str(x) for x in INTERVALS[1:MASTER_STREAK])} 天再做），连对 {MASTER_STREAK} 次算已掌握；"
            "错了明天再做。", "", _disclaimer(), ""]
    return "\n".join(out)


def regen(bp: Path, d: dict, today: _dt.date, added=0, again=0, notes=()):
    import tch_docx as td
    from tch_math import Renderer
    import zy_tmp
    with zy_tmp.work_tmp("exam-") as tmp:
        W = td.Writer(Renderer(tmp / "公式"))
        write_book_docx(W, bp.parent / BOOK_DOCX, d["错题"], today)
        write_sim_docx(W, bp.parent / SIM_DOCX, d["错题"], False, "同类题")
        write_sim_docx(W, bp.parent / SIM_ANS, d["错题"], True, "同类题")
    (bp.parent / STATS_MD).write_text(stats_md(bp, d["错题"], today, added, again, notes), encoding="utf-8")


def cmd_wrong_add(a) -> int:
    import tch_spec as ts
    from tch_math import Renderer
    import zy_tmp
    today = today_of(a)
    src = Path(a.json).expanduser()
    raw = read_json(src, "错题文件")
    items = raw if isinstance(raw, list) else raw.get("错题") if isinstance(raw, dict) else None
    if not isinstance(items, list) or not items:
        raise UserError(f"{src.name} 里没有错题：写成 [{{…}}, {{…}}] 或 {{\"错题\": [...]}}")
    plan_keys = None
    if a.plan:
        cfg = load_cfg(a.plan, today)
        plan_keys = {(c.subj, c.name) for c in cfg.chaps()}
    finds, notes, qitems, wrongs = [], [], [], []
    for i, w in enumerate(items, 1):
        tag = f"第{i}道错题"
        if not isinstance(w, dict):
            finds.append((ts.FAIL, "格式不对", tag, "要写成 {\"科目\": …, \"题干\": …}", "按 references/错题和练习题格式.md 改"))
            continue
        if not str(w.get("科目") or "").strip():
            finds.append((ts.FAIL, "缺科目", tag, "没写「科目」", "补上，和 备考.json 里的科目名一致"))
        cs = _causes(w.get("错因"))
        if not cs:
            finds.append((ts.FAIL, "缺错因", tag, "没写「错因」", "从这几个里选 1～2 个：" + "、".join(CAUSES)))
        for c in cs:
            if c not in CAUSES:
                finds.append((ts.FAIL, "错因不认识", tag, f"「{c}」", "从这几个里选：" + "、".join(CAUSES)))
        qitems.append((tag, {**w, "答案": w.get("正确答案", w.get("答案"))}))
        wrongs.append((tag, w, cs))
        sims = w.get("同类题") or []
        if not isinstance(sims, list):
            finds.append((ts.FAIL, "格式不对", tag, "「同类题」要是列表", "写成 [{\"题型\": …, \"题干\": …, \"答案\": …}]"))
            sims = []
        for j, s in enumerate(sims, 1):
            qitems.append((f"{tag}的同类题{j}", s))
        if not sims:
            notes.append((ts.WARN, "没有同类题", tag, "这道错题没配同类题"))
        mine, right = str(w.get("我的答案") or "").strip(), str(w.get("正确答案") or "").strip()
        if mine and right and mine.upper() == right.upper():
            notes.append((ts.WARN, "答案一样", tag, "我的答案和正确答案写的一样，确认一下是不是抄错了"))
        if plan_keys is not None and (str(w.get("科目") or ""), str(w.get("章节") or "")) not in plan_keys:
            notes.append((ts.WARN, "章节不在计划里", tag, f"「{w.get('科目')}·{w.get('章节') or '（没写章节）'}」在 备考.json 里找不到，重排时不会加权"))
    bp = Path(a.book).expanduser()
    with zy_tmp.work_tmp("exam-") as tmp:
        _, more = spec_check(qitems, src.parent, Renderer(tmp / "公式"), "错题")
    finds += more
    fails = [f for f in finds if f[0] == ts.FAIL]
    notes += [(f[0], f[1], f[2], f[3]) for f in more if f[0] != ts.FAIL]
    if fails:
        write_check(bp.parent / CHECK_MD, "错题", finds, "有「✗ 必须改」的，错题本没动、同类题也没生成；改好 错题.json 后原命令再跑一次。")
        print(f"✗ 有 {len(fails)} 处必须改（错题本没动），见 {bp.parent / CHECK_MD}")
        return 2
    d = load_book(bp)
    idx = {w.get("key"): w for w in d["错题"]}
    n = max([int(m[1]) for w in d["错题"] if (m := re.fullmatch(r"W(\d+)", str(w.get("id", ""))))] or [0])
    added = again = 0
    for tag, w, cs in wrongs:
        key = stem_key(w.get("题干"))
        sims = [_sim(s, src.parent) for s in w.get("同类题") or []]
        if key in idx:
            e = idx[key]
            e["错的次数"] = int(e.get("错的次数") or 1) + 1
            e.update({"档": 0, "连对": 0, "状态": "重做中", "下次重做": (today + _dt.timedelta(INTERVALS[0])).isoformat()})
            e["错因"] = list(dict.fromkeys((e.get("错因") or []) + cs))
            have = {stem_key(s.get("题干")) for s in e.get("同类题") or []}
            e["同类题"] = (e.get("同类题") or []) + [s for s in sims if stem_key(s.get("题干")) not in have]
            e.setdefault("历史", []).append({"日期": today.isoformat(), "结果": "又错了"})
            again += 1
            continue
        n += 1
        fig = w.get("图") or w.get("图片")
        if fig:
            fp = Path(str(fig)).expanduser()
            fig = str(fp if fp.is_absolute() else (src.parent / fp).resolve())
        e = {"id": f"W{n:03d}", "key": key, **{k: w.get(k) for k in ("科目", "章节", "来源", "题型", "题干", "选项", "我的答案",
                                                                    "正确答案", "讲解", "check") if w.get(k) not in (None, "", [])},
             "图": fig or None, "错因": cs, "同类题": sims, "错的次数": 1, "加入日期": today.isoformat(), "档": 0, "连对": 0,
             "状态": "重做中", "下次重做": (today + _dt.timedelta(INTERVALS[0])).isoformat(), "历史": []}
        if "正确答案" not in e and w.get("答案"):
            e["正确答案"] = w["答案"]
        d["错题"].append(e)
        idx[key] = e
        added += 1
    save_book(bp, d)
    regen(bp, d, today, added, again, notes)
    (bp.parent / CHECK_MD).unlink(missing_ok=True)
    print(f"错题本：新加 {added} 道，又错 {again} 道，共 {len(d['错题'])} 道；同类题 {sum(len(x[1].get('同类题') or []) for x in wrongs)} 道过了检查。")
    if notes:
        print(f"有 {len(notes)} 处要看一下（不影响生成），见 {STATS_MD}")
    print(f"写到 {bp.parent}/：{BOOK_DOCX}、{SIM_DOCX}、{SIM_ANS}、{STATS_MD}（AI 只读 {STATS_MD}）")
    return 0


def cmd_wrong_review(a) -> int:
    from tch_math import Renderer
    import tch_docx as td
    import zy_tmp
    day = pdate(a.date, "--date") if a.date else today_of(a)
    bp = Path(a.book).expanduser()
    if not bp.exists():
        raise UserError(f"还没有错题本（{bp}），先用 wrong add 记错题")
    d = load_book(bp)
    act = [w for w in d["错题"] if w.get("状态") != "已掌握"]
    due = [w for w in act if (w.get("下次重做") or "9999") <= day.isoformat()]
    if not due:
        later = sorted(w["下次重做"] for w in act if w.get("下次重做"))
        print(f"{day} 没有要重做的错题。" + (f"下一次是 {later[0]}，{later.count(later[0])} 道。" if later else "全部都掌握了。"))
        return 0
    with zy_tmp.work_tmp("exam-") as tmp:
        W = td.Writer(Renderer(tmp / "公式"))
        write_sim_docx(W, bp.parent / TODAY_DOCX, d["错题"], False, f"今日重做（{day}）", due)
        write_sim_docx(W, bp.parent / TODAY_ANS, d["错题"], True, f"今日重做（{day}）", due)
    print(f"{day} 该重做 {len(due)} 道：")
    for w in due:
        late = (day - pdate(w["下次重做"], "下次重做")).days
        print(f"  {w['id']} {w.get('科目', '')}·{w.get('章节') or '—'}（第 {sum(1 for h in w.get('历史') or [] if h.get('结果') in ('对', '错')) + 1} 次重做"
              + (f"，过期 {late} 天" if late > 0 else "") + "）")
    print(f"题目在 {bp.parent / TODAY_DOCX}，答案在 {TODAY_ANS}（先做题再看答案）。")
    print(f"做完后：wrong mark --id {','.join(w['id'] for w in due)} --result 对（只写做对的）；做错的另跑一次 --result 错")
    return 0


def cmd_wrong_mark(a) -> int:
    day = pdate(a.date, "--date") if a.date else today_of(a)
    r = a.result.strip()
    if r in ("对", "√", "✓", "✔", "right", "ok", "1"):
        good = True
    elif r in ("错", "×", "✗", "x", "X", "wrong", "0"):
        good = False
    else:
        raise UserError("--result 写「对」或「错」")
    ids = [x.strip().upper() for x in re.split(r"[,，、\s]+", a.id) if x.strip()]
    bp = Path(a.book).expanduser()
    if not bp.exists():
        raise UserError(f"还没有错题本（{bp}）")
    d = load_book(bp)
    by = {w["id"]: w for w in d["错题"]}
    miss = [i for i in ids if i not in by]
    if miss:
        raise UserError(f"错题本里没有 {'、'.join(miss)}（编号见 wrong review 的输出）")
    for i in ids:
        w = by[i]
        w.setdefault("历史", []).append({"日期": day.isoformat(), "结果": "对" if good else "错"})
        if good:
            w["连对"] = int(w.get("连对") or 0) + 1
            w["档"] = min(int(w.get("档") or 0) + 1, len(INTERVALS) - 1)
            if w["连对"] >= MASTER_STREAK:
                w["状态"], w["下次重做"] = "已掌握", ""
                print(f"  {i} 连对 {w['连对']} 次，算已掌握")
                continue
            w["下次重做"] = (day + _dt.timedelta(INTERVALS[w["档"]])).isoformat()
        else:
            w.update({"连对": 0, "档": 0, "状态": "重做中", "错的次数": int(w.get("错的次数") or 1) + 1,
                      "下次重做": (day + _dt.timedelta(INTERVALS[0])).isoformat()})
        print(f"  {i} 记为{'对' if good else '错'}，下次重做 {w['下次重做']}")
    save_book(bp, d)
    regen(bp, d, day)
    print(f"已更新 {bp.parent}/{STATS_MD}")
    return 0

# ---------------------------------------------------------------- 读错题（本机读文字；照片、扫描件走识别）

TEXT_EXT = {".docx", ".md", ".markdown", ".txt", ".pptx", ".xlsx", ".csv"}
IMG_EXT = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}
NO_EXT = {
    ".doc": "老版 Word（.doc）请用 Word 或 WPS 另存为 .docx", ".wps": "WPS 文字请另存为 .docx",
    ".heic": "苹果手机的 HEIC 照片请先转成 JPG（相册里分享时选「最兼容」，或截个图）",
    ".zip": "压缩包请先自己解压", ".rar": "压缩包请先自己解压", ".7z": "压缩包请先自己解压",
}
_EXAM_ID = re.compile(r"(准考证号|考生号|考生编号|考号|座位号|学号|报名号|报名序号|身份证号码?)\s*[:：]?\s*([A-Za-z0-9]{4,24})")
_EXAM_NAME = re.compile(r"(考生姓名|学生姓名|姓名|考生|学生)(\s*[:：]\s*|\s+)([\u4e00-\u9fff·]{2,5})(?=[\s，,。；;、]|$)")

OCR_PROMPT = """这是试卷、练习册或错题的照片 / 扫描件。只输出一个 JSON 对象，不要输出别的文字，不要加代码块：
{"题目": [{"题号": "", "题型": "选择|判断|填空|简答|计算|证明|论述|其他",
  "题干": "照抄原文；公式写成 LaTeX，用 $…$ 包起来，JSON 里反斜杠要写两个（\\\\frac）；图写成【图：简要描述】",
  "选项": ["只写选项内容，不写 A."], "作答": "手写的作答，没有就空着", "批改": "对|错|半对|没批改",
  "印着的答案": "", "解析": "印着的解析"}],
 "不是题目": false}
照抄，看不清的写【看不清】，不要猜，不要自己解题，不要补答案。不要写姓名、学号、准考证号这类个人信息。
如果图片里没有题目，只输出 {"不是题目": true}。"""


def _meaningful(s: str) -> int:
    return len(re.findall(r"[一-鿿0-9A-Za-z]", s or ""))


def file_md5(path: Path) -> str:
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _jpeg(im) -> tuple[bytes, str]:
    from PIL import Image
    if im.mode not in ("RGB", "L"):
        bg = Image.new("RGB", im.size, "white")
        im = im.convert("RGBA")
        bg.paste(im, mask=im.split()[-1])
        im = bg
    if max(im.size) > MAX_SIDE:
        im.thumbnail((MAX_SIDE, MAX_SIDE), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    im.convert("RGB").save(buf, "JPEG", quality=90)
    return buf.getvalue(), "image/jpeg"


def prepare(path: Path, page: int) -> tuple[bytes, str]:
    """照片转正方向、长边缩到 2048、转 JPEG；扫描版 PDF 的某一页先渲染成图片。原文件不动。"""
    if path.suffix.lower() == ".pdf":
        import pypdfium2 as pdfium
        doc = pdfium.PdfDocument(str(path))
        try:
            pg = doc[page]
            im = pg.render(scale=2).to_pil()
            pg.close()
        finally:
            doc.close()
        return _jpeg(im)
    from PIL import Image, ImageOps
    with Image.open(path) as im:
        if page:
            im.seek(page)
        return _jpeg(ImageOps.exif_transpose(im))


_TEX_NRTBF = set(
    "ne neq nabla neg not notin nu ni nexists newline rho right rightarrow rangle rfloor rceil rm times to tau "
    "theta tan tanh tfrac text textbf textrm tilde triangle top therefore beta bar binom begin bmatrix boldsymbol "
    "bot because big bigcup bigcap bigl bigr bf frac forall flat".split())
_BS = re.compile(r'\\\\|\\(u[0-9a-fA-F]{4}|["/]|[A-Za-z]+|.)', re.S)


def loads_tex(s: str):
    """识别服务把 LaTeX 写进 JSON 时常常不转义（\\frac、\\sqrt、\\{），json.loads 会报错或把 \\frac 读成换页符 + rac。
    逐个反斜杠判断：是公式命令就补成 \\\\，是 \\n \\t 这类转义就留着。"""
    def fix(m):
        tok = m[1]
        if tok is None or tok in ('"', "/") or re.fullmatch(r"u[0-9a-fA-F]{4}", tok):
            return m[0]
        if tok.isalpha():
            if len(tok) == 1 and tok in "nrtbf":
                return m[0]
            if tok[0] in "nrtbf" and tok not in _TEX_NRTBF:
                return m[0]          # \n 后面紧跟英文，例如 \nThe
        return "\\" + m[0]
    return json.loads(_BS.sub(fix, s))


def ocr_image(data: bytes, mime: str, key: str, prompt: str | None = None) -> dict:
    """调识别服务读一张图里的题目（prompt 给了就照它读，例如作文），返回 JSON。测试里会替换成假的。"""
    import base64
    payload = {"model": MODEL, "max_tokens": 4096, "temperature": 0, "messages": [{"role": "user", "content": [
        {"type": "image_url", "image_url": {"url": f"data:{mime};base64," + base64.b64encode(data).decode()}},
        {"type": "text", "text": prompt or OCR_PROMPT}]}]}
    err: Exception | None = None
    bad = 0
    for wait in (0, 3, 10):
        if wait:
            time.sleep(wait)
        try:
            r = zy_spend._post("/chat/completions", payload, key, 180)
            text = (((r.get("choices") or [{}])[0].get("message") or {}).get("content") or "")
            if isinstance(text, list):
                text = "".join(x.get("text", "") for x in text if isinstance(x, dict))
            m = re.search(r"\{.*\}", text, re.S)
            if not m:
                raise ValueError("识别结果不是 JSON")
            return loads_tex(m[0])
        except zy_spend.SpendError as e:
            err = e
            if re.search(r"401|余额|413|429", str(e)):
                break
        except ValueError as e:
            # 格式不对每次都扣费，只重试一次
            err = ValueError(f"识别结果格式不对（{e}）")
            bad += 1
            if bad >= 2:
                break
    raise RuntimeError(str(err) if err else "识别失败")


def run_ocr(plan: list[dict], out: Path, confirm: bool, no_ocr: bool, prompt: str | None = None):
    """返回（{key: 结果}，[(条目, 原因)]，状态）。状态 stop 表示要先确认费用（没扣费）。"""
    done: dict = {}
    pf = out / PROGRESS
    if pf.exists():
        try:
            done = json.loads(pf.read_text(encoding="utf-8"))
        except ValueError:
            done = {}
    todo = [p for p in plan if p["key"] not in done]
    failed: list = []
    if plan:
        print(f"有 {len(plan)} 张是照片或扫描页，要用识别服务读" + (f"（其中 {len(plan) - len(todo)} 张识别过，不再扣费）"
                                                     if len(todo) < len(plan) else "") + "。")
    if todo and no_ocr:
        n = len(todo)
        print(f"加了 --no-ocr，这 {n} 张先不识别（没上传、没扣费），列在「没读的」里。"
              f"要识别的话预计费用：{n} 张 × 约 ¥{PRICE_LO:.2f}～¥{PRICE_HI:.2f} = 约 ¥{n * PRICE_LO:.2f}～¥{n * PRICE_HI:.2f}，"
              "会上传到识别服务；用户同意后去掉 --no-ocr 再跑。")
        return done, [(p, "照片或扫描页，没识别（加了 --no-ocr）") for p in todo], "ok"
    key = zy_spend.resolve_key() if todo else None
    if todo and not key:
        print("找不到模型服务的密钥，照片和扫描页先不识别。设置环境变量 ZHIYAN_API_KEY 后原命令再跑一次。")
        return done, [(p, "照片或扫描页，没找到密钥，没识别") for p in todo], "ok"
    if todo:
        n = len(todo)
        print(f"预计费用：{n} 张 × 约 ¥{PRICE_LO:.2f}～¥{PRICE_HI:.2f} = 约 ¥{n * PRICE_LO:.2f}～¥{n * PRICE_HI:.2f}"
              "（从余额扣，按图片大小略有不同）")
        print("照片会上传到识别服务；有姓名、考号的试卷可以先裁掉再给，不想上传可以加 --no-ocr 跳过。")
        before = zhiyan_cost.account(zy_spend.BASE_URL, key)
        if not zhiyan_cost.check(n * PRICE_HI, confirm, before):
            return done, [], "stop"
        out.mkdir(parents=True, exist_ok=True)
        print(f"开始识别，每张约 10～30 秒，同时识别 {WORKERS} 张：")

        def work(p):
            img = prepare(p["src"], p["page"])
            return ocr_image(*img, key) if prompt is None else ocr_image(*img, key, prompt)
        k = 0
        with ThreadPoolExecutor(WORKERS) as ex:
            futs = {ex.submit(work, p): p for p in todo}
            for fu in as_completed(futs):
                k += 1
                p = futs[fu]
                try:
                    res = fu.result()
                except Exception as e:  # noqa: BLE001
                    failed.append((p, f"识别失败：{e}"))
                    print(f"  [{k}/{n}] ✗ {e}")
                    continue
                done[p["key"]] = res
                pf.write_text(json.dumps(done, ensure_ascii=False, indent=1), encoding="utf-8")
                print(f"  [{k}/{n}] ✓")
        cost = zhiyan_cost.spent(zy_spend.BASE_URL, key, before, expect=len(failed) < n)
        if cost is not None and cost >= 0.005:
            print(f"这次识别实际花费约 {zhiyan_cost.money(cost)}。")
        elif cost is not None and len(failed) < n:
            print("这次识别实际花费不到 ¥0.01（记账有几秒延迟，准确数字在控制台的使用日志里看）。")
        if failed:
            print(f"有 {len(failed)} 张识别失败，没扣费的不用管；原命令再跑一次只补这几张，识别好的不重复扣费。")
    return done, failed, "ok"


def _mask_ids(mk, s: str) -> str:
    """考号、准考证号，和「考生 张三」「姓名：张三」后面的名字，换成代号。"""
    s = _EXAM_ID.sub(lambda m: f"{m[1]}：{mk.code('考号', m[2])}", str(s or ""))
    return _EXAM_NAME.sub(lambda m: f"{m[1]}{m[2]}{mk.code('姓名', m[3])}", s)


def _mtext(mk, s: str) -> str:
    return mk.text(_mask_ids(mk, s))


# 文件名里常带人名：「孙晓梅的试卷.jpg」「错题_王小明.pdf」。文件名没有上下文，按「姓 + 1～2 字 + 的／分隔符」打码，宁可多打
_FN_NAME = re.compile(rf"(?:^|(?<=[_\-－—\s（(]))([{zp._SURNAMES}][㐀-鿿]{{1,2}})(?=的|[_\-－—\s（(]|$)")


def _fname(mk, name: str) -> str:
    p = Path(name)
    stem = _FN_NAME.sub(lambda m: mk.code("姓名", m[1]), p.stem)
    return _mtext(mk, stem) + p.suffix


def ocr_md(d: dict, mk) -> tuple[list[str], int]:
    if not isinstance(d, dict) or d.get("不是题目") or not isinstance(d.get("题目"), list):
        return [], 0
    out, n = [], 0
    for k, q in enumerate(d["题目"], 1):
        if not isinstance(q, dict) or not str(q.get("题干") or "").strip():
            continue
        n += 1
        out.append(f"#### 第 {_mtext(mk, str(q.get('题号') or k))} 题（{q.get('题型') or '题型没认出'}）")
        out.append("")
        out.append(_mtext(mk, str(q["题干"])))
        for j, o in enumerate(q.get("选项") or []):
            out.append(f"- {'ABCDEFGH'[j] if j < 8 else j + 1}. {_mtext(mk, str(o))}")
        for f in ("作答", "批改", "印着的答案", "解析"):
            v = str(q.get(f) or "").strip()
            if v:
                out.append(f"- {f}：{_mtext(mk, v)}")
        out.append("")
    return out, n


def collect_files(paths, out: Path) -> list[Path]:
    """输出文件夹在要读的文件夹里面的，跳过整个输出文件夹；两个是同一个文件夹（--out 错题 读 错题）的，只跳过脚本自己写的文件。"""
    own = {WRONG_MD, MAP_NAME, PROGRESS, CHECK_MD, STATS_MD, BOOK, BOOK_DOCX, SIM_DOCX, SIM_ANS, TODAY_DOCX, TODAY_ANS,
           ESSAY_TXT, ESSAY_READ, ESSAY_DOCX, ESSAY_MD}
    o = out.resolve()
    files = []
    for p in paths:
        P = Path(p).expanduser()
        if P.is_dir():
            same = P.resolve() == o
            files += sorted(x for x in P.rglob("*") if x.is_file() and not x.name.startswith((".", "~$"))
                            and not (x.name in own and x.resolve().parent == o)
                            and (same or o not in x.resolve().parents))
        elif P.is_file():
            files.append(P)
        else:
            raise UserError(f"找不到：{P.name}")
    if not files:
        raise UserError("没有要读的文件")
    return files


def cmd_wrong_read(a) -> int:
    import zy_life as zl
    out = Path(a.out)
    names = [x.strip() for x in re.split(r"[,，、\s]+", a.names or "") if x.strip()]
    mk = zl.Masker(names)
    files = collect_files(a.paths, out)
    parts: list = []          # (文件序号, 页, 种类, 内容)
    info, skipped, plan = [], [], []
    for fi, f in enumerate(files, 1):
        ext = f.suffix.lower()
        shown = _fname(mk, f.name)
        if ext in NO_EXT:
            skipped.append((shown, NO_EXT[ext]))
            continue
        if ext in IMG_EXT:
            plan.append({"src": f, "page": 0, "key": f"{file_md5(f)}:0", "fi": fi, "shown": shown})
            info.append([shown, "照片（识别）", "见下"])
            continue
        if ext == ".pdf":
            import pypdfium2 as pdfium
            try:
                doc = pdfium.PdfDocument(str(f))
            except Exception:  # noqa: BLE001
                skipped.append((shown, "PDF 打不开（可能有密码或文件损坏）"))
                continue
            text_pages = ocr_pages = 0
            md5 = file_md5(f)
            try:
                for i in range(len(doc)):
                    pg = doc[i]
                    tp = pg.get_textpage()
                    t = tp.get_text_range() or ""
                    tp.close()
                    pg.close()
                    if _meaningful(t) >= 20:
                        parts.append((fi, i + 1, "text", _mtext(mk, t.replace("\r\n", "\n").replace("\r", "\n"))))
                        text_pages += 1
                    else:
                        plan.append({"src": f, "page": i, "key": f"{md5}:{i}", "fi": fi, "shown": shown})
                        ocr_pages += 1
            finally:
                doc.close()
            info.append([shown, "PDF", f"文字 {text_pages} 页" + (f"，扫描 {ocr_pages} 页（识别）" if ocr_pages else "")])
            continue
        if ext in TEXT_EXT:
            try:
                doc = zp.read_doc(f)
            except zp.Unsupported as e:
                skipped.append((shown, str(e)))
                continue
            except Exception as e:  # noqa: BLE001
                skipped.append((shown, f"打不开（{type(e).__name__}）"))
                continue
            for u in doc.units:
                if not u.marks_only:
                    u.text = _mask_ids(mk, u.text)
            parts.append((fi, 0, "text", zl.doc_markdown(doc, mk)))
            info.append([shown, {"docx": "Word", "pptx": "PPT", "xlsx": "Excel", "csv": "表格"}.get(doc.ftype, "文字"), "全文"])
            continue
        skipped.append((shown, "不认识的文件类型（支持 Word、PDF、md、txt、照片）"))
    done, failed, state = run_ocr(plan, out, a.confirm, a.no_ocr)
    if state == "stop":
        return 4
    nq = 0
    bad_ocr = 0
    for p in plan:
        if p["key"] not in done:
            continue
        lines, n = ocr_md(done[p["key"]], mk)
        if not n:
            bad_ocr += 1
            skipped.append((p["shown"] + (f" 第 {p['page'] + 1} 页" if p["src"].suffix.lower() == ".pdf" else ""), "识别后看不像题目"))
            continue
        nq += n
        parts.append((p["fi"], p["page"] + 1 if p["src"].suffix.lower() == ".pdf" else 0, "ocr", "\n".join(lines)))
    for p, why in failed:
        skipped.append((p["shown"] + (f" 第 {p['page'] + 1} 页" if p["src"].suffix.lower() == ".pdf" else ""), why))
    if not parts:
        for s, why in skipped:
            print(f"  ✗ {s}：{why}")
        if failed and any("识别失败" in w for _, w in failed):
            return 3
        raise UserError("一份也没读出来（原因见上）")
    md = ["# 错题素材（已打码）", "",
          "本文件由 exam_tool.py 生成：Word、PDF 的文字在本机读，照片和扫描页交给识别服务读；"
          "姓名、考号、电话、身份证号这类换成了〔…〕代号。识别可能有错字，公式和图以原题为准。", "",
          "下一步：按 references/错题和练习题格式.md 写 错题.json（错因从固定列表里选），再运行 wrong add。", "",
          "## 读了哪些文件", ""] + _table(["文件", "认成", "读出"], info)
    if skipped:
        md += ["", "## 没读的", ""] + [f"- {s}：{why}" for s, why in skipped]
    for fi in sorted({p[0] for p in parts}):
        md += ["", f"## {_fname(mk, files[fi - 1].name)}", ""]
        for _, page, kind, content in sorted((p for p in parts if p[0] == fi), key=lambda p: p[1]):
            if page:
                md += [f"### 第 {page} 页" + ("（识别）" if kind == "ocr" else ""), ""]
            elif kind == "ocr":
                md += ["### 识别结果", ""]
            md.append(content.strip())
            md.append("")
    out.mkdir(parents=True, exist_ok=True)
    (out / WRONG_MD).write_text("\n".join(md) + "\n", encoding="utf-8")
    mp = mk.mapping()
    if mp:
        (out / MAP_NAME).write_text(json.dumps(mp, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"读了 {len(info)} 个文件" + (f"，识别出 {nq} 道题" if nq else "")
          + (f"；{len(skipped)} 个没读，原因在 {WRONG_MD} 里" if skipped else "") + "。")
    print(f"打码 {sum(mk.count.values())} 处" + (f"（{'、'.join(f'{k} {v}' for k, v in mk.count.items())}）" if mk.count else "")
          + f"。写到 {out / WRONG_MD}（AI 只读这个，不读 {MAP_NAME}、{PROGRESS}）")
    if failed and any("识别失败" in w for _, w in failed):
        return 3
    return 2 if skipped else 0

# ================================================================ 练习卷


def cmd_quiz_build(a) -> int:
    import tch_docx as td
    import tch_spec as ts
    from tch_math import Renderer
    import zy_tmp
    src = Path(a.json).expanduser()
    d = read_json(src, "练习文件")
    if not isinstance(d, dict) or not isinstance(d.get("题目"), list) or not d["题目"]:
        raise UserError(f"{src.name} 要写成 {{\"标题\": …, \"范围\": …, \"题目\": [...]}}，题目不能是空的")
    title = str(d.get("标题") or f"{d.get('科目') or ''}练习").strip()
    out = Path(a.out)
    with zy_tmp.work_tmp("exam-") as tmp:
        R = Renderer(tmp / "公式")
        c, finds = spec_check([(f"第{i}题", q) for i, q in enumerate(d["题目"], 1)], src.parent, R, title)
        fails = [f for f in finds if f[0] == ts.FAIL]
        if fails:
            write_check(out / CHECK_MD, title, finds, "有「✗ 必须改」的，练习卷没生成；改好 练习.json 后原命令再跑一次。")
            print(f"✗ 有 {len(fails)} 处必须改（练习卷没生成），见 {out / CHECK_MD}")
            return 2
        W = td.Writer(R)
        scores = [e.score for e in c.exercises]
        total = sum(scores) if scores and all(s is not None for s in scores) else None
        sub = "　".join(x for x in [str(d.get("科目") or ""), f"范围：{d['范围']}" if d.get("范围") else "",
                                   f"限时 {d['时长']} 分钟" if d.get("时长") else "",
                                   f"满分 {total:g} 分" if total else ""] if x)
        out.mkdir(parents=True, exist_ok=True)
        for path, ans in ((out / QUIZ_DOCX, False), (out / QUIZ_ANS, True)):
            doc = td.new_doc()
            W.title(doc, title + ("答案与解析" if ans else ""), sub or None)
            grey(W, doc, "AI 按你给的范围出的练习题，不是真题，也不押题。", center=True)
            num = 0
            for gi, (typ, es) in enumerate(td.group_exercises(c), 1):
                W.heading(doc, f"{td._cn(gi)}、{typ}{td._score_text(es)}")
                for e in es:
                    num += 1
                    write_q(W, doc, e, num, ans, c.dir)
            doc.save(str(path))
    (out / CHECK_MD).unlink(missing_ok=True)
    kinds = Counter(e.type for e in c.exercises)
    diff = Counter(e.difficulty for e in c.exercises if e.difficulty)
    notes = [f for f in finds if f[0] != ts.FAIL]
    md = [f"# {title}：练习说明", "",
          "本文件由 exam_tool.py 生成，题数、分值是脚本数的；题目过了检查：选择题答案字母、判断题答案、填空的空数、计算题复算、公式写法。", "",
          f"- 科目：{d.get('科目') or '—'}；范围：{d.get('范围') or '—'}" + (f"；限时 {d['时长']} 分钟" if d.get("时长") else ""),
          f"- 共 {len(c.exercises)} 题：" + "、".join(f"{t} {kinds[t]}" for t in ts.TYPE_ORDER if kinds[t])
          + (f"；满分 {total:g} 分" if total else "")]
    if diff:
        md.append("- 难度：" + "、".join(f"{k} {v} 题" for k, v in diff.items()))
    if notes:
        md += ["", "## 要看一下的", ""] + _table(["位置", "级别", "问题", "说明", "怎么改"], [[f[2], f[0], f[1], f[3], f[4]] for f in notes])
    md += ["", "## 文件", "", f"- {QUIZ_DOCX}：给自己做的，计算、简答题留了空行",
           f"- {QUIZ_ANS}：答案与解析，做完再看", "", _disclaimer(), ""]
    (out / QUIZ_MD).write_text("\n".join(md), encoding="utf-8")
    print(f"练习卷：{len(c.exercises)} 题" + (f"，满分 {total:g} 分" if total else "") + (f"；{len(notes)} 处要看一下" if notes else "")
          + f"。写到 {out}/：{QUIZ_DOCX}、{QUIZ_ANS}、{QUIZ_MD}（AI 只读 {QUIZ_MD}）")
    return 0

# ================================================================ 英语作文批改

ESSAY_TXT, ESSAY_READ, ESSAY_DOCX, ESSAY_MD = "作文原文.txt", "作文识别.md", "作文批改.docx", "批改说明.md"
# 分值、字数、档次照全国硕士研究生招生考试英语（一）（二）考试大纲的写作部分，以当年大纲为准。
# 「范围」只用来提醒原文字数，「上限」是改后全文最多多少词（再长就像另写了一篇）。
_SMALL = {"满分": 10, "字数": "约 100 词", "范围": (80, 120), "上限": 140, "档": ((9, 10), (7, 8), (5, 6), (3, 4), (1, 2))}
ESSAY_SPEC = {
    ("英语一", "小作文"): _SMALL,
    ("英语一", "大作文"): {"满分": 20, "字数": "160～200 词", "范围": (160, 200), "上限": 230, "档": ((17, 20), (13, 16), (9, 12), (5, 8), (1, 4))},
    ("英语二", "小作文"): _SMALL,
    ("英语二", "大作文"): {"满分": 15, "字数": "150 词左右", "范围": (130, 170), "上限": 200, "档": ((13, 15), (10, 12), (7, 9), (4, 6), (1, 3))},
}
BANDS = ("第五档", "第四档", "第三档", "第二档", "第一档")
ERR_TYPES = ("拼写", "语法", "用词", "搭配", "句式", "标点", "大小写", "中式表达")
MAX_ERRS = 40
ESSAY_NOTE = "分数是 AI 按考试大纲的评分标准估的，只供参考，不是阅卷分数；改后全文是在你的原文上改的，不是范文。"

ESSAY_OCR = """这是一篇英语作文的照片或扫描件（多是手写）。只输出一个 JSON 对象，不要输出别的文字，不要加代码块：
{"题目要求": "照片里印着的作文题目要求，照抄；没有就空着", "作文": "作文正文，逐词照抄，分段照原样，段与段之间空一行",
 "看不清": ["第几段哪句附近有看不清的词"], "不是作文": false}
逐词照抄：拼写错、语法错、大小写和标点都照原样，不要改正、不要补全、不要润色。看不清的单词写 [?]，不要猜。划掉的字不抄。
不要写姓名、学号、准考证号这类个人信息。如果图片里没有英语作文，只输出 {"不是作文": true}。"""


def essay_words(s) -> list[str]:
    """数词数：英文单词（带撇号、连字符的算一个）和数字，标点不算。"""
    return re.findall(r"[A-Za-z]+(?:['’\-][A-Za-z]+)*|\d+(?:[.,:]\d+)*", str(s or ""))


def _qnorm(s) -> str:
    s = unicodedata.normalize("NFKC", str(s or ""))
    for a, b in (("’", "'"), ("‘", "'"), ("“", '"'), ("”", '"'), ("—", "-"), ("–", "-")):
        s = s.replace(a, b)
    return s


def _norm(s) -> str:
    return re.sub(r"\s+", " ", _qnorm(s)).strip().casefold()


def _span(text: str, frag: str, used: list) -> tuple[int, int] | None:
    """frag 在原文里第一处没被占用的位置（空格多少、引号全半角、大小写都不计较）。"""
    toks = _qnorm(frag).split()
    if not toks:
        return None
    pat = re.compile(r"\s+".join(map(re.escape, toks)), re.I)
    src = _qnorm(text)  # 只换等长字符，位置和原文一致
    for m in pat.finditer(src):
        if not any(m.start() < b and a < m.end() for a, b in used):
            return m.start(), m.end()
    return None


def _spec_of(paper: str, kind: str) -> dict:
    sp = ESSAY_SPEC.get((paper, kind))
    if not sp:
        raise UserError("--paper 写 英语一 或 英语二，--kind 写 大作文 或 小作文")
    return sp


def _band_of(sp: dict, band: str) -> tuple[int, int] | None:
    return sp["档"][BANDS.index(band)] if band in BANDS else (0, 0) if band == "零档" else None


def essay_check(d, text: str, sp: dict) -> list:
    """批改.json 的检查：[(级别, 问题, 位置, 说明, 怎么改)]。"""
    import tch_spec as ts
    F, W = ts.FAIL, ts.WARN
    finds = []
    if not isinstance(d, dict):
        return [(F, "格式不对", "批改.json", "最外层要是 { }", "照 references/作文批改格式.md 写")]
    if "范文" in d:
        finds.append((F, "写了范文", "范文", "只在用户原文上改，不另写范文", "删掉「范文」，改的写在「改后全文」"))
    score, band = d.get("得分"), str(d.get("档次") or "").strip()
    rng = _band_of(sp, band)
    if rng is None:
        finds.append((F, "档次不对", "档次", f"档次只能写 {'、'.join(BANDS)} 或 零档", "照评分标准选一档"))
    if isinstance(score, float) and score.is_integer():
        score = int(score)
    if not isinstance(score, int) or isinstance(score, bool) or not 0 <= score <= sp["满分"]:
        finds.append((F, "得分不对", "得分", f"得分要是 0～{sp['满分']} 的整数，写的是「{score}」", "改成整数分"))
    elif rng is not None and not rng[0] <= score <= rng[1]:
        finds.append((F, "分数和档次对不上", "得分", f"{band}是 {rng[0]}～{rng[1]} 分，写的是 {score} 分", "改分数或改档次"))
    if not str(d.get("总评") or "").strip():
        finds.append((F, "没写总评", "总评", "要有一段总评", "补上"))
    cm = d.get("评语")
    for k in ("内容", "结构", "语言"):
        if not isinstance(cm, dict) or not str(cm.get(k) or "").strip():
            finds.append((F, "评语缺一项", f"评语.{k}", "「评语」要写 内容、结构、语言 三项", "补上"))
    tips = d.get("提升建议")
    if not isinstance(tips, list) or not [x for x in tips if str(x).strip()]:
        finds.append((F, "没写提升建议", "提升建议", "要有 1～5 条具体的建议", "补上"))
    for k in ("结构问题", "亮点"):
        if k in d and not isinstance(d[k], list):
            finds.append((F, "格式不对", k, f"「{k}」要是列表", "改成 [\"…\"]"))
    errs = d.get("错误")
    if not isinstance(errs, list):
        finds.append((F, "格式不对", "错误", "「错误」要是列表，没有错就写 []", "改成列表"))
        errs = []
    if len(errs) > MAX_ERRS:
        finds.append((F, "改的太多", "错误", f"写了 {len(errs)} 处，最多 {MAX_ERRS} 处", "同一类的小错合并，挑要紧的写"))
    used: list = []
    for i, e in enumerate(errs, 1):
        pos = f"第{i}处修改"
        if not isinstance(e, dict):
            finds.append((F, "格式不对", pos, "每一处要是 { }", "照格式写"))
            continue
        a, b = str(e.get("原文") or "").strip(), str(e.get("改成") or "").strip()
        if not a:
            finds.append((F, "没写原文", pos, "「原文」要照作文抄出错的那几个词", "补上"))
        else:
            sp_ = _span(text, a, used)
            if sp_ is None:
                finds.append((F, "原文在作文里找不到", pos, f"「{a[:60]}」在作文里找不到", "照作文一字不差地抄，拼写错的也照抄"))
            else:
                used.append(sp_)
        if not b:
            finds.append((F, "没写改成什么", pos, "「改成」不能空着；要删掉的写成删掉后的样子", "补上"))
        elif a and _norm(a) == _norm(b):
            finds.append((F, "没有改", pos, f"「原文」和「改成」一样：「{a[:40]}」", "删掉这一处或写上改法"))
        if str(e.get("类型") or "").strip() not in ERR_TYPES:
            finds.append((F, "类型不对", pos, f"类型只能写 {'、'.join(ERR_TYPES)}", "选一个"))
        if not str(e.get("说明") or "").strip():
            finds.append((F, "没写说明", pos, "要用中文说一句为什么错", "补上"))
    rev = str(d.get("改后全文") or "").strip()
    if not rev:
        finds.append((F, "没写改后全文", "改后全文", "要在原文上改出一篇完整的", "补上"))
    else:
        if re.search(r"[一-鿿]", rev):
            finds.append((F, "改后全文里有中文", "改后全文", "改后全文只写英文，说明写在「错误」里", "去掉中文"))
        n = len(essay_words(rev))
        if n > sp["上限"]:
            finds.append((F, "改后全文太长", "改后全文", f"{n} 词，要求 {sp['字数']}，最多写到 {sp['上限']} 词", "删减，不要另加内容"))
        own = {w.casefold() for w in essay_words(text) if len(w) >= 4}
        if len(own) >= 15:
            kept = own & {w.casefold() for w in essay_words(rev)}
            if len(kept) < len(own) * 0.5:
                finds.append((F, "改后全文不像在原文上改的", "改后全文", f"原文的词只留下 {len(kept) * 100 // len(own)}%，像重新写了一篇",
                              "在原文上改：保留原来的意思、段落和大部分用词，只改错的和不通的"))
        lo = sp["范围"][0]
        if n < lo and len(essay_words(text)) >= lo:
            finds.append((W, "改后全文偏短", "改后全文", f"{n} 词，要求 {sp['字数']}", "原文的意思别删掉"))
    return finds


def _put_marked(W, doc, text: str, spans: list):
    """原文一段一段写，改过的地方标红加下划线，后面跟序号。"""
    import tch_docx as td
    from docx.shared import Pt
    pos = 0
    for para in re.split(r"\n\s*\n|\n", text):
        start = text.find(para, pos)
        end = start + len(para)
        pos = end
        if not para.strip():
            continue
        p = doc.add_paragraph()
        td._fmt(p, first=Pt(td.BODY_PT * 2), line=1.5)
        cur = start
        for a, b, k in sorted(x for x in spans if start <= x[0] and x[1] <= end):
            if a > cur:
                W._r(p, text[cur:a], td.BODY, td.BODY_PT, False)
            r = W._r(p, text[a:b], td.BODY, td.BODY_PT, False, color="C62828")
            r.font.underline = True
            r = W._r(p, str(k), td.BODY, td.BODY_PT, True, color="C62828")
            r.font.superscript = True
            cur = b
        if cur < end:
            W._r(p, text[cur:end], td.BODY, td.BODY_PT, False)


def _lit(s) -> str:
    return str(s or "").replace("$", "\\$")


def write_essay_docx(path: Path, d: dict, text: str, sp: dict, head: str, sub: str):
    import tch_docx as td
    from tch_math import Renderer
    import zy_tmp
    with zy_tmp.work_tmp("essay-") as tmp:
        W = td.Writer(Renderer(tmp / "公式"))
        doc = td.new_doc()
        W.title(doc, head, sub)
        grey(W, doc, ESSAY_NOTE, center=True)
        sec = 0

        def h(t):
            nonlocal sec
            sec += 1
            W.heading(doc, f"{td._cn(sec)}、{t}")
        if str(d.get("题目要求") or "").strip():
            h("题目要求")
            for ln in td._lines(_lit(d["题目要求"])):
                W.para(doc, ln)
        h("总评")
        W.para(doc, _lit(d.get("总评")))
        for k in ("内容", "结构", "语言"):
            labeled(W, doc, k, _lit((d.get("评语") or {}).get(k)))
        errs = [e for e in d.get("错误") or [] if isinstance(e, dict)]
        spans, used = [], []
        for k, e in enumerate(errs, 1):
            s_ = _span(text, str(e.get("原文") or ""), used)
            if s_:
                used.append(s_)
                spans.append((*s_, k))
        h("你的原文（红色是改了的地方，序号对应下面的表）")
        _put_marked(W, doc, text, spans)
        if errs:
            h(f"逐处修改（{len(errs)} 处）")
            tb = td.table(doc, len(errs) + 1, [1.0, 4.2, 4.2, 1.6, 4.0])
            for c, t in enumerate(("序号", "原文", "改成", "类型", "说明")):
                W.cell(tb.rows[0].cells[c], t, bold=True, shade=True)
            for k, e in enumerate(errs, 1):
                for c, t in enumerate((str(k), e.get("原文"), e.get("改成"), e.get("类型"), e.get("说明"))):
                    W.cell(tb.rows[k].cells[c], _lit(t))
        for key, title in (("结构问题", "结构上的问题"), ("亮点", "写得好的地方")):
            items = [str(x).strip() for x in d.get(key) or [] if str(x).strip()]
            if items:
                h(title)
                for x in items:
                    W.para(doc, "· " + _lit(x), first_indent=False)
        h("改后全文（在你的原文上改的）")
        for para in re.split(r"\n\s*\n|\n", str(d.get("改后全文") or "").strip()):
            if para.strip():
                W.para(doc, _lit(para.strip()))
        h("提升建议")
        for i, x in enumerate([str(x).strip() for x in d.get("提升建议") or [] if str(x).strip()], 1):
            W.para(doc, f"{i}. {_lit(x)}", first_indent=False)
        grey(W, doc, "评分标准以当年考试大纲为准。")
        doc.save(str(path))


def cmd_essay_build(a) -> int:
    import tch_spec as ts
    sp = _spec_of(a.paper, a.kind)
    src = Path(a.json).expanduser()
    d = read_json(src, "批改文件")
    tp = Path(a.text).expanduser()
    if not tp.is_file():
        raise UserError(f"找不到作文原文：{tp.name}")
    text = tp.read_text(encoding="utf-8").strip()
    n0 = len(essay_words(text))
    if n0 < 20:
        raise UserError(f"作文原文只有 {n0} 个英文单词，太短了，批改不了")
    out = Path(a.out)
    finds = essay_check(d, text, sp)
    fails = [f for f in finds if f[0] == ts.FAIL]
    if fails:
        write_check(out / CHECK_MD, "作文批改", finds, "有「✗ 必须改」的，批改没生成；改好 批改.json 后原命令再跑一次。")
        print(f"✗ 有 {len(fails)} 处必须改（批改没生成），见 {out / CHECK_MD}")
        return 2
    out.mkdir(parents=True, exist_ok=True)
    errs = [e for e in d.get("错误") or [] if isinstance(e, dict)]
    score, band = int(d["得分"]), str(d["档次"]).strip()
    rng = _band_of(sp, band)
    n1 = len(essay_words(d["改后全文"]))
    lo, hi = sp["范围"]
    kinds = Counter(str(e.get("类型")).strip() for e in errs)
    head = f"{a.paper}{a.kind}批改"
    sub = f"估分 {score}/{sp['满分']}（{band}" + (f" {rng[0]}～{rng[1]} 分）" if band != "零档" else "）") + f"　原文 {n0} 词"
    write_essay_docx(out / ESSAY_DOCX, d, text, sp, head, sub)
    md = [f"# {head}：批改说明", "",
          "本文件由 exam_tool.py 生成，词数是脚本数的；每一处修改都核对过在原文里找得到，分数和档次对得上。", "",
          f"- {a.paper} {a.kind}：满分 {sp['满分']} 分，要求 {sp['字数']}",
          f"- 估分：{score} 分，{band}" + (f"（{rng[0]}～{rng[1]} 分）" if band != "零档" else "") + "；" + ESSAY_NOTE.split("；")[0],
          f"- 原文 {n0} 词，改后 {n1} 词（不含标点，称呼和落款也算在里面）"]
    if n0 < lo:
        md.append(f"- 原文比要求的 {sp['字数']} 少 {lo - n0} 词，字数不够会影响得分")
    elif n0 > hi + 30:
        md.append(f"- 原文比要求的 {sp['字数']} 多 {n0 - hi} 词，考场上写太长容易超时")
    md.append(f"- 改了 {len(errs)} 处" + ("：" + "、".join(f"{k} {v}" for k, v in kinds.most_common()) if errs else ""))
    md += ["", "## 总评", "", str(d.get("总评") or "").strip(), ""]
    md += [f"- {k}：{str((d.get('评语') or {}).get(k) or '').strip()}" for k in ("内容", "结构", "语言")]
    for key, title in (("结构问题", "结构上的问题"), ("亮点", "写得好的地方"), ("提升建议", "提升建议")):
        items = [str(x).strip() for x in d.get(key) or [] if str(x).strip()]
        if items:
            md += ["", f"## {title}", ""] + [f"- {x}" for x in items]
    notes = [f for f in finds if f[0] != ts.FAIL]
    if notes:
        md += ["", "## 要看一下的", ""] + _table(["位置", "问题", "说明"], [[f[2], f[1], f[3]] for f in notes])
    md += ["", "## 文件", "", f"- {ESSAY_DOCX}：原文标出改了哪里、逐处修改表、改后全文和提升建议", "",
           ESSAY_NOTE + "评分标准以当年考试大纲为准。", ""]
    (out / ESSAY_MD).write_text("\n".join(md), encoding="utf-8")
    (out / CHECK_MD).unlink(missing_ok=True)
    print(f"作文批改：估分 {score}/{sp['满分']}（{band}），改了 {len(errs)} 处，原文 {n0} 词。"
          f"写到 {out}/：{ESSAY_DOCX}、{ESSAY_MD}（AI 只读 {ESSAY_MD}）")
    return 0


def cmd_essay_read(a) -> int:
    out = Path(a.out)
    files = collect_files(a.paths, out)
    parts, skipped, plan, asks, ocr_idx = [], [], [], [], []
    for fi, f in enumerate(files, 1):
        ext, shown = f.suffix.lower(), f"第 {fi} 个文件"
        if ext in NO_EXT:
            skipped.append((shown, NO_EXT[ext]))
        elif ext in IMG_EXT:
            plan.append({"src": f, "page": 0, "key": f"essay:{file_md5(f)}:0", "fi": fi, "shown": shown})
        elif ext == ".pdf":
            import pypdfium2 as pdfium
            try:
                doc = pdfium.PdfDocument(str(f))
            except Exception:  # noqa: BLE001
                skipped.append((shown, "PDF 打不开（可能有密码或文件损坏）"))
                continue
            md5 = file_md5(f)
            try:
                for i in range(len(doc)):
                    pg = doc[i]
                    tp = pg.get_textpage()
                    t = tp.get_text_range() or ""
                    tp.close()
                    pg.close()
                    if _meaningful(t) >= 20:
                        parts.append((fi, i + 1, t.replace("\r\n", "\n").replace("\r", "\n").strip()))
                    else:
                        plan.append({"src": f, "page": i, "key": f"essay:{md5}:{i}", "fi": fi, "shown": f"{shown}第 {i + 1} 页"})
            finally:
                doc.close()
        elif ext in TEXT_EXT:
            try:
                doc = zp.read_doc(f)
            except Exception as e:  # noqa: BLE001
                skipped.append((shown, str(e) if isinstance(e, zp.Unsupported) else f"打不开（{type(e).__name__}）"))
                continue
            parts.append((fi, 0, "\n".join(u.text for u in doc.units if not u.marks_only).strip()))
        else:
            skipped.append((shown, "不认识的文件类型（支持照片、PDF、Word、txt）"))
    done, failed, state = run_ocr(plan, out, a.confirm, a.no_ocr, ESSAY_OCR)
    if state == "stop":
        return 4
    for p in plan:
        r = done.get(p["key"])
        if r is None:
            continue
        body = str(r.get("作文") or "").strip() if isinstance(r, dict) and not r.get("不是作文") else ""
        if len(essay_words(body)) < 5:
            skipped.append((p["shown"], "识别后看不像英语作文"))
            continue
        parts.append((p["fi"], p["page"] + 1 if p["src"].suffix.lower() == ".pdf" else 0, body))
        ocr_idx.append(p["shown"])
        req = str(r.get("题目要求") or "").strip()
        if req and req not in asks:
            asks.append(req)
        for x in r.get("看不清") or []:
            if str(x).strip():
                asks.append(f"〔看不清〕{p['shown']}：{str(x).strip()}")
    for p, why in failed:
        skipped.append((p["shown"], why))
    parts = [x for x in parts if x[2]]
    if not parts:
        for s, why in skipped:
            print(f"  ✗ {s}：{why}")
        if failed and any("识别失败" in w for _, w in failed):
            return 3
        raise UserError("没读出作文（原因见上）")
    text = "\n\n".join(x[2] for x in sorted(parts, key=lambda x: (x[0], x[1])))
    out.mkdir(parents=True, exist_ok=True)
    (out / ESSAY_TXT).write_text(text + "\n", encoding="utf-8")
    reqs = [x for x in asks if not x.startswith("〔看不清〕")]
    unclear = [x[len("〔看不清〕"):] for x in asks if x.startswith("〔看不清〕")]
    n = len(essay_words(text))
    md = ["# 作文识别结果", "",
          "本文件由 exam_tool.py 生成：照片和扫描页交给识别服务照抄（错的也照抄），Word、PDF 的文字在本机读。"
          "识别可能有错字，[?] 是看不清的词。", "",
          f"- 读了 {len(files)} 个文件，其中 {len(ocr_idx)} 张照片或扫描页是识别的",
          f"- 原文 {n} 词（不含标点）；全文在 {ESSAY_TXT}"]
    if reqs:
        md += ["", "## 照片上印着的题目要求", ""] + reqs
    if unclear:
        md += ["", "## 看不清的地方", ""] + [f"- {x}" for x in unclear]
    if skipped:
        md += ["", "## 没读的", ""] + [f"- {s}：{why}" for s, why in skipped]
    md += ["", "## 原文", "", text, ""]
    (out / ESSAY_READ).write_text("\n".join(md), encoding="utf-8")
    print(f"作文 {n} 词" + (f"，有 {len(unclear)} 处看不清" if unclear else "") + (f"；{len(skipped)} 个没读，原因在 {ESSAY_READ} 里" if skipped else "")
          + f"。写到 {out / ESSAY_TXT}、{out / ESSAY_READ}")
    if failed and any("识别失败" in w for _, w in failed):
        return 3
    return 2 if skipped else 0


# ================================================================ doctor、入口


def cmd_doctor(_a) -> int:
    import platform
    import urllib.error
    import urllib.request
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for mod, why in (("openpyxl", "学习计划表"), ("docx", "错题本、练习卷 Word"), ("matplotlib", "公式转图片"),
                     ("pypdfium2", "读 PDF 里的文字"), ("PIL", "照片转正、压缩"),
                     ("xlrd", "读 .xls 职位表")):
        try:
            m = __import__(mod)
            print(f"  ✓ {mod} {getattr(m, '__version__', '')}（{why}）")
        except ImportError:
            ok = False
            print(f"  ✗ 缺 {mod}（{why}）：重新运行一次 <运行> 会自动安装 requirements.txt 里的包")
    key = zy_spend.resolve_key()
    if not key:
        print("  ⚠ 没找到模型服务的密钥：计划、错题本、练习卷照常用，照片和扫描件识别不了（设置环境变量 ZHIYAN_API_KEY）")
    else:
        print(f"  ✓ 找到密钥（来自 {zy_spend.KEY_FROM}）")
        req = urllib.request.Request(zy_spend.BASE_URL + "/models",
                                     headers={"Authorization": f"Bearer {key}", "User-Agent": zy_spend.UA})
        try:
            with urllib.request.urlopen(req, timeout=20) as resp:
                ids = {m.get("id") for m in (json.loads(resp.read().decode("utf-8")).get("data") or [])}
            print(f"  ✓ 可以用识别模型 {MODEL}" if MODEL in ids else f"  ✗ 这个密钥用不了识别模型 {MODEL}，照片和扫描件识别不了")
        except urllib.error.HTTPError as e:
            print("  ✗ 密钥无效（401）" if e.code == 401 else f"  ⚠ 查模型时服务返回 HTTP {e.code}，识别时再看")
        except Exception as e:  # noqa: BLE001
            print(f"  ⚠ 连不上模型服务（{type(e).__name__}），请检查网络")
        print("  检查密钥只查询可用模型，不扣费。")
    print("全部就绪" if ok else "有缺的，见上面的 ✗")
    return 0 if ok else 1


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(description="考试备考", formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("plan", help="排学习计划")
    p.add_argument("--json", required=True, help="备考.json")
    p.add_argument("--out", default="备考")
    p.add_argument("--at", help="日历里每天几点开始（例如 19:30）；不写就每天一个全天日程")
    p.add_argument("--weekend-at", help="周六、周日几点开始（例如 09:00）；不写就和 --at 一样")
    p.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("replan", help="按完成情况从今天起重排")
    p.add_argument("--json", required=True, help="备考.json（可以改过）")
    p.add_argument("--done", required=True, help="打过完成标记的 学习计划.xlsx")
    p.add_argument("--book", default=str(Path("错题") / BOOK), help="错题本，错题多的章节多排一些")
    p.add_argument("--out", default="备考")
    p.add_argument("--at")
    p.add_argument("--weekend-at")
    p.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("wrong", help="错题：读、记、重做")
    ws = p.add_subparsers(dest="wcmd", required=True)
    q = ws.add_parser("read", help="读错题文件，打码后写 错题素材.md")
    q.add_argument("paths", nargs="+")
    q.add_argument("--out", default="错题")
    q.add_argument("--names", help="要换成代号的名字，逗号分隔（例如自己的名字）")
    q.add_argument("--confirm", action="store_true", help="识别费用超过 ¥10 或余额不够时，用户同意后加这个")
    q.add_argument("--no-ocr", action="store_true", help="照片和扫描页不识别")
    q = ws.add_parser("add", help="记进错题本，出同类题")
    q.add_argument("json")
    q.add_argument("--book", default=str(Path("错题") / BOOK))
    q.add_argument("--plan", help="备考.json：核对科目、章节和计划一致")
    q.add_argument("--today", help=argparse.SUPPRESS)
    q = ws.add_parser("review", help="今天该重做的错题")
    q.add_argument("--book", default=str(Path("错题") / BOOK))
    q.add_argument("--date")
    q.add_argument("--today", help=argparse.SUPPRESS)
    q = ws.add_parser("mark", help="记下重做结果")
    q.add_argument("--id", required=True)
    q.add_argument("--result", required=True, help="对 或 错")
    q.add_argument("--book", default=str(Path("错题") / BOOK))
    q.add_argument("--date")
    q.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("quiz", help="章节练习卷")
    qs = p.add_subparsers(dest="qcmd", required=True)
    q = qs.add_parser("build", help="练习.json → 练习卷和答案")
    q.add_argument("json")
    q.add_argument("--out", default="练习")
    p = sub.add_parser("essay", help="考研英语作文批改")
    es = p.add_subparsers(dest="ecmd", required=True)
    q = es.add_parser("read", help="作文照片照抄成 作文原文.txt")
    q.add_argument("paths", nargs="+")
    q.add_argument("--out", default="作文")
    q.add_argument("--confirm", action="store_true", help="识别费用超过 ¥10 或余额不够时，用户同意后加这个")
    q.add_argument("--no-ocr", action="store_true", help="照片和扫描页不识别")
    q = es.add_parser("build", help="批改.json → 作文批改.docx、批改说明.md")
    q.add_argument("json")
    q.add_argument("--text", required=True, help="作文原文.txt")
    q.add_argument("--paper", required=True, help="英语一 或 英语二")
    q.add_argument("--kind", required=True, help="大作文 或 小作文")
    q.add_argument("--out", default="作文")
    p = sub.add_parser("posts", help="考公职位表筛岗")
    ps = p.add_subparsers(dest="pcmd", required=True)
    q = ps.add_parser("screen", help="职位表 + 考生条件 → 可以报、要核对、不能报")
    q.add_argument("paths", nargs="+", help="招考公告附的职位表（.xls、.xlsx、.csv），可以几个")
    q.add_argument("--me", required=True, help="考生条件.json")
    q.add_argument("--out", default="筛岗")
    q = ps.add_parser("note", help="专业意见.json → 加进 筛岗结果.xlsx")
    q.add_argument("json")
    q.add_argument("--out", default="筛岗")
    sub.add_parser("doctor")
    a = ap.parse_args(argv)
    try:
        if a.cmd == "wrong":
            return {"read": cmd_wrong_read, "add": cmd_wrong_add, "review": cmd_wrong_review, "mark": cmd_wrong_mark}[a.wcmd](a)
        if a.cmd == "quiz":
            return cmd_quiz_build(a)
        if a.cmd == "essay":
            return {"read": cmd_essay_read, "build": cmd_essay_build}[a.ecmd](a)
        if a.cmd == "posts":
            import gk_posts
            try:
                if a.pcmd == "screen":
                    return gk_posts.cmd_screen(a.paths, a.me, a.out)
                o = Path(a.out).expanduser()
                return gk_posts.cmd_note(str(o / gk_posts.RESULT_XLSX), str(o / gk_posts.MAJORS_JSON), a.json, a.out)
            except gk_posts.PostError as e:
                raise UserError(str(e)) from e
        return {"plan": cmd_plan, "replan": cmd_replan, "doctor": cmd_doctor}[a.cmd](a)
    except UserError as e:
        print(f"✗ {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
