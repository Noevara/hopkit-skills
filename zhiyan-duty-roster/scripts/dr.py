"""值班排班表：读人员表（姓名、部门、可值班类型、不可值班日期、每月上限）和规则（起止日期、班次、每班几人、
节假日、两次值班最少间隔天数），按公平轮转排班：每人总班次、节假日班、夜班尽量一样多，避开不可值班日期、
守住间隔和每月上限；排不下的位置标「缺」并写清原因。出《排班表.xlsx》（日历、排班明细、每人统计、空缺、
换班记录）和每人一份 .ics；swap 读换班申请，逐条校验后更新排班并记录。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import zlib
import io
import re
import sys
import time
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

HEAD_FILL = "DCE6F1"
WARN_FILL = "FFF2CC"
HOLI_FILL = "FCE4E4"
REST_FILL = "F2F2F2"
BAD_FILL = "FFC7CE"
EXCEL_EPOCH = datetime(1899, 12, 30)
FW = str.maketrans("０１２３４５６７８９．／－：　～", "0123456789./-: ~")
WEEK = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")
MAX_DAYS = 400
W_TOTAL, W_NIGHT, W_HOLI, W_WEEKEND = 6, 3, 3, 1     # 公平目标里各项的权重

ALIASES = {
    "name": ("姓名", "名字", "人员", "值班人", "员工姓名"),
    "dept": ("部门", "科室", "所属部门", "单位", "班组"),
    "types": ("可值班类型", "可值班次", "可值班种", "可值班", "可排班次", "班次类型", "班次"),
    "off": ("不可值班日期", "不可值班", "避让日期", "不能值班日期", "请假日期", "不排日期", "回避日期"),
    "cap": ("每月上限", "每月最多", "月上限", "上限", "每月最多班次"),
}
FIELD_CN = {"name": "姓名", "dept": "部门", "types": "可值班类型", "off": "不可值班日期", "cap": "每月上限"}
FIELD_ORDER = ["name", "dept", "types", "off", "cap"]

RULE_KEYS = {
    "start": ("开始日期", "起始日期", "开始", "排班开始", "起始"),
    "end": ("结束日期", "截止日期", "结束", "排班结束", "截止"),
    "shifts": ("班次", "班次设置", "班次时间"),
    "per": ("每班人数", "每班几人", "人数", "每班"),
    "holidays": ("节假日", "节假日日期", "法定节假日", "假日"),
    "gap": ("最少间隔天数", "间隔天数", "最少间隔", "间隔"),
}
ALL_WORDS = ("全部", "都可以", "都行", "不限", "所有", "全")

SWAP_ALIASES = {
    "who": ("申请人", "换出人", "原值班人", "原值班", "本人"),
    "date": ("原日期", "申请日期", "值班日期", "原值班日期", "日期"),
    "shift": ("原班次", "班次"),
    "to": ("接班人", "替班人", "换入人", "对方", "顶班人", "对换人"),
    "date2": ("对方日期", "换回日期", "对方值班日期"),
    "shift2": ("对方班次", "换回班次"),
    "why": ("原因", "事由", "说明", "备注"),
}


# ---------- 小工具 ----------

def sval(v):
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def norm(s):
    t = str(s or "").replace("\n", "").replace("\r", "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t).lower().replace("*", "").replace("＊", "")


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def wd(d):
    return WEEK[d.weekday()]


def ds(d):
    return d.strftime("%Y-%m-%d")


def md(d):
    return f"{d.month}-{d.day:02d}"


def parse_date(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        f = float(v)
        if 20000 <= f <= 80000:
            return (EXCEL_EPOCH + timedelta(days=f)).date()
        if 19000101 <= int(f) <= 20991231:
            s = str(int(f))
            try:
                return date(int(s[:4]), int(s[4:6]), int(s[6:]))
            except ValueError:
                return None
        return None
    s = str(v).strip().translate(FW).split("T")[0].split(" ")[0]
    m = re.fullmatch(r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?", s) or re.fullmatch(r"(\d{4})(\d{2})(\d{2})", s)
    if not m:
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def parse_dates(v):
    """不可值班日期 / 节假日：一格里写多个，逗号顿号分号空格隔开；范围写 2027-01-10~2027-01-12 或 至。
    返回 (日期集合, 认不出的片段)。"""
    if v is None:
        return set(), []
    if isinstance(v, (datetime, date)) or isinstance(v, (int, float)) and not isinstance(v, bool):
        d = parse_date(v)
        return ({d}, []) if d else (set(), [sval(v)])
    out, bad = set(), []
    text = str(v).translate(FW)
    text = re.sub(r"\s*(至|到|~|—|－－|--)\s*", "~", text)
    for part in re.split(r"[,，、;；\s]+", text):
        part = part.strip()
        if not part:
            continue
        if "~" in part:
            a, _, b = part.partition("~")
            da, db = parse_date(a), parse_date(b)
            if da and not db and re.fullmatch(r"\d{1,2}[-/.月]\d{1,2}日?", b.strip()):
                m = re.match(r"(\d{1,2})[-/.月](\d{1,2})", b)
                try:
                    db = date(da.year, int(m.group(1)), int(m.group(2)))
                except ValueError:
                    db = None
            if da and not db and re.fullmatch(r"\d{1,2}日?", b.strip()):
                try:
                    db = date(da.year, da.month, int(re.match(r"\d+", b).group()))
                except ValueError:
                    db = None
            if not da or not db or db < da or (db - da).days > MAX_DAYS:
                bad.append(part)
                continue
            d = da
            while d <= db:
                out.add(d)
                d += timedelta(days=1)
        else:
            d = parse_date(part)
            if d:
                out.add(d)
            else:
                bad.append(part)
    return out, bad


def parse_hm(s):
    m = re.fullmatch(r"(\d{1,2})[:：](\d{2})", s.strip())
    if not m or int(m.group(1)) > 24 or int(m.group(2)) > 59:
        return None
    return int(m.group(1)), int(m.group(2))


def parse_shifts(text):
    """「白班 08:00-18:00；夜班 18:00-08:00」或「白班、夜班」。返回 [{name, start, end}]，时间可为 None。"""
    out = []
    for part in re.split(r"[,，、;；\n]+", str(text or "").translate(FW)):
        part = part.strip()
        if not part:
            continue
        m = re.match(r"^(.+?)[\s(（]*(\d{1,2}[:：]\d{2})\s*[-~至到]\s*(?:次日)?(\d{1,2}[:：]\d{2})[)）]?$", part)
        if m:
            nm, a, b = m.group(1).strip(), parse_hm(m.group(2)), parse_hm(m.group(3))
            if not a or not b:
                raise hk.UserError(f"班次「{part}」的时间认不出，写成 白班 08:00-18:00")
            out.append({"name": nm, "start": a, "end": b})
        else:
            out.append({"name": re.sub(r"[\s(（].*$", "", part), "start": None, "end": None})
    names = [s["name"] for s in out]
    if len(set(names)) != len(names):
        raise hk.UserError("班次名字重复了：" + "、".join(names))
    for s in out:
        if s["start"] is None:
            if "夜" in s["name"]:
                s["start"], s["end"] = (18, 0), (8, 0)
            elif "白" in s["name"] or "日" in s["name"]:
                s["start"], s["end"] = (8, 0), (18, 0)
    return out


def is_night(name):
    return "夜" in name or "晚" in name


def parse_per(text, shifts):
    t = sval(text).translate(FW)
    if not t:
        return {s["name"]: 1 for s in shifts}
    if re.fullmatch(r"\d+", t):
        return {s["name"]: int(t) for s in shifts}
    out = {s["name"]: 1 for s in shifts}
    for part in re.split(r"[,，、;；\n]+", t):
        m = re.fullmatch(r"\s*(.+?)[\s:：=]*(\d+)\s*人?\s*", part)
        if not m:
            raise hk.UserError(f"每班人数「{part}」认不出，写成 2 或 白班 2；夜班 1")
        nm = m.group(1).strip()
        if nm not in out:
            raise hk.UserError(f"每班人数里的「{nm}」不是规则里的班次（班次有：{'、'.join(out)}）")
        out[nm] = int(m.group(2))
    return out


# ---------- 读表 ----------

def read_book(f):
    if f.suffix.lower() == ".csv":
        return {f.stem: [list(r) for r in csv.reader(io.StringIO(hk.read_text(f)))]}
    if f.suffix.lower() not in (".xlsx", ".xlsm"):
        raise hk.UserError(f"{f.name} 不是 .xlsx / .xlsm / .csv")
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}")
    out = {nm: [list(r) for r in wb[nm].iter_rows(values_only=True)] for nm in wb.sheetnames}
    wb.close()
    return out


def match_headers(cells, aliases, order):
    found, used = {}, set()
    for j, raw in enumerate(cells):
        h = norm(raw)
        if not h:
            continue
        best, bs = None, (0, 0)
        for f in order:
            if f in found:
                continue
            for a in aliases[f]:
                a = norm(a)
                sc = 3 if h == a else 2 if len(a) >= 2 and h.startswith(a) else 1 if len(a) >= 2 and a in h else 0
                if sc and (sc, len(a)) > bs:
                    best, bs = f, (sc, len(a))
        if best and j not in used:
            found[best] = j
            used.add(j)
    return found


def find_table(book, aliases, order, must, prefer=None):
    best = None
    for nm, rows in book.items():
        for i, r in enumerate(rows[:10]):
            cols = match_headers(r, aliases, order)
            if not set(must) <= set(cols):
                continue
            sc = len(cols) + (2 if prefer and prefer in nm else 0)
            if best is None or sc > best[0]:
                best = (sc, nm, rows, i, cols)
    return best


def find_rules(book):
    """规则表：两列「项目 | 值」。返回 {key: (原值, 行号, 表名)}。"""
    out = {}
    names = sorted(book, key=lambda n: (0 if "规则" in n else 1))
    for nm in names:
        for i, r in enumerate(book[nm]):
            if len(r) < 2:
                continue
            k = norm(r[0])
            if not k:
                continue
            for key, al in RULE_KEYS.items():
                if key in out:
                    continue
                if any(k == norm(a) for a in al):
                    out[key] = (r[1], i + 1, nm)
                    break
        if {"start", "end"} <= set(out):
            break
    return out


def people_from_rows(rows, hrow, cols, sheet):
    ps = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue

        def g(k):
            j = cols.get(k)
            return r[j] if j is not None and j < len(r) else None
        name = re.sub(r"[\s　]+", "", sval(g("name")))
        off, bad_off = parse_dates(g("off"))
        raw_types = sval(g("types"))
        cap_raw = sval(g("cap"))
        cap = None
        if cap_raw:
            try:
                cap = int(float(cap_raw.replace("次", "").replace("班", "")))
            except ValueError:
                cap = "bad"
        ps.append({"row": i + 1, "sheet": sheet, "name": name, "dept": sval(g("dept")), "types_raw": raw_types,
                   "off": off, "off_raw": sval(g("off")), "bad_off": bad_off, "cap": cap, "cap_raw": cap_raw})
    return ps


def resolve_types(p, shift_names):
    t = p["types_raw"]
    if not t or any(w == t.strip() for w in ALL_WORDS):
        return set(shift_names), []
    got, bad = set(), []
    for part in re.split(r"[,，、;；/\s]+", t):
        part = part.strip()
        if not part:
            continue
        if part in shift_names:
            got.add(part)
        elif part in ALL_WORDS:
            got |= set(shift_names)
        else:
            hit = [s for s in shift_names if part in s or s in part]
            if len(hit) == 1:
                got.add(hit[0])
            else:
                bad.append(part)
    return got, bad


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    book = read_book(f)
    if getattr(a, "rules", None):
        rb = read_book(hk.need_file(a.rules, ".xlsx", ".xlsm", ".csv"))
        rules = find_rules(rb)
    else:
        rules = find_rules(book)
    t = find_table(book, ALIASES, FIELD_ORDER, ["name"], prefer="人员")
    if t is None:
        raise hk.UserError(f"{f.name} 里没认出人员表：要有一张表第一行写 姓名、部门、可值班类型、不可值班日期、每月上限。"
                           "没有示例可以先跑 sample。")
    _, sheet, rows, hrow, cols = t
    people = people_from_rows(rows, hrow, cols, sheet)

    def rule(key, cli):
        if cli not in (None, ""):
            return cli, "命令行"
        if key in rules:
            v, row, nm = rules[key]
            return v, f"「{nm}」第 {row} 行"
        return None, ""

    v, src = rule("start", getattr(a, "start", None))
    start = parse_date(v)
    if not start:
        raise hk.UserError("没有开始日期（或认不出）：在「规则」表写一行 开始日期 | 2027-01-01，或加 --start 2027-01-01")
    v, src = rule("end", getattr(a, "end", None))
    end = parse_date(v)
    if not end:
        raise hk.UserError("没有结束日期（或认不出）：在「规则」表写一行 结束日期 | 2027-01-31，或加 --end 2027-01-31")
    if end < start:
        raise hk.UserError(f"结束日期 {end} 早于开始日期 {start}")
    if (end - start).days > MAX_DAYS:
        raise hk.UserError(f"一次最多排 {MAX_DAYS} 天，分段排")
    v, _ = rule("shifts", getattr(a, "shifts", None))
    shifts = parse_shifts(v or "白班 08:00-18:00；夜班 18:00-08:00")
    if not shifts:
        raise hk.UserError("班次是空的，规则里写 班次 | 白班 08:00-18:00；夜班 18:00-08:00")
    v, _ = rule("per", getattr(a, "per", None))
    per = parse_per(v, shifts)
    v, hsrc = rule("holidays", getattr(a, "holidays", None))
    holidays, bad_h = parse_dates(v)
    v, _ = rule("gap", getattr(a, "gap", None))
    try:
        gap = int(float(sval(v))) if sval(v) else 1
    except ValueError:
        raise hk.UserError(f"最少间隔天数「{sval(v)}」不是数字，写 3（表示两次值班日期至少差 3 天）")
    gap = max(gap, 1)
    names = [s["name"] for s in shifts]
    for p in people:
        p["types"], p["bad_types"] = resolve_types(p, names)
    cfg = {"src": f.name, "sheet": sheet, "hrow": hrow, "cols": cols, "start": start, "end": end,
           "shifts": shifts, "per": per, "holidays": holidays, "bad_h": bad_h, "gap": gap,
           "rules_found": sorted(rules)}
    return cfg, people


# ---------- 检查 ----------

def check_issues(cfg, people):
    out = []      # (级别, 位置, 对象, 问题, 怎么改)
    start, end, names = cfg["start"], cfg["end"], [s["name"] for s in cfg["shifts"]]
    seen = {}
    for p in people:
        where = f"第 {p['row']} 行"
        if not p["name"]:
            out.append(("✘", where, "（空）", "姓名空着", "补上姓名或删掉这一行"))
            continue
        seen.setdefault(p["name"], []).append(p)
        for b in p["bad_off"]:
            out.append(("✘", where, p["name"], f"不可值班日期「{b}」认不出",
                        "写成 2027-01-10，多个用顿号隔开，连续几天写 2027-01-10~2027-01-12"))
        outside = sorted(d for d in p["off"] if d < start or d > end)
        if outside and p["off"]:
            out.append(("⚠", where, p["name"], f"不可值班日期有 {len(outside)} 天不在排班范围内（如 {ds(outside[0])}）",
                        "核对年份和月份有没有写错；确实不在范围内可以不管"))
        for b in p["bad_types"]:
            out.append(("✘", where, p["name"], f"可值班类型「{b}」不是规则里的班次（{'、'.join(names)}）",
                        "改成规则里的班次名，或写「全部」"))
        if p["types_raw"] and not p["types"]:
            out.append(("✘", where, p["name"], "可值班类型一个都没认出，这个人排不上", "改成规则里的班次名"))
        if p["cap"] == "bad":
            out.append(("✘", where, p["name"], f"每月上限「{p['cap_raw']}」不是数字", "写一个整数，如 6；不限就留空"))
        elif p["cap"] is not None and p["cap"] <= 0:
            out.append(("⚠", where, p["name"], "每月上限是 0，这个人不会被排", "确认是不是本月不参加值班"))
        ndays = (end - start).days + 1
        inr = [d for d in p["off"] if start <= d <= end]
        if inr and len(inr) >= ndays:
            out.append(("⚠", where, p["name"], "整个排班期都不可值班", "确认是不是不参加这次排班"))
    for n, ps in seen.items():
        if len(ps) > 1:
            depts = {p["dept"] for p in ps}
            how = "部门也一样，多半是重复行，删掉一行" if len(depts) == 1 else "是两个人的话名字后面加区分（如 张伟A / 张伟（财务））"
            out.append(("✘", "第 " + "、".join(str(p["row"]) for p in ps) + " 行", n, "重名", how))
    for b in cfg["bad_h"]:
        out.append(("✘", "规则", "节假日", f"「{b}」认不出", "写成 2027-01-01，多个用顿号隔开，连续写 2027-02-10~2027-02-16"))
    outside = sorted(d for d in cfg["holidays"] if d < start or d > end)
    if outside:
        out.append(("⚠", "规则", "节假日", f"{len(outside)} 个节假日不在 {ds(start)}~{ds(end)} 内："
                    + "、".join(ds(d) for d in outside[:5]) + ("…" if len(outside) > 5 else ""),
                    "核对年份，或者把排班范围放宽；不在范围内的节假日不起作用"))
    # 人数够不够
    valid = [p for p in people if p["name"] and p["types"] and p["cap"] != "bad" and (p["cap"] is None or p["cap"] > 0)]
    uniq = {p["name"]: p for p in valid}
    ndays = (end - start).days + 1
    daily_need = sum(cfg["per"].values())
    gap = cfg["gap"]
    for s in cfg["shifts"]:
        nm = s["name"]
        can = [p for p in uniq.values() if nm in p["types"]]
        need = cfg["per"][nm]
        if len(can) < need:
            out.append(("✘", "规则", nm, f"每班要 {need} 人，能值{nm}的只有 {len(can)} 人", "加人，或者把每班人数调小"))
    if len(uniq) < daily_need:
        out.append(("✘", "规则", "每天", f"每天要 {daily_need} 人（同一人一天只排一个班），人员只有 {len(uniq)} 个",
                    "加人，或者减少班次/每班人数"))
    # 间隔和上限下每人最多能值多少
    cap_total = 0
    for p in uniq.values():
        most = (ndays - 1) // gap + 1
        if p["cap"] is not None:
            months = month_count(cfg["start"], cfg["end"])
            most = min(most, p["cap"] * months)
        cap_total += most
    slots = daily_need * ndays
    if cap_total < slots:
        out.append(("✘", "规则", "总量", f"共 {slots} 个班位，按间隔 {gap} 天和每月上限，所有人最多能值 {cap_total} 个",
                    f"加人、把间隔改小（现在 {gap} 天）、或者放宽每月上限；不改的话会有约 {slots - cap_total} 个空缺"))
    # 逐天：不可值班日期让当天人手不够（按班位做人-班匹配；本来就不够的不重复报）
    def fill(cands):
        need = [nm for nm in cfg["per"] for _ in range(cfg["per"][nm])]
        used, placed = set(), 0
        for sh in sorted(need, key=lambda x: sum(1 for p in cands if x in p["types"])):
            for p in sorted(cands, key=lambda p: len(p["types"])):
                if p["name"] not in used and sh in p["types"]:
                    used.add(p["name"])
                    placed += 1
                    break
        return placed
    base = fill(list(uniq.values()))
    short = []
    d = start
    while d <= end:
        cands = [p for p in uniq.values() if d not in p["off"]]
        got = fill(cands)
        if got < base:
            who = [p["name"] for p in uniq.values() if d in p["off"]]
            short.append(f"{md(d)} 少 {base - got} 人（{'、'.join(who[:5])}{'等' if len(who) > 5 else ''} 不可值班）")
        d += timedelta(days=1)
    if short:
        out.append(("✘", "人员", "不可值班冲突", f"{len(short)} 天因为不可值班日期排不满：" + "；".join(short[:6])
                    + ("…" if len(short) > 6 else ""), "调整这几天的不可值班日期，或临时加人"))
    order = {"✘": 0, "⚠": 1}
    return sorted(out, key=lambda x: order[x[0]])


def month_count(a, b):
    return (b.year - a.year) * 12 + b.month - a.month + 1


# ---------- 排班 ----------

class Roster:
    def __init__(self, cfg, people):
        self.cfg = cfg
        self.gap = cfg["gap"]
        self.people = {}
        for p in people:
            if p["name"] and p["name"] not in self.people and p["types"] and p["cap"] != "bad":
                self.people[p["name"]] = p
        self.order = list(self.people)
        self.slots = []
        d = cfg["start"]
        while d <= cfg["end"]:
            for s in cfg["shifts"]:
                for k in range(cfg["per"][s["name"]]):
                    self.slots.append({"i": len(self.slots), "date": d, "shift": s["name"], "pos": k + 1,
                                       "night": is_night(s["name"]), "holi": d in cfg["holidays"],
                                       "weekend": d.weekday() >= 5, "who": None, "why": ""})
            d += timedelta(days=1)
        self.mine = {n: set() for n in self.people}
        self.cnt = {n: {"total": 0, "night": 0, "holi": 0, "weekend": 0} for n in self.people}

    # 约束
    def blockers(self, name, s, ignore=()):
        """返回挡住 name 值 s 的原因（空列表 = 能排）。"""
        p = self.people[name]
        why = []
        if s["shift"] not in p["types"]:
            return ["不能值" + s["shift"]]
        if s["date"] in p["off"]:
            return ["当天不可值班"]
        same_m = 0
        for t in self.mine[name]:
            if t == s["i"] or t in ignore:
                continue
            o = self.slots[t]
            diff = abs((o["date"] - s["date"]).days)
            if diff == 0:
                return [f"当天已排{o['shift']}"]
            if diff < self.gap:
                why.append(f"间隔不够（{md(o['date'])} 有班）")
            if o["date"].year == s["date"].year and o["date"].month == s["date"].month:
                same_m += 1
        if p["cap"] is not None and same_m >= p["cap"]:
            why.append(f"本月已满 {p['cap']} 次")
        return why

    def ok(self, name, s, ignore=()):
        return not self.blockers(name, s, ignore)

    def _bump(self, name, s, k):
        c = self.cnt[name]
        c["total"] += k
        c["night"] += k * s["night"]
        c["holi"] += k * s["holi"]
        c["weekend"] += k * s["weekend"]

    def put(self, s, name):
        if s["who"]:
            self.mine[s["who"]].discard(s["i"])
            self._bump(s["who"], s, -1)
        s["who"] = name
        if name:
            self.mine[name].add(s["i"])
            self._bump(name, s, 1)

    # 统计
    def counts(self, name):
        return dict(self.cnt[name])

    def cost_of(self, c):
        return W_TOTAL * c["total"] ** 2 + W_NIGHT * c["night"] ** 2 + W_HOLI * c["holi"] ** 2 \
            + W_WEEKEND * c["weekend"] ** 2

    def last_date(self, name):
        return max((self.slots[t]["date"] for t in self.mine[name]), default=date.min)

    # 贪心
    def greedy(self):
        for s in self.slots:
            if s["who"]:
                continue
            cands = [n for n in self.order if self.ok(n, s)]
            if not cands:
                continue

            def key(n):
                c = self.counts(n)
                return (c["total"], c["holi"] if s["holi"] else 0, c["night"] if s["night"] else 0,
                        c["weekend"] if s["weekend"] else 0, self.last_date(n), self.order.index(n))
            self.put(s, min(cands, key=key))

    def fill_gaps(self):
        """空着的位置：直接找人；不行就找一个人让出冲突的那一班，由第三个人接。"""
        changed = True
        rounds = 0
        while changed and rounds < 5:
            changed, rounds = False, rounds + 1
            for s in self.slots:
                if s["who"]:
                    continue
                cands = [n for n in self.order if self.ok(n, s)]
                if cands:
                    self.put(s, min(cands, key=lambda n: self.counts(n)["total"]))
                    changed = True
                    continue
                done = False
                for n in sorted(self.order, key=lambda x: self.counts(x)["total"]):
                    p = self.people[n]
                    if s["shift"] not in p["types"] or s["date"] in p["off"]:
                        continue
                    for t in list(self.mine[n]):
                        if not self.ok(n, s, ignore={t}):
                            continue
                        o = self.slots[t]
                        for m in self.order:
                            if m == n:
                                continue
                            if self.ok(m, o):
                                self.put(o, m)
                                self.put(s, n)
                                done = changed = True
                                break
                        if done:
                            break
                    if done:
                        break

    def balance(self, max_pass=30):
        """局部搜索：把一个班转给别人、或两个人互换两个班，只要总体更均衡就换。最多算 30 秒。"""
        t0 = time.time()
        for _ in range(max_pass):
            if time.time() - t0 > 30:
                break
            improved = False
            # 转移
            for s in self.slots:
                a = s["who"]
                if not a:
                    continue
                ca = self.counts(a)
                for b in self.order:
                    if b == a or not self.ok(b, s):
                        continue
                    cb = self.counts(b)
                    if cb["total"] >= ca["total"]:
                        continue
                    na, nb = dict(ca), dict(cb)
                    for k, v in (("total", 1), ("night", s["night"]), ("holi", s["holi"]),
                                 ("weekend", s["weekend"])):
                        na[k] -= v
                        nb[k] += v
                    if self.cost_of(na) + self.cost_of(nb) < self.cost_of(ca) + self.cost_of(cb):
                        self.put(s, b)
                        improved = True
                        break
            # 互换
            kinds = {}
            for s in self.slots:
                if s["who"]:
                    kinds.setdefault((s["night"], s["holi"], s["weekend"]), []).append(s)
            keys = list(kinds)
            for i, k1 in enumerate(keys):
                for k2 in keys[i + 1:]:
                    if time.time() - t0 > 30:
                        break
                    for s in kinds[k1]:
                        for t in kinds[k2]:
                            a, b = s["who"], t["who"]
                            if not a or not b or a == b:
                                continue
                            ca, cb = self.counts(a), self.counts(b)
                            na, nb = dict(ca), dict(cb)
                            for kk, v in (("night", t["night"] - s["night"]), ("holi", t["holi"] - s["holi"]),
                                          ("weekend", t["weekend"] - s["weekend"])):
                                na[kk] += v
                                nb[kk] -= v
                            if self.cost_of(na) + self.cost_of(nb) >= self.cost_of(ca) + self.cost_of(cb):
                                continue
                            if not (self.ok(a, t, ignore={s["i"]}) and self.ok(b, s, ignore={t["i"]})):
                                continue
                            self.put(s, None)
                            self.put(t, None)
                            self.put(s, b)
                            self.put(t, a)
                            improved = True
            if not improved:
                break

    def explain(self, s):
        can_type = [n for n in self.order if s["shift"] in self.people[n]["types"]]
        if not can_type:
            return f"没有人能值{s['shift']}（人员表「可值班类型」里都没写）"
        groups = {}
        for n in can_type:
            b = self.blockers(n, s)
            key = b[0] if b else "可排"
            key = re.sub(r"（.*?）", "", key)
            key = re.sub(r"\d+ 次", "上限", key)
            groups.setdefault(key, []).append(n)
        parts = [f"{k}：{'、'.join(v[:6])}{'等' if len(v) > 6 else ''}" for k, v in groups.items()]
        return f"能值{s['shift']}的 {len(can_type)} 人都排不上——" + "；".join(parts)

    def finish(self):
        for s in self.slots:
            s["why"] = "" if s["who"] else self.explain(s)

    def run(self):
        self.greedy()
        self.fill_gaps()
        self.balance()
        self.fill_gaps()
        self.finish()


# ---------- 输出 ----------

def stats_rows(r):
    rows = []
    for n in r.order:
        p = r.people[n]
        c = r.counts(n)
        bys = {s["name"]: 0 for s in r.cfg["shifts"]}
        dates = []
        for t in sorted(r.mine[n], key=lambda i: (r.slots[i]["date"], i)):
            s = r.slots[t]
            bys[s["shift"]] += 1
            dates.append(f"{md(s['date'])}{s['shift'][:1]}")
        off_in = sum(1 for d in p["off"] if r.cfg["start"] <= d <= r.cfg["end"])
        rows.append([n, p["dept"], "、".join(x for x in bys if x in p["types"]), c["total"]]
                    + [bys[x] for x in bys] + [c["holi"], c["weekend"],
                                               "不限" if p["cap"] is None else p["cap"], off_in, "、".join(dates)])
    return rows


def write_xlsx(out, r, swaps):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    thin = Side(style="thin", color="B4B4B4")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill = lambda c: PatternFill("solid", fgColor=c)  # noqa: E731
    cfg = r.cfg
    names = [s["name"] for s in cfg["shifts"]]

    def head(ws, row, cols, widths):
        for j, (h, w) in enumerate(zip(cols, widths), 1):
            c = ws.cell(row, j, h)
            c.font = Font(bold=True)
            c.fill = fill(HEAD_FILL)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = bd
            ws.column_dimensions[get_column_letter(j)].width = w

    wb = Workbook()
    # 1 日历
    ws = wb.active
    ws.title = "日历"
    byday = {}
    for s in r.slots:
        byday.setdefault(s["date"], []).append(s)
    for j in range(1, 8):
        ws.column_dimensions[get_column_letter(j)].width = 24
    row = 1
    m = date(cfg["start"].year, cfg["start"].month, 1)
    while m <= cfg["end"]:
        ws.cell(row, 1, f"{m.year} 年 {m.month} 月值班表").font = Font(bold=True, size=13)
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
        row += 1
        for j, w in enumerate(WEEK, 1):
            c = ws.cell(row, j, w)
            c.font = Font(bold=True)
            c.fill = fill(HEAD_FILL)
            c.alignment = Alignment(horizontal="center")
            c.border = bd
        row += 1
        nxt = date(m.year + (m.month == 12), m.month % 12 + 1, 1)
        d = m
        maxl = 1
        while d < nxt:
            col = d.weekday() + 1
            if d in byday:
                lines = [f"{d.day} 日" + ("（节假日）" if d in cfg["holidays"] else "")]
                for nm in names:
                    ss = [s for s in byday[d] if s["shift"] == nm]
                    who = "、".join(s["who"] or "缺" for s in ss)
                    lines.append(f"{nm}：{who}")
                text = "\n".join(lines)
                maxl = max(maxl, len(lines))
                c = ws.cell(row, col, text)
                if any(not s["who"] for s in byday[d]):
                    c.fill = fill(WARN_FILL)
                elif d in cfg["holidays"]:
                    c.fill = fill(HOLI_FILL)
                elif d.weekday() >= 5:
                    c.fill = fill(REST_FILL)
            else:
                c = ws.cell(row, col, f"{d.day} 日")
                c.font = Font(color="AAAAAA")
            c.alignment = Alignment(vertical="top", wrap_text=True)
            c.border = bd
            if col == 7 or d + timedelta(days=1) == nxt:
                ws.row_dimensions[row].height = 16 * maxl + 6
                row += 1
                maxl = 1
            d += timedelta(days=1)
        row += 1
        m = nxt
    ws.cell(row, 1, "黄色＝有空缺，粉色＝节假日，灰色＝周末；「缺」的原因看「空缺」表。").font = Font(color="808080")

    # 2 排班明细（swap 靠它读回来）
    ws = wb.create_sheet("排班明细")
    head(ws, 1, ["日期", "星期", "班次", "岗位", "姓名", "部门", "节假日", "说明"], [12, 6, 10, 6, 12, 14, 8, 60])
    for i, s in enumerate(r.slots, 2):
        p = r.people.get(s["who"]) if s["who"] else None
        vals = [ds(s["date"]), wd(s["date"]), s["shift"], s["pos"], s["who"] or "缺", p["dept"] if p else "",
                "是" if s["holi"] else "", s["why"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.border = bd
        if not s["who"]:
            for j in range(1, 9):
                ws.cell(i, j).fill = fill(WARN_FILL)
        elif s["holi"]:
            ws.cell(i, 7).fill = fill(HOLI_FILL)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:H{len(r.slots) + 1}"

    # 3 每人统计
    ws = wb.create_sheet("每人统计")
    cols = ["姓名", "部门", "可值班次", "总班次"] + names + ["节假日班", "周末班", "每月上限", "不可值班天数", "值班日期"]
    head(ws, 1, cols, [10, 14, 14, 8] + [8] * len(names) + [9, 8, 9, 11, 80])
    rows = stats_rows(r)
    for i, vals in enumerate(rows, 2):
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.border = bd
            if 4 <= j < len(cols):
                c.alignment = Alignment(horizontal="center")
    n = len(rows) + 2
    ws.cell(n, 1, "合计").font = Font(bold=True)
    for j in range(4, 4 + len(names) + 3):
        ws.cell(n, j, sum(x[j - 1] for x in rows)).font = Font(bold=True)
    tot = [x[3] for x in rows]
    if tot:
        ws.cell(n + 2, 1, fair_text(r) + f"；空缺 {sum(1 for s in r.slots if not s['who'])} 个。")
    ws.freeze_panes = "B2"

    # 4 空缺
    ws = wb.create_sheet("空缺")
    head(ws, 1, ["日期", "星期", "班次", "岗位", "原因", "怎么办"], [12, 6, 10, 6, 80, 40])
    holes = [s for s in r.slots if not s["who"]]
    for i, s in enumerate(holes, 2):
        tip = "临时加人，或调整当天不可值班的人" if "不可值班" in s["why"] else \
            "把间隔调小、放宽每月上限，或加人" if ("间隔" in s["why"] or "上限" in s["why"]) else "加能值这个班次的人"
        for j, v in enumerate([ds(s["date"]), wd(s["date"]), s["shift"], s["pos"], s["why"], tip], 1):
            c = ws.cell(i, j, v)
            c.border = bd
            c.alignment = Alignment(wrap_text=True, vertical="top")
    if not holes:
        ws.cell(2, 1, "没有空缺，所有班位都排上了人。")

    # 5 换班记录
    ws = wb.create_sheet("换班记录")
    scols = ["序号", "处理时间", "申请人", "原日期", "原班次", "接班人", "对方日期", "对方班次", "类型", "结果", "说明", "原因"]
    head(ws, 1, scols, [6, 17, 10, 12, 8, 10, 12, 8, 8, 8, 50, 24])
    for i, x in enumerate(swaps, 2):
        for j, v in enumerate(x, 1):
            c = ws.cell(i, j, v)
            c.border = bd
            if j == 10:
                c.fill = fill(BAD_FILL if v == "驳回" else "E2EFDA")
    if not swaps:
        ws.cell(2, 1, "还没有换班。换班用 swap 命令，结果会记在这里。")

    # 6 参数（swap 用）
    ws = wb.create_sheet("参数")
    head(ws, 1, ["项目", "值"], [16, 90])
    shifts_txt = "；".join(f"{s['name']} {s['start'][0]:02d}:{s['start'][1]:02d}-{s['end'][0]:02d}:{s['end'][1]:02d}"
                          if s["start"] else s["name"] for s in cfg["shifts"])
    params = [("开始日期", ds(cfg["start"])), ("结束日期", ds(cfg["end"])), ("班次", shifts_txt),
              ("每班人数", "；".join(f"{k} {v}" for k, v in cfg["per"].items())),
              ("节假日", "、".join(ds(d) for d in sorted(cfg["holidays"]))), ("最少间隔天数", cfg["gap"]),
              ("来源", cfg["src"])]
    for i, (k, v) in enumerate(params, 2):
        ws.cell(i, 1, k)
        ws.cell(i, 2, v)
    ws2 = wb.create_sheet("人员约束")
    head(ws2, 1, ["姓名", "部门", "可值班类型", "不可值班日期", "每月上限"], [10, 14, 16, 60, 9])
    for i, n in enumerate(r.order, 2):
        p = r.people[n]
        vals = [n, p["dept"], "、".join(x for x in names if x in p["types"]),
                "、".join(ds(d) for d in sorted(p["off"])), "" if p["cap"] is None else p["cap"]]
        for j, v in enumerate(vals, 1):
            ws2.cell(i, j, v)
    wb.save(str(out))


def ics_esc(s):
    return str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def ics_fold(line):
    b = line.encode("utf-8")
    if len(b) <= 75:
        return line
    out, cur = [], ""
    for ch in line:
        if len((cur + ch).encode("utf-8")) > (75 if not out else 74):
            out.append(cur)
            cur = ch
        else:
            cur += ch
    out.append(cur)
    return "\r\n ".join(out)


def write_ics(out, name, r, mark=""):
    spec = {s["name"]: s for s in r.cfg["shifts"]}
    stamp = datetime.now().strftime("%Y%m%dT%H%M%S")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Hopkit//值班排班//CN", "CALSCALE:GREGORIAN",
             "METHOD:PUBLISH", f"X-WR-CALNAME:{ics_esc(name + ' 值班')}"]
    for t in sorted(r.mine[name], key=lambda i: (r.slots[i]["date"], i)):
        s = r.slots[t]
        sp = spec[s["shift"]]
        mates = [x["who"] for x in r.slots if x["date"] == s["date"] and x["who"] and x["who"] != name]
        desc = f"{ds(s['date'])} {wd(s['date'])} {s['shift']}" + ("（节假日）" if s["holi"] else "")
        if mates:
            desc += "\n同天值班：" + "、".join(mates)
        if mark:
            desc += "\n" + mark
        lines += ["BEGIN:VEVENT", f"UID:duty-{ds(s['date'])}-{s['shift']}-{s['pos']}-{zlib.crc32(name.encode('utf-8')):08x}@hopkit",
                  f"DTSTAMP:{stamp}"]
        if sp["start"]:
            a = datetime(s["date"].year, s["date"].month, s["date"].day, sp["start"][0] % 24, sp["start"][1])
            e = datetime(s["date"].year, s["date"].month, s["date"].day, sp["end"][0] % 24, sp["end"][1])
            if e <= a:
                e += timedelta(days=1)
            lines += [f"DTSTART:{a:%Y%m%dT%H%M%S}", f"DTEND:{e:%Y%m%dT%H%M%S}"]
            trig = "-PT1H"
        else:
            lines += [f"DTSTART;VALUE=DATE:{s['date']:%Y%m%d}",
                      f"DTEND;VALUE=DATE:{s['date'] + timedelta(days=1):%Y%m%d}"]
            trig = "-PT15H"
        lines += [f"SUMMARY:{ics_esc('值班·' + s['shift'] + ('（节假日）' if s['holi'] else ''))}",
                  f"DESCRIPTION:{ics_esc(desc)}", "BEGIN:VALARM", "ACTION:DISPLAY", f"TRIGGER:{trig}",
                  f"DESCRIPTION:{ics_esc('值班提醒：' + s['shift'])}", "END:VALARM", "END:VEVENT"]
    lines.append("END:VCALENDAR")
    out.write_bytes(("\r\n".join(ics_fold(x) for x in lines) + "\r\n").encode("utf-8"))


def safe_file(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "_", str(s)).strip("_") or "未命名"


def write_ics_dir(outdir, r, names, folder="值班日历", mark=""):
    d = hk.new_path(outdir / folder)
    d.mkdir(parents=True)
    for n in names:
        write_ics(d / f"{safe_file(n)}.ics", n, r, mark)
    return d


def print_summary(r):
    rows = stats_rows(r)
    names = [s["name"] for s in r.cfg["shifts"]]
    head = ["姓名", "总班次"] + names + ["节假日", "周末"]
    body = [[x[0], str(x[3])] + [str(v) for v in x[4:4 + len(names)]] + [str(x[4 + len(names)]),
                                                                        str(x[5 + len(names)])] for x in rows]
    widths = [max(dw(h), *(dw(b[i]) for b in body)) if body else dw(h) for i, h in enumerate(head)]
    print("  " + "  ".join(h + " " * (w - dw(h)) for h, w in zip(head, widths)))
    for b in body:
        print("  " + "  ".join(v + " " * (w - dw(v)) for v, w in zip(b, widths)))
    print("  " + fair_text(r))


def fair_text(r):
    rows = stats_rows(r)
    tot = [x[3] for x in rows]
    if not tot:
        return ""
    months = month_count(r.cfg["start"], r.cfg["end"])
    free = [x[3] for x in rows if r.people[x[0]]["cap"] is None or x[3] < r.people[x[0]]["cap"] * months]
    s = f"总班次最多 {max(tot)}、最少 {min(tot)}，相差 {max(tot) - min(tot)}"
    if len(free) < len(tot) and free:
        s += f"；不算被每月上限卡住的 {len(tot) - len(free)} 人，其余 {len(free)} 人相差 {max(free) - min(free)}"
    s += "（只值一种班、不可值班日期多的人也会偏少）"
    return s


# ---------- 命令 ----------

def cmd_check(a):
    cfg, people = load(a)
    print(f"检查：{cfg['src']}（人员表「{cfg['sheet']}」第 {cfg['hrow'] + 1} 行表头，{len(people)} 人）")
    print("认出：" + "、".join(FIELD_CN[k] for k in FIELD_ORDER if k in cfg["cols"]))
    print(f"规则：{ds(cfg['start'])} ~ {ds(cfg['end'])}，班次 " +
          "、".join(f"{k}×{v}" for k, v in cfg["per"].items()) +
          f"，节假日 {len(cfg['holidays'])} 天，最少间隔 {cfg['gap']} 天")
    issues = check_issues(cfg, people)
    if not issues:
        print("\n没发现问题，可以直接 make。")
    else:
        print()
        for lv, where, who, what, fix in issues:
            print(f"  {lv} {where}　{who}：{what}\n      → {fix}")
    nb = sum(1 for x in issues if x[0] == "✘")
    print(f"\n汇总：✘ {nb} 条，⚠ {len(issues) - nb} 条")
    if nb:
        print("✘ 的不改也能排，但会出空缺或漏人；先改再 make 更省事。")
    return 0


def cmd_make(a):
    cfg, people = load(a)
    bad = [p for p in people if p["name"] and (not p["types"] or p["cap"] == "bad")]
    r = Roster(cfg, people)
    if not r.people:
        raise hk.UserError("人员表里没有能排的人：姓名、可值班类型至少要填对，先跑 check")
    r.run()
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(outdir / "排班表.xlsx")
    write_xlsx(xlsx, r, [])
    icsdir = write_ics_dir(outdir, r, [n for n in r.order if r.mine[n]])
    holes = [s for s in r.slots if not s["who"]]
    print(f"读表：{cfg['src']}　{len(r.people)} 人；{ds(cfg['start'])} ~ {ds(cfg['end'])}，"
          f"{len(r.slots)} 个班位，节假日 {len(cfg['holidays'])} 天，最少间隔 {cfg['gap']} 天")
    for p in bad:
        print(f"  ⚠ {p['name']}（第 {p['row']} 行）可值班类型或每月上限没认出，没参与排班，跑 check 看原因")
    print(f"\n已排 {len(r.slots) - len(holes)} / {len(r.slots)} 个班位，空缺 {len(holes)} 个")
    print_summary(r)
    if holes:
        print("\n空缺（排班表里标黄写「缺」）：")
        for s in holes[:12]:
            print(f"  ✘ {ds(s['date'])} {wd(s['date'])} {s['shift']} 第 {s['pos']} 人：{s['why']}")
        if len(holes) > 12:
            print(f"  …共 {len(holes)} 个，见「空缺」表")
    print(f"\n已存：{xlsx}（日历、排班明细、每人统计、空缺、换班记录）")
    print(f"已存：{icsdir}/（每人一份 .ics，{len(list(icsdir.glob('*.ics')))} 个，发给本人导入手机日历）")
    print("换班：填一张换班申请表，跑 swap 排班表.xlsx 换班申请.xlsx")
    return 0


def load_roster(f):
    from openpyxl import load_workbook
    wb = load_workbook(str(f), read_only=True, data_only=True)
    need = {"排班明细", "参数", "人员约束"}
    if not need <= set(wb.sheetnames):
        wb.close()
        raise hk.UserError(f"{f.name} 不是 make 出来的排班表（缺「{'」「'.join(need - set(wb.sheetnames))}」表）；"
                           "swap 要用 make 生成的排班表.xlsx")
    rows = {nm: [list(x) for x in wb[nm].iter_rows(values_only=True)] for nm in
            ("排班明细", "参数", "人员约束", "换班记录") if nm in wb.sheetnames}
    wb.close()
    par = {sval(r[0]): r[1] for r in rows["参数"][1:] if r and r[0]}
    shifts = parse_shifts(par.get("班次"))
    cfg = {"src": sval(par.get("来源")) or f.name, "start": parse_date(par.get("开始日期")),
           "end": parse_date(par.get("结束日期")), "shifts": shifts, "per": parse_per(par.get("每班人数"), shifts),
           "holidays": parse_dates(par.get("节假日"))[0], "gap": int(float(sval(par.get("最少间隔天数")) or 1)),
           "bad_h": []}
    people = []
    for i, r in enumerate(rows["人员约束"][1:], 2):
        if not r or not sval(r[0]):
            continue
        cap = sval(r[4]) if len(r) > 4 else ""
        people.append({"row": i, "name": sval(r[0]), "dept": sval(r[1]), "types_raw": sval(r[2]),
                       "off": parse_dates(r[3])[0], "bad_off": [], "cap": int(float(cap)) if cap else None})
    names = [s["name"] for s in shifts]
    for p in people:
        p["types"], p["bad_types"] = resolve_types(p, names)
    ro = Roster(cfg, people)
    idx = {(s["date"], s["shift"], s["pos"]): s for s in ro.slots}
    for r in rows["排班明细"][1:]:
        if not r or not sval(r[0]):
            continue
        d = parse_date(r[0])
        k = (d, sval(r[2]), int(float(sval(r[3]) or 1)))
        who = sval(r[4])
        if k in idx and who and who != "缺":
            if who not in ro.people:
                raise hk.UserError(f"排班明细里的「{who}」不在人员约束表里，排班表被改乱了，重新 make")
            ro.put(idx[k], who)
    old = []
    for r in rows.get("换班记录", [])[1:]:
        if r and isinstance(r[0], (int, float)):
            old.append([v if v is not None else "" for v in r[:12]])
    return ro, old


def cmd_swap(a):
    f = hk.need_file(a.roster, ".xlsx", ".xlsm")
    ro, old = load_roster(f)
    req = hk.need_file(a.requests, ".xlsx", ".xlsm", ".csv")
    t = find_table(read_book(req), SWAP_ALIASES, list(SWAP_ALIASES), ["who", "to"])
    if t is None:
        raise hk.UserError(f"{req.name} 里没认出换班申请：第一行写 申请人、原日期、原班次、接班人、对方日期、对方班次、原因。"
                           "替班（对方不用换回）对方日期留空。")
    _, _, rows, hrow, cols = t
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    recs, touched = list(old), set()
    n0 = len(old)
    print(f"排班表：{f.name}（{len(ro.people)} 人，已有换班记录 {n0} 条）")
    print(f"换班申请：{req.name}\n")
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue

        def g(k):
            j = cols.get(k)
            return r[j] if j is not None and j < len(r) else None
        who, to = sval(g("who")), sval(g("to"))
        d1, d2 = parse_date(g("date")), parse_date(g("date2"))
        sh1, sh2, why = sval(g("shift")), sval(g("shift2")), sval(g("why"))
        kind = "互换" if sval(g("date2")) else "替班"
        res, note = "通过", ""
        s1 = s2 = None
        try:
            if who not in ro.people:
                raise ValueError(f"申请人「{who}」不在排班名单里")
            if to not in ro.people:
                raise ValueError(f"接班人「{to}」不在排班名单里")
            if who == to:
                raise ValueError("申请人和接班人是同一个人")
            if not d1:
                raise ValueError(f"原日期「{sval(g('date'))}」认不出")
            mine = [ro.slots[x] for x in ro.mine[who] if ro.slots[x]["date"] == d1 and (not sh1 or ro.slots[x]["shift"] == sh1)]
            if not mine:
                raise ValueError(f"{who} 在 {ds(d1)}{(' ' + sh1) if sh1 else ''} 没有班，换不了")
            s1 = mine[0]
            if kind == "互换":
                if not d2:
                    raise ValueError(f"对方日期「{sval(g('date2'))}」认不出")
                theirs = [ro.slots[x] for x in ro.mine[to] if ro.slots[x]["date"] == d2 and (not sh2 or ro.slots[x]["shift"] == sh2)]
                if not theirs:
                    raise ValueError(f"{to} 在 {ds(d2)}{(' ' + sh2) if sh2 else ''} 没有班，没法换回")
                s2 = theirs[0]
                b1 = ro.blockers(to, s1, ignore={s2["i"]})
                b2 = ro.blockers(who, s2, ignore={s1["i"]})
                if b1:
                    raise ValueError(f"{to} 接 {ds(d1)} {s1['shift']}：{'；'.join(b1)}")
                if b2:
                    raise ValueError(f"{who} 接 {ds(d2)} {s2['shift']}：{'；'.join(b2)}")
                ro.put(s1, None)
                ro.put(s2, None)
                ro.put(s1, to)
                ro.put(s2, who)
                note = f"{who} 的 {md(d1)}{s1['shift']} ↔ {to} 的 {md(d2)}{s2['shift']}"
            else:
                b1 = ro.blockers(to, s1)
                if b1:
                    raise ValueError(f"{to} 接 {ds(d1)} {s1['shift']}：{'；'.join(b1)}")
                ro.put(s1, to)
                note = f"{to} 替 {who} 值 {md(d1)}{s1['shift']}（{to} 多一班、{who} 少一班）"
            touched |= {who, to}
        except ValueError as e:
            res, note = "驳回", str(e)
        recs.append([len(recs) + 1, now, who, ds(d1) if d1 else sval(g("date")), s1["shift"] if s1 else sh1, to,
                     ds(d2) if d2 else sval(g("date2")), s2["shift"] if s2 else sh2, kind, res, note, why])
        print(f"  {'✔' if res == '通过' else '✘'} 第 {i + 1} 行 {who} → {to}（{kind}）：{note}")
    new = recs[n0:]
    if not new:
        raise hk.UserError(f"{req.name} 里没有换班申请行")
    ro.finish()
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(outdir / "排班表.xlsx")
    write_xlsx(xlsx, ro, recs)
    ok = sum(1 for x in new if x[9] == "通过")
    print(f"\n这次 {len(new)} 条：通过 {ok}，驳回 {len(new) - ok}")
    print_summary(ro)
    print(f"\n已存：{xlsx}（换班后的完整排班表，「换班记录」表累计 {len(recs)} 条）")
    if touched:
        d = write_ics_dir(outdir, ro, sorted(touched), folder="值班日历_换班后", mark=f"{now} 换班后更新")
        print(f"已存：{d}/（只给班次有变动的 {len(touched)} 人重出 .ics，导入前先删掉手机里旧的值班日程）")
    print("原排班表没动，留着对照。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    t = date.today()
    start = date(t.year + (t.month == 12), t.month % 12 + 1, 1)
    end = date(start.year + (start.month == 12), start.month % 12 + 1, 1) - timedelta(days=1)
    fixed = {(1, 1): "元旦", (5, 1): "劳动节", (5, 2): "劳动节", (5, 3): "劳动节", (10, 1): "国庆", (10, 2): "国庆",
             (10, 3): "国庆", (10, 4): "国庆", (10, 5): "国庆"}
    holis = [date(start.year, m, d) for (m, d) in fixed if m == start.month]
    if not holis:
        holis = [start + timedelta(days=k) for k in range(0, 3)]
    if start.month == 1:
        holis = [date(start.year, 1, k) for k in (1, 2, 3)]
    D = lambda k: start + timedelta(days=k - 1)  # noqa: E731
    people = [
        ("张伟", "综合办", "全部", f"{ds(D(10))}~{ds(D(12))}", 6),
        ("李娜", "综合办", "白班", "", ""),
        ("王强", "保卫科", "全部", ds(D(1)), ""),
        ("刘洋", "保卫科", "全部", f"{ds(D(20))}、{ds(D(21))}", 7),
        ("陈静", "财务部", "白班", f"{ds(D(15))}~{ds(D(18))}", 5),
        ("杨帆", "信息中心", "夜班", "", ""),
        ("赵敏", "信息中心", "全部", ds(D(25)), ""),
        ("黄磊", "后勤处", "全部", "", 6),
        ("周婷", "后勤处", "白班、夜班", f"{ds(D(2))}、{ds(D(3))}", ""),
        ("吴昊", "保卫科", "全部", "", ""),
    ]
    wb = Workbook()
    ws = wb.active
    ws.title = "人员"
    head = ["姓名", "部门", "可值班类型", "不可值班日期", "每月上限"]
    for j, (h, w) in enumerate(zip(head, [10, 12, 14, 34, 10]), 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        ws.column_dimensions[get_column_letter(j)].width = w
    for i, r in enumerate(people, 2):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    ws2 = wb.create_sheet("规则")
    for j, (h, w) in enumerate(zip(["项目", "值", "说明"], [14, 44, 50]), 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        ws2.column_dimensions[get_column_letter(j)].width = w
    rules = [
        ("开始日期", ds(start), "排班第一天"),
        ("结束日期", ds(end), "排班最后一天"),
        ("班次", "白班 08:00-18:00；夜班 18:00-08:00", "名字带「夜」的算夜班；结束早于开始算到第二天"),
        ("每班人数", "白班 2；夜班 1", "也可以只写一个数字，所有班次一样"),
        ("节假日", "、".join(ds(d) for d in sorted(holis)), "多个用顿号隔开，连续几天写 起~止"),
        ("最少间隔天数", 2, "两次值班的日期至少差几天：2 表示 1 号值了最早 3 号再值"),
    ]
    for i, r in enumerate(rules, 2):
        for j, v in enumerate(r, 1):
            ws2.cell(i, j, v)
    out = hk.new_path(outdir / "值班人员.xlsx")
    wb.save(str(out))
    print(f"已存：{out}（「人员」10 人 +「规则」一张）")
    print(f"排班范围 {ds(start)} ~ {ds(end)}，白班每班 2 人、夜班 1 人，节假日 " +
          "、".join(md(d) for d in sorted(holis)) + "，最少间隔 2 天。")
    print("人员里有：只值白班的 3 人、只值夜班的 1 人、有不可值班日期的 6 人、有每月上限的 4 人。")
    print("\n接着跑：check 值班人员.xlsx　→　make 值班人员.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读人员表、能写排班表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import importlib
        m = importlib.import_module("hk_route")
        print(f"公共库 hk_route 能 import：{Path(getattr(m, '__file__', '')).name}")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
    print("日历 .ics 是手写的，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="dr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c):
        c.add_argument("file", help="人员表（Excel，里面可以带一张「规则」表）")
        c.add_argument("--rules", help="规则放在另一个文件时指定")
        c.add_argument("--start", help="开始日期，覆盖规则表")
        c.add_argument("--end", help="结束日期，覆盖规则表")
        c.add_argument("--shifts", help="班次，如「白班 08:00-18:00；夜班 18:00-08:00」")
        c.add_argument("--per", help="每班人数，如 2 或「白班 2；夜班 1」")
        c.add_argument("--holidays", help="节假日，如 2027-01-01~2027-01-03")
        c.add_argument("--gap", help="两次值班的日期至少差几天")

    c = s.add_parser("make", help="公平轮排，出排班表 Excel 和每人 .ics")
    common(c)
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查人员表和规则：日期格式、人数够不够、节假日范围、重名")
    common(c)
    c = s.add_parser("swap", help="读换班申请，校验后更新排班并记录")
    c.add_argument("roster", help="make 出来的排班表.xlsx")
    c.add_argument("requests", help="换班申请表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("sample", help="造一份示例人员表和规则")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"make": cmd_make, "check": cmd_check, "swap": cmd_swap, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
