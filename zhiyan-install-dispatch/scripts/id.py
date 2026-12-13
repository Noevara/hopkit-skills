"""安装派工：读安装工单（工单号、客户、地址区域、预约日期、预约时段 上午/下午/晚上、所需技能、
预计时长小时、指派师傅可空、状态、完工日期可空）和师傅名单（师傅、所属区域、技能、日上限单数）。
没指派的工单自动建议派工：同区域 + 会这项技能 + 当日上午/下午/晚上没占 + 当日没超日上限，
负载最少优先；已指派的查技能不符、跨区、同师傅同日同时段冲突、超日上限；算完工率、按时率
（完工日期 ≤ 预约日期），按师傅汇总每日负载。出派工表.xlsx、冲突清单.xlsx、负载表.xlsx。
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

hk.ROOT = Path(__file__).resolve().parent.parent  # 开发态和打包后都指到技能目录

DISCLAIM = ("派工建议只按表里的区域、技能、时段和日上限算，不代表师傅实际能不能去；"
            "预约时间改了要重跑一次，建议是照当时那份名单排出来的。")

SLOTS = ("上午", "下午", "晚上")
SLOT_ORDER = {s: i for i, s in enumerate(SLOTS)}
HEAD_FILL = "DCE6F1"
BAD_FILL = "FFC7CE"
WARN_FILL = "FFEB9C"
OK_FILL = "E2EFDA"
GREY_FILL = "F2F2F2"

FW = str.maketrans("０１２３４５６７８９．／－：　，", "0123456789./-: ,")
EXCEL_EPOCH = datetime(1899, 12, 30)
SERIAL_MIN, SERIAL_MAX = 20000, 90000

# ---------- 表头 ----------

T_ORDER = ["no", "cust", "area", "date", "slot", "skill", "hours", "tech", "status", "done", "note"]
T_CN = {"no": "工单号", "cust": "客户", "area": "地址区域", "date": "预约日期", "slot": "预约时段",
        "skill": "所需技能", "hours": "预计时长小时", "tech": "指派师傅", "status": "状态",
        "done": "完工日期", "note": "备注"}
T_ALIASES = {
    "no": ("工单号", "安装单号", "派工单号", "服务单号", "订单号", "工单", "单号"),
    "cust": ("客户", "客户名称", "客户名", "业主", "用户", "联系人"),
    "area": ("地址区域", "区域", "片区", "服务区域", "安装区域", "所属区域", "小区", "地址"),
    "date": ("预约日期", "预约日", "安装日期", "上门日期", "预约时间", "计划日期", "派工日期"),
    "slot": ("预约时段", "时段", "时间段", "上门时段", "安装时段", "时段段"),
    "skill": ("所需技能", "技能要求", "安装技能", "技能", "需求技能", "安装项目", "作业技能"),
    "hours": ("预计时长小时", "预计时长", "预计工时", "工时", "预计小时", "预计安装时长"),
    "tech": ("指派师傅", "指派", "师傅", "安装师傅", "上门师傅", "工程师", "安装人员", "技师"),
    "status": ("状态", "工单状态", "安装状态", "处理状态", "进度"),
    "done": ("完工日期", "完工日", "完成日期", "实际完成", "安装完成日期", "完成时间", "完工时间"),
    "note": ("备注", "说明", "客户备注"),
}

S_ORDER = ["name", "area", "skills", "cap", "note"]
S_CN = {"name": "师傅", "area": "所属区域", "skills": "技能", "cap": "日上限单数", "note": "备注"}
S_ALIASES = {
    "name": ("师傅", "师傅姓名", "姓名", "安装师傅", "工程师", "技师", "人员", "师傅名字"),
    "area": ("所属区域", "区域", "片区", "服务区域", "负责区域", "常驻区域"),
    "skills": ("技能", "技能标签", "擅长技能", "可安装", "技能项", "安装技能", "会的项目"),
    "cap": ("日上限单数", "日上限", "每日上限", "每天最多", "日单量上限", "每日单量上限", "上限"),
    "note": ("备注", "说明"),
}

SLOT_ALIASES = {
    "上午": ("上午", "上半天", "早上", "早", "am", "上午场", "9:00-12:00", "9-12"),
    "下午": ("下午", "下半天", "午后", "pm", "下午场", "13:00-18:00", "13-18", "14-18"),
    "晚上": ("晚上", "晚间", "夜间", "傍晚", "晚", "eve", "evening", "晚上场", "18:00-21:00"),
}

ST_DONE = ("完工", "已完工", "完成", "已完成", "已安装", "安装完成", "结案", "closed", "done", "已验收")
ST_CANCEL = ("取消", "已取消", "作废", "退单", "客户取消", "cancelled", "cancel")
ST_OPEN = ("待派工", "未派工", "待安装", "已派工", "已派单", "已预约", "待上门", "待安排", "处理中",
           "新单", "待处理", "已受理", "待分派", "open")


# ---------- 小工具 ----------

def sval(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d %H:%M")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def norm(s):
    t = str(s or "").replace("\n", "").replace("\r", "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]+", "", t).lower().replace("*", "").replace("＊", "")


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(0, n - dw(s))
    return (" " * k + s) if right else (s + " " * k)


def print_table(head, rows):
    rows = [[("" if v is None else v) for v in r] for r in rows]
    widths = [max([dw(h)] + [dw(r[i]) if i < len(r) else 0 for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, w) for h, w in zip(head, widths)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(r[i] if i < len(r) else "", w) for i, w in enumerate(widths)))


def num(x, nd=2):
    if x is None:
        return ""
    v = round(float(x), nd)
    if v == int(v):
        return str(int(v))
    return f"{v:.{nd}f}".rstrip("0").rstrip(".")


def fmt_pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def rate(a, b):
    return (a / b) if b else None


# ---------- 日期、时段、技能 ----------

def parse_date(v):
    """返回 (date 或 None, 认不认得出)。"""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None, True
    if isinstance(v, datetime):
        return v.date(), True
    if isinstance(v, date):
        return v, True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        f = float(v)
        if SERIAL_MIN <= f <= SERIAL_MAX:
            return (EXCEL_EPOCH + timedelta(days=f)).date(), True
        x = int(f)
        if 19000101 <= x <= 20991231:
            try:
                return date(x // 10000, x // 100 % 100, x % 100), True
            except ValueError:
                return None, False
        return None, False
    s = str(v).strip().translate(FW)
    s = s.replace("年", "-").replace("月", "-").replace("日", " ")
    s = re.sub(r"\s+", " ", s).strip()
    m = re.search(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", s)
    if not m:
        m = re.search(r"(?<!\d)(\d{4})(\d{2})(\d{2})(?!\d)", s)
        if not m:
            return None, False
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3))), True
    except ValueError:
        return None, False


def parse_slot(v):
    """上午 / 下午 / 晚上。认不出返回 ("", False)。"""
    s = norm(v)
    if not s:
        return "", True
    for name, keys in SLOT_ALIASES.items():
        for k in keys:
            if s == norm(k):
                return name, True
    for name, keys in SLOT_ALIASES.items():
        for k in keys:
            if len(k) >= 2 and norm(k) in s:
                return name, True
    return "", False


def parse_hours(v):
    if v is None:
        return None, True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        return float(v), float(v) > 0
    s = str(v).strip().translate(FW).replace("小时", "").replace("h", "").replace("H", "").strip()
    if not s:
        return None, True
    try:
        x = float(s)
    except ValueError:
        return None, False
    return x, x > 0


def parse_cap(v):
    if v is None:
        return None, True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        return int(v), int(v) > 0
    s = str(v).strip().translate(FW).replace("单", "").replace("个", "").strip()
    if not s or s in ("-", "—", "/", "不限", "无", "N/A"):
        return None, True
    try:
        x = float(s)
    except ValueError:
        return None, False
    return int(x), int(x) > 0


def split_skills(v):
    s = str(v or "").strip()
    if not s:
        return []
    parts = re.split(r"[、，,;；/／|｜\s]+", s)
    return [p.strip() for p in parts if p.strip()]


def parse_status(v):
    s = norm(v)
    if not s:
        return "", True
    for kind, keys in (("cancel", ST_CANCEL), ("done", ST_DONE), ("open", ST_OPEN)):
        if s in keys:
            return kind, True
    for kind, keys in (("cancel", ST_CANCEL), ("done", ST_DONE), ("open", ST_OPEN)):
        for k in keys:
            if len(k) >= 2 and k in s:
                return kind, True
    return "", False


ST_CN = {"done": "已完工", "open": "未完工", "cancel": "已取消", "": "未识别"}


# ---------- 读文件 ----------

def read_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        rows = [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]
        return [("CSV", rows[:20000])]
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


def score_ticket(cols):
    if "date" not in cols or "area" not in cols:
        return -1
    return (len(cols) + (3 if "no" in cols else 0) + (2 if "slot" in cols else 0)
            + (2 if "tech" in cols else 0))


def score_staff(cols):
    if "name" not in cols:
        return -1
    return (len(cols) + (3 if "skills" in cols else 0) + (2 if "area" in cols else 0)
            + (3 if "cap" in cols else 0))


def find_header(rows, score):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, T_ALIASES if score is score_ticket else S_ALIASES,
                              T_ORDER if score is score_ticket else S_ORDER)
        sc = score(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


def cell(r, j):
    return r[j] if (j is not None and j < len(r)) else None


def load_tickets(path, sheet=None):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv")
    sheets = read_book(f, None)
    pick = None
    if sheet:
        pick = next((s for s in sheets if s[0] == sheet), None)
        if pick is None:
            raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(n for n, _ in sheets)}")
    else:
        best = (-1, None)
        for name, rows in sheets:
            _, _, sc = find_header(rows, score_ticket)
            if sc > best[0]:
                best = (sc, (name, rows))
        if best[0] < 0:
            raise hk.UserError("没找到安装工单表：表头里至少要有「预约日期」和「地址区域」，"
                               "再加「工单号」「预约时段」「所需技能」「指派师傅」这些列")
        pick = best[1]
    name, rows = pick
    hrow, cols, _ = find_header(rows, score_ticket)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到安装工单表头：需要「预约日期」和「地址区域」两列，"
                           "表头放前几行，别合并单元格")
    recs = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(cell(row, cols.get("no")) or cell(row, cols.get("cust")) or "").strip()
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        rec = {"row": i + 1}
        for role in ("no", "cust", "area", "tech", "note"):
            rec[role] = str(cell(row, cols.get(role)) or "").strip()
        rec["skill_raw"] = sval(cell(row, cols.get("skill")))
        rec["skills"] = split_skills(rec["skill_raw"])
        rec["date"], rec["date_ok"] = parse_date(cell(row, cols.get("date")))
        rec["date_raw"] = sval(cell(row, cols.get("date")))
        rec["slot"], rec["slot_ok"] = parse_slot(cell(row, cols.get("slot")))
        rec["slot_raw"] = sval(cell(row, cols.get("slot")))
        rec["hours"], rec["hours_ok"] = parse_hours(cell(row, cols.get("hours")))
        rec["done"], rec["done_ok"] = parse_date(cell(row, cols.get("done")))
        rec["done_raw"] = sval(cell(row, cols.get("done")))
        rec["status"], rec["status_ok"] = parse_status(cell(row, cols.get("status")))
        rec["status_raw"] = sval(cell(row, cols.get("status")))
        recs.append(rec)
    return f, name, cols, recs


def load_staff(path, sheet=None, exclude=None):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv")
    sheets = read_book(f, None)
    pick = None
    if sheet:
        pick = next((s for s in sheets if s[0] == sheet), None)
        if pick is None:
            raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(n for n, _ in sheets)}")
    else:
        best = (-1, None)
        for name, rows in sheets:
            if exclude is not None and name == exclude:
                continue         # 工单表里的「指派师傅」列不能当名单用
            _, _, sc = find_header(rows, score_staff)
            if "师傅" in name or "人员" in name:
                sc += 5          # 一张叫「师傅名单」的表优先
            if sc > best[0]:
                best = (sc, (name, rows))
        if best[0] < 0:
            raise hk.UserError("没读到师傅名单：在同一个 Excel 里另放一张「师傅名单」表"
                               "（列：师傅、所属区域、技能、日上限单数），"
                               "或者用 --staff 指定另一个文件（--staff-sheet 指定表名）")
        pick = best[1]
    name, rows = pick
    hrow, cols, _ = find_header(rows, score_staff)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到师傅名单表头：需要「师傅」列")
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        nm = str(cell(row, cols.get("name")) or "").strip()
        if not nm or nm.startswith(("合计", "小计", "总计")):
            continue
        cap, cap_ok = parse_cap(cell(row, cols.get("cap")))
        out.append({
            "row": i + 1, "name": nm,
            "area": str(cell(row, cols.get("area")) or "").strip(),
            "skills": split_skills(cell(row, cols.get("skills"))),
            "skill_raw": sval(cell(row, cols.get("skills"))),
            "cap": cap, "cap_ok": cap_ok, "cap_raw": sval(cell(row, cols.get("cap"))),
        })
    return f, name, cols, out


# ---------- 派工与检查 ----------

def _skill_set(s):
    return {norm(x) for x in s}


def analyze(tickets, staff, now=None):
    now = now or datetime.now()
    today = now.date()
    rows = [dict(t) for t in tickets]
    crew = [dict(s) for s in staff]
    probs = []

    def add(lv, row, no, what, fix):
        probs.append({"lv": lv, "row": row, "no": no, "what": what, "fix": fix})

    by_name = {}
    for s in crew:
        if s["name"] in by_name:
            add("✘", s["row"], "", f"师傅名单里「{s['name']}」出现了两次",
                "一个人只留一行，技能和日上限合并到这一行")
        else:
            by_name[s["name"]] = s
        if not s["area"]:
            add("⚠", s["row"], "", f"师傅「{s['name']}」没写所属区域", "补上区域，不然同区域派工没法匹配")
        if not s["skills"]:
            add("⚠", s["row"], "", f"师傅「{s['name']}」没写技能", "补上能装的项目，用顿号隔开")
        if not s["cap_ok"]:
            add("✘", s["row"], "", f"师傅「{s['name']}」的日上限「{s['cap_raw']}」不是正整数",
                "写每天最多几单，比如 4")
        elif s["cap"] is None:
            add("⚠", s["row"], "", f"师傅「{s['name']}」没填日上限单数", "按不限处理；建议补上，才好控负载")

    # 1) 单条校验
    for t in rows:
        w, no = t["row"], t["no"] or "（无工单号）"
        t["suggest"], t["source"], t["reason"] = "", "", ""
        if not t["no"]:
            add("⚠", w, no, "工单号空着", "补上工单号，派工和回访都要靠它")
        if not t["date_ok"]:
            add("✘", w, no, f"预约日期认不出：「{t['date_raw']}」", "写成 2026-12-08 或 2026/12/8")
        elif t["date"] is None:
            add("✘", w, no, "预约日期没填", "没有预约日期，排不了时段")
        if not t["slot_ok"]:
            add("✘", w, no, f"预约时段认不出：「{t['slot_raw']}」", "只写 上午 / 下午 / 晚上")
        elif not t["slot"]:
            add("✘", w, no, "预约时段没填", "填 上午 / 下午 / 晚上，同一个时段只能排一单")
        if not t["skills"]:
            add("⚠", w, no, "没写所需技能", "只能按区域派；写清楚要装什么，才好匹配师傅")
        if not t["hours_ok"]:
            add("⚠", w, no, f"预计时长「{sval(t['hours'])}」不是正数", "写小时数，比如 2 或 1.5")
        if not t["status_ok"]:
            add("⚠", w, no, f"状态「{t['status_raw']}」认不出", "状态统一写：待派工 / 已派工 / 已完工 / 已取消")
        if not t["done_ok"]:
            add("✘", w, no, f"完工日期认不出：「{t['done_raw']}」", "写成 2026-12-08；没完工就留空")
        if t["done"] and t["date"] and t["done"] < t["date"]:
            add("⚠", w, no, f"完工日期 {sval(t['done'])} 早于预约日期 {sval(t['date'])}",
                "提前完工的话在备注里写清楚，否则像是日期填错了")
        t["cancel"] = t["status"] == "cancel"
        t["done_flag"] = bool(t["done"]) or t["status"] == "done"
        if t["cancel"]:
            t["done_flag"] = bool(t["done"])

    # 2) 工单号重复
    seen = {}
    for t in rows:
        if t["no"]:
            seen.setdefault(norm(t["no"]), []).append(t)
    for g in seen.values():
        if len(g) > 1:
            add("✘", min(x["row"] for x in g), g[0]["no"],
                f"工单号重复：第 {'、'.join(str(x['row']) for x in g)} 行都是 {g[0]['no']}",
                "一个工单只留一行；同一客户另约一次就换新单号，不然会重复派工")

    # 3) 已指派占用
    occ, load, total = {}, {}, {}
    for t in rows:
        if not t["tech"] or t["cancel"] or not t["date"] or not t["slot"]:
            continue
        occ.setdefault((t["tech"], t["date"], t["slot"]), []).append(t)
        load[(t["tech"], t["date"])] = load.get((t["tech"], t["date"]), 0) + 1
        total[t["tech"]] = total.get(t["tech"], 0) + 1

    # 4) 未指派的自动建议
    todo = [t for t in rows if not t["tech"] and not t["cancel"]]
    todo.sort(key=lambda t: (t["date"] or date(1900, 1, 1), SLOT_ORDER.get(t["slot"], 9),
                             t["no"] or "", t["row"]))
    for t in todo:
        t["suggest"] = ""
        t["source"] = "未派工"
        t["reason"] = ""
        if not t["date"] or not t["slot"]:
            t["reason"] = "预约日期或时段没填，排不了"
            continue
        same = [s for s in crew if s["area"] and norm(s["area"]) == norm(t["area"])]
        if not same:
            t["reason"] = f"「{t['area'] or '未填区域'}」没有登记师傅，要么补名单，要么人工跨区协调"
            continue
        need = _skill_set(t["skills"])
        skilled = [s for s in same if need <= _skill_set(s["skills"])]
        if not skilled:
            miss = "、".join(t["skills"]) if t["skills"] else "（没写所需技能）"
            t["reason"] = f"「{t['area']}」的师傅都不会装 {miss}，要跨区调人或者培训"
            continue
        cands = []
        for s in skilled:
            cap = s["cap"] if s["cap_ok"] and s["cap"] is not None else None
            if (s["name"], t["date"], t["slot"]) in occ:
                continue
            if cap is not None and load.get((s["name"], t["date"]), 0) >= cap:
                continue
            cands.append(s)
        if not cands:
            slot_free = [s for s in skilled if (s["name"], t["date"], t["slot"]) not in occ]
            if slot_free:
                t["reason"] = (f"{sval(t['date'])} {t['slot']} 会这项的师傅都排满了"
                               f"（{ '、'.join(s['name'] for s in slot_free) } 当日已达上限）")
            else:
                t["reason"] = f"{sval(t['date'])} {t['slot']} 会这项的师傅这个时段都排了别的单"
            continue
        cands.sort(key=lambda s: (load.get((s["name"], t["date"]), 0), total.get(s["name"], 0), s["name"]))
        pick = cands[0]
        t["suggest"] = pick["name"]
        t["source"] = "自动建议"
        cap = pick["cap"] if pick["cap_ok"] and pick["cap"] is not None else None
        t["reason"] = (f"同区域（{pick['area']}）、会 {'、'.join(sorted(need)) or '所需技能'}、"
                       f"{t['slot']}没排单；当日第 {load.get((pick['name'], t['date']), 0) + 1} 单"
                       + (f"，上限 {cap} 单" if cap else "")
                       + f"；同区会这项的 {len(skilled)} 人里负载最少")
        occ.setdefault((pick["name"], t["date"], t["slot"]), []).append(t)
        load[(pick["name"], t["date"])] = load.get((pick["name"], t["date"]), 0) + 1
        total[pick["name"]] = total.get(pick["name"], 0) + 1

    # 5) 已指派的校验
    for t in rows:
        if not t["tech"] or t["cancel"]:
            continue
        w, no = t["row"], t["no"] or "（无工单号）"
        s = by_name.get(t["tech"])
        if s is None:
            add("✘", w, no, f"指派师傅「{t['tech']}」不在师傅名单里",
                "先补进名单（区域、技能、日上限），否则负载和冲突都没法算")
            continue
        if t["area"] and s["area"] and norm(s["area"]) != norm(t["area"]):
            add("⚠", w, no, f"跨区派工：工单在「{t['area']}」，{t['tech']} 负责「{s['area']}」",
                "偶尔支援可以，长期跨区会挤占别人片区的响应时间；写成备注说明原因")
        need = _skill_set(t["skills"])
        miss = [k for k in t["skills"] if norm(k) not in _skill_set(s["skills"])]
        if miss:
            add("✘", w, no, f"技能不符：{t['tech']} 不会「{'、'.join(miss)}」（他会：{s['skill_raw'] or '没填'}）",
                "换一个会这项的师傅，或者先把技能补进名单")

    # 冲突：同师傅同日同时段
    for (name, d, slot), g in occ.items():
        if len(g) > 1 and name in by_name:
            add("✘", min(x["row"] for x in g), g[0]["no"] or "",
                f"{name} 在 {sval(d)} {slot} 排了 {len(g)} 单（"
                + "、".join(x["no"] or f"第 {x['row']} 行" for x in g) + "）",
                "同一个时段一个人只能上门一家，改时段或者换人")
    # 冲突：超日上限
    for (name, d), n in load.items():
        s = by_name.get(name)
        if not s or not s["cap_ok"] or s["cap"] is None:
            continue
        if n > s["cap"]:
            g = [t for t in rows if t["tech"] == name and t["date"] == d and not t["cancel"]]
            add("✘", min(x["row"] for x in g), "",
                f"{name} 在 {sval(d)} 排了 {n} 单，超过日上限 {s['cap']} 单",
                "把单挪到别的日子或别的师傅；连轴转容易出安装事故")
    # 过期未完工
    for t in rows:
        if t["cancel"] or t["done_flag"] or not t["date"]:
            continue
        if t["date"] < today:
            add("⚠", t["row"], t["no"] or "",
                f"预约日 {sval(t['date'])} 已经过了还没完工", "确认客户改期还是漏了，尽快重排")

    # 6) 汇总
    for t in rows:
        t["final"] = t["tech"] or t.get("suggest", "")
        if t["cancel"]:
            t["source"] = "已取消"
        elif t["tech"]:
            t["source"] = "已指派"
        t["on_time"] = (t["done"] <= t["date"]) if (t["done"] and t["date"]) else None

    live = [t for t in rows if not t["cancel"]]
    done = [t for t in live if t["done_flag"]]
    judged = [t for t in done if t["on_time"] is not None]
    overall = {
        "n": len(rows), "live": len(live), "cancel": len(rows) - len(live),
        "done": len(done), "open": len(live) - len(done),
        "on_time": sum(1 for t in judged if t["on_time"]),
        "done_rate": rate(len(done), len(live)),
        "on_time_rate": rate(sum(1 for t in judged if t["on_time"]), len(judged)),
        "suggested": sum(1 for t in live if t["source"] == "自动建议"),
        "assigned": sum(1 for t in live if t["source"] == "已指派"),
        "unassigned": sum(1 for t in live if not t["final"]),
        "hours": sum((t["hours"] or 0) for t in live),
    }

    daily = []
    keys = sorted({(t["final"], t["date"]) for t in live if t["final"] and t["date"]},
                  key=lambda k: (k[1], k[0]))
    for name, d in keys:
        g = [t for t in live if t["final"] == name and t["date"] == d]
        s = by_name.get(name)
        cap = s["cap"] if s and s["cap_ok"] else None
        daily.append({
            "name": name, "date": d, "n": len(g), "cap": cap,
            "over": (cap is not None and len(g) > cap),
            "hours": round(sum((t["hours"] or 0) for t in g), 2),
            "am": sum(1 for t in g if t["slot"] == "上午"),
            "pm": sum(1 for t in g if t["slot"] == "下午"),
            "eve": sum(1 for t in g if t["slot"] == "晚上"),
            "nos": "、".join(t["no"] or f"第 {t['row']} 行" for t in g),
            "done": sum(1 for t in g if t["done_flag"]),
        })
    daily.sort(key=lambda x: (x["date"], x["name"]))

    by_tech = []
    for s in crew:
        g = [t for t in live if t["final"] == s["name"]]
        if not g:
            continue
        d = [t for t in g if t["done_flag"]]
        jd = [t for t in d if t["on_time"] is not None]
        days = {t["date"] for t in g if t["date"]}
        cap = s["cap"] if s["cap_ok"] else None
        full = sum(1 for x in days
                   if cap is not None
                   and sum(1 for t in g if t["date"] == x) >= cap)
        by_tech.append({
            "name": s["name"], "area": s["area"], "skills": s["skill_raw"], "cap": cap,
            "n": len(g), "done": len(d), "open": len(g) - len(d),
            "done_rate": rate(len(d), len(g)),
            "on_time": sum(1 for t in jd if t["on_time"]),
            "on_time_rate": rate(sum(1 for t in jd if t["on_time"]), len(jd)),
            "hours": round(sum((t["hours"] or 0) for t in g), 2),
            "days": len(days), "full_days": full,
            "avg_day": round(len(g) / len(days), 2) if days else None,
            "suggested": sum(1 for t in g if t["source"] == "自动建议"),
        })
    by_tech.sort(key=lambda x: (-x["n"], x["name"]))

    probs.sort(key=lambda p: (p["row"] or 0, p["lv"] != "✘"))
    return {"tickets": rows, "staff": crew, "problems": probs, "daily": daily,
            "by_tech": by_tech, "overall": overall, "now": now, "today": today}


# ---------- Excel ----------

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "font": Font, "align": Alignment,
        "head": PatternFill("solid", fgColor=HEAD_FILL),
        "bad": PatternFill("solid", fgColor=BAD_FILL),
        "warn": PatternFill("solid", fgColor=WARN_FILL),
        "ok": PatternFill("solid", fgColor=OK_FILL),
        "grey": PatternFill("solid", fgColor=GREY_FILL),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "top": Alignment(vertical="top", wrap_text=True),
    }


def sheet_head(ws, head, widths, st, row=1):
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = st["font"](bold=True)
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["box"]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def title(ws, text, span=8, size=14):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=size)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)


def note(ws, row, text, span=8):
    ws.cell(row, 1, text)
    if span > 1:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)


def dispatch_xlsx(out, res, meta):
    from openpyxl import Workbook
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "派工表"
    head = ["序号", "工单号", "客户", "地址区域", "预约日期", "预约时段", "所需技能", "预计时长(h)",
            "原指派", "最终师傅", "来源", "派工说明", "状态", "完工日期", "是否按时"]
    widths = [6, 13, 15, 9, 12, 9, 15, 11, 9, 10, 10, 56, 9, 12, 9]
    o = res["overall"]
    title(ws, f"安装派工表（{o['live']} 单，自动建议 {o['suggested']} 单，未派工 {o['unassigned']} 单）",
          span=len(head), size=12)
    note(ws, 2, meta["note"], span=len(head))
    sheet_head(ws, head, widths, st, row=3)
    for i, t in enumerate(res["tickets"], 4):
        vals = [i - 3, t["no"], t["cust"], t["area"], sval(t["date"]), t["slot"] or t["slot_raw"],
                t["skill_raw"], t["hours"], t["tech"], t["final"], t["source"], t["reason"],
                (t["status_raw"] or "（空）") + ("" if t["status_ok"] else "（认不出）"),
                sval(t["done"]),
                "按时" if t["on_time"] is True else ("晚于预约" if t["on_time"] is False else "")]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.border = st["box"]
            if j in (7, 12):
                c.alignment = st["top"]
        if t["source"] == "自动建议":
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = st["ok"]
        elif t["source"] == "未派工":
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = st["warn"]
        elif t["source"] == "已取消":
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = st["grey"]
        if t["on_time"] is False:
            ws.cell(i, 15).fill = st["bad"]
    ws.freeze_panes = "C4"
    note(ws, 4 + len(res["tickets"]) + 1,
         "绿色：自动建议的派工，可以直接照着打电话预约；黄色：没派出去，原因看「派工说明」；"
         "灰色：已取消。自动建议按 同区域 → 会这项技能 → 当日该时段没占 → 当日没超日上限 → 负载最少 排出来。",
         span=len(head))

    ws2 = wb.create_sheet("待人工派工")
    head2 = ["工单号", "客户", "地址区域", "预约日期", "预约时段", "所需技能", "预计时长(h)", "没派出去的原因", "建议怎么办"]
    title(ws2, f"待人工派工（{o['unassigned']} 单）", span=len(head2), size=12)
    sheet_head(ws2, head2, [13, 15, 9, 12, 9, 15, 11, 50, 40], st, row=3)
    k = 4
    for t in res["tickets"]:
        if t["final"] or t["cancel"]:
            continue
        how = ("补一个会这项的师傅，或者让周边片区的师傅来支援"
               if "不会装" in t["reason"] or "没有登记师傅" in t["reason"]
               else "改约到别的时段，或者明天再排")
        ws2.append([t["no"], t["cust"], t["area"], sval(t["date"]), t["slot"] or t["slot_raw"],
                    t["skill_raw"], t["hours"], t["reason"], how])
        for j in range(1, len(head2) + 1):
            ws2.cell(k, j).border = st["box"]
            ws2.cell(k, j).alignment = st["top"] if j in (8, 9) else st["center"]
        k += 1
    if k == 4:
        ws2.cell(4, 1, "全部工单都有师傅了，没有待派工的。")
        ws2.merge_cells(start_row=4, start_column=1, end_row=4, end_column=len(head2))
    ws2.freeze_panes = "A4"
    wb.save(str(out))


def conflict_xlsx(out, res, meta):
    from openpyxl import Workbook
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "冲突清单"
    head = ["级别", "行号", "工单号", "问题", "怎么改"]
    nb = sum(1 for p in res["problems"] if p["lv"] == "✘")
    nw = sum(1 for p in res["problems"] if p["lv"] == "⚠")
    title(ws, f"派工冲突清单（✘ {nb} 条，⚠ {nw} 条）", span=5, size=12)
    note(ws, 2, meta["note"], span=5)
    sheet_head(ws, head, [6, 8, 14, 62, 46], st, row=3)
    for i, p in enumerate(res["problems"], 4):
        ws.append([p["lv"], p["row"], p["no"], p["what"], p["fix"]])
        fill = st["bad"] if p["lv"] == "✘" else (st["warn"] if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = st["box"]
            ws.cell(i, j).alignment = st["top"]
            if fill:
                ws.cell(i, j).fill = fill
    if not res["problems"]:
        ws.cell(4, 1, "没发现问题：技能都对得上、没跨区、没有同日同时段冲突，也没超日上限。")
        ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=5)
    ws.freeze_panes = "A4"
    wb.save(str(out))


def load_xlsx(out, res, meta):
    from openpyxl import Workbook
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "每日负载"
    head = ["师傅", "日期", "单量", "日上限", "是否超", "预计工时(h)", "上午", "下午", "晚上",
            "已完工", "工单号"]
    title(ws, "每位师傅每天的负载（一个时段最多一单，日上限按名单）", span=len(head), size=12)
    sheet_head(ws, head, [10, 12, 7, 8, 8, 12, 7, 7, 7, 8, 34], st, row=3)
    for i, d in enumerate(res["daily"], 4):
        ws.append([d["name"], sval(d["date"]), d["n"], d["cap"], "超" if d["over"] else "",
                   d["hours"], d["am"], d["pm"], d["eve"], d["done"], d["nos"]])
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = st["box"]
        ws.cell(i, 6).number_format = "0.0"
        if d["over"]:
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = st["bad"]
        elif d["cap"] is not None and d["n"] >= d["cap"]:
            ws.cell(i, 3).fill = st["warn"]
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("师傅汇总")
    head2 = ["师傅", "所属区域", "技能", "日上限", "接单", "自动建议", "已完工", "未完工", "完工率",
             "按时", "按时率", "预计工时(h)", "有单天数", "满载天数", "日均单量"]
    title(ws2, "师傅汇总（接单含自动建议的；完工率、按时率只算有效工单）", span=len(head2), size=12)
    sheet_head(ws2, head2, [10, 9, 22, 8, 7, 10, 8, 8, 9, 7, 9, 12, 10, 10, 10], st, row=3)
    for i, e in enumerate(res["by_tech"], 4):
        ws2.append([e["name"], e["area"], e["skills"], e["cap"], e["n"], e["suggested"], e["done"],
                    e["open"], fmt_pct(e["done_rate"]), e["on_time"], fmt_pct(e["on_time_rate"]),
                    e["hours"], e["days"], e["full_days"], e["avg_day"]])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = st["box"]
        ws2.cell(i, 12).number_format = "0.0"
        if e["on_time_rate"] is not None and e["on_time_rate"] < 0.8:
            ws2.cell(i, 11).fill = st["warn"]
    ws2.freeze_panes = "B4"
    wb.save(str(out))


# ---------- 控制台摘要 ----------

def build_summary(res, meta):
    o = res["overall"]
    print(f"共 {o['n']} 单：有效 {o['live']}，取消 {o['cancel']}；已完工 {o['done']}，未完工 {o['open']}")
    print(f"\n一、派工：已指派 {o['assigned']} 单，自动建议 {o['suggested']} 单，"
          f"派不出去 {o['unassigned']} 单")
    print(f"二、完工率 {fmt_pct(o['done_rate'])}　按时率 {fmt_pct(o['on_time_rate'])}"
          f"（完工日期 ≤ 预约日期，{o['on_time']}/{o['done']} 单按时）"
          f"　预计工时合计 {num(o['hours'], 1)} 小时")
    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    print(f"\n三、冲突与问题：✘ {len(bad)} 条，⚠ {len(warn)} 条")
    for p in res["problems"][:10]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['no']}　{p['what']}")
    if len(res["problems"]) > 10:
        print(f"  （还有 {len(res['problems']) - 10} 条，见「冲突清单」）")
    if not res["problems"]:
        print("  没发现问题。")

    print("\n四、按师傅")
    rows = [[e["name"], e["area"], e["n"], e["done"], fmt_pct(e["done_rate"]),
             fmt_pct(e["on_time_rate"]), e["hours"], e["days"], e["full_days"]]
            for e in res["by_tech"]]
    print_table(["师傅", "区域", "接单", "完工", "完工率", "按时率", "工时", "有单天", "满载天"], rows)

    print("\n五、每日负载（只看有单的天）")
    rows = [[d["name"], sval(d["date"]), d["n"], d["cap"] if d["cap"] is not None else "不限",
             "超" if d["over"] else "", f"{d['am']}/{d['pm']}/{d['eve']}"]
            for d in res["daily"]]
    print_table(["师傅", "日期", "单量", "上限", "超", "上/下/晚"], rows)


# ---------- 命令 ----------

def cmd_dispatch(a):
    f, sheet, cols, tickets = load_tickets(a.file, a.sheet)
    if not tickets:
        raise hk.UserError(f"「{sheet}」里只有表头，没有工单；先跑 sample 看看表该怎么填")
    if a.staff:
        sf, ssheet, scols, staff = load_staff(a.staff, a.staff_sheet)
    else:
        sf, ssheet, scols, staff = load_staff(a.file, a.staff_sheet, exclude=sheet)
    if not staff:
        raise hk.UserError("师傅名单是空的：至少要有师傅姓名、区域、技能、日上限")
    now = datetime.now()
    if a.now:
        d, ok = parse_date(a.now)
        if not ok or d is None:
            raise hk.UserError(f"--now 认不出「{a.now}」：写成 2026-12-08")
        now = datetime(d.year, d.month, d.day, 12, 0)
    res = analyze(tickets, staff, now)

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(outdir / "派工表.xlsx")
    x2 = hk.new_path(outdir / "冲突清单.xlsx")
    x3 = hk.new_path(outdir / "负载表.xlsx")
    meta = {"note": (f"数据来源：{f.name}（工作表「{sheet}」）和 {sf.name}（工作表「{ssheet}」）；"
                     f"按 {now:%Y-%m-%d} 判断预约日过期。建议按 同区域 → 会这项技能 → 时段没占 → "
                     f"没超日上限 → 负载最少 排，改名单之后要重跑。")}
    dispatch_xlsx(x1, res, meta)
    conflict_xlsx(x2, res, meta)
    load_xlsx(x3, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(tickets)} 单")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(T_CN[r] for r in T_ORDER if r in cols))
    print(f"师傅名单：{sf.name}（工作表「{ssheet}」）　{len(staff)} 位　"
          f"{len({s['area'] for s in staff if s['area']})} 个区域")
    build_summary(res, meta)
    print("\n已生成：")
    print(f"  {x1}")
    print("    派工表：逐单最终师傅、来源（已指派/自动建议/未派工）、建议理由；另有一张待人工派工")
    print(f"  {x2}")
    print(f"    冲突清单：{len(res['problems'])} 条（技能不符、跨区、时段冲突、超日上限、过期未完工）")
    print(f"  {x3}")
    print("    负载表：每位师傅每天的 上午/下午/晚上 单量、预计工时、是否超上限；另有师傅汇总")
    print("\n自动建议只是建议，打电话约好再确认；改过名单或时间之后重新跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def mkstaff(name, area, skills, cap):
    return {"row": 0, "name": name, "area": area, "skills": split_skills(skills),
            "skill_raw": skills, "cap": cap, "cap_ok": cap is not None,
            "cap_raw": "" if cap is None else str(cap)}


def mkt(row, no, cust, area, d, slot, skill, hours, tech="", status="待派工", done=None):
    r = {"row": row, "no": no, "cust": cust, "area": area, "tech": tech, "note": "",
         "skill_raw": skill, "skills": split_skills(skill), "slot_raw": slot}
    r["date"], r["date_ok"] = parse_date(d)
    r["date_raw"] = sval(d)
    r["slot"], r["slot_ok"] = parse_slot(slot)
    r["hours"], r["hours_ok"] = parse_hours(hours)
    r["done"], r["done_ok"] = parse_date(done)
    r["done_raw"] = sval(done)
    r["status"], r["status_ok"] = parse_status(status)
    r["status_raw"] = status
    return r


def cmd_check(a):
    if a.file:
        return check_file(a)
    print("内置例子自检（安装派工）")

    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)
        return cond
    crew = [
        mkstaff("王建国", "城东", "空调、热水器", 4),
        mkstaff("刘志强", "城东", "空调", 2),
        mkstaff("陈美玲", "城西", "空调、净水器", 4),
        mkstaff("周晓东", "城南", "净水器", 3),
    ]
    now = datetime(2026, 12, 7, 12, 0)

    print("\n例子 1：自动派工（同区域 + 会技能 + 时段没占 + 负载最少）")
    r1 = analyze([
        mkt(2, "A1", "金桂苑", "城东", "2026-12-08", "上午", "空调", 2.0),
        mkt(3, "A2", "碧水湾", "城东", "2026-12-08", "上午", "空调", 2.0),
        mkt(4, "A3", "金桂苑", "城东", "2026-12-08", "下午", "热水器", 1.5),
        mkt(5, "A4", "翠湖天地", "城西", "2026-12-08", "上午", "空调", 2.0),
        mkt(6, "A5", "金桂苑", "城东", "2026-12-09", "上午", "净水器", 1.0),
        mkt(7, "A6", "滨江壹号", "城南", "2026-12-09", "上午", "净水器", 1.0),
    ], crew, now)
    t1 = {t["no"]: t for t in r1["tickets"]}
    for msg, cond in [
        ("A1 → 刘志强（城东两人都空、都会空调，同负载时按姓名排，刘在前）",
         t1["A1"]["suggest"] == "刘志强"),
        ("A2 → 王建国（刘志强 12-08 上午已被 A1 占）", t1["A2"]["suggest"] == "王建国"),
        ("A3 → 王建国（刘志强 不会热水器）", t1["A3"]["suggest"] == "王建国"),
        ("A4 → 陈美玲（城西只有她会空调）", t1["A4"]["suggest"] == "陈美玲"),
        ("A5 → 派不出去（城东没人会净水器）",
         t1["A5"]["suggest"] == "" and "不会装" in t1["A5"]["reason"]),
        ("A6 → 周晓东（城南只有他会净水器）", t1["A6"]["suggest"] == "周晓东"),
    ]:
        ok(cond, msg)
    ok(r1["overall"]["suggested"] == 5 and r1["overall"]["unassigned"] == 1,
       "自动建议 5 单、派不出去 1 单")

    print("\n例子 2：负载最少优先（同区同技能时，当天单少的上）")
    r2 = analyze([
        mkt(2, "B1", "甲", "城东", "2026-12-08", "上午", "空调", 2.0, tech="刘志强", status="待安装"),
        mkt(3, "B2", "乙", "城东", "2026-12-08", "下午", "空调", 2.0),
    ], crew, now)
    ok({t["no"]: t for t in r2["tickets"]}["B2"]["suggest"] == "王建国",
       "刘志强 当天已有 1 单、王建国 0 单 → B2 派给王建国（负载最少）")

    print("\n例子 3：已指派的四种问题")
    r3 = analyze([
        mkt(2, "C1", "甲", "城东", "2026-12-08", "上午", "空调", 2.0, tech="陈美玲", status="待安装"),
        mkt(3, "C2", "乙", "城南", "2026-12-08", "上午", "空调", 2.0, tech="周晓东", status="待安装"),
        mkt(4, "C3", "丙", "城东", "2026-12-09", "上午", "空调", 2.0, tech="刘志强", status="待安装"),
        mkt(5, "C4", "丁", "城东", "2026-12-09", "上午", "空调", 2.0, tech="刘志强", status="待安装"),
        mkt(6, "C5", "戊", "城东", "2026-12-10", "上午", "空调", 2.0, tech="刘志强", status="待安装"),
        mkt(7, "C6", "己", "城东", "2026-12-10", "下午", "空调", 2.0, tech="刘志强", status="待安装"),
        mkt(8, "C7", "庚", "城东", "2026-12-10", "晚上", "空调", 2.0, tech="刘志强", status="待安装"),
        mkt(9, "C8", "辛", "城东", "2026-12-11", "上午", "空调", 2.0, tech="马师傅", status="待安装"),
    ], crew, now)
    msgs = [p["what"] for p in r3["problems"]]
    ok(any("跨区派工" in m for m in msgs), "陈美玲（城西）被派到城东的单 → 报跨区")
    ok(any("技能不符" in m for m in msgs), "周晓东（只会净水器）被派到空调单 → 报技能不符")
    ok(any("排了 2 单" in m for m in msgs), "刘志强 12-09 上午两单 → 报同日同时段冲突")
    ok(any("超过日上限 2 单" in m for m in msgs),
       "刘志强 12-10 排了 3 单、上限 2 单 → 报超日上限")
    ok(any("不在师傅名单" in m for m in msgs), "马师傅不在名单 → 报出来")

    print("\n例子 4：完工率与按时率")
    r4 = analyze([
        mkt(2, "D1", "甲", "城东", "2026-12-01", "上午", "空调", 2.0, "王建国", "已完工", "2026-12-01"),
        mkt(3, "D2", "乙", "城东", "2026-12-02", "上午", "空调", 2.0, "王建国", "已完工", "2026-12-04"),
        mkt(4, "D3", "丙", "城东", "2026-12-03", "上午", "空调", 2.0, "刘志强", "已完工", "2026-12-03"),
        mkt(5, "D4", "丁", "城东", "2026-12-04", "上午", "空调", 2.0, "刘志强", "待安装", None),
    ], crew, now)
    o = r4["overall"]
    ok(o["done"] == 3 and o["done_rate"] == 0.75, f"完工率 3/4 = {fmt_pct(o['done_rate'])}")
    ok(o["on_time"] == 2 and abs(o["on_time_rate"] - 2 / 3) < 1e-9,
       f"按时率 2/3 = {fmt_pct(o['on_time_rate'])}（D2 完工晚于预约）")

    print("\n例子 5：取消单、过期未完工、时段认不出")
    r5 = analyze([
        mkt(2, "E1", "甲", "城东", "2026-12-01", "上午", "空调", 2.0, "王建国", "已取消", None),
        mkt(3, "E2", "乙", "城东", "2026-12-02", "下午", "空调", 2.0, "王建国", "待安装", None),
        mkt(4, "E3", "丙", "城东", "2026-12-03", "全天", "空调", 2.0),
    ], crew, now)
    msgs = [p["what"] for p in r5["problems"]]
    ok(r5["overall"]["cancel"] == 1 and r5["overall"]["live"] == 2, "取消单单独计数，不算进完工率")
    ok(any("已经过了还没完工" in m for m in msgs), "预约日 12-02 已过还没完工 → 报过期未完工")
    ok(any("预约时段认不出" in m for m in msgs), "时段写「全天」→ 认不出（只认 上午/下午/晚上）")

    print("\n例子 6：日上限按天算，不是按总单量算")
    r6 = analyze([
        mkt(2, "F1", "甲", "城东", "2026-12-08", "上午", "空调", 2.0, "待安装"),
        mkt(3, "F2", "乙", "城东", "2026-12-09", "上午", "空调", 2.0, "待安装"),
        mkt(4, "F3", "丙", "城东", "2026-12-10", "上午", "空调", 2.0, "待安装"),
    ], crew, now)
    ok(not any("超过日上限" in p["what"] for p in r6["problems"]),
       "刘志强 3 单分散在 3 天，每天 1 单，不超上限 2")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：区域匹配、技能匹配、时段占用、负载最少、跨区、技能不符、时段冲突、"
          "日上限、未派工原因、完工率、按时率、取消单都对。")
    return 0


def check_file(a):
    f, sheet, cols, tickets = load_tickets(a.file, a.sheet)
    if a.staff:
        sf, ssheet, scols, staff = load_staff(a.staff, a.staff_sheet)
    else:
        sf, ssheet, scols, staff = load_staff(a.file, a.staff_sheet, exclude=sheet)
    now = datetime.now()
    if a.now:
        d, ok = parse_date(a.now)
        if not ok or d is None:
            raise hk.UserError(f"--now 认不出「{a.now}」：写成 2026-12-08")
        now = datetime(d.year, d.month, d.day, 12, 0)
    res = analyze(tickets, staff, now)
    print(f"检查：{f.name}（工作表「{sheet}」，{len(tickets)} 单）　师傅 {len(staff)} 位")
    print("认出：" + "、".join(T_CN[r] for r in T_ORDER if r in cols))
    for p in res["problems"]:
        print(f"  {p['lv']} 第 {p['row']} 行｜{p['no']}｜{p['what']}　→ {p['fix']}")
    if not res["problems"]:
        print("  没发现问题：技能都对得上、没跨区、没有同日同时段冲突，也没超日上限。")
    nbad = sum(1 for p in res["problems"] if p["lv"] == "✘")
    nwarn = sum(1 for p in res["problems"] if p["lv"] == "⚠")
    print(f"\n汇总：{len(tickets)} 单；✘ {nbad} 条，⚠ {nwarn} 条")
    if nbad:
        print("先改 ✘（技能不符、时段冲突、超上限、日期认不出），改完再 dispatch，派工才靠谱。")
    elif res["problems"]:
        print("只有提醒项，可以接着 dispatch。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = date.today()
    if a.today:
        d, ok = parse_date(a.today)
        if not ok or d is None:
            raise hk.UserError(f"--today 认不出「{a.today}」：写成 2026-12-07")
        today = d

    def D(n):
        return today + timedelta(days=n)

    # 工单号、客户、区域、预约日、时段、所需技能、预计时长、指派师傅、状态、完工日
    rows = [
        ("AZ-3001", "金桂苑 3-201", "城东", -3, "上午", "空调", 2.0, "王建国", "已完工", -3),
        ("AZ-3002", "碧水湾 12-1802", "城东", -3, "下午", "热水器", 1.5, "王建国", "已完工", -3),
        ("AZ-3003", "金桂苑 5-301", "城东", -2, "上午", "空调", 2.0, "刘志强", "已完工", -2),
        ("AZ-3004", "翠湖天地 8-902", "城西", -2, "上午", "空调", 2.0, "陈美玲", "已完工", -2),
        ("AZ-3005", "翠湖天地 9-1101", "城西", -2, "下午", "净水器", 1.0, "赵国强", "已完工", -2),
        ("AZ-3006", "滨江壹号 1-601", "城南", -2, "上午", "空调", 2.5, "孙立新", "已完工", -1),
        ("AZ-3007", "滨江壹号 2-702", "城南", -2, "下午", "净水器", 1.0, "周晓东", "已完工", -2),
        ("AZ-3008", "金桂苑 7-401", "城东", -1, "上午", "空调", 2.0, "刘志强", "已完工", -1),
        ("AZ-3009", "碧水湾 3-501", "城东", -1, "下午", "热水器", 1.5, "王建国", "已完工", -1),
        ("AZ-3010", "翠湖天地 3-201", "城西", -1, "上午", "净水器", 1.0, "陈美玲", "已完工", -1),
        ("AZ-3011", "滨江壹号 5-802", "城南", -1, "晚上", "空调", 2.0, "孙立新", "已完工", -1),
        ("AZ-3012", "金桂苑 2-102", "城东", 0, "上午", "空调", 2.0, "王建国", "已完工", 0),
        ("AZ-3013", "碧水湾 15-1201", "城东", -1, "下午", "空调", 2.0, "刘志强", "已派工", None),
        ("AZ-3014", "翠湖天地 6-801", "城西", 0, "上午", "热水器", 1.5, "赵国强", "已完工", 0),
        ("AZ-3015", "滨江壹号 8-1001", "城南", 0, "下午", "净水器", 1.0, "周晓东", "已完工", 1),
        ("AZ-3016", "金桂苑 9-501", "城东", 1, "上午", "空调", 2.0, "王建国", "待安装", None),
        ("AZ-3017", "碧水湾 6-602", "城东", 1, "下午", "热水器", 1.5, "", "待派工", None),
        ("AZ-3018", "碧水湾 7-703", "城东", 1, "上午", "空调", 2.0, "", "待派工", None),
        ("AZ-3019", "翠湖天地 1-301", "城西", 1, "上午", "空调、净水器", 2.5, "", "待派工", None),
        ("AZ-3020", "翠湖天地 2-401", "城西", 1, "下午", "热水器", 1.5, "", "待派工", None),
        ("AZ-3021", "滨江壹号 3-901", "城南", 1, "上午", "空调", 2.0, "", "待派工", None),
        ("AZ-3022", "滨江壹号 6-1102", "城南", 1, "下午", "净水器", 1.0, "", "待派工", None),
        ("AZ-3023", "金桂苑 4-202", "城东", 2, "上午", "净水器", 1.0, "", "待派工", None),
        ("AZ-3013", "碧水湾 16-1301", "城东", 2, "下午", "空调", 2.0, "", "待派工", None),
        ("AZ-3025", "翠湖天地 4-501", "城西", 2, "上午", "净水器", 1.0, "赵国强", "待安装", None),
        ("AZ-3026", "滨江壹号 7-1201", "城南", 2, "上午", "空调", 2.0, "", "待派工", None),
        ("AZ-3027", "金桂苑 6-601", "城东", 3, "上午", "空调", 2.0, "刘志强", "待安装", None),
        ("AZ-3028", "碧水湾 11-1101", "城东", 3, "上午", "空调", 2.0, "刘志强", "待安装", None),
        ("AZ-3029", "翠湖天地 7-701", "城西", 3, "下午", "空调", 1.0, "刘志强", "待安装", None),
        ("AZ-3030", "滨江壹号 9-1301", "城南", 3, "上午", "热水器", 1.5, "周晓东", "待安装", None),
    ]
    crew = [
        ("王建国", "城东", "空调、热水器", 4),
        ("刘志强", "城东", "空调", 2),
        ("陈美玲", "城西", "空调、净水器", 4),
        ("赵国强", "城西", "热水器、净水器", 3),
        ("孙立新", "城南", "空调、热水器、净水器", 4),
        ("周晓东", "城南", "净水器", 3),
    ]

    head_fill = PatternFill("solid", fgColor=HEAD_FILL)
    wb = Workbook()
    ws = wb.active
    ws.title = "安装工单"
    ws["A1"] = "安装工单（示例，数字是编的；30 单、3 个区域，约一半没指派师傅）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["工单号", "客户", "地址区域", "预约日期", "预约时段", "所需技能", "预计时长小时",
            "指派师傅", "状态", "完工日期", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 4):
        no, cust, area, d, slot, skill, hours, tech, status, done = r
        vals = [no, cust, area, D(d), slot, skill, hours, tech, status,
                D(done) if done is not None else None, ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (4, 10):
                c.number_format = "yyyy-mm-dd"
            if j == 7:
                c.number_format = "0.0"
    for j, w in enumerate([12, 18, 9, 12, 9, 15, 11, 10, 9, 12, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B4"

    ws2 = wb.create_sheet("师傅名单")
    ws2["A1"] = "师傅名单（技能多个用顿号隔开；日上限是每天最多几单）"
    ws2["A1"].font = Font(bold=True, size=12)
    head2 = ["师傅", "所属区域", "技能", "日上限单数", "备注"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(crew, 4):
        for j, v in enumerate((r[0], r[1], r[2], r[3], ""), 1):
            ws2.cell(i, j, v)
    for j, w in enumerate([10, 9, 24, 11, 16], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("说明")
    ws3["A1"] = "这份示例故意留了几处问题，用来试 dispatch 和 check 能不能看出来："
    ws3["A1"].font = Font(bold=True, size=12)
    tips = [
        "· 有一半工单没指派师傅：dispatch 会按 同区域 → 会这项技能 → 当日该时段没空 → 没超日上限 → 负载最少 自动建议",
        "· AZ-3023（城东，净水器）：城东两位师傅都不会净水器，派不出去，会进「待人工派工」",
        "· AZ-3029（城西）指派给城东的刘志强：跨区",
        "· AZ-3030（城南，热水器）指派给只会净水器的周晓东：技能不符",
        "· AZ-3027 和 AZ-3028：刘志强同一天上午两单，时段冲突",
        "· 刘志强日上限 2 单，同一天排了 3 单：超日上限",
        "· AZ-3013 出现两次：工单号重复",
        "· AZ-3013（第一行那次）预约在昨天下午，还是「已派工」没完工：预约日已过，会提醒",
        "",
        "手算核对：AZ-3018（城东 明天上午 空调）→ 王建国 上午已被 AZ-3016 占，刘志强空着 → 刘志强；",
        "AZ-3017（城东 明天下午 热水器）→ 刘志强不会热水器 → 王建国。",
        "AZ-3022（城南 明天下午 净水器）→ 孙立新当天已有 AZ-3021 一单、周晓东没有 → 派给周晓东。",
        "同一天负载一样时，比总接单数（少的上），还一样按姓名排；所以名单越准，建议越靠谱。",
    ]
    for i, t in enumerate(tips, 3):
        ws3.cell(i, 1, t)
    ws3.column_dimensions["A"].width = 120

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "安装工单.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "安装工单.xlsx"
    out = hk.new_path(out)
    wb.save(str(out))
    print(f"已存：{out}（30 单、6 位师傅、3 个区域；工作表：安装工单、师傅名单、说明）")
    print("这份示例里：9 单没指派师傅（其中 8 单能自动建议、1 单派不出去），")
    print("已指派的留了跨区 1 单、技能不符 1 单、同日同时段冲突 2 单、超日上限 1 组、重复工单号 1 处。")
    print("\n接着跑：dispatch 安装工单.xlsx　→　check 安装工单.xlsx（check 不带文件是内置自检）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读工单和名单、能写派工表和负载表"
        except Exception:  # noqa: BLE001
            can, ok = "能 import，但写不了文件", False
        print(f"openpyxl {openpyxl.__version__}：{can}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import hk_route as m
        mod = Path(getattr(m, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(m, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
        print(f"技能目录识别：{m.ROOT.name}")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    from datetime import datetime as _dt
    print(f"本机日期：{_dt.now():%Y-%m-%d}（判断预约日过没过按这个；可用 --now 指定）")
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="id.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("dispatch", help="自动建议派工、查冲突、算完工率和负载，出派工表、冲突清单、负载表")
    c.add_argument("file", help="安装工单文件（xlsx/csv，师傅名单可以在同一个文件的另一张表里）")
    c.add_argument("--sheet", help="工单在哪张工作表")
    c.add_argument("--staff", help="单独的师傅名单文件")
    c.add_argument("--staff-sheet", help="师傅名单在那张工作表")
    c.add_argument("--now", help="按哪天判断预约日过期（默认今天），试数据时用")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="查派工冲突：技能不符、跨区、时段冲突、超日上限；不带文件跑内置自检")
    c.add_argument("file", nargs="?", help="安装工单文件；不给就跑内置小例子")
    c.add_argument("--sheet", help="工单在哪张工作表")
    c.add_argument("--staff", help="单独的师傅名单文件")
    c.add_argument("--staff-sheet", help="师傅名单在那张工作表")
    c.add_argument("--now", help="按哪天判断预约日过期")

    c = s.add_parser("sample", help="造示例：30 单、6 位师傅、3 个区域，故意留几处冲突")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪天排（默认今天）")
    return hk.run(p, {"dispatch": cmd_dispatch, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
