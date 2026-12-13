"""设备保养计划：读设备台账（设备编号、名称、车间/产线、责任班组、启用日期、状态）和保养规则表
（设备类型或编号、保养级别 日/周/月/季/年、项目、周期天数或按月、标准工时、责任岗位），按起始和结束
日期把每台设备的每个保养项目按周期展开成计划，出《设备保养计划.xlsx》（按设备、按月份、按班组三张视图
加一张明细）和《设备点检表.docx》（一台设备一页，含项目、标准、打勾列、异常记录和签字）；再读保养记录，
算完成率（计划应做 vs 实际完成）、逾期未做和漏项，出《保养完成率.xlsx》。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("计划按表里的周期和日期排，不代替设备管理制度：保养内容、周期和责任岗位以设备操作规程、"
            "点检标准和厂家说明书为准；完成率只按保养记录算，纸质记录没录进表的不会自动补。")

WEEK = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")
LEVELS = ("日", "周", "月", "季", "年")
LEVEL_ORDER = {k: i for i, k in enumerate(LEVELS)}
DEFAULT_CYCLE = {"日": (1, None), "周": (7, None), "月": (None, 1), "季": (None, 3), "年": (None, 12)}

STOP_WORDS = ("停用", "闲置", "报废", "封存", "维修中", "大修", "调拨", "退场", "已拆除")
RUN_WORDS = ("在用", "正常", "运行", "使用中", "投用", "完好", "备用")

HEAD_FILL = "DCE6F1"
WARN_FILL = "FFEB9C"
BAD_FILL = "FFC7CE"
GREY_FILL = "EDEDED"

EXCLUDE = ("合计", "小计", "总计", "备注", "说明", "序号")

EQUIP_ALIASES = {
    "no": ("设备编号", "设备号", "设备编码", "资产编号", "台账编号", "设备代码", "编号"),
    "name": ("设备名称", "名称", "设备名", "设备"),
    "typ": ("设备类型", "类型", "设备类别", "类别", "设备型号", "型号"),
    "shop": ("车间", "产线", "生产线", "使用车间", "所在车间", "车间/产线", "使用部门", "所在部门", "位置"),
    "team": ("责任班组", "班组", "保养班组", "维修班组", "责任人班组", "责任部门", "所属班组"),
    "date": ("启用日期", "投用日期", "投入使用日期", "启用时间", "投用时间", "购入日期", "安装日期"),
    "status": ("状态", "设备状态", "运行状态", "使用状态"),
}
EQUIP_ORDER = ["no", "name", "typ", "shop", "team", "date", "status"]
EQUIP_NAME = {"no": "设备编号", "name": "设备名称", "typ": "设备类型", "shop": "车间/产线",
              "team": "责任班组", "date": "启用日期", "status": "状态"}

RULE_ALIASES = {
    "no": ("设备编号", "设备号", "设备编码", "适用设备编号", "编号"),
    "typ": ("设备类型", "类型", "设备类别", "类别", "适用设备类型", "适用类型"),
    "level": ("保养级别", "级别", "保养等级", "周期类型", "点检级别", "频次"),
    "item": ("保养项目", "点检项目", "项目", "保养内容", "点检内容", "项目名称", "作业项目"),
    "cycle": ("周期天数", "周期", "保养周期", "间隔天数", "周期（天）", "间隔周期"),
    "months": ("按月", "周期月数", "月数", "周期（月）", "按月保养"),
    "std": ("标准工时", "工时", "工时（小时）", "标准工时（小时）", "耗时"),
    "post": ("责任岗位", "岗位", "责任人", "责任岗位/人", "执行岗位", "保养人"),
    "text": ("标准", "保养标准", "点检标准", "要求", "判定标准", "技术标准"),
}
RULE_ORDER = ["no", "typ", "level", "item", "cycle", "months", "std", "post", "text"]
RULE_NAME = {"no": "设备编号", "typ": "设备类型", "level": "保养级别", "item": "保养项目",
             "cycle": "周期", "months": "按月", "std": "标准工时", "post": "责任岗位", "text": "标准"}

REC_ALIASES = {
    "no": ("设备编号", "设备号", "设备编码", "编号"),
    "name": ("设备名称", "名称", "设备"),
    "level": ("保养级别", "级别", "保养等级", "作业级别"),
    "item": ("保养项目", "点检项目", "项目", "保养内容", "作业项目"),
    "plan": ("计划日期", "计划保养日", "应做日期", "排程日期", "计划日"),
    "done": ("完成日期", "保养日期", "实际完成日期", "实际日期", "执行日期", "点检日期", "日期"),
    "result": ("结果", "状态", "完成情况", "执行结果", "是否完成"),
    "person": ("保养人", "执行人", "点检人", "责任人", "作业人"),
}
REC_ORDER = ["no", "name", "level", "item", "plan", "done", "result", "person"]
REC_NAME = {"no": "设备编号", "name": "设备名称", "level": "保养级别", "item": "保养项目",
            "plan": "计划日期", "done": "完成日期", "result": "结果", "person": "保养人"}

DONE_WORDS = ("完成", "已完成", "正常", "合格", "已做", "已保", "OK", "ok", "Yes", "yes")
NOT_DONE = ("未完成", "未做", "没做", "取消", "作废", "待做", "未保", "未执行", "延期", "跳过")

EXCEL_EPOCH = date(1899, 12, 30)
DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)


# ---------- 通用小工具 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "").replace("*", "").replace("＊", "")


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    k = max(0, n - dw(s))
    return (" " * k + s) if right else (s + " " * k)


def print_table(head, rows):
    widths = [max(dw(h), *(dw(r[i]) if i < len(r) else 0 for r in rows)) if rows else dw(h)
              for i, h in enumerate(head)]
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


def fmt_d(d):
    return "" if d is None else d.isoformat()


def wd_cn(d):
    return WEEK[d.weekday()]


def is_rest(d):
    return d.weekday() >= 5


def next_workday(d):
    while d.weekday() >= 5:
        d += timedelta(days=1)
    return d


def parse_date(v):
    """认日期：datetime、Excel 日期序列号、2026-01-10、2026/1/10、2026年1月10日、20260110"""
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
    s = str(v).strip().replace("　", " ")
    if not s:
        return None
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
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(小时|h|H)?", s)
    if not m:
        return None
    return float(m.group(1))


def add_months(d, n):
    """加减整月：跨月末按当月天数收口（1 月 31 日 + 1 个月 = 2 月 28 日）"""
    y, m = divmod(d.month - 1 + int(n), 12)
    y += d.year
    m += 1
    for day in (d.day, 30, 29, 28):
        try:
            return date(y, m, day)
        except ValueError:
            continue
    return date(y, m, 1)


def month_keys(a, b):
    out, y, m = [], a.year, a.month
    while (y, m) <= (b.year, b.month):
        out.append((y, m))
        m += 1
        if m > 12:
            y, m = y + 1, 1
    return out


def month_end(d):
    return add_months(date(d.year, d.month, 1), 1) - timedelta(days=1)


def level_of(s):
    """保养级别归一：每日/每周/月度/季度/年度 都认；认不出返回 None"""
    t = str(s or "").strip()
    t = t.replace("保养", "").replace("点检", "").strip()
    t = {"每日": "日", "每天": "日", "天": "日", "日常": "日", "日保": "日",
         "每周": "周", "星期": "周", "周保": "周",
         "每月": "月", "月度": "月", "月保": "月",
         "每季": "季", "季度": "季", "季保": "季", "每季度": "季",
         "每年": "年", "年度": "年", "年保": "年"}.get(t, t)
    if t.endswith("度") and t[:-1] in LEVELS:
        t = t[:-1]
    return t if t in LEVELS else None


def parse_cycle(v):
    """周期：数字或文本都认（30、30天、按月、3个月、1年、每2周）。返回 (天数, 月数, 认不出)"""
    if v is None or isinstance(v, bool):
        return None, None, False
    if isinstance(v, (int, float)):
        x = float(v)
        return (x, None, False) if x >= 0 else (None, None, True)
    s = str(v).strip()
    s = s.replace("每", "").replace("个", "").replace("一", "").replace("次", "")
    s = s.replace(" ", "").replace("　", "").replace("半", "0.5")
    if not s:
        return None, None, False
    m = re.search(r"(\d+(?:\.\d+)?)", s)
    n = float(m.group(1)) if m else 1.0
    if "年" in s:
        return None, n * 12, False
    if "月" in s:
        return None, n, False
    if "周" in s or "星期" in s:
        return n * 7, None, False
    if m and (s in (m.group(1),) or re.search(r"\d\s*(天|日|d|D)", s)):
        return n, None, False
    return None, None, True


def cycle_of(r):
    """规则的周期：(天数, 月数)；空着按级别默认；周期 0 返回 (0, 0)"""
    if r["days"] is not None and r["months"] is not None:
        return r["days"], r["months"]
    if r["days"] is not None:
        return r["days"], None
    if r["months"] is not None:
        return None, r["months"]
    return DEFAULT_CYCLE.get(r["level"], (None, None))


def cycle_text(r):
    d, m = cycle_of(r)
    if d == 0 or m == 0:
        return "0（排不出计划）"
    if d:
        return f"{num(d)} 天"
    if m:
        return f"{num(m)} 个月"
    return "—"


def cycle_days(r):
    d, m = cycle_of(r)
    if d:
        return d
    if m:
        return m * 30
    return 0


def status_kind(s):
    t = str(s or "").strip()
    if not t:
        return "run"
    return "stop" if any(k in t for k in STOP_WORDS) else "run"


# ---------- 表头 ----------

def detect_columns(headers, aliases, order):
    """先精确匹配，再按最长别名匹配，避免「设备编号」被「设备」抢走"""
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
            if i in used or not h or any(t in h for t in EXCLUDE):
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


def find_header(rows, aliases, order, key):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r or [], aliases, order)
        score = len(cols) + (3 if key in cols else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def read_rows(f, sheet, aliases, order, key, what):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet-*；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        import csv
        import io
        return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)], "CSV"
    if suffix == ".xls":
        raise hk.UserError(f"{f.name} 是老 .xls：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"{f.name} 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        if sheet:
            if sheet not in wb.sheetnames:
                raise hk.UserError(f"{f.name} 里没有叫「{sheet}」的表；有：{'、'.join(wb.sheetnames)}")
            names = [sheet]
        else:
            names = list(wb.sheetnames)
        best = None
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if not rows:
                continue
            if len(rows) > 20000:
                rows = rows[:20000]
            _, cols = find_header(rows, aliases, order, key)
            score = len(cols) + (3 if key in cols else 0)
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError(f"{f.name} 是空的")
        if key not in find_header(best[2], aliases, order, key)[1]:
            raise hk.UserError(f"{f.name} 里没认出{what}的「{aliases[key][0]}」列："
                               f"表头放在前几行，别合并单元格")
        return best[2], best[1]
    finally:
        wb.close()


# ---------- 读三张表 ----------

def load_equipment(f, sheet=None):
    rows, sheet = read_rows(f, sheet, EQUIP_ALIASES, EQUIP_ORDER, "no", "设备台账")
    hrow, cols = find_header(rows, EQUIP_ALIASES, EQUIP_ORDER, "no")
    head = [norm(h) for h in (rows[hrow] or [])]
    if any(h in ("完成日期", "保养日期", "实际完成日期", "点检日期", "执行日期") for h in head):
        raise hk.UserError(f"{f.name} 看着像保养记录，不像设备台账：设备台账是一行一台设备，"
                           f"有启用日期、责任班组和状态")
    items = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") if g("no") is not None else "").strip()
        if no in ("合计", "小计", "总计") or no.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        raw = g("date")
        d = parse_date(raw)
        bad = []
        if str(raw if raw is not None else "").strip() and d is None:
            bad.append(("date", str(raw).strip()))
        items.append({
            "row": i + 1, "no": no,
            "name": str(g("name") or "").strip(),
            "typ": str(g("typ") or "").strip(),
            "shop": str(g("shop") or "").strip(),
            "team": str(g("team") or "").strip(),
            "date": d, "raw_date": raw,
            "status": str(g("status") or "").strip(),
            "status_kind": status_kind(g("status")),
            "bad": bad,
        })
    if not items:
        raise hk.UserError("设备台账里一台设备也没读到：检查是不是表头下面直接空着")
    return items, cols, sheet


def load_rules(f, sheet=None):
    rows, sheet = read_rows(f, sheet, RULE_ALIASES, RULE_ORDER, "level", "保养规则")
    hrow, cols = find_header(rows, RULE_ALIASES, RULE_ORDER, "level")
    if "item" not in cols and "cycle" not in cols and "months" not in cols:
        raise hk.UserError("保养规则表里没认出「保养项目」和「周期」列：表头写成 保养项目 / 周期")
    items = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        item = str(g("item") or "").strip()
        if item in ("合计", "小计", "总计") or item.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        lv_raw = str(g("level") or "").strip()
        lv = level_of(lv_raw)

        cyc = g("cycle")
        days, months, bad_cycle = parse_cycle(cyc)
        mv = g("months")
        if mv is not None and str(mv).strip():
            n = to_num(mv)
            if n is None:
                bad_cycle = True
            else:
                months, days = n, None
        if days is None and months is None and str(cyc if cyc is not None else "").strip() == "":
            bad_cycle = False      # 空着：按级别默认
        std = to_num(g("std"))
        items.append({
            "row": i + 1, "no": str(g("no") or "").strip(), "typ": str(g("typ") or "").strip(),
            "level_raw": lv_raw, "level": lv, "item": item,
            "cycle_raw": cyc, "days": days, "months": months, "bad_cycle": bad_cycle,
            "std": std, "std_raw": g("std"), "post": str(g("post") or "").strip(),
            "text": str(g("text") or "").strip(),
        })
    if not items:
        raise hk.UserError("保养规则表里一条规则也没读到：检查是不是表头下面直接空着")
    return items, cols, sheet


def load_records(f, sheet=None):
    rows, sheet = read_rows(f, sheet, REC_ALIASES, REC_ORDER, "no", "保养记录")
    hrow, cols = find_header(rows, REC_ALIASES, REC_ORDER, "no")
    items = []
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
        done_raw, plan_raw = g("done"), g("plan")
        done, plan = parse_date(done_raw), parse_date(plan_raw)
        bad = []
        if str(done_raw if done_raw is not None else "").strip() and done is None:
            bad.append(("done", str(done_raw).strip()))
        if str(plan_raw if plan_raw is not None else "").strip() and plan is None:
            bad.append(("plan", str(plan_raw).strip()))
        lv_raw = str(g("level") or "").strip()
        lv = level_of(lv_raw)
        items.append({
            "row": i + 1, "no": no, "name": str(g("name") or "").strip(),
            "level_raw": lv_raw, "level": lv, "item": str(g("item") or "").strip(),
            "plan": plan, "done": done, "plan_raw": plan_raw, "done_raw": done_raw,
            "result": str(g("result") or "").strip(),
            "person": str(g("person") or "").strip(), "bad": bad,
            "done_ok": (str(g("result") or "").strip() not in NOT_DONE
                        and not any(w in str(g("result") or "") for w in NOT_DONE)),
        })
    return items, cols, sheet


# ---------- 排计划 ----------

def rule_applies(r, e):
    if r["no"]:
        if r["no"] == e["no"]:
            return True
    if r["typ"]:
        if r["typ"] == e["typ"]:
            return True
    return False


def occurrences(start, end, days, months, anchor=None):
    """从锚点（设备启用日）往后排，只取落在 [start, end] 里的那些；
    锚点比 start 晚或没有锚点时，从 start 起算。"""
    a = anchor if anchor and anchor <= start else start
    if days and days < 1:
        days = 1.0          # 小于 1 天按每天一次算，避免同一天堆几百条
    if days:
        k = int((start - a).days // days)
    else:
        k = (start.year - a.year) * 12 + (start.month - a.month)
    k = max(0, k)
    out = []
    while True:
        d = a + timedelta(days=int(round(days * k))) if days else add_months(a, int(round(months * k)))
        if d > end:
            break
        if d >= start:
            out.append(d)
        k += 1
        if k > 3000:
            raise hk.UserError("周期太小，一个期间展开超过 2000 条：把周期改大，或把期间缩短")
    return out


def build_plan(equip, rules, start, end, workday_only):
    tasks, skipped, dup = [], [], 0
    for e in equip:
        if e["status_kind"] == "stop":
            skipped.append(e)
            continue
        for r in rules:
            if not r["level"] or not rule_applies(r, e):
                continue
            days, months = cycle_of(r)
            if not days and not months:
                continue
            seen = set()
            for d0 in occurrences(start, end, days, months, e["date"]):
                d, moved = d0, False
                if workday_only and is_rest(d0):
                    if r["level"] == "日":
                        continue           # 日点检周末不排，不往后堆
                    d, moved = next_workday(d0), True
                if d > end:
                    continue
                key = (e["no"], r["level"], r["item"], d)
                if key in seen:
                    dup += 1
                    continue
                seen.add(key)
                tasks.append({
                    "equip": e, "rule": r, "date": d, "raw_date": d0, "moved": moved,
                    "hours": r["std"] if r["std"] is not None else 0.0,
                })
    order = {e["no"]: i for i, e in enumerate(equip)}
    tasks.sort(key=lambda t: (order.get(t["equip"]["no"], 999), t["date"],
                              LEVEL_ORDER.get(t["rule"]["level"], 9), t["rule"]["item"]))
    seq = {}
    for t in tasks:
        k = t["date"]
        seq[k] = seq.get(k, 0) + 1
        t["wo"] = f"M{k:%Y%m%d}{seq[k]:02d}"
    return tasks, skipped, dup


# ---------- 出点检表 Word 用 ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.0)
        sec.left_margin = sec.right_margin = Cm(2.0)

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
        f.line_spacing = 1.3
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=8, after=4)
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
        return t

    def page_break(self):
        from docx.enum.text import WD_BREAK
        self.d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    def save(self, out):
        self.d.save(str(out))


def checklist_docx(out, tasks, level, start, end, src, skipped):
    d = Doc()
    groups = {}
    for t in tasks:
        if t["rule"]["level"] != level:
            continue
        groups.setdefault(t["equip"]["no"], []).append(t)
    # 同一设备同一项目只留一行（日点检表是按项目，不是按日期）
    for no, ts in groups.items():
        seen, keep = set(), []
        for t in ts:
            if t["rule"]["item"] in seen:
                continue
            seen.add(t["rule"]["item"])
            keep.append(t)
        groups[no] = keep

    d.p("设备点检表", 20, "黑体", True, center=True, after=2)
    d.p(f"{level}点检　｜　计划期间 {start:%Y-%m-%d} ~ {end:%Y-%m-%d}　｜　来源：{src}",
        9.5, color=(110, 110, 110), center=True, after=8)

    d.h("使用说明")
    for t in [
        "一台设备一页，按保养规则表里该设备的「" + level + "」级项目生成；项目、标准来自规则表，"
        "规则表里没写标准的按设备操作规程补。",
        "每项点检完在「正常」或「异常」栏打勾（√）；打「异常」的，在「异常记录」写现象、处理措施和是否停机。",
        "点检人签全名，班组长当天确认；发现影响安全的异常先停机挂牌，再报设备部门。",
        "一张表对应一个点检周期，用完归档；保养记录要录进台账，否则完成率统计不出这一天的账。",
    ]:
        d.p("· " + t, 9.5, after=2)

    d.h("设备清单")
    rows = []
    for no, ts in groups.items():
        e = ts[0]["equip"]
        rows.append([no, e["name"], e["shop"] or "—", e["team"] or "—",
                     len(ts), "、".join(sorted({t["rule"]["post"] or "—" for t in ts}))])
    if rows:
        d.table(["设备编号", "设备名称", "车间/产线", "责任班组", "项目数", "责任岗位"], rows,
                [2.6, 4.0, 3.2, 2.8, 1.6, 2.8], 8.5)
    if skipped:
        d.p("未排计划（状态停用/闲置/报废）：" + "、".join(
            f"{e['no']} {e['name']}（{e['status']}）" for e in skipped), 9, color=(110, 110, 110))

    for no, ts in groups.items():
        e = ts[0]["equip"]
        d.page_break()
        d.p(f"{level}点检表", 16, "黑体", True, center=True, after=2)
        d.p(f"{e['no']}　{e['name']}", 11, "黑体", True, center=True, after=2)
        d.p(f"车间/产线：{e['shop'] or '________'}　　责任班组：{e['team'] or '________'}　　"
            f"设备类型：{e['typ'] or '________'}", 9.5, center=True, after=8)
        rows = []
        for i, t in enumerate(ts, 1):
            r = t["rule"]
            rows.append([i, r["item"], r["text"] or "按设备操作规程", "", "", ""])
        d.table(["序号", "点检项目", "标准", "正常", "异常", "异常记录"], rows,
                [1.0, 4.2, 5.2, 1.2, 1.2, 3.8], 9)
        d.p(after=6)
        d.p("点检日期：______年____月____日　　点检人签字：____________　　"
            "班组长确认：____________", 10, after=6)
        d.p("异常处理：______________________________________________________________________", 10, after=4)
        d.p("（异常项目：停机／隔离／报修单号／处理人／恢复时间）", 8.5, color=(120, 120, 120))

    d.page_break()
    d.p("口径和边界", 12, "黑体", True, before=2, after=3)
    for t in [
        f"点检表按保养规则表里级别为「{level}」的项目生成；规则表改了要重新跑一遍。",
        "一台设备在该级别下有几个项目就列几行，不按日期分行——每天点检用同一张表，日期手写。",
        "点检表是现场记录，不代替设备操作规程、安全操作规程和厂家保养手册。",
        "点检表填完要录进保养记录表，否则完成率、逾期和漏项都统计不到。",
    ]:
        d.p("· " + t, 9.5, after=2)
    d.p()
    d.p(DISCLAIM, 9, color=(120, 120, 120))
    d.save(out)


# ---------- Excel ----------

def sheet_head(ws, head, widths, row=1):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[row].height = 26


def title(ws, text, span=8, size=13):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=size)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.row_dimensions[1].height = 24


def plan_xlsx(out, tasks, equip, skipped, start, end, workday_only, src):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    months = month_keys(start, end)
    total_h = sum(t["hours"] for t in tasks)
    note = (f"期间 {start:%Y-%m-%d} ~ {end:%Y-%m-%d}　设备 {len(equip)} 台"
            f"（停用/闲置/报废 {len(skipped)} 台不排）　任务 {len(tasks)} 条　"
            f"标准工时合计 {num(total_h)} 小时　周末：{'只排工作日' if workday_only else '照排'}")
    lv_n = {lv: sum(1 for t in tasks if t["rule"]["level"] == lv) for lv in LEVELS}

    wb = Workbook()

    # 一、按设备
    ws = wb.active
    ws.title = "按设备"
    title(ws, "设备保养计划·按设备", 9)
    ws["A2"] = note
    ws["A2"].font = Font(size=10, color="555555")
    ws["A3"] = "共 " + "、".join(f"{lv} {lv_n[lv]}" for lv in LEVELS) + " 条"
    ws["A3"].font = Font(size=10, color="555555")
    r = 5
    head = ["工单号", "级别", "保养项目", "标准", "计划日期", "星期", "标准工时", "责任岗位", "备注"]
    by_equip = {}
    for t in tasks:
        by_equip.setdefault(t["equip"]["no"], []).append(t)
    for e in equip:
        ts = by_equip.get(e["no"], [])
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=9)
        c = ws.cell(r, 1, f"{e['no'] or '（没编号）'}　{e['name']}　｜　{e['shop'] or '—'}　｜　"
                         f"{e['team'] or '—'}　｜　"
                         + (f"计划 {len(ts)} 次，工时 {num(sum(x['hours'] for x in ts))} 小时"
                            if ts else f"不排计划（状态：{e['status'] or '—'}）"))
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        r += 1
        if not ts:
            if e["status_kind"] == "stop":
                ws.cell(r, 1, "状态是停用/闲置/报废，不生成保养任务；恢复使用后把状态改成「在用」再跑。")
            else:
                ws.cell(r, 1, "没有匹配的保养规则：检查规则表里有没有这台设备的编号，"
                              "或它所属的设备类型有没有规则。")
            ws.cell(r, 1).font = Font(size=9, color="888888")
            r += 2
            continue
        sheet_head(ws, head, [12, 7, 24, 26, 11, 6, 9, 12, 14], row=r)
        r += 1
        for t in ts:
            vals = [t["wo"], t["rule"]["level"], t["rule"]["item"], t["rule"]["text"] or "",
                    t["date"], wd_cn(t["date"]), t["hours"], t["rule"]["post"],
                    "周末顺延" if t["moved"] else ""]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                c.border = border
                if j == 5:
                    c.number_format = "yyyy-mm-dd"
                if j == 6:
                    c.alignment = Alignment(horizontal="center")
            r += 1
        r += 1
    for j in range(1, 10):
        ws.column_dimensions[get_column_letter(j)].width = [12, 7, 24, 26, 11, 6, 9, 12, 14][j - 1]
    ws.freeze_panes = "A2"

    # 二、按月份
    ws = wb.create_sheet("按月份")
    title(ws, "设备保养计划·按月份（格子里是当月的计划次数）", len(months) + 6)
    ws["A2"] = note
    ws["A2"].font = Font(size=10, color="555555")
    head = ["设备编号", "设备名称", "级别", "保养项目", "责任班组"] + [f"{y}-{m:02d}" for y, m in months] \
        + ["合计次数", "工时合计"]
    sheet_head(ws, head, [11, 16, 6, 24, 10] + [9] * len(months) + [9, 9], row=4)
    agg = {}
    for t in tasks:
        k = (t["equip"]["no"], t["rule"]["level"], t["rule"]["item"])
        x = agg.setdefault(k, {"equip": t["equip"], "level": t["rule"]["level"],
                               "item": t["rule"]["item"], "cnt": {}, "hours": 0.0})
        x["cnt"][(t["date"].year, t["date"].month)] = x["cnt"].get((t["date"].year, t["date"].month), 0) + 1
        x["hours"] += t["hours"]
    r, month_sum, hours_sum = 5, {}, 0.0
    for k in sorted(agg, key=lambda k: (k[0], LEVEL_ORDER.get(k[1], 9), k[2])):
        x = agg[k]
        vals = [x["equip"]["no"], x["equip"]["name"], x["level"], x["item"], x["equip"]["team"]]
        for j, (y, m) in enumerate(months):
            n = x["cnt"].get((y, m), 0)
            vals.append(n or None)
            month_sum[(y, m)] = month_sum.get((y, m), 0) + n
        vals += [sum(x["cnt"].values()), x["hours"]]
        hours_sum += x["hours"]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j > 5:
                c.alignment = Alignment(horizontal="center")
        r += 1
    for j, v in enumerate(["合计", "", "", "", ""] + [month_sum.get((y, m), 0) for y, m in months]
                          + [len(tasks), hours_sum], 1):
        c = ws.cell(r, j, v)
        c.font = Font(bold=True)
        c.border = border
        c.fill = PatternFill("solid", fgColor="F2F2F2")
    ws.freeze_panes = "F5"

    # 三、按班组
    ws = wb.create_sheet("按班组")
    title(ws, "设备保养计划·按班组（谁在哪个月要做多少次）", len(months) + 6)
    ws["A2"] = note
    ws["A2"].font = Font(size=10, color="555555")
    head = ["责任班组"] + [f"{y}-{m:02d}" for y, m in months] + ["合计次数", "工时合计", "设备数", "责任岗位"]
    sheet_head(ws, head, [12] + [9] * len(months) + [9, 9, 7, 20], row=4)
    team = {}
    for t in tasks:
        k = t["equip"]["team"] or "（未填班组）"
        x = team.setdefault(k, {"cnt": {}, "hours": 0.0, "equip": set(), "post": set()})
        x["cnt"][(t["date"].year, t["date"].month)] = x["cnt"].get((t["date"].year, t["date"].month), 0) + 1
        x["hours"] += t["hours"]
        x["equip"].add(t["equip"]["no"])
        x["post"].add(t["rule"]["post"] or "—")
    r = 5
    for k in sorted(team):
        x = team[k]
        vals = [k] + [x["cnt"].get((y, m), 0) or None for y, m in months] \
            + [sum(x["cnt"].values()), x["hours"], len(x["equip"]), "、".join(sorted(x["post"]))]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if 2 <= j <= len(months) + 3:
                c.alignment = Alignment(horizontal="center")
        r += 1
    r += 1
    ws.cell(r, 1, "班组明细（每台设备在该班组下要做哪些项目）").font = Font(bold=True, size=11)
    r += 1
    sheet_head(ws, ["责任班组", "设备编号", "设备名称", "级别", "保养项目", "计划次数", "标准工时", "责任岗位"],
               [12, 11, 16, 6, 24, 9, 9, 12], row=r)
    r += 1
    det = {}
    for t in tasks:
        k = (t["equip"]["team"] or "（未填班组）", t["equip"]["no"], t["rule"]["level"], t["rule"]["item"])
        x = det.setdefault(k, {"equip": t["equip"], "post": t["rule"]["post"], "n": 0, "h": 0.0})
        x["n"] += 1
        x["h"] += t["hours"]
    for k in sorted(det):
        x = det[k]
        for j, v in enumerate([k[0], k[1], x["equip"]["name"], k[2], k[3], x["n"], x["h"], x["post"]], 1):
            c = ws.cell(r, j, v)
            c.border = border
        r += 1
    ws.freeze_panes = "B5"

    # 四、明细
    ws = wb.create_sheet("明细")
    title(ws, "设备保养计划·明细（一行一条任务，可直接导进设备管理系统）", 15)
    head = ["序号", "工单号", "设备编号", "设备名称", "设备类型", "车间/产线", "责任班组", "级别",
            "保养项目", "标准", "计划日期", "星期", "标准工时", "责任岗位", "周末调整"]
    sheet_head(ws, head, [5, 12, 11, 16, 10, 10, 10, 6, 24, 24, 11, 6, 9, 12, 9], row=3)
    for i, t in enumerate(tasks, 1):
        e, ru = t["equip"], t["rule"]
        vals = [i, t["wo"], e["no"], e["name"], e["typ"], e["shop"], e["team"], ru["level"],
                ru["item"], ru["text"], t["date"], wd_cn(t["date"]), t["hours"], ru["post"],
                "是" if t["moved"] else ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i + 3, j, v)
            c.border = border
            if j == 11:
                c.number_format = "yyyy-mm-dd"
    ws.freeze_panes = "A4"

    wb.save(str(out))


def rate_xlsx(out, groups, overdue, missed, records, today, start, end, src, tol_note):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()

    ws = wb.active
    ws.title = "完成率"
    title(ws, "保养完成率（计划应做 vs 实际完成）", 7)
    ws["A2"] = f"统计区间 {start:%Y-%m-%d} ~ {end:%Y-%m-%d}，基准日 {today:%Y-%m-%d}；只算计划日期不晚于基准日的任务"
    ws["A2"].font = Font(size=10, color="555555")
    ws["A3"] = f"来源：{src}；匹配口径：{tol_note}"
    ws["A3"].font = Font(size=10, color="555555")
    head = ["维度", "名称", "应做", "完成", "未完成", "完成率", "备注"]
    sheet_head(ws, head, [10, 24, 8, 8, 8, 9, 34], row=5)
    r = 6
    for g in groups:
        vals = [g["dim"], g["name"], g["due"], g["done"], g["due"] - g["done"],
                f"{g['done'] / g['due'] * 100:.1f}%" if g["due"] else "—", g.get("note", "")]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j >= 3:
                c.alignment = Alignment(horizontal="center")
            if j == 6 and g["due"]:
                c.fill = PatternFill("solid", fgColor=BAD_FILL if g["done"] / g["due"] < 0.6
                                     else (WARN_FILL if g["done"] / g["due"] < 0.9 else "E2EFDA"))
        r += 1
    ws.freeze_panes = "A6"

    ws = wb.create_sheet("逾期清单")
    title(ws, "逾期未做（计划日期已过，没有对应的完成记录）", 9)
    head = ["序号", "设备编号", "设备名称", "车间/产线", "责任班组", "级别", "保养项目",
            "计划日期", "逾期天数", "责任岗位", "工单号"]
    sheet_head(ws, head, [5, 11, 16, 10, 10, 6, 24, 11, 9, 12, 12], row=3)
    for i, x in enumerate(overdue, 1):
        t = x["task"]
        vals = [i, t["equip"]["no"], t["equip"]["name"], t["equip"]["shop"], t["equip"]["team"],
                t["rule"]["level"], t["rule"]["item"], t["date"], x["days"], t["rule"]["post"], t["wo"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i + 3, j, v)
            c.border = border
            if j == 8:
                c.number_format = "yyyy-mm-dd"
    if not overdue:
        ws.cell(4, 1, "没有逾期。").font = Font(color="888888")
    ws.freeze_panes = "A4"

    ws = wb.create_sheet("漏项")
    title(ws, "漏项（同一次保养里，只做了一部分项目）", 9)
    head = ["序号", "设备编号", "设备名称", "级别", "计划日期", "已做项目", "漏做的项目", "责任班组", "责任岗位"]
    sheet_head(ws, head, [5, 11, 16, 6, 11, 26, 26, 10, 12], row=3)
    for i, x in enumerate(missed, 1):
        vals = [i, x["equip"]["no"], x["equip"]["name"], x["level"], x["date"],
                "、".join(x["done"]), "、".join(x["todo"]), x["equip"]["team"], x["post"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i + 3, j, v)
            c.border = border
            if j == 5:
                c.number_format = "yyyy-mm-dd"
    if not missed:
        ws.cell(4, 1, "没有漏项。").font = Font(color="888888")
    ws.freeze_panes = "A4"

    ws = wb.create_sheet("记录明细")
    title(ws, "保养记录明细（每条记录匹配到了哪条计划）", 10)
    head = ["序号", "设备编号", "级别", "保养项目", "完成日期", "结果", "保养人", "计划日期", "匹配结果", "说明"]
    sheet_head(ws, head, [5, 11, 6, 24, 11, 10, 10, 11, 10, 28], row=3)
    for i, x in enumerate(records, 1):
        r_ = x["rec"]
        vals = [i, r_["no"], r_["level_raw"] or "—", r_["item"], r_["done"], r_["result"] or "—",
                r_["person"], r_["plan"], x["match"], x["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i + 3, j, v)
            c.border = border
            if j in (5, 8):
                c.number_format = "yyyy-mm-dd"
    if not records:
        ws.cell(4, 1, "没有记录。").font = Font(color="888888")
    ws.freeze_panes = "A4"

    wb.save(str(out))


# ---------- 检查 ----------

def validate(equip, rules, recs, today):
    prob = []

    def add(lv, who, row, what, fix):
        prob.append((lv, who, row, what, fix))

    seen_no, seen_rule = {}, {}
    for e in equip:
        if e["no"]:
            seen_no.setdefault(e["no"], []).append(e)
    for r in rules:
        k = (r["no"], r["typ"], r["level_raw"], r["item"])
        seen_rule.setdefault(k, []).append(r)
    eq_by_no = {e["no"]: e for e in equip if e["no"]}
    types = {e["typ"] for e in equip if e["typ"]}

    for e in equip:
        who = f"{e['no'] or '（没编号）'} {e['name']}".strip()
        for role, raw in e["bad"]:
            add("✘", who, e["row"], f"「{EQUIP_NAME[role]}」认不出日期：{raw}",
                "改成 2025-03-15 这样（或 Excel 日期格式、2025年3月15日、20250315）；确实不知道的留空")
        if not e["no"]:
            add("✘", who, e["row"], "设备编号空着",
                "补上唯一编号（如 CT-001）：计划和记录都按编号对，没编号这台设备的任务挂不上记录")
        elif len(seen_no[e["no"]]) > 1:
            rows = "、".join(str(x["row"]) for x in seen_no[e["no"]])
            add("✘", who, e["row"], f"设备编号「{e['no']}」重复（第 {rows} 行）",
                "一台设备一个编号：重复的会各排一遍计划、完成率也会算两遍")
        if not e["name"]:
            add("⚠", who, e["row"], "设备名称空着", "补上名称：点检表和计划表都靠名称给人看")
        if not e["date"] and not e["bad"]:
            add("⚠", who, e["row"], "没有启用日期",
                "补上启用日期：保养记录日期早于启用日这种错，就靠它查")
        if e["status"] and e["status_kind"] == "run" and not any(w in e["status"] for w in RUN_WORDS):
            add("⚠", who, e["row"], f"状态写的是「{e['status']}」，认不出",
                "状态建议写：在用、备用、停用、闲置、报废、封存、维修中；写成「在用」以外的会被当停用不排计划")

    for r in rules:
        who = r["no"] or r["typ"] or "（没写适用设备）"
        if r["level"] is None:
            add("✘", who, r["row"], f"保养级别「{r['level_raw']}」认不出"
                if r["level_raw"] else "保养级别空着",
                "级别只能写：日、周、月、季、年（也认 每日、每周、每月、季度、年度）")
        if not r["no"] and not r["typ"]:
            add("✘", who, r["row"], "规则没写适用设备：设备编号和设备类型都空着",
                "填一个：只给某台设备用就写设备编号，整个类型通用就写设备类型")
        elif r["no"] and r["no"] not in eq_by_no:
            add("✘", who, r["row"], f"规则指向的设备编号「{r['no']}」在设备台账里没有",
                "核对编号有没有写错；新设备先把台账补上，这条规则才会生效")
        elif r["typ"] and r["typ"] not in types and not r["no"]:
            add("✘", who, r["row"], f"规则指向的设备类型「{r['typ']}」在设备台账里没有",
                "核对类型写法（台账里是「空压机」，规则里别写「空气压缩机」）")
        if r["bad_cycle"]:
            add("✘", who, r["row"], f"周期「{r['cycle_raw']}」认不出",
                "写天数（30）、按月（按月 / 3个月）或写清楚级别；空着就按级别默认（日1天、周7天、月1个月、季3个月、年12个月）")
        elif (r["days"] is not None and r["days"] == 0) or \
                (r["months"] is not None and r["months"] == 0):
            add("✘", who, r["row"], f"周期是 0（「{r['cycle_raw']}」），排不出计划",
                "周期必须大于 0：按天写 30，按月写 1 或 3；不想做这一项的，整行删掉")
        if not r["item"]:
            add("✘", who, r["row"], "保养项目空着", "写清楚做什么（如 检查油位、更换滤芯）")
        if r["std_raw"] is not None and str(r["std_raw"]).strip() and r["std"] is None:
            add("⚠", who, r["row"], f"标准工时「{r['std_raw']}」不是数字", "只填数字（小时），不要写「小时」「0.5h」")
        elif r["std"] is not None and r["std"] <= 0:
            add("⚠", who, r["row"], "标准工时是 0 或负数", "标准工时用来算总工作量，填 0 会让排班看不出负荷")
        if not r["post"]:
            add("⚠", who, r["row"], "责任岗位空着", "补上岗位（电工、机修、操作工），计划按岗位和人分不下去")
        if len(seen_rule[(r["no"], r["typ"], r["level_raw"], r["item"])]) > 1:
            rows = "、".join(str(x["row"]) for x in seen_rule[(r["no"], r["typ"], r["level_raw"], r["item"])])
            add("⚠", who, r["row"], f"同一设备、同级、同项目重复（第 {rows} 行）",
                "留着会排两遍，删掉重复的那条")

    def rows_txt(rs):
        head = "、".join(str(x) for x in rs[:5])
        return head + (f" 等 {len(rs)} 行" if len(rs) > 5 else "")

    miss_no, unk_no = {}, {}
    for rec in recs:
        if not rec["no"]:
            miss_no.setdefault(rec["name"] or "（没写名称）", []).append(rec["row"])
        elif rec["no"] not in eq_by_no:
            unk_no.setdefault(rec["no"], []).append(rec["row"])
    for name, rs in miss_no.items():
        add("✘", name, rs[0], f"有 {len(rs)} 条保养记录没有设备编号（第 {rows_txt(rs)}）",
            "补上设备编号，不然对不上计划；这台设备在台账里也没有编号，先把台账补上")
    for no, rs in unk_no.items():
        add("⚠", no, rs[0], f"有 {len(rs)} 条记录的设备编号「{no}」在设备台账里没有（第 {rows_txt(rs)}）",
            "核对编号；设备已报废的，记录留着但不要再排计划")

    for rec in recs:
        who = f"{rec['no']} {rec['name']}".strip() or "（没编号）"
        for role, raw in rec["bad"]:
            add("✘", who, rec["row"], f"「{REC_NAME[role]}」认不出日期：{raw}",
                "改成 2025-03-15 这样；只有一条日期列时按完成日期算")
        if rec["level"] is None and rec["level_raw"]:
            add("⚠", who, rec["row"], f"保养级别「{rec['level_raw']}」认不出",
                "写 日/周/月/季/年；级别对不上，记录就匹配不到计划")
        day = rec["done"] or rec["plan"]
        if day and rec["no"] in eq_by_no:
            e = eq_by_no[rec["no"]]
            if e["date"] and day < e["date"]:
                add("✘", who, rec["row"],
                    f"保养日期 {day:%Y-%m-%d} 早于设备启用日期 {e['date']:%Y-%m-%d}",
                    "核对日期是不是写错了年份/月份；设备换过新的把启用日期改成新设备的投用日")
        if day and day > today:
            add("⚠", who, rec["row"], f"保养日期 {day:%Y-%m-%d} 在今天之后",
                "提前记的改回实际完成日期；还没做的先别录")
        if not rec["item"] and rec["level"]:
            add("·", who, rec["row"], "记录只写了级别，没写项目",
                "补上项目才能核对漏项；只写级别的，按「这一级做了」算完成")
    return prob


# ---------- 匹配记录 ----------

def tolerance(r):
    """记录可以比计划日期早 3 天，晚到下一个周期之前；上限 60 天"""
    d = cycle_days(r)
    return 3, int(max(1, min(60, d - 1))) if d else 30


def match_records(tasks_due, recs):
    by_key, lvl_only = {}, {}
    for rec in recs:
        if rec["level"] is None:
            continue
        if rec["item"]:
            by_key.setdefault((rec["no"], rec["level"], rec["item"]), []).append(rec)
        else:
            lvl_only.setdefault((rec["no"], rec["level"]), []).append(rec)
    used, cand = set(), []
    for i, t in enumerate(tasks_due):
        r = t["rule"]
        pool = by_key.get((t["equip"]["no"], r["level"], r["item"]), [])
        if not pool:
            continue
        pre, post = tolerance(r)
        for rec in pool:
            if id(rec) in used:
                continue
            day = rec["done"] or rec["plan"]
            if day is None:
                continue
            if rec["plan"] and rec["plan"] == t["date"]:
                pri, gap = -100000, 0
            else:
                gap = (day - t["date"]).days
                if not (-pre <= gap <= post):
                    continue
                pri = abs(gap) - (1000 if rec["done"] == t["date"] else 0)
            cand.append((pri, i, id(rec), t, rec, gap))
    cand.sort(key=lambda x: (x[0], x[1]))
    got = {}
    for _, i, rid, t, rec, gap in cand:
        if i in got or rid in used:
            continue
        used.add(rid)
        got[i] = (rec, gap)
    # 只写了级别、没写项目的记录：按「这一级整体做了」算，覆盖同设备同级别同一天的整组项目
    for (no, lv), rs in lvl_only.items():
        for rec in rs:
            if id(rec) in used:
                continue
            day = rec["done"] or rec["plan"]
            if day is None:
                continue
            pool = [(abs((t["date"] - day).days), i) for i, t in enumerate(tasks_due)
                    if t["equip"]["no"] == no and t["rule"]["level"] == lv
                    and -3 <= (day - t["date"]).days <= 60]
            if not pool:
                continue
            target = min(pool)[1]
            tdate = tasks_due[target]["date"]
            used.add(id(rec))
            for i, t in enumerate(tasks_due):
                if (t["equip"]["no"] == no and t["rule"]["level"] == lv
                        and t["date"] == tdate and i not in got):
                    got[i] = (rec, (day - tdate).days)
    return got


def calc_rates(tasks_due, recs, today):
    got = match_records(tasks_due, recs)
    done, overdue, missed = [], [], []
    by_group, rec_task = {}, {}
    for i, t in enumerate(tasks_due):
        m = got.get(i)
        ok = bool(m and m[0]["done_ok"] and (m[0]["done"] or m[0]["plan"]))
        if ok:
            done.append((t, m[0]))
        if m:
            rec_task[id(m[0])] = (t, m[1])
        if not ok and t["date"] < today:
            overdue.append({"task": t, "days": (today - t["date"]).days})
        k = (t["equip"]["no"], t["rule"]["level"], t["date"])
        g = by_group.setdefault(k, {"equip": t["equip"], "level": t["rule"]["level"],
                                    "date": t["date"], "done": [], "todo": [], "post": set()})
        (g["done"] if ok else g["todo"]).append(t["rule"]["item"])
        if t["rule"]["post"]:
            g["post"].add(t["rule"]["post"])
    for k, g in by_group.items():
        if g["done"] and g["todo"]:
            missed.append({"equip": g["equip"], "level": g["level"], "date": g["date"],
                           "done": g["done"], "todo": g["todo"], "post": "、".join(sorted(g["post"]))})
    for x in overdue:
        x["is_missed"] = any(x["task"]["rule"]["item"] in m["todo"] for m in missed
                             if m["equip"]["no"] == x["task"]["equip"]["no"]
                             and m["date"] == x["task"]["date"])
    overdue.sort(key=lambda x: (-x["days"], x["task"]["equip"]["no"]))

    def rate(d, n):
        return f"{n / d * 100:.1f}%" if d else "—"

    groups = []
    groups.append({"dim": "总", "name": f"{len({t['equip']['no'] for t in tasks_due})} 台设备",
                   "due": len(tasks_due), "done": len(done), "note": ""})
    for field, label in (("team", "按班组"), ("no", "按设备"), ("typ", "按设备类型")):
        agg = {}
        for t in tasks_due:
            e = t["equip"]
            k = (e["team"] or "（未填班组）") if field == "team" else e[field] or "（未填）"
            agg.setdefault(k, [0, 0])
            agg[k][0] += 1
        for t, _ in done:
            e = t["equip"]
            k = (e["team"] or "（未填班组）") if field == "team" else e[field] or "（未填）"
            agg.setdefault(k, [0, 0])[1] += 1
        for k in sorted(agg, key=lambda x: (-agg[x][0], x)):
            d, n = agg[k]
            groups.append({"dim": label, "name": k, "due": d, "done": n, "note": ""})
    agg = {lv: [0, 0] for lv in LEVELS}
    for t in tasks_due:
        agg[t["rule"]["level"]][0] += 1
    for t, _ in done:
        agg[t["rule"]["level"]][1] += 1
    for lv in LEVELS:
        d, n = agg[lv]
        if d:
            groups.append({"dim": "按级别", "name": f"{lv}保养", "due": d, "done": n, "note": ""})

    covers = {}
    for t, rec in done:
        covers[id(rec)] = covers.get(id(rec), 0) + 1
    detail = []
    for rec in recs:
        if id(rec) in rec_task:
            t, gap = rec_task[id(rec)]
            note = f"晚 {gap} 天" if gap > 0 else (f"早 {-gap} 天" if gap < 0 else "按计划日")
            if not rec["item"] and covers.get(id(rec), 0) > 1:
                note += f"；只写了级别，按整组完成算，覆盖 {covers[id(rec)]} 条计划"
            detail.append({"rec": rec, "match": "已匹配计划", "note": f"{note}；计划 {t['date']:%Y-%m-%d}"})
        else:
            detail.append({"rec": rec, "match": "没匹配上计划",
                           "note": "日期不在计划窗口内，或级别/项目与规则对不上"})
    return done, overdue, missed, groups, detail, got


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-06-30 这样")
        return d
    return date.today()


def window(a, today, default_start, default_end):
    s = parse_date(a.start) if getattr(a, "start", None) else None
    e = parse_date(a.end) if getattr(a, "end", None) else None
    if getattr(a, "start", None) and s is None:
        raise hk.UserError("--start 要写成 2026-01-01 这样")
    if getattr(a, "end", None) and e is None:
        raise hk.UserError("--end 要写成 2026-03-31 这样")
    s = s or default_start
    e = e or default_end
    if s > e:
        raise hk.UserError(f"起始日期 {s} 晚于结束日期 {e}：两个对调一下")
    if (e - s).days > 3660:
        raise hk.UserError("期间超过 10 年：缩短一点，或分段排")
    return s, e


def load_all(a, need_rec=False):
    fe = hk.need_file(a.equip, ".xlsx", ".xlsm", ".csv", ".xls")
    fr = hk.need_file(a.rules, ".xlsx", ".xlsm", ".csv", ".xls")
    equip, ecols, esheet = load_equipment(fe, getattr(a, "sheet_equip", None))
    rules, rcols, rsheet = load_rules(fr, getattr(a, "sheet_rule", None))
    recs, recols, recsheet, frec = [], {}, "", None
    if getattr(a, "recs", None):
        frec = hk.need_file(a.recs, ".xlsx", ".xlsm", ".csv", ".xls")
        recs, recols, recsheet = load_records(frec, getattr(a, "sheet_rec", None))
    elif need_rec:
        raise hk.UserError("这个命令要保养记录：第三个文件写上（设备台账 保养规则 保养记录）")
    return (fe, esheet, equip, ecols), (fr, rsheet, rules, rcols), (frec, recsheet, recs, recols)


def cmd_plan(a):
    today = base_date(a)
    start, end = window(a, today, today, add_months(today, 3) - timedelta(days=1))
    (fe, esheet, equip, ecols), (fr, rsheet, rules, rcols), _ = load_all(a)
    tasks, skipped, dup = build_plan(equip, rules, start, end, a.workday_only)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "设备保养计划.xlsx")
    doc = hk.new_path(out_dir / "设备点检表.docx")
    src = f"{fe.name}「{esheet}」/ {fr.name}「{rsheet}」"
    plan_xlsx(xls, tasks, equip, skipped, start, end, a.workday_only, src)
    checklist_docx(doc, tasks, a.level, start, end, src, skipped)

    lv_n = {lv: sum(1 for t in tasks if t["rule"]["level"] == lv) for lv in LEVELS}
    total_h = sum(t["hours"] for t in tasks)
    print(f"读表：{fe.name}「{esheet}」{len(equip)} 台设备；{fr.name}「{rsheet}」{len(rules)} 条规则")
    print("认出设备台账 " + str(len(ecols)) + " 列：" +
          "、".join(EQUIP_NAME[r] for r in EQUIP_ORDER if r in ecols))
    print("认出保养规则 " + str(len(rcols)) + " 列：" +
          "、".join(RULE_NAME[r] for r in RULE_ORDER if r in rcols))
    print(f"\n计划期间 {start:%Y-%m-%d} ~ {end:%Y-%m-%d}（{(end - start).days + 1} 天），"
          f"周末：{'只排工作日（日级跳过，其余顺延）' if a.workday_only else '照排'}")
    print(f"生成 {len(tasks)} 条任务：" + "、".join(f"{lv} {lv_n[lv]}" for lv in LEVELS) +
          f"；标准工时合计 {num(total_h)} 小时")
    if skipped:
        print(f"不排计划 {len(skipped)} 台（停用/闲置/报废）：" +
              "、".join(f"{e['no'] or '（没编号）'} {e['name']}（{e['status']}）" for e in skipped))
    if dup:
        print(f"周末顺延后有 {dup} 条落在同一天同一项目，已合并")

    team = {}
    for t in tasks:
        k = t["equip"]["team"] or "（未填班组）"
        x = team.setdefault(k, [0, 0.0])
        x[0] += 1
        x[1] += t["hours"]
    if team:
        print("\n按班组：")
        print_table(["责任班组", "任务数", "工时"],
                    [[k, v[0], num(v[1])] for k, v in sorted(team.items(), key=lambda kv: -kv[1][0])])

    by_month = {}
    for t in tasks:
        k = (t["date"].year, t["date"].month)
        by_month[k] = by_month.get(k, 0) + 1
    if by_month:
        print("\n按月份：" + "　".join(f"{y}-{m:02d} {n} 条" for (y, m), n in sorted(by_month.items())))

    pages = len({t["equip"]["no"] for t in tasks if t["rule"]["level"] == a.level})
    print(f"\n已存：{xls}")
    if pages:
        print(f"已存：{doc}（{a.level}点检表，{pages} 台设备，一台一页）")
    else:
        print(f"已存：{doc}（没有 {a.level} 级项目，只有使用说明和设备清单；"
              f"要出别的级别用 --level 周/月/季/年）")
    if tasks:
        first = tasks[0]
        print(f"第一条：{first['wo']}　{first['equip']['no']} {first['equip']['name']}　"
              f"{first['rule']['level']}·{first['rule']['item']}　{first['date']:%Y-%m-%d}")
    return 0


def cmd_record(a):
    today = base_date(a)
    start, end = window(a, today, today - timedelta(days=30), today)
    (fe, esheet, equip, ecols), (fr, rsheet, rules, rcols), (frec, recsheet, recs, recols) = \
        load_all(a, need_rec=True)
    if not recs:
        raise hk.UserError(f"保养记录 {frec.name}「{recsheet}」里一条记录也没读到：检查表头下面是不是空着")
    tasks, skipped, dup = build_plan(equip, rules, start, end, a.workday_only)
    due = [t for t in tasks if t["date"] <= today]
    done, overdue, missed, groups, detail, _ = calc_rates(due, recs, today)
    groups[0]["note"] = f"逾期 {len(overdue)} 条、漏项 {len(missed)} 组"

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "保养完成率.xlsx")
    tol_note = "按设备+级别+项目匹配，完成日期可早 3 天、晚到下一个周期之前（最多 60 天），一条记录只用一次"
    rate_xlsx(xls, groups, overdue, missed, detail, today, start, end,
              f"{fe.name} / {fr.name} / {frec.name}", tol_note)

    rate = len(done) / len(due) * 100 if due else 0
    print(f"读表：{fe.name} {len(equip)} 台设备；{fr.name} {len(rules)} 条规则；"
          f"{frec.name}「{recsheet}」{len(recs)} 条记录")
    print(f"统计区间 {start:%Y-%m-%d} ~ {end:%Y-%m-%d}，基准日 {today:%Y-%m-%d}（只核对计划日期不晚于基准日的）")
    print(f"\n计划应做 {len(due)} 条，实际完成 {len(done)} 条，完成率 {rate:.1f}%")
    print(f"逾期未做 {len(overdue)} 条" +
          (f"（最久 {overdue[0]['days']} 天：{overdue[0]['task']['equip']['no']} "
           f"{overdue[0]['task']['rule']['item']}）" if overdue else "") +
          f"；漏项 {len(missed)} 组")

    print("\n按班组：")
    rows = [[g["name"], g["due"], g["done"], f"{g['done'] / g['due'] * 100:.1f}%" if g["due"] else "—"]
            for g in groups if g["dim"] == "按班组"]
    if rows:
        print_table(["责任班组", "应做", "完成", "完成率"], rows)
    else:
        print("  （没有按班组的任务）")

    if overdue:
        print("\n逾期（超过 5 条的只列前 5 条，全部见 Excel）：")
        print_table(["设备", "级别", "项目", "计划日期", "逾期天数", "班组"],
                    [[f"{x['task']['equip']['no']} {x['task']['equip']['name']}",
                      x["task"]["rule"]["level"], x["task"]["rule"]["item"],
                      f"{x['task']['date']:%Y-%m-%d}", x["days"], x["task"]["equip"]["team"]]
                     for x in overdue[:5]])
    if missed:
        print("\n漏项（同一次保养只做了一部分）：")
        for m in missed[:5]:
            print(f"  {m['equip']['no']} {m['level']} {m['date']:%Y-%m-%d}："
                  f"做了 {'、'.join(m['done'])}；漏了 {'、'.join(m['todo'])}")
    stray = [d for d in detail if d["match"] != "已匹配计划"]
    if stray:
        print(f"\n有 {len(stray)} 条记录没匹配上计划（日期不在窗口、级别或项目对不上），明细见 Excel「记录明细」")
    print(f"\n已存：{xls}")
    return 0


def cmd_check(a):
    today = base_date(a)
    (fe, esheet, equip, ecols), (fr, rsheet, rules, rcols), (frec, recsheet, recs, recols) = load_all(a)
    prob = validate(equip, rules, recs, today)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"保养数据检查：{fe.name}「{esheet}」{len(equip)} 台设备；"
          f"{fr.name}「{rsheet}」{len(rules)} 条规则" +
          (f"；{frec.name}「{recsheet}」{len(recs)} 条记录" if frec else "；没带保养记录（第三个文件）"))
    if "no" not in ecols:
        print("  ✘ 设备台账缺「设备编号」列")
    if "level" not in rcols:
        print("  ✘ 保养规则缺「保养级别」列")
    print()

    def dump(items_, tag, head):
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, who, rn, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {who}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话计划排不出来，或者排出来是错的")
    print()
    dump(warn, "⚠", "留意：数据缺口，先补上再排计划")
    print()
    if info:
        dump(info, "·", "看情况：提醒一下，不算错")
        print()

    print(f"合计：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 plan / record；不然计划条数和完成率都不对。")
    else:
        print("✘ 没有；可以跑 plan 出计划和点检表。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)

    def dt(days=0):
        return today + timedelta(days=int(days))

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)

    equip = [
        ["CT-001", "数控车床 1 号", "数控机床", "机加工车间", "机加工一班", dt(-900), "在用"],
        ["CT-002", "数控车床 2 号", "数控机床", "机加工车间", "机加工一班", dt(-720), "在用"],
        ["CT-003", "加工中心 1 号", "数控机床", "机加工车间", "机加工二班", dt(-540), "在用"],
        ["AC-001", "螺杆空压机 1 号", "空压机", "动力站", "设备维修班", dt(-1200), "在用"],
        ["AC-002", "螺杆空压机 2 号", "空压机", "动力站", "设备维修班", dt(-300), "备用"],
        ["CR-001", "桥式起重机 5 吨", "桥式起重机", "装配车间", "装配班", dt(-1500), "在用"],
        ["CR-002", "桥式起重机 10 吨", "桥式起重机", "装配车间", "装配班", dt(-800), "闲置"],
        ["FL-001", "电动叉车 3 吨", "叉车", "成品库", "仓储班", dt(-650), "在用"],
        ["", "砂轮机（编号待补）", "砂轮机", "机加工车间", "机加工一班", dt(-200), "在用"],
        ["CT-004", "数控车床 3 号", "数控机床", "机加工车间", "机加工一班", dt(-120), "在用"],
    ]

    rules = [
        ["", "数控机床", "日", "清洁导轨、检查油位", 1, None, 0.2, "操作工", "导轨无油污，油标在上下限之间"],
        ["", "数控机床", "周", "检查主轴皮带、紧固地脚", 7, None, 0.5, "机修工", "皮带无裂纹，地脚力矩达标"],
        ["", "数控机床", "月", "检查精度、更换切削液", 30, None, 2.0, "机修工", "定位精度 ≤0.02mm；切削液浓度 6%–8%"],
        ["", "数控机床", "季", "电气柜除尘、紧固接线", 90, None, 3.0, "电工", "柜内无积尘，端子无松动发热"],
        ["", "数控机床", "年", "精度检定、导轨刮研", None, 12, 16.0, "设备工程师", "按精度检定报告判定"],
        ["", "空压机", "日", "检查油位、排放冷凝水", 1, None, 0.2, "操作工", "油位在视镜 1/2 以上，储气罐无积水"],
        ["", "空压机", "周", "清洗空气滤芯", 7, None, 0.5, "机修工", "滤芯无破损，压差 ≤0.1MPa"],
        ["", "空压机", "月", "检查安全阀、压力表", 30, None, 1.0, "设备维修班", "安全阀每年校验有效；表针归零"],
        ["", "空压机", "年", "更换润滑油、油分芯", None, 12, 4.0, "设备维修班", "按厂家 8000 小时保养规程"],
        ["", "桥式起重机", "日", "检查限位、制动、钢丝绳", 1, None, 0.3, "操作工", "限位可靠，制动无滑钩，钢丝绳断丝 <10%"],
        ["", "桥式起重机", "月", "检查滑轮、吊钩、轨道", 30, None, 2.0, "机修工", "吊钩无裂纹，轨道无啃轨"],
        ["", "桥式起重机", "年", "法定检验配合、全面检修", None, 12, 8.0, "设备工程师", "检验合格证在有效期内"],
        ["", "叉车", "日", "检查刹车、喇叭、电量", 1, None, 0.2, "叉车司机", "刹车有效，喇叭响，电量 >20%"],
        ["", "叉车", "周", "检查门架、链条润滑", 7, None, 0.5, "机修工", "链条润滑良好，门架升降平稳"],
        ["", "叉车", "月", "检查电瓶、轮胎", 30, None, 1.0, "机修工", "电瓶液面正常，轮胎磨损 <50%"],
        ["", "砂轮机", "日", "检查砂轮片、防护罩", 1, None, 0.2, "操作工", "砂轮无裂纹，防护罩完好"],
        ["CT-003", "", "季", "主轴冷却系统清洗", 90, None, 2.5, "机修工", "冷却液流量正常，无渗漏"],
        ["", "数控机床", "半月", "检查刀库换刀", 15, None, 0.8, "机修工", "换刀无卡刀"],
        ["", "数控机床", "月", "检查液压系统压力", 30, None, 0.5, "机修工", "液压压力 4–6MPa"],
        ["", "数控机床", "月", "检查润滑泵", 0, None, 0.5, "机修工", "润滑泵出油正常"],
        ["", "注塑机", "月", "加热圈检查", 30, None, 1.5, "机修工", "加热圈电流正常"],
        ["CT-004", "", "周", "刀塔清洁", 7, None, 0.4, "操作工", "刀塔无铁屑"],
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "设备台账"
    ws["A1"] = "示例设备台账（编号、日期都是编的，只用来试 plan / record / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["设备编号", "设备名称", "设备类型", "车间/产线", "责任班组", "启用日期", "状态"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(equip, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 6:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([12, 20, 14, 14, 12, 12, 8], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"
    eq_out = hk.new_path(out_dir / "设备台账.xlsx")
    wb.save(str(eq_out))

    wb = Workbook()
    ws = wb.active
    ws.title = "保养规则"
    ws["A1"] = "示例保养规则（设备编号和设备类型填一个就行；周期空着按级别默认）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["设备编号", "设备类型", "保养级别", "保养项目", "周期天数", "按月", "标准工时", "责任岗位", "标准"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(rules, 3):
        for j, v in enumerate(row, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([10, 12, 9, 26, 9, 7, 9, 12, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "D3"
    ru_out = hk.new_path(out_dir / "保养规则.xlsx")
    wb.save(str(ru_out))

    # 保养记录：把最近 30 天该做的任务展开，造一份「大部分做了、少数没做」的记录
    eq_objs = [{"no": r[0], "name": r[1], "typ": r[2], "shop": r[3], "team": r[4],
                "date": r[5], "status": r[6], "status_kind": status_kind(r[6])} for r in equip]
    rule_objs = []
    for r in rules:
        cyc = r[4] if r[4] not in (None, "") else (f"{r[5]}个月" if r[5] else None)
        days, months, _bad = parse_cycle(cyc)
        rule_objs.append({"no": r[0], "typ": r[1], "level": level_of(r[2]), "item": r[3],
                          "days": days, "months": months, "std": r[6], "post": r[7], "text": r[8]})
    tasks, _, _ = build_plan(eq_objs, rule_objs, today - timedelta(days=30), today, False)
    groups = {}
    for t in tasks:
        groups.setdefault((t["equip"]["no"], t["rule"]["level"], t["date"]), []).append(t)
    multi = sorted(k for k, v in groups.items() if len(v) >= 2)
    drop = groups[multi[0]][-1] if multi else None

    people = ("张伟", "李强", "王军", "赵磊", "孙涛")
    recs, skipped_tasks, undone = [], 0, 0
    for i, t in enumerate(tasks):
        if t is drop or i % 11 == 0:
            skipped_tasks += 1
            continue
        res = "完成"
        if i % 53 == 0:
            res, undone = "未完成", undone + 1
        recs.append([t["equip"]["no"], t["equip"]["name"], t["rule"]["level"], t["rule"]["item"],
                     t["date"], t["date"], res, people[i % len(people)]])
    # 故意留的一条：日期早于设备启用日
    recs.append(["CR-001", "桥式起重机 5 吨", "日", "检查限位、制动、钢丝绳", dt(-1600), dt(-1600), "完成", "孙涛"])

    wb = Workbook()
    ws = wb.active
    ws.title = "保养记录"
    ws["A1"] = "示例保养记录（设备、级别、项目要对得上保养规则；故意留了几处问题）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["设备编号", "设备名称", "保养级别", "保养项目", "计划日期", "完成日期", "结果", "保养人"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(recs, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j in (5, 6):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([11, 18, 9, 26, 12, 12, 8, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"
    rec_out = hk.new_path(out_dir / "保养记录.xlsx")
    wb.save(str(rec_out))

    print(f"已存：{eq_out}（{len(equip)} 台设备）")
    print(f"已存：{ru_out}（{len(rules)} 条规则）")
    print(f"已存：{rec_out}（{len(recs)} 条记录）")
    print("\n故意留了 4 处问题，用来试 check 能不能找出来：")
    print("  1. 最后一行设备没写编号（砂轮机）")
    print("  2. 数控机床「检查润滑泵」周期写成 0，排不出计划")
    print("  3. 数控机床「检查刀库换刀」级别写成「半月」，认不出")
    print("  4. 桥式起重机 5 吨的保养记录日期（" + f"{dt(-1600):%Y-%m-%d}" +
          "）早于设备启用日期（" + f"{dt(-1500):%Y-%m-%d}" + "）")
    print("\n另外：「注塑机」这类规则在设备台账里没有对应设备，check 会报；"
          "CR-002 状态是闲置，不排计划。")
    print(f"\n保养记录是最近 30 天该做的任务里造出来的：{len(recs)} 条，"
          f"漏做 {skipped_tasks} 条（会算逾期）、未完成 {undone} 条，另有 1 处漏项"
          "（数控车床的「月」级两个项目只录了一个）。")
    print("\n接着跑：plan 设备台账.xlsx 保养规则.xlsx --start 2026-01-01 --end 2026-03-31")
    print("　　　　check 设备台账.xlsx 保养规则.xlsx 保养记录.xlsx")
    print("　　　　record 设备台账.xlsx 保养规则.xlsx 保养记录.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读设备台账和规则、能写计划 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写点检表 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    try:
        import hk_route
        try:
            n = len(hk_route.routes())
            print(f"公共库 hk_route：在（{n} 条转接路由，find / list / doctor 用它）")
        except Exception:  # noqa: BLE001
            print("公共库 hk_route：在（routes.json 读不到，find / list 用不了）")
    except ImportError:
        ok = False
        print("公共库 hk_route 找不到：本机跑时设 PYTHONPATH 到技能目录的 ../_common")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    # 本机用 PYTHONPATH 跑时，公共库算出来的 ROOT 是 skills/，找不到本技能的 routes.json；
    # 打包后 hk_route.py 就在 scripts/ 里，这段不会生效。
    if not (hk.ROOT / "references" / "routes.json").is_file():
        here = Path(__file__).resolve().parent.parent
        if (here / "references" / "routes.json").is_file():
            hk.ROOT = here
    p = argparse.ArgumentParser(prog="mp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def files(c, rec_required=None):
        c.add_argument("equip", help="设备台账 Excel")
        c.add_argument("rules", help="保养规则 Excel")
        if rec_required is True:
            c.add_argument("recs", help="保养记录 Excel")
        elif rec_required is False:
            c.add_argument("recs", nargs="?", help="保养记录 Excel（可选）")

    def common(c):
        c.add_argument("--sheet-equip", help="设备台账用哪张工作表")
        c.add_argument("--sheet-rule", help="保养规则用哪张工作表")
        c.add_argument("--sheet-rec", help="保养记录用哪张工作表")

    c = s.add_parser("plan", help="按期间排保养计划，出计划 Excel 和点检表 Word")
    files(c, None)
    common(c)
    c.add_argument("--start", help="计划起始日（默认今天）")
    c.add_argument("--end", help="计划结束日（默认今天 + 3 个月）")
    c.add_argument("--workday-only", action="store_true", help="周末不排：日级跳过，周/月/季/年顺延到周一")
    c.add_argument("--level", default="日", choices=LEVELS, help="点检表用哪个级别（默认 日）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天）")

    c = s.add_parser("record", help="读保养记录，算完成率、逾期和漏项")
    files(c, True)
    common(c)
    c.add_argument("--start", help="核对起始日（默认 3 个月前）")
    c.add_argument("--end", help="核对结束日（默认今天）")
    c.add_argument("--workday-only", action="store_true", help="排计划时周末不排，和 plan 保持一致")
    c.add_argument("--out-dir")
    c.add_argument("--today", help="基准日（默认今天）")

    c = s.add_parser("check", help="查设备台账、保养规则和记录的数据质量")
    files(c, False)
    common(c)
    c.add_argument("--today")

    c = s.add_parser("sample", help="造示例设备台账、保养规则和保养记录，故意留 4 处问题")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")
    c.add_argument("--today")

    return hk.run(p, {"plan": cmd_plan, "record": cmd_record, "check": cmd_check,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
