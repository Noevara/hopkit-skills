"""项目甘特图·排期：读 Excel 任务表（任务名称、开始、结束/工期、前置任务、负责人、部门、进度），
查结束早于开始、前置任务不存在、依赖成环、前置结束晚于本任务开始、同一负责人同一天被排多个任务、
周末/节假日排活；算关键路径（最长链）和每人每日负载，出《甘特图.xlsx》（按日一列、色块画时间条）
和《排期表.docx》（任务清单、关键路径、资源冲突、建议调整）。全部本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from collections import Counter, defaultdict, deque
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# 开发/自测时用 PYTHONPATH=../_common 找到 hk_route，它会把 _common 的上一级当技能目录，
# 找不到本技能的 references/routes.json。这里按脚本位置修正一次；打包后 hk_route 就在 scripts/ 里，不受影响。
_SKILL_ROOT = Path(__file__).resolve().parent.parent
if (_SKILL_ROOT / "references" / "routes.json").is_file():
    hk.ROOT = _SKILL_ROOT

WEEK_CN = "一二三四五六日"
LEVEL = {"✘": 0, "⚠": 1}

ROLE_NAME = {"task": "任务", "start": "开始", "end": "结束", "dur": "工期",
             "pred": "前置任务", "owner": "负责人", "dept": "部门/资源", "prog": "进度"}
ROLE_ORDER = ["task", "start", "end", "dur", "pred", "owner", "dept", "prog"]

ALIASES = {
    "task": ["任务名称", "任务名", "工作任务", "工作项", "工作内容", "任务", "事项", "活动",
             "task", "name", "activity"],
    "start": ["计划开始日期", "计划开始", "开始日期", "开始时间", "起始日期", "起始时间", "开始",
              "start", "begin"],
    "end": ["计划完成日期", "计划结束日期", "计划结束", "计划完成", "结束日期", "完成日期",
            "结束时间", "完成时间", "截止日期", "截止时间", "结束", "完成", "end", "finish", "due"],
    "dur": ["工期(天)", "工期（天）", "工期", "持续天数", "持续时长", "天数", "时长", "工作日",
            "duration", "days"],
    "pred": ["前置任务", "前置工作", "前序任务", "前置事项", "依赖任务", "紧前任务", "前置",
             "依赖", "predecessor", "depends", "dependency"],
    "owner": ["负责人", "责任人", "执行人", "经办人", "认领人", "owner", "assignee", "assign"],
    "dept": ["部门/资源", "部门/资源名称", "所属部门", "部门", "资源", "团队", "小组", "组别",
             "dept", "team", "resource"],
    "prog": ["完成进度", "完成度", "完成比例", "完成率", "进度", "percent", "progress"],
}
KIND_ORDER = {"日期": 0, "依赖": 1, "资源": 2, "休息日": 3, "数据": 4}


# ---------- 通用小工具 ----------

def dw(s):
    """显示宽度：中文和 ✘⚠✔ 这类符号算 2"""
    return sum(2 if (unicodedata.east_asian_width(c) in "WF" or c in "✘⚠✔") else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max(dw(h), *(dw(r[i]) for r in rows)) if rows else dw(h) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i]) for i, v in enumerate(r)))


def fmt_day(d):
    return "—" if not d else d.strftime("%Y-%m-%d")


def fmt_md(d):
    return "—" if not d else f"{d.month}/{d.day}"


def day_span(a, b):
    """闭区间 [a, b] 的每一天"""
    d = a
    while d <= b:
        yield d
        d += timedelta(days=1)


def prev_workday(d, holidays):
    d -= timedelta(days=1)
    while d.weekday() >= 5 or d in holidays:
        d -= timedelta(days=1)
    return d


def next_workday(d, holidays):
    d += timedelta(days=1)
    while d.weekday() >= 5 or d in holidays:
        d += timedelta(days=1)
    return d


def is_off(d, holidays):
    return d.weekday() >= 5 or d in holidays


def off_label(d, holidays):
    if d in holidays:
        return "节假日"
    return "周六" if d.weekday() == 5 else "周日"


# ---------- 认表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers):
    """按表头认列：先精确匹配，再按最长别名匹配（「完成度」不会被认成「完成」）"""
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in ROLE_ORDER:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in [norm(a) for a in ALIASES[role]]:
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
            hit = [a for a in ALIASES[role] if norm(a) in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def find_header(rows):
    best = (0, None, {})
    for i, r in enumerate(rows[:12]):
        cols = detect_columns(r)
        score = len(cols) + (2 if "task" in cols else 0) + (2 if ("start" in cols or "end" in cols) else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


# ---------- 认日期、工期、进度 ----------

def parse_date(v):
    """返回 (年, 月, 日)，年可能是 None（只写了 12/1）；认不出返回 None。
    认：Excel 日期、Excel 序列号、2026-12-01、2026/12/1、2026.12.1、2026年12月1日、12/1、12月1日、20261201。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return (v.year, v.month, v.day)
    if isinstance(v, date):
        return (v.year, v.month, v.day)
    if isinstance(v, (int, float)):
        x = int(v)
        s = str(x)
        if len(s) == 8 and 19000101 <= x <= 21001231:
            t = (int(s[:4]), int(s[4:6]), int(s[6:]))
            return t if valid_date(*t) else None
        if 20000 <= x <= 80000:
            try:
                from openpyxl.utils.datetime import from_excel
                d = from_excel(x)
                return (d.year, d.month, d.day)
            except Exception:  # noqa: BLE001
                return None
        return None
    s = str(v).strip().replace("　", " ")
    if not s:
        return None
    s = re.split(r"[ T]", s)[0]
    s = s.replace("年", "-").replace("月", "-").replace("日", "").replace("号", "")
    s = s.replace("/", "-").replace(".", "-")
    m = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        t = (int(m.group(1)), int(m.group(2)), int(m.group(3)))
        return t if valid_date(*t) else None
    m = re.fullmatch(r"(\d{2})-(\d{1,2})-(\d{1,2})", s)
    if m:
        t = (2000 + int(m.group(1)), int(m.group(2)), int(m.group(3)))
        return t if valid_date(*t) else None
    m = re.fullmatch(r"(\d{1,2})-(\d{1,2})", s)
    if m:
        t = (None, int(m.group(1)), int(m.group(2)))
        return t if valid_date(2000, t[1], t[2]) else None
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})", s)
    if m:
        t = (int(m.group(1)), int(m.group(2)), int(m.group(3)))
        return t if valid_date(*t) else None
    return None


def valid_date(y, m, d):
    try:
        date(y, m, d)
        return True
    except ValueError:
        return False


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("天", "").replace("个", "")
    s = s.replace("工作日", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    m = re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s)
    return float(s) if m else None


def parse_progress(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        x = float(v)
        return x * 100 if 0 <= x <= 1 else (x if 0 <= x <= 100 else None)
    s = str(v).strip()
    if not s:
        return None
    if "未开始" in s or "没开始" in s:
        return 0.0
    if "完成" in s and "未" not in s:
        return 100.0
    has_pct = "%" in s or "％" in s
    x = to_num(s.replace("%", "").replace("％", ""))
    if x is None:
        return None
    if has_pct:
        return x * 100 if x <= 1 else x
    return x * 100 if 0 <= x <= 1 else (x if 0 <= x <= 100 else None)


# ---------- 读表 ----------

def read_table(f, sheet=None):
    """读成二维表 + 表头行 + 认出的列 + 表名 + 节假日原始值"""
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        rows = [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]
        if not rows:
            raise hk.UserError("这个 CSV 是空的")
        hr, cols = find_header(rows)
        return rows, hr, cols, "CSV", []
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：先用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        names = [sheet] if sheet else list(wb.sheetnames)
        if sheet and sheet not in wb.sheetnames:
            raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(wb.sheetnames)}")
        best = None
        for name in names:
            ws = wb[name]
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            if len(rows) > 20000:
                rows = rows[:20000]
            if not rows:
                continue
            hr, cols = find_header(rows)
            score = len(cols) + (3 if "task" in cols else 0) + (2 if ("start" in cols or "end" in cols) else 0)
            if best is None or score > best[0]:
                best = (score, name, rows, hr, cols)
        if best is None:
            raise hk.UserError("这个 Excel 是空的")
        _, name, rows, hr, cols = best
        holidays_raw = []
        for hn in wb.sheetnames:
            if "节假日" in hn or "假日" in hn:
                for r in wb[hn].iter_rows(values_only=True):
                    for v in r:
                        if parse_date(v):
                            holidays_raw.append(parse_date(v))
        return rows, hr, cols, name, holidays_raw
    finally:
        wb.close()


def parse_recs(rows, hrow, cols):
    recs, skipped = [], 0
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx] or []
        if all(c is None or str(c).strip() == "" for c in r):
            continue

        def cell(role):
            i = cols.get(role)
            return r[i] if i is not None and i < len(r) else None

        name = str(cell("task") or "").strip()
        if not name or re.fullmatch(r"(合\s*计|总\s*计|小\s*计|平均)", name):
            skipped += 1
            continue
        raw_s, raw_e = cell("start"), cell("end")
        rec = {
            "row": idx + 1, "name": name, "owner": str(cell("owner") or "").strip(),
            "dept": str(cell("dept") or "").strip(), "preds": [],
            "_s": parse_date(raw_s), "_e": parse_date(raw_e),
            "raw_s": raw_s, "raw_e": raw_e, "raw_dur": to_num(cell("dur")),
            "prog": parse_progress(cell("prog")), "start": None, "end": None, "dur": None,
        }
        pv = cell("pred")
        if pv is not None:
            rec["preds"] = [x.strip() for x in re.split(r"[,，、;；|\n]+", str(pv)) if x.strip()]
        recs.append(rec)
    return recs, skipped


def resolve_dates(recs, anchor, holidays_raw):
    """给不带年份的日期补年份：优先 --start 的年份，其次表里带年份的日期，最后用今年。
    跨年自动处理：12/28 开始、1/2 结束 → 结束算下一年。"""
    explicit = [t[0] for r in recs for t in (r["_s"], r["_e"]) if t and t[0]]
    if anchor:
        year = anchor.year
    elif explicit:
        year = Counter(explicit).most_common(1)[0][0]
    else:
        year = date.today().year
    holidays = set()
    for t in holidays_raw:
        y = t[0] or year
        if valid_date(y, t[1], t[2]):
            holidays.add(date(y, t[1], t[2]))
    for r in recs:
        s, e = r["_s"], r["_e"]
        if s and not s[0]:
            s = (year, s[1], s[2])
        if e and not e[0]:
            ey = year
            if s and e[1] < s[1]:
                ey = s[0] + 1
            e = (ey, e[1], e[2])
        r["start"] = date(*s) if s and valid_date(*s) else None
        r["end"] = date(*e) if e and valid_date(*e) else None
    return year, holidays


# ---------- 检查 ----------

def add(issues, level, kind, who, msg, fix=""):
    issues.append({"level": level, "kind": kind, "who": who, "msg": msg, "fix": fix})


def check_dates(recs, issues):
    for r in recs:
        bad_s = r["raw_s"] not in (None, "") and r["_s"] is None
        bad_e = r["raw_e"] not in (None, "") and r["_e"] is None
        for raw, side in ((r["raw_s"], "开始"), (r["raw_e"], "结束")):
            if raw not in (None, "") and parse_date(raw) is None:
                add(issues, "✘", "日期", r["name"], f"{side}日期认不出：「{raw}」",
                    f"把「{r['name']}」的{side}日期改成 2026-12-01、2026/12/1、12/1 或 12月1日 这种写法；"
                    f"Excel 里存成文本的日期也认。")
        if not r["start"] and not r["end"]:
            if r["raw_dur"]:
                continue
            if bad_s or bad_e:
                continue
            what = f"第 {r['row']} 行"
            add(issues, "✘", "日期", r["name"],
                f"没有开始也没有结束日期，也没填工期（{what}）",
                f"把「{r['name']}」的开始、结束或工期补上，否则画不进甘特图。")
            continue
        if r["start"] and r["end"] and r["end"] < r["start"]:
            d = (r["start"] - r["end"]).days
            add(issues, "✘", "日期", r["name"],
                f"结束 {fmt_day(r['end'])} 早于开始 {fmt_day(r['start'])}（结束比开始早 {d} 天）",
                f"「{r['name']}」多半是两个日期填反了，换过来是 {fmt_day(r['end'])}–{fmt_day(r['start'])}"
                f"（{(r['start'] - r['end']).days + 1} 天）；如果不是填反，按实际工期重填。")
        if r["start"] and not r["end"] and not bad_e:
            if r["raw_dur"]:
                r["end"] = r["start"] + timedelta(days=max(int(round(r["raw_dur"])) - 1, 0))
            else:
                add(issues, "✘", "日期", r["name"], "只有开始日期，没有结束日期也没有工期",
                    f"给「{r['name']}」补上结束日期或工期（天）。")
        if r["end"] and not r["start"] and not bad_s:
            if r["raw_dur"]:
                r["start"] = r["end"] - timedelta(days=max(int(round(r["raw_dur"])) - 1, 0))
            else:
                add(issues, "✘", "日期", r["name"], "只有结束日期，没有开始日期也没有工期",
                    f"给「{r['name']}」补上开始日期或工期（天）。")
        if r["start"] and r["end"] and r["end"] >= r["start"]:
            r["dur"] = (r["end"] - r["start"]).days + 1
            if r["raw_dur"] and int(round(r["raw_dur"])) != r["dur"]:
                add(issues, "⚠", "数据", r["name"],
                    f"工期填 {int(round(r['raw_dur']))} 天，按开始/结束算是 {r['dur']} 天",
                    f"统一口径：要么把「{r['name']}」的工期改成 {r['dur']}，要么调整日期；本报告按日期算。")


def check_preds(recs, issues):
    names = {r["name"] for r in recs}
    dup = Counter(r["name"] for r in recs)
    for n, c in dup.items():
        if c > 1:
            add(issues, "⚠", "数据", n, f"有 {c} 行都叫「{n}」，依赖按名字匹配会分不清是哪一行",
                f"给重复的「{n}」加区分，比如「{n}（一期）」「{n}（二期）」。")
    for r in recs:
        for p in r["preds"]:
            if p not in names:
                add(issues, "✘", "依赖", r["name"], f"前置任务「{p}」在表里找不到",
                    f"「{r['name']}」的前置「{p}」：要么补一行这个任务，要么把前置改成表里的原任务名。")


def find_cycles(recs):
    names = [r["name"] for r in recs]
    preds = {r["name"]: [p for p in r["preds"] if p in set(names)] for r in recs}
    color, stack, out = {}, [], []

    def dfs(u):
        color[u] = 1
        stack.append(u)
        for v in preds.get(u, []):
            if v not in color:
                dfs(v)
            elif color[v] == 1 and v in stack:
                out.append(stack[stack.index(v):])
        stack.pop()
        color[u] = 2

    for n in names:
        if n not in color:
            dfs(n)
    seen, uniq = set(), []
    for c in out:
        k = frozenset(c)
        if k not in seen:
            seen.add(k)
            uniq.append(c)
    return uniq


def check_cycles(cycles, issues):
    for c in cycles:
        ring = " → ".join(c + [c[0]])
        add(issues, "✘", "依赖", c[0], f"依赖成环：{ring}",
            f"{ring} 互为前置，永远排不出来：删掉其中一条依赖（一般是后加的那条），"
            f"或把「{c[0]}」拆成两个阶段。")


def check_order(recs, issues):
    by = {r["name"]: r for r in recs}
    for r in recs:
        if not (r["start"] and r["end"] and r["end"] >= r["start"]):
            continue
        for p in r["preds"]:
            pr = by.get(p)
            if not pr or p == r["name"]:
                continue
            if not (pr["start"] and pr["end"] and pr["end"] >= pr["start"]):
                add(issues, "⚠", "依赖", r["name"],
                    f"前置「{p}」的日期有问题，没法判断先后",
                    f"先把「{p}」的日期修好，再回来看「{r['name']}」能不能按时开始。")
                continue
            if pr["end"] >= r["start"]:
                add(issues, "⚠", "依赖", r["name"],
                    f"{fmt_day(r['start'])} 就开始了，但前置「{p}」要到 {fmt_day(pr['end'])} 才结束",
                    f"「{r['name']}」改到 {fmt_day(pr['end'] + timedelta(days=1))} 开始；"
                    f"确实要并行，就把前置去掉并在备注里写明重叠。")


def check_progress(recs, issues):
    for r in recs:
        if r["prog"] is not None and not (0 <= r["prog"] <= 100):
            add(issues, "⚠", "数据", r["name"], f"进度 {r['prog']:g} 不在 0–100 之间",
                f"「{r['name']}」的进度填百分比（0–100 或 0%–100%）。")


def check_owner(recs, issues):
    n = sum(1 for r in recs if not r["owner"])
    if n:
        add(issues, "⚠", "资源", "负责人", f"{n} 个任务没填负责人，资源检查会漏掉",
            "补上负责人；没有负责人就先挂到项目管理名下，别留空。")


def day_load(recs):
    per = defaultdict(lambda: defaultdict(list))
    for r in recs:
        if not r["owner"] or not (r["start"] and r["end"] and r["end"] >= r["start"]):
            continue
        for d in day_span(r["start"], r["end"]):
            per[r["owner"]][d].append(r["name"])
    return per


def cluster_collisions(per):
    """同一负责人连续几天被排了同样两个任务，合成一段"""
    out = []
    for owner in sorted(per):
        days = sorted(d for d, ns in per[owner].items() if len(ns) > 1)
        cur = None
        for d in days:
            ns = tuple(sorted(per[owner][d]))
            if cur and cur["names"] == ns and d == cur["end"] + timedelta(days=1):
                cur["end"] = d
            else:
                if cur:
                    out.append(cur)
                cur = {"owner": owner, "start": d, "end": d, "names": ns}
        if cur:
            out.append(cur)
    return out


def check_collisions(recs, issues, holidays):
    per = day_load(recs)
    groups = cluster_collisions(per)
    for g in groups:
        a, b = g["names"][0], g["names"][1]
        by = {r["name"]: r for r in recs}
        t1, t2 = by.get(a), by.get(b)
        move, keep = (t1, t2) if (t1 and t2 and t1["dur"] <= t2["dur"]) else (t2, t1)
        if move and keep and keep["end"]:
            new = next_workday(keep["end"], holidays)
            fix = (f"「{g['owner']}」在 {fmt_md(g['start'])}–{fmt_md(g['end'])} 同时排了"
                   f"「{a}」和「{b}」：把「{move['name']}」挪到 {fmt_day(new)} 开始（等「{keep['name']}」结束），"
                   f"或者换人。")
        else:
            fix = f"「{g['owner']}」在 {fmt_md(g['start'])}–{fmt_md(g['end'])} 同时排了「{a}」和「{b}」：错开或换人。"
        add(issues, "⚠", "资源", g["owner"],
            f"{fmt_md(g['start'])}–{fmt_md(g['end'])} 同时被排了「{a}」「{b}」"
            f"（{len(g['names'])} 个任务）", fix)
    return per, groups


def check_weekend(recs, issues, holidays):
    hits = []
    for r in recs:
        if not (r["start"] and r["end"] and r["end"] >= r["start"]):
            continue
        off = [d for d in day_span(r["start"], r["end"]) if is_off(d, holidays)]
        if not off:
            continue
        start_off = is_off(r["start"], holidays)
        end_off = is_off(r["end"], holidays)
        whole = len(off) == r["dur"] and r["dur"] <= 2
        if not (start_off or end_off or whole):
            continue
        if start_off:
            shown = f"开始 {fmt_md(r['start'])}（{off_label(r['start'], holidays)}）"
            fix = (f"「{r['name']}」改到 {fmt_day(next_workday(r['start'], holidays))} 开始"
                   f"（工期顺延），或当天算加班。")
        elif end_off:
            shown = f"结束 {fmt_md(r['end'])}（{off_label(r['end'], holidays)}）"
            fix = (f"「{r['name']}」提前到 {fmt_day(prev_workday(r['end'], holidays))} 结束，"
                   f"或顺延到 {fmt_day(next_workday(r['end'], holidays))} 结束（工期加 "
                   f"{(next_workday(r['end'], holidays) - r['end']).days} 天）。")
        else:
            shown = "整段都在周末/节假日：" + "、".join(
                f"{fmt_md(d)}（{off_label(d, holidays)}）" for d in off[:3])
            fix = f"「{r['name']}」整段都在周末/节假日，挪到工作日或标成加班。"
        add(issues, "⚠", "休息日", r["name"], shown, fix)
        hits.append(r)
    return hits


def run_checks(recs, holidays):
    issues = []
    check_dates(recs, issues)
    check_preds(recs, issues)
    cycles = find_cycles(recs)
    check_cycles(cycles, issues)
    check_order(recs, issues)
    check_progress(recs, issues)
    check_owner(recs, issues)
    per, groups = check_collisions(recs, issues, holidays)
    check_weekend(recs, issues, holidays)
    issues.sort(key=lambda x: (LEVEL.get(x["level"], 9), KIND_ORDER.get(x["kind"], 9), x["who"]))
    return issues, cycles, per, groups


# ---------- 关键路径 ----------

def critical_path(recs, cycles):
    """按前置关系 + 工期算最长链；成环的任务和日期有问题的任务不参与"""
    bad = {n for c in cycles for n in c}
    pool = [r for r in recs
            if r["name"] not in bad and r["start"] and r["end"] and r["end"] >= r["start"]]
    by = {r["name"]: r for r in pool}
    indeg = {r["name"]: 0 for r in pool}
    succ = defaultdict(list)
    for r in pool:
        for p in r["preds"]:
            if p in by and p != r["name"]:
                succ[p].append(r["name"])
                indeg[r["name"]] += 1
    q = deque([n for n in by if indeg[n] == 0])
    order = []
    while q:
        n = q.popleft()
        order.append(n)
        for s in succ[n]:
            indeg[s] -= 1
            if indeg[s] == 0:
                q.append(s)
    best_len, prev = {}, {}
    for n in order:
        r = by[n]
        cands = [p for p in r["preds"] if p in best_len]
        if cands:
            p = max(cands, key=lambda x: (best_len[x], by[x]["end"]))
            prev[n] = p
            best_len[n] = best_len[p] + r["dur"]
        else:
            best_len[n] = r["dur"]
    if not best_len:
        return [], 0
    end = max(best_len, key=lambda n: (best_len[n], by[n]["end"]))
    chain, n = [], end
    while n:
        chain.append(by[n])
        n = prev.get(n)
    chain.reverse()
    return chain, best_len[end]


# ---------- Excel ----------

HEAD_FILL = "DCE6F1"
BAR = "9DC3E6"
CRIT = "C00000"
WEEKEND = "D9D9D9"
HOLIDAY = "F8CBAD"
COLLIDE = "FF0000"


def write_month_band(ws, row, first_col, days):
    """日期列表上方一行：同一个月合成一格写「2026年12月」"""
    from openpyxl.styles import Alignment, Font, PatternFill
    i, n = 0, len(days)
    while i < n:
        d = days[i]
        j = i
        while j + 1 < n and (days[j + 1].year, days[j + 1].month) == (d.year, d.month):
            j += 1
        c1, c2 = first_col + i, first_col + j
        if c2 > c1:
            ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
        c = ws.cell(row, c1, f"{d.year}年{d.month}月")
        c.font = Font(bold=True, size=9)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.fill = PatternFill("solid", fgColor="BDD7EE")
        i = j + 1


def gantt_xlsx(out, recs, axis_start, axis_end, chain, per, groups, holidays, issues):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    crit = {r["name"] for r in chain}
    collide = {(g["owner"], d): g for g in groups for d in day_span(g["start"], g["end"])}
    wb = Workbook()
    ws = wb.active
    ws.title = "甘特图"
    days = list(day_span(axis_start, axis_end))
    nfix = 7  # A–G：任务、负责人、部门、开始、结束、工期、进度
    head = ["任务", "负责人", "部门/资源", "开始", "结束", "工期", "进度"]
    last_col = nfix + len(days)
    ws.cell(1, 1, "项目甘特图（一天一列；红色=关键路径，条纹=当天该负责人撞车，灰=周末，橙=节假日）")
    ws.cell(1, 1).font = Font(bold=True, size=12)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=nfix)
    ws.cell(2, 1, "任务信息").font = Font(bold=True, size=9)
    ws.cell(2, 1).alignment = Alignment(horizontal="center", vertical="center")
    for j in range(1, nfix + 1):
        ws.cell(2, j).fill = PatternFill("solid", fgColor=HEAD_FILL)
    write_month_band(ws, 2, nfix + 1, days)

    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    for k, d in enumerate(days):
        j = nfix + 1 + k
        c = ws.cell(3, j, d.day)
        c.font = Font(bold=True, size=8)
        c.alignment = Alignment(horizontal="center", vertical="center")
        w = ws.cell(4, j, WEEK_CN[d.weekday()])
        w.alignment = Alignment(horizontal="center")
        w.font = Font(size=8)
        fill = HOLIDAY if d in holidays else (WEEKEND if d.weekday() >= 5 else HEAD_FILL)
        for rr in (3, 4):
            ws.cell(rr, j).fill = PatternFill("solid", fgColor=fill)
        ws.column_dimensions[get_column_letter(j)].width = 3.4

    widths = {"A": 24, "B": 9, "C": 10, "D": 11, "E": 11, "F": 6, "G": 7}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v

    row = 5
    drawn = []
    for r in recs:
        if not (r["start"] and r["end"] and r["end"] >= r["start"]):
            continue
        drawn.append(r)
        vals = [r["name"], r["owner"], r["dept"], fmt_day(r["start"]), fmt_day(r["end"]),
                r["dur"], None if r["prog"] is None else r["prog"] / 100]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row, j, v)
            c.alignment = Alignment(vertical="center", wrap_text=(j == 1))
        if r["prog"] is not None:
            ws.cell(row, 7).number_format = "0%"
        base = CRIT if r["name"] in crit else BAR
        for d in day_span(r["start"], r["end"]):
            j = nfix + 1 + (d - axis_start).days
            key = (r["owner"], d)
            hit = bool(r["owner"]) and key in collide
            c = ws.cell(row, j, "!" if hit else None)
            c.fill = (PatternFill("lightUp", fgColor="FFFFFF" if base == CRIT else COLLIDE,
                                  bgColor=base) if hit
                      else PatternFill("solid", fgColor=base))
            if hit:
                c.font = Font(bold=True, color="FFFFFF")
            c.alignment = Alignment(horizontal="center", vertical="center")
        row += 1

    legend = row + 1
    ws.cell(legend, 1, "图例").font = Font(bold=True)
    items = [(BAR, "普通任务", None, (60, 60, 60)),
             (CRIT, "关键路径（最长链）", None, (255, 255, 255)),
             ("FFC000", "当天该负责人撞车（条纹 + !）", "lightUp", (120, 40, 0))]
    for k, (color, text, patt, font_color) in enumerate(items):
        r = legend + k
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        c = ws.cell(r, 2, text)
        c.fill = (PatternFill("lightUp", fgColor=COLLIDE, bgColor=color) if patt
                  else PatternFill("solid", fgColor=color))
        c.font = Font(size=10, bold=bool(patt), color="%02X%02X%02X" % font_color)
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[r].height = 18
    ws.cell(legend + 3, 2, "灰色列头 = 周末；橙色列头 = 节假日；只有日期有效的任务才画进来。")
    ws.cell(legend + 3, 2).font = Font(size=9, color="808080")
    ws.freeze_panes = ws.cell(5, nfix + 1)
    ws.sheet_view.zoomScale = 85
    from openpyxl.worksheet.properties import PageSetupProperties
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 8
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_cols = "A:G"
    ws.print_title_rows = "2:4"

    # 关键路径
    ws2 = wb.create_sheet("关键路径")
    ws2["A1"] = f"关键路径：{len(chain)} 个任务，合计 {sum(r['dur'] for r in chain)} 天（按前置关系 + 工期算最长链）"
    ws2["A1"].font = Font(bold=True, size=12)
    h2 = ["顺序", "任务", "负责人", "开始", "结束", "工期", "累计天数"]
    for j, h in enumerate(h2, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
    acc = 0
    for i, r in enumerate(chain, 1):
        acc += r["dur"]
        for j, v in enumerate([i, r["name"], r["owner"], fmt_day(r["start"]), fmt_day(r["end"]),
                               r["dur"], acc], 1):
            ws2.cell(3 + i, j, v)
    for j, w in enumerate([6, 26, 10, 12, 12, 8, 10], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    # 资源负载
    ws3 = wb.create_sheet("资源负载")
    ws3.cell(1, 1, "每人每日负载（数字 = 当天手上的任务数；红色 = ≥2 个，撞车）")
    ws3.cell(1, 1).font = Font(bold=True, size=12)
    h3 = ["负责人", "任务数", "占用天数", "撞车天数", "峰值并发"]
    for j, h in enumerate(h3, 1):
        c = ws3.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center")
    days3 = list(day_span(axis_start, axis_end))
    ws3.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(h3))
    ws3.cell(2, 1, "人员").font = Font(bold=True, size=9)
    ws3.cell(2, 1).alignment = Alignment(horizontal="center")
    for j in range(1, len(h3) + 1):
        ws3.cell(2, j).fill = PatternFill("solid", fgColor=HEAD_FILL)
    write_month_band(ws3, 2, len(h3) + 1, days3)
    for k, d in enumerate(days3):
        j = len(h3) + 1 + k
        c = ws3.cell(3, j, d.day)
        c.font = Font(bold=True, size=8)
        c.alignment = Alignment(horizontal="center")
        c.fill = PatternFill("solid", fgColor=HOLIDAY if d in holidays
                             else (WEEKEND if d.weekday() >= 5 else HEAD_FILL))
        ws3.column_dimensions[get_column_letter(j)].width = 3.4
    r3 = 4
    for owner in sorted(per):
        loads = per[owner]
        tasks = {n for ns in loads.values() for n in ns}
        vals = [owner, len(tasks), len(loads), sum(1 for ns in loads.values() if len(ns) > 1),
                max((len(ns) for ns in loads.values()), default=0)]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(r3, j, v)
            c.alignment = Alignment(horizontal="center" if j > 1 else "left")
        for k, d in enumerate(days3):
            n = len(loads.get(d, []))
            c = ws3.cell(r3, len(h3) + 1 + k, n or None)
            c.alignment = Alignment(horizontal="center")
            if n >= 2:
                c.fill = PatternFill("solid", fgColor="FFC7CE")
                c.font = Font(bold=True, color="9C0006")
            elif n == 1:
                c.fill = PatternFill("solid", fgColor="E2EFDA")
        r3 += 1
    for j, w in enumerate([12, 8, 9, 9, 9], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ws3.freeze_panes = ws3.cell(4, len(h3) + 1)
    ws3.page_setup.orientation = "landscape"
    ws3.page_setup.paperSize = 8
    ws3.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws3.page_setup.fitToWidth = 1
    ws3.page_setup.fitToHeight = 0
    ws3.print_title_cols = "A:E"
    ws3.print_title_rows = "2:3"

    # 问题清单
    ws4 = wb.create_sheet("问题清单")
    h4 = ["级别", "类型", "对象", "说明", "怎么改"]
    for j, h in enumerate(h4, 1):
        c = ws4.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
    for i, it in enumerate(issues, 2):
        for j, v in enumerate([it["level"], it["kind"], it["who"], it["msg"], it["fix"]], 1):
            c = ws4.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=(j >= 4))
            if j == 1 and it["level"] == "✘":
                c.font = Font(bold=True, color="9C0006")
    for j, w in enumerate([6, 8, 16, 46, 56], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w
    ws4.freeze_panes = "A2"

    wb.save(str(out))
    return drawn


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.0)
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

    def table(self, head, rows, widths, size=9.5, keep=False):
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
        if keep:
            for row in t.rows[:-1]:
                for c in row.cells:
                    for p in c.paragraphs:
                        p.paragraph_format.keep_with_next = True
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


def schedule_docx(out, ctx):
    d = Doc()
    d.p("项目排期表", 20, "黑体", True, center=True, after=2)
    d.p(f"{ctx['span']}　｜　{ctx['n']} 个任务　｜　{ctx['people']} 位负责人　｜　来源：{ctx['source']}",
        9.5, color=(110, 110, 110), center=True, after=10)

    d.h("一、概览")
    for t in ctx["overview"]:
        d.p(t, 11, after=3)

    d.h("二、任务清单")
    d.table(["任务", "负责人", "部门/资源", "开始", "结束", "工期", "前置任务", "进度"],
            ctx["task_rows"], [3.4, 1.4, 2.3, 2.2, 2.2, 1.1, 2.2, 1.3])
    d.hint("工期按自然日算，含开始和结束当天；进度空着表示表里没填。")

    d.h("三、关键路径")
    if ctx["chain"]:
        d.p(f"共 {len(ctx['chain'])} 个任务、合计 {ctx['chain_days']} 天：", 11)
        if not ctx["has_pred"]:
            d.hint("表里没有填前置任务，关键路径只能按最长的单个任务算，参考意义有限；"
                   "把任务之间的先后关系填到「前置任务」列，才算得出真正的链。")
        q = d.p(" → ".join(f"{r['name']}（{r['dur']} 天）" for r in ctx["chain"]), 11, after=4)
        q.paragraph_format.keep_with_next = True
        d.table(["顺序", "任务", "负责人", "开始", "结束", "工期", "累计"],
                ctx["chain_rows"], [1.2, 4.8, 2.0, 2.6, 2.6, 1.4, 1.6], keep=True)
        d.p("这条链上任何一个任务晚一天，整个项目就晚一天；要压缩总工期，先动这条链上的任务，"
            "挪别的任务只会多出空档。", 10.5)
    else:
        d.p("算不出关键路径：任务日期都有问题，或者没有可用的前置关系。先把「问题清单」里的 ✘ 修掉。", 11)

    d.h("四、资源冲突")
    if ctx["load_rows"]:
        d.table(["负责人", "任务数", "占用天数", "撞车天数", "峰值并发"],
                ctx["load_rows"], [2.6, 1.8, 2.6, 2.6, 2.6])
        d.hint("占用天数按去重后的日期算；峰值并发 = 同一天手上最多的任务数。")
    if ctx["collisions"]:
        for g in ctx["collisions"]:
            d.p(f"· {g['owner']}　{fmt_day(g['start'])} 至 {fmt_day(g['end'])}："
                f"{'、'.join(g['names'])}（{len(g['names'])} 个任务同时压在身上）", 10.5)
    else:
        d.p("没有撞车：同一个人没有在同一天被排两个及以上任务。", 11)

    d.h("五、问题清单")
    if ctx["issues"]:
        d.table(["级别", "类型", "对象", "说明"],
                [[i["level"], i["kind"], i["who"], i["msg"]] for i in ctx["issues"]],
                [1.2, 1.8, 3.8, 9.4])
        bad = sum(1 for i in ctx["issues"] if i["level"] == "✘")
        d.hint(f"✘ {bad} 条要先修（不改的话排期算不准），⚠ {len(ctx['issues']) - bad} 条是提醒。")
    else:
        d.p("没有查出问题：日期、依赖、资源、休息日都正常。", 11)

    d.h("六、建议调整")
    if ctx["fixes"]:
        for i, f in enumerate(ctx["fixes"], 1):
            d.p(f"{i}. {f}", 10.5, after=3)
    else:
        d.p("不用调。按现在的排期执行，每周更新一次进度即可。", 11)

    d.h("七、口径和没算的")
    for t in ctx["notes"]:
        d.p("· " + t, 10)
    d.p()
    d.hint(ctx["disclaim"])
    d.save(out)


# ---------- 命令 ----------

def summarize(f, cols, recs, issues, skipped, sheet):
    has = "、".join(ROLE_NAME[k] for k in ROLE_ORDER if k in cols)
    miss = [ROLE_NAME[k] for k in ROLE_ORDER if k not in cols]
    dates = [d for r in recs for d in (r["start"], r["end"]) if d]
    print(f"任务表：{f.name}（工作表「{sheet}」）")
    print(f"读到：{len(recs)} 个任务" + (f"（跳过 {skipped} 行没有任务名/合计行）" if skipped else ""))
    print(f"认出列：{has or '—'}")
    if miss:
        print(f"没认出的列：{'、'.join(miss)}" + ("（不影响）" if all(
            k in ("dur", "pred", "owner", "dept", "prog") for k in ROLE_ORDER if k not in cols) else ""))
    if dates:
        print(f"日期范围：{fmt_day(min(dates))} ~ {fmt_day(max(dates))}"
              f"（{(max(dates) - min(dates)).days + 1} 天）")
    bad = sum(1 for i in issues if i["level"] == "✘")
    print(f"检查结果：✘ {bad} 条　⚠ {len(issues) - bad} 条")


def print_issues(issues, limit=None):
    if not issues:
        print("  （没有查出问题）")
        return
    rows = [[i["level"], i["kind"], i["who"], i["msg"]] for i in (issues[:limit] if limit else issues)]
    print_table(["级别", "类型", "对象", "说明"], rows)
    if limit and len(issues) > limit:
        print(f"  ……还有 {len(issues) - limit} 条，见《排期表.docx》和《甘特图.xlsx》的问题清单")


def load_all(a):
    f = hk.need_file(a.file)
    if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；老的 .xls 先用 Excel 另存为 .xlsx")
    anchor = None
    if getattr(a, "start", None):
        t = parse_date(a.start)
        if not t:
            raise hk.UserError(f"--start 的日期认不出：{a.start}（写成 2026-12-01 或 2026/12/1）")
        anchor = date(t[0] or date.today().year, t[1], t[2]) if t[0] else None
        if anchor is None:
            raise hk.UserError("--start 要带年份，比如 2026-12-01")
    rows, hrow, cols, sheet, holidays_raw = read_table(f, getattr(a, "sheet", None))
    if hrow is None or "task" not in cols:
        raise hk.UserError("没认出任务列：表头写「任务」「任务名称」或「工作项」，下面一行开始写任务")
    if "start" not in cols and "end" not in cols and "dur" not in cols:
        raise hk.UserError("没认出开始/结束列：表头写「开始」「开始日期」「结束」「结束日期」或「工期」")
    recs, skipped = parse_recs(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表里没有读到任务：第一行写列名，第二行开始写任务")
    _, holidays = resolve_dates(recs, anchor, holidays_raw)
    dates = [d for r in recs for d in (r["start"], r["end"]) if d]
    if dates and (max(dates) - min(dates)).days > 1500:
        raise hk.UserError("任务日期跨度超过 4 年，甘特图排不下：先检查是不是有日期填错了")
    issues, cycles, per, groups = run_checks(recs, holidays)
    return f, sheet, cols, recs, skipped, issues, cycles, per, groups, holidays, dates


def cmd_check(a):
    f, sheet, cols, recs, skipped, issues, cycles, per, groups, holidays, dates = load_all(a)
    summarize(f, cols, recs, issues, skipped, sheet)
    print()
    print_issues(issues, limit=40)
    print()
    if any(i["kind"] == "依赖" and "成环" in i["msg"] for i in issues):
        print("依赖成环的任务排不进甘特图，plan 时会跳过它们算关键路径。")
    print("接着跑：plan 任务表.xlsx（出甘特图和排期表）")
    return 0


def cmd_plan(a):
    f, sheet, cols, recs, skipped, issues, cycles, per, groups, holidays, dates = load_all(a)
    valid = [r for r in recs if r["start"] and r["end"] and r["end"] >= r["start"]]
    if not valid:
        raise hk.UserError("没有一个任务的日期是完整的，画不了甘特图：先跑 check 把日期补齐")
    axis_start = min(d for r in valid for d in (r["start"], r["end"]))
    axis_end = max(d for r in valid for d in (r["start"], r["end"]))
    chain, chain_days = critical_path(recs, cycles)
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx_out = hk.new_path(outdir / "甘特图.xlsx")
    docx_out = hk.new_path(outdir / "排期表.docx")

    gantt_xlsx(xlsx_out, recs, axis_start, axis_end, chain, per, groups, holidays, issues)

    owners = sorted({r["owner"] for r in recs if r["owner"]})
    bad = [i for i in issues if i["level"] == "✘"]
    warn = [i for i in issues if i["level"] == "⚠"]
    overview = [
        f"项目周期：{fmt_day(axis_start)} ~ {fmt_day(axis_end)}，共 {(axis_end - axis_start).days + 1} 天；"
        f"任务 {len(recs)} 个，负责人 {len(owners)} 位。",
        (f"关键路径 {len(chain)} 个任务、合计 {chain_days} 天："
         + " → ".join(r["name"] for r in chain) + "。") if chain else "关键路径算不出来：先修日期和依赖。",
        f"查出问题 ✘ {len(bad)} 条、⚠ {len(warn)} 条；"
        f"资源撞车 {len(groups)} 段。",
        "先修 ✘ 再看排期：日期颠倒、前置不存在、依赖成环会让整个甘特图错位。",
    ]
    task_rows = []
    for r in recs:
        task_rows.append([r["name"], r["owner"] or "—", r["dept"] or "—",
                          fmt_day(r["start"]), fmt_day(r["end"]),
                          r["dur"] if r["dur"] else "—",
                          "、".join(r["preds"]) or "—",
                          "—" if r["prog"] is None else f"{r['prog']:.0f}%"])
    chain_rows, acc = [], 0
    for i, r in enumerate(chain, 1):
        acc += r["dur"]
        chain_rows.append([i, r["name"], r["owner"], fmt_day(r["start"]), fmt_day(r["end"]), r["dur"], acc])
    load_rows = []
    for owner in sorted(per):
        loads = per[owner]
        tasks = {n for ns in loads.values() for n in ns}
        load_rows.append([owner, len(tasks), len(loads),
                          sum(1 for ns in loads.values() if len(ns) > 1),
                          max((len(ns) for ns in loads.values()), default=0)])
    fixes = []
    for i in issues:
        if i["fix"] and i["fix"] not in fixes:
            fixes.append(("✘ " if i["level"] == "✘" else "") + i["fix"])
    if chain:
        fixes.append(f"关键路径是「{chain[0]['name']} → … → {chain[-1]['name']}」共 {chain_days} 天："
                     f"要缩短总工期，优先砍这条链上的任务或加人；其他任务提前完成也不会让项目提前。")
    notes = [
        "工期按自然日算，含开始和结束当天；表里同时有工期和日期时以日期为准，对不上会在问题清单里提示。",
        ("周末按周六、周日判断；节假日只认这个 Excel 里叫「节假日」的工作表（任意一格写日期即可），"
         f"这次{'用了 ' + str(len(holidays)) + ' 天节假日' if holidays else '没有提供节假日表，只查了周末'}。"),
        "资源撞车按「同一个人同一天被排了两个及以上任务」判断，不考虑半天、工时和兼职。",
        "休息日只提示开始或结束落在周末/节假日的任务（以及整段都在休息日的小任务）；"
        "跨周末的长任务按自然日排，不单独提示。",
        "关键路径按前置关系和工期算最长链，不看资源够不够；成环的任务和日期有问题的任务不参与计算。",
        f"本机算：不联网、不调模型，只读「{f.name}」这一个文件；任务和日期全部来自原表，没有补任务。",
    ]
    disclaim = ("建议是按规则生成的，落地前和团队确认；排期改动后重新跑一次 plan，关键路径和撞车会跟着变。")
    schedule_docx(docx_out, {
        "span": f"{fmt_day(axis_start)} ~ {fmt_day(axis_end)}", "n": len(recs),
        "people": len(owners), "source": f"{f.name}／{sheet}", "overview": overview,
        "task_rows": task_rows, "chain": chain, "chain_days": chain_days, "chain_rows": chain_rows,
        "has_pred": any(r["preds"] for r in recs),
        "load_rows": load_rows, "collisions": groups, "issues": issues, "fixes": fixes,
        "notes": notes, "disclaim": disclaim,
    })

    print(f"读到：{len(recs)} 个任务，{len(owners)} 位负责人")
    print(f"项目周期：{fmt_day(axis_start)} ~ {fmt_day(axis_end)}（{(axis_end - axis_start).days + 1} 天，"
          f"甘特图 {len(list(day_span(axis_start, axis_end)))} 列）")
    if chain:
        print(f"关键路径：{len(chain)} 个任务，合计 {chain_days} 天")
        print("  " + " → ".join(f"{r['name']}({r['dur']})" for r in chain))
        if not any(r["preds"] for r in recs):
            print("  表里没填前置任务，关键路径只能按最长的单个任务算，参考意义有限。")
    print(f"检查结果：✘ {len(bad)} 条　⚠ {len(warn)} 条　撞车 {len(groups)} 段")
    print()
    print_issues(issues, limit=8 if len(issues) > 8 else None)
    print()
    print("已存：")
    print(f"  {xlsx_out}（甘特图、关键路径、资源负载、问题清单）")
    print(f"  {docx_out}（任务清单、关键路径、资源冲突、建议调整）")
    return 0


SAMPLE = [
    ("需求调研", "2026-12-01", "2026-12-04", 4, "", "张伟", "产品部", "100%"),
    ("需求评审", "2026-12-07", "2026-12-07", 1, "需求调研", "张伟", "产品部", "100%"),
    ("原型设计", "2026-12-08", "2026-12-10", 3, "需求评审", "李娜", "设计部", "100%"),
    ("UI 设计", "2026-12-11", "2026-12-18", 8, "原型设计", "王强", "设计部", "80%"),
    ("前端开发", "2026-12-11", "2026-12-22", 12, "原型设计", "李娜", "研发部", "60%"),
    ("后端开发", "2026-12-11", "2026-12-24", 14, "原型设计", "张伟", "研发部", "55%"),
    ("接口联调", "2026-12-25", "2026-12-27", 3, "前端开发、后端开发", "李娜", "研发部", "0%"),
    ("系统测试", "2027-01-06", "2026-12-31", None, "接口联调", "王强", "测试部", "0%"),
    ("上线准备", "2026-12-28", "2026-12-30", 3, "接口联调", "王强", "研发部", "0%"),
    ("用户验收", "2027-01-07", "2027-01-09", 3, "系统测试", "张伟", "产品部", "0%"),
    ("操作培训", "2026-12-29", "2026-12-30", 2, "项目复盘", "王强", "运营部", "0%"),
    ("项目复盘", "2027-01-04", "2027-01-04", 1, "操作培训", "李娜", "产品部", "0%"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "任务示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "任务表"
    ws["A1"] = "示例项目任务表（数字是编的，只用来试 plan / check；日期按 2026-12 排）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["任务名称", "开始", "结束", "工期", "前置任务", "负责人", "部门/资源", "进度"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if 2 <= j <= 4 and v not in (None, ""):
                c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([18, 12, 12, 7, 20, 9, 11, 8], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(out))
    print(f"已存：{out}")
    print("这份示例里故意留了 3 个问题，用来试检查能不能找出来：")
    print("  · 依赖成环：「操作培训」和「项目复盘」互为前置")
    print("  · 资源撞车：王强 12/29–12/30 同时被排了「上线准备」和「操作培训」")
    print("  · 日期颠倒：「系统测试」开始 2027-01-06、结束 2026-12-31")
    print("另外「用户验收」结束在周六 2027-01-09，可以看周末检查。")
    print("\n接着跑：check 任务示例.xlsx　和　plan 任务示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读任务表、能写甘特图")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写排期表 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传任务表，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="gt.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("plan", help="读任务表，出甘特图 Excel 和排期表 Word")
    c.add_argument("file")
    c.add_argument("--start", help="日期锚点，比如 2026-12-01；表里只写 12/1 时用它补年份")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c = s.add_parser("check", help="检查任务表：缺列、日期认不出、依赖环、资源冲突")
    c.add_argument("file")
    c.add_argument("--start", help="日期锚点，比如 2026-12-01")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="出一份 12 个任务的示例任务表")
    c.add_argument("--out")
    return hk.run(p, {"plan": cmd_plan, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
