"""备份与恢复检查：读备份记录（日期、系统、类型 全量/增量、大小 GB、耗时分钟、结果、存储位置、
计划频率）和恢复演练记录（日期、系统、演练结果、耗时、问题），算各系统备份成功率、缺失天数
（按每天/每周的计划频率）、连续失败天数、容量增长趋势（周/月环比）、演练覆盖率和最近演练间隔；
标出大小骤降（低于近 7 天同类型均值 50%）、耗时翻倍、超过 N 天没成功、从未演练；
出检查表 Excel（明细、按系统、趋势、问题清单）和月度报告 Markdown。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from collections import Counter
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("检查结论只按表里的记录算：表里没有的备份不会自己出现，存储位置的真假、备份能不能恢复，"
            "以实际介质和演练结果为准。")

DEFAULT_FREQ = "每天"
DEFAULT_DROP = 0.5          # 大小低于近 7 天同类型均值的多少算骤降
DEFAULT_SLOW = 2.0          # 耗时是近 7 天同类型均值的多少倍算翻倍
DEFAULT_STALE = 3           # 超过多少天没成功要标出来
DEFAULT_DRILL_DAYS = 90     # 多久没做恢复演练要标出来

B_ALIASES = {
    "date": ("日期", "备份日期", "备份日", "执行日期", "执行时间", "备份时间", "时间"),
    "system": ("系统", "系统名称", "业务系统", "备份对象", "备份系统", "主机", "服务器", "数据库", "数据源"),
    "kind": ("类型", "备份类型", "方式", "备份方式", "全量增量", "备份级别"),
    "size": ("大小", "备份大小", "容量", "数据量", "体积", "备份容量", "大小gb"),
    "minutes": ("耗时", "耗时分钟", "时长", "用时", "执行时长", "备份耗时", "耗时分钟数"),
    "result": ("结果", "备份结果", "执行结果", "状态", "成败", "备份状态", "是否成功"),
    "place": ("存储位置", "备份位置", "存储", "介质", "存放位置", "存储介质", "目标位置", "存放路径"),
    "freq": ("计划频率", "频率", "备份频率", "计划", "周期", "备份周期"),
    "note": ("备注", "说明", "问题", "备注说明", "情况"),
}

D_ALIASES = {
    "date": ("日期", "演练日期", "恢复演练日期", "演练时间"),
    "system": ("系统", "系统名称", "业务系统", "备份系统", "恢复对象", "恢复系统", "主机", "服务器"),
    "result": ("演练结果", "演练结论", "恢复结果", "演练情况", "结果", "结论", "是否成功", "恢复验证结果"),
    "minutes": ("耗时", "耗时分钟", "时长", "用时", "恢复耗时"),
    "problem": ("问题", "问题说明", "发现的问题", "存在问题", "备注", "说明", "整改"),
}

B_ORDER = ["date", "system", "kind", "size", "minutes", "result", "place", "freq", "note"]
D_ORDER = ["date", "system", "result", "minutes", "problem"]

ROLE_NAME = {
    "date": "日期", "system": "系统", "kind": "类型", "size": "大小", "minutes": "耗时",
    "result": "结果", "place": "存储位置", "freq": "计划频率", "note": "备注",
    "problem": "问题",
}

EXCLUDE = ("序号", "编号", "合计", "小计", "总计")
DRILL_MARK = ("演练", "恢复", "还原")

LEVEL_ORDER = {"高": 0, "中": 1, "低": 2}

OK_WORDS = ("成功", "正常", "完成", "通过", "ok", "success", "pass", "yes")
PARTIAL_WORDS = ("部分成功", "部分恢复", "部分完成")
BAD_WORDS = ("失败", "未成功", "不成功", "未通过", "不通过", "未完成", "异常", "中断", "错误", "超时", "故障", "error", "fail", "no")

FULL_WORDS = ("全量", "完整", "完全", "full")
INCR_WORDS = ("增量", "差异", "incr", "incremental", "diff")

WEEKDAYS = "一二三四五六日"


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


def find_header(rows, aliases, order):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        if not r:
            continue
        cols = detect_columns(r, aliases, order)
        if len(cols) > best[0]:
            best = (len(cols), i, cols)
    return best[1], best[2]


def read_sheets(f, sheet=None):
    """把 Excel 的每张表都读出来（CSV 当一张表）"""
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet")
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
        if sheet:
            if sheet not in wb.sheetnames:
                raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(wb.sheetnames)}")
            names = [sheet]
        else:
            names = list(wb.sheetnames)
        out = []
        for n in names:
            rows = [list(r) for r in wb[n].iter_rows(values_only=True)]
            out.append((n, rows[:20000]))
        return out
    finally:
        wb.close()


# ---------- 日期和数字 ----------

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)

EXCEL_EPOCH = date(1899, 12, 30)


def parse_date(v):
    """认日期：datetime、Excel 日期序列号、2026-12-05、2026/12/5、2026年12月5日、20261205"""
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
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    s = s.replace("元", "").replace("整", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1))
    x *= {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def col_unit_gb(h):
    s = str(h or "").upper()
    if "TB" in s or "T)" in s:
        return 1024.0
    if "MB" in s:
        return 1 / 1024
    return 1.0


def to_size(v, unit=1.0):
    """大小统一成 GB：格子里写 1.2TB / 800MB 也认"""
    mult = unit
    if isinstance(v, str):
        s = v.strip().lower().replace(" ", "")
        m = re.search(r"(tb|gb|mb)$", s)
        if m:
            u = m.group(1)
            mult = {"tb": 1024.0, "gb": 1.0, "mb": 1 / 1024}[u] * unit
            s = s[:m.start()]
        x = to_num(s)
    else:
        x = to_num(v)
    return None if x is None else x * mult


def to_min(v):
    """耗时统一成分钟：1.5小时 / 90分钟 / 2h 都认"""
    if isinstance(v, str):
        s = v.strip().lower().replace(" ", "")
        m = re.search(r"(小时|h|hr|hours?)$", s)
        if m:
            x = to_num(s[:m.start()])
            return None if x is None else x * 60
        m = re.search(r"(分钟|min|mins|m)$", s)
        if m:
            x = to_num(s[:m.start()])
            return None if x is None else x
        return to_num(s)
    return to_num(v)


NEG_GUARD = ("无异常", "没有异常", "无错误", "没有错误", "无故障", "未发现异常", "无告警")


def parse_result(v):
    """成功 / 失败 / 部分成功 / None（认不出）"""
    s = norm(str(v or ""))
    if not s:
        return None
    for w in NEG_GUARD:
        s = s.replace(w, "")
    for w in BAD_WORDS:
        if w in s:
            return "失败"
    for w in PARTIAL_WORDS:
        if w in s:
            return "部分成功"
    for w in OK_WORDS:
        if w in s:
            return "成功"
    return None


def parse_kind(v):
    s = norm(str(v or ""))
    if not s:
        return None
    for w in FULL_WORDS:
        if w in s:
            return "全量"
    for w in INCR_WORDS:
        if w in s:
            return "增量"
    return None


def parse_freq(v):
    s = norm(str(v or ""))
    if not s:
        return None
    if any(w in s for w in ("每周", "week", "周")):
        return "每周"
    if any(w in s for w in ("每天", "每日", "daily", "日", "天")):
        return "每天"
    return None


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,]+(?:\.\d+)?%?", str(v))))
                       for i, v in enumerate(r)))


def fmt_d(d):
    return d.isoformat() if d else "—"


def pct(x):
    return f"{x * 100:.1f}%" if x is not None else "—"


def num(x, nd=1):
    if x is None:
        return "—"
    return f"{x:,.{nd}f}"


# ---------- 解析 ----------

def parse_recs(rows, hrow, cols, f):
    units = {}
    head = rows[hrow] or []
    if "size" in cols and cols["size"] < len(head):
        units["size"] = col_unit_gb(head[cols["size"]])
    recs = []
    for ri in range(hrow + 1, len(rows)):
        r = rows[ri] or []

        def cell(role):
            i = cols.get(role)
            return r[i] if i is not None and i < len(r) else None

        if not any(str(x or "").strip() for x in r):
            continue
        raw_d = cell("date")
        if not any(str(x or "").strip() for x in (raw_d, cell("system"), cell("result"))):
            continue
        d = parse_date(raw_d)
        rec = {
            "src": f.name, "row": ri + 1, "raw_date": str(raw_d or "").strip(), "date": d,
            "system": str(cell("system") or "").strip(),
            "kind": parse_kind(cell("kind")),
            "raw_kind": str(cell("kind") or "").strip(),
            "size": to_size(cell("size"), units.get("size", 1.0)),
            "minutes": to_min(cell("minutes")),
            "result": parse_result(cell("result")),
            "raw_result": str(cell("result") or "").strip(),
            "place": str(cell("place") or "").strip(),
            "freq": parse_freq(cell("freq")),
            "raw_freq": str(cell("freq") or "").strip(),
            "note": str(cell("note") or "").strip(),
            "flags": [],
        }
        recs.append(rec)
    return recs


def parse_drills(rows, hrow, cols, f):
    out = []
    for ri in range(hrow + 1, len(rows)):
        r = rows[ri] or []

        def cell(role):
            i = cols.get(role)
            return r[i] if i is not None and i < len(r) else None

        if not any(str(x or "").strip() for x in r):
            continue
        raw_d = cell("date")
        if not any(str(x or "").strip() for x in (raw_d, cell("system"), cell("result"))):
            continue
        out.append({
            "src": f.name, "row": ri + 1, "raw_date": str(raw_d or "").strip(),
            "date": parse_date(raw_d),
            "system": str(cell("system") or "").strip(),
            "result": parse_result(cell("result")),
            "raw_result": str(cell("result") or "").strip(),
            "minutes": to_min(cell("minutes")),
            "problem": str(cell("problem") or "").strip(),
        })
    return out


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = read_sheets(f, getattr(a, "sheet", None))
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows, B_ALIASES, B_ORDER)
        if hrow is None or "system" not in cols or "date" not in cols:
            continue
        score = (len(cols) + 3 * ("system" in cols) + 2 * ("date" in cols)
                 + 2 * ("result" in cols) + 2 * ("size" in cols or "minutes" in cols))
        if best is None or score > best[0]:
            best = (score, name, rows, hrow, cols)
    if best is None:
        raise hk.UserError("没认出备份记录：表头要有「日期」「系统」「结果」，"
                           "写成 备份日期 / 系统名称 / 备份结果 也行")
    _, sheet, rows, hrow, cols = best
    if "result" not in cols:
        raise hk.UserError("没认出「结果」列：备份成功率靠它算，表头写 结果 / 备份结果 / 是否成功")
    recs = parse_recs(rows, hrow, cols, f)
    if not recs:
        raise hk.UserError("表头认出来了，但一条备份记录也没读到：检查是不是从表头下面就开始空着")

    drills, dsrc, dsheet = [], "", ""
    if getattr(a, "drill", None):
        df = hk.need_file(a.drill, ".xlsx", ".xlsm", ".csv", ".xls")
        drows = read_sheets(df, getattr(a, "drill_sheet", None))
        bestd = None
        for name, rr in drows:
            hrow2, cols2 = find_header(rr, D_ALIASES, D_ORDER)
            if hrow2 is None or "system" not in cols2 or "date" not in cols2:
                continue
            score = len(cols2) + 3 * ("system" in cols2) + 2 * ("date" in cols2) + 2 * ("result" in cols2)
            if bestd is None or score > bestd[0]:
                bestd = (score, name, rr, hrow2, cols2)
        if bestd is None:
            raise hk.UserError("演练记录里没认出「日期」「系统」「演练结果」：表头写 演练日期 / 系统 / 演练结果")
        _, dsheet, rr, hrow2, cols2 = bestd
        drills = parse_drills(rr, hrow2, cols2, df)
        dsrc = df.name
    else:
        for name, rr in sheets:
            if name == sheet:
                continue
            hrow2, cols2 = find_header(rr, D_ALIASES, D_ORDER)
            if hrow2 is None or "system" not in cols2 or "result" not in cols2:
                continue
            head_txt = " ".join(str(x or "") for x in (rr[hrow2] or [])) + " " + name
            strict = any(x in head_txt for x in DRILL_MARK)
            if not strict and "problem" not in cols2:
                continue
            drills = parse_drills(rr, hrow2, cols2, f)
            dsrc, dsheet = f.name, name
            break

    fq = getattr(a, "freq", DEFAULT_FREQ) or DEFAULT_FREQ
    if parse_freq(fq) is None:
        raise hk.UserError(f"--freq 只支持 每天 / 每周，现在是「{fq}」")
    if not 0 < getattr(a, "drop", DEFAULT_DROP) < 1:
        raise hk.UserError("--drop 要在 0 和 1 之间：0.5 表示低于均值一半算骤降")
    if getattr(a, "slow", DEFAULT_SLOW) <= 1:
        raise hk.UserError("--slow 要大于 1：2 表示耗时翻倍")
    if getattr(a, "stale", DEFAULT_STALE) < 0:
        raise hk.UserError("--stale 不能是负数")

    today = base_date(a)
    stats = compute(recs, drills, today, a)
    probs = validate(recs, drills, stats, a, cols)
    return {"f": f, "sheet": sheet, "recs": recs, "drills": drills, "dsrc": dsrc,
            "dsheet": dsheet, "stats": stats, "probs": probs, "today": today, "cols": cols,
            "stale": getattr(a, "stale", DEFAULT_STALE)}


def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
        return d
    return date.today()


# ---------- 算数 ----------

def resolve_freq(srecs, default):
    votes = Counter(r["freq"] for r in srecs if r["freq"])
    return votes.most_common(1)[0][0] if votes else default


def missing_periods(srecs, freq):
    """返回缺失的日期列表（每周的返回缺口那一周的起点）"""
    ds = sorted({r["date"] for r in srecs if r["date"]})
    if not ds:
        return []
    first, last = ds[0], ds[-1]
    out = []
    if freq == "每周":
        cur = first
        while cur <= last:
            if not any(cur <= d < cur + timedelta(days=7) for d in ds):
                out.append(cur)
            cur += timedelta(days=7)
        return out
    cur = first
    have = set(ds)
    while cur <= last:
        if cur not in have:
            out.append(cur)
        cur += timedelta(days=1)
    return out


def fail_streaks(srecs, step):
    """按天去重后算连续失败：(当前连续, 最长连续)"""
    worst = {}
    rank = {"成功": 0, "部分成功": 1, None: 2, "失败": 3}
    for r in srecs:
        if not r["date"]:
            continue
        if r["date"] not in worst or rank[r["result"]] > rank[worst[r["date"]]]:
            worst[r["date"]] = r["result"]
    cur = best = 0
    prev = None
    for d in sorted(worst):
        res = worst[d]
        if res == "失败":
            cur = cur + 1 if prev is not None and (d - prev).days <= step else 1
            best = max(best, cur)
        else:
            cur = 0
        prev = d
    return cur, best


def compute(recs, drills, today, a):
    drop = getattr(a, "drop", DEFAULT_DROP)
    slow = getattr(a, "slow", DEFAULT_SLOW)
    stale = getattr(a, "stale", DEFAULT_STALE)
    drill_days = getattr(a, "drill_days", DEFAULT_DRILL_DAYS)
    default_freq = parse_freq(getattr(a, "freq", DEFAULT_FREQ) or DEFAULT_FREQ) or DEFAULT_FREQ

    systems = sorted({r["system"] for r in recs if r["system"] and r["date"]})
    stats = []
    for name in systems:
        srecs = sorted([r for r in recs if r["system"] == name and r["date"]],
                       key=lambda x: (x["date"], x["row"]))
        freq = resolve_freq(srecs, default_freq)
        step = 7 if freq == "每周" else 1
        ok = sum(1 for r in srecs if r["result"] == "成功")
        fail = sum(1 for r in srecs if r["result"] == "失败")
        other = len(srecs) - ok - fail
        streak, max_streak = fail_streaks(srecs, step)
        oks = [r["date"] for r in srecs if r["result"] == "成功"]
        last_ok = max(oks) if oks else None
        miss = missing_periods(srecs, freq)
        miss_days = len(miss) * 7 if freq == "每周" else len(miss)
        mine = sorted([d for d in drills if d["system"] == name and d["date"]], key=lambda x: x["date"])
        last_drill = mine[-1] if mine else None
        st = {
            "system": name, "freq": freq, "recs": srecs,
            "n": len(srecs), "ok": ok, "fail": fail, "other": other,
            "rate": ok / len(srecs) if srecs else None,
            "missing": miss, "miss_n": len(miss), "miss_days": miss_days,
            "streak": streak, "max_streak": max_streak,
            "first": srecs[0]["date"] if srecs else None,
            "last": srecs[-1]["date"] if srecs else None,
            "last_ok": last_ok,
            "since_ok": max((today - last_ok).days, 0) if last_ok else None,
            "drills": mine, "last_drill": last_drill,
            "drill_gap": max((today - last_drill["date"]).days, 0) if last_drill else None,
            "drill_ok": sum(1 for d in mine if d["result"] == "成功"),
            "drill_fail": sum(1 for d in mine if d["result"] == "失败"),
            "drill_partial": sum(1 for d in mine if d["result"] == "部分成功"),
            "flags": [],
        }
        st["drill_verdict"] = ("从未演练" if not mine else
                               "成功" if last_drill["result"] == "成功" else
                               "失败" if last_drill["result"] == "失败" else "部分成功")
        # 单条记录的大小/耗时异常（同系统、同类型、近 7 天、都成功）
        for r in srecs:
            if r["result"] != "成功":
                continue
            base = [x for x in srecs
                    if x["kind"] == r["kind"] and x["result"] == "成功"
                    and x["date"] < r["date"] and (r["date"] - x["date"]).days <= 7]
            if r["size"] is not None and r["size"] > 0:
                sizes = [x["size"] for x in base if x["size"] is not None and x["size"] > 0]
                if len(sizes) >= 2:
                    mean = sum(sizes) / len(sizes)
                    if mean > 0 and r["size"] < mean * (1 - drop):
                        r["flags"].append(f"大小骤降（近 7 天均值 {num(mean)} GB）")
            if r["minutes"] is not None and r["minutes"] > 0:
                mins = [x["minutes"] for x in base if x["minutes"] is not None and x["minutes"] > 0]
                if len(mins) >= 2:
                    mean = sum(mins) / len(mins)
                    if mean > 0 and r["minutes"] >= mean * slow:
                        r["flags"].append(f"耗时翻倍（近 7 天均值 {num(mean)} 分钟）")
        # 单条记录的数据问题标记
        dups = Counter((r["date"], r["kind"]) for r in srecs if r["kind"] == "全量")
        for r in srecs:
            if r["result"] == "失败":
                r["flags"].insert(0, "备份失败")
            if r["result"] is None and r["raw_result"]:
                r["flags"].append("结果待核")
            if r["result"] == "部分成功":
                r["flags"].append("结果待核")
            if r["size"] is not None and r["size"] < 0:
                r["flags"].append("大小为负")
            if r["minutes"] is not None and r["minutes"] < 0:
                r["flags"].append("耗时为负")
            if r["kind"] == "全量" and dups[(r["date"], r["kind"])] > 1:
                r["flags"].append("同一天重复全量")
        if st["rate"] is not None and st["rate"] < 1:
            st["flags"].append(f"成功率 {pct(st['rate'])}")
        if miss:
            st["flags"].append(f"缺失 {len(miss)}{' 期' if freq == '每周' else ' 天'}")
        if streak:
            st["flags"].append(f"连续失败 {streak}{' 期' if freq == '每周' else ' 天'}")
        if last_ok is None:
            st["flags"].append("从未成功")
        elif st["since_ok"] is not None and st["since_ok"] > stale:
            st["flags"].append(f"已 {st['since_ok']} 天没成功")
        if not mine:
            st["flags"].append("从未演练")
        elif last_drill["result"] == "失败":
            st["flags"].append("最近演练失败")
        elif st["drill_gap"] is not None and st["drill_gap"] > drill_days:
            st["flags"].append(f"已 {st['drill_gap']} 天没演练")
        stats.append(st)
    return stats


def build_trends(recs):
    valid = [r for r in recs if r["date"] and r["size"] is not None and r["size"] > 0]
    systems = sorted({r["system"] for r in valid if r["system"]})
    out = []
    for kname, label_fn, start_fn in (("周", week_label, week_start), ("月", month_label, month_start)):
        groups, totals = {}, {}

        def bump(bucket, key, label, system, d, r):
            g = bucket.get(key)
            if g is None:
                g = bucket[key] = {"system": system, "label": label, "start": start_fn(d),
                                   "n": 0, "total": 0.0, "full": 0.0, "incr": 0.0}
            g["n"] += 1
            g["total"] += r["size"]
            if r["kind"] == "全量":
                g["full"] += r["size"]
            elif r["kind"] == "增量":
                g["incr"] += r["size"]

        for r in valid:
            if not r["system"]:
                continue
            lab = label_fn(r["date"])
            bump(groups, (r["system"], lab), lab, r["system"], r["date"], r)
            bump(totals, lab, lab, "（全部系统）", r["date"], r)

        for name in systems + ["（全部系统）"]:
            bucket = totals if name == "（全部系统）" else groups
            rows = (sorted(bucket.values(), key=lambda x: x["start"]) if name == "（全部系统）"
                    else sorted([g for (s, _), g in bucket.items() if s == name],
                                key=lambda x: x["start"]))
            prev = None
            for g in rows:
                growth = None
                if prev is not None and prev["total"] > 0:
                    growth = (g["total"] - prev["total"]) / prev["total"]
                note = "含全量，总量偏高属正常" if (g["full"] > 0 and g["n"] > 1) else ""
                out.append({
                    "kind": kname, "system": name, "label": g["label"], "start": g["start"],
                    "n": g["n"], "total": g["total"], "full": g["full"], "incr": g["incr"],
                    "prev": prev["total"] if prev else None, "growth": growth, "note": note,
                })
                prev = g
    return out


def week_start(d):
    return d - timedelta(days=d.weekday())


def week_label(d):
    y, w, _ = d.isocalendar()
    return f"{y}-W{w:02d}"


def month_start(d):
    return date(d.year, d.month, 1)


def month_label(d):
    return d.strftime("%Y-%m")


# ---------- 问题 ----------

def build_problems(data, a):
    stats = data["stats"]
    drills = data["drills"]
    stale = getattr(a, "stale", DEFAULT_STALE)
    drill_days = getattr(a, "drill_days", DEFAULT_DRILL_DAYS)
    out = []
    for st in stats:
        name = st["system"]
        unit = " 期" if st["freq"] == "每周" else " 天"
        for r in st["recs"]:
            if r["result"] == "失败":
                out.append({"lv": "高", "type": "备份失败", "system": name, "date": r["date"],
                            "row": r["row"], "what": f"{fmt_d(r['date'])} 备份失败"
                                    + (f"（{r['kind']}）" if r["kind"] else "")
                                    + (f"：{r['note']}" if r["note"] else ""),
                            "how": "看备份日志的错误信息：存储空间、权限、超时、数据库在线状态；"
                                   "当天补一次，别等下次计划"})
        if st["streak"] >= 2:
            out.append({"lv": "高", "type": "连续失败", "system": name, "date": st["last"],
                        "what": f"连续失败 {st['streak']}{unit}（最长 {st['max_streak']}{unit}）",
                        "how": "连续失败多半是同一个原因没解决：先停掉自动重试，人工跑一次定位；"
                               "超过 2 天的要先确认有没有可用副本"})
        if st["last_ok"] is None:
            out.append({"lv": "高", "type": "从未成功", "system": name, "date": st["last"],
                        "what": f"表里 {st['n']} 条记录没有一次成功",
                        "how": "先确认这些记录是不是都失败了；一次没成功过说明备份任务从没跑通，优先处理"})
        elif st["since_ok"] is not None and st["since_ok"] > stale:
            out.append({"lv": "高", "type": "长期没成功", "system": name, "date": st["last_ok"],
                        "what": f"最后一次成功是 {fmt_d(st['last_ok'])}，已经 {st['since_ok']} 天",
                        "how": f"超过 {stale} 天没有可用备份，风险很高：今天人工跑一次并确认能恢复"})
        for d in st["missing"]:
            out.append({"lv": "高" if st["freq"] == "每天" else "中", "type": "缺失", "system": name,
                        "date": d,
                        "what": (f"{fmt_d(d)} 没有备份记录（计划{st['freq']}）" if st["freq"] == "每天"
                                 else f"{fmt_d(d)} 这一周没有备份记录（计划每周）"),
                        "how": "确认是计划没跑、记录没导，还是当天停机：缺的那天补不了就记清原因，"
                               "并在下一次全量后做一次恢复验证"})
        for r in st["recs"]:
            for fl in r["flags"]:
                if fl.startswith("大小骤降"):
                    out.append({"lv": "中", "type": "大小骤降", "system": name, "date": r["date"],
                                "row": r["row"], "what": f"{fmt_d(r['date'])} {r['kind'] or '备份'}只有 {num(r['size'])} GB，{fl}",
                                "how": "先看是不是漏备了目录、归档策略变了、数据库截断日志；"
                                       "连续两天都偏小要当故障处理"})
                elif fl.startswith("耗时翻倍"):
                    out.append({"lv": "中", "type": "耗时翻倍", "system": name, "date": r["date"],
                                "row": r["row"], "what": f"{fmt_d(r['date'])} 用了 {num(r['minutes'], 0)} 分钟，{fl}",
                                "how": "看是不是数据量涨了、存储变慢、任务排队；"
                                       "按当前耗时算会不会跑进下一个备份窗口"})
        mine = st["drills"]
        if not mine:
            out.append({"lv": "中", "type": "从未演练", "system": name, "date": None,
                        "what": "没有任何恢复演练记录",
                        "how": "备份没验证过等于没有：安排一次恢复到临时环境，记录耗时和问题"})
        elif st["last_drill"]["result"] == "失败":
            out.append({"lv": "高", "type": "演练失败", "system": name, "date": st["last_drill"]["date"],
                        "what": f"{fmt_d(st['last_drill']['date'])} 恢复演练失败"
                                + (f"：{st['last_drill']['problem']}" if st["last_drill"]["problem"] else ""),
                        "how": "演练失败说明真出事时恢复不了：按问题清单整改后重做，整改前当没有这份备份"})
        elif st["drill_gap"] is not None and st["drill_gap"] > drill_days:
            out.append({"lv": "中", "type": "演练超期", "system": name, "date": st["last_drill"]["date"],
                        "what": f"最近一次演练是 {fmt_d(st['last_drill']['date'])}，已经 {st['drill_gap']} 天",
                        "how": f"恢复演练建议 {drill_days} 天一次；排进本月计划"})
    known = {st["system"] for st in stats}
    for d in drills:
        if d["system"] and d["system"] not in known:
            out.append({"lv": "低", "type": "数据待核", "system": d["system"], "date": d["date"],
                        "what": f"演练记录里的系统「{d['system']}」在备份记录里没有",
                        "how": "确认系统名写法是不是和备份记录一致，或者这个系统没在备份清单里"})
    for p in data["probs"]:
        if p["lv"] == "✘":
            out.append({"lv": "低", "type": "数据待核", "system": p.get("system", ""), "date": p.get("date"),
                        "row": p.get("row") or None,
                        "what": p["what"], "how": p["fix"]})
    out.sort(key=lambda x: (LEVEL_ORDER[x["lv"]], x["date"] or date(9999, 12, 31), x["system"]))
    return out


def validate(recs, drills, stats, a, cols):
    probs = []

    def add(lv, cat, row, system, what, fix, d=None):
        probs.append({"lv": lv, "cat": cat, "row": row, "system": system,
                      "what": what, "fix": fix, "date": d})

    for r in recs:
        if not r["system"]:
            add("✘", "系统", r["row"], "", "没写系统名", "补上系统名，和另外几行写法一致")
        if r["date"] is None:
            add("✘", "日期", r["row"], r["system"],
                f"日期「{r['raw_date'] or '空'}」认不出",
                "写成 2026-12-05 / 2026/12/5 / 2026年12月5日 / 20261205，"
                "只写「12月5日」认不出，补上年份", None)
        if not r["raw_result"]:
            add("⚠", "结果", r["row"], r["system"], "结果没填",
                "填 成功 或 失败；没填的按未成功算，会拉低成功率", r["date"])
        elif r["result"] is None:
            add("✘", "结果", r["row"], r["system"],
                f"结果「{r['raw_result']}」认不出",
                "只能写 成功 或 失败；部分成功、跳过、待定这类归不进成功率的，改成实际结果再跑", r["date"])
        if r["result"] == "部分成功":
            add("⚠", "结果", r["row"], r["system"],
                f"结果写成「{r['raw_result']}」", "按未成功算；确认算不算成功，改成 成功 或 失败", r["date"])
        if r["size"] is not None and r["size"] < 0:
            add("✘", "大小", r["row"], r["system"],
                f"大小为负数（{num(r['size'])} GB）",
                "备份大小不可能是负的：多半是导出时算错或单位写错，改成真实大小或留空", r["date"])
        if r["minutes"] is not None and r["minutes"] < 0:
            add("✘", "耗时", r["row"], r["system"],
                f"耗时为负数（{num(r['minutes'], 0)} 分钟）",
                "耗时不能是负数：改成实际分钟数，没跑完的留空", r["date"])
        if r["raw_kind"] and r["kind"] is None:
            add("⚠", "类型", r["row"], r["system"],
                f"类型「{r['raw_kind']}」认不出",
                "写成 全量 / 增量（完整、差异 也认）", r["date"])
        if r["raw_freq"] and r["freq"] is None:
            add("⚠", "频率", r["row"], r["system"],
                f"计划频率「{r['raw_freq']}」认不出",
                "写成 每天 / 每周；整列不写就按 --freq 的默认值算", r["date"])

    groups = {}
    for r in recs:
        if r["system"] and r["date"] and r["kind"] == "全量":
            groups.setdefault((r["system"], r["date"]), []).append(r["row"])
    for (name, d), rows in sorted(groups.items(), key=lambda x: (x[0][0], x[0][1])):
        if len(rows) > 1:
            add("✘", "重复全量", rows[1], name,
                f"{fmt_d(d)} 有 {len(rows)} 条全量记录（第 {'、'.join(str(x) for x in rows)} 行）",
                "同一天只留一条全量，重跑的把旧记录删掉或标成「重跑」，不然容量和次数都会算重", d)

    for d in drills:
        if not d["system"]:
            add("✘", "演练", d["row"], "", "没写系统名", "补上系统名")
        if d["date"] is None:
            add("✘", "演练日期", d["row"], d["system"],
                f"演练日期「{d['raw_date'] or '空'}」认不出",
                "补全年份，写成 2026-12-05 这样", None)
        if d["raw_result"] and d["result"] is None:
            add("✘", "演练结果", d["row"], d["system"],
                f"演练结果「{d['raw_result']}」认不出",
                "只能写 成功 或 失败；做了一半写 失败 并在问题列写清", d["date"])
        if d["minutes"] is not None and d["minutes"] < 0:
            add("✘", "演练耗时", d["row"], d["system"],
                "演练耗时为负数", "改成实际分钟数", d["date"])

    conflicts = []
    for st in stats:
        vals = {r["freq"] for r in st["recs"] if r["freq"]}
        if len(vals) > 1:
            conflicts.append(st["system"])
    for name in conflicts:
        add("⚠", "频率", 0, name, f"{name} 的计划频率一列里既有每天又有每周",
            "同一个系统只能有一种计划频率：按实际计划填，或者整列留空用 --freq")

    probs.sort(key=lambda p: (0 if p["lv"] == "✘" else 1 if p["lv"] == "⚠" else 2, p["row"] or 0))
    return probs


# ---------- Excel ----------

def head_row(ws, row, head, widths=None, freeze=None):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    fill = PatternFill("solid", fgColor="DCE6F1")
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    if freeze:
        ws.freeze_panes = freeze


def check_xlsx(out, data, trends, problems, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    grey = PatternFill("solid", fgColor="EDEDED")
    green = PatternFill("solid", fgColor="E2EFDA")
    wb = Workbook()

    # 一、明细
    ws = wb.active
    ws.title = "明细"
    ws["A1"] = f"备份检查明细（基准日 {data['today'].isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    for i, t in enumerate(meta, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(meta) + 1
    head = ["序号", "日期", "星期", "系统", "类型", "大小（GB）", "耗时（分钟）", "结果",
            "存储位置", "计划频率", "标记", "备注"]
    head_row(ws, hrow, head, [5, 11, 6, 18, 7, 10, 11, 9, 18, 9, 30, 24],
             freeze=ws.cell(hrow + 1, 4))
    detail = []
    for st in data["stats"]:
        for d in st["missing"]:
            detail.append({"sort": d, "date": d, "system": st["system"], "kind": "", "size": None,
                           "minutes": None, "result": "未备份", "place": "", "freq": st["freq"],
                           "flag": "缺失（计划没有记录）" if st["freq"] == "每天" else "缺失（这一周没有记录）",
                           "note": "", "bad": True})
        for r in st["recs"]:
            detail.append({"sort": r["date"], "date": r["date"], "system": st["system"],
                           "kind": r["kind"] or r["raw_kind"], "size": r["size"], "minutes": r["minutes"],
                           "result": r["result"] or r["raw_result"], "place": r["place"],
                           "freq": st["freq"], "flag": "；".join(r["flags"]), "note": r["note"],
                           "bad": r["result"] != "成功"})
    for r in data["recs"]:
        if r["date"] is None:
            detail.append({"sort": date(9999, 1, 1), "date": None, "system": r["system"],
                           "kind": r["kind"] or r["raw_kind"], "size": r["size"], "minutes": r["minutes"],
                           "result": r["result"] or r["raw_result"], "place": r["place"],
                           "freq": "", "flag": "；".join(["日期认不出"] + r["flags"]), "note": r["note"],
                           "bad": True})
    detail.sort(key=lambda x: (x["sort"], x["system"]))
    for i, d in enumerate(detail, 1):
        r = hrow + i
        vals = [i, d["date"], f"周{WEEKDAYS[d['date'].weekday()]}" if d["date"] else "", d["system"],
                d["kind"], d["size"], d["minutes"], d["result"], d["place"], d["freq"], d["flag"], d["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j == 2 and d["date"]:
                c.number_format = "yyyy-mm-dd"
            elif j == 6:
                c.number_format = "#,##0.0"
            elif j == 7:
                c.number_format = "#,##0"
        if d["result"] == "未备份":
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = grey
        elif d["result"] == "失败":
            for j in (8, 11):
                ws.cell(r, j).fill = red
        elif d["bad"] or d["flag"]:
            for j in (8, 11):
                ws.cell(r, j).fill = yellow

    # 二、按系统
    ws2 = wb.create_sheet("按系统")
    head = ["系统", "计划频率", "备份记录", "成功", "失败", "其他", "成功率", "缺失期数", "缺失天数",
            "连续失败（当前）", "最长连续失败", "首次备份", "最近备份", "最近成功", "距最近成功（天）",
            "演练次数", "最近演练", "距最近演练（天）", "最近演练结论", "提示"]
    head_row(ws2, 1, head, [18, 9, 9, 7, 7, 7, 9, 9, 9, 12, 12, 11, 11, 11, 13, 9, 11, 13, 13, 40],
             freeze="C2")
    for i, st in enumerate(data["stats"], 2):
        vals = [st["system"], st["freq"], st["n"], st["ok"], st["fail"], st["other"], pct(st["rate"]),
                st["miss_n"], st["miss_days"], st["streak"], st["max_streak"],
                st["first"], st["last"], st["last_ok"], st["since_ok"],
                len(st["drills"]), st["last_drill"]["date"] if st["last_drill"] else None,
                st["drill_gap"], st["drill_verdict"], "；".join(st["flags"])]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i, j, v)
            if j in (12, 13, 14, 17):
                c.number_format = "yyyy-mm-dd"
            elif j == 7:
                c.alignment = Alignment(horizontal="center")
        if st["rate"] is not None and st["rate"] < 1:
            ws2.cell(i, 7).fill = yellow
        if st["last_drill"] and st["last_drill"]["result"] == "失败":
            ws2.cell(i, 19).fill = red
        elif st["drill_verdict"] == "从未演练":
            ws2.cell(i, 19).fill = yellow
    if not data["stats"]:
        ws2.cell(2, 1, "没有可统计的系统")

    # 三、趋势
    ws3 = wb.create_sheet("趋势")
    head = ["周期类型", "周期", "系统", "记录数", "合计（GB）", "全量（GB）", "增量（GB）",
            "上期（GB）", "环比", "说明"]
    head_row(ws3, 1, head, [9, 11, 18, 8, 12, 12, 12, 12, 10, 24], freeze="D2")
    for i, t in enumerate(trends, 2):
        vals = [t["kind"], t["label"], t["system"], t["n"], round(t["total"], 1), round(t["full"], 1),
                round(t["incr"], 1), round(t["prev"], 1) if t["prev"] is not None else None,
                f"{t['growth'] * 100:+.1f}%" if t["growth"] is not None else "—", t["note"]]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(i, j, v)
            if j in (5, 6, 7, 8):
                c.number_format = "#,##0.0"
        if t["system"] == "（全部系统）":
            for j in range(1, len(head) + 1):
                ws3.cell(i, j).font = Font(bold=True)
            ws3.cell(i, 3).fill = head_fill
    if not trends:
        ws3.cell(2, 1, "没有可算趋势的记录（缺大小或大小都是 0）")

    # 四、问题清单
    ws4 = wb.create_sheet("问题清单")
    head = ["序号", "等级", "类型", "系统", "日期", "行", "说明", "建议"]
    head_row(ws4, 1, head, [5, 6, 11, 18, 11, 6, 52, 52], freeze="C2")
    for i, p in enumerate(problems, 2):
        vals = [i - 1, p["lv"], p["type"], p["system"], p["date"], p.get("row"),
                p["what"], p["how"]]
        for j, v in enumerate(vals, 1):
            c = ws4.cell(i, j, v)
            if j == 5:
                c.number_format = "yyyy-mm-dd"
            if j >= 7:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        if p["lv"] == "高":
            ws4.cell(i, 2).fill = red
        elif p["lv"] == "中":
            ws4.cell(i, 2).fill = yellow
        elif p["lv"] == "低":
            ws4.cell(i, 2).fill = green
    if not problems:
        ws4.cell(2, 1, "·")
        ws4.cell(2, 6, "没查出问题")
    wb.save(str(out))


# ---------- Markdown ----------

def md_table(head, rows):
    out = ["| " + " | ".join(head) + " |", "|" + "|".join("---" for _ in head) + "|"]
    for r in rows:
        out.append("| " + " | ".join("" if v is None else str(v).replace("|", "/") for v in r) + " |")
    return "\n".join(out)


def report_md(out, data, trends, problems, meta):
    st = data["stats"]
    today = data["today"]
    days = sorted({r["date"] for r in data["recs"] if r["date"]})
    n = sum(s["n"] for s in st)
    ok = sum(s["ok"] for s in st)
    fail = sum(s["fail"] for s in st)
    other = sum(s["other"] for s in st)
    miss_days = sum(s["miss_days"] for s in st)
    drilled = [s for s in st if s["drills"]]
    hi = [p for p in problems if p["lv"] == "高"]
    mid = [p for p in problems if p["lv"] == "中"]
    low = [p for p in problems if p["lv"] == "低"]
    last_drill = max((s["last_drill"]["date"] for s in st if s["last_drill"]), default=None)
    L = ["# 备份与恢复检查月报", ""]
    L.append(f"统计期间：{fmt_d(days[0]) if days else '—'} ~ {fmt_d(days[-1]) if days else '—'}"
             f"，基准日 {today.isoformat()}")
    L.append("")
    L += [m for m in meta]
    L.append("")
    L.append("## 一、总体")
    L.append("")
    L.append(f"- 系统 {len(st)} 个，备份记录 {n} 次：成功 {ok}、失败 {fail}、其他 {other}")
    L.append(f"- 备份成功率 {pct(ok / n if n else None)}（成功 ÷ 有记录的次数）")
    L.append(f"- 缺失 {sum(s['miss_n'] for s in st)} 处，折合 {miss_days} 天"
             "（计划每天按天、计划每周按期折 7 天）")
    streak_txt = "、".join(f"{s['system']} {s['streak']}" + (" 期" if s["freq"] == "每周" else " 天")
                           for s in st if s["streak"])
    L.append(f"- 连续失败：{streak_txt or '无'}")
    stale_days = data.get("stale", DEFAULT_STALE)
    stale = [s for s in st if s["last_ok"] is None or (s["since_ok"] or 0) > stale_days]
    L.append(f"- 超过 {stale_days} 天没有成功备份：{'、'.join(s['system'] for s in stale) or '无'}")
    L.append(f"- 恢复演练覆盖 {len(drilled)} / {len(st)} 个系统（{pct(len(drilled) / len(st) if st else None)}），"
             f"最近一次演练 {fmt_d(last_drill)}"
             + (f"（{max((today - last_drill).days, 0)} 天前）" if last_drill else ""))
    L.append(f"- 问题：高 {len(hi)}、中 {len(mid)}、低 {len(low)}")
    L.append("")
    L.append("## 二、各系统")
    L.append("")
    L.append(md_table(
        ["系统", "计划", "记录", "成功", "失败", "成功率", "缺失", "连续失败", "距最近成功", "最近演练", "结论"],
        [[s["system"], s["freq"], s["n"], s["ok"], s["fail"], pct(s["rate"]),
          (f"{s['miss_n']} 期" if s["freq"] == "每周" else f"{s['miss_n']} 天") if s["miss_n"] else "—",
          f"{s['streak']} 天" if s["streak"] else "—",
          f"{s['since_ok']} 天" if s["since_ok"] is not None else "从未成功",
          f"{fmt_d(s['last_drill']['date'])}（{s['drill_verdict']}）" if s["last_drill"] else "从未演练",
          "正常" if not s["flags"] else s["flags"][0]] for s in st]))
    L.append("")
    L.append("## 三、需要处理的问题")
    L.append("")
    if not problems:
        L.append("没查出问题。")
    for lv, items in (("高", hi), ("中", mid), ("低", low)):
        if not items:
            continue
        L.append(f"### {lv}（{len(items)}）")
        L.append("")
        for i, p in enumerate(items, 1):
            L.append(f"{i}. **{p['type']}·{p['system']}**"
                     + (f"（{fmt_d(p['date'])}）" if p["date"] else "") + f"：{p['what']}")
            L.append(f"   - 怎么办：{p['how']}")
        L.append("")
    L.append("## 四、容量趋势")
    L.append("")
    tot = [t for t in trends if t["kind"] == "周" and t["system"] == "（全部系统）"]
    if not tot:
        tot = [t for t in trends if t["kind"] == "月" and t["system"] == "（全部系统）"]
    if tot:
        L.append("全部系统合计，按周：" if tot[0]["kind"] == "周" else "全部系统合计，按月：")
        L.append("")
        L.append(md_table(["周期", "记录", "合计 GB", "全量 GB", "增量 GB", "环比"],
                          [[t["label"], t["n"], num(t["total"]), num(t["full"]), num(t["incr"]),
                            f"{t['growth'] * 100:+.1f}%" if t["growth"] is not None else "—"] for t in tot]))
        L.append("")
        L.append("按系统的周/月明细在检查表「趋势」页；含全量的周期总量会跳一下，"
                 "看趋势时把全量和增量分开比。")
    else:
        L.append("没有可算趋势的记录（记录里缺大小，或者大小都是 0）。")
    L.append("")
    L.append("## 五、恢复演练")
    L.append("")
    if data["drills"]:
        L.append(md_table(["系统", "最近演练", "距今", "结果", "耗时（分钟）", "问题"],
                          [[s["system"], fmt_d(s["last_drill"]["date"]), f"{s['drill_gap']} 天",
                            s["drill_verdict"],
                            num(s["last_drill"]["minutes"], 0) if s["last_drill"]["minutes"] is not None else "—",
                            s["last_drill"]["problem"] or "—"] for s in st if s["last_drill"]]))
        never = [s["system"] for s in st if not s["drills"]]
        if never:
            L.append("")
            L.append("从未演练：" + "、".join(never) + "。")
    else:
        L.append("没读到恢复演练记录：这次只算备份，演练覆盖率和最近演练间隔看不了。")
    L.append("")
    L.append("## 六、建议动作")
    L.append("")
    acts = []
    if hi:
        acts.append("先处理高的：失败的当天补一次，连续失败的停掉自动重试、人工定位。")
    if any(s["miss_n"] for s in st):
        acts.append("缺失的那几天核对计划任务和导出：是没跑、没导，还是停机。")
    if any(not s["drills"] for s in st):
        acts.append("从没演练过的系统排一次恢复到临时环境，记录耗时和问题。")
    if any(s["last_drill"] and s["last_drill"]["result"] == "失败" for s in st):
        acts.append("演练失败的按问题整改后重做，整改前当这个系统的备份不可用。")
    if not acts:
        acts.append("这期没查出问题，按计划继续；下期对比容量趋势有没有异常增长。")
    for i, x in enumerate(acts, 1):
        L.append(f"{i}. {x}")
    L.append("")
    L.append("## 七、口径和没算的")
    L.append("")
    L.append("- 成功率 = 成功次数 ÷ 有记录的备份次数（结果为「部分成功」「认不出」的算未成功）。")
    L.append("- 缺失只算首条记录到最后一条记录之间：最近一次之后有没有断，看「距最近成功」。")
    L.append("- 计划每天按自然日算缺失；计划每周按首条记录起每 7 天一期，缺一期折合 7 天。")
    L.append("- 大小骤降、耗时翻倍只和同系统、同类型（全量对全量、增量对增量）的近 7 天成功记录比，"
             "所以增量不会因为比全量小被误报。")
    L.append("- 容量趋势把全量和增量都算进去，含全量的周期会跳；不区分压缩前后、不扣重删。")
    L.append("- 只按表里的记录算：备份实际能不能恢复，以恢复演练结果为准。")
    L.append("")
    L.append(f"> {DISCLAIM}")
    out.write_text("\n".join(L) + "\n", encoding="utf-8")


# ---------- 命令 ----------

def cmd_report(a):
    data = load(a)
    trends = build_trends(data["recs"])
    problems = build_problems(data, a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "备份检查表.xlsx")
    md = hk.new_path(out_dir / "备份检查月报.md")

    days = sorted({r["date"] for r in data["recs"] if r["date"]})
    meta = [f"数据来源：{data['f'].name}（工作表「{data['sheet']}」）"
            + (f"；恢复演练：{data['dsrc']}（工作表「{data['dsheet']}」）" if data["drills"] else "")
            + f"，按 {data['today'].isoformat()} 算好；表改过之后要重新跑。",
            f"计划频率：每天按自然日算缺失，每周按 7 天一期；骤降阈值 {a.drop:.0%}、"
            f"耗时倍数 {a.slow:g}、{a.stale} 天没成功算异常。"]
    check_xlsx(xls, data, trends, problems, meta)
    report_md(md, data, trends, problems, meta)

    st = data["stats"]
    n = sum(s["n"] for s in st)
    ok = sum(s["ok"] for s in st)
    drilled = [s for s in st if s["drills"]]
    print(f"读表：{data['f'].name}（工作表「{data['sheet']}」）"
          f"　期间 {fmt_d(days[0]) if days else '—'} ~ {fmt_d(days[-1]) if days else '—'}"
          f"（{(days[-1] - days[0]).days + 1 if days else 0} 天）　基准日 {data['today'].isoformat()}")
    print(f"恢复演练：{(data['dsrc'] + '（工作表「' + data['dsheet'] + '」）') if data['drills'] else '没读到'}"
          f"　{len(data['drills'])} 条")
    print("认出 " + str(len(data["cols"])) + " 列："
          + "、".join(ROLE_NAME[r] for r in B_ORDER if r in data["cols"]))
    print(f"\n一、各系统（{len(st)} 个，备份 {n} 次，成功 {ok} 次，"
          f"成功率 {pct(ok / n if n else None)}）")
    rows = [[s["system"], s["freq"], s["n"], s["ok"], s["fail"], pct(s["rate"]),
             s["miss_n"], s["streak"],
             s["since_ok"] if s["since_ok"] is not None else "从未",
             s["drill_verdict"]] for s in st]
    if rows:
        print_table(["系统", "计划", "记录", "成功", "失败", "成功率", "缺失", "连败", "距成功", "演练"], rows)

    hi = [p for p in problems if p["lv"] == "高"]
    mid = [p for p in problems if p["lv"] == "中"]
    low = [p for p in problems if p["lv"] == "低"]
    print(f"\n二、要处理的问题（高 {len(hi)}、中 {len(mid)}、低 {len(low)}）")
    if not problems:
        print("  没查出问题。")
    for p in problems[:10]:
        print(f"  【{p['lv']}·{p['type']}】{p['system']}"
              + (f" {fmt_d(p['date'])}" if p["date"] else "") + f"：{p['what']}")
    if len(problems) > 10:
        print(f"  …… 还有 {len(problems) - 10} 条，见检查表「问题清单」页")

    print("\n三、容量趋势（最近 4 个周期，全部系统合计）")
    tot = [t for t in trends if t["kind"] == "周" and t["system"] == "（全部系统）"][-4:]
    if tot:
        print_table(["周期", "记录", "合计GB", "全量GB", "增量GB", "环比"],
                    [[t["label"], t["n"], num(t["total"]), num(t["full"]), num(t["incr"]),
                      f"{t['growth'] * 100:+.1f}%" if t["growth"] is not None else "—"] for t in tot])
    else:
        print("  没有可算趋势的记录。")

    bad = [p for p in data["probs"] if p["lv"] == "✘"]
    warn = [p for p in data["probs"] if p["lv"] == "⚠"]
    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条"
          + ("（先跑 check 看怎么改）" if bad or warn else ""))

    print("\n已生成：")
    print(f"  {xls}")
    print("    4 张表：明细（含缺失的日子）、按系统、趋势（周/月环比）、问题清单")
    print(f"  {md}")
    print("    七个部分：总体、各系统、要处理的问题、容量趋势、恢复演练、建议动作、口径")
    print(f"\n恢复演练覆盖 {len(drilled)}/{len(st)} 个系统。检查只按表里的记录算，"
          "备份能不能恢复以演练结果为准。")
    return 0


def cmd_check(a):
    data = load(a)
    probs = data["probs"]
    bad = [p for p in probs if p["lv"] == "✘"]
    warn = [p for p in probs if p["lv"] == "⚠"]
    print(f"备份数据检查：{data['f'].name}（工作表「{data['sheet']}」）"
          f"　{len(data['recs'])} 条备份、{len(data['drills'])} 条演练"
          f"　基准日 {data['today'].isoformat()}")
    print("认出 " + str(len(data["cols"])) + " 列："
          + "、".join(ROLE_NAME[r] for r in B_ORDER if r in data["cols"]))
    for role in ("date", "system", "result"):
        if role not in data["cols"]:
            print(f"  ✘ 缺列：{ROLE_NAME[role]}")
    if "size" not in data["cols"]:
        print("  ⚠ 没有「大小」列：容量趋势和大小骤降做不了，其余照常")
    if "minutes" not in data["cols"]:
        print("  ⚠ 没有「耗时」列：耗时翻倍查不了")
    if not data["drills"]:
        print("  ⚠ 没读到恢复演练记录：演练覆盖率和最近演练间隔算不了")
    print()

    def dump(items, tag, head):
        if not items:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items)}）")
        for i, p in enumerate(items, 1):
            where = f"第 {p['row']} 行" if p["row"] else "整列"
            print(f"  {i}. {p['system'] or '（没写系统）'}（{where}）　{p['what']}")
            print(f"     怎么改：{p['fix']}")

    dump(bad, "✘", "必须改：不改的话成功率、缺失天数、趋势都会算歪")
    print()
    dump(warn, "⚠", "留意：数据缺口和口径问题")
    print(f"\n合计：备份 {len(data['recs'])} 条、演练 {len(data['drills'])} 条，"
          f"✘ {len(bad)} 条，⚠ {len(warn)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 report；不然检查表和月报里的数都不可信。")
    else:
        print("✘ 没有；可以跑 report 出检查表和月报。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)

    def d(i):
        return today - timedelta(days=i)

    bhead = ["日期", "系统", "类型", "大小（GB）", "耗时（分钟）", "结果", "存储位置", "计划频率", "备注"]
    brows = []

    # OA 文件服务器：11 天里 10 条记录（中间缺 1 天），最后一次失败 → 成功率 90%、缺失 1 天、连败 1
    for i in range(11):
        day = today - timedelta(days=10 - i)
        if i == 6:
            continue
        failed = i == 10
        brows.append([day, "OA 文件服务器", "全量",
                      None if failed else round(118 + i * 1.4, 1),
                      None if failed else round(36 + i * 0.9),
                      "失败" if failed else "成功", "NAS-01 / backup/oa", "每天",
                      "归档目录权限报错，任务中断" if failed else ""])

    # ERP 数据库：周日全量、其余增量；一次增量明显偏小、一次全量耗时翻倍、一次增量失败、一次全量重跑
    for i in range(14):
        day = today - timedelta(days=13 - i)
        full = day.weekday() == 6
        kind = "全量" if full else "增量"
        size = round(418 + i * 1.5, 1) if full else round(7.2 + (i % 4) * 0.4, 1)
        minutes = round(150 + i * 1.2) if full else round(18 + (i % 3) * 2)
        result, note = "成功", ""
        if i == 9:
            result, size, minutes, note = "失败", None, 9, "数据库连接超时"
        if not full and i == 6:
            size, note = 1.6, "只备了归档表，主表没进备份集"
        if full and i == 12:
            minutes, note = 285, "存储阵列重建，写入变慢"
        brows.append([day, "ERP 数据库", kind, size, minutes, result, "备份一体机 / erp", "每天", note])
    last_full = [b for b in brows if b[1] == "ERP 数据库" and b[2] == "全量"][-1]
    brows.append([last_full[0], "ERP 数据库", "全量", last_full[3], last_full[4], "成功",
                  "备份一体机 / erp", "每天", "当日重跑，旧记录没删（重复全量）"])

    # 财务系统：每周一次，中间缺一周；有一条结果写成「跳过」
    for k in range(8):
        if k == 3:
            continue
        day = today - timedelta(days=7 * (7 - k))
        result = "跳过" if k == 5 else "成功"
        brows.append([day, "财务系统", "全量", None if result != "成功" else round(210 + k * 3.2, 1),
                      None if result != "成功" else round(58 + k * 1.5),
                      result, "异地机房 / fin", "每周",
                      "月末结账窗口，按计划跳过" if result == "跳过" else ""])

    # 邮件系统：14 天每天全量，从没演练；一条大小 -1、一条耗时 -5、多一条日期没写年份的行
    for i in range(14):
        day = today - timedelta(days=13 - i)
        size = -1 if i == 8 else round(62 + i * 0.5, 1)
        minutes = -5 if i == 5 else round(26 + (i % 4) * 1.5)
        brows.append([day, "邮件系统", "全量", size, minutes, "成功", "NAS-02 / mail", "每天", ""])
    brows.append(["11月3日", "邮件系统", "全量", 63.5, 27, "成功", "NAS-02 / mail", "每天",
                  "导出时日期丢了年份"])

    dhead = ["日期", "系统", "演练结果", "耗时（分钟）", "问题"]
    drows = [
        [d(20), "财务系统", "成功", 45, "恢复后账套要重新连打印机"],
        [d(60), "ERP 数据库", "成功", 180, "恢复后需重建索引，耗时偏长"],
        [d(4), "OA 文件服务器", "失败", 120, "归档目录权限缺失，恢复到 80% 中断"],
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "备份记录.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "备份记录.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "备份记录"
    ws["A1"] = "示例备份记录（系统名、日期、大小都是编的，只用来试 check / report）"
    ws["A1"].font = Font(bold=True, size=12)
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    for j, h in enumerate(bhead, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(brows, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            elif j == 4:
                c.number_format = "#,##0.0"
            elif j == 5:
                c.number_format = "#,##0"
    for j, w in enumerate([12, 16, 7, 11, 12, 8, 20, 9, 34], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("恢复演练")
    ws2["A1"] = "示例恢复演练记录（一行一次演练）"
    ws2["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(dhead, 1):
        c = ws2.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(drows, 3):
        for j, v in enumerate(row, 1):
            c = ws2.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([12, 16, 10, 12, 40], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))

    print(f"已存：{out}")
    print(f"备份记录 {len(brows)} 条、恢复演练 {len(drows)} 条（4 个系统），故意留了 5 处问题：")
    print("  1. OA 文件服务器：11 天里缺 1 天，最后一天备份失败（成功率 90%、缺失 1 天、连败 1）")
    print("  2. ERP 数据库：有一条增量只有 1.6 GB（大小骤降）、一条全量 285 分钟（耗时翻倍），"
          "还有一条同日重复全量")
    print("  3. 财务系统：有一周没备份，有一条结果写成「跳过」认不出")
    print("  4. 邮件系统：一条大小 -1、一条耗时 -5、一条日期只写「11月3日」")
    print("  5. 邮件系统从没做过恢复演练；OA 最近一次演练失败")
    print("\n接着跑：check 备份记录.xlsx　和　report 备份记录.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读备份记录、能写检查表 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("月度报告 .md 是手写的，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="bc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c, today=True):
        c.add_argument("file")
        c.add_argument("--drill", help="恢复演练记录单独放一个文件时指定")
        c.add_argument("--sheet", help="备份记录在 Excel 的哪张表")
        c.add_argument("--drill-sheet", help="演练记录在 Excel 的哪张表")
        c.add_argument("--freq", default=DEFAULT_FREQ, help="默认计划频率：每天 / 每周（默认每天）")
        if today:
            c.add_argument("--today", help="按哪天算（默认今天），试数据时用")

    c = s.add_parser("report", help="出备份检查表 Excel 和月度报告 Markdown")
    common(c)
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--drop", type=float, default=DEFAULT_DROP,
                   help=f"大小低于近 7 天同类型均值的多少算骤降（默认 {DEFAULT_DROP:g}）")
    c.add_argument("--slow", type=float, default=DEFAULT_SLOW,
                   help=f"耗时是近 7 天同类型均值的多少倍算翻倍（默认 {DEFAULT_SLOW:g}）")
    c.add_argument("--stale", type=int, default=DEFAULT_STALE,
                   help=f"超过多少天没成功要标出来（默认 {DEFAULT_STALE}）")
    c.add_argument("--drill-days", type=int, default=DEFAULT_DRILL_DAYS,
                   help=f"多少天没做恢复演练要标出来（默认 {DEFAULT_DRILL_DAYS}）")

    c = s.add_parser("check", help="查备份/演练记录：日期、结果、负数、重复全量")
    common(c)
    c.add_argument("--stale", type=int, default=DEFAULT_STALE)
    c.add_argument("--drop", type=float, default=DEFAULT_DROP)
    c.add_argument("--slow", type=float, default=DEFAULT_SLOW)
    c.add_argument("--drill-days", type=int, default=DEFAULT_DRILL_DAYS)

    c = s.add_parser("sample", help="造一份示例备份记录（4 个系统，故意留 5 处问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天算（默认今天）")

    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
