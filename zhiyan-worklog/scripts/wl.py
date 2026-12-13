"""工时填报助手：读工时记录表（日期、姓名、项目、任务、工时、备注），核对周工时（单日合计不等于 8、
缺填的工作日、同一人同一天同项目重复行、姓名写法不一、项目名为空、工时精度），算按人×项目的工时和
占比、按人×日的合计、工作日和休息日分开的加班，出《工时统计.xlsx》《工时周报.md》，再按常见工时系统
的导入格式出《工时导入表.xlsx》和《导出核对.md》。全部在本机算，不联网、不调模型。"""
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

DISCLAIM = ("核对只按表里的日期和工时算，不替人补工时；工作日按周一到周五，休息日按周六周日，"
            "法定节假日和调休上班请用备注写清（写「法定节假日」「调休」当天不按 8 小时卡）。"
            "缺填清单是提醒，不是考勤结论。")

STANDARD = 8.0        # 工作日应填工时
DAY_MAX = 24.0        # 单人单日上限
STEP = 0.5            # 工时最小颗粒度
HEAD_FILL = "DCE6F1"
WARN_FILL = "FFF2CC"
REST_FILL = "F2F2F2"

LEAVE_WORDS = ("请假", "休假", "年假", "事假", "病假", "调休", "出差", "公休", "法定", "婚假",
               "产假", "陪产假", "丧假", "外勤", "驻场")

EXCLUDE = ("合计", "小计", "总计", "汇总")

FIELD_CN = {"date": "日期", "name": "姓名", "empno": "工号", "proj": "项目", "code": "项目编码",
            "task": "任务", "hours": "工时", "remark": "备注"}

ALIASES = {
    "date": ("日期", "工作日期", "填报日期", "工时日期", "出勤日期", "登记日期", "日期时间", "日"),
    "name": ("姓名", "员工姓名", "人员姓名", "填表人", "员工", "名字", "人员"),
    "empno": ("工号", "员工编号", "员工号", "职工号", "人员编号", "工号/姓名", "编号"),
    "proj": ("项目名称", "项目", "客户项目", "产品线", "工程"),
    "code": ("项目编码", "项目编号", "项目代码", "项目码", "编码"),
    "task": ("任务描述", "任务名称", "任务", "工作内容", "工作事项", "事项", "内容"),
    "hours": ("工时", "工时数", "投入工时", "工作量", "小时数", "小时", "时长", "工时（小时）"),
    "remark": ("备注", "备注说明", "说明", "情况说明", "注释", "原因"),
}
FIELD_ORDER = ["date", "name", "empno", "proj", "code", "task", "hours", "remark"]

NEED = {
    "date": "「日期」列（表头写 日期 / 工作日期 / 填报日期）",
    "name": "「姓名」列（表头写 姓名 / 员工姓名 / 填表人）",
    "proj": "「项目」列（表头写 项目 / 项目名称）",
    "hours": "「工时」列（表头写 工时 / 工时数 / 小时）",
}

KINDS = [
    ("date", "✘", "日期认不出"),
    ("hours", "✘", "工时不是数字或 ≤0"),
    ("over", "✘", "单日合计超过 24 小时"),
    ("daily", "✘", "单日合计不等于 8 小时"),
    ("missing", "✘", "缺填的工作日"),
    ("dup", "⚠", "同一人同一天同一项目重复行"),
    ("blank_proj", "✘", "项目名为空"),
    ("name", "⚠", "姓名空着或写法不一致"),
    ("precision", "⚠", "工时精度超过 0.5 小时"),
]

EXCEL_EPOCH = datetime(1899, 12, 30)
SERIAL_MIN, SERIAL_MAX = 20000, 80000
FW = str.maketrans("０１２３４５６７８９．／－：　", "0123456789./-: ")
WEEK = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")


# ---------- 通用小工具 ----------

def sval(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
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


def fmt_pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def clip(s, n):
    s = str(s or "")
    return s if dw(s) <= n else s[:max(1, n - 1)] + "…"


def wd_cn(d):
    return WEEK[d.weekday()]


def is_rest(d):
    return d.weekday() >= 5


# ---------- 日期和工时 ----------

def parse_date(v):
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        f = float(v)
        if SERIAL_MIN <= f <= SERIAL_MAX:
            return (EXCEL_EPOCH + timedelta(days=f)).date()
        if 19000101 <= int(f) <= 20991231:
            s = str(int(f))
            try:
                return date(int(s[:4]), int(s[4:6]), int(s[6:]))
            except ValueError:
                return None
        return None
    s = str(v).strip().translate(FW).strip()
    if not s:
        return None
    s = s.split("T")[0].split(" ")[0]
    m = re.fullmatch(r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?", s)
    if not m:
        m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})", s)
        if m:
            try:
                return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            except ValueError:
                return None
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def to_hours(v):
    """返回 (工时, 是否认得出)。空着算认得出（值为 None）。"""
    if v is None:
        return None, True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        return float(v), True
    s = str(v).strip().translate(FW)
    if not s:
        return None, True
    s = re.sub(r"(小时|个小时|工时|h|H|hr|hrs)$", "", s).strip().replace(" ", "")
    try:
        return float(s), True
    except ValueError:
        return None, False


def month_range(text):
    m = re.fullmatch(r"(\d{4})[-/.年]?(\d{1,2})月?", str(text).strip().translate(FW))
    if not m:
        raise hk.UserError("--month 要写成 2026-11 这样（年-月）")
    y, mo = int(m.group(1)), int(m.group(2))
    if not 1 <= mo <= 12:
        raise hk.UserError("--month 的月份要在 1–12 之间，例如 2026-11")
    a = date(y, mo, 1)
    b = (date(y + 1, 1, 1) if mo == 12 else date(y, mo + 1, 1)) - timedelta(days=1)
    return a, b


# ---------- 读表 ----------

def read_book(f, sheet=None):
    if f.suffix.lower() == ".csv":
        raw = f.read_bytes()
        text = None
        for enc in ("utf-8-sig", "gb18030", "utf-8"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                pass
        if text is None:
            text = raw.decode("utf-8", "replace")
        return [list(r) for r in csv.reader(io.StringIO(text))], f.name

    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx、.xlsm、.csv")
    names = wb.sheetnames
    if sheet:
        if sheet not in names:
            raise hk.UserError(f"{f.name} 里没有「{sheet}」这个工作表；现有：" + "、".join(names))
        names = [sheet]
    best = None
    for nm in names:
        rows = [list(r) for r in wb[nm].iter_rows(values_only=True)]
        hit = detect_header(rows)
        if hit and (best is None or len(hit[1]) > len(best[2])):
            best = (nm, rows, hit[1], hit[0])
    if best is None:
        wb.close()
        raise hk.UserError(no_header_msg(f.name))
    wb.close()
    return best[1], best[0]


def match_headers(cells):
    found, used = {}, set()
    for j, raw in enumerate(cells):
        h = norm(raw)
        if not h:
            continue
        best, best_score, best_len = None, 0, 0
        for field in FIELD_ORDER:
            for a in ALIASES[field]:
                a = norm(a)
                if not a:
                    continue
                if h == a:
                    score = 3
                elif len(a) >= 2 and h.startswith(a):
                    score = 2
                elif len(a) >= 2 and a in h:
                    score = 1
                else:
                    continue
                if (score, len(a)) > (best_score, best_len):
                    best, best_score, best_len = field, score, len(a)
        if best and best not in found and j not in used:
            found[best] = j
            used.add(j)
    return found


def detect_header(rows):
    best = None
    for i, r in enumerate(rows[:15]):
        cols = match_headers(r)
        if len(cols) < 3 or not ({"date", "name", "hours"} & set(cols)):
            continue
        score = len(cols) + (3 if "hours" in cols else 0) + (2 if "date" in cols else 0) \
            + (2 if "name" in cols else 0)
        if best is None or score > best[0]:
            best = (score, cols, i)
    return (best[2], best[1]) if best else None


def no_header_msg(name):
    return (f"{name} 里没认出表头。第一行至少要写「日期」「姓名」「项目」「工时」四列，"
            f"再带上「任务」「备注」；没有示例表可以先跑 sample 造一份。")


def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


# ---------- 记录 ----------

def name_key(s):
    t = str(s or "").replace("　", "").replace("​", "")
    return re.sub(r"\s+", "", t).lower()


def is_leave(remark):
    return any(w in str(remark or "") for w in LEAVE_WORDS)


def parse_records(rows, hrow, cols):
    recs = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        if any(t in sval(cell(r, cols[k])) for t in EXCLUDE for k in ("date", "name", "proj") if k in cols):
            continue
        raw_date = cell(r, cols.get("date"))
        d = parse_date(raw_date)
        raw_name = "" if cell(r, cols.get("name")) is None else str(cell(r, cols.get("name")))
        h, ok = to_hours(cell(r, cols.get("hours")))
        rec = {
            "row": i + 1,
            "date": d,
            "raw_date": raw_date,
            "name_raw": raw_name,
            "name": raw_name.strip() or "（未填姓名）",
            "nk": name_key(raw_name),
            "empno": sval(cell(r, cols.get("empno"))),
            "proj": sval(cell(r, cols.get("proj"))),
            "code": sval(cell(r, cols.get("code"))),
            "task": sval(cell(r, cols.get("task"))),
            "hours": h,
            "hours_ok": ok,
            "raw_hours": cell(r, cols.get("hours")),
            "remark": sval(cell(r, cols.get("remark"))),
        }
        recs.append(rec)
    return recs


def build_days(recs):
    days = {}
    for r in recs:
        if r["date"] is None:
            continue
        d = days.setdefault((r["nk"], r["date"]),
                            {"name": r["name"], "date": r["date"], "rows": [], "total": 0.0,
                             "bad": 0, "leave": False})
        d["rows"].append(r)
        if r["hours"] is None:
            d["bad"] += 1
        else:
            d["total"] += r["hours"]
        if is_leave(r["remark"]):
            d["leave"] = True
    for d in days.values():
        d["total"] = round(d["total"], 2)
    return days


def span(recs):
    ds = sorted(r["date"] for r in recs if r["date"])
    return (ds[0], ds[-1]) if ds else (None, None)


def workdays(a, b):
    out, d = [], a
    while d <= b:
        if not is_rest(d):
            out.append(d)
        d += timedelta(days=1)
    return out


def people_of(recs):
    seen, out = {}, []
    for r in recs:
        if r["nk"] and r["nk"] not in seen:
            seen[r["nk"]] = True
            out.append((r["nk"], r["name"]))
    return out


def find_gaps(recs, days, a, b):
    """缺填：有人在的工作日没有记录，或者有记录但工时全是空的/认不出。"""
    out = []
    for nk, nm in people_of(recs):
        for d in workdays(a, b):
            dd = days.get((nk, d))
            if dd is None:
                out.append({"name": nm, "nk": nk, "date": d, "kind": "missing",
                            "text": "这一天没有任何填报记录"})
            elif dd["bad"] and dd["total"] <= 0 and not dd["leave"]:
                out.append({"name": nm, "nk": nk, "date": d, "kind": "blank",
                            "text": "当天有记录，但工时空着或认不出"})
    return out


# ---------- 检查 ----------

def audit(recs, vals, days, a, b):
    issues = []

    def add(kind, row, name, when, text, fix):
        issues.append({"kind": kind, "row": row, "name": name, "date": when, "text": text, "fix": fix})

    for r in recs:
        if r["date"] is None:
            if sval(r["raw_date"]).strip() == "":
                add("date", r["row"], r["name"], None, "日期空着",
                    "填上当天的日期，写成 2026-11-03（Excel 日期格式也行）")
            else:
                add("date", r["row"], r["name"], None, f"日期写的是「{clip(sval(r['raw_date']), 14)}」，认不出",
                    "改成 2026-11-03 这样的年月日；只写「11月3日」没有年份，认不出，补上年份")
        if not r["hours_ok"]:
            add("hours", r["row"], r["name"], r["date"],
                f"工时写的是「{clip(sval(r['raw_hours']), 12)}」，不是数字",
                "改成数字，按 0.5 小时一档，例如 4、7.5、8")
        elif r["hours"] is not None and r["hours"] <= 0:
            add("hours", r["row"], r["name"], r["date"],
                f"工时是 {num(r['hours'])} 小时",
                "要么填当天的实际工时；请假、出差照填 8 并在备注写「年假」「出差」；确实没干活就删掉这一行")
        if r["hours"] is not None and r["hours"] > 0 and abs(r["hours"] * 2 - round(r["hours"] * 2)) > 1e-9:
            add("precision", r["row"], r["name"], r["date"],
                f"工时 {num(r['hours'], 4)} 小时，不是 0.5 的倍数",
                "四舍五入到 0.5 一档（如 3.25 → 3.5），或者按公司最小颗粒度改，改完再核一遍当天合计")
        if not r["proj"]:
            add("blank_proj", r["row"], r["name"], r["date"], "项目名空着",
                "填上项目名（同一项目写法要固定）；公共事务写「内部运维」「部门事务」，别留空")

    # 姓名
    groups = {}
    for r in recs:
        if not r["nk"]:
            add("name", r["row"], "（空）", r["date"], "姓名空着",
                "填上填表人姓名；没有姓名这一行归不到人，统计会漏掉")
            continue
        groups.setdefault(r["nk"], []).append(r)
    for nk, rs in groups.items():
        raws = list(dict.fromkeys(r["name_raw"] for r in rs))
        if len(raws) > 1:
            rows = "、".join(str(r["row"]) for r in rs[:6])
            variants = "、".join(f"「{repr(v)[1:-1]}」" for v in raws[:4])
            add("name", None, rs[0]["name"], None,
                f"同一个人写成了 {len(raws)} 种：{variants}（第 {rows} 行）",
                "统一成一种写法（前后不要留空格、不要用全角空格），改完重跑；"
                "统计里已按同一人合并，按人看数不受影响")

    # 按人按天
    for (nk, d), dd in sorted(days.items(), key=lambda x: (x[0][1], x[0][0])):
        if dd["total"] > DAY_MAX:
            add("over", None, dd["name"], d,
                f"当天合计 {num(dd['total'])} 小时，超过 24 小时",
                "把多出来的工时改到正确日期；同一天重复贴了两遍的，删掉重复行")
        if is_rest(d):
            continue
        if dd["leave"]:
            continue
        if dd["bad"]:
            continue
        if abs(dd["total"] - STANDARD) > 1e-9:
            diff = dd["total"] - STANDARD
            add("daily", None, dd["name"], d,
                f"{wd_cn(d)} 合计 {num(dd['total'])} 小时，比 8 小时{'多' if diff > 0 else '少'} "
                f"{num(abs(diff))} 小时",
                ("多出来的算加班，确认后在备注写「加班」；如果不是加班，看看是不是把别的日子的工时贴到了这一天"
                 if diff > 0 else
                 "补齐到 8 小时；请假、出差、调休确认后照填 8 并在备注写清楚"))

    # 重复行
    dup = {}
    for r in recs:
        if r["date"] is None or not r["proj"]:
            continue
        dup.setdefault((r["nk"], r["date"], norm(r["proj"])), []).append(r)
    for (nk, d, _), rs in sorted(dup.items(), key=lambda x: (x[0][1], x[0][0])):
        if len(rs) < 2:
            continue
        total = sum(r["hours"] for r in rs if r["hours"] is not None)
        rows = "、".join(str(r["row"]) for r in rs)
        add("dup", None, rs[0]["name"], d,
            f"{wd_cn(d)}「{rs[0]['proj']}」有 {len(rs)} 行（第 {rows} 行），合计 {num(total)} 小时",
            "同一天同一项目拆成两行容易被工时系统拒收：合并成一行，或者把任务写细、在备注写明为什么拆")

    # 缺填
    for g in find_gaps(vals, days, a, b):
        add("missing", None, g["name"], g["date"],
            f"{wd_cn(g['date'])} {g['text']}",
            "补填当天工时；确实是请假、出差、调休的，照填 8 小时并在备注写「年假」「出差」，"
            "或者联系本人确认当天去哪了")

    return issues


def issue_count(issues):
    return (sum(1 for i in issues if kind_level(i["kind"]) == "✘"),
            sum(1 for i in issues if kind_level(i["kind"]) == "⚠"))


def kind_level(kind):
    return dict((k, lv) for k, lv, _ in KINDS).get(kind, "✘")


def kind_label(kind):
    return dict((k, s) for k, _, s in KINDS).get(kind, kind)


def print_issues(issues, limit=8):
    for key, lv, label in KINDS:
        items = [i for i in issues if i["kind"] == key]
        if not items:
            continue
        print(f"\n{lv} {label}（{len(items)} 条）")
        for it in items[:limit]:
            where = f"第 {it['row']} 行｜" if it["row"] else ""
            when = f"{it['date']:%m-%d}｜" if it["date"] else ""
            print(f"  · {where}{when}{it['name']}：{it['text']}")
            print(f"      → {it['fix']}")
        if len(items) > limit:
            print(f"  …另有 {len(items) - limit} 条，改完这几条重跑一遍")


# ---------- 汇总 ----------

def summarize(recs, days, a, b):
    vals = [r for r in recs if r["date"]]
    total = round(sum(r["hours"] for r in vals if r["hours"] is not None), 2)
    ppl = people_of(vals)
    ds = sorted({r["date"] for r in vals})
    return {"n": total, "people": ppl, "dates": ds, "days": len(ds),
            "workdays": len(workdays(a, b)) if a else 0, "rows": len([r for r in vals])}


def person_totals(vals):
    per = {}
    for r in vals:
        if r["hours"] is None:
            continue
        per.setdefault(r["nk"], {"name": r["name"], "total": 0.0})["total"] += r["hours"]
    for p in per.values():
        p["total"] = round(p["total"], 2)
    return per


def proj_agg(vals):
    agg = {}
    for r in vals:
        if r["hours"] is None:
            continue
        key = (r["nk"], norm(r["proj"]) or "（未填项目）")
        e = agg.setdefault(key, {"nk": r["nk"], "name": r["name"],
                                 "proj": r["proj"] or "（未填项目）", "hours": 0.0, "rows": 0})
        e["hours"] += r["hours"]
        e["rows"] += 1
    for e in agg.values():
        e["hours"] = round(e["hours"], 2)
    return sorted(agg.values(), key=lambda x: (-x["hours"], x["name"], x["proj"]))


def overtime(days):
    per, detail = {}, []
    for (nk, d), dd in sorted(days.items(), key=lambda x: (x[0][1], x[0][0])):
        p = per.setdefault(nk, {"name": dd["name"], "work": 0.0, "work_ot": 0.0,
                                "rest": 0.0, "rest_ot": 0.0, "n": 0})
        tot = dd["total"]
        if is_rest(d):
            p["rest"] += tot
            o = 0.0 if dd["leave"] else tot
            p["rest_ot"] += o
            typ = "休息日"
        else:
            p["work"] += tot
            o = 0.0 if dd["leave"] else max(0.0, tot - STANDARD)
            p["work_ot"] += o
            typ = "工作日"
        if o > 0:
            p["n"] += 1
            detail.append({"name": dd["name"], "nk": nk, "date": d, "typ": typ,
                           "total": tot, "ot": round(o, 2)})
    for p in per.values():
        for k in ("work", "work_ot", "rest", "rest_ot"):
            p[k] = round(p[k], 2)
    return per, detail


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
    ws.row_dimensions[row].height = 28


def title(ws, text, span=8, size=14):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=size)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.row_dimensions[1].height = 26


def write_stats_xlsx(out, ctx):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    a, b = ctx["a"], ctx["b"]
    wb = Workbook()

    # --- 按人×项目 ---
    ws = wb.active
    ws.title = "按人×项目"
    title(ws, "工时统计·按人×项目", 6)
    ws["A2"] = (f"来源：{ctx['src']}　期间：{a:%Y-%m-%d} ~ {b:%Y-%m-%d}　"
                f"{len(ctx['people'])} 人　总工时 {num(ctx['total'])} 小时")
    ws["A2"].font = Font(size=10, color="555555")
    head = ["姓名", "项目", "工时（小时）", "占本人", "占全部", "行数"]
    sheet_head(ws, head, [12, 24, 13, 10, 10, 7], row=4)
    r = 5
    pt = {p["nk"]: p["total"] for p in ctx["people"]}
    for e in ctx["proj_agg"]:
        own = pt.get(e["nk"]) or 0
        vals = [e["name"], e["proj"], e["hours"],
                fmt_pct(e["hours"] / own if own else None), fmt_pct(e["hours"] / ctx["total"] if ctx["total"] else None),
                e["rows"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j in (3, 4, 5):
                c.alignment = Alignment(horizontal="right")
        r += 1
    for j, v in enumerate(["合计", "", ctx["total"], "", "100%", len([x for x in ctx["vals"]])], 1):
        c = ws.cell(r, j, v)
        c.font = Font(bold=True)
        c.border = border
    ws.freeze_panes = "A5"

    # --- 按人×日 ---
    ws = wb.create_sheet("按人×日")
    dates = ctx["dates"]
    title(ws, "工时统计·按人×日合计（单位：小时）", len(dates) + 3)
    ws["A2"] = "空白＝当天没有记录；「缺」＝工作日没有填报；灰色列＝周六周日"
    ws["A2"].font = Font(size=10, color="555555")
    head = ["姓名"] + [f"{d:%m-%d}" for d in dates] + ["合计", "缺填"]
    sheet_head(ws, head, [12] + [8] * len(dates) + [10, 8], row=4)
    for j, d in enumerate(dates, 2):
        if is_rest(d):
            ws.cell(3, j, wd_cn(d)).fill = PatternFill("solid", fgColor=REST_FILL)
            ws.cell(3, j).alignment = Alignment(horizontal="center")
            ws.cell(3, j).font = Font(size=9, color="777777")
    gap_days = {(g["nk"], g["date"]) for g in ctx["gaps"]}
    r = 5
    for p in ctx["people"]:
        ws.cell(r, 1, p["name"]).border = border
        tot, miss = 0.0, 0
        for j, d in enumerate(dates, 2):
            dd = ctx["days"].get((p["nk"], d))
            c = ws.cell(r, j)
            c.border = border
            c.alignment = Alignment(horizontal="center")
            if dd is not None and dd["total"] > 0:
                c.value = dd["total"]
                tot += dd["total"]
            elif (p["nk"], d) in gap_days:
                c.value = "缺"
                c.fill = PatternFill("solid", fgColor=WARN_FILL)
                miss += 1
        ws.cell(r, len(dates) + 2, round(tot, 2)).font = Font(bold=True)
        ws.cell(r, len(dates) + 3, miss)
        r += 1
    ws.freeze_panes = "B5"

    # --- 加班 ---
    ws = wb.create_sheet("加班")
    title(ws, "加班统计（工作日超过 8 小时的部分 + 休息日工时）", 8)
    head = ["姓名", "工作日工时", "工作日加班", "休息日工时", "休息日加班", "加班合计", "有加班天数", "说明"]
    sheet_head(ws, head, [12, 12, 12, 12, 12, 12, 11, 30], row=3)
    r = 4
    for p in ctx["people"]:
        o = ctx["ot"].get(p["nk"])
        if not o:
            continue
        note = []
        if o["work_ot"] > 0:
            note.append(f"工作日加班 {num(o['work_ot'])} 小时")
        if o["rest_ot"] > 0:
            note.append(f"休息日上班 {num(o['rest_ot'])} 小时")
        if not note:
            note.append("没有加班")
        vals = [p["name"], o["work"], o["work_ot"], o["rest"], o["rest_ot"],
                round(o["work_ot"] + o["rest_ot"], 2), o["n"], "；".join(note)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
        r += 1
    r += 2
    ws.cell(r, 1, "加班明细").font = Font(bold=True, size=12)
    r += 1
    head = ["日期", "星期", "姓名", "类型", "当日合计", "加班小时", "备注"]
    sheet_head(ws, head, [12, 8, 12, 10, 10, 10, 24], row=r)
    r += 1
    for e in ctx["ot_detail"]:
        dd = ctx["days"].get((e["nk"], e["date"]))
        remark = "" if dd is None else "；".join(dict.fromkeys(x["remark"] for x in dd["rows"] if x["remark"]))
        vals = [e["date"], wd_cn(e["date"]), e["name"], e["typ"], e["total"], e["ot"], clip(remark, 40)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j == 1:
                c.number_format = "yyyy-mm-dd"
        r += 1
    if not ctx["ot_detail"]:
        ws.cell(r, 1, "没有加班。")

    # --- 缺填清单 ---
    ws = wb.create_sheet("缺填清单")
    title(ws, "缺填清单（工作日应填 8 小时）", 5)
    head = ["姓名", "日期", "星期", "情况", "怎么补"]
    sheet_head(ws, head, [12, 12, 8, 26, 46], row=3)
    r = 4
    for g in ctx["gaps"]:
        vals = [g["name"], g["date"], wd_cn(g["date"]), g["text"],
                "补填实际工时；请假、出差照填 8 小时并在备注写清"]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j == 2:
                c.number_format = "yyyy-mm-dd"
        r += 1
    if not ctx["gaps"]:
        ws.cell(4, 1, "没有缺填。")
    ws.freeze_panes = "A4"

    # --- 明细 ---
    ws = wb.create_sheet("明细")
    title(ws, "明细（原表 + 核对标记）", 10)
    head = ["行号", "日期", "星期", "姓名", "项目", "任务", "工时", "备注", "休息日", "标记"]
    sheet_head(ws, head, [7, 12, 7, 10, 18, 18, 8, 24, 7, 30], row=3)
    by_row = {}
    for i in ctx["issues"]:
        if i["row"]:
            by_row.setdefault(i["row"], []).append(i["text"])
    r = 4
    for rec in ctx["recs"]:
        marks = by_row.get(rec["row"], [])
        vals = [rec["row"], rec["date"], wd_cn(rec["date"]) if rec["date"] else "",
                rec["name"], rec["proj"], rec["task"], rec["hours"],
                clip(rec["remark"], 30), "是" if rec["date"] and is_rest(rec["date"]) else "",
                clip("；".join(marks), 36)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j == 2:
                c.number_format = "yyyy-mm-dd"
        if marks:
            ws.cell(r, 10).fill = PatternFill("solid", fgColor=WARN_FILL)
        r += 1
    ws.freeze_panes = "A4"
    wb.save(str(out))


def weekly_md(ctx):
    a, b = ctx["a"], ctx["b"]
    lines = [f"# 工时周报（{a:%Y-%m-%d} ~ {b:%Y-%m-%d}）", ""]
    ot_sum = sum(p["work_ot"] + p["rest_ot"] for p in ctx["ot"].values())
    work_ot = sum(p["work_ot"] for p in ctx["ot"].values())
    rest_ot = sum(p["rest_ot"] for p in ctx["ot"].values())
    gap_people = len({g["nk"] for g in ctx["gaps"]})
    lines += [
        f"- 数据来源：{ctx['src']}",
        f"- {len(ctx['people'])} 人，{ctx['ndays']} 天（工作日 {ctx['nwork']} 天），"
        f"总工时 {num(ctx['total'])} 小时，人均 {num(ctx['total'] / max(1, len(ctx['people'])))} 小时",
        f"- 加班 {num(ot_sum)} 小时：工作日 {num(work_ot)}、休息日 {num(rest_ot)}",
        f"- 缺填 {len(ctx['gaps'])} 人天，涉及 {gap_people} 人"
        + ("；有数据问题的先跑 check" if ctx["issues"] else ""),
        "",
        "## 每人一行",
        "",
        "| 姓名 | 总工时 | 主要项目 | 加班 | 缺填天数 |",
        "|---|---|---|---|---|",
    ]
    gaps_by = {}
    for g in ctx["gaps"]:
        gaps_by[g["nk"]] = gaps_by.get(g["nk"], 0) + 1
    proj_by = {}
    for e in ctx["proj_agg"]:
        proj_by.setdefault(e["nk"], []).append(e)
    for p in ctx["people"]:
        o = ctx["ot"].get(p["nk"]) or {"work_ot": 0, "rest_ot": 0}
        ps = sorted(proj_by.get(p["nk"], []), key=lambda x: -x["hours"])
        if ps:
            top = ps[0]
            main = f"{top['proj']} {num(top['hours'])} 小时（{fmt_pct(top['hours'] / p['total']) if p['total'] else '—'}）"
            if len(ps) > 1:
                main += f"，共 {len(ps)} 个项目"
        else:
            main = "—"
        ot = o["work_ot"] + o["rest_ot"]
        ot_s = f"{num(ot)}（工作日 {num(o['work_ot'])} + 休息日 {num(o['rest_ot'])}）" if ot > 0 else "0"
        lines.append(f"| {p['name']} | {num(p['total'])} | {main} | {ot_s} | {gaps_by.get(p['nk'], 0)} |")

    lines += ["", "## 项目占比", "", "| 项目 | 工时 | 占比 | 参与人数 |", "|---|---|---|---|"]
    pj = {}
    for e in ctx["proj_agg"]:
        x = pj.setdefault(e["proj"], {"hours": 0.0, "people": set()})
        x["hours"] += e["hours"]
        x["people"].add(e["nk"])
    for name, x in sorted(pj.items(), key=lambda kv: -kv[1]["hours"]):
        lines.append(f"| {name} | {num(x['hours'])} | "
                     f"{fmt_pct(x['hours'] / ctx['total'] if ctx['total'] else None)} | {len(x['people'])} |")

    lines += ["", "## 需要处理", ""]
    todo = []
    for g in ctx["gaps"][:10]:
        todo.append(f"- {g['name']} {g['date']:%m-%d}（{wd_cn(g['date'])}）{g['text']}，请本人补填")
    for it in [i for i in ctx["issues"] if i["kind"] in ("daily", "over", "dup", "blank_proj")][:10]:
        when = f"{it['date']:%m-%d} " if it["date"] else ""
        todo.append(f"- {when}{it['name']}：{it['text']}")
    if not todo:
        todo.append("- 没有要处理的，直接交表。")
    lines += todo
    lines += ["", "## 口径", "",
              "- 工作日按周一到周五，应填 8 小时；休息日（周六周日）的工时整段算加班。",
              "- 工作日加班 = 当天合计 − 8 小时，只算超过的部分；休息日加班 = 当天全部工时。",
              "- 备注里写了请假、年假、出差、调休、法定节假日的，当天不按 8 小时卡，也不算缺填。",
              "- 缺填按表里出现的最早到最晚日期算，请假等原因要写进备注，否则会被算成缺填。",
              "", f"> {DISCLAIM}"]
    return "\n".join(lines) + "\n"


# ---------- 导入表 ----------

def project_codes(vals, cols):
    """项目编码：表里有就用表里的，没有就按项目名首次出现的顺序编 P01、P02。"""
    codes, src = {}, {}
    for r in vals:
        p = r["proj"]
        if p and r["code"]:
            codes.setdefault(p, r["code"])
            src[p] = "表里填的"
    n = 0
    for r in vals:
        p = r["proj"]
        if p and p not in codes:
            n += 1
            codes[p] = f"P{n:02d}"
            src[p] = "自动编的"
    return codes, src


def cmd_export_build(vals, gaps):
    codes, csrc = project_codes(vals, None)
    out, filled = [], []
    for r in sorted(vals, key=lambda x: (x["name"], x["date"], norm(x["proj"]), x["row"])):
        code = codes.get(r["proj"] or "（未填项目）", "未填")
        note = r["remark"]
        hours = r["hours"]
        if not r["hours_ok"]:
            hours = 0
            note = f"原表工时「{clip(sval(r['raw_hours']), 10)}」认不出，按 0 补，请本人确认"
            filled.append({"name": r["name"], "date": r["date"], "proj": r["proj"],
                           "code": code, "why": "工时不是数字，按 0 补", "hours": 0})
        elif hours is None:
            hours = 0
            note = "原表工时空着，按 0 补，请本人确认"
            filled.append({"name": r["name"], "date": r["date"], "proj": r["proj"],
                           "code": code, "why": "工时空着，按 0 补", "hours": 0})
        elif hours <= 0:
            hours = 0
            note = (note + "；" if note else "") + "原表填的是 0，按 0 导出"
        if not r["proj"]:
            code = "未填"
            note = (note + "；" if note else "") + "原表项目名空着，请补"
        out.append([f"{r['date']:%Y-%m-%d}", r["empno"] or r["name"], code,
                    r["task"] or "未填", round(hours, 2), clip(note, 60)])
    for g in sorted(gaps, key=lambda x: (x["name"], x["date"])):
        if g["kind"] != "missing":
            continue          # 有行但工时认不出的，那一行自己会按 0 导出，不重复补
        out.append([f"{g['date']:%Y-%m-%d}", g["name"], "未填", "未填", 0,
                    "原表缺填，按 0 补；请本人改成实际项目和工时"])
        filled.append({"name": g["name"], "date": g["date"], "proj": "（缺填）",
                       "code": "未填", "why": g["text"], "hours": 0})
    return out, filled, codes, csrc


def write_import_xlsx(out, rows):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, PatternFill, Side
    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()
    ws = wb.active
    ws.title = "导入表"
    head = ["日期", "工号/姓名", "项目编码", "任务", "工时", "说明"]
    sheet_head(ws, head, [12, 14, 12, 30, 8, 52], row=1)
    r = 2
    for vals in rows:
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j == 1:
                c.number_format = "@"
                c.alignment = Alignment(horizontal="center")
            if j == 5:
                c.number_format = "0.0"
                c.alignment = Alignment(horizontal="right")
        if vals[4] == 0:
            ws.cell(r, 5).fill = PatternFill("solid", fgColor=WARN_FILL)
        r += 1
    ws.freeze_panes = "A2"
    wb.save(str(out))


def export_md(rows, filled, codes, csrc, ctx):
    a, b = ctx["a"], ctx["b"]
    bad = [r for r in ctx["recs"] if r["date"] is None]
    lines = [f"# 导出核对（{a:%Y-%m-%d} ~ {b:%Y-%m-%d}）", "",
             f"- 来源：{ctx['src']}",
             f"- 导入行数：{len(rows)} 行（原表 {len(ctx['recs']) - len(bad)} 行 + 补的 {len(filled)} 行）",
             f"- 合计工时：{num(sum(float(r[4]) for r in rows))} 小时",
             "", "## 哪些行是补的", "",
             "| 日期 | 工号/姓名 | 项目编码 | 原因 | 导入工时 |", "|---|---|---|---|---|"]
    if filled:
        for e in sorted(filled, key=lambda x: (x["name"], x["date"])):
            lines.append(f"| {e['date']:%Y-%m-%d} | {e['name']} | {e['code']} | {e['why']} | {num(e['hours'])} |")
    else:
        lines.append("| — | — | — | 没有补的行，都是原表里的 | — |")
    lines += ["", "## 项目编码对照", "", "| 项目 | 项目编码 | 来源 |", "|---|---|---|"]
    for p, c in sorted(codes.items(), key=lambda kv: kv[1]):
        lines.append(f"| {p} | {c} | {csrc.get(p, '自动编的')} |")
    lines += ["", "## 原表里没导出的行", "", "| 行号 | 日期原值 | 姓名 | 原因 |", "|---|---|---|---|"]
    if bad:
        for r in bad:
            lines.append(f"| {r['row']} | {clip(sval(r['raw_date']) or '（空）', 16)} | {r['name']} | 日期认不出，这一行没进导入表 |")
    else:
        lines.append("| — | — | — | 没有，全部导出 |")
    lines += ["", "## 导入前请确认", "",
              "1. 补 0 的行在导入系统里是一条 0 工时的记录，不会自动消失——导入后请本人改成实际工时，或者让审批人驳回。",
              "2. 项目编码是自动编的，先在工时系统里对一下编码；对不上就在源表加一列「项目编码」填好再导一次。",
              "3. 日期导成了 2026-11-03 这样的文本，多数系统认；如果要求 2026/11/03，用查找替换改一下。",
              "4. 同一人同一天同一项目有多行的，有的系统会合并、有的会拒收，导之前先看一遍明细。",
              "", f"> {DISCLAIM}"]
    return "\n".join(lines) + "\n"


# ---------- 命令 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    rows, sheet = read_book(f, getattr(a, "sheet", None))
    hit = detect_header(rows)
    if not hit:
        raise hk.UserError(no_header_msg(f.name))
    hrow, cols = hit
    miss = [NEED[k] for k in ("date", "name", "proj", "hours") if k not in cols]
    if miss:
        raise hk.UserError("没认出 " + "；".join(miss) + "。表头放在前几行、别合并单元格；"
                           "没有表可以先跑 sample 造一份示例。")
    recs = parse_records(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"{f.name} 里表头在第 {hrow + 1} 行，下面一条数据都没有。"
                           f"一行写一个人一个项目一段工时；没有表先跑 sample。")
    allspan = span(recs)
    mon = getattr(a, "month", None)
    dropped = 0
    if mon:
        a1, b1 = month_range(mon)
        keep = []
        for r in recs:
            if r["date"] is None or a1 <= r["date"] <= b1:
                keep.append(r)
            else:
                dropped += 1
        recs = keep
    return f, rows, sheet, hrow, cols, recs, dropped, allspan


def no_rows_msg(f, mon, allspan):
    a0, b0 = allspan
    if mon and a0:
        return (f"{f.name} 里的记录在 {a0:%Y-%m-%d} 至 {b0:%Y-%m-%d}，"
                f"--month {mon} 里一条都没有。换个月份，或者去掉 --month 再跑。")
    if a0 is None:
        return f"{f.name} 里没有一行日期是认得出的，先跑 check 看哪一列写错了。"
    return f"{f.name} 里没有能用的工时记录（工时全是空的）。先跑 check 看看。"


def context(f, sheet, recs, dropped=0):
    vals = [r for r in recs if r["date"]]
    days = build_days(vals)
    a, b = span(vals)
    sm = summarize(vals, days, a, b)
    gaps = find_gaps(vals, days, a, b) if a else []
    issues = audit(recs, vals, days, a, b) if a else []
    per = person_totals(vals)
    people = [{"nk": nk, "name": nm, "total": per.get(nk, {}).get("total", 0.0)}
              for nk, nm in people_of(vals)]
    people.sort(key=lambda p: (-p["total"], p["name"]))
    ot, ot_detail = overtime(days)
    return {
        "src": f"{f.name}（工作表「{sheet}」）", "recs": recs, "vals": vals, "days": days,
        "a": a, "b": b, "people": people, "total": sm["n"], "ndays": sm["days"],
        "nwork": len(workdays(a, b)) if a else 0, "dates": sm["dates"],
        "gaps": gaps, "issues": issues, "ot": ot, "ot_detail": ot_detail,
        "proj_agg": proj_agg(vals), "dropped": dropped,
    }


def cmd_check(a):
    f, rows, sheet, hrow, cols, recs, dropped, allspan = load(a)
    nrow = len(recs)
    ctx = context(f, sheet, recs, dropped)
    print(f"检查：{f.name}（工作表「{sheet}」，表头第 {hrow + 1} 行，数据 {nrow} 行）")
    print("认出：" + "、".join(FIELD_CN[k] for k in FIELD_ORDER if k in cols))
    if ctx["a"]:
        print(f"范围：{ctx['a']:%Y-%m-%d} 至 {ctx['b']:%Y-%m-%d}，{len(ctx['people'])} 人，"
              f"{ctx['ndays']} 天（工作日 {ctx['nwork']} 天）")
    if dropped:
        print(f"过滤：--month 之外跳过了 {dropped} 行")
    if not ctx["a"]:
        raise hk.UserError(no_rows_msg(f, getattr(a, "month", None), allspan))
    if "task" not in cols:
        print("提示：没有「任务」列，导入表里任务会写「未填」。")
    if "remark" not in cols:
        print("提示：没有「备注」列，请假、出差没法标注，缺填判断会偏严。")

    issues = ctx["issues"]
    if not issues:
        print("\n没发现问题：单日合计都是 8 小时，没有缺填和重复，可以直接 report / export。")
    else:
        print_issues(issues)
    nbad, nwarn = issue_count(issues)
    print(f"\n汇总：{len(ctx['people'])} 人、{ctx['ndays']} 天、总工时 {num(ctx['total'])} 小时；"
          f"✘ {nbad} 条，⚠ {nwarn} 条")
    if nbad:
        print("先改 ✘ 的，再跑一遍 check；改完再 report，报出来的数才准。")
    elif issues:
        print("只有提醒项，不影响出数；report 之前顺手改掉更干净。")
    return 0


def cmd_report(a):
    f, rows, sheet, hrow, cols, recs, dropped, allspan = load(a)
    ctx = context(f, sheet, recs, dropped)
    if not ctx["a"]:
        raise hk.UserError(no_rows_msg(f, getattr(a, "month", None), allspan))
    a_, b_ = ctx["a"], ctx["b"]
    print(f"读表：{f.name}（工作表「{sheet}」）　{len(ctx['people'])} 人、{ctx['ndays']} 天、"
          f"总工时 {num(ctx['total'])} 小时")
    print(f"期间：{a_:%Y-%m-%d} 至 {b_:%Y-%m-%d}（工作日 {ctx['nwork']} 天）")
    print("认出：" + "、".join(FIELD_CN[k] for k in FIELD_ORDER if k in cols))
    if dropped:
        print(f"过滤：--month 之外跳过了 {dropped} 行")

    print("\n每人一行：")
    gaps_by = {}
    for g in ctx["gaps"]:
        gaps_by[g["nk"]] = gaps_by.get(g["nk"], 0) + 1
    rows_out = []
    for p in ctx["people"]:
        o = ctx["ot"].get(p["nk"]) or {"work_ot": 0, "rest_ot": 0}
        rows_out.append([p["name"], num(p["total"]),
                         num(o["work_ot"] + o["rest_ot"]), gaps_by.get(p["nk"], 0)])
    print_table(["姓名", "总工时", "加班", "缺填天数"], rows_out)

    ot_sum = sum(p["work_ot"] + p["rest_ot"] for p in ctx["ot"].values())
    print(f"\n加班 {num(ot_sum)} 小时（工作日 {num(sum(p['work_ot'] for p in ctx['ot'].values()))}、"
          f"休息日 {num(sum(p['rest_ot'] for p in ctx['ot'].values()))}），"
          f"缺填 {len(ctx['gaps'])} 人天")
    nbad, nwarn = issue_count(ctx["issues"])
    if nbad or nwarn:
        print(f"数据问题：✘ {nbad} 条、⚠ {nwarn} 条（先跑 check 看怎么补，补完再出一遍）")

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(outdir / "工时统计.xlsx")
    md = hk.new_path(outdir / "工时周报.md")
    write_stats_xlsx(xlsx, ctx)
    md.write_text(weekly_md(ctx), encoding="utf-8")
    print("\n已生成：")
    print(f"  {xlsx}")
    print("    5 张表：按人×项目（工时和占比）、按人×日（合计和缺填）、加班（工作日/休息日分开）、缺填清单、明细")
    print(f"  {md}（每人一行：总工时、主要项目、加班、缺填天数）")
    print("\n下一步：把「缺填清单」发给本人补，加班那几行确认后签字；补完重跑 report。")
    print("\n" + DISCLAIM)
    return 0


def cmd_export(a):
    f, rows, sheet, hrow, cols, recs, dropped, allspan = load(a)
    ctx = context(f, sheet, recs, dropped)
    if not ctx["a"]:
        raise hk.UserError(no_rows_msg(f, getattr(a, "month", None), allspan))
    out_rows, filled, codes, csrc = cmd_export_build(ctx["vals"], ctx["gaps"])
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(outdir / "工时导入表.xlsx")
    md = hk.new_path(outdir / "导出核对.md")
    write_import_xlsx(xlsx, out_rows)
    md.write_text(export_md(out_rows, filled, codes, csrc, ctx), encoding="utf-8")

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(ctx['people'])} 人、{ctx['ndays']} 天")
    print(f"期间：{ctx['a']:%Y-%m-%d} 至 {ctx['b']:%Y-%m-%d}"
          + (f"　过滤：--month 之外跳过 {dropped} 行" if dropped else ""))
    print(f"\n导入表 {len(out_rows)} 行：原表 {len(ctx['vals'])} 行 + 补的 {len(filled)} 行，"
          f"合计 {num(sum(float(r[4]) for r in out_rows))} 小时")
    if filled:
        print("补的行（前 8 条）：")
        print_table(["日期", "姓名", "原因", "工时"],
                    [[f"{e['date']:%m-%d}", e["name"], clip(e["why"], 30), num(e["hours"])]
                     for e in filled[:8]])
        if len(filled) > 8:
            print(f"  另有 {len(filled) - 8} 行，全部在「导出核对.md」里")
    else:
        print("没有补的行。")
    auto = [p for p in codes if csrc.get(p) == "自动编的"]
    if auto:
        print(f"\n项目编码：{len(codes)} 个项目，其中 {len(auto)} 个是自动编的（表里没有「项目编码」列）")
        for p in auto[:6]:
            print(f"  {codes[p]} = {clip(p, 20)}")
        if len(auto) > 6:
            print(f"  …另有 {len(auto) - 6} 个，见导出核对.md")
    print("\n已生成：")
    print(f"  {xlsx}（一行一条：日期、工号/姓名、项目编码、任务、工时、说明）")
    print(f"  {md}（哪些行是补的、项目编码对照、没导出的行）")
    print("\n导入前把补 0 的行和自动编的编码对一遍，别直接点导入。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()

    today = date.today()
    monday = today - timedelta(days=today.weekday())
    d0 = monday - timedelta(days=14)                       # 两周前的周一
    days = [d0 + timedelta(days=i) for i in (0, 1, 2, 3, 4, 7, 8, 9, 10, 11)]  # 10 个工作日

    people = ["张三", "李四", "王五"]
    plan = {
        # (人, 第几天) -> [(项目, 任务, 工时, 备注)]
        ("张三", 2): [],                                                # 缺一天
        ("李四", 6): [],                                                # 缺一天
        ("王五", 6): [("智慧园区", "版本上线", 8.0, "上线值守"),
                     ("数据平台", "缺陷修复", 2.5, "上线当天的临时问题")],   # 单日 10.5 小时
    }
    default = {
        "张三": [("智慧园区", "需求调研", 5.0, ""), ("数据平台", "数据建模", 3.0, "")],
        "李四": [("数据平台", "报表开发", 6.0, "客户确认口径"), ("内部运维", "日常运维", 2.0, "")],
        "王五": [("智慧园区", "接口开发", 4.0, ""), ("数据平台", "联调测试", 4.0, "")],
    }

    wb = Workbook()
    ws = wb.active
    ws.title = "工时记录"
    head = ["日期", "姓名", "项目", "任务", "工时", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    r = 2
    for i, d in enumerate(days):
        for p in people:
            items = plan.get((p, i), default[p])
            for (proj, task, hrs, note) in items:
                ws.cell(r, 1, d).number_format = "yyyy-mm-dd"
                ws.cell(r, 2, p)
                ws.cell(r, 3, proj)
                ws.cell(r, 4, task)
                ws.cell(r, 5, hrs)
                ws.cell(r, 6, note)
                r += 1
    # 一条休息日加班
    sat = days[4] + timedelta(days=1)
    ws.cell(r, 1, sat).number_format = "yyyy-mm-dd"
    ws.cell(r, 2, "李四")
    ws.cell(r, 3, "数据平台")
    ws.cell(r, 4, "版本上线支持")
    ws.cell(r, 5, 4.0)
    ws.cell(r, 6, "周六加班")
    r += 1

    for j, w in enumerate([12, 10, 16, 18, 8, 22], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"
    xlsx = hk.new_path(outdir / "工时记录.xlsx")
    wb.save(str(xlsx))

    print(f"已存：{xlsx}（{r - 2} 行，{len(days)} 个工作日 × 3 人，日期排在上上周一到上周五）")
    print("这份示例故意留了几处问题，用来试 check 能不能找出来：")
    print("  · 张三、李四各缺一天没填（缺填的工作日）")
    print("  · 王五有一天填了 10.5 小时（单日合计不等于 8，多出来 2.5 算加班）")
    print("  · 李四周六填了 4 小时（休息日加班，按整天算）")
    print("  · 备注大部分空着（备注不是必填，不影响核对）")
    print("\n接着跑：check 工时记录.xlsx　→　report 工时记录.xlsx　→　export 工时记录.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can_write = "能读工时表、能写统计表和导入表"
        except Exception:  # noqa: BLE001
            can_write = "能 import，但写不了文件"
            ok = False
        print(f"openpyxl {openpyxl.__version__}：{can_write}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import importlib
        m = importlib.import_module("hk_route")
        mod = Path(getattr(m, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(m, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
        print(f"工程目录识别：{mod.parent.parent.name}（find / list 靠它找同目录的技能）")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="wl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("check", help="周工时核对：日期、工时、单日合计、缺填、重复、姓名、精度")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--month", help="只看某个月，写 2026-11（默认整张表）")

    c = s.add_parser("report", help="出工时统计 Excel 和周报 Markdown")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--month")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("export", help="出工时导入表和导出核对")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--month")
    c.add_argument("--out-dir")

    c = s.add_parser("sample", help="造一份示例工时表，故意留几处问题")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    return hk.run(p, {"check": cmd_check, "report": cmd_report, "export": cmd_export,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
