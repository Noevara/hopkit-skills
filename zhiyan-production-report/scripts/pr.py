"""生产日报月报：读生产记录（日期、产线、产品、计划量、实际量、良品数、投入工时、停机小时），
算日/月的计划达成率、良率、单位工时产出、停机率，按产线和产品汇总，算环比/同比，
查缺报、异常波动（达成率、良率、停机率）和零产出有工时，出《生产日报.xlsx》《生产月报.xlsx》
和《异常说明.md》。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import random
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("达成率、良率、单位工时产出、停机率都按表里的数算：达成率 = 实际量 ÷ 计划量，"
            "良率 = 良品数 ÷ 实际量，单位工时产出 = 实际量 ÷ 投入工时，"
            "停机率默认 = 停机小时 ÷（投入工时 + 停机小时）。计划量或实际量为 0 的比不出率，"
            "留空不猜。异常阈值是提醒线，不是考核结论。")

HEAD_FILL = "DCE6F1"
WARN_FILL = "FFF2CC"
BAD_FILL = "F8CBAD"
OK_FILL = "E2EFDA"
GREY_FILL = "F2F2F2"

PCT = "0.0%"
PP = '+0.0;-0.0;0.0'
NUM0 = "#,##0"
NUM1 = "#,##0.0"
NUM2 = "#,##0.00"

WEEK = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")
EXCLUDE = ("合计", "小计", "总计", "汇总", "平均")
FW = str.maketrans("０１２３４５６７８９．／－：　，", "0123456789./-: ,")
EXCEL_EPOCH = datetime(1899, 12, 30)
SERIAL_MIN, SERIAL_MAX = 20000, 80000

FIELD_CN = {"date": "日期", "line": "产线", "product": "产品", "plan": "计划量",
            "actual": "实际量", "good": "良品数", "hours": "投入工时", "dt": "停机小时"}

ALIASES = {
    "date": ("日期", "生产日期", "日报日期", "统计日期", "日期时间", "日"),
    "line": ("产线", "生产线", "车间", "线别", "产线名称", "生产线名称", "工序"),
    "product": ("产品名称", "产品", "品名", "产品型号", "型号", "物料名称"),
    "plan": ("计划量", "计划产量", "计划产出", "计划数", "目标量", "排产量", "计划"),
    "actual": ("实际量", "实际产量", "实际产出", "实际数", "产量", "完工量", "入库量"),
    "good": ("良品数", "良品量", "良品", "合格品数", "合格数", "合格量", "合格品"),
    "hours": ("投入工时", "实际工时", "生产工时", "人工工时", "作业工时", "投入时间", "工时"),
    "dt": ("停机小时", "停机时间", "停机时长", "停线小时", "故障小时", "停线时间", "停机"),
}
FIELD_ORDER = ["date", "line", "product", "plan", "actual", "good", "hours", "dt"]

NEED = {
    "date": "「日期」列（表头写 日期 / 生产日期）",
    "line": "「产线」列（表头写 产线 / 生产线 / 车间）",
    "product": "「产品」列（表头写 产品 / 产品名称 / 品名）",
    "plan": "「计划量」列（表头写 计划量 / 计划产量）",
    "actual": "「实际量」列（表头写 实际量 / 实际产量 / 产量）",
    "good": "「良品数」列（表头写 良品数 / 良品 / 合格数）",
    "hours": "「投入工时」列（表头写 投入工时 / 工时）",
}

KINDS = [
    ("date", "✘", "日期认不出"),
    ("num", "✘", "数值不是数字"),
    ("negative", "✘", "数值是负数"),
    ("blank_num", "⚠", "数值空着（按 0 算）"),
    ("good_gt_actual", "✘", "良品数大于实际量"),
    ("plan_zero", "⚠", "计划量为 0"),
    ("missing_key", "✘", "产线或产品空着"),
    ("dup", "⚠", "同一天同一产线同一产品重复行"),
]

HINTS = {
    "ach": "查计划是不是临时调整过、有没有缺料/缺人/换型，或者设备故障少产",
    "yield": "查首件确认、来料批次、设备参数和返工报废记录，看不良集中在哪道工序",
    "dt": "按停机记录分清是故障、换型、等料还是计划停机；计划停机不该算进停机率",
    "zero": "确认真实停产还是漏填实际量；停产就在备注里写明原因（放假、检修、待料）",
}


# ---------- 通用小工具 ----------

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
        return "—"
    v = round(float(x), nd)
    if v == int(v):
        return f"{int(v):,}" if abs(v) >= 10000 else str(int(v))
    return f"{v:,.{nd}f}".rstrip("0").rstrip(".")


def fmt_pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def fmt_pp(x, nd=1):
    return "—" if x is None else f"{x * 100:+.{nd}f}pp"


def clip(s, n):
    s = str(s or "")
    return s if dw(s) <= n else s[:max(1, n - 1)] + "…"


def wd_cn(d):
    return WEEK[d.weekday()]


def is_rest(d):
    return d.weekday() >= 5


# ---------- 日期和数字 ----------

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


def to_num(v):
    """返回 (数值, 是否认得出)。空着算认得出（值为 None）。"""
    if v is None:
        return None, True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        return float(v), True
    s = str(v).strip().translate(FW)
    if not s:
        return None, True
    s = re.sub(r"[¥￥元\s,]", "", s)
    s = re.sub(r"^(约|≈|~|＞|>|＜|<)", "", s)
    m = re.fullmatch(r"(-?\d+(?:\.\d+)?)(万|千)?", s)
    if not m:
        return None, False
    x = float(m.group(1))
    if m.group(2) == "万":
        x *= 10000
    elif m.group(2) == "千":
        x *= 1000
    return x, True


def month_key(d):
    return f"{d.year:04d}-{d.month:02d}"


def parse_month(text):
    s = str(text).strip().translate(FW)
    m = re.fullmatch(r"(\d{4})[-/.年]?(\d{1,2})月?", s)
    if not m:
        raise hk.UserError("--month 要写成 2026-11 这样（年-月）")
    y, mo = int(m.group(1)), int(m.group(2))
    if not 1 <= mo <= 12:
        raise hk.UserError("--month 的月份要在 1–12 之间，例如 2026-11")
    return f"{y:04d}-{mo:02d}"


def prev_month(mk):
    y, mo = map(int, mk.split("-"))
    return f"{y - 1:04d}-12" if mo == 1 else f"{y:04d}-{mo - 1:02d}"


def prev_year(mk):
    y, mo = map(int, mk.split("-"))
    return f"{y - 1:04d}-{mo:02d}"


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
        if len(cols) < 4 or not {"date", "line", "product"} <= set(cols):
            continue
        score = len(cols) + (3 if "actual" in cols else 0) + (2 if "plan" in cols else 0) \
            + (2 if "hours" in cols else 0) + (2 if "good" in cols else 0)
        if best is None or score > best[0]:
            best = (score, cols, i)
    return (best[2], best[1]) if best else None


def no_header_msg(name):
    return (f"{name} 里没认出表头。表头放前几行、别合并单元格，至少要写「日期」「产线」「产品」"
            f"「计划量」「实际量」「良品数」「投入工时」，停机有的话加「停机小时」；"
            f"没有示例表可以先跑 sample 造一份。")


def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


# ---------- 记录 ----------

def parse_records(rows, hrow, cols):
    recs = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        if any(t in sval(cell(r, cols[k])) for t in EXCLUDE
               for k in ("line", "product") if k in cols):
            continue
        raw_date = cell(r, cols.get("date"))
        rec = {
            "row": i + 1,
            "date": parse_date(raw_date),
            "raw_date": raw_date,
            "line": sval(cell(r, cols.get("line"))),
            "product": sval(cell(r, cols.get("product"))),
            "raw": {},
            "ok": {},
            "blank": {},
        }
        for k in ("plan", "actual", "good", "hours", "dt"):
            if k not in cols:
                rec[k] = 0.0 if k == "dt" else None
                rec["ok"][k] = True
                rec["blank"][k] = k == "dt"
                continue
            raw = cell(r, cols.get(k))
            v, ok = to_num(raw)
            rec["raw"][k] = raw
            rec[k] = v
            rec["ok"][k] = ok
            rec["blank"][k] = (v is None)
        recs.append(rec)
    return recs


def as_float(v):
    return 0.0 if v is None else float(v)


def blank():
    return {"plan": 0.0, "actual": 0.0, "good": 0.0, "hours": 0.0, "dt": 0.0, "n": 0}


def add_to(s, r):
    for k in ("plan", "actual", "good", "hours", "dt"):
        s[k] += as_float(r.get(k))
    s["n"] += 1


def metrics(s, base):
    plan, actual, good, hours, dt = s["plan"], s["actual"], s["good"], s["hours"], s["dt"]
    ach = actual / plan if plan > 0 else None
    yld = good / actual if actual > 0 else None
    per = actual / hours if hours > 0 else None
    if base == "invested":
        dtr = dt / hours if hours > 0 else None
    else:
        tot = hours + dt
        dtr = dt / tot if tot > 0 else None
    return {"ach": ach, "yld": yld, "per": per, "dtr": dtr}


def finish(s, base):
    out = {k: round(s[k], 2) for k in ("plan", "actual", "good", "hours", "dt")}
    out["n"] = s["n"]
    out.update(metrics(s, base))
    return out


def group(recs, keyfn, base):
    buckets = {}
    for r in recs:
        k = keyfn(r)
        if k is None:
            continue
        add_to(buckets.setdefault(k, blank()), r)
    return {k: finish(v, base) for k, v in buckets.items()}


def change(cur, past):
    if cur is None or past is None or past == 0:
        return None
    return cur / past - 1


# ---------- 检查 ----------

def audit(recs):
    issues = []

    def add(kind, row, line, product, when, text, fix):
        issues.append({"kind": kind, "row": row, "line": line, "product": product,
                       "date": when, "text": text, "fix": fix})

    for r in recs:
        if r["date"] is None:
            if sval(r["raw_date"]).strip() == "":
                add("date", r["row"], r["line"], r["product"], None, "日期空着",
                    "填上生产日期，写成 2026-11-03（Excel 日期格式也行）")
            else:
                add("date", r["row"], r["line"], r["product"], None,
                    f"日期写的是「{clip(sval(r['raw_date']), 14)}」，认不出",
                    "改成 2026-11-03 这样带年份的年月日；只写「11月3日」认不出")
        if not r["line"] or not r["product"]:
            add("missing_key", r["row"], r["line"] or "（空）", r["product"] or "（空）", r["date"],
                "产线或产品空着",
                "补上产线和产品名；空着的行归不了组，按产线和产品的汇总会漏")
        for k in ("plan", "actual", "good", "hours", "dt"):
            if not r["ok"].get(k, True):
                add("num", r["row"], r["line"], r["product"], r["date"],
                    f"{FIELD_CN[k]}写的是「{clip(sval(r['raw'].get(k)), 12)}」，不是数字",
                    "改成数字，别带「件」「小时」以外的文字；千分位逗号可以留")
                continue
            v = r.get(k)
            if k != "dt" and r["blank"].get(k):
                add("blank_num", r["row"], r["line"], r["product"], r["date"],
                    f"{FIELD_CN[k]}空着",
                    "补上这一天的数；确实没有就填 0，别留空，否则汇总按 0 算")
            if v is not None and v < 0:
                add("negative", r["row"], r["line"], r["product"], r["date"],
                    f"{FIELD_CN[k]}是 {num(v)}，负数",
                    "核对是不是把退货、冲销写成了负产量；正常生产记录不该有负数")
        if r["ok"].get("good") and r["ok"].get("actual") \
                and r["good"] is not None and r["actual"] is not None \
                and r["good"] >= 0 and r["actual"] >= 0 and r["good"] > r["actual"]:
            add("good_gt_actual", r["row"], r["line"], r["product"], r["date"],
                f"良品数 {num(r['good'])} 大于实际量 {num(r['actual'])}",
                "良品数不可能多于实际产出：核对是不是把良品填成了累计数，或者实际量漏填了")
        if r["ok"].get("plan") and r["plan"] is not None and r["plan"] == 0 \
                and (as_float(r.get("actual")) > 0 or as_float(r.get("hours")) > 0):
            add("plan_zero", r["row"], r["line"], r["product"], r["date"],
                f"计划量是 0，实际量 {num(as_float(r.get('actual')))}",
                "计划量填 0 就算不出达成率：补上当天计划，或者确认这天是计划外加班并备注")

    dup = {}
    for r in recs:
        if r["date"] is None or not r["line"] or not r["product"]:
            continue
        dup.setdefault((r["date"], norm(r["line"]), norm(r["product"])), []).append(r)
    for (d, _, _), rs in sorted(dup.items(), key=lambda x: (x[0][0], x[0][1])):
        if len(rs) < 2:
            continue
        rows = "、".join(str(r["row"]) for r in rs)
        add("dup", None, rs[0]["line"], rs[0]["product"], d,
            f"{wd_cn(d)} 有 {len(rs)} 行（第 {rows} 行），合计实际量 "
            f"{num(sum(as_float(r.get('actual')) for r in rs))}",
            "同一天同一产线同一产品应该是行：合并成一行，或者按班次拆开并加一列「班次」区分")
    return issues


def kind_level(kind):
    return dict((k, lv) for k, lv, _ in KINDS).get(kind, "✘")


def kind_label(kind):
    return dict((k, s) for k, _, s in KINDS).get(kind, kind)


def issue_count(issues):
    return (sum(1 for i in issues if kind_level(i["kind"]) == "✘"),
            sum(1 for i in issues if kind_level(i["kind"]) == "⚠"))


def print_issues(issues, limit=8):
    for key, lv, label in KINDS:
        items = [i for i in issues if i["kind"] == key]
        if not items:
            continue
        print(f"\n{lv} {label}（{len(items)} 条）")
        for it in items[:limit]:
            where = f"第 {it['row']} 行｜" if it["row"] else ""
            when = f"{it['date']:%m-%d}｜" if it["date"] else ""
            who = "｜".join(x for x in (it["line"], it["product"]) if x)
            print(f"  · {where}{when}{who}：{it['text']}")
            print(f"      → {it['fix']}")
        if len(items) > limit:
            print(f"  …另有 {len(items) - limit} 条，改完这几条重跑一遍")


# ---------- 异常 ----------

def find_gaps(vals, dates_view):
    """缺报：某产线在某一天没有任何记录。产线首次出现之前、最后一次之后的日期不算。"""
    lines = {}
    for r in vals:
        e = lines.setdefault(norm(r["line"]), {"line": r["line"], "dates": set()})
        e["dates"].add(r["date"])
    out = []
    for e in lines.values():
        first, last = min(e["dates"]), max(e["dates"])
        for d in dates_view:
            if first <= d <= last and d not in e["dates"]:
                out.append({"date": d, "line": e["line"]})
    return sorted(out, key=lambda x: (x["date"], x["line"]))


def find_anoms(vals, th, base):
    out = []
    for r in vals:
        s = blank()
        add_to(s, r)
        m = metrics(s, base)
        base_row = {"date": r["date"], "line": r["line"], "product": r["product"],
                    "plan": as_float(r.get("plan")), "actual": as_float(r.get("actual")),
                    "good": as_float(r.get("good")), "hours": as_float(r.get("hours")),
                    "dt": as_float(r.get("dt"))}
        if min(base_row["plan"], base_row["actual"], base_row["good"],
               base_row["hours"], base_row["dt"]) < 0:
            continue          # 负数的行已经在 check 里报过，不参与波动判断，免得算出负的率
        zero = (base_row["actual"] == 0 and base_row["hours"] > 0)
        if zero:
            out.append(dict(base_row, kind="zero", level="✘",
                            text=f"实际量 0，但投入了 {num(base_row['hours'])} 小时",
                            hint=HINTS["zero"]))
        if m["ach"] is not None and not zero and m["ach"] < th["ach"]:
            out.append(dict(base_row, kind="ach", level="✘",
                            text=f"计划达成率 {fmt_pct(m['ach'])}，低于 {fmt_pct(th['ach'], 0)}",
                            hint=HINTS["ach"]))
        if m["yld"] is not None and m["yld"] < th["yld"]:
            out.append(dict(base_row, kind="yld", level="✘",
                            text=f"良率 {fmt_pct(m['yld'])}，低于 {fmt_pct(th['yld'], 0)}",
                            hint=HINTS["yield"]))
        if m["dtr"] is not None and m["dtr"] > th["dtr"]:
            out.append(dict(base_row, kind="dtr", level="⚠",
                            text=f"停机率 {fmt_pct(m['dtr'])}，高于 {fmt_pct(th['dtr'], 0)}",
                            hint=HINTS["dt"]))
    order = {"zero": 0, "ach": 1, "yld": 2, "dtr": 3}
    return sorted(out, key=lambda x: (x["date"], x["line"], x["product"], order[x["kind"]]))


# ---------- Excel 小工具 ----------

def sheet_head(ws, head, widths, row=1):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True, size=10)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[row].height = 30


def title(ws, text, span=8, size=14):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=size)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.row_dimensions[1].height = 26


def put(ws, r, j, v, border, fmt=None, align=None, bold=False, fill=None):
    from openpyxl.styles import Alignment, Font, PatternFill
    c = ws.cell(r, j, v)
    if border is not None:
        c.border = border
    if fmt:
        c.number_format = fmt
    if align:
        c.alignment = Alignment(horizontal=align, vertical="center")
    if bold:
        c.font = Font(bold=True)
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    return c


def border_all(ws, r1, c1, r2, c2):
    from openpyxl.styles import Border, Side
    thin = Side(style="thin", color="BFBFBF")
    b = Border(left=thin, right=thin, top=thin, bottom=thin)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(r, c).border = b


# ---------- 出日报 ----------

def write_daily(out, ctx):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()
    ws = wb.active
    ws.title = "日报"

    title(ws, "生产日报·每日一行", 13)
    ws["A2"] = (f"来源：{ctx['src']}　期间：{ctx['a']:%Y-%m-%d} ~ {ctx['b']:%Y-%m-%d}　"
                f"{len(ctx['lines'])} 条产线　{len(ctx['products'])} 个产品")
    ws["A2"].font = Font(size=10, color="555555")

    head = ["日期", "星期", "计划量", "实际量", "良品数", "投入工时", "停机小时",
            "计划达成率", "良率", "单位工时产出", "停机率", "实际量环比", "达成率环比（pp）"]
    sheet_head(ws, head, [12, 7, 10, 10, 9, 10, 9, 11, 9, 12, 9, 11, 13], row=4)

    bad_days = {x["date"] for x in ctx["anoms"] if x["level"] == "✘"}
    gap_days = {g["date"] for g in ctx["gaps"]}
    r = 5
    for d in ctx["dates"]:
        m = ctx["by_date"][d]
        prev = ctx["prev_date"].get(d)
        pm = ctx["by_date"].get(prev) if prev else None
        chg = change(m["actual"], pm["actual"]) if pm else None
        dpp = (m["ach"] - pm["ach"]) if (m["ach"] is not None and pm and pm["ach"] is not None) else None
        vals = [(d, "yyyy-mm-dd"), (wd_cn(d), None), (m["plan"], NUM0), (m["actual"], NUM0),
                (m["good"], NUM0), (m["hours"], NUM1), (m["dt"], NUM1),
                (m["ach"], PCT), (m["yld"], PCT), (m["per"], NUM1), (m["dtr"], PCT),
                (chg, PCT), (dpp * 100 if dpp is not None else None, PP)]
        for j, (v, fmt) in enumerate(vals, 1):
            c = put(ws, r, j, "—" if v is None else v, border, fmt)
            if j >= 3 and v is not None:
                c.alignment = Alignment(horizontal="right", vertical="center")
        if d in bad_days:
            ws.cell(r, 1).fill = PatternFill("solid", fgColor=WARN_FILL)
        if d in gap_days:
            ws.cell(r, 1).fill = PatternFill("solid", fgColor=BAD_FILL)
        r += 1

    t = ctx["total"]
    vals = [("合计", None), ("", None), (t["plan"], NUM0), (t["actual"], NUM0), (t["good"], NUM0),
            (t["hours"], NUM1), (t["dt"], NUM1), (t["ach"], PCT), (t["yld"], PCT),
            (t["per"], NUM1), (t["dtr"], PCT), ("", None), ("", None)]
    for j, (v, fmt) in enumerate(vals, 1):
        c = put(ws, r, j, v, border, fmt, bold=True)
        c.fill = PatternFill("solid", fgColor=GREY_FILL)
        if j >= 3 and v != "":
            c.alignment = Alignment(horizontal="right", vertical="center")
    border_all(ws, 5, 1, r, 13)
    ws.freeze_panes = "A5"

    ws.cell(r + 2, 1, "浅黄＝当天有异常波动；浅红＝当天有缺报（这条产线没记录）。").font = \
        Font(size=9, color="777777")
    ws.cell(r + 3, 1, "环比是比上一个有记录的日期，不是严格的前一天。").font = \
        Font(size=9, color="777777")
    wb.save(str(out))


def write_group_sheet(ws, title_text, label, groups, keyfn, ctx, border):
    """按产线 / 按产品一张表：月份 × 维度，带环比。"""
    from openpyxl.styles import Alignment, Font, PatternFill
    title(ws, title_text, 13)
    ws["A2"] = "环比比的是同一条产线 / 同一个产品的上一个月"
    ws["A2"].font = Font(size=10, color="555555")
    head = ["月份", label, "计划量", "实际量", "良品数", "投入工时", "停机小时",
            "计划达成率", "良率", "单位工时产出", "停机率", "实际量环比", "达成率环比（pp）"]
    sheet_head(ws, head, [10, 14, 10, 10, 9, 10, 9, 11, 9, 12, 9, 11, 13], row=3)
    r = 4
    for k, m in sorted(groups.items(), key=lambda kv: keyfn(kv[0])):
        if k[0] not in ctx["view"]:
            continue
        pm = groups.get((prev_month(k[0]), k[1]))
        chg = change(m["actual"], pm["actual"]) if pm else None
        dpp = (m["ach"] - pm["ach"]) if (m["ach"] is not None and pm and pm["ach"] is not None) else None
        vals = [k[0], k[1], m["plan"], m["actual"], m["good"], m["hours"], m["dt"],
                m["ach"], m["yld"], m["per"], m["dtr"], chg,
                dpp * 100 if dpp is not None else None]
        fmts = [None, None, NUM0, NUM0, NUM0, NUM1, NUM1, PCT, PCT, NUM1, PCT, PCT, PP]
        for j, (v, fmt) in enumerate(zip(vals, fmts), 1):
            c = put(ws, r, j, "—" if v is None else v, border, fmt)
            if j >= 3:
                c.alignment = Alignment(horizontal="right", vertical="center")
        r += 1
    if r == 4:
        ws.cell(4, 1, "本期没有记录。")
    else:
        t = ctx["total"]
        vals = ["合计", "", t["plan"], t["actual"], t["good"], t["hours"], t["dt"],
                t["ach"], t["yld"], t["per"], t["dtr"], "", ""]
        fmts = [None, None, NUM0, NUM0, NUM0, NUM1, NUM1, PCT, PCT, NUM1, PCT, None, None]
        for j, (v, fmt) in enumerate(zip(vals, fmts), 1):
            c = put(ws, r, j, v, border, fmt, bold=True)
            c.fill = PatternFill("solid", fgColor=GREY_FILL)
            if j >= 3:
                c.alignment = Alignment(horizontal="right", vertical="center")
    ws.freeze_panes = "C4"


def write_monthly(out, ctx):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.styles import Border, Side

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()

    # --- 月度汇总 ---
    ws = wb.active
    ws.title = "月度汇总"
    title(ws, "生产月报·月度汇总（环比 + 同比）", 15)
    ws["A2"] = f"来源：{ctx['src']}　口径：停机率 = 停机 ÷（投入工时 + 停机）" \
               if ctx["base"] == "available" else \
               f"来源：{ctx['src']}　口径：停机率 = 停机 ÷ 投入工时"
    ws["A2"].font = Font(size=10, color="555555")
    head = ["月份", "计划量", "实际量", "良品数", "投入工时", "停机小时", "计划达成率", "良率",
            "单位工时产出", "停机率", "实际量环比", "达成率环比（pp）", "实际量同比",
            "达成率同比（pp）", "备注"]
    sheet_head(ws, head, [10, 10, 10, 9, 10, 9, 11, 9, 12, 9, 11, 13, 11, 13, 26], row=4)
    r = 5
    for mk in ctx["months"]:
        m = ctx["by_month"][mk]
        pm = ctx["by_month"].get(prev_month(mk))
        ym = ctx["by_month"].get(prev_year(mk))
        chg = change(m["actual"], pm["actual"]) if pm else None
        dpp = (m["ach"] - pm["ach"]) if (m["ach"] is not None and pm and pm["ach"] is not None) else None
        ychg = change(m["actual"], ym["actual"]) if ym else None
        ypp = (m["ach"] - ym["ach"]) if (m["ach"] is not None and ym and ym["ach"] is not None) else None
        notes = []
        if mk in ctx["view"] and len(ctx["view"]) < len(ctx["months"]):
            notes.append("本期")
        if not pm:
            notes.append("表里没有上月数据")
        if not ym:
            notes.append("表里没有去年同月数据")
        vals = [mk, m["plan"], m["actual"], m["good"], m["hours"], m["dt"], m["ach"], m["yld"],
                m["per"], m["dtr"], chg, dpp * 100 if dpp is not None else None, ychg,
                ypp * 100 if ypp is not None else None, "；".join(notes)]
        fmts = [None, NUM0, NUM0, NUM0, NUM1, NUM1, PCT, PCT, NUM1, PCT, PCT, PP, PCT, PP, None]
        for j, (v, fmt) in enumerate(zip(vals, fmts), 1):
            c = put(ws, r, j, "—" if v is None else v, border, fmt)
            if j in (1, 15):
                c.alignment = Alignment(horizontal="left", vertical="center")
            elif j >= 2:
                c.alignment = Alignment(horizontal="right", vertical="center")
        if mk in ctx["view"]:
            for j in range(1, 16):
                ws.cell(r, j).fill = PatternFill("solid", fgColor=OK_FILL)
        r += 1
    t = ctx["total_all"]
    vals = ["合计", t["plan"], t["actual"], t["good"], t["hours"], t["dt"], t["ach"], t["yld"],
            t["per"], t["dtr"], "", "", "", "", ""]
    fmts = [None, NUM0, NUM0, NUM0, NUM1, NUM1, PCT, PCT, NUM1, PCT, None, None, None, None, None]
    for j, (v, fmt) in enumerate(zip(vals, fmts), 1):
        c = put(ws, r, j, v, border, fmt, bold=True)
        c.fill = PatternFill("solid", fgColor=GREY_FILL)
        if j >= 2:
            c.alignment = Alignment(horizontal="right", vertical="center")
    ws.freeze_panes = "B5"

    # --- 按产线 ---
    ws = wb.create_sheet("按产线")
    write_group_sheet(ws, "生产月报·按产线", "产线", ctx["by_month_line"],
                      lambda k: (k[0], ctx["line_order"].get(k[1], 999)),
                      ctx, border)
    # --- 按产品 ---
    ws = wb.create_sheet("按产品")
    write_group_sheet(ws, "生产月报·按产品", "产品", ctx["by_month_product"],
                      lambda k: (k[0], ctx["prod_order"].get(k[1], 999)),
                      ctx, border)

    # --- 日趋势 ---
    ws = wb.create_sheet("日趋势")
    title(ws, "生产月报·日趋势", 8)
    ws["A2"] = "每一行一天，全部产线、产品合计"
    ws["A2"].font = Font(size=10, color="555555")
    head = ["日期", "实际量", "计划达成率", "良率", "单位工时产出", "停机率",
            "实际量环比", "达成率环比（pp）"]
    sheet_head(ws, head, [12, 10, 11, 9, 12, 9, 11, 13], row=4)
    r = 5
    for d in ctx["all_dates"]:
        m = ctx["by_date_all"][d]
        prev = ctx["prev_date"].get(d)
        pm = ctx["by_date_all"].get(prev) if prev else None
        chg = change(m["actual"], pm["actual"]) if pm else None
        dpp = (m["ach"] - pm["ach"]) if (m["ach"] is not None and pm and pm["ach"] is not None) else None
        vals = [(d, "yyyy-mm-dd"), (m["actual"], NUM0), (m["ach"], PCT), (m["yld"], PCT),
                (m["per"], NUM1), (m["dtr"], PCT), (chg, PCT),
                (dpp * 100 if dpp is not None else None, PP)]
        for j, (v, fmt) in enumerate(vals, 1):
            c = put(ws, r, j, "—" if v is None else v, border, fmt)
            if j >= 2:
                c.alignment = Alignment(horizontal="right", vertical="center")
        r += 1
    ws.freeze_panes = "A5"
    wb.save(str(out))


def anomaly_md(ctx):
    a, b = ctx["a"], ctx["b"]
    t = ctx["total"]
    anoms = ctx["anoms"]
    gaps = ctx["gaps"]
    n_ach = sum(1 for x in anoms if x["kind"] == "ach")
    n_yld = sum(1 for x in anoms if x["kind"] == "yld")
    n_dtr = sum(1 for x in anoms if x["kind"] == "dtr")
    n_zero = sum(1 for x in anoms if x["kind"] == "zero")
    nbad, nwarn = issue_count(ctx["issues"])
    lines = [f"# 生产异常说明（{a:%Y-%m-%d} ~ {b:%Y-%m-%d}）", "",
             f"- 来源：{ctx['src']}",
             f"- 范围：{len(ctx['lines'])} 条产线、{len(ctx['products'])} 个产品、"
             f"{len(ctx['dates'])} 个有记录的日期、{ctx['nrec']} 条记录",
             f"- 合计：计划 {num(t['plan'])}、实际 {num(t['actual'])}、良品 {num(t['good'])}，"
             f"达成率 {fmt_pct(t['ach'])}、良率 {fmt_pct(t['yld'])}、"
             f"单位工时产出 {num(t['per'])} 件/小时、停机率 {fmt_pct(t['dtr'])}",
             f"- 异常：缺报 {len(gaps)} 条；波动 {len(anoms) - n_zero} 条（达成率 {n_ach}、良率 {n_yld}、"
             f"停机率 {n_dtr}）；零产出有工时 {n_zero} 条",
             f"- 阈值：达成率 < {fmt_pct(ctx['th']['ach'], 0)}、良率 < {fmt_pct(ctx['th']['yld'], 0)}、"
             f"停机率 > {fmt_pct(ctx['th']['dtr'], 0)}（可用 --ach-min / --yield-min / --dt-max 改）",
             f"- 数据问题：✘ {nbad} 条、⚠ {nwarn} 条（明细见第六节，先跑 check 逐条改）",
             ""]

    lines += ["## 一、缺报（某产线某天没有记录）", ""]
    if gaps:
        lines += ["| 日期 | 星期 | 产线 | 怎么补 |", "|---|---|---|---|"]
        for g in gaps:
            lines.append(f"| {g['date']:%Y-%m-%d} | {wd_cn(g['date'])} | {g['line']} | "
                         f"补上这天的记录；确实停产就在实际量填 0 并写明原因（放假、检修、待料） |")
    else:
        lines.append("没有缺报：表里每个有记录的日期，每条产线都有记录。")
    lines.append("")

    def block(title, kind):
        items = [x for x in anoms if x["kind"] == kind]
        lines.extend([f"## {title}", ""])
        if not items:
            lines.append("没有。")
            lines.append("")
            return
        lines.extend(["| 日期 | 产线 | 产品 | 计划量 | 实际量 | 良品数 | 工时 | 停机 | 情况 | 怎么查 |",
                      "|---|---|---|---|---|---|---|---|---|---|"])
        for x in items:
            lines.append(f"| {x['date']:%Y-%m-%d} | {x['line']} | {x['product']} | "
                         f"{num(x['plan'])} | {num(x['actual'])} | {num(x['good'])} | "
                         f"{num(x['hours'])} | {num(x['dt'])} | {x['text']} | {x['hint']} |")
        lines.append("")

    block("二、达成率低于阈值", "ach")
    block("三、良率低于阈值", "yld")
    block("四、停机率高于阈值", "dtr")
    block("五、零产出却有工时", "zero")

    lines += ["## 六、数据问题（先改这些）", ""]
    if ctx["issues"]:
        lines += ["| 类型 | 行 | 日期 | 产线 | 产品 | 情况 | 怎么改 |", "|---|---|---|---|---|---|---|"]
        for it in ctx["issues"]:
            when = f"{it['date']:%Y-%m-%d}" if it["date"] else ""
            lines.append(f"| {kind_label(it['kind'])} | {it['row'] or ''} | {when} | "
                         f"{it['line']} | {it['product']} | {it['text']} | {it['fix']} |")
    else:
        lines.append("没有数据问题。")
    lines.append("")

    lines += ["## 七、口径和没算的", "",
              "- 达成率 = 实际量 ÷ 计划量；良率 = 良品数 ÷ 实际量；单位工时产出 = 实际量 ÷ 投入工时。",
              "- 停机率 = 停机小时 ÷（投入工时 + 停机小时）；如果你们的投入工时已经含停机，"
              "加 `--dt-base invested` 改成 停机 ÷ 投入工时。",
              "- 汇总的率是「合计后再相除」，不是各天比率的平均；这样不会被小产量的一天带偏。",
              "- 环比比的是表里的上一个月 / 上一个有记录的日期；表里没有去年同月数据就不算同比，留空。",
              "- 缺报按表里出现过的日期算；产线第一次出现之前、最后一次之后的日期不算缺报。",
              "- 停机原因、返工报废明细、计划临时调整不在本表里；异常波动要去车间核实原因再下结论。",
              "", f"> {DISCLAIM}"]
    return "\n".join(lines) + "\n"


# ---------- 汇总 ----------

def build_context(f, sheet, recs, base, th, month=None, dropped=0):
    vals = [r for r in recs if r["date"] and r["ok"].get("actual", True)]
    if not vals:
        raise hk.UserError(f"{f.name} 里没有能用的生产记录（日期都认不出，或者实际量全不是数字）。"
                           f"先跑 check 看哪几列写错了。")
    months = sorted({month_key(r["date"]) for r in vals})
    if month and month not in months:
        raise hk.UserError(f"表里的月份是 " + "、".join(months) + f"，没有 {month}。换一个月，或者去掉 --month。")
    view = [month] if month else months

    vvals = [r for r in vals if month_key(r["date"]) in view]
    all_dates = sorted({r["date"] for r in vals})
    dates = sorted({r["date"] for r in vvals})
    dates_view = dates

    by_date_all = group(vals, lambda r: r["date"], base)
    by_date = {d: by_date_all[d] for d in dates}
    by_month = group(vals, lambda r: month_key(r["date"]), base)
    by_month_line = group(vals, lambda r: (month_key(r["date"]), r["line"]), base)
    by_month_product = group(vals, lambda r: (month_key(r["date"]), r["product"]), base)
    total_all = finish_one(vals, base)
    total = finish_one(vvals, base)

    prev_date = {}
    for i, d in enumerate(all_dates):
        if i:
            prev_date[d] = all_dates[i - 1]

    gaps = find_gaps(vvals, dates_view)
    anoms = find_anoms(vvals, th, base)
    issues = audit(recs)

    line_order, prod_order = {}, {}
    for r in vals:
        line_order.setdefault(r["line"], len(line_order))
        prod_order.setdefault(r["product"], len(prod_order))

    return {
        "src": f"{f.name}（工作表「{sheet}」）", "recs": recs, "vals": vals,
        "nrec": len(vvals), "a": dates[0], "b": dates[-1], "dates": dates,
        "all_dates": all_dates, "months": months, "view": view,
        "by_date": by_date, "by_date_all": by_date_all, "by_month": by_month,
        "by_month_line": by_month_line, "by_month_product": by_month_product,
        "total": total, "total_all": total_all, "prev_date": prev_date,
        "gaps": gaps, "anoms": anoms, "issues": issues,
        "lines": sorted({r["line"] for r in vvals}), "products": sorted({r["product"] for r in vvals}),
        "line_order": line_order, "prod_order": prod_order,
        "base": base, "th": th, "dropped": dropped,
    }


def finish_one(recs, base):
    s = blank()
    for r in recs:
        add_to(s, r)
    return finish(s, base)


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    rows, sheet = read_book(f, getattr(a, "sheet", None))
    hit = detect_header(rows)
    if not hit:
        raise hk.UserError(no_header_msg(f.name))
    hrow, cols = hit
    miss = [NEED[k] for k in ("date", "line", "product", "plan", "actual", "good", "hours")
            if k not in cols]
    if miss:
        raise hk.UserError("没认出 " + "；".join(miss) + "。表头放前几行、别合并单元格；"
                           "没有表可以先跑 sample 造一份示例。")
    recs = parse_records(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"{f.name} 里表头在第 {hrow + 1} 行，下面一条数据都没有。"
                           f"一行写一个日期、一条产线、一个产品；没有表先跑 sample 造一份。")

    month = None
    if getattr(a, "month", None):
        month = parse_month(a.month)
    dropped = 0
    if month:
        dropped = sum(1 for r in recs if r["date"] is not None and month_key(r["date"]) != month)
        # 环比/同比要用到全量数据，数据本身不裁掉，只在汇总时按 view 筛
    return f, rows, sheet, hrow, cols, recs, month, dropped


def thresholds(a):
    th = {"ach": a.ach_min / 100.0, "yld": a.yield_min / 100.0, "dtr": a.dt_max / 100.0}
    for k, v in (("--ach-min", a.ach_min), ("--yield-min", a.yield_min), ("--dt-max", a.dt_max)):
        if not 0 < v <= 100:
            raise hk.UserError(f"{k} 要写 0–100 的百分数，例如 80")
    return th


def cmd_check(a):
    f, rows, sheet, hrow, cols, recs, month, _ = load(a)
    print(f"检查：{f.name}（工作表「{sheet}」，表头第 {hrow + 1} 行，数据 {len(recs)} 行）")
    print("认出：" + "、".join(FIELD_CN[k] for k in FIELD_ORDER if k in cols))
    if "dt" not in cols:
        print("提示：没有「停机小时」列，停机率按 0 算；有停机记录的话加一列再跑。")
    vals = [r for r in recs if r["date"]]
    if vals:
        print(f"范围：{min(r['date'] for r in vals):%Y-%m-%d} 至 {max(r['date'] for r in vals):%Y-%m-%d}，"
              f"{len({r['line'] for r in vals})} 条产线、{len({r['product'] for r in vals})} 个产品")
    issues = audit(recs)
    if not issues:
        print("\n没发现问题：日期都认得出，数值正常，没有重复行，可以直接 report。")
    else:
        print_issues(issues)
    nbad, nwarn = issue_count(issues)
    print(f"\n汇总：{len(recs)} 行记录；✘ {nbad} 条，⚠ {nwarn} 条")
    if not vals:
        print("一行日期都认不出，先把日期列改成 2026-11-03 这样。")
    elif nbad:
        print("先改 ✘ 的，再跑一遍 check；改完再 report，报出来的数才准。")
    elif issues:
        print("只有提醒项，不影响出数；report 之前顺手改掉更干净。")
    return 0


def cmd_report(a):
    f, rows, sheet, hrow, cols, recs, month, dropped = load(a)
    th = thresholds(a)
    base = a.dt_base
    ctx = build_context(f, sheet, recs, base, th, month, dropped)
    print(f"读表：{f.name}（工作表「{sheet}」）　{len(ctx['dates'])} 天、"
          f"{len(ctx['lines'])} 条产线、{len(ctx['products'])} 个产品、{ctx['nrec']} 条记录")
    print(f"期间：{ctx['a']:%Y-%m-%d} 至 {ctx['b']:%Y-%m-%d}"
          + (f"　（--month {month}，其他月份只用来算环比/同比）" if month else ""))
    print("认出：" + "、".join(FIELD_CN[k] for k in FIELD_ORDER if k in cols))

    rows_out = []
    for mk in ctx["months"]:
        m = ctx["by_month"][mk]
        pm = ctx["by_month"].get(prev_month(mk))
        ym = ctx["by_month"].get(prev_year(mk))
        rows_out.append([mk, num(m["plan"]), num(m["actual"]), fmt_pct(m["ach"]),
                         fmt_pct(m["yld"]), num(m["per"]), fmt_pct(m["dtr"]),
                         fmt_pct(change(m["actual"], pm["actual"]) if pm else None),
                         fmt_pct(change(m["actual"], ym["actual"]) if ym else None)])
    print("\n按月：")
    print_table(["月份", "计划", "实际", "达成率", "良率", "件/工时", "停机率", "环比", "同比"],
                rows_out)

    t = ctx["total"]
    print(f"\n本期合计：计划 {num(t['plan'])}、实际 {num(t['actual'])}、良品 {num(t['good'])}，"
          f"达成率 {fmt_pct(t['ach'])}、良率 {fmt_pct(t['yld'])}、"
          f"单位工时产出 {num(t['per'])} 件/小时、停机率 {fmt_pct(t['dtr'])}")
    n_zero = sum(1 for x in ctx["anoms"] if x["kind"] == "zero")
    print(f"异常：缺报 {len(ctx['gaps'])} 条、波动 {len(ctx['anoms']) - n_zero} 条、"
          f"零产出有工时 {n_zero} 条")
    if not any(ctx["by_month"].get(prev_year(mk)) for mk in ctx["view"]):
        print("同比：表里没有去年同月的数据，只算环比。")
    nbad, nwarn = issue_count(ctx["issues"])
    if nbad or nwarn:
        print(f"数据问题：✘ {nbad} 条、⚠ {nwarn} 条（先跑 check 看怎么改，改完再出一遍）")

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    daily = hk.new_path(outdir / "生产日报.xlsx")
    monthly = hk.new_path(outdir / "生产月报.xlsx")
    md = hk.new_path(outdir / "异常说明.md")
    write_daily(daily, ctx)
    write_monthly(monthly, ctx)
    md.write_text(anomaly_md(ctx), encoding="utf-8")

    print("\n已生成：")
    print(f"  {daily}（每日一行：产量、达成率、良率、单位工时产出、停机率、环比）")
    print(f"  {monthly}（月度汇总含环比同比、按产线、按产品、日趋势 四张表）")
    print(f"  {md}（缺报、异常波动、零产出有工时、数据问题、口径）")
    print("\n下一步：把「异常说明.md」里发黄的几天拿去车间核实原因，补上缺报的记录，再重跑 report。")
    print("\n" + DISCLAIM)
    return 0


# ---------- 示例 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()

    today = date.today()
    first = date(today.year, today.month, 1)
    last_end = first - timedelta(days=1)
    last_start = date(last_end.year, last_end.month, 1)
    prev_end = last_start - timedelta(days=1)
    prev_start = date(prev_end.year, prev_end.month, 1)

    plan_base = {("一号线", "产品A"): 1200, ("一号线", "产品B"): 700,
                 ("二号线", "产品B"): 1000, ("三号线", "产品C"): 600}
    schedule = {"一号线": ["产品A", "产品B"], "二号线": ["产品B"], "三号线": ["产品C"]}

    rng = random.Random(20261205)
    rows = []

    def gen_month(start, end):
        d = start
        while d <= end:
            wk = d.weekday() >= 5
            for line, prods in schedule.items():
                for prod in prods:
                    plan = plan_base[(line, prod)]
                    f = (0.82 + 0.08 * rng.random()) if wk else (0.90 + 0.10 * rng.random())
                    actual = int(round(plan * f / 10.0) * 10)
                    good = int(round(actual * (0.955 + 0.040 * rng.random())))
                    hours = round(actual / (36 + 8 * rng.random()), 1)
                    dt = round(rng.choice([0, 0, 0, 0, 0, 0.5, 1, 1.5]), 1)
                    rows.append([d, line, prod, plan, actual, good, hours, dt])
            d += timedelta(days=1)

    gen_month(prev_start, prev_end)
    gen_month(last_start, last_end)

    # 上个月故意留几处能查出来的问题
    def patch(day, line, prod, **kw):
        for r in rows:
            if r[0].year == last_start.year and r[0].month == last_start.month and r[0].day == day \
                    and r[1] == line and r[2] == prod:
                for k, v in kw.items():
                    r[{"plan": 3, "actual": 4, "good": 5, "hours": 6, "dt": 7}[k]] = v
                return
        rows.append([date(last_start.year, last_start.month, day), line, prod]
                    + [kw.get(k, 0) for k in ("plan", "actual", "good", "hours", "dt")])

    def drop(day, line, prod):
        for i, r in enumerate(rows):
            if r[0].year == last_start.year and r[0].month == last_start.month and r[0].day == day \
                    and r[1] == line and r[2] == prod:
                del rows[i]
                return

    def set_good_ratio(day, line, prod, ratio):
        for r in rows:
            if r[0].year == last_start.year and r[0].month == last_start.month and r[0].day == day \
                    and r[1] == line and r[2] == prod:
                r[5] = int(round(r[4] * ratio))
                return

    if last_start.day <= 8 <= last_end.day:
        patch(8, "二号线", "产品B", actual=700, good=680)                 # 达成率 70%
    if last_start.day <= 12 <= last_end.day:
        set_good_ratio(12, "一号线", "产品A", 0.92)                        # 良率 92%
    if last_start.day <= 20 <= last_end.day:
        patch(20, "一号线", "产品B", hours=20.0, dt=3.0)                    # 停机率 13%
    if last_start.day <= 22 <= last_end.day:
        patch(22, "三号线", "产品C", actual=0, good=0, hours=8.0)           # 零产出有工时
    if last_start.day <= 15 <= last_end.day:
        drop(15, "三号线", "产品C")                                        # 缺报

    # 四号线的几行数据问题（该产线只有这两天，不会造成大段缺报）
    d1 = prev_end - timedelta(days=3)
    d2 = prev_end - timedelta(days=2)
    rows += [
        [d1, "四号线", "产品D", 0, 100, 90, 8.0, 0],          # 计划量为 0
        [d1, "四号线", "产品E", 500, -50, 0, 4.0, 0],         # 负数
        [d2, "四号线", "产品D", 500, 400, 450, 10.0, 0],      # 良品 > 实际
        ["11月3日", "四号线", "产品D", 500, 420, 400, 9.0, 0],  # 日期认不出
    ]
    rows.sort(key=lambda r: (str(r[0])))

    wb = Workbook()
    ws = wb.active
    ws.title = "生产记录"
    head = ["日期", "产线", "产品", "计划量", "实际量", "良品数", "投入工时", "停机小时"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    r = 2
    for row in rows:
        ws.cell(r, 1, row[0]).number_format = "yyyy-mm-dd"
        for j, v in enumerate(row[1:], 2):
            ws.cell(r, j, v)
        r += 1
    for j, w in enumerate([12, 10, 10, 10, 10, 9, 10, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"
    xlsx = hk.new_path(outdir / "生产记录.xlsx")
    wb.save(str(xlsx))

    nm = f"{last_start.year}年{last_start.month}月"
    print(f"已存：{xlsx}（{len(rows)} 行，{prev_start}~{prev_end} 和 {last_start}~{last_end} 两个月，"
          f"一号线、二号线、三号线每天一班）")
    print("这份示例故意留了几处问题，用来试 check 能不能找出来：")
    print(f"  · {nm} 三号线有一天没有记录（缺报）")
    print("  · 二号线有一天只完成计划的 70%（达成率偏低）")
    print("  · 一号线有一天良率 92%（低于 95%）")
    print("  · 一号线有一天停机 3 小时、工时 20 小时（停机率 13%）")
    print("  · 三号线有一天实际量 0，却填了 8 小时工时")
    print("  · 四号线几行：计划量为 0、实际量负数、良品数大于实际量、日期只写了「11月3日」")
    print("\n接着跑：check 生产记录.xlsx　→　report 生产记录.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can_write = "能读生产记录、能写日报和月报"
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
    p = argparse.ArgumentParser(prog="pr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    common = argparse.ArgumentParser(add_help=False)
    common.add_argument("file", help="生产记录表（.xlsx / .csv）")
    common.add_argument("--sheet", help="Excel 里第几张表")
    common.add_argument("--month", help="只看某个月，写 2026-11（默认整张表）")

    c = s.add_parser("check", parents=[common], help="数据检查：日期、数值、良品数、计划量、重复行")
    c = s.add_parser("report", parents=[common], help="出生产日报、生产月报和异常说明")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--ach-min", type=float, default=80.0, help="达成率告警线，默认 80（%%）")
    c.add_argument("--yield-min", type=float, default=95.0, help="良率告警线，默认 95（%%）")
    c.add_argument("--dt-max", type=float, default=10.0, help="停机率告警线，默认 10（%%）")
    c.add_argument("--dt-base", choices=("available", "invested"), default="available",
                   help="停机率分母：available=投入工时+停机（默认），invested=投入工时")

    c = s.add_parser("sample", help="造一份示例生产记录，故意留几处问题")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    return hk.run(p, {"check": cmd_check, "report": cmd_report, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
