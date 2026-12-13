"""诉讼期限计算：读案件表（案号、案由和关键日期）或在命令行直接给日期，按民诉法常用规则算诉讼时效、
答辩期、举证期限、上诉期、申请执行期间、再审申请期间，期间届满日遇法定节假日顺延到节后第一个工作日，
出期限表 Excel、日历 .ics（提前 7 天和 1 天提醒）和到期提醒 Markdown。只算期限，不给法律意见。"""
from __future__ import annotations

import argparse
import csv
import hashlib
import io
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("只算期限，不给法律意见：期间起算按「开始的当日不计入」、届满日遇法定休假日顺延到节后第一个工作日，"
            "节假日用的是内置的常用日期表。具体以法院通知、送达回证和律师意见为准。")

HEAD_FILL = "DCE6F1"
BAD_FILL = "F8D7DA"
WARN_FILL = "FFF2CC"
OK_FILL = "E2EFDA"

FIELD_ORDER = ["no", "cause", "know", "sue", "received", "judgment", "appeal",
               "effective", "perform", "doc", "instance"]

FIELD_CN = {"no": "案号", "cause": "案由", "know": "知道权利受损日", "sue": "起诉日",
            "received": "收起诉状副本日", "judgment": "判决送达日", "appeal": "上诉提交日",
            "effective": "生效日", "perform": "履行期届满日", "doc": "文书类型", "instance": "审理程序"}

ALIASES = {
    "no": ("案号", "案件编号", "案件号", "编号", "案号/编号", "案卷号"),
    "cause": ("案由", "案件类型", "纠纷类型", "案由名称", "案件名称", "类型"),
    "know": ("知道权利受损日", "知道权利被侵害日", "权利受损日", "知道或应当知道之日", "知道日",
             "侵权日", "违约日", "损害发生日", "权利被侵害日"),
    "sue": ("起诉日", "起诉日期", "立案日", "立案日期", "提起诉讼日", "起诉时间", "受理日"),
    "received": ("收起诉状副本日", "收到起诉状副本日", "收到起诉状日", "收起诉状日", "应诉通知日",
                 "收到应诉通知书日", "答辩通知日", "收到答辩通知日"),
    "judgment": ("判决送达日", "判决书送达日", "裁判文书送达日", "文书送达日", "送达日", "收到判决日",
                 "收到裁判文书日"),
    "appeal": ("上诉提交日", "上诉日", "上诉日期", "上诉状提交日", "提交上诉状日", "递交上诉状日"),
    "effective": ("生效日", "生效日期", "裁判生效日", "文书生效日", "判决生效日"),
    "perform": ("履行期届满日", "履行期限届满日", "履行届满日", "给付期限届满日", "履行期最后一日",
                "履行截止日"),
    "doc": ("文书类型", "裁判类型", "文书种类", "裁判文书类型", "判决/裁定"),
    "instance": ("审理程序", "审级", "程序", "审理级别", "一审/二审"),
}

KINDS = [
    ("date", "✘", "日期格式认不出"),
    ("missing", "⚠", "起算日缺失"),
    ("order", "✘", "日期先后矛盾"),
    ("overdue", "⚠", "期限已过"),
]

DATE_RE = [
    re.compile(r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?$"),
    re.compile(r"^(\d{4})(\d{2})(\d{2})$"),
]
EXCEL_EPOCH = datetime(1899, 12, 30)
FW = str.maketrans("０１２３４５６７８９．／－：　", "0123456789./-: ")
WEEK = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")

# ---------- 法定节假日（可改）----------
# 只用于「届满日遇法定休假日顺延」。按公开的放假安排整理，调休上班日放在 WORKDAYS。
# 正式计算前，请按国务院办公厅当年的通知核一遍，直接改下面的日期范围和调休日即可。
HOLIDAYS: dict[str, str] = {}
WORKDAYS: set[str] = set()


def _span(a, b, name):
    d, e = date.fromisoformat(a), date.fromisoformat(b)
    while d <= e:
        HOLIDAYS[d.isoformat()] = name
        d += timedelta(days=1)


_span("2025-01-01", "2025-01-01", "元旦")
_span("2025-01-28", "2025-02-04", "春节")
_span("2025-04-04", "2025-04-06", "清明节")
_span("2025-05-01", "2025-05-05", "劳动节")
_span("2025-05-31", "2025-06-02", "端午节")
_span("2025-10-01", "2025-10-08", "国庆节、中秋节")
WORKDAYS |= {"2025-01-26", "2025-02-08", "2025-04-27", "2025-09-28", "2025-10-11"}

_span("2026-01-01", "2026-01-03", "元旦")
_span("2026-02-16", "2026-02-22", "春节")
_span("2026-04-04", "2026-04-06", "清明节")
_span("2026-05-01", "2026-05-05", "劳动节")
_span("2026-06-19", "2026-06-21", "端午节")
_span("2026-09-25", "2026-09-27", "中秋节")
_span("2026-10-01", "2026-10-07", "国庆节")
WORKDAYS |= {"2026-02-14", "2026-02-28", "2026-04-26", "2026-10-10"}

_span("2027-01-01", "2027-01-03", "元旦")
_span("2027-02-05", "2027-02-11", "春节")
_span("2027-04-03", "2027-04-05", "清明节")
_span("2027-05-01", "2027-05-05", "劳动节")
_span("2027-06-09", "2027-06-09", "端午节")
_span("2027-09-15", "2027-09-15", "中秋节")
_span("2027-10-01", "2027-10-07", "国庆节")
WORKDAYS |= {"2027-02-13", "2027-02-27", "2027-04-25", "2027-10-09"}


def is_off(d):
    iso = d.isoformat()
    if iso in WORKDAYS:
        return False
    if iso in HOLIDAYS:
        return True
    return d.weekday() >= 5


def off_name(d):
    return HOLIDAYS.get(d.isoformat()) or ("周六" if d.weekday() == 5 else "周日" if d.weekday() == 6 else "休息日")


def shift_to_workday(d):
    """期间届满日是法定休假日的，顺延到节后第一个工作日"""
    cur, names = d, []
    while is_off(cur):
        names.append(f"{cur:%m-%d}（{off_name(cur)}）")
        cur += timedelta(days=1)
    return cur, names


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
    widths = [max([dw(h)] + [dw(r[i]) if i < len(r) else 0 for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, w) for h, w in zip(head, widths)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(r[i] if i < len(r) else "", w) for i, w in enumerate(widths)))


def clip(s, n):
    s = str(s or "")
    return s if dw(s) <= n else s[:max(1, n - 1)] + "…"


def parse_date(v):
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if 20000 <= float(v) <= 80000:
            return (EXCEL_EPOCH + timedelta(days=float(v))).date()
        return None
    s = str(v).strip().translate(FW)
    s = s.replace(" ", "")
    if not s:
        return None
    for rgx in DATE_RE:
        m = rgx.match(s)
        if not m:
            continue
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def add_months(d, n):
    y, m = divmod(d.month - 1 + n, 12)
    y, m = d.year + y, m + 1
    day = d.day
    while True:
        try:
            return date(y, m, day)
        except ValueError:
            day -= 1


def add_years(d, n):
    return add_months(d, 12 * n)


def wd_cn(d):
    return WEEK[d.weekday()]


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
        if hit and (best is None or hit[0] > best[0]):
            best = (hit[0], nm, rows, hit[1])
    wb.close()
    if best is None:
        raise hk.UserError(no_header_msg(f.name))
    return best[2], best[1]


def match_headers(cells):
    found, used = {}, set()
    for j, raw in enumerate(cells):
        h = norm(raw)
        if not h:
            continue
        best, bs, bl = None, 0, 0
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
                if (score, len(a)) > (bs, bl):
                    best, bs, bl = field, score, len(a)
        if best and best not in found and j not in used:
            found[best] = j
            used.add(j)
    return found


DATE_FIELDS = ("know", "sue", "received", "judgment", "appeal", "effective", "perform")


def detect_header(rows):
    best = None
    for i, r in enumerate(rows[:15]):
        cols = match_headers(r)
        if not ({"know", "sue", "received", "judgment", "effective"} & set(cols)):
            continue
        if not ({"no", "cause"} & set(cols)):
            continue
        score = len(cols) + 3 * len([f for f in DATE_FIELDS if f in cols])
        if best is None or score > best[0]:
            best = (score, i, cols)
    return (best[1], best[2]) if best else None


def no_header_msg(name):
    return (f"{name} 里没认出表头。第一行至少要有「案号」或「案由」，再加至少一个关键日期："
            f"知道权利受损日、起诉日、收起诉状副本日、判决送达日、上诉提交日、生效日、履行期届满日。"
            f"没有示例表可以先跑 sample 造一份。")


def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


def parse_cases(rows, hrow, cols):
    cases, issues = [], []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        rowno = i + 1
        if not any(sval(x) for x in r):
            continue
        c = {"row": rowno, "no": sval(cell(r, cols.get("no"))), "cause": sval(cell(r, cols.get("cause"))),
             "doc": sval(cell(r, cols.get("doc"))), "instance": sval(cell(r, cols.get("instance")))}
        if not c["no"]:
            c["no"] = f"第 {rowno} 行（没写案号）"
        got = False
        for f in DATE_FIELDS:
            raw = cell(r, cols.get(f))
            v = parse_date(raw)
            c[f] = v
            if v is not None:
                got = True
            elif raw is not None and sval(raw) != "":
                issues.append({"kind": "date", "row": rowno, "case": c["no"],
                               "text": f"「{FIELD_CN[f]}」写的是「{clip(sval(raw), 14)}」，认不出",
                               "fix": "改成 2026-09-21 这样的年月日；Excel 日期格式也行，"
                                      "只写「9月21日」没有年份认不出"})
        if not got and not c["cause"]:
            continue
        cases.append(c)
    return cases, issues


# ---------- 期限 ----------

DEADLINES = [
    ("诉讼时效", "民法典第188条", "3 年",
     "从知道或者应当知道权利受到损害以及义务人之日起算。已起诉、已主张权利的，时效中断重新计算，"
     "本项只按知道日提示，是否已过以证据和律师意见为准。"),
    ("答辩期", "民诉法第128条", "15 日",
     "从收到起诉状副本之日起 15 日。涉外案件、公告送达的另有规定，以法院通知为准。"),
    ("举证期限", "民诉法司法解释第99条", "一审 15 日 / 二审 10 日",
     "一审不得少于 15 日、二审不得少于 10 日，可以协商一致并经法院准许。以举证通知书上的日期为准。"),
    ("上诉期", "民诉法第171条", "判决 15 日 / 裁定 10 日",
     "从判决书、裁定书送达之日起算。涉外案件的上诉期另有规定，以送达回证和法院通知为准。"),
    ("申请执行期间", "民诉法第246条", "2 年",
     "从法律文书规定的履行期间最后一日起算；分期履行的，从最后一期届满之日起算。"),
    ("再审申请", "民诉法第212条", "6 个月",
     "从判决、裁定发生法律效力之日起算。"),
]


def build_items(c, today):
    items, issues = [], []

    def add(kind, basis, period, frm, due, note, extra=""):
        start = frm + timedelta(days=1)
        due_s, names = shift_to_workday(due)
        remain = (due_s - today).days
        items.append({"kind": kind, "basis": basis, "period": period, "from": frm, "start": start,
                      "due_raw": due, "due": due_s, "shifted": bool(names), "shift_text": "、".join(names),
                      "remain": remain, "status": status_of(remain), "note": note, "extra": extra})

    if c.get("know"):
        add("诉讼时效", "民法典第188条", "3 年", c["know"], add_years(c["know"], 3), DEADLINES[0][3])
    if c.get("received"):
        adds = [("答辩期", "民诉法第128条", "15 日", 15, DEADLINES[1][3]),
                ("举证期限", "民诉法司法解释第99条",
                 "一审 15 日 / 二审 10 日",
                 15 if norm_inst(c) == "一审" else 10,
                 DEADLINES[2][3] + ("本项按二审 10 日算。" if norm_inst(c) == "二审" else ""))]
        for kind, basis, period, days, note in adds:
            add(kind, basis, period if kind == "答辩期" else f"{days} 日", c["received"],
                c["received"] + timedelta(days=days), note)
    if c.get("judgment"):
        days = 15 if norm_doc(c) == "判决" else 10
        extra = ""
        if c.get("appeal"):
            due_raw = c["judgment"] + timedelta(days=days)
            if c["appeal"] > due_raw:
                extra = f"上诉提交日 {c['appeal']:%Y-%m-%d} 晚于上诉期届满日 {due_raw:%Y-%m-%d}，按逾期提交处理"
            else:
                extra = f"上诉提交日 {c['appeal']:%Y-%m-%d}，在上诉期内"
        add("上诉期", "民诉法第171条", f"{days} 日（{norm_doc(c)}）", c["judgment"],
            c["judgment"] + timedelta(days=days), DEADLINES[3][3], extra)
    base = c.get("perform") or c.get("effective")
    if base:
        note = DEADLINES[4][3] + ("" if c.get("perform") else
                                  "表里没填履行期届满日，暂按生效日算，填上履行期后要重算。")
        add("申请执行期间", "民诉法第246条", "2 年", base, add_years(base, 2), note)
    if c.get("effective"):
        add("再审申请", "民诉法第212条", "6 个月", c["effective"], add_months(c["effective"], 6),
            DEADLINES[5][3])
    return items


def norm_doc(c):
    t = norm(c.get("doc"))
    return "裁定" if "裁定" in t else "判决"


def norm_inst(c):
    t = norm(c.get("instance"))
    return "二审" if "二审" in t or "上诉" in t else "一审"


def status_of(remain):
    if remain < 0:
        return "已过"
    if remain == 0:
        return "今天"
    if remain <= 7:
        return "紧急"
    if remain <= 30:
        return "临近"
    return "正常"


def remain_text(it):
    r = it["remain"]
    if r < 0:
        return f"已过 {-r} 天"
    if r == 0:
        return "今天到期"
    return f"剩 {r} 天"


# ---------- 检查 ----------

def audit(cases, issues, today):
    out = list(issues)
    for c in cases:
        no = c["no"]
        pairs = [("收起诉状副本日", c.get("received"), "起诉日", c.get("sue")),
                 ("判决送达日", c.get("judgment"), "起诉日", c.get("sue")),
                 ("上诉提交日", c.get("appeal"), "判决送达日", c.get("judgment")),
                 ("生效日", c.get("effective"), "判决送达日", c.get("judgment")),
                 ("履行期届满日", c.get("perform"), "生效日", c.get("effective")),
                 ("起诉日", c.get("sue"), "知道权利受损日", c.get("know"))]
        for a_name, a, b_name, b in pairs:
            if a and b and a < b:
                out.append({"kind": "order", "row": c["row"], "case": no,
                            "text": f"{a_name} {a:%Y-%m-%d} 早于{b_name} {b:%Y-%m-%d}",
                            "fix": "日期先后不对，先核对原始材料；顺序错了期限会整个算歪"})
        need = [("诉讼时效", "知道权利受损日", c.get("know")),
                ("答辩期和举证期限", "收起诉状副本日", c.get("received")),
                ("上诉期", "判决送达日", c.get("judgment")),
                ("再审申请", "生效日", c.get("effective")),
                ("申请执行期间", "履行期届满日或生效日", c.get("perform") or c.get("effective"))]
        missing = [f"{k}（缺{col}）" for k, col, v in need if not v]
        if missing:
            out.append({"kind": "missing", "row": c["row"], "case": no,
                        "text": "算不了的期限：" + "、".join(missing),
                        "fix": "把这一列补上；确实没有这个日期（如还没判决）就留空，不影响其他期限"})
        for it in c["items"]:
            if it["remain"] >= 0 or naturally_past(c, it):
                continue
            out.append({"kind": "overdue", "row": c["row"], "case": no,
                        "text": f"{it['kind']}届满日 {it['due']:%Y-%m-%d}，已过 {-it['remain']} 天",
                        "fix": "已经过去的期限只能看有没有补救途径（顺延、中断、另行起诉），"
                               "别按没到期处理；拿材料找律师确认"})
        for it in c["items"]:
            if it.get("extra") and "晚于" in it["extra"]:
                out.append({"kind": "overdue", "row": c["row"], "case": no,
                            "text": f"上诉期：{it['extra']}",
                            "fix": "上诉状要在上诉期内递交或寄出（以交邮日为准）；已经逾期只能看能不能按"
                                   "其他程序救济，马上找律师"})
    return out


def naturally_past(c, it):
    """案件已经往下走了，前面那些期限过期是正常的（不是漏办）"""
    later = c.get("judgment") or c.get("effective")
    if it["kind"] in ("答辩期", "举证期限") and later:
        return True
    if it["kind"] == "上诉期" and (c.get("effective") or c.get("appeal")):
        return True
    if it["kind"] == "诉讼时效" and c.get("sue") and c["sue"] <= it["due_raw"]:
        return True
    return False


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
            where = f"第 {it['row']} 行｜" if it.get("row") else ""
            print(f"  · {where}{it.get('case', '')}：{it['text']}")
            print(f"      → {it['fix']}")
        if len(items) > limit:
            print(f"  …另有 {len(items) - limit} 条，改完这几条重跑一遍")


def issue_count(issues):
    return (sum(1 for i in issues if kind_level(i["kind"]) == "✘"),
            sum(1 for i in issues if kind_level(i["kind"]) == "⚠"))


# ---------- 输入 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    rows, sheet = read_book(f, getattr(a, "sheet", None))
    hit = detect_header(rows)
    if not hit:
        raise hk.UserError(no_header_msg(f.name))
    hrow, cols = hit
    cases, issues = parse_cases(rows, hrow, cols)
    if not cases:
        raise hk.UserError(f"{f.name} 里没读到案件：检查关键日期列是不是空的，或者先跑 sample 造一份示例")
    today = parse_date(getattr(a, "today", None)) or date.today()
    if getattr(a, "today", None) and not parse_date(a.today):
        raise hk.UserError(f"--today 写的是「{a.today}」，认不出，写成 2026-12-05 这样")
    for c in cases:
        c["items"] = build_items(c, today)
    issues = audit(cases, issues, today)
    meta = {"file": f, "sheet": sheet, "rows": rows, "hrow": hrow, "cols": cols, "today": today}
    return meta, cases, issues


def single_case(a):
    """没有给文件时，用命令行日期造一个案件"""
    c = {"row": 0, "no": a.case_no or "（命令行输入）", "cause": a.cause or "",
         "doc": a.doc or "判决", "instance": a.instance or "一审"}
    n = 0
    for f in DATE_FIELDS:
        raw = getattr(a, f, None)
        if not raw:
            c[f] = None
            continue
        v = parse_date(raw)
        if v is None:
            raise hk.UserError(f"--{f.replace('_', '-')} 写的是「{raw}」，认不出，写成 2026-09-21 这样")
        c[f] = v
        n += 1
    if not n:
        raise hk.UserError("要么给一个案件表文件，要么至少给一个日期：--know、--received、--judgment、"
                           "--effective 之类。先用 sample 造一份示例看看表长什么样。")
    today = parse_date(a.today) or date.today()
    c["items"] = build_items(c, today)
    meta = {"file": None, "sheet": "命令行输入", "rows": [], "hrow": 0, "cols": {},
            "today": today}
    return meta, [c], audit([c], [], today)


# ---------- 输出 ----------

def sheet_head(ws, head, widths, row=1):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        cc = ws.cell(row, j, h)
        cc.font = Font(bold=True)
        cc.fill = PatternFill("solid", fgColor=HEAD_FILL)
        cc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[row].height = 28


STATUS_FILL = {"已过": BAD_FILL, "今天": BAD_FILL, "紧急": WARN_FILL, "临近": OK_FILL, "正常": ""}


def write_xlsx(path, cases, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "期限表"
    sheet_head(ws, ["案号", "案由", "期限", "依据", "起算日", "期间", "届满日", "顺延", "剩余天数", "状态", "备注"],
               [26, 18, 14, 20, 12, 16, 12, 26, 10, 8, 60])
    r = 2
    for c in cases:
        for it in c["items"]:
            vals = [c["no"], c["cause"], it["kind"], it["basis"], it["start"], it["period"],
                    it["due"], ("顺延：" + it["shift_text"] + f" → {it['due']:%Y-%m-%d}") if it["shifted"] else "",
                    it["remain"], it["status"], it["note"]]
            for j, v in enumerate(vals, 1):
                cc = ws.cell(r, j, v)
                if j in (5, 7):
                    cc.number_format = "yyyy-mm-dd"
                if j == 10 and STATUS_FILL.get(it["status"]):
                    cc.fill = PatternFill("solid", fgColor=STATUS_FILL[it["status"]])
            r += 1
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:K{r - 1}"

    ws2 = wb.create_sheet("案件概览")
    sheet_head(ws2, ["案号", "案由", "文书类型", "审理程序", "知道权利受损日", "起诉日", "收起诉状副本日",
                     "判决送达日", "上诉提交日", "生效日", "履行期届满日", "算出期限数", "最紧迫"],
               [26, 18, 10, 10, 14, 12, 15, 12, 12, 12, 14, 10, 16])
    r = 2
    for c in cases:
        cand = [x for x in c["items"] if x["remain"] >= 0 or not naturally_past(c, x)]
        urgent = min(cand, key=lambda x: x["remain"], default=None)
        vals = [c["no"], c["cause"], norm_doc(c), norm_inst(c), c.get("know"), c.get("sue"),
                c.get("received"), c.get("judgment"), c.get("appeal"), c.get("effective"),
                c.get("perform"), len(c["items"]),
                (f"{urgent['kind']}：{remain_text(urgent)}" if urgent else "都已过期")]
        for j, v in enumerate(vals, 1):
            cc = ws2.cell(r, j, v)
            if isinstance(v, date):
                cc.number_format = "yyyy-mm-dd"
        r += 1
    ws2.freeze_panes = "A2"

    ws3 = wb.create_sheet("数据问题")
    sheet_head(ws3, ["类别", "行号", "案号", "说明", "怎么改"], [24, 8, 26, 56, 60])
    issues = meta.get("issues") or []
    if issues:
        for i, it in enumerate(issues, 2):
            ws3.cell(i, 1, kind_label(it["kind"]))
            ws3.cell(i, 2, it.get("row"))
            ws3.cell(i, 3, it.get("case", ""))
            ws3.cell(i, 4, it["text"])
            ws3.cell(i, 5, it["fix"])
    else:
        ws3.cell(2, 1, "—")
        ws3.cell(2, 4, "没查出问题")

    wb.save(str(path))


def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def ics_fold(line):
    if len(line.encode("utf-8")) <= 75:
        return line
    out, cur, n = [], "", 0
    for ch in line:
        bl = len(ch.encode("utf-8"))
        if n + bl > 73:
            out.append(cur)
            cur, n = "", 1
        cur += ch
        n += bl
    out.append(cur)
    return "\r\n ".join(out)


def build_events(cases, today):
    ev = []
    for c in cases:
        for it in c["items"]:
            if it["due"] < today:
                continue
            for days_before in (7, 1):
                d = it["due"] - timedelta(days=days_before)
                if d < today:
                    if days_before == 7:
                        d = today
                    else:
                        continue
                away = (it["due"] - d).days
                title = f"{it['kind']}到期：{c['no']}"
                desc = (f"{c['cause'] or '未填案由'}｜{it['kind']} {it['due']:%Y-%m-%d} 届满，"
                        f"这条提醒设在还有 {away} 天时。依据 {it['basis']}，期间 {it['period']}。"
                        f"以法院通知和律师意见为准。")
                ev.append({"kind": it["kind"], "rec": c["no"], "due": it["due"], "date": d,
                           "summary": title + (f"（还有 {away} 天）" if away else "（今天）"),
                           "desc": desc})
    uniq, seen = [], set()
    for e in ev:
        key = (e["kind"], e["rec"], e["due"], e["date"])
        if key in seen:
            continue
        seen.add(key)
        uniq.append(e)
    return uniq


def write_ics(path, events):
    stamp = datetime.now().strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Hopkit//诉讼期限 到期提醒//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:诉讼期限提醒"]
    for ev in events:
        raw = f"{ev['kind']}|{ev['rec']}|{ev['due']}|{ev['date']}"
        uid = hashlib.md5(raw.encode("utf-8")).hexdigest()[:24] + "@hopkit"
        d = ev["date"]
        lines += ["BEGIN:VEVENT", f"UID:{uid}", f"DTSTAMP:{stamp}",
                  f"DTSTART;VALUE=DATE:{d:%Y%m%d}", f"DTEND;VALUE=DATE:{(d + timedelta(days=1)):%Y%m%d}",
                  f"SUMMARY:{ics_esc(ev['summary'])}", f"DESCRIPTION:{ics_esc(ev['desc'])}",
                  f"CATEGORIES:{ics_esc(ev['kind'])}", "TRANSP:TRANSPARENT",
                  "BEGIN:VALARM", "ACTION:DISPLAY", "TRIGGER:PT9H",
                  f"DESCRIPTION:{ics_esc(ev['summary'])}", "END:VALARM", "END:VEVENT"]
    lines.append("END:VCALENDAR")
    path.write_bytes(("\r\n".join(ics_fold(x) for x in lines) + "\r\n").encode("utf-8"))


def build_md(cases, meta):
    today = meta["today"]
    allit = [(c, it) for c in cases for it in c["items"]]
    allit.sort(key=lambda x: x[1]["due"])
    L = ["# 诉讼期限到期提醒\n",
         f"- 基准日：{today:%Y-%m-%d}（{wd_cn(today)}）",
         f"- 数据源：{meta['file'].name if meta.get('file') else '命令行输入'}"
         + (f"（工作表「{meta['sheet']}」）" if meta.get("sheet") else ""),
         f"- 案件 {len(cases)} 个，期限 {len(allit)} 项",
         ""]
    buckets = [("已过", "一、已经过期（马上核实补救途径）"),
               ("今天", "二、今天到期"),
               ("紧急", "三、7 天内到期"),
               ("临近", "四、30 天内到期"),
               ("正常", "五、30 天以上")]
    for key, title in buckets:
        rows = [(c, it) for c, it in allit if it["status"] == key]
        if not rows:
            continue
        L.append(f"## {title}（{len(rows)} 项）\n")
        L.append("| 案号 | 案由 | 期限 | 届满日 | 剩余 | 起算日 | 依据 |")
        L.append("|---|---|---|---|---:|---|---|")
        for c, it in rows:
            L.append(f"| {c['no']} | {c['cause'] or '—'} | {it['kind']} | {it['due']:%Y-%m-%d} | "
                     f"{remain_text(it)} | {it['start']:%Y-%m-%d} | {it['basis']} |")
        L.append("")
    L.append("## 顺延说明\n")
    L.append("期间届满日落在法定节假日或周末的，按民诉法第 85 条顺延到节后第一个工作日。本批涉及的顺延：\n")
    shifted = [(c, it) for c, it in allit if it["shifted"]]
    if shifted:
        for c, it in shifted:
            L.append(f"- {c['no']} {it['kind']}：原届满日 {it['due_raw']:%Y-%m-%d}，"
                     f"遇 {it['shift_text']}，顺延到 {it['due']:%Y-%m-%d}")
    else:
        L.append("- 这一批没有需要顺延的期限。")
    L.append("")
    L.append("## 注意事项\n")
    L.append("- 「已过」不等于没救了：时效可能已经中断、中止，上诉期要看交邮日，执行期间可能因分期履行另算，"
             "拿材料找律师确认。")
    L.append("- 举证期限、答辩期以法院送达的举证通知书、应诉通知书上的日期为准；本表按表里的收起诉状副本日推算。")
    L.append("- 诉讼时效只按「知道权利受损日 + 3 年」提示，起诉、主张权利会中断时效，实际是否届满要看证据。")
    L.append("- 日历文件里有提前 7 天、提前 1 天两条提醒，导入手机或 Outlook 即可；已过期的不会进日历。")
    L.append("")
    L.append(f"> {DISCLAIM}")
    L.append("")
    return "\n".join(L)


# ---------- 命令 ----------

def print_summary(cases, meta):
    today = meta["today"]
    allit = [(c, it) for c in cases for it in c["items"]]
    if meta.get("file"):
        print(f"读表：{meta['file'].name}（工作表「{meta['sheet']}」）")
        print("认出：" + "、".join(FIELD_CN[k] for k in FIELD_ORDER if k in meta["cols"]))
    else:
        print("输入：命令行日期（没有读文件）")
    print(f"基准日：{today:%Y-%m-%d}（{wd_cn(today)}）")
    nd = sum(1 for c in cases if norm_doc(c) == "判决")
    ni = sum(1 for c in cases if norm_inst(c) == "二审")
    print(f"案件 {len(cases)} 个，算出期限 {len(allit)} 项"
          f"（判决 {nd}、裁定 {len(cases) - nd}；一审 {len(cases) - ni}、二审 {ni}）")
    cnt = {k: sum(1 for _, it in allit if it["status"] == k) for k in ("已过", "今天", "紧急", "临近", "正常")}
    print(f"已过 {cnt['已过']}、今天 {cnt['今天']}、7 天内 {cnt['紧急']}、30 天内 {cnt['临近']}、"
          f"30 天以上 {cnt['正常']}")
    near = sorted([(c, it) for c, it in allit if it["remain"] >= 0], key=lambda x: x[1]["remain"])[:8]
    if near:
        print("\n最近到期的 8 项：")
        print_table(["案号", "期限", "届满日", "剩余", "状态"],
                    [[clip(c["no"], 26), it["kind"], f"{it['due']:%Y-%m-%d}",
                      remain_text(it), it["status"]] for c, it in near])
    elif allit:
        print("\n所有期限都已经过了。")


def cmd_calc(a):
    if a.file:
        meta, cases, issues = load(a)
    else:
        meta, cases, issues = single_case(a)
    meta["issues"] = issues
    print_summary(cases, meta)
    nbad, nwarn = issue_count(issues)
    if nbad or nwarn:
        print(f"\n数据问题：✘ {nbad} 条、⚠ {nwarn} 条（先跑 check 看怎么改，改完再出一遍）")

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(outdir / "期限表.xlsx")
    md = hk.new_path(outdir / "到期提醒.md")
    ics = hk.new_path(outdir / "期限提醒.ics")
    write_xlsx(xlsx, cases, meta)
    md.write_text(build_md(cases, meta), encoding="utf-8")
    events = build_events(cases, meta["today"])
    write_ics(ics, events)

    print("\n已生成：")
    print(f"  {xlsx}（期限表、案件概览、数据问题三张表）")
    print(f"  {ics}（{len(events)} 条日历，每项期限提前 7 天和 1 天各一条）")
    print(f"  {md}（按紧迫度排：已过、今天、7 天内、30 天内、30 天以上）")
    print("\n下一步：把「已过」和「7 天内」的挑出来，对着法院通知和送达回证核一遍；"
          "日历导进手机，别只靠这张表。")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    meta, cases, issues = load(a)
    nbad, nwarn = issue_count(issues)
    print(f"数据检查：{meta['file'].name}（工作表「{meta['sheet']}」）")
    print(f"基准日：{meta['today']:%Y-%m-%d}　案件 {len(cases)} 个，"
          f"算出期限 {sum(len(c['items']) for c in cases)} 项")
    print("认出：" + "、".join(FIELD_CN[k] for k in FIELD_ORDER if k in meta["cols"]))
    if not nbad and not nwarn:
        print("\n没查出问题：日期都认得出、起算日齐、先后顺序对、没有过期未处理的期限。")
    else:
        print(f"\n✘ {nbad} 条、⚠ {nwarn} 条：")
        print_issues(issues)
        print("\n改完重跑一次 check，再出期限表。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()

    cases = [
        ["(2026)京0105民初1287号", "买卖合同纠纷", "2023-06-15", "2023-09-01", "2026-09-21",
         "2026-11-20", "", "2026-12-08", "2026-12-20", "判决", "一审"],
        ["(2026)沪0115民初2233号", "劳动争议", "2024-01-10", "2026-11-02", "2026-11-16",
         "", "", "", "", "判决", "一审"],
        ["(2026)粤0305民初3456号", "民间借贷纠纷", "2023-12-20", "2026-02-10", "2026-02-24",
         "2026-10-12", "2026-10-20", "", "", "判决", "一审"],
        ["(2026)苏0508民初789号", "房屋租赁合同纠纷", "2025-03-05", "2026-11-20", "2026-12-01",
         "", "", "", "", "裁定", "一审"],
        ["(2025)浙0106民初9012号", "建设工程施工合同纠纷", "2023-09-01", "2024-04-01", "2024-04-15",
         "2025-11-28", "2025-12-10", "2025-12-26", "2026-01-10", "判决", "二审"],
        ["(2026)川0104民初567号", "服务合同纠纷", "2022-05-01", "2026-09-01", "2026-09-15",
         "2026-10-08", "", "2026-10-24", "2026-11-08", "判决", "一审"],
    ]
    head = ["案号", "案由", "知道权利受损日", "起诉日", "收起诉状副本日", "判决送达日",
            "上诉提交日", "生效日", "履行期届满日", "文书类型", "审理程序"]

    wb = Workbook()
    ws = wb.active
    ws.title = "案件"
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    for i, row in enumerate(cases, 2):
        for j, v in enumerate(row, 1):
            ws.cell(i, j, v).number_format = "@" if (isinstance(v, str) and re.match(r"^\d{4}-", v)) else "General"
    for j, w in enumerate([26, 20, 15, 12, 15, 13, 12, 12, 14, 10, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    xlsx = hk.new_path(outdir / "案件表.xlsx")
    wb.save(str(xlsx))
    print(f"已存：{xlsx}（6 个案件，一审 5 个、二审 1 个，判决 5 个、裁定 1 个）")
    print("这份示例能试到这些情况：")
    print("  · 第 1 个案件：答辩期 2026-10-06 撞上国庆假期，顺延到节后第一个工作日；上诉期 2026-12-05 是周六，顺延到周一")
    print("  · 第 2 个案件：答辩期、举证期限已经过了（check 会标出来）")
    print("  · 第 3 个案件：上诉状在期内提交（2026-10-20，上诉期 2026-10-27）")
    print("  · 第 4 个案件：文书类型是裁定，上诉期按 10 日算；还没判决，上诉期算不了")
    print("  · 第 5 个案件：二审，举证期限按 10 日算")
    print("  · 第 6 个案件：诉讼时效 2025-05-01 已经过了")
    print("\n接着跑：check 案件表.xlsx　→　calc 案件表.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        from openpyxl import Workbook
        try:
            Workbook()
            print(f"openpyxl {openpyxl.__version__}：能读案件表，能写期限表 Excel")
        except Exception:  # noqa: BLE001
            ok = False
            print(f"openpyxl {openpyxl.__version__}：能 import，但写不了文件")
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
    print(f"内置节假日表：{len(HOLIDAYS)} 天、调休上班 {len(WORKDAYS)} 天，覆盖 "
          f"{min(HOLIDAYS)} 到 {max(HOLIDAYS)}。")
    print("日历 .ics 是手写的，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ld2.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def dates(sp):
        sp.add_argument("--case-no", help="案号（命令行输入时用）")
        sp.add_argument("--cause", help="案由")
        sp.add_argument("--know", help="知道权利受损日")
        sp.add_argument("--sue", help="起诉日")
        sp.add_argument("--received", help="收起诉状副本日")
        sp.add_argument("--judgment", help="判决送达日")
        sp.add_argument("--appeal", help="上诉提交日")
        sp.add_argument("--effective", help="生效日")
        sp.add_argument("--perform", help="履行期届满日")
        sp.add_argument("--doc", help="文书类型：判决（默认）或裁定")
        sp.add_argument("--instance", help="审理程序：一审（默认）或二审")
        sp.add_argument("--today", help="基准日，默认今天，写成 2026-12-05")

    c = s.add_parser("calc", help="算期限，出期限表 Excel、日历 .ics 和到期提醒")
    c.add_argument("file", nargs="?", help="案件表（不给就用命令行日期算一个案件）")
    c.add_argument("--sheet")
    dates(c)
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="查日期：格式认不出、起算日缺失、先后矛盾、期限已过")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--today")

    c = s.add_parser("sample", help="造一份示例案件表，含顺延、逾期、二审、裁定")
    c.add_argument("--out-dir")

    return hk.run(p, {"calc": cmd_calc, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
