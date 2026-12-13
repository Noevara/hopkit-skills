"""用印登记台账：读用印登记表（用印日期、印章类型、文件名称、用途、申请份数、实际用印、申请人、
部门、审批人、审批时间、归还时间、经办人），查未审批用印、审批人就是申请人（自审）、超份数用印、
没填归还时间又已经过了用印日（未归还）、同一天同一文件同一印章重复用印，按印章、部门、月份汇总
用印次数，出用印台账 Excel、异常清单和用印统计。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("用印台账只按登记表上的字段判：审批人、份数、归还时间都是登记人填的，"
            "真凭实据以用印申请单、审批单和印章管理记录为准；标出来的异常要拿原件核实后再定性。")

# ---------- 表头 ----------

ALIASES = {
    "date": ("用印日期", "日期", "申请日期", "用印时间", "登记日期", "使用日期", "盖章日期"),
    "seal": ("印章类型", "印章", "印章名称", "章种", "用印印章", "印章种类", "类型"),
    "doc": ("文件名称", "文件名", "文件", "资料名称", "合同名称", "用印文件", "文件标题", "材料名称"),
    "use": ("用途", "用印用途", "事由", "摘要", "说明", "用印事由", "使用用途"),
    "copies": ("申请份数", "份数", "申请数量", "申请份数（份）", "申请份", "计划份数"),
    "actual": ("实际用印", "实际份数", "实际用印份数", "用印份数", "实印份数", "实盖份数", "实际用印数"),
    "applicant": ("申请人", "申请", "发起人", "使用人", "经办申请", "用印人"),
    "dept": ("部门", "申请部门", "所属部门", "科室", "单位"),
    "approver": ("审批人", "审核人", "批准人", "负责人", "审批", "审核"),
    "adate": ("审批时间", "审批日期", "批准时间", "审核时间", "审批日"),
    "ret": ("归还时间", "归还日期", "归还", "交回时间", "交回日期", "退回时间"),
    "handler": ("经办人", "保管人", "印章保管人", "登记人", "经手人"),
    "note": ("备注", "说明", "备注说明"),
}

ROLE_ORDER = ["date", "seal", "doc", "use", "copies", "actual", "applicant", "dept",
              "approver", "adate", "ret", "handler", "note"]

ROLE_NAME = {
    "date": "用印日期", "seal": "印章类型", "doc": "文件名称", "use": "用途",
    "copies": "申请份数", "actual": "实际用印", "applicant": "申请人", "dept": "部门",
    "approver": "审批人", "adate": "审批时间", "ret": "归还时间", "handler": "经办人",
    "note": "备注",
}

REQUIRED = ("date", "seal")

SEAL_CANON = {
    "公章": "公章", "公司公章": "公章", "行政公章": "公章", "公司印章": "公章",
    "合同章": "合同章", "合同专用章": "合同章", "经济合同专用章": "合同章",
    "财务章": "财务章", "财务专用章": "财务章", "财务印章": "财务章",
    "法人章": "法人章", "法人代表章": "法人章", "法人私章": "法人章",
    "法定代表人章": "法人章", "法定代表人私章": "法人章",
    "发票章": "发票章", "发票专用章": "发票章",
    "人事章": "人事章", "人事专用章": "人事章",
}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)

LV_NAME = {"✘": "异常", "⚠": "留意", "·": "提示"}


# ---------- 表头识别 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in ROLE_ORDER:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in ALIASES[role]:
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
            hit = [a for a in ALIASES[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def score_cols(cols):
    return len(cols) + (4 if "date" in cols else 0) + (4 if "seal" in cols else 0) \
        + (2 if "doc" in cols else 0) + (1 if "applicant" in cols else 0)


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        sc = score_cols(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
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
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


# ---------- 日期和数字 ----------

def parse_date(v):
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
    s = str(v).strip()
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
    s = s.replace("（", "(").replace("）", ")").replace("%", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    s = s.replace("份", "").replace("个", "")
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    return float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)


def seal_name(s):
    t = str(s or "").strip()
    return SEAL_CANON.get(t, t)


def fmt_d(d):
    return "" if d is None else d.isoformat()


def money(x, nd=0):
    if x is None:
        return "—"
    return f"{x:,.{nd}f}"


# ---------- 解析 ----------

def make_rec(day, seal, doc, use, copies, actual, applicant, dept,
             approver, adate, ret, handler, note=""):
    return {
        "date": day, "seal": seal_name(seal), "doc": doc, "use": use,
        "copies": copies, "actual": actual, "applicant": applicant, "dept": dept,
        "approver": approver, "adate": adate, "ret": ret, "handler": handler,
        "note": note, "row": 0, "bad": [], "issues": [],
    }


def parse_records(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(g("doc") or g("use") or "").strip()
        if first in ("合计", "小计", "总计") or first.startswith(("合计", "小计", "总计")):
            continue
        rec = make_rec(None, "", "", "", None, None, "", "", "", None, None, "")
        rec["row"] = i + 1
        for role, key in (("date", "date"), ("adate", "adate"), ("ret", "ret")):
            v = g(role)
            rec[key] = parse_date(v)
            raw = str(v if v is not None else "").strip()
            if raw and rec[key] is None:
                rec["bad"].append((ROLE_NAME[role], raw))
        rec["seal"] = seal_name(g("seal"))
        rec["doc"] = str(g("doc") or "").strip()
        rec["use"] = str(g("use") or "").strip()
        rec["applicant"] = str(g("applicant") or "").strip()
        rec["dept"] = str(g("dept") or "").strip()
        rec["approver"] = str(g("approver") or "").strip()
        rec["handler"] = str(g("handler") or "").strip()
        rec["note"] = str(g("note") or "").strip()
        rec["copies"] = to_num(g("copies"))
        rec["actual"] = to_num(g("actual"))
        if rec["actual"] is None:
            rec["actual"] = rec["copies"]
        out.append(rec)
    return out


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".csv", ".xls")
    books = open_book(f, getattr(a, "sheet", None))
    best = (-1, None, None, None, None)
    for name, rows in books:
        hrow, cols = find_header(rows)
        sc = score_cols(cols)
        if sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    sc, name, rows, hrow, cols = best
    if hrow is None or not cols or len(cols) < 3:
        raise hk.UserError("认不出表头：第一行要有「用印日期 / 印章类型 / 文件名称」这些列名")
    for role in REQUIRED:
        if role not in cols:
            raise hk.UserError(f"缺「{ROLE_NAME[role]}」这一列，没法算")
    recs = parse_records(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表里没有数据行：第 1 行是表头，从第 2 行开始一行一条用印记录")
    return f, name, cols, recs


# ---------- 计算 ----------

def analyze(recs, today):
    for r in recs:
        r["issues"] = []
        r["bad"] = []
        r["warn"] = []
        r["hint"] = []
        iss = r["issues"]
        for label, raw in r["bad"]:
            iss.append(("✘", "日期认不出", f"「{label}」读不出来：{raw}",
                        "改成 2026-12-10 这样（或 Excel 日期格式、2026年12月10日、20261210）；确实没有的留空"))
        if r["date"] is None:
            iss.append(("✘", "缺日期", "用印日期空着",
                        "补上实际用印那天：按月份统计、判未归还要用它"))
        if not r["seal"]:
            iss.append(("✘", "缺印章类型", "印章类型空着",
                        "补成 公章 / 合同章 / 财务章 / 法人章 之类，按印章统计靠它"))
        if not r["applicant"]:
            iss.append(("✘", "缺申请人", "申请人空着",
                        "补上申请人：查自审、按人统计都要用"))
        if not r["approver"]:
            iss.append(("✘", "未审批用印", "没有审批人，属于先用印后补批或根本没批",
                        "补上审批人和审批时间；确实没批的，按制度追批并在备注里写清原因"))
        elif r["applicant"] and r["approver"] == r["applicant"]:
            iss.append(("✘", "自审", f"审批人和申请人都是 {r['applicant']}",
                        "换上一级或有权限的人审批；确实只有一个人的，在备注里写明授权依据"))
        elif not r["adate"]:
            iss.append(("·", "缺审批时间", f"审批人是 {r['approver']}，但没填审批时间",
                        "补上审批日期；查「批了没」和「先批后用」都要它"))
        if r["adate"] and r["date"] and r["adate"] > r["date"]:
            iss.append(("✘", "事后审批", f"审批时间 {fmt_d(r['adate'])} 晚于用印日期 {fmt_d(r['date'])}",
                        "核实用印当天有没有口头批准；制度上应当先批后用，事后补批要写清原因"))
        if r["actual"] is not None and r["copies"] is not None and r["actual"] > r["copies"]:
            iss.append(("✘", "超份数", f"申请 {money(r['copies'])} 份、实际用印 {money(r['actual'])} 份",
                        "查明多盖的几份去了哪里：多盖的要补申请，用不上的当场作废并留档"))
        if r["ret"] is None and r["date"] is not None and r["date"] < today:
            days = (today - r["date"]).days
            iss.append(("✘", "未归还", f"用完 {days} 天还没填归还时间（用印日期 {fmt_d(r['date'])}）",
                        "印章、合同原件要是借出用印的，催归还并补登记归还时间；只在办公室盖的，标「当场归还」"))

    groups = {}
    for r in recs:
        if r["date"] and r["doc"]:
            groups.setdefault((r["date"], r["doc"], r["seal"]), []).append(r)
    for (day, doc, seal), g in groups.items():
        if len(g) > 1:
            rows = "、".join(str(x["row"]) if x["row"] else "—" for x in g)
            for r in g:
                r["issues"].append(("·", "重复用印",
                                    f"{fmt_d(day)} 的「{doc}」用{seal}登记了 {len(g)} 次（第 {rows} 行）",
                                    "确认是补盖骑缝章/分次盖章，还是重复登记：是补盖就在用途里写清，是重记就删一行"))

    for r in recs:
        r["bad"] = [i for i in r["issues"] if i[0] == "✘"]
        r["warn"] = [i for i in r["issues"] if i[0] == "⚠"]
        r["hint"] = [i for i in r["issues"] if i[0] == "·"]
        r["n_bad"] = len(r["bad"])
        r["tags"] = "、".join(dict.fromkeys(i[1] for i in r["issues"]))
    return recs


def summarize(recs):
    total = len(recs)
    bad = [r for r in recs if r["n_bad"]]
    n_bad = sum(r["n_bad"] for r in recs)
    tags = {}
    for r in recs:
        for lv, tag, what, fix in r["issues"]:
            if lv == "✘":
                tags[tag] = tags.get(tag, 0) + 1
    hints = {}
    for r in recs:
        for lv, tag, what, fix in r["hint"]:
            hints[tag] = hints.get(tag, 0) + 1
    return {
        "total": total, "bad_recs": bad, "n_bad": n_bad, "tags": tags, "hints": hints,
        "copies": sum(r["copies"] or 0 for r in recs),
        "actual": sum(r["actual"] or 0 for r in recs),
    }


def group_by(recs, fn):
    d = {}
    for r in recs:
        d.setdefault(fn(r), []).append(r)
    return d


def month_of(r):
    return f"{r['date'].year}-{r['date'].month:02d}" if r["date"] else "（未填日期）"


def seal_stat(recs):
    out = []
    for seal, g in sorted(group_by(recs, lambda r: r["seal"] or "（未填）").items(),
                          key=lambda kv: (-len(kv[1]), kv[0])):
        out.append({
            "seal": seal, "n": len(g),
            "copies": sum(r["copies"] or 0 for r in g),
            "actual": sum(r["actual"] or 0 for r in g),
            "bad": sum(r["n_bad"] for r in g),
            "depts": "、".join(dict.fromkeys(r["dept"] for r in g if r["dept"])),
        })
    return out


def dept_stat(recs):
    out = []
    for dept, g in sorted(group_by(recs, lambda r: r["dept"] or "（未填部门）").items(),
                          key=lambda kv: (-len(kv[1]), kv[0])):
        out.append({
            "dept": dept, "n": len(g),
            "copies": sum(r["copies"] or 0 for r in g),
            "actual": sum(r["actual"] or 0 for r in g),
            "bad": sum(r["n_bad"] for r in g),
            "seals": "、".join(dict.fromkeys(r["seal"] for r in g if r["seal"])),
        })
    return out


def month_stat(recs):
    out = []
    for m, g in sorted(group_by(recs, month_of).items(), key=lambda kv: kv[0], reverse=True):
        out.append({
            "month": m, "n": len(g),
            "copies": sum(r["copies"] or 0 for r in g),
            "actual": sum(r["actual"] or 0 for r in g),
            "bad": sum(r["n_bad"] for r in g),
        })
    return out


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def build_xlsx(out, recs, today, src_name):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    grey = PatternFill("solid", fgColor="EDEDED")

    s = summarize(recs)
    seals = seal_stat(recs)
    depts = dept_stat(recs)
    months = month_stat(recs)

    wb = Workbook()
    ws = wb.active
    ws.title = "台账"
    ws["A1"] = f"用印登记台账（基准日 {today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"来源：{src_name}　共 {s['total']} 条用印记录，申请 {money(s['copies'])} 份、实际用印 {money(s['actual'])} 份",
        "按印章：" + "、".join(f"{x['seal']} {x['n']} 次" for x in seals),
        f"异常合计 {s['n_bad']} 条" + ("：" + "、".join(f"{k} {v} 条" for k, v in s["tags"].items()) if s["tags"] else ""),
        "提示：" + "、".join(f"{k} {v} 条" for k, v in s["hints"].items()) if s["hints"] else "提示：没有",
    ]
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "用印日期", "印章类型", "文件名称", "用途", "申请份数", "实际用印", "申请人",
            "部门", "审批人", "审批时间", "归还时间", "经办人", "异常数", "标记", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    widths = [5, 12, 10, 26, 16, 9, 9, 9, 10, 9, 12, 12, 9, 7, 22, 18]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    rows = sorted(recs, key=lambda r: (r["date"] or date(2100, 1, 1), r["row"]))
    for r, d in enumerate(rows, hrow + 1):
        vals = [r - hrow, d["date"], d["seal"], d["doc"], d["use"], d["copies"], d["actual"],
                d["applicant"], d["dept"], d["approver"], d["adate"], d["ret"], d["handler"],
                d["n_bad"], d["tags"] or "正常", d["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (2, 11, 12):
                c.number_format = "yyyy-mm-dd"
        if d["n_bad"]:
            for j in range(1, len(vals) + 1):
                ws.cell(r, j).fill = red if d["n_bad"] else grey
        elif d["hint"]:
            for j in range(1, len(vals) + 1):
                ws.cell(r, j).fill = yellow

    # 异常清单
    ws2 = wb.create_sheet("异常清单")
    head2 = ["序号", "级别", "用印日期", "印章类型", "文件名称", "部门", "申请人", "审批人", "问题", "怎么处理"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    order = {"✘": 0, "⚠": 1, "·": 2}
    items = []
    for r in rows:
        for lv, tag, what, fix in r["issues"]:
            items.append((order[lv], r["date"] or date(2100, 1, 1), r, lv, tag, what, fix))
    items.sort(key=lambda x: (x[0], x[1]))
    for i, (_, _, r, lv, tag, what, fix) in enumerate(items, 1):
        vals = [i, f"{lv} {tag}", r["date"], r["seal"], r["doc"], r["dept"], r["applicant"],
                r["approver"], what, fix]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i + 1, j, v)
            if j == 3:
                c.number_format = "yyyy-mm-dd"
        if lv == "✘":
            for j in range(1, len(vals) + 1):
                ws2.cell(i + 1, j).fill = red
    for j, w in enumerate([5, 14, 12, 10, 26, 10, 9, 9, 40, 46], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"

    # 按印章
    ws3 = wb.create_sheet("按印章")
    head3 = ["印章类型", "用印次数", "申请份数", "实际用印", "异常数", "涉及部门"]
    for j, h in enumerate(head3, 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, x in enumerate(seals, 2):
        for j, v in enumerate([x["seal"], x["n"], x["copies"], x["actual"], x["bad"], x["depts"]], 1):
            ws3.cell(i, j, v)
    for j, w in enumerate([12, 10, 10, 10, 8, 40], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    # 按部门
    ws4 = wb.create_sheet("按部门")
    head4 = ["部门", "用印次数", "申请份数", "实际用印", "异常数", "用过哪些印章"]
    for j, h in enumerate(head4, 1):
        c = ws4.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, x in enumerate(depts, 2):
        for j, v in enumerate([x["dept"], x["n"], x["copies"], x["actual"], x["bad"], x["seals"]], 1):
            ws4.cell(i, j, v)
    for j, w in enumerate([14, 10, 10, 10, 8, 30], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w

    # 按月
    ws5 = wb.create_sheet("按月")
    head5 = ["月份", "用印次数", "申请份数", "实际用印", "异常数"]
    for j, h in enumerate(head5, 1):
        c = ws5.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, x in enumerate(months, 2):
        for j, v in enumerate([x["month"], x["n"], x["copies"], x["actual"], x["bad"]], 1):
            ws5.cell(i, j, v)
    for j, w in enumerate([14, 10, 10, 10, 8], 1):
        ws5.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))


# ---------- 子命令 ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError(f"--today 认不出日期：{a.today}，写成 2026-12-06 这样")
        return d
    return date.today()


def cmd_ledger(a):
    today = base_date(a)
    f, sheet, cols, recs = load(a)
    analyze(recs, today)
    s = summarize(recs)
    seals = seal_stat(recs)
    depts = dept_stat(recs)
    months = month_stat(recs)

    print(f"读到 {len(recs)} 条用印记录（{f.name}，工作表「{sheet}」）　基准日 {today.isoformat()}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    missing = [ROLE_NAME[r] for r in ("doc", "copies", "dept", "approver", "ret") if r not in cols]
    if missing:
        print("  ⚠ 没有这些列，对应的检查会跳过：" + "、".join(missing))
    print()

    print(f"一、异常（合计 {s['n_bad']} 条）")
    if s["tags"]:
        print("  " + "、".join(f"{k} {v} 条" for k, v in s["tags"].items()))
        i = 0
        for r in [x for x in recs if x["n_bad"]]:
            for lv, tag, what, fix in r["bad"]:
                i += 1
                print(f"  {i}. {fmt_d(r['date']) or '（无日期）'}　{r['seal'] or '（无印章）'}　"
                      f"{r['doc'][:20] or '（无文件）'}（{r['dept'] or '—'}，第 {r['row']} 行）")
                print(f"     {tag}：{what}")
    else:
        print("  没有异常。")
    if s["hints"]:
        print("  提示（不直接判错）：" + "、".join(f"{k} {v} 条" for k, v in s["hints"].items()))
        seen = set()
        for r in recs:
            for lv, tag, what, fix in r["hint"]:
                if what in seen:
                    continue
                seen.add(what)
                print(f"    · {what}")
    print()

    print("二、按印章")
    print_table(["印章", "次数", "申请份数", "实际用印", "异常"],
                [[x["seal"], x["n"], money(x["copies"]), money(x["actual"]), x["bad"]] for x in seals])
    print()

    print("三、按部门")
    print_table(["部门", "次数", "申请份数", "实际用印", "异常"],
                [[x["dept"], x["n"], money(x["copies"]), money(x["actual"]), x["bad"]] for x in depts])
    print()

    print("四、按月")
    print_table(["月份", "次数", "申请份数", "实际用印", "异常"],
                [[x["month"], x["n"], money(x["copies"]), money(x["actual"]), x["bad"]] for x in months])
    print()

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "用印台账.xlsx")
    build_xlsx(out, recs, today, f.name)
    print("已生成：")
    print(f"  {out}")
    print("    5 张表：台账（一行一条用印，异常标红、重复用印标黄）、异常清单、按印章、按部门、按月")
    print("\n先把 ✘ 的核实清楚再往下用；台账里「标记」列写着每条的异常类型。")
    return 0


def cmd_check(a):
    if a.file:
        return check_file(a)
    return self_test()


def self_test():
    today = date(2026, 12, 6)
    bad = 0

    def want(name, got, exp):
        nonlocal bad
        ok = got == exp
        if not ok:
            bad += 1
        print(f"  {'✔' if ok else '✘'} {name}：{got}" + ("" if ok else f"（应为 {exp}）"))

    print("用印台账自检：内置算例（10 条示例记录，基准日 2026-12-06）\n")
    recs = [make_rec(*r) for r in sample_tuples(today)]
    for i, r in enumerate(recs, 2):
        r["row"] = i
    analyze(recs, today)
    s = summarize(recs)
    seals = {x["seal"]: x["n"] for x in seal_stat(recs)}
    want("读入记录数", len(recs), 10)
    want("未审批用印", s["tags"].get("未审批用印", 0), 1)
    want("自审", s["tags"].get("自审", 0), 1)
    want("超份数", s["tags"].get("超份数", 0), 1)
    want("未归还", s["tags"].get("未归还", 0), 1)
    want("异常合计", s["n_bad"], 4)
    want("重复用印（提示，不计异常）", s["hints"].get("重复用印", 0), 2)
    want("公章次数", seals.get("公章", 0), 4)
    want("合同章次数", seals.get("合同章", 0), 3)
    want("财务章次数", seals.get("财务章", 0), 2)
    want("法人章次数", seals.get("法人章", 0), 1)
    want("公章+合同章+财务章+法人章", sum(seals.values()), 10)
    want("申请份数合计", int(s["copies"]), 20)
    want("实际用印合计", int(s["actual"]), 23)
    depts = {x["dept"]: x["n"] for x in dept_stat(recs)}
    want("商务部次数", depts.get("商务部", 0), 3)

    print("\n边界算例：空白字段各算一条异常")
    edge = [
        make_rec(today, "公章", "空白申请人", "测试", 1, 1, "", "行政部", "陈静", today, today, "刘敏"),
        make_rec(None, "公章", "空白日期", "测试", 1, 1, "孙悦", "行政部", "陈静", None, None, "刘敏"),
    ]
    for i, r in enumerate(edge, 1):
        r["row"] = i
    analyze(edge, today)
    e = summarize(edge)
    want("缺申请人", e["tags"].get("缺申请人", 0), 1)
    want("缺日期", e["tags"].get("缺日期", 0), 1)
    want("空白记录异常合计", e["n_bad"], 2)

    print()
    if bad:
        print(f"结论：{bad} 项对不上，先修脚本再用。")
        return 2
    print("结论：10 条示例的异常、印章次数和份数都对，可以出账。")
    return 0


def check_file(a):
    today = base_date(a)
    f, sheet, cols, recs = load(a)
    analyze(recs, today)
    s = summarize(recs)
    print(f"用印登记检查：{f.name}（工作表「{sheet}」）　{len(recs)} 条　基准日 {today.isoformat()}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    for role in REQUIRED:
        if role not in cols:
            print(f"  ✘ 缺列：{ROLE_NAME[role]}")
    print()

    def dump(items, tag, head):
        if not items:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items)}）")
        for i, (lv, r, t, what, fix) in enumerate(items, 1):
            print(f"  {i}. 第 {r['row']} 行　{r['doc'][:20] or '（无文件）'}　{what}")
            print(f"     怎么改：{fix}")

    bad, warn, hint = [], [], []
    for r in recs:
        for lv, tag, what, fix in r["issues"]:
            {"✘": bad, "⚠": warn, "·": hint}[lv].append((lv, r, tag, what, fix))
    dump(bad, "✘", "必须查实")
    print()
    dump(warn, "⚠", "留意")
    print()
    dump(hint, "·", "提示")
    print(f"\n合计：{len(recs)} 条用印，✘ {len(bad)} 条、⚠ {len(warn)} 条、· {len(hint)} 条")
    if bad:
        print("先把 ✘ 核实、补齐，再跑 ledger；不然台账和统计都不可信。")
    else:
        print("✘ 没有；可以跑 ledger 出用印台账。")
    return 0 if not bad else 2


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)
    rows = sample_tuples(today)
    out = Path(a.out).expanduser() if a.out else Path.cwd() / "用印登记.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "用印登记.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "用印登记"
    ws["A1"] = "示例用印登记（日期、人名、文件都是编的，只用来试 check / ledger）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["用印日期", "印章类型", "文件名称", "用途", "申请份数", "实际用印", "申请人",
            "部门", "审批人", "审批时间", "归还时间", "经办人"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, t in enumerate(rows, 3):
        for j, v in enumerate(t, 1):
            c = ws.cell(i, j, v)
            if j in (1, 10, 11):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([12, 10, 26, 18, 9, 9, 9, 10, 9, 12, 12, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"
    wb.save(str(out))

    print(f"已存：{out}（{len(rows)} 条用印记录）")
    print("这份示例故意留了 4 处异常和 1 组重复用印，用来试 ledger 能不能找出来：")
    print("  1. 质量承诺书：没填审批人 → 未审批用印")
    print("  2. 销售合同-HT2026-018：审批人和申请人都是张蕾 → 自审")
    print("  3. 技术服务协议-TS-07：申请 5 份、实际用印 8 份 → 超份数")
    print("  4. 税务申报表-11月：没填归还时间，用印日期已经过去 → 未归还")
    print("  另：投标文件-市政项目（公章）同一天登记两次 → 提示重复用印，不直接判错")
    print("\n接着跑：ledger 用印登记.xlsx　和　check（不带文件是自检）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读用印登记表、能写用印台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


# ---------- 示例数据 ----------

def sample_tuples(base):
    """(日期偏移, 印章, 文件, 用途, 申请份数, 实际用印, 申请人, 部门, 审批人, 审批偏移, 归还偏移, 经办人)"""
    def d(n):
        return None if n is None else base + timedelta(days=int(n))

    raw = [
        (-25, "公章", "采购合同-华信2026", "采购合同用印", 2, 2, "张蕾", "采购部", "王涛", -25, -24, "刘敏"),
        (-20, "公章", "投标文件-市政项目", "投标用印", 3, 3, "赵鹏", "商务部", "陈静", -21, -19, "刘敏"),
        (-20, "公章", "投标文件-市政项目", "补盖骑缝章", 3, 3, "赵鹏", "商务部", "陈静", -20, -19, "刘敏"),
        (-8, "公章", "质量承诺书", "向客户出具承诺书", 1, 1, "王涛", "质量部", "", None, -8, "刘敏"),
        (-18, "合同章", "销售合同-HT2026-018", "销售合同", 2, 2, "张蕾", "销售部", "张蕾", -18, -17, "刘敏"),
        (-10, "合同章", "技术服务协议-TS-07", "技术服务协议", 5, 8, "李娜", "采购部", "陈静", -10, -9, "刘敏"),
        (-3, "合同章", "框架协议-KJ-2026", "框架协议", 1, 1, "赵鹏", "商务部", "王涛", -4, -2, "刘敏"),
        (-15, "财务章", "银行开户资料", "银行开户", 1, 1, "孙悦", "财务部", "陈静", -15, -14, "刘敏"),
        (-30, "财务章", "税务申报表-11月", "纳税申报", 1, 1, "周敏", "财务部", "王涛", -30, None, "刘敏"),
        (-5, "法人章", "工商变更登记表", "工商变更", 1, 1, "孙悦", "行政部", "陈静", -5, -5, "刘敏"),
    ]
    return [(d(a), b, c, e, f, g, h, i, j, d(k), d(m), n) for a, b, c, e, f, g, h, i, j, k, m, n in raw]


def main(argv=None):
    p = argparse.ArgumentParser(prog="sl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("ledger", help="出用印台账 Excel（台账、异常清单、按印章、按部门、按月）")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算未归还（默认今天），试数据时用")
    c = s.add_parser("check", help="不带文件：用内置算例自检；带文件：查数据质量")
    c.add_argument("file", nargs="?", help="用印登记表；不给就跑内置算例")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--today", help="按哪天算（默认今天）")
    c = s.add_parser("sample", help="造一份 10 条用印记录的示例表，故意留 4 处异常和 1 组重复用印")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天算（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
