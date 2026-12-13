"""风险登记册：读风险清单（编号、类别、描述、概率 1–5、影响 1–5、应对措施、责任人、复查日、状态、
当前应对进展），算风险值（概率 × 影响）和等级，做 5×5 风险矩阵，按类别和责任人汇总，标出高风险的
应对缺口、逾期复查、已关闭但仍有进展；出风险登记册 Excel、风险矩阵说明和跟踪清单。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DEFAULT_HIGH = 15          # 风险值 ≥ high 为高（--high）
DEFAULT_MID = 8            # 风险值 ≥ mid 为高之外的中（--mid）

L_HIGH, L_MID, L_LOW, L_NONE = "高", "中", "低", "未评分"
LEVEL_ORDER = {L_HIGH: 0, L_MID: 1, L_LOW: 2, L_NONE: 3}

ST_OPEN, ST_DOING, ST_CLOSED = "未处理", "应对中", "已关闭"
STATUS_CANON = {
    "未处理": ("未处理", "未开始", "待处理", "新增", "待启动", "未应对", "新建", "open", "新建风险"),
    "应对中": ("应对中", "处理中", "进行中", "已启动", "实施中", "跟踪中", "缓解中", "in progress"),
    "已关闭": ("已关闭", "关闭", "已消除", "已解决", "已完成", "结案", "已关闭结案", "closed"),
}

EMPTY_WORDS = ("无", "暂无", "待定", "待补充", "待填", "待落实", "未定", "没有", "—", "-", "–", "/",
               "n/a", "na", "none", "无。", "暂无。")

ALIASES = {
    "no": ("编号", "风险编号", "序号", "id", "风险号", "风险id", "编号id"),
    "cat": ("类别", "风险类别", "分类", "风险分类", "类型", "风险类型"),
    "desc": ("描述", "风险描述", "风险事项", "事项", "风险点", "风险内容", "内容", "风险说明"),
    "prob": ("概率", "可能性", "发生概率", "发生可能性", "概率1-5", "概率1～5"),
    "impact": ("影响", "影响程度", "影响度", "后果", "影响1-5", "影响1～5"),
    "action": ("应对措施", "措施", "应对", "缓解措施", "控制措施", "应对策略", "处理措施", "预防措施"),
    "owner": ("责任人", "负责人", "跟踪人", "owner", "责任者", "责任人姓名"),
    "review": ("复查日", "复查日期", "下次复查日", "下次复查日期", "评审日", "下次评审日",
               "复核日", "复查时间", "评审日期"),
    "status": ("状态", "处理状态", "风险状态", "应对状态"),
    "progress": ("当前应对进展", "应对进展", "进展", "最新进展", "当前进展", "跟踪进展", "目前进展"),
}

ROLE_ORDER = ["no", "cat", "desc", "prob", "impact", "action", "owner", "review", "status", "progress"]

ROLE_NAME = {
    "no": "编号", "cat": "类别", "desc": "描述", "prob": "概率", "impact": "影响",
    "action": "应对措施", "owner": "责任人", "review": "复查日", "status": "状态",
    "progress": "当前应对进展",
}

BONUS = {"desc": 3, "prob": 2, "impact": 2}

EXCLUDE = ("合计", "小计", "总计", "备注", "说明")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases, order):
    """先精确匹配，再按最长别名匹配，避免「当前应对进展」被「进展」抢走"""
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


def find_header(rows, aliases, order, bonus):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        score = len(cols) + sum(w for k, w in bonus.items() if k in cols)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def read_rows(f, aliases, order, bonus, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        import csv
        import io
        return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)], "CSV"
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
        best = None
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if not rows:
                continue
            if len(rows) > 20000:
                rows = rows[:20000]
            _, cols = find_header(rows, aliases, order, bonus)
            score = len(cols) + sum(w for k, w in bonus.items() if k in cols)
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError("这个 Excel 是空的")
        return best[2], best[1]
    finally:
        wb.close()


# ---------- 日期和数字 ----------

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
    s = s.replace("（", "(").replace("）", ")")
    if not s or s.lower() in EMPTY_WORDS:
        return None
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*分?", s)
    if not m:
        return None
    return float(m.group(1))


def fmt_d(d):
    return "" if d is None else d.isoformat()


def score_of(v):
    """概率、影响：必须是 1–5 的整数；返回 (值, 问题)"""
    x = to_num(v)
    if x is None:
        return None, "missing"
    if abs(x - round(x)) > 1e-9 or not (1 <= x <= 5):
        return None, "bad"
    return int(round(x)), ""


def meaningful(s):
    t = str(s or "").strip().strip("。．. ")
    return bool(t) and t.lower() not in EMPTY_WORDS


def status_of(raw):
    s = str(raw or "").strip()
    if not s:
        return ST_OPEN, "empty"
    for canon, words in STATUS_CANON.items():
        if s in words or s.lower() in words:
            return canon, ""
    return s, "unknown"


def level_of(v, high, mid):
    if v is None:
        return L_NONE
    if v >= high:
        return L_HIGH
    if v >= mid:
        return L_MID
    return L_LOW


# ---------- 解析 ----------

def parse_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        desc = str(g("desc") or "").strip()
        if desc in ("合计", "小计", "总计") or desc.startswith("合计"):
            continue
        rec = {"row": i + 1, "bad": [], "raw": {}}
        rec["no"] = str(g("no") or "").strip()
        if rec["no"].endswith(".0") and rec["no"][:-2].isdigit():
            rec["no"] = rec["no"][:-2]
        rec["cat"] = str(g("cat") or "").strip()
        rec["desc"] = desc
        rec["action"] = str(g("action") or "").strip()
        rec["owner"] = str(g("owner") or "").strip()
        rec["status_raw"] = str(g("status") or "").strip()
        rec["progress"] = str(g("progress") or "").strip()
        for role in ("prob", "impact"):
            v = g(role)
            rec["raw"][role] = v
            val, why = score_of(v)
            rec[role] = val
            if why and str(v if v is not None else "").strip():
                rec["bad"].append((role, "num", str(v).strip()))
            elif why == "missing" and str(v if v is not None else "").strip():
                rec["bad"].append((role, "num", str(v).strip()))
        v = g("review")
        rec["raw"]["review"] = v
        rec["review"] = parse_date(v)
        if str(v if v is not None else "").strip() and rec["review"] is None:
            rec["bad"].append(("review", "date", str(v).strip()))
        rec["status"], rec["status_note"] = status_of(rec["status_raw"])
        out.append(rec)
    return out


def enrich(rec, today, high, mid):
    d = dict(rec)
    d["value"] = rec["prob"] * rec["impact"] if rec["prob"] and rec["impact"] else None
    d["level"] = level_of(d["value"], high, mid)
    d["left"] = (rec["review"] - today).days if rec["review"] else None
    d["closed"] = rec["status"] == ST_CLOSED
    flags = []
    if d["level"] == L_HIGH and not meaningful(rec["action"]):
        flags.append("应对缺口")
    if rec["review"] and rec["review"] < today and not d["closed"]:
        flags.append("逾期复查")
    if d["closed"] and meaningful(rec["progress"]):
        flags.append("已关闭仍有进展")
    if not rec["review"] and not d["closed"] and d["level"] != L_LOW:
        flags.append("缺复查日")
    if d["level"] == L_NONE:
        flags.append("未评分")
    d["flags"] = flags
    return d


# ---------- 检查 ----------

def validate(items, cols, today):
    prob = []

    def add(lv, d, what, fix):
        name = d["no"] or (d["desc"][:16] if d["desc"] else "（没写编号）")
        prob.append((lv, name, d["row"], what, fix))

    def bad_role(d, role):
        return any(b[0] == role for b in d["bad"])

    seen = {}
    for d in items:
        if d["no"]:
            seen.setdefault(d["no"], []).append(d)
        if not d["no"]:
            add("⚠", d, "编号空着", "补一个编号（R01、R02 这样）：矩阵、跟踪清单和复查记录都按编号对")
        if not d["desc"]:
            add("✘", d, "风险描述空着", "写清楚风险是什么：什么事、影响到哪个目标；空着没法评估和跟踪")
        for role, kind, raw in d["bad"]:
            label = ROLE_NAME.get(role, role)
            if kind == "date":
                add("✘", d, f"「{label}」认不出日期：{raw}",
                    "改成 2026-06-30 这样（或 Excel 日期格式、2026年6月30日、20260630）；"
                    "确定不排复查的，把这一格清空，别写「下周三」「月底」")
            else:
                add("✘", d, f"「{label}」不是 1–5 的整数：{raw}",
                    "概率、影响都填 1–5 的整数（1 最低、5 最高）；不填就算不出风险值，矩阵里也没法放")
        if d["prob"] is None and not bad_role(d, "prob"):
            add("⚠", d, "概率没填", "补上 1–5 的概率：没有概率就算不出风险值，只能算未评分")
        if d["impact"] is None and not bad_role(d, "impact"):
            add("⚠", d, "影响没填", "补上 1–5 的影响：没有影响就算不出风险值")
        if d["status_note"] == "unknown":
            add("✘", d, f"状态写的是「{d['status']}」，认不出",
                "状态只能写：未处理、应对中、已关闭（写未开始、处理中、已解决也认）")
        if d["status_note"] == "empty":
            add("⚠", d, "状态空着，按「未处理」算", "补上状态：已关闭的风险别留在未处理里，会一直占着跟踪清单")
        if not d["owner"]:
            add("✘", d, "责任人为空", "写清楚谁负责：一条风险只挂一个人，多部门就写牵头人，别写「相关部门」")
        if d["review"] is None and not bad_role(d, "review") and not d["closed"]:
            add("⚠", d, "没排复查日", "补上下次复查日期：没有复查日的风险很容易一直挂着没人管")
        if d["action"] and len(d["action"]) < 6 and d["level"] == L_HIGH:
            add("⚠", d, f"高风险「{d['desc'][:12]}」的应对措施只有「{d['action']}」",
                "高风险要写清楚：做什么、谁做、什么时候做完；「加强管理」这种不算措施")
    for no, lst in seen.items():
        if len(lst) > 1:
            rows = "、".join(str(x["row"]) for x in lst)
            for d in lst:
                add("✘", d, f"编号「{no}」重复（第 {rows} 行）",
                    "一条风险一个编号：把后加的改成新编号；确实是同一条就合并成一行")
    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[2]))
    return prob


# ---------- 汇总 ----------

def summarize(items, keyfunc):
    groups = {}
    for d in items:
        k = keyfunc(d)
        g = groups.setdefault(k, {"n": 0, "高": 0, "中": 0, "低": 0, "未评分": 0,
                                  "closed": 0, "open": 0, "sum": 0, "max": 0, "owners": set()})
        g["n"] += 1
        g[d["level"]] += 1
        g["closed" if d["closed"] else "open"] += 1
        if d["value"] is not None:
            g["sum"] += d["value"]
            g["max"] = max(g["max"], d["value"])
        if d["owner"]:
            g["owners"].add(d["owner"])
    out = []
    for k, g in groups.items():
        scored = g["n"] - g["未评分"]
        out.append({"key": k, **g, "avg": (g["sum"] / scored) if scored else None})
    out.sort(key=lambda x: (-x["sum"], x["key"]))
    return out


def matrix_cells(items):
    """{(概率, 影响): [编号…]}，只放 1–5 且评分成功的"""
    cells = {}
    for d in items:
        if d["prob"] and d["impact"]:
            cells.setdefault((d["prob"], d["impact"]), []).append(d["no"] or d["desc"][:8])
    return cells


# ---------- 打印 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    widths = [min(w, 48) for w in widths]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def register_xlsx(out, items, cats, owners, track, today, high, mid):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="C6EFCE")
    grey = PatternFill("solid", fgColor="EDEDED")
    fill_of = {L_HIGH: red, L_MID: yellow, L_LOW: green, L_NONE: grey}
    wb = Workbook()

    n = {lv: sum(1 for d in items if d["level"] == lv) for lv in (L_HIGH, L_MID, L_LOW, L_NONE)}
    open_n = sum(1 for d in items if not d["closed"])
    gap = [d for d in items if "应对缺口" in d["flags"]]
    late = [d for d in items if "逾期复查" in d["flags"]]
    stale = [d for d in items if "已关闭仍有进展" in d["flags"]]

    # 一、清单
    ws = wb.active
    ws.title = "清单"
    ws["A1"] = f"风险登记册（基准日 {today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"共 {len(items)} 条：高 {n[L_HIGH]}、中 {n[L_MID]}、低 {n[L_LOW]}、未评分 {n[L_NONE]}；"
        f"未关闭 {open_n}、已关闭 {len(items) - open_n}",
        f"等级口径：风险值 ≥{high} 为高，{mid}–{high - 1} 为中，≤{mid - 1} 为低（可在命令里用 --high / --mid 改）",
        f"要盯：高风险没写应对措施 {len(gap)} 条、逾期复查 {len(late)} 条、已关闭但还有进展 {len(stale)} 条",
        "风险值 = 概率 × 影响，概率、影响都是 1–5；未评分的是概率或影响没填、或填得不对，明细见跟踪清单和 check",
    ]
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = len(lines) + 3
    head = ["序号", "编号", "类别", "描述", "概率", "影响", "风险值", "等级", "状态", "责任人",
            "复查日", "剩余天数", "应对措施", "当前应对进展", "提示"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    for j, w in enumerate([5, 9, 10, 40, 6, 6, 7, 7, 8, 10, 11, 8, 34, 30, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    rows = sorted(items, key=lambda d: (LEVEL_ORDER[d["level"]], -(d["value"] or 0), d["row"]))
    for r, d in enumerate(rows, hrow + 1):
        vals = [r - hrow, d["no"], d["cat"], d["desc"], d["prob"], d["impact"], d["value"],
                d["level"], d["status"], d["owner"], d["review"], d["left"],
                d["action"], d["progress"], "；".join(d["flags"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j == 11:
                c.number_format = "yyyy-mm-dd"
            if j == 4:
                c.alignment = Alignment(wrap_text=True, vertical="top")
            elif j in (13, 14):
                c.alignment = Alignment(wrap_text=True, vertical="top")
            elif j in (1, 5, 6, 7, 8, 12):
                c.alignment = Alignment(horizontal="center", vertical="top")
        if d["level"] != L_NONE:
            ws.cell(r, 8).fill = fill_of[d["level"]]
        if "逾期复查" in d["flags"] or "应对缺口" in d["flags"]:
            ws.cell(r, 15).fill = yellow
        if d["closed"]:
            ws.cell(r, 9).fill = grey

    # 二、矩阵
    ws2 = wb.create_sheet("矩阵")
    ws2["A1"] = "5×5 风险矩阵（格子里是风险编号，颜色按风险值定等级）"
    ws2["A1"].font = Font(bold=True, size=12)
    ws2["A2"] = f"行是概率（5 最高）、列是影响（5 最大）；风险值 = 概率 × 影响；红 ≥{high} 高，黄 {mid}–{high - 1} 中，绿 ≤{mid - 1} 低"
    ws2["A2"].font = Font(size=9, color="666666")
    cells = matrix_cells(items)
    ws2.cell(4, 1, "概率＼影响").font = Font(bold=True)
    ws2.cell(4, 1).fill = head_fill
    ws2.cell(4, 1).alignment = Alignment(horizontal="center")
    ws2.column_dimensions["A"].width = 12
    for k in range(1, 6):
        c = ws2.cell(4, k + 1, k)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
        ws2.column_dimensions[get_column_letter(k + 1)].width = 20
    for ri, p in enumerate(range(5, 0, -1)):
        c = ws2.cell(5 + ri, 1, p)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
        ws2.row_dimensions[5 + ri].height = 34
        for k in range(1, 6):
            ids = cells.get((p, k), [])
            v = "、".join(ids) if ids else "—"
            c = ws2.cell(5 + ri, k + 1, v)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.fill = fill_of[level_of(p * k, high, mid)]
    ws2.cell(11, 1, "图例").font = Font(bold=True)
    for i, (lab, lv) in enumerate((("高：马上处理", L_HIGH), ("中：这个月处理", L_MID),
                                   ("低：排进计划", L_LOW)), 1):
        c = ws2.cell(11 + i, 2, lab)
        c.fill = fill_of[lv]
        c.alignment = Alignment(horizontal="center")
    none_ids = [d["no"] or d["desc"][:8] for d in items if d["level"] == L_NONE]
    if none_ids:
        ws2.cell(11, 4, "未评分（不在矩阵里）：" + "、".join(none_ids)).font = Font(size=9, color="666666")
    ws2.cell(16, 1, "读法：右上角最危险，左下角最安全；同一格里编号多，说明这类「概率×影响」的风险扎堆。")
    ws2.cell(16, 1).font = Font(size=9, color="666666")

    # 三、按类别   四、按责任人
    for title, rows_, keyname in (("按类别", cats, "类别"), ("按责任人", owners, "责任人")):
        w = wb.create_sheet(title)
        head = [keyname, "风险数", "高", "中", "低", "未评分", "未关闭", "已关闭",
                "风险值合计", "平均风险值", "最高风险值"]
        for j, h in enumerate(head, 1):
            c = w.cell(1, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        w.freeze_panes = "B2"
        for j, wd in enumerate([22, 8, 6, 6, 6, 8, 8, 8, 11, 11, 11], 1):
            w.column_dimensions[get_column_letter(j)].width = wd
        for r, g in enumerate(rows_, 2):
            vals = [g["key"], g["n"], g["高"], g["中"], g["低"], g["未评分"], g["open"], g["closed"],
                    g["sum"], round(g["avg"], 1) if g["avg"] is not None else "", g["max"] or ""]
            for j, v in enumerate(vals, 1):
                c = w.cell(r, j, v)
                if j > 1:
                    c.alignment = Alignment(horizontal="center")
            if g["高"]:
                w.cell(r, 3).fill = red
        if not rows_:
            w.cell(2, 1, "没有数据")

    # 五、跟踪清单
    ws5 = wb.create_sheet("跟踪清单")
    head = ["编号", "类别", "描述", "风险值", "等级", "状态", "责任人", "复查日", "剩余天数",
            "判定", "应对措施", "当前进展", "建议动作"]
    for j, h in enumerate(head, 1):
        c = ws5.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws5.freeze_panes = "C2"
    for j, wd in enumerate([9, 10, 38, 7, 7, 8, 10, 11, 8, 20, 34, 30, 36], 1):
        ws5.column_dimensions[get_column_letter(j)].width = wd
    for r, d in enumerate(track, 2):
        vals = [d["no"], d["cat"], d["desc"], d["value"], d["level"], d["status"], d["owner"],
                d["review"], d["left"], "；".join(d["flags"]) or "正常跟踪", d["action"], d["progress"],
                advice(d, today)]
        for j, v in enumerate(vals, 1):
            c = ws5.cell(r, j, v)
            if j == 8:
                c.number_format = "yyyy-mm-dd"
            if j in (3, 11, 12, 13):
                c.alignment = Alignment(wrap_text=True, vertical="top")
            elif j in (4, 5, 9):
                c.alignment = Alignment(horizontal="center", vertical="top")
        if d["level"] != L_NONE:
            ws5.cell(r, 5).fill = fill_of[d["level"]]
        if "逾期复查" in d["flags"] or "应对缺口" in d["flags"]:
            ws5.cell(r, 10).fill = yellow
    if not track:
        ws5.cell(2, 1, "没有要跟踪的：全部已关闭。")
    wb.save(str(out))


def advice(d, today):
    if "应对缺口" in d["flags"]:
        return "补写应对措施：谁做、做什么、什么时候完成，补完再评一次"
    if "逾期复查" in d["flags"]:
        return f"复查日已过 {-d['left']} 天：这周组织一次复查，更新概率、影响和状态"
    if "已关闭仍有进展" in d["flags"]:
        return "核实是否真已关闭：确实清掉了就把进展归档；没清掉就改回「应对中」"
    if d["level"] == L_HIGH:
        return "高风险：盯住应对措施，按复查日回看，到期没降级就升级处理"
    if d["level"] == L_MID:
        return "中风险：这个月内确认应对措施有没有落地"
    if d["level"] == L_NONE:
        return "补概率和影响，才能算风险值和进矩阵"
    return "低风险：排进计划，按复查日看一眼就行"


# ---------- Markdown ----------

def matrix_md(out, items, cats, owners, today, high, mid):
    cells = matrix_cells(items)
    n = {lv: sum(1 for d in items if d["level"] == lv) for lv in (L_HIGH, L_MID, L_LOW, L_NONE)}
    L = []
    L.append(f"# 风险矩阵说明（基准日 {today.isoformat()}）")
    L.append("")
    L.append(f"共 {len(items)} 条风险：高 {n[L_HIGH]}、中 {n[L_MID]}、低 {n[L_LOW]}、未评分 {n[L_NONE]}。")
    L.append("")
    L.append("## 一、怎么算的")
    L.append("")
    L.append("- 风险值 = 概率 × 影响，概率和影响都按 1–5 打分（1 最低、5 最高）。")
    L.append(f"- 等级：风险值 ≥{high} 为**高**，{mid}–{high - 1} 为**中**，≤{mid - 1} 为**低**；"
             f"概率或影响没填、或不在 1–5 范围内，算**未评分**，不进矩阵。")
    L.append("- 矩阵行是概率（上高下低）、列是影响（左小右大），格子里是落在这个「概率×影响」上的风险编号。")
    L.append("- 右上角（概率高、影响大）最危险，左下角最安全。")
    L.append("")
    L.append("## 二、5×5 矩阵")
    L.append("")
    L.append("| 概率＼影响 | 1 | 2 | 3 | 4 | 5 |")
    L.append("|---|---|---|---|---|---|")
    for p in range(5, 0, -1):
        row = [f"**{p}**"]
        for k in range(1, 6):
            ids = cells.get((p, k), [])
            row.append("、".join(ids) if ids else "—")
        L.append("| " + " | ".join(row) + " |")
    L.append("")
    L.append("## 三、各等级多少")
    L.append("")
    L.append("| 等级 | 条数 | 说明 |")
    L.append("|---|---|---|")
    L.append(f"| 高 | {n[L_HIGH]} | 马上处理，负责人这周给出应对措施和完成时间 |")
    L.append(f"| 中 | {n[L_MID]} | 这个月处理，按复查日回看 |")
    L.append(f"| 低 | {n[L_LOW]} | 排进计划，季度回看 |")
    L.append(f"| 未评分 | {n[L_NONE]} | 概率或影响没填好，先补数据 |")
    L.append("")
    if n[L_NONE]:
        ids = [d["no"] or d["desc"][:8] for d in items if d["level"] == L_NONE]
        L.append("未评分的不在矩阵里，编号：" + "、".join(ids) + "。跑 check 看每一条该怎么补。")
        L.append("")
    L.append("## 四、按类别")
    L.append("")
    L.append("| 类别 | 风险数 | 高 | 中 | 低 | 未评分 | 风险值合计 | 平均风险值 |")
    L.append("|---|---|---|---|---|---|---|---|")
    for g in cats:
        L.append(f"| {g['key']} | {g['n']} | {g['高']} | {g['中']} | {g['低']} | {g['未评分']} | "
                 f"{g['sum']} | {g['avg']:.1f} |" if g["avg"] is not None else
                 f"| {g['key']} | {g['n']} | {g['高']} | {g['中']} | {g['低']} | {g['未评分']} | — | — |")
    L.append("")
    L.append("## 五、按责任人")
    L.append("")
    L.append("| 责任人 | 风险数 | 高 | 中 | 低 | 未评分 | 风险值合计 |")
    L.append("|---|---|---|---|---|---|---|")
    for g in owners:
        L.append(f"| {g['key']} | {g['n']} | {g['高']} | {g['中']} | {g['低']} | {g['未评分']} | {g['sum']} |")
    L.append("")
    L.append("## 六、怎么看这张矩阵")
    L.append("")
    L.append("1. 先看右上角：概率 4–5、影响 4–5 的格子，里面的编号就是最该先处理的风险。")
    L.append("2. 再看扎堆的格子：一个格子里挤了好几条，说明某类问题反复出现，要按类别找根因。")
    L.append("3. 概率高但影响小的（右下角）多半是流程、配合问题，靠制度解决；概率低但影响大的（左上角）"
             "要准备预案，别等它发生。")
    L.append("4. 矩阵只是排序，不代替判断：金额、合规、安全类的风险，即使分不高也要单独看。")
    L.append("5. 每次复查后更新概率和影响，重新跑一遍，矩阵的变化本身就是风险走势。")
    L.append("")
    L.append("## 七、口径")
    L.append("")
    L.append(f"- 基准日 {today.isoformat()}；复查日早于基准日、状态还不是已关闭的，算逾期复查。")
    L.append("- 高风险的「应对措施」空着或只写「无」「待定」，算应对缺口。")
    L.append("- 状态是已关闭、但「当前应对进展」里还有内容的，算已关闭仍有进展，提醒核实。")
    L.append("- 概率、影响打分是团队共识，不是公式算出来的；同一组织最好固定一套打分标准，跨项目才可比。")
    L.append("")
    Path(out).write_text("\n".join(L) + "\n", encoding="utf-8")


def track_md(out, track, today):
    L = [f"# 跟踪清单（基准日 {today.isoformat()}）", ""]
    L.append(f"要跟踪的 {len(track)} 条（未关闭的 + 已关闭但还有进展的）。"
             "按风险值从高到低排；判定列写着这条为什么被盯上。")
    L.append("")
    if not track:
        L.append("没有要跟踪的：全部已关闭，且没有遗留进展。")
    else:
        L.append("| 编号 | 类别 | 描述 | 风险值 | 等级 | 状态 | 责任人 | 复查日 | 判定 | 建议动作 |")
        L.append("|---|---|---|---|---|---|---|---|---|---|")
        for d in track:
            L.append(f"| {d['no'] or '—'} | {d['cat'] or '—'} | {d['desc']} | "
                     f"{d['value'] if d['value'] is not None else '—'} | {d['level']} | {d['status']} | "
                     f"{d['owner'] or '—'} | {fmt_d(d['review']) or '—'} | "
                     f"{'；'.join(d['flags']) or '正常跟踪'} | {advice(d, today)} |")
        L.append("")
        L.append("## 复查节奏建议")
        L.append("")
        L.append("- 高风险：每周看一眼，应对措施有进展就在「当前应对进展」里更新一句。")
        L.append("- 中风险：每月复查一次，重点看概率有没有降。")
        L.append("- 低风险：每季度扫一遍，环境和目标变了再重新打分。")
    L.append("")
    Path(out).write_text("\n".join(L) + "\n", encoding="utf-8")


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-06-30 这样")
        return d
    return date.today()


def load(a, require=True):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    rows, sheet = read_rows(f, ALIASES, ROLE_ORDER, BONUS, getattr(a, "sheet", None))
    hrow, cols = find_header(rows, ALIASES, ROLE_ORDER, BONUS)
    if hrow is None or "desc" not in cols:
        raise hk.UserError("没认出「风险描述」列：表头写上 描述 / 风险描述 / 风险事项，"
                           "表头放在前几行，别合并单元格")
    for need, label in (("prob", "概率"), ("impact", "影响")):
        if require and need not in cols:
            raise hk.UserError(f"没认出「{label}」列：风险值 = 概率 × 影响，表头写成「{label}」或「{label}（1-5）」")
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表头认出来了，但一条风险也没读到：检查是不是从表头下面就开始空着")
    today = base_date(a)
    high = getattr(a, "high", None) or DEFAULT_HIGH
    mid = getattr(a, "mid", None) or DEFAULT_MID
    if high <= mid:
        raise hk.UserError("--high 要大于 --mid：例如 --high 15 --mid 8")
    items = [enrich(r, today, high, mid) for r in recs]
    prob = validate(items, cols, today)
    return f, sheet, cols, items, prob, today, high, mid


def cmd_register(a):
    f, sheet, cols, items, prob, today, high, mid = load(a)
    cats = summarize(items, lambda d: d["cat"] or "（未分类）")
    owners = summarize(items, lambda d: d["owner"] or "（未填责任人）")
    track = [d for d in items if not d["closed"] or "已关闭仍有进展" in d["flags"]]
    track.sort(key=lambda d: (-(d["value"] or -1), LEVEL_ORDER[d["level"]], d["review"] or date.max))

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "风险登记册.xlsx")
    md1 = hk.new_path(out_dir / "风险矩阵说明.md")
    md2 = hk.new_path(out_dir / "跟踪清单.md")
    register_xlsx(xls, items, cats, owners, track, today, high, mid)
    matrix_md(md1, items, cats, owners, today, high, mid)
    track_md(md2, track, today)

    n = {lv: sum(1 for d in items if d["level"] == lv) for lv in (L_HIGH, L_MID, L_LOW, L_NONE)}
    gap = [d for d in items if "应对缺口" in d["flags"]]
    late = [d for d in items if "逾期复查" in d["flags"]]
    stale = [d for d in items if "已关闭仍有进展" in d["flags"]]
    bad = [p for p in prob if p[0] == "✘"]

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(items)} 条风险")
    print(f"基准日 {today.isoformat()}　等级口径：≥{high} 高、{mid}–{high - 1} 中、≤{mid - 1} 低")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    print(f"\n一、分布：高 {n[L_HIGH]}、中 {n[L_MID]}、低 {n[L_LOW]}、未评分 {n[L_NONE]}；"
          f"未关闭 {sum(1 for d in items if not d['closed'])}、已关闭 {sum(1 for d in items if d['closed'])}")

    print("\n二、5×5 矩阵（行是概率，列是影响）")
    cells = matrix_cells(items)
    rows = []
    for p in range(5, 0, -1):
        rows.append([p] + ["、".join(cells.get((p, k), [])) or "—" for k in range(1, 6)])
    print_table(["概率＼影响", "1", "2", "3", "4", "5"], rows)

    print("\n三、按类别（风险值合计从高到低）")
    print_table(["类别", "条数", "高", "中", "低", "未评分", "合计", "平均"],
                [[g["key"], g["n"], g["高"], g["中"], g["低"], g["未评分"], g["sum"],
                  f"{g['avg']:.1f}" if g["avg"] is not None else "—"] for g in cats])

    print("\n四、要盯的")
    print(f"  高风险没写应对措施（应对缺口）：{len(gap)} 条"
          + ("　" + "、".join(d["no"] or d["desc"][:8] for d in gap) if gap else ""))
    print(f"  逾期复查：{len(late)} 条"
          + ("　" + "、".join(d["no"] or d["desc"][:8] for d in late) if late else ""))
    print(f"  已关闭但还有进展：{len(stale)} 条"
          + ("　" + "、".join(d["no"] or d["desc"][:8] for d in stale) if stale else ""))

    print("\n五、风险值最高的 5 条")
    top = sorted([d for d in items if d["value"] is not None], key=lambda d: -d["value"])[:5]
    print_table(["编号", "类别", "风险值", "等级", "状态", "责任人", "描述"],
                [[d["no"], d["cat"], d["value"], d["level"], d["status"], d["owner"], d["desc"][:28]]
                 for d in top])

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条"
          + ("（先跑 check 看怎么改）" if bad else ""))

    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：清单（一条一行，带风险值/等级/剩余天数/提示）、矩阵（5×5，格子里是编号）、"
          "按类别、按责任人、跟踪清单")
    print(f"  {md1}")
    print("    矩阵怎么读、各等级多少条、按类别和责任人分布、口径")
    print(f"  {md2}")
    print(f"    要跟踪的 {len(track)} 条，按风险值排序，每条写判定和建议动作")
    print("\n风险值和等级按表里的概率、影响算；打分标准要团队先统一，矩阵才可比。")
    return 0


def cmd_check(a):
    f, sheet, cols, items, prob, today, high, mid = load(a, require=False)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"风险清单检查：{f.name}（工作表「{sheet}」）　{len(items)} 条　基准日 {today.isoformat()}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    for role, label in (("prob", "概率"), ("impact", "影响")):
        if role not in cols:
            print(f"  ✘ 缺列：{label}（算不出风险值）")
    if "review" not in cols:
        print("  ⚠ 没有「复查日」列：逾期复查查不了，跟踪清单也没法排日期")
    if "status" not in cols:
        print("  ⚠ 没有「状态」列：全部按未处理算")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, nm, rn, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {nm}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话风险值和矩阵都不准")
    print()
    dump(warn, "⚠", "留意：数据缺口和该补的字段")
    print()
    dump(info, "·", "看情况：提醒一下，不算错")

    print(f"\n合计：{len(items)} 条，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 register；不然风险值、等级和矩阵都不可信。")
    else:
        print("✘ 没有；可以跑 register 出登记册、矩阵说明和跟踪清单。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)

    def d(off):
        return today + timedelta(days=int(off))

    rows = [
        ["R01", "进度", "关键设备到货延误，影响安装节点", 3, 5,
         "提前两周锁定交期，加一家备用供应商", "王强", d(10), "应对中", "已下单，供应商承诺按期发货"],
        ["R02", "成本", "钢材价格上涨，超出预算 8%", 4, 3,
         "锁价采购 60% 用量，余量按月补", "李敏", d(30), "未处理", ""],
        ["R03", "质量", "焊接一次合格率只有 88%，低于 95% 目标", 4, 4,
         "", "张伟", d(5), "未处理", ""],
        ["R04", "人力", "关键岗位只有一名熟练工，休假就断档", 2, 5,
         "两个月内带出替补，写进师徒协议", "刘芳", d(45), "应对中", "已定两名培养对象"],
        ["R05", "合规", "环保验收资料不全，可能影响投产", 2, 5,
         "补齐环评和三同时资料，提前约验收", "陈刚", d(-5), "应对中", "资料已交，等排期"],
        ["R06", "安全", "高处作业坠落风险，临边防护不完整", 4, 5,
         "临边加护栏、安全带高挂低用、每日班前交底", "陈刚", d(3), "应对中", "护栏已加装，交底记录齐全"],
        ["R07", "供应商", "关键物料只有一家供应商，断供就没有替代", 3, 4,
         "开发第二家供应商，先做小批量验证", "王强", d(60), "应对中", "已询价三家"],
        ["R08", "技术", "新工艺方案还没通过评审，参数不稳定", 3, 3,
         "组织三次试产，评审通过后再放量", "周涛", d(20), "未处理", ""],
        ["R09", "进度", "雨季施工，户外工序可能停 10 天以上", 5, 2,
         "把户外工序前移，雨天转室内预制", "王强", d(7), "应对中", "已调整排产"],
        ["R10", "质量", "小批量抽检有 5% 返工", 1, 5,
         "加一道首件检验", "张伟", d(90), "未处理", ""],
        ["R11", "合规", "合同付款条款有歧义，可能被拖欠", 1, 3,
         "签补充协议，明确付款节点", "李敏", d(-30), "已关闭", "补充协议已签，条款已明确"],
        ["R12", "成本", "汇率波动影响进口件成本", 2, 2,
         "按季度锁汇", "李敏", d(120), "已关闭", ""],
        ["R03", "进度", "分包单位进度滞后两周，可能拖累总工期", 2, 4,
         "每周对一次进度，滞后就加人", "赵磊", d(14), "应对中", "已要求增派班组"],
        ["R14", "质量", "抽样检测不合格批次未隔离", 6, 5,
         "先隔离再复检，查清流向", "赵磊", d(2), "未处理", ""],
        ["R15", "人力", "新员工培训不足，上岗操作不熟", 1, 2,
         "上岗前做一次实操考核", "刘芳", "下周三", "未处理", ""],
        ["R16", "供应商", "物流中转仓爆仓，发货延迟", 3, 3,
         "改走直发，签时效协议", "王强", d(25), "搁置", ""],
        ["R17", "安全", "临时用电线路私拉乱接", 2, 4,
         "统一布线，每周检查一次", "", d(9), "应对中", "已整改两处"],
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "风险清单.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "风险清单.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "风险清单"
    ws["A1"] = "示例风险清单（编号、描述、日期都是编的，只用来试 check / register）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["编号", "类别", "描述", "概率", "影响", "应对措施", "责任人", "复查日", "状态", "当前应对进展"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(rows, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 8 and isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([8, 10, 42, 7, 7, 40, 10, 11, 9, 32], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"
    wb.save(str(out))

    print(f"已存：{out}")
    print(f"这份示例有 {len(rows)} 条风险，故意留了 6 处问题，用来试 check 能不能找出来：")
    print("  1. R03 编号重复：焊接质量和分包进度都用了 R03")
    print("  2. R14 概率写成 6：超出 1–5，算不出风险值")
    print("  3. R15 复查日写成「下周三」：认不出日期")
    print("  4. R16 状态写成「搁置」：认不出")
    print("  5. R17 责任人空着")
    print("  6. R03 焊接质量：风险值 16（高），但应对措施空着，是应对缺口")
    print("\n其他数据是正常的：R06 概率 4、影响 5，风险值 20，等级高，落在矩阵 4×5 格；"
          "R05 复查日已过、R11 已关闭但还有进展、R01 等有正常跟踪记录。")
    print("\n接着跑：check 风险清单.xlsx　和　register 风险清单.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读风险清单、能写风险登记册 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("Markdown 说明和跟踪清单是手写的，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    # 开发态下 hk_route 是从 ../_common 导入的，按它自己的位置找不到 references/routes.json；
    # 指回本技能目录，打包后这里和 scripts/ 同级，值不变。
    hk.ROOT = Path(__file__).resolve().parent.parent
    p = argparse.ArgumentParser(prog="rr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("register", help="出风险登记册 Excel、风险矩阵说明和跟踪清单")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天），试数据时用")
    c.add_argument("--high", type=int, default=DEFAULT_HIGH, help="风险值多少算高（默认 15）")
    c.add_argument("--mid", type=int, default=DEFAULT_MID, help="风险值多少算中（默认 8）")
    c = s.add_parser("check", help="查风险清单：编号重复、概率影响越界、日期、状态、责任人")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--today", help="按哪天算（默认今天）")
    c = s.add_parser("sample", help="造一份 17 条的示例风险清单，故意留 6 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天算（默认今天）")
    return hk.run(p, {"register": cmd_register, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
