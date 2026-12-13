"""专利年费台账：读专利清单（申请号、专利名称、类型、申请日、授权日、已缴至年度、缴费日），
按中国现行年费标准算每个年度的金额和缴费截止日（申请日对应日，遇无此日按月末），算当前
应缴年度、滞纳金（超期 1 个月内免，1–2 个月 5%，…… 5–6 个月 25%，超过 6 个月终止），
标 60 天内到期、已逾期、建议放弃，出台账 Excel、缴费提醒日历和缴费清单。本机算，不联网。"""
from __future__ import annotations

import argparse
import calendar
import csv
import hashlib
import io
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("年费金额和缴费截止日按中国现行专利收费标准的一般规则算：年费按年度区间取整、"
            "第 1 年随办理登记缴纳、以后各年在上一年度期满前缴纳；滞纳金按超期月数加收。"
            "费用减免、恢复权利、权利终止以国家知识产权局的缴费通知和专利登记簿为准。")

HEAD_FILL = "DCE6F1"
WARN_FILL = "FFF2CC"
BAD_FILL = "FCE4E4"
OK_FILL = "E2EFDA"
GREY_FILL = "F2F2F2"

REMIND_DAYS = 60      # 提前多少天标「即将到期」

KINDS = {
    "invention": "发明",
    "utility": "实用新型",
    "design": "外观设计",
}

# 中国现行年费标准（元/年），按年度区间；改这里就能按新标准算
FEES = {
    "invention": [(1, 3, 900), (4, 6, 1200), (7, 9, 2000), (10, 12, 4000),
                  (13, 15, 6000), (16, 20, 8000)],
    "utility": [(1, 3, 600), (4, 5, 900), (6, 8, 1200), (9, 10, 2000)],
    "design": [(1, 3, 600), (4, 5, 900), (6, 8, 1200), (9, 10, 2000)],
}

# 保护期（年）：发明 20 年；实用新型 10 年；外观设计 2021-06-01 起申请 15 年，之前 10 年
MAX_YEARS = {"invention": 20, "utility": 10, "design": 15}
DESIGN_15_FROM = date(2021, 6, 1)

# 滞纳金：超期月数 → 比例（1 个月内免，超过 6 个月终止）
LATE_RATIO = {1: 0.0, 2: 0.05, 3: 0.10, 4: 0.15, 5: 0.20, 6: 0.25}
LATE_LABEL = {1: "1 个月内（免）", 2: "1–2 个月 5%", 3: "2–3 个月 10%", 4: "3–4 个月 15%",
              5: "4–5 个月 20%", 6: "5–6 个月 25%"}

FIELD_ORDER = ["no", "name", "kind", "apply", "grant", "paid", "paydate", "applicant", "note"]

FIELD_CN = {"no": "申请号", "name": "专利名称", "kind": "类型", "apply": "申请日",
            "grant": "授权日", "paid": "已缴至年度", "paydate": "缴费日",
            "applicant": "申请人", "note": "备注"}

ALIASES = {
    "no": ("申请号", "专利号", "专利申请号", "专利号/申请号", "申请号/专利号", "专利编号"),
    "name": ("专利名称", "发明名称", "名称", "专利名称（发明名称）", "发明创造名称"),
    "kind": ("专利类型", "类型", "类别", "专利类别", "知识产权类型"),
    "apply": ("申请日", "申请日期", "专利申请日", "专利申请日期"),
    "grant": ("授权日", "授权日期", "授权公告日", "公告日", "授权公告日期"),
    "paid": ("已缴至年度", "已缴年度", "缴费年度", "已缴至", "已缴年数", "已缴费年度",
             "已缴至第几年", "年费缴至年度"),
    "paydate": ("缴费日", "最近缴费日", "上次缴费日", "缴费日期", "最近一次缴费日"),
    "applicant": ("申请人", "专利权人", "申请单位", "权利人"),
    "note": ("备注", "说明", "备注说明"),
}

EXCLUDE = ("合计", "小计", "总计", "汇总")
FW = str.maketrans("０１２３４５６７８９．，％／－", "0123456789.,%/-")
EXCEL_EPOCH = datetime(1899, 12, 30)
SERIAL_MIN, SERIAL_MAX = 20000, 80000
KIND_CODE = {"1": "invention", "2": "utility", "3": "design"}


# ---------- 小工具 ----------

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


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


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
        return str(int(v))
    return f"{v:.{nd}f}".rstrip("0").rstrip(".")


def money(x):
    if x is None:
        return "—"
    return f"{round(float(x)):,}"


def fmt_pct(x, nd=0):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def clip(s, n):
    s = str(s or "")
    return s if dw(s) <= n else s[:max(1, n - 1)] + "…"


def fmt_d(d):
    return d.strftime("%Y-%m-%d") if d else "—"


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
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def add_months(d, n):
    y, m = divmod(d.month - 1 + n, 12)
    y += d.year
    m += 1
    return date(y, m, min(d.day, calendar.monthrange(y, m)[1]))


def add_years(d, n):
    y, m = d.year + n, d.month
    return date(y, m, min(d.day, calendar.monthrange(y, m)[1]))


def to_int(v):
    if v is None:
        return None, True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        f = float(v)
        return (int(f), True) if f == int(f) else (None, False)
    s = str(v).strip().translate(FW).replace("年", "").replace("第", "").replace(" ", "")
    if not s:
        return None, True
    if re.fullmatch(r"\d+", s):
        return int(s), True
    return None, False


KIND_LABELS = {
    "invention": ("发明", "发明专利", "发明申请"),
    "utility": ("实用新型", "实用", "小发明"),
    "design": ("外观设计", "外观", "外观专利"),
}


def kind_of(v):
    s = norm(v).replace("专利", "") if norm(v).endswith("专利") else norm(v)
    if not s:
        return None
    for kind, names in KIND_LABELS.items():
        if s in names:
            return kind
    return None


def max_year_of(kind, apply):
    if kind == "design":
        return 15 if apply and apply >= DESIGN_15_FROM else 10
    return MAX_YEARS.get(kind, 0)


def fee_of(kind, year):
    for lo, hi, fee in FEES.get(kind, []):
        if lo <= year <= hi:
            return fee
    return None


def year_no(apply, base):
    n = base.year - apply.year
    if (base.month, base.day) < (apply.month, apply.day):
        n -= 1
    return n + 1


def due_of(apply, grant, year):
    if year <= 1:
        return grant
    return add_years(apply, year - 1) if apply else None


def late_of(due, pay):
    """超期滞纳金：返回 (超期月数, 比例, 是否已过 6 个月)。不超期返回 (0, 0.0, False)。"""
    if due is None or pay is None or pay <= due:
        return 0, 0.0, False
    for m in range(1, 7):
        if pay <= add_months(due, m):
            return m, LATE_RATIO[m], False
    return 7, None, True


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
    for i, r in enumerate(rows[:20]):
        cols = match_headers(r)
        if len(cols) < 3:
            continue
        if "name" not in cols or not ({"apply", "no"} & set(cols)):
            continue
        score = len(cols) * 2 + (2 if "apply" in cols else 0) + (2 if "kind" in cols else 0)
        if best is None or score > best[0]:
            best = (score, i, cols)
    return (best[1], best[2]) if best else None


def no_header_msg(name):
    return (f"{name} 里没认出表头。第一行至少要写「申请号」「专利名称」「专利类型」「申请日」，"
            f"再加上「授权日」「已缴至年度」；没有示例表可以先跑 sample 造一份。")


def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


def parse_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        if any(t in sval(cell(r, cols[k])) for t in EXCLUDE
               for k in ("no", "name") if k in cols):
            continue
        paid_raw = cell(r, cols.get("paid"))
        paid, paid_ok = to_int(paid_raw)
        rec = {
            "row": i + 1,
            "no": sval(cell(r, cols.get("no"))),
            "name": sval(cell(r, cols.get("name"))),
            "kind_raw": sval(cell(r, cols.get("kind"))),
            "apply": parse_date(cell(r, cols.get("apply"))),
            "apply_raw": cell(r, cols.get("apply")),
            "grant": parse_date(cell(r, cols.get("grant"))),
            "grant_raw": cell(r, cols.get("grant")),
            "paid_raw": paid_raw,
            "paid": paid, "paid_ok": paid_ok,
            "paydate": parse_date(cell(r, cols.get("paydate"))),
            "applicant": sval(cell(r, cols.get("applicant"))),
            "note": sval(cell(r, cols.get("note"))),
        }
        rec["kind"] = kind_of(rec["kind_raw"])
        rec["max_year"] = max_year_of(rec["kind"], rec["apply"])
        if not rec["name"]:
            rec["name"] = "（未填名称）"
        out.append(rec)
    return out


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    rows, sheet = read_book(f, getattr(a, "sheet", None))
    hit = detect_header(rows)
    if hit is None:
        raise hk.UserError(no_header_msg(f.name))
    hrow, cols = hit
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表头认出来了，但一件专利也没读到：检查是不是从表头下面就开始空着")
    return f, sheet, cols, recs


def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
        return d
    return date.today()


# ---------- 计算 ----------

def build_years(r, base, keep=None):
    """一个专利的所有年度：金额、起止、截止日、状态、滞纳金"""
    out = []
    if not r["apply"] or not r["max_year"]:
        return out
    for y in range(1, r["max_year"] + 1):
        due = due_of(r["apply"], r["grant"], y)
        fee = fee_of(r["kind"], y)
        late, ratio, term = 0, 0.0, False
        if r["paid"] is not None and y <= r["paid"]:
            status = "已缴"
        elif due is None:
            status = "截止日未知"
        elif due >= base:
            status = "60 天内到期" if (due - base).days <= REMIND_DAYS else "待缴"
        else:
            m, ratio, term = late_of(due, base)
            status = "已终止" if term else "已逾期"
            late = round(fee * ratio) if (ratio and fee) else 0
        if keep and y > keep and status not in ("已缴",):
            status = "建议放弃"
        out.append({
            "year": y, "start": add_years(r["apply"], y - 1),
            "end": add_years(r["apply"], y) - timedelta(days=1),
            "fee": fee, "due": due, "status": status,
            "ratio": ratio if status in ("已逾期", "60 天内到期", "待缴") or late else None,
            "late": late, "total": (fee or 0) + late,
            "days": (due - base).days if due else None,
            "keep_skip": bool(keep and y > keep),
        })
    return out


def last_pay_late(r):
    """上一次缴费（已缴至年度）有没有超期：返回 (月数, 比例, 是否终止, 滞纳金)"""
    if not r["paydate"] or not r["paid"] or r["paid"] < 1:
        return None
    due = due_of(r["apply"], r["grant"], r["paid"])
    if due is None:
        return None
    m, ratio, term = late_of(due, r["paydate"])
    fee = fee_of(r["kind"], r["paid"]) or 0
    return {"months": m, "ratio": ratio, "term": term,
            "late": round(fee * ratio) if (ratio and not term) else None,
            "fee": fee, "due": due}


def enrich(r, base, keep=None):
    r["years"] = build_years(r, base, keep)
    r["cur_year"] = min(year_no(r["apply"], base), r["max_year"]) if r["apply"] else None
    r["end_date"] = (add_years(r["apply"], r["max_year"]) - timedelta(days=1)) \
        if (r["apply"] and r["max_year"]) else None
    nxt = None
    for y in r["years"]:
        if y["status"] not in ("已缴",):
            nxt = y
            break
    r["next"] = nxt
    r["lastpay"] = last_pay_late(r)
    if not r["kind"]:
        r["state"] = "类型认不出"
        r["advice"] = "先把类型改成 发明 / 实用新型 / 外观设计，年费标准和保护期都靠它"
    elif not r["apply"] or not r["max_year"]:
        r["state"] = "数据不全"
        r["advice"] = "申请日空着或认不出，算不了年费"
    elif r["next"] is None:
        r["state"] = "保护期届满"
        r["advice"] = "已缴满保护期，不用再缴"
    else:
        r["state"] = r["next"]["status"]
        y = r["next"]
        if r["state"] == "建议放弃":
            r["advice"] = f"第 {y['year']} 年超过保留年限，建议放弃（不缴，等权利终止）"
        elif r["state"] == "已终止":
            r["advice"] = "已过 6 个月滞纳期，如要维持先查法律状态、办恢复权利"
        elif r["state"] == "已逾期":
            r["advice"] = f"立即补缴 {money(y['total'])} 元（年费 {money(y['fee'])} + 滞纳金 {money(y['late'])}）"
        elif r["state"] == "60 天内到期":
            r["advice"] = f"{y['days']} 天内缴费 {money(y['fee'])} 元"
        elif r["state"] == "待缴":
            r["advice"] = f"按计划缴费，截止 {fmt_d(y['due'])}"
        else:
            r["advice"] = "核对授权日和缴费记录"
    r["remaining"] = max(0, (r["max_year"] or 0) - (r["paid"] or 0))
    return r


def totals(recs):
    t = {"patents": len(recs), "kinds": {}, "due60": 0, "due60_amt": 0, "overdue": 0,
         "overdue_amt": 0, "overdue_late": 0, "dead": 0, "paid_off": 0, "skip": 0,
         "unknown": 0}
    for r in recs:
        t["kinds"][r["kind"]] = t["kinds"].get(r["kind"], 0) + 1
        if r["state"] in ("类型认不出", "数据不全"):
            t["unknown"] += 1
            continue
        n = r["next"]
        if not n:
            t["paid_off"] += 1
            continue
        if n["status"] == "已终止":
            t["dead"] += 1
        elif n["status"] == "已逾期":
            t["overdue"] += 1
            t["overdue_amt"] += n["total"]
            t["overdue_late"] += n["late"]
        elif n["status"] == "60 天内到期":
            t["due60"] += 1
            t["due60_amt"] += n["fee"]
        elif n["status"] == "建议放弃":
            t["skip"] += 1
    return t


def budget(recs, base, span=5):
    years = {}
    lo, hi = base.year - 1, base.year + span
    for r in recs:
        for y in r["years"]:
            if not y["due"] or not (lo <= y["due"].year <= hi):
                continue
            e = years.setdefault(y["due"].year, {"year": y["due"].year, "n": 0,
                                                 "invention": 0, "utility": 0, "design": 0,
                                                 "total": 0, "paid": 0, "todo": 0, "overdue": 0})
            e["n"] += 1
            e[r["kind"]] = e.get(r["kind"], 0) + (y["fee"] or 0)
            e["total"] += y["fee"] or 0
            if y["status"] == "已缴":
                e["paid"] += y["fee"] or 0
            else:
                e["todo"] += y["fee"] or 0
                if y["status"] in ("已逾期", "已终止"):
                    e["overdue"] += y["fee"] or 0
    return [years[k] for k in sorted(years)]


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


def note_row(ws, row, text, span=12):
    from openpyxl.styles import Font
    ws.cell(row, 1, text).font = Font(size=10, color="555555")
    if span > 1:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)


def ratio_text(y):
    """滞纳金比例显示：已逾期但 1 个月内是「免」，其余按百分比"""
    if y is None:
        return "—"
    if y.get("status") == "已逾期" and not y.get("ratio"):
        return "免"
    if y.get("ratio"):
        return fmt_pct(y["ratio"], 0)
    return "—"


def year_note(d, y):
    if y["keep_skip"]:
        return "超过保留年限"
    lp = d.get("lastpay")
    if lp and lp["months"] and y["year"] == d["paid"] and y["status"] == "已缴":
        if lp["term"]:
            return "上次缴费超期已过 6 个月"
        if lp["ratio"]:
            return (f"上次缴费超期 {LATE_LABEL[lp['months']]}，滞纳金 {money(lp['late'])} 元")
        return f"上次缴费超期 {LATE_LABEL[lp['months']]}"
    return ""


def ledger_xlsx(out, src, sheet, recs, base, keep):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()

    def paint(ws, r, ncol, fill):
        for j in range(1, ncol + 1):
            ws.cell(r, j).fill = PatternFill("solid", fgColor=fill)

    # --- 按专利 ---
    ws = wb.active
    ws.title = "按专利"
    title(ws, "专利年费台账·按专利", 21)
    note_row(ws, 2, f"来源：{src.name}（工作表「{sheet}」）　{len(recs)} 件　按 {base.isoformat()} 算　"
                    + (f"保留前 {keep} 年，超过的标建议放弃" if keep else "年费标准见「口径」页"), 21)
    head = ["序号", "申请号", "专利名称", "类型", "申请日", "授权日", "已缴至年度", "当前年度",
            "应缴年度", "年费", "缴费截止日", "剩余天数", "状态", "滞纳金比例", "滞纳金",
            "应缴合计", "保护期至", "剩余年度", "上次缴费日", "上次滞纳金", "建议"]
    sheet_head(ws, head, [5, 17, 26, 8, 11, 11, 9, 8, 8, 8, 11, 8, 9, 9, 8, 9, 11, 8,
                          11, 9, 34], row=4)
    r = 5
    for i, d in enumerate(recs, 1):
        n = d["next"]
        lp = d["lastpay"]
        vals = [i, d["no"], d["name"], d["kind"] and KINDS[d["kind"]] or d["kind_raw"] or "—",
                d["apply"], d["grant"], d["paid"], d["cur_year"],
                n["year"] if n else "—", n["fee"] if n else None,
                n["due"] if n else None, n["days"] if n else None, d["state"],
                ratio_text(n), n["late"] if n else None, n["total"] if n else None,
                d["end_date"], d["remaining"], d["paydate"],
                (lp["late"] if lp and lp["late"] is not None else None), d["advice"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            c.alignment = Alignment(horizontal="left" if j in (3, 21) else "center",
                                    vertical="center", wrap_text=j == 21)
            if j in (5, 6, 11, 17, 19) and isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
            if j in (10, 15, 16, 20):
                c.number_format = "#,##0"
        if d["state"] in ("已终止",):
            paint(ws, r, 21, BAD_FILL)
        elif d["state"] == "已逾期":
            paint(ws, r, 21, WARN_FILL)
        elif d["state"] == "60 天内到期":
            ws.cell(r, 13).fill = PatternFill("solid", fgColor=OK_FILL)
        elif d["state"] in ("保护期届满", "建议放弃", "类型认不出", "数据不全"):
            paint(ws, r, 21, GREY_FILL)
        r += 1
    ws.freeze_panes = "D5"

    # --- 按年度 ---
    ws = wb.create_sheet("按年度")
    title(ws, "专利年费台账·按年度（一件专利的每一年一行）", 13)
    note_row(ws, 2, "年度从申请日起算；第 1 年随办理登记缴纳，以后各年在上一年度期满前缴纳。", 13)
    head = ["申请号", "专利名称", "类型", "年度", "年度起", "年度止", "年费",
            "缴费截止日", "状态", "滞纳金比例", "滞纳金", "实缴合计", "备注"]
    sheet_head(ws, head, [17, 26, 8, 6, 11, 11, 8, 11, 9, 9, 8, 9, 26], row=4)
    r = 5
    for d in recs:
        for y in d["years"]:
            vals = [d["no"], d["name"], d["kind"] and KINDS[d["kind"]] or d["kind_raw"] or "—",
                    y["year"], y["start"], y["end"], y["fee"], y["due"], y["status"],
                    ratio_text(y), y["late"], y["total"],
                    year_note(d, y)]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                c.border = border
                c.alignment = Alignment(horizontal="left" if j in (2, 13) else "center",
                                        vertical="center")
                if j in (5, 6, 8) and isinstance(v, date):
                    c.number_format = "yyyy-mm-dd"
                if j in (7, 11, 12):
                    c.number_format = "#,##0"
            if y["status"] == "已缴":
                paint(ws, r, 13, GREY_FILL)
            elif y["status"] == "已终止":
                paint(ws, r, 13, BAD_FILL)
            elif y["status"] in ("已逾期", "60 天内到期"):
                paint(ws, r, 13, WARN_FILL)
            r += 1
    ws.freeze_panes = "D5"

    # --- 待缴清单 ---
    ws = wb.create_sheet("待缴清单")
    title(ws, "待缴清单（按截止日排，含已逾期）", 11)
    todo = []
    for d in recs:
        if d["next"]:
            todo.append((d, d["next"]))
    todo.sort(key=lambda x: (x[1]["due"] is None, x[1]["due"] or date(2099, 1, 1)))
    head = ["截止日", "申请号", "专利名称", "类型", "年度", "年费", "剩余天数",
            "滞纳金", "应缴合计", "状态", "动作"]
    sheet_head(ws, head, [11, 17, 28, 9, 6, 8, 8, 8, 9, 9, 36], row=4)
    r = 5
    for d, y in todo:
        vals = [y["due"], d["no"], d["name"], d["kind"] and KINDS[d["kind"]] or d["kind_raw"] or "—",
                y["year"], y["fee"], y["days"], y["late"], y["total"], y["status"], d["advice"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            c.alignment = Alignment(horizontal="left" if j in (3, 11) else "center",
                                    vertical="center", wrap_text=j == 11)
            if j == 1 and isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
            if j in (6, 8, 9):
                c.number_format = "#,##0"
        if y["status"] == "已终止":
            paint(ws, r, 11, BAD_FILL)
        elif y["status"] in ("已逾期", "60 天内到期"):
            paint(ws, r, 11, WARN_FILL)
        r += 1
    if not todo:
        ws.cell(5, 1, "没有待缴的年费（都已缴到保护期届满）")
    ws.freeze_panes = "A5"

    # --- 年度预算 ---
    ws = wb.create_sheet("年度预算")
    title(ws, "年度预算（按缴费截止日所在年份汇总）", 9)
    note_row(ws, 2, f"只列 {base.year - 1}–{base.year + 5} 年；更长年度见「按年度」页。"
                    "金额口径是应缴年费，不含滞纳金和代理费。", 9)
    head = ["年份", "年费笔数", "发明专利", "实用新型", "外观设计", "合计",
            "其中已缴", "其中待缴", "其中逾期"]
    sheet_head(ws, head, [9, 10, 11, 11, 11, 11, 10, 10, 10], row=4)
    r = 5
    bud = budget(recs, base)
    for e in bud:
        vals = [e["year"], e["n"], e.get("invention", 0), e.get("utility", 0),
                e.get("design", 0), e["total"], e["paid"], e["todo"], e["overdue"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            c.alignment = Alignment(horizontal="center")
            if j >= 3:
                c.number_format = "#,##0"
        r += 1
    for j, v in enumerate(["合计", sum(e["n"] for e in bud), sum(e.get("invention", 0) for e in bud),
                           sum(e.get("utility", 0) for e in bud), sum(e.get("design", 0) for e in bud),
                           sum(e["total"] for e in bud), sum(e["paid"] for e in bud),
                           sum(e["todo"] for e in bud), sum(e["overdue"] for e in bud)], 1):
        c = ws.cell(r, j, v)
        c.font = Font(bold=True)
        c.border = border
        if j >= 3:
            c.number_format = "#,##0"
    ws.freeze_panes = "A5"

    # --- 口径 ---
    ws = wb.create_sheet("口径")
    title(ws, "年费标准、滞纳金和口径", 4)
    lines = [
        ("一、年费标准（元/年）", ""),
        ("发明专利", "1–3 年 900；4–6 年 1200；7–9 年 2000；10–12 年 4000；13–15 年 6000；16–20 年 8000"),
        ("实用新型", "1–3 年 600；4–5 年 900；6–8 年 1200；9–10 年 2000"),
        ("外观设计", "1–3 年 600；4–5 年 900；6–8 年 1200；9–10 年 2000"),
        ("", ""),
        ("二、缴费期限", "第 1 年年费在办理登记手续时缴纳；以后各年在上一年度期满前缴纳，"
                         "截止日是申请日的对应日，遇 2 月 29 日等无此日的按当月月末。"),
        ("三、滞纳金", "超期 1 个月内免；1–2 个月 5%；2–3 个月 10%；3–4 个月 15%；"
                       "4–5 个月 20%；5–6 个月 25%；超过 6 个月专利权终止。"
                       "滞纳金 = 当年全额年费 × 比例。"),
        ("四、保护期", "发明 20 年；实用新型 10 年；外观设计 2021-06-01 起申请 15 年，之前 10 年；"
                       "均自申请日起算。"),
        ("五、口径", DISCLAIM),
    ]
    r = 3
    for a, b in lines:
        ws.cell(r, 1, a).font = Font(bold=True)
        ws.cell(r, 2, b)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        ws.cell(r, 2).alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 30 if b else 18
        r += 1
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 40
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 20

    wb.save(str(out))


# ---------- 日历 ----------

def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def ics_fold(line):
    """按 75 字节折行（UTF-8 一个汉字 3 字节），续行以一个空格开头"""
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


def ics_uid(no, year):
    raw = f"fee|{no}|{year}"
    return hashlib.md5(raw.encode("utf-8")).hexdigest()[:24] + "@hopkit"


def build_events(recs, base):
    """一件专利只提醒当前应缴的那一年：后面年度要以当年缴上为前提，不提前占日历。"""
    ev = []
    for d in recs:
        y = d["next"]
        if not y or y["due"] is None or y["status"] in ("已缴", "已终止", "建议放弃", "保护期届满"):
            continue
        left = (y["due"] - base).days
        if left >= 0:
            if left > 365:
                continue
            rd = max(y["due"] - timedelta(days=REMIND_DAYS), base)
            ev.append({
                "kind": "年费提醒", "rec": d, "year": y["year"], "date": rd,
                "summary": (f"专利年费到期提醒：{clip(d['name'], 22)} 第 {y['year']} 年 "
                            f"{money(y['fee'])} 元，还剩 {left} 天"),
                "desc": (f"申请号 {d['no']}｜{KINDS.get(d['kind'], d['kind_raw'])}｜"
                         f"第 {y['year']} 年 {money(y['fee'])} 元，截止 {fmt_d(y['due'])}。"),
            })
        elif y["status"] == "已逾期":
            ev.append({
                "kind": "年费逾期", "rec": d, "year": y["year"], "date": base,
                "summary": (f"专利年费已逾期：{clip(d['name'], 22)} 第 {y['year']} 年 "
                            f"欠 {money(y['total'])} 元"),
                "desc": (f"申请号 {d['no']}｜截止 {fmt_d(y['due'])}，已超期 {-left} 天，"
                         f"滞纳金 {fmt_pct(y['ratio'], 0)}（{money(y['late'])} 元）。"
                         f"超过 6 个月未缴，专利权终止。"),
            })
    ev.sort(key=lambda x: (x["date"], x["kind"], x["rec"]["no"], x["year"]))
    return ev


def write_ics(out, events):
    stamp = datetime.now().strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Hopkit//专利年费台账 缴费提醒//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:专利年费提醒"]
    for ev in events:
        d = ev["date"]
        lines += [
            "BEGIN:VEVENT",
            f"UID:{ics_uid(ev['rec']['no'], ev['year'])}",
            f"DTSTAMP:{stamp}",
            f"DTSTART;VALUE=DATE:{d.strftime('%Y%m%d')}",
            f"DTEND;VALUE=DATE:{(d + timedelta(days=1)).strftime('%Y%m%d')}",
            f"SUMMARY:{ics_esc(ev['summary'])}",
            f"DESCRIPTION:{ics_esc(ev['desc'])}",
            f"CATEGORIES:{ics_esc(ev['kind'])}",
            "TRANSP:TRANSPARENT",
            "BEGIN:VALARM",
            "ACTION:DISPLAY",
            "TRIGGER:PT9H",
            f"DESCRIPTION:{ics_esc(ev['summary'])}",
            "END:VALARM",
            "END:VEVENT",
        ]
    lines.append("END:VCALENDAR")
    out.write_bytes(("\r\n".join(ics_fold(x) for x in lines) + "\r\n").encode("utf-8"))


# ---------- Markdown ----------

def pay_md(path, src, sheet, recs, base, keep, t):
    L = [f"# 专利年费缴费清单：{src.name}", ""]
    L.append(f"- 来源：{src.name}（工作表「{sheet}」），按 {base.isoformat()} 算")
    L.append(f"- 在册 {t['patents']} 件：发明 {t['kinds'].get('invention', 0)}、"
             f"实用新型 {t['kinds'].get('utility', 0)}、外观设计 {t['kinds'].get('design', 0)}"
             + (f"、类型认不出 {t['kinds'].get(None, 0)}" if t["kinds"].get(None) else ""))
    L.append(f"- 60 天内到期 {t['due60']} 件，年费 {money(t['due60_amt'])} 元")
    L.append(f"- 已逾期 {t['overdue']} 件，应缴 {money(t['overdue_amt'])} 元"
             f"（其中滞纳金 {money(t['overdue_late'])} 元）")
    L.append(f"- 已过 6 个月滞纳期 {t['dead']} 件（专利权可能已终止）")
    if t["unknown"]:
        L.append(f"- 类型或申请日有问题、算不了的 {t['unknown']} 件（先跑 check 改数据）")
    if keep:
        L.append(f"- 按保留前 {keep} 年算，建议放弃 {t['skip']} 件")
    L.append("")

    todo = [(d, d["next"]) for d in recs if d["next"]]
    todo.sort(key=lambda x: (x[1]["due"] is None, x[1]["due"] or date(2099, 1, 1)))

    L += ["## 一、60 天内到期", "", "| 截止日 | 剩余 | 申请号 | 专利名称 | 年度 | 年费 | 动作 |",
          "|---|---|---|---|---|---|---|"]
    rows = [(d, y) for d, y in todo if y["status"] == "60 天内到期"]
    for d, y in rows:
        L.append(f"| {fmt_d(y['due'])} | {y['days']} 天 | {d['no']} | {d['name']} | "
                 f"{y['year']} | {money(y['fee'])} | {d['advice']} |")
    if not rows:
        L.append("| — | — | 没有 60 天内到期的年费 | | | | |")
    L.append("")

    L += ["## 二、已逾期（含滞纳金）", "",
          "| 截止日 | 超期 | 申请号 | 专利名称 | 年度 | 年费 | 滞纳金 | 合计 | 比例 |",
          "|---|---|---|---|---|---|---|---|---|"]
    rows = [(d, y) for d, y in todo if y["status"] == "已逾期"]
    for d, y in rows:
        L.append(f"| {fmt_d(y['due'])} | {-y['days']} 天 | {d['no']} | {d['name']} | {y['year']} | "
                 f"{money(y['fee'])} | {money(y['late'])} | {money(y['total'])} | "
                 f"{'免' if not y['ratio'] else fmt_pct(y['ratio'], 0)} |")
    if not rows:
        L.append("| — | — | 没有已逾期的 | | | | | | |")
    L.append("")

    L += ["## 三、已过 6 个月滞纳期（专利权可能已终止）", "",
          "| 截止日 | 申请号 | 专利名称 | 年度 | 年费 | 动作 |", "|---|---|---|---|---|---|"]
    rows = [(d, y) for d, y in todo if y["status"] == "已终止"]
    for d, y in rows:
        L.append(f"| {fmt_d(y['due'])} | {d['no']} | {d['name']} | {y['year']} | "
                 f"{money(y['fee'])} | 先查法律状态，需要维持的办恢复权利 |")
    if not rows:
        L.append("| — | 没有 | | | | |")
    L.append("")

    if keep:
        L += [f"## 四、建议放弃（超过保留 {keep} 年）", "", "| 申请号 | 专利名称 | 应缴年度 | 年费 |",
              "|---|---|---|---|"]
        for d in recs:
            if d["next"] and d["next"]["status"] == "建议放弃":
                L.append(f"| {d['no']} | {d['name']} | {d['next']['year']} | "
                         f"{money(d['next']['fee'])} |")
        L.append("")
        sec = "五"
    else:
        sec = "四"

    L += [f"## {sec}、年度预算", "", "| 年份 | 笔数 | 发明 | 实用新型 | 外观设计 | 合计 | 待缴 | 逾期 |",
          "|---|---|---|---|---|---|---|---|"]
    for e in budget(recs, base):
        L.append(f"| {e['year']} | {e['n']} | {money(e.get('invention', 0))} | "
                 f"{money(e.get('utility', 0))} | {money(e.get('design', 0))} | "
                 f"{money(e['total'])} | {money(e['todo'])} | {money(e['overdue'])} |")
    L.append("")

    L += ["## 口径", "",
          f"- {DISCLAIM}",
          "- 缴费截止日：第 1 年随办理登记缴纳（表里按授权日算）；第 N 年（N≥2）截止日是"
          "申请日加 N−1 年，遇 2 月 29 日等无此日按当月月末。",
          "- 滞纳金按超期月数：超期 1 个月内免、1–2 个月 5%、2–3 个月 10%、3–4 个月 15%、"
          "4–5 个月 20%、5–6 个月 25%，超过 6 个月专利权终止；比例乘当年全额年费。",
          "- 年费金额按年度区间取整（如发明第 4–6 年都是 1200），不按天折算。",
          "- 费用减免（如小微企业、个人）没有算；有减免的按实际应缴金额核对。",
          ""]
    path.write_text("\n".join(L), encoding="utf-8")


# ---------- 命令 ----------

def cmd_ledger(a):
    f, sheet, cols, recs = load(a)
    lack = [k for k in ("no", "kind", "apply", "paid") if k not in cols]
    if lack:
        raise hk.UserError(
            "缺列：" + "、".join(FIELD_CN[k] for k in lack)
            + "。年费金额、缴费截止日和当前应缴年度都靠这几列，先在表里补上；"
            "表头怎么写可以先跑 sample 看示例清单，或者跑 check 看还缺什么。")
    base = base_date(a)
    keep = a.keep_years
    if keep is not None and keep <= 0:
        raise hk.UserError("--keep-years 要大于 0，例如 --keep-years 10")
    recs = [enrich(r, base, keep) for r in recs]
    t = totals(recs)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "专利年费台账.xlsx")
    ics = hk.new_path(out_dir / "年费提醒.ics")
    md = hk.new_path(out_dir / "缴费清单.md")
    ledger_xlsx(xls, f, sheet, recs, base, keep)
    events = build_events(recs, base)
    write_ics(ics, events)
    pay_md(md, f, sheet, recs, base, keep, t)

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(recs)} 件　按 {base.isoformat()} 算"
          + (f"　保留前 {keep} 年" if keep else ""))
    print("认出 " + str(len(cols)) + " 列：" + "、".join(FIELD_CN[k] for k in FIELD_ORDER if k in cols))
    todo = [(d, d["next"]) for d in recs if d["next"]]
    todo.sort(key=lambda x: (x[1]["due"] is None, x[1]["due"] or date(2099, 1, 1)))
    rows = []
    for d, y in todo[:10]:
        rows.append([clip(d["no"], 15), clip(d["name"], 20),
                     d["kind"] and KINDS[d["kind"]] or clip(d["kind_raw"], 6),
                     y["year"], num(y["fee"]), fmt_d(y["due"]),
                     y["days"] if y["days"] is not None else "—",
                     num(y["total"]), y["status"][:6]])
    if rows:
        print()
        print_table(["申请号", "专利名称", "类型", "年度", "年费", "截止日", "剩余", "合计", "状态"], rows)
        if len(todo) > 10:
            print(f"  …另有 {len(todo) - 10} 件待缴，见台账和缴费清单")
    print()
    print(f"60 天内到期 {t['due60']} 件 {money(t['due60_amt'])} 元；"
          f"已逾期 {t['overdue']} 件 {money(t['overdue_amt'])} 元（滞纳金 {money(t['overdue_late'])}）；"
          f"已过 6 个月 {t['dead']} 件；保护期届满 {t['paid_off']} 件"
          + (f"；类型/日期有问题 {t['unknown']} 件" if t["unknown"] else "")
          + (f"；建议放弃 {t['skip']} 件" if keep else ""))
    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：按专利、按年度、待缴清单、年度预算、口径")
    print(f"  {ics}")
    print(f"    {len(events)} 条日历：到期前 {REMIND_DAYS} 天提醒，已逾期的落在今天")
    print(f"  {md}")
    print("    待缴、逾期、终止、预算和口径，可直接发给财务或代理所")
    print("\n金额是年费标准价，不含滞纳金以外的费用；有费减的按实际应缴核对。")
    return 0


def cmd_check(a):
    f, sheet, cols, recs = load(a)
    base = base_date(a)
    issues = []

    def add(lv, where, what, fix):
        issues.append((lv, where, what, fix))

    for r in recs:
        where = f"第 {r['row']} 行 · {clip(r['name'], 18)}" + (f"（{r['no']}）" if r["no"] else "")
        if not r["no"]:
            add("✘", where, "申请号空着", "填上申请号或专利号，例如 202010123456.7")
        elif not no_format_ok(r["no"]):
            add("✘", where, f"申请号「{clip(r['no'], 18)}」格式认不出",
                "中国专利申请号是 8 位或 12 位数字加 1 位校验位，例如 99123456.7、202010123456.7；"
                "带 ZL 前缀、空格、点都能认，但位数和字母要改对")
        elif no_type_code(r["no"]) and r["kind"]:
            code = no_type_code(r["no"])
            want = KIND_CODE.get(code)
            if want and want != r["kind"]:
                add("⚠", where, f"申请号第 5 位是 {code}（{KINDS[want]}），类型写的是"
                                f"「{clip(r['kind_raw'], 8)}」",
                    "核对类型；类型决定年费标准和保护期，写错年费就全错了")
        if not r["kind"]:
            add("✘", where, f"专利类型写的是「{clip(r['kind_raw'], 10)}」，认不出",
                "只认 发明 / 实用新型 / 外观设计（外观、实用也能认）")
        if r["apply"] is None:
            add("✘", where, "申请日空着或认不出", "填申请日，写成 2020-03-15；年费和截止日都靠它算")
        if r["grant"] is None:
            add("⚠", where, "授权日空着", "填授权公告日；第 1 年年费的截止日按它算")
        if r["apply"] and r["grant"] and r["apply"] > r["grant"]:
            add("✘", where, f"申请日 {fmt_d(r['apply'])} 晚于授权日 {fmt_d(r['grant'])}",
                "两个日期写反了；申请日一定早于授权日")
        if r["apply"] and r["apply"] > base:
            add("⚠", where, f"申请日 {fmt_d(r['apply'])} 在今天之后", "未来申请日，核对是不是写错了年份")
        if r["paid"] is None and not r["paid_ok"]:
            add("✘", where, f"已缴至年度写的是「{clip(sval(r['paid_raw']), 10)}」",
                "填整数年度，例如 3；一次都没缴的填 0")
        elif r["paid"] is not None:
            if r["paid"] < 0:
                add("✘", where, f"已缴至年度是 {r['paid']}", "不能是负数；没缴过填 0")
            elif r["max_year"] and r["paid"] > r["max_year"]:
                add("✘", where, f"已缴至第 {r['paid']} 年，超过"
                                f"{KINDS.get(r['kind'], '该类型')}的最大年度 {r['max_year']}",
                    f"改成不超过 {r['max_year']}；缴到第 {r['max_year']} 年就是保护期届满了")
            elif r["apply"] and r["max_year"] and r["paid"] < min(year_no(r["apply"], base),
                                                                r["max_year"]) - 1:
                cur = min(year_no(r["apply"], base), r["max_year"])
                gap = cur - r["paid"] - 1
                add("⚠", where, f"已缴至第 {r['paid']} 年，当前已到第 {cur} 年，"
                                f"中间 {gap} 年没缴",
                    "先查专利法律状态：超过 6 个月没缴的，专利权可能已终止，要办恢复权利")
        if r["paydate"] and r["paid"] and r["apply"]:
            due = due_of(r["apply"], r["grant"], r["paid"])
            if due and r["paydate"] < due:
                add("⚠", where, f"缴费日 {fmt_d(r['paydate'])} 早于第 {r['paid']} 年的截止日 "
                                f"{fmt_d(due)}", "核对缴费日是不是上一次的；不影响年费计算")
        if r["paydate"] and r["grant"] and r["paydate"] < r["grant"]:
            add("⚠", where, f"缴费日 {fmt_d(r['paydate'])} 早于授权日 {fmt_d(r['grant'])}",
                "第一次缴费一般在授权后，核对日期")
    bad = [x for x in issues if x[0] == "✘"]
    warn = [x for x in issues if x[0] == "⚠"]
    print(f"专利数据检查：{f.name}（工作表「{sheet}」）　{len(recs)} 件　按 {base.isoformat()} 算")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(FIELD_CN[k] for k in FIELD_ORDER if k in cols))
    for role in ("no", "name", "kind", "apply"):
        if role not in cols:
            print(f"  ✘ 缺列：{FIELD_CN[role]}")
    if "paid" not in cols:
        print("  ⚠ 缺列：已缴至年度（没有它算不出当前应缴年度）")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, where, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {where}　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话年费金额、截止日和状态都会算错")
    if warn:
        print()
        dump(warn, "⚠", "留意：不影响单年金额，但影响专利是否还有效")
    print(f"\n合计：{len(recs)} 件，✘ {len(bad)} 条，⚠ {len(warn)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 ledger；不然台账里的截止日和滞纳金都不可信。")
    else:
        print("✘ 没有；可以跑 ledger 出台账、提醒日历和缴费清单。")
    return 0


def no_digits(s):
    t = str(s or "").upper().replace(" ", "").replace("　", "")
    t = t.replace("ZL", "").replace("CN", "")
    return t.replace(".", "").replace("．", "")


def no_format_ok(s):
    return bool(re.fullmatch(r"(?:\d{8}|\d{12})[\dX]", no_digits(s)))


def no_type_code(s):
    t = no_digits(s)
    if len(t) == 13 and t[:4].isdigit():
        return t[4]
    return None


# ---------- 示例 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    base = base_date(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()

    # 第 4 年截止日在 25 天后的发明专利
    apply2 = add_years(base, -3) + timedelta(days=25)
    # 外观第 7 年缴费日 = 截止日后 2 个月（滞纳金 5%）
    apply8 = date(2019, 11, 11)
    paid8 = 7
    due8 = add_years(apply8, paid8 - 1)
    pay8 = add_months(due8, 2)

    rows = [
        ["202010123456.7", "一种高强度铝合金支架的成形方法", "发明",
         date(2020, 3, 15), date(2021, 8, 10), 3, None, "核对用：第 4 年 1200，截止 2023-03-15"],
        ["202311987654.3", "一种低功耗传感器供电电路", "发明专利",
         apply2, date(2025, 6, 18), 3, None, "第 4 年截止日在 25 天后"],
        ["202110456789.1", "一种注塑模具冷却水路结构", "发明",
         date(2021, 9, 10), date(2023, 5, 20), 5, None, "已逾期 3 个月左右"],
        ["201510234567.8", "一种工业机器人关节减速器", "发明",
         date(2015, 5, 5), date(2018, 1, 20), 12, None, "第 13 年 6000"],
        ["200810345678.9", "一种高精度数控机床主轴", "发明",
         date(2008, 6, 1), date(2011, 3, 10), 18, None, "第 19 年 8000"],
        ["202220456789.0", "一种可折叠物流周转箱", "实用新型",
         date(2022, 4, 8), date(2022, 10, 15), 5, None, "第 6 年 1200"],
        ["201620789012.4", "一种带自锁的电缆桥架", "实用新型",
         date(2016, 8, 20), date(2016, 12, 28), 10, None, "缴满 10 年，保护期届满"],
        ["201930567890.2", "包装盒（食品级）", "外观设计",
         apply8, date(2020, 3, 5), paid8, pay8, "上次缴费超期 2 个月，滞纳金 5%"],
        ["202430123456.6", "蓝牙耳机充电仓", "外观",
         date(2024, 2, 29), date(2024, 6, 20), 2, None, "2 月 29 日申请，截止日按月末算"],
        ["201910678901.5", "一种锂电池极片涂布装置", "发明",
         date(2019, 7, 22), date(2021, 11, 30), 7, None, "已逾期 4–5 个月，滞纳金 20%"],
        ["202420111222.3", "一种新型农机刀片", "实用新型",
         date(2024, 5, 20), date(2024, 3, 1), 12, None,
         "示例问题：授权早于申请、已缴 12 年超过 10 年"],
        ["202030333444.5", "一种陶瓷花盆", "发明创造",
         date(2023, 6, 1), date(2024, 1, 10), 2, None, "示例问题：类型认不出"],
        ["2021-1234", "一种装配测试夹具", "实用新型",
         date(2021, 3, 10), date(2021, 9, 1), 2, None, "示例问题：申请号格式不对"],
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "专利清单"
    ws["A1"] = "示例专利清单（申请号、名称、日期都是编的，只用来试 check / ledger）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["申请号", "专利名称", "专利类型", "申请日", "授权日", "已缴至年度", "缴费日", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    for i, row in enumerate(rows, 3):
        for j, v in enumerate(row[:7], 1):
            c = ws.cell(i, j, v)
            if j in (4, 5, 7) and isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
            if j == 6:
                c.number_format = "0"
        ws.cell(i, 8, row[7])
    for j, w in enumerate([17, 30, 11, 12, 12, 11, 12, 42], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"
    xlsx = hk.new_path(out_dir / "专利清单.xlsx")
    wb.save(str(xlsx))

    print(f"已存：{xlsx}（{len(rows)} 件）")
    print(f"基准日 {base.isoformat()}，清单里故意留了 6 处问题（前 4 处 check 会报错，"
          "第 5、6 处看 check 的提醒和 ledger 的滞纳金）：")
    print("  1. 一种新型农机刀片：申请日 2024-05-20 晚于授权日 2024-03-01")
    print("  2. 同一件：实用新型已缴至第 12 年，超过最大年度 10")
    print("  3. 一种陶瓷花盆：类型写成「发明创造」，认不出")
    print("  4. 一种装配测试夹具：申请号「2021-1234」格式不对")
    print("  5. 一种高强度铝合金支架：已缴至第 3 年，第 4 年早过 6 个月滞纳期（会标已终止）")
    print("  6. 包装盒：上次缴费日比截止日晚 2 个月，滞纳金按 5% 算")
    print("\n其他是正常数据：有 25 天后到期的、逾期 3 个月和 4–5 个月的、缴满保护期的。")
    print("\n核对用：2020-03-15 申请的发明专利、已缴至第 3 年 → 第 4 年年费 1200，"
          "截止日 2023-03-15。")
    print("\n接着跑：check 专利清单.xlsx　→　ledger 专利清单.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can_write = "能读专利清单、能写年费台账"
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
    print("年费标准和滞纳金规则是内置的，不联网、不用 Key、不上传专利数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="pf.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("ledger", help="出年费台账 Excel、提醒日历和缴费清单")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天），试数据时用")
    c.add_argument("--keep-years", type=int, help="只保留前 N 年，超过的标建议放弃")

    c = s.add_parser("check", help="查申请号、类型、日期倒挂、已缴年度")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--today", help="按哪天算（默认今天）")

    c = s.add_parser("sample", help="造一份 13 件专利的示例清单，故意留 6 处问题")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天）")

    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
