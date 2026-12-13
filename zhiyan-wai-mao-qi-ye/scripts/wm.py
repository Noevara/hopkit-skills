"""外贸企业财税自查：读出口台账（报关单号、出口日期、FOB 金额、币种、汇率、退税率、
进项发票金额、已申报退税、收汇金额、收汇日期、申报日期），
按购进法（进项 × 退税率）或 FOB 法（FOB × 汇率 × 退税率）算应退税额，
算收汇比例、收汇缺口，查报关单号重复、出口日期晚于当前月、申报日期缺失、
退税率越界、进项发票缺失、已申报退税超应退、汇率缺失或为 0、金额为负、收汇不足。
出退税核对表、收汇核对、风险清单三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import calendar
import csv
import io
import re
import sys
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("外贸自查只按出口台账里的数字算：购进法应退 = 进项发票金额 × 退税率，"
            "FOB 法应退 = FOB 金额 × 汇率 × 退税率；不含免抵调库、进料加工和跨期调整，"
            "实际退税以税务机关审核结果为准。")

METHOD_NAME = {"purchase": "购进法（进项×退税率）", "fob": "FOB 法（FOB×汇率×退税率）"}
COLLECT_RATIO = Decimal("80")     # 收汇比例下限，%
REBATE_MAX = Decimal("13")        # 退税率上限，%

# ---------- 表头 ----------

EXP_ALIASES = {
    "no": ("报关单号", "报关单编号", "报关单", "报关编号", "出口报关单号", "单据号", "报关单号码"),
    "date": ("出口日期", "报关日期", "出口时间", "结关日期", "离境日期", "出口年月", "出运日期"),
    "fob": ("FOB金额", "FOB", "FOB价", "离岸价", "离岸金额", "出口金额", "成交金额", "外汇金额",
            "FOB金额（美元）", "出口额"),
    "cur": ("币种", "货币", "外币币种", "结算币种", "币别", "外汇币种"),
    "rate": ("汇率", "外汇汇率", "折算汇率", "汇率（人民币）", "记账汇率", "外币汇率", "美元汇率"),
    "rebate": ("退税率", "退税率%", "退税率（%）", "出口退税率", "退税比例", "退税率％"),
    "input_inv": ("进项发票金额", "进项金额", "采购发票金额", "增值税专用发票金额", "进项",
                  "进货金额", "购进金额", "进项发票"),
    "declared": ("已申报退税", "已退税额", "已申报退税额", "已退税", "已申报", "已办理退税",
                 "已退金额", "申报退税额"),
    "collected": ("收汇金额", "已收汇", "收汇", "外汇收款", "收款金额", "已收货款", "回款金额"),
    "colldate": ("收汇日期", "收款日期", "结汇日期", "回款日期", "到账日期"),
    "declare_date": ("申报日期", "退税申报日期", "申报时间", "退税申报时间", "申报月份"),
}
EXP_ORDER = ["no", "date", "fob", "cur", "rate", "rebate", "input_inv", "declared",
             "collected", "colldate", "declare_date"]
EXP_NAME = {"no": "报关单号", "date": "出口日期", "fob": "FOB 金额", "cur": "币种", "rate": "汇率",
            "rebate": "退税率", "input_inv": "进项发票金额", "declared": "已申报退税",
            "collected": "收汇金额", "colldate": "收汇日期", "declare_date": "申报日期"}
MONEY_ROLES = ["fob", "rate", "input_inv", "declared", "collected"]

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})(?:\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?)?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
NUM_RE = re.compile(r"^(?P<sign>[+-]?)(?P<num>\d+(?:\.\d+)?|\d*\.\d+)(?P<wan>万)?$")
EXCEL_EPOCH = date(1899, 12, 30)


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases, order):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        als = [norm(a) for a in aliases[role]]
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in als:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(order):
        if role in found:
            continue
        als = [norm(a) for a in aliases[role]]
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            hit = [a for a in als if a and a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def score_exp(cols):
    if "no" not in cols or "fob" not in cols:
        return -1
    if not any(k in cols for k in ("rate", "rebate", "input_inv", "collected")):
        return -1
    return len(cols) + (2 if "rate" in cols else 0) + (2 if "rebate" in cols else 0) \
        + (2 if "collected" in cols else 0)


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, EXP_ALIASES, EXP_ORDER)
        sc = score_exp(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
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


# ---------- 数字、日期、退税率 ----------

def parse_money(v):
    """金额：带千分位、带元/¥、带万都认；括号表示负数。认不出返回 (None, True)。"""
    if v is None or isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        return Decimal(str(v)), False
    s = str(v).strip().replace("，", ",").replace("￥", "").replace("¥", "") \
        .replace("元", "").replace(",", "").replace(" ", "").replace("　", "")
    if not s:
        return None, False
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]
    m = NUM_RE.match(s)
    if not m:
        return None, True
    x = Decimal(m.group("num"))
    if m.group("wan"):
        x *= 10000
    if neg or m.group("sign") == "-":
        x = -x
    return x, False


def parse_percent(v):
    """退税率：13、13%、13.0、0.13 都认成 13（百分数）。"""
    if v is None or isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        x = Decimal(str(v))
    else:
        s = str(v).strip().replace("％", "%").replace("%", "").replace(" ", "")
        if not s:
            return None, False
        try:
            x = Decimal(s)
        except InvalidOperation:
            return None, True
    if Decimal("0") < x < Decimal("1"):
        x *= 100
    return x, False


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
            y, mo = int(m.group("y4")), int(m.group("m4"))
            if m.group("d4"):
                return date(y, mo, int(m.group("d4")))
            return date(y, mo, 1)          # 只写了年月，按当月 1 日
        return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None


def month_end(d):
    return date(d.year, d.month, calendar.monthrange(d.year, d.month)[1])


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def pct(x, nd=2):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def ratio(a, b):
    if a is None or b is None or b == 0:
        return None
    return a / b


def fmt_d(d):
    return "" if d is None else d.isoformat()


# ---------- 读表 ----------

def parse_records(rows, hrow, cols):
    out = []
    has_declare = "declare_date" in cols
    for i, r in enumerate(rows[hrow + 1:], hrow + 2):     # Excel 行号
        if not any(str(c).strip() for c in r if c is not None):
            continue

        def g(role):
            j = cols.get(role)
            return r[j] if j is not None and j < len(r) else None

        e = {"row": i, "no": str(g("no") or "").strip(), "cur": str(g("cur") or "").strip(),
             "date": parse_date(g("date")), "colldate": parse_date(g("colldate")),
             "declare_date": parse_date(g("declare_date")),
             "declare_raw": g("declare_date"), "has_declare": has_declare, "bad": []}
        for role in MONEY_ROLES:
            if role == "rebate":
                continue
            x, bad = parse_money(g(role))
            e[role] = x
            if bad:
                e["bad"].append((role, str(g(role)).strip()))
        rb, bad = parse_percent(g("rebate"))
        e["rebate"] = rb
        if bad:
            e["bad"].append(("rebate", str(g("rebate")).strip()))
        out.append(e)
    return out


# ---------- 算账与检查 ----------

def analyze(items, params):
    method = params.get("method", "purchase")
    min_ratio = params.get("collect_ratio") or COLLECT_RATIO
    today = params.get("today") or date.today()
    has_declare = params.get("has_declare", False)

    problems = []

    def add(lv, row, who, what, fix):
        problems.append({"lv": lv, "row": row, "who": who, "what": what, "fix": fix})

    rows = []
    seen = {}
    for e in items:
        who = e["no"] or "（未填报关单号）"
        for role, raw in e["bad"]:
            label = EXP_NAME[role] if role in EXP_NAME else "金额"
            add("✘", e["row"], who, f"{label}「{raw}」不是数字，这一行没法算",
                "删掉单位、空格和多余字符，只写数字")

        fob_cny = None
        if e["fob"] is not None and e["rate"] is not None and e["rate"] > 0:
            fob_cny = q(e["fob"] * e["rate"])
        due = None
        if method == "purchase":
            if e["input_inv"] is not None and e["input_inv"] >= 0 and e["rebate"] is not None:
                due = q(e["input_inv"] * e["rebate"] / 100)
        else:
            if fob_cny is not None and fob_cny >= 0 and e["rebate"] is not None:
                due = q(fob_cny * e["rebate"] / 100)
        declared = e["declared"] or Decimal("0")
        gap = (due - declared) if due is not None else None
        collect_ratio = ratio(e["collected"], fob_cny) if (fob_cny or 0) > 0 else None
        collect_gap = ((fob_cny - (e["collected"] or Decimal("0")))
                       if fob_cny is not None and fob_cny > 0 else None)

        e["fob_cny"] = fob_cny
        e["due"] = due
        e["declared"] = declared
        e["gap"] = gap
        e["collect_ratio"] = collect_ratio
        e["collect_gap"] = collect_gap
        if due is None:
            e["status"] = "算不出"
        elif gap > Decimal("0.01"):
            e["status"] = "待退"
        elif gap < Decimal("-0.01"):
            e["status"] = "已退超应退"
        else:
            e["status"] = "已退平"
        if collect_ratio is None:
            e["collect_status"] = "算不出"
        elif collect_ratio < min_ratio / 100:
            e["collect_status"] = "收汇不足"
        else:
            e["collect_status"] = "收汇达标"
        rows.append(e)

        # ---- 检查 ----
        if not e["no"]:
            add("✘", e["row"], who, "报关单号为空", "补上 18 位报关单号，退税申报和收汇核销都按它对应")
        if e["no"]:
            if e["no"] in seen:
                add("✘", e["row"], who, f"报关单号重复：第 {seen[e['no']]} 行也是这个号",
                    "一张报关单只登一行；分次出口的按报关单拆开写不同单号")
            else:
                seen[e["no"]] = e["row"]

        if e["date"] is None:
            add("⚠", e["row"], who, "出口日期为空或认不出", "填报关单上的出口日期，如 2026-11-20")
        elif e["date"] > month_end(today):
            add("⚠", e["row"], who,
                f"出口日期晚于当前月：{fmt_d(e['date'])}（当前月 {today.year}-{today.month:02d}）",
                "核对是不是把计划出口日写成实际日期了；未来月份的单据不能提前申报退税")

        if has_declare:
            if e["declare_date"] is None:
                add("⚠", e["row"], who, "申报日期缺失",
                    "补上退税申报日期；没申报的填预计申报月份，别空着")
            elif e["date"] is not None and e["declare_date"] < e["date"]:
                add("✘", e["row"], who,
                    f"申报早于出口：申报 {fmt_d(e['declare_date'])}，出口 {fmt_d(e['date'])}",
                    "申报日期不能早于出口日期，核对是不是日期填反了")

        if e["rebate"] is None:
            add("✘", e["row"], who, "退税率为空或认不出", "填退税率百分数，如 13 或 9")
        elif not (Decimal("0") < e["rebate"] <= REBATE_MAX):
            add("✘", e["row"], who,
                f"退税率越界：{e['rebate']:g}%（应在 0%–13% 之间）",
                "核对商品编码对应的出口退税率；13% 以上的税率不存在")

        if method == "purchase" and (e["input_inv"] is None or e["input_inv"] <= 0):
            add("✘", e["row"], who, "进项发票缺失：购进法没有进项发票就没法退税",
                "取得供货方开具的增值税专用发票（已认证），没有发票先别申报")
        elif e["input_inv"] is not None and e["input_inv"] <= 0:
            add("⚠", e["row"], who, "进项发票金额为 0", "FOB 法不靠进项算退税，但进项缺失通常说明票没到")

        if e["rate"] is None or e["rate"] <= 0:
            add("✘", e["row"], who, "汇率缺失或为 0",
                "填出口当月 1 日或报关当日的汇率中间价，收汇比例和 FOB 法都靠它")
        if due is not None and declared > due + Decimal("0.01"):
            add("✘", e["row"], who,
                f"已申报退税超应退：已退 {money(declared)} > 应退 {money(due)}，多 {money(declared - due)}",
                "核对是不是按错税率或把别的单子金额算进来了；多退的部分要转出")
        if due is not None and due > 0 and declared == 0:
            add("·", e["row"], who, f"还没申报退税：应退 {money(due)}",
                "单证齐全、收汇正常就可以申报；--method 换 fob 可以看生产企业口径")

        for role in MONEY_ROLES:
            v = e[role]
            if v is not None and v < 0:
                add("✘", e["row"], who, f"{EXP_NAME.get(role, role)}为负（{money(v)}）",
                    "金额一律写正数；退运、冲减请在备注说明")

        if fob_cny is not None and fob_cny > 0 and collect_ratio is not None:
            if collect_ratio < min_ratio / 100:
                add("⚠", e["row"], who,
                    f"收汇不足：收汇 {money(e['collected'] or 0)} / FOB 人民币 {money(fob_cny)} = "
                    f"{pct(collect_ratio)}，低于 {min_ratio:.0f}%",
                    "补收外汇；超过规定期限未收汇的，按规定不能退税或要退回已退税款")
        elif fob_cny is not None and fob_cny > 0:
            add("⚠", e["row"], who, "收汇金额为空", "填已收汇金额，没有收汇写 0")

        if e["collected"] and e["collected"] > 0 and e["colldate"] is None:
            add("·", e["row"], who, "有收汇金额，但收汇日期为空", "补上收汇日期，逾期收汇要留意")
        if not e["cur"]:
            add("·", e["row"], who, "币种为空", "填 USD、EUR 等，FOB 金额按这个币种折人民币")

    tot = {k: sum((r[k] or Decimal("0")) for r in rows) for k in MONEY_ROLES}
    due_total = sum((r["due"] or Decimal("0")) for r in rows)
    declared_total = sum((r["declared"] or Decimal("0")) for r in rows)
    fob_cny_total = sum((r["fob_cny"] or Decimal("0")) for r in rows)
    collected_total = sum((r["collected"] or Decimal("0")) for r in rows)

    by_cur, by_month = {}, {}
    for r in rows:
        for bucket, key in ((by_cur, r["cur"] or "（未填）"),
                            (by_month, f"{r['date']:%Y-%m}" if r["date"] else "（未填）")):
            b = bucket.setdefault(key, {"n": 0, "fob": Decimal("0"), "fob_cny": Decimal("0"),
                                        "due": Decimal("0"), "declared": Decimal("0"),
                                        "collected": Decimal("0")})
            b["n"] += 1
            b["fob"] += r["fob"] or Decimal("0")
            b["fob_cny"] += r["fob_cny"] or Decimal("0")
            b["due"] += r["due"] or Decimal("0")
            b["declared"] += r["declared"] or Decimal("0")
            b["collected"] += r["collected"] or Decimal("0")

    return {
        "rows": rows,
        "problems": problems,
        "n": len(rows),
        "tot": tot,
        "due_total": due_total,
        "declared_total": declared_total,
        "gap_total": due_total - declared_total,
        "fob_cny_total": fob_cny_total,
        "collected_total": collected_total,
        "collect_ratio": ratio(collected_total, fob_cny_total),
        "n_over": sum(1 for r in rows if r["due"] is not None and r["declared"] > r["due"] + Decimal("0.01")),
        "n_pending": sum(1 for r in rows if r["due"] is not None and r["due"] > 0 and r["declared"] == 0),
        "n_short": sum(1 for r in rows if r["collect_ratio"] is not None
                       and r["collect_ratio"] < min_ratio / 100),
        "n_noinput": sum(1 for r in rows if r["input_inv"] is None or r["input_inv"] <= 0),
        "n_nocalc": sum(1 for r in rows if r["due"] is None),
        "n_dup": sum(1 for p in problems if "报关单号重复" in p["what"]),
        "by_cur": by_cur,
        "by_month": by_month,
        "params": {"method": method, "collect_ratio": min_ratio,
                   "today": today.isoformat(), "has_declare": has_declare},
    }


# ---------- 输出 ----------

def _style():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "grey": PatternFill("solid", fgColor="F2F2F2"),
        "box": Border(left=Side(style="thin", color="B0B0B0"), right=Side(style="thin", color="B0B0B0"),
                      top=Side(style="thin", color="B0B0B0"), bottom=Side(style="thin", color="B0B0B0")),
        "center": Alignment(horizontal="center", vertical="center"),
        "font": Font,
    }


def _head(ws, row, head, st):
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = st["font"](bold=True)
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["box"]


def _widths(ws, ws_w):
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(ws_w, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def build_rebate(out, res, meta):
    from openpyxl import Workbook
    st = _style()
    wb = Workbook()
    ws = wb.active
    ws.title = "退税核对"
    ws["A1"] = (f"出口退税核对表（{res['n']} 笔，应退合计 {money(res['due_total'])}，"
                f"已退合计 {money(res['declared_total'])}）")
    ws["A1"].font = st["font"](bold=True, size=12)
    ws["A2"] = meta["note"]
    head = ["序号", "报关单号", "出口日期", "币种", "FOB 金额", "汇率", "FOB 人民币", "退税率",
            "进项发票金额", "应退税额", "已申报退税", "差额", "状态", "备注"]
    _head(ws, 3, head, st)
    row_notes = {}
    for p in res["problems"]:
        row_notes.setdefault(p["row"], []).append(p["what"])
    r = 4
    for i, e in enumerate(res["rows"], 1):
        ws.append([i, e["no"], fmt_d(e["date"]), e["cur"],
                   float(e["fob"]) if e["fob"] is not None else None,
                   float(e["rate"]) if e["rate"] is not None else None,
                   float(e["fob_cny"]) if e["fob_cny"] is not None else None,
                   float(e["rebate"]) if e["rebate"] is not None else None,
                   float(e["input_inv"]) if e["input_inv"] is not None else None,
                   float(e["due"]) if e["due"] is not None else None,
                   float(e["declared"]),
                   float(e["gap"]) if e["gap"] is not None else None,
                   e["status"], "；".join(row_notes.get(e["row"], []))])
        for j in (5, 7, 9, 10, 11, 12):
            ws.cell(r, j).number_format = "#,##0.00"
        ws.cell(r, 6).number_format = "0.0000"
        ws.cell(r, 8).number_format = "0.00"
        fill = None
        if e["status"] == "已退超应退":
            fill = st["red"]
        elif e["status"] == "待退":
            fill = st["yellow"]
        elif e["status"] == "已退平":
            fill = st["green"]
        if fill:
            ws.cell(r, 13).fill = fill
        r += 1
    ws.append(["", "合计", "", "", float(res["tot"]["fob"]), "",
               float(res["fob_cny_total"]), "", float(res["tot"]["input_inv"]),
               float(res["due_total"]), float(res["declared_total"]), float(res["gap_total"]), "", ""])
    for j in (5, 7, 9, 10, 11, 12):
        ws.cell(r, j).number_format = "#,##0.00"
    for j in range(1, len(head) + 1):
        ws.cell(r, j).font = st["font"](bold=True)
        ws.cell(r, j).fill = st["grey"]
    ws.freeze_panes = "C4"
    _widths(ws, [6, 22, 11, 7, 14, 9, 15, 8, 15, 14, 14, 12, 12, 40])

    ws2 = wb.create_sheet("口径说明")
    ws2["A1"] = "每个数怎么来的"
    ws2["A1"].font = st["font"](bold=True, size=12)
    lines = [
        "FOB 人民币 = FOB 金额 × 汇率。",
        "购进法（外贸企业免退税）：应退税额 = 进项发票金额 × 退税率。",
        "FOB 法（生产企业免抵退）：应退税额 = FOB 人民币 × 退税率；--method fob 切换。",
        "差额 = 应退税额 − 已申报退税：大于 0 是还没退，小于 0 是已退超应退。",
        "退税率按商品编码执行，正常在 0%–13% 之间；0.13 这种小数会按 13% 读。",
        "本表只算增值税退税，不含免抵调库、进料加工复出口和跨期调整；退税率、退税额以税务机关审核为准。",
        "不是审计意见，也不是税务意见：申报前请与主管税务机关或退税专管员核对。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 96
    wb.save(str(out))


def build_collect(out, res, meta):
    from openpyxl import Workbook
    st = _style()
    wb = Workbook()
    ws = wb.active
    ws.title = "收汇核对"
    ws["A1"] = (f"收汇核对（{res['n']} 笔，FOB 人民币合计 {money(res['fob_cny_total'])}，"
                f"综合收汇比例 {pct(res['collect_ratio'])}）")
    ws["A1"].font = st["font"](bold=True, size=12)
    ws["A2"] = meta["note"]
    head = ["序号", "报关单号", "出口日期", "币种", "FOB 金额", "汇率", "FOB 人民币", "收汇金额",
            "收汇日期", "收汇比例", "收汇缺口", "状态", "备注"]
    _head(ws, 3, head, st)
    r = 4
    min_ratio = res["params"]["collect_ratio"]
    for i, e in enumerate(res["rows"], 1):
        note = "" if e["collect_status"] in ("收汇达标", "算不出") else \
            f"低于 {min_ratio:.0f}%，相差 {money(e['collect_gap'])}"
        ws.append([i, e["no"], fmt_d(e["date"]), e["cur"],
                   float(e["fob"]) if e["fob"] is not None else None,
                   float(e["rate"]) if e["rate"] is not None else None,
                   float(e["fob_cny"]) if e["fob_cny"] is not None else None,
                   float(e["collected"]) if e["collected"] is not None else None,
                   fmt_d(e["colldate"]),
                   float(e["collect_ratio"]) if e["collect_ratio"] is not None else None,
                   float(e["collect_gap"]) if e["collect_gap"] is not None else None,
                   e["collect_status"], note])
        for j in (5, 7, 8, 11):
            ws.cell(r, j).number_format = "#,##0.00"
        ws.cell(r, 6).number_format = "0.0000"
        ws.cell(r, 10).number_format = "0.00%"
        fill = st["red"] if e["collect_status"] == "收汇不足" else (
            st["green"] if e["collect_status"] == "收汇达标" else None)
        if fill:
            ws.cell(r, 12).fill = fill
        r += 1
    ws.append(["", "合计", "", "", float(res["tot"]["fob"]), "", float(res["fob_cny_total"]),
               float(res["collected_total"]), "", float(res["collect_ratio"]) if res["collect_ratio"] is not None else None,
               float(res["fob_cny_total"] - res["collected_total"]), "", ""])
    for j in (5, 7, 8, 11):
        ws.cell(r, j).number_format = "#,##0.00"
    ws.cell(r, 10).number_format = "0.00%"
    for j in range(1, len(head) + 1):
        ws.cell(r, j).font = st["font"](bold=True)
        ws.cell(r, j).fill = st["grey"]
    ws.freeze_panes = "C4"
    _widths(ws, [6, 22, 11, 7, 14, 9, 15, 14, 11, 10, 14, 11, 34])

    ws2 = wb.create_sheet("汇总")
    ws2["A1"] = "收汇汇总"
    ws2["A1"].font = st["font"](bold=True, size=12)
    _head(ws2, 3, ["项目", "数值", "说明"], st)
    lines = [
        ("笔数", res["n"], "出口台账行数"),
        ("FOB 人民币合计", money(res["fob_cny_total"]), "Σ FOB 金额 × 汇率"),
        ("收汇金额合计", money(res["collected_total"]), "Σ 收汇金额"),
        ("综合收汇比例", pct(res["collect_ratio"]), "收汇合计 ÷ FOB 人民币合计"),
        ("收汇不足笔数", res["n_short"], f"单笔收汇比例低于 {min_ratio:.0f}%"),
        ("收汇缺口合计", money(res["fob_cny_total"] - res["collected_total"]), "FOB 人民币 − 收汇"),
    ]
    rr = 4
    for k, v, note in lines:
        ws2.cell(rr, 1, k)
        ws2.cell(rr, 2, v)
        ws2.cell(rr, 3, note)
        rr += 1
    _widths(ws2, [20, 18, 50])
    wb.save(str(out))


def build_risk(out, res, meta):
    from openpyxl import Workbook
    st = _style()
    wb = Workbook()
    ws = wb.active
    ws.title = "风险清单"
    ws["A1"] = "风险清单（✘ 必须改、⚠ 留意、· 看一眼）"
    ws["A1"].font = st["font"](bold=True, size=12)
    ws["A2"] = meta["note"]
    head = ["序号", "级别", "行号", "报关单号", "问题", "怎么改"]
    _head(ws, 3, head, st)
    r = 4
    for i, p in enumerate(res["problems"], 1):
        ws.append([i, p["lv"], p["row"], p["who"], p["what"], p["fix"]])
        ws.cell(r, 2).fill = st["red"] if p["lv"] == "✘" else (st["yellow"] if p["lv"] == "⚠" else st["grey"])
        r += 1
    if not res["problems"]:
        ws.append(["", "", "", "", "没发现问题", ""])
    _widths(ws, [6, 7, 8, 22, 62, 56])
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("统计")
    ws2["A1"] = "按级别统计"
    ws2["A1"].font = st["font"](bold=True, size=12)
    _head(ws2, 3, ["级别", "条数", "说明"], st)
    stat = [("✘", sum(1 for p in res["problems"] if p["lv"] == "✘"), "必须改，错在这里"),
            ("⚠", sum(1 for p in res["problems"] if p["lv"] == "⚠"), "留意，可能要补资料或补收汇"),
            ("·", sum(1 for p in res["problems"] if p["lv"] == "·"), "看一眼，填全更好算")]
    for i, (lv, n, t) in enumerate(stat, 4):
        ws2.append([lv, n, t])
        ws2.cell(i, 1).fill = st["red"] if lv == "✘" else (st["yellow"] if lv == "⚠" else st["grey"])
    ws2.append(["合计", len(res["problems"]), ""])
    ws2.cell(7, 1).font = st["font"](bold=True)
    _widths(ws2, [8, 8, 40])
    wb.save(str(out))


def build_summary_text(res, meta):
    p = res["params"]
    print(f"\n参数：{METHOD_NAME[p['method']]}；收汇比例下限 {p['collect_ratio']:.0f}%；"
          f"基准日 {p['today']}；申报日期列{'有' if p['has_declare'] else '没有（跳过申报日期检查）'}")
    print("\n一、出口退税")
    print(f"  {res['n']} 笔：FOB 人民币 {money(res['fob_cny_total'])}，应退 {money(res['due_total'])}，"
          f"已申报 {money(res['declared_total'])}，差额 {money(res['gap_total'])}")
    print(f"  还没申报 {res['n_pending']} 笔，已退超应退 {res['n_over']} 笔，报关单重复 {res['n_dup']} 笔")
    if res["n_nocalc"]:
        print(f"  算不出 {res['n_nocalc']} 笔（缺汇率、退税率或进项），没算进合计（见风险清单）")
    print("\n二、收汇")
    print(f"  收汇 {money(res['collected_total'])} / FOB 人民币 {money(res['fob_cny_total'])} = "
          f"{pct(res['collect_ratio'])}；收汇不足 {res['n_short']} 笔")
    print("\n三、票和单")
    print(f"  进项发票缺失 {res['n_noinput']} 笔")
    bad = sum(1 for x in res["problems"] if x["lv"] == "✘")
    warn = sum(1 for x in res["problems"] if x["lv"] == "⚠")
    info = sum(1 for x in res["problems"] if x["lv"] == "·")
    print(f"\n四、风险：✘ {bad} 条　⚠ {warn} 条　· {info} 条，共 {len(res['problems'])} 条")
    for x in res["problems"][:12]:
        where = f"第 {x['row']} 行" if x["row"] else "汇总"
        print(f"  {x['lv']} {where} {x['who']}：{x['what']}")
    if len(res["problems"]) > 12:
        print(f"  ……还有 {len(res['problems']) - 12} 条，见风险清单")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def load_records(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, getattr(a, "sheet", None))
    pick = None
    for name, rows in sheets:
        hrow, cols, sc = find_header(rows)
        if sc > 0 and (pick is None or sc > pick[3]):
            pick = (name, rows, hrow, sc, cols)
    if pick is None:
        raise hk.UserError("没找到出口台账：表头里要有「报关单号」「FOB 金额」，"
                           "还要有「汇率」「退税率」「进项发票金额」「收汇金额」里的至少一列；"
                           "表头放在前几行，别合并单元格")
    name, rows, hrow, _sc, cols = pick
    recs = parse_records(rows, hrow, cols)
    return f, name, cols, recs


def parse_params(a):
    raw = (getattr(a, "method", None) or "purchase").strip().lower()
    alias = {"purchase": "purchase", "购进": "purchase", "购进法": "purchase", "进项": "purchase",
             "外贸": "purchase", "免退税": "purchase", "": "purchase",
             "fob": "fob", "离岸": "fob", "离岸价": "fob", "生产企业": "fob", "免抵退": "fob"}
    if raw not in alias:
        raise hk.UserError(f"--method 只能写 purchase（购进法）或 fob（FOB 法）：{a.method}")
    crv = getattr(a, "collect_ratio", None)
    crv = COLLECT_RATIO if crv in (None, "") else crv
    try:
        cr = Decimal(str(crv))
    except (InvalidOperation, ValueError):
        raise hk.UserError(f"--collect-ratio 要写数字（百分数）：{a.collect_ratio}")
    if not (Decimal("0") <= cr <= Decimal("200")):
        raise hk.UserError("--collect-ratio 要在 0–200 之间（80 表示收汇要达到 80%）")
    today = parse_date(getattr(a, "today", None)) if getattr(a, "today", None) else date.today()
    if today is None:
        raise hk.UserError(f"--today 要写日期（比如 2026-12-01 或 2026-12）：{a.today}")
    return {"method": alias[raw], "collect_ratio": cr, "today": today}


def cmd_check(a):
    if getattr(a, "file", None):
        return check_file(a)
    return selftest()


def check_file(a):
    params = parse_params(a)
    f, sheet, cols, recs = load_records(a)
    if not recs:
        raise hk.UserError(f"「{sheet}」里只有表头，没有出口记录；先跑 sample 看看表该怎么填")
    params["has_declare"] = "declare_date" in cols
    res = analyze(recs, params)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    rb_x = hk.new_path(out_dir / "退税核对表.xlsx")
    cl_x = hk.new_path(out_dir / "收汇核对.xlsx")
    risk_x = hk.new_path(out_dir / "风险清单.xlsx")
    meta = {
        "note": (f"数据来源：{f.name}（工作表「{sheet}」）；{METHOD_NAME[params['method']]}。" + DISCLAIM),
    }
    build_rebate(rb_x, res, meta)
    build_collect(cl_x, res, meta)
    build_risk(risk_x, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(EXP_NAME[r] for r in EXP_ORDER if r in cols))
    build_summary_text(res, meta)
    print("\n五、已生成")
    print(f"  {rb_x}")
    print("    退税核对（逐笔应退、已申报、差额）+ 口径说明")
    print(f"  {cl_x}")
    print("    收汇核对（逐笔收汇比例、缺口）+ 汇总")
    print(f"  {risk_x}")
    print("    风险清单 + 按级别统计")
    print("\n改过台账之后重新跑一次，同名文件不覆盖，会自动加 _2。")
    print("本表只算增值税退税，不含免抵调库和进料加工；不是审计/税务意见，以主管机关口径为准。")
    return 0


def selftest():
    print("内置例子自检（外贸企业财税自查）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    D = Decimal
    TODAY = date(2026, 12, 15)

    def R(row, no, date_, fob, rate=7.2, rebate=13, input_inv=600_000, declared=60_000,
          collected=600_000, colldate=date(2026, 11, 25), cur="USD", declare_date=date(2026, 11, 28)):
        return {"row": row, "no": no, "cur": cur, "date": date_, "colldate": colldate,
                "declare_date": declare_date, "declare_raw": declare_date, "has_declare": True,
                "bad": [],
                "fob": D(str(fob)) if fob is not None else None,
                "rate": D(str(rate)) if rate is not None else None,
                "input_inv": D(str(input_inv)) if input_inv is not None else None,
                "declared": D(str(declared)) if declared is not None else None,
                "collected": D(str(collected)) if collected is not None else None,
                "rebate": D(str(rebate)) if rebate is not None else None}

    base = {"method": "purchase", "collect_ratio": D("80"), "today": TODAY, "has_declare": True}

    print("\n例子 1：购进法 应退 = 进项 × 退税率")
    r = analyze([R(4, "310120260001", date(2026, 11, 20), 100_000)], base)
    e = r["rows"][0]
    ok(e["fob_cny"] == D("720000.00"), f"100,000 × 7.2 = {money(e['fob_cny'])}（应 720,000.00）")
    ok(e["due"] == D("78000.00"), f"600,000 × 13% = {money(e['due'])}（应 78,000.00）")
    ok(e["gap"] == D("18000.00"), f"已申报 60,000 → 差额 {money(e['gap'])}（应 18,000.00）")
    ok(e["status"] == "待退", "还有 18,000 没退 → 待退")
    ok(abs(float(e["collect_ratio"]) - 600_000 / 720_000) < 1e-12,
       f"收汇比例 = 600,000 ÷ 720,000 = {pct(e['collect_ratio'])}（应 83.33%）")
    ok(e["collect_status"] == "收汇达标", "83.33% ≥ 80% → 收汇达标")

    print("\n例子 2：FOB 法 应退 = FOB 人民币 × 退税率")
    r = analyze([R(4, "310120260001", date(2026, 11, 20), 100_000)],
                {"method": "fob", "collect_ratio": D("80"), "today": TODAY, "has_declare": True})
    ok(r["rows"][0]["due"] == D("93600.00"),
       f"720,000 × 13% = {money(r['rows'][0]['due'])}（应 93,600.00）")
    ok(r["rows"][0]["gap"] == D("33600.00"), "已申报 60,000 → 差额 33,600.00")

    print("\n例子 3：退税率越界、进项发票缺失")
    r = analyze([R(4, "A-1", date(2026, 11, 20), 100_000, rebate=15),
                 R(5, "A-2", date(2026, 11, 21), 100_000, input_inv=0)], base)
    ok(any(p["lv"] == "✘" and "退税率越界" in p["what"] and p["row"] == 4 for p in r["problems"]),
       "退税率 15% → ✘ 越界（上限 13%）")
    ok(any(p["lv"] == "✘" and "进项发票缺失" in p["what"] and p["row"] == 5 for p in r["problems"]),
       "进项 0 → ✘ 进项发票缺失（购进法）")
    r2 = analyze([R(4, "A-3", date(2026, 11, 20), 100_000, rebate=0)], base)
    ok(any(p["lv"] == "✘" and "退税率越界" in p["what"] for p in r2["problems"]), "退税率 0 → ✘ 越界")

    print("\n例子 4：已申报退税超应退、报关单号重复")
    r = analyze([R(4, "A-4", date(2026, 11, 20), 100_000, declared=100_000),
                 R(5, "A-5", date(2026, 11, 21), 100_000, declared=0),
                 R(6, "A-5", date(2026, 11, 22), 100_000, declared=0)], base)
    ok(any(p["lv"] == "✘" and "已申报退税超应退" in p["what"] and p["row"] == 4 for p in r["problems"]),
       "已退 100,000 > 应退 78,000 → ✘ 超应退")
    ok(any(p["lv"] == "✘" and "报关单号重复" in p["what"] and p["row"] == 6 for p in r["problems"]),
       "A-5 出现两次 → 第 6 行报重复，并指到第 5 行")
    ok(r["n_dup"] == 1 and r["n_over"] == 1, "重复 1 笔、超退 1 笔")

    print("\n例子 5：汇率缺失、收汇不足、负数")
    r = analyze([R(4, "A-6", date(2026, 11, 20), 100_000, rate=0, collected=0),
                 R(5, "A-7", date(2026, 11, 21), 50_000, collected=200_000)], base)
    ok(any(p["lv"] == "✘" and "汇率缺失" in p["what"] and p["row"] == 4 for p in r["problems"]),
       "汇率 0 → ✘ 汇率缺失")
    ok(any(p["lv"] == "⚠" and "收汇不足" in p["what"] and p["row"] == 5 for p in r["problems"]),
       "收汇 200,000 ÷ 360,000 = 55.56% < 80% → ⚠ 收汇不足")
    r3 = analyze([R(4, "A-8", date(2026, 11, 20), -100_000)], base)
    ok(any(p["lv"] == "✘" and "FOB 金额为负" in p["what"] for p in r3["problems"]), "FOB −100,000 → ✘ 负数")

    print("\n例子 6：出口日期晚于当前月、申报日期缺失、申报早于出口")
    r = analyze([R(4, "A-9", date(2027, 1, 10), 100_000),
                 R(5, "A-10", date(2026, 11, 20), 100_000, declare_date=None),
                 R(6, "A-11", date(2026, 11, 20), 100_000, declare_date=date(2026, 11, 1))], base)
    ok(any(p["lv"] == "⚠" and "晚于当前月" in p["what"] and p["row"] == 4 for p in r["problems"]),
       "2027-01-10 > 2026-12-31 → ⚠ 晚于当前月")
    ok(any(p["lv"] == "⚠" and "申报日期缺失" in p["what"] and p["row"] == 5 for p in r["problems"]),
       "申报日期空 → ⚠")
    ok(any(p["lv"] == "✘" and "申报早于出口" in p["what"] and p["row"] == 6 for p in r["problems"]),
       "申报 11-01 早于出口 11-20 → ✘")

    print("\n例子 7：退税率小数的读法、--collection-ratio 下限可改")
    rb, bad = parse_percent(0.13)
    ok(rb == D("13") and not bad, f"0.13 按 13% 读（实际 {rb}）")
    rb, bad = parse_percent("9%")
    ok(rb == D("9"), f"「9%」按 9% 读（实际 {rb}）")
    r = analyze([R(4, "A-12", date(2026, 11, 20), 100_000, collected=520_000)],
                {"method": "purchase", "collect_ratio": D("70"), "today": TODAY, "has_declare": True})
    ok(r["rows"][0]["collect_status"] == "收汇达标", "收汇 72.22%，--collect-ratio 70 时达标（按 80 本来不足）")
    ok(abs(float(r["rows"][0]["collect_ratio"]) - 520_000 / 720_000) < 1e-12,
       f"收汇比例 = 520,000 ÷ 720,000 = {pct(r['rows'][0]['collect_ratio'])}（应 72.22%）")

    print(f"\n{'全部通过' if not fails else f'有 {len(fails)} 项没过'}（共 {len(fails)} 项失败）")
    return 0 if not fails else 1


SAMPLE_ROWS = [
    # 报关单号, 出口日期, FOB 金额, 币种, 汇率, 退税率%, 进项发票金额, 已申报退税,
    # 收汇金额, 收汇日期, 申报日期
    ("310120260011", "M1-05", 100_000, "USD", 7.2000, 13, 600_000, 60_000, 600_000, "M1-25", "M1-28"),
    ("310120260012", "M1-12", 50_000, "USD", 7.2000, 13, 300_000, 39_000, 360_000, "M1-30", "M1-30"),
    ("310120260013", "M1-18", 80_000, "USD", 7.1800, 13, 500_000, 60_000, 400_000, "M2-02", "M2-05"),
    ("310120260014", "M1-20", 20_000, "EUR", 7.8000, 9, 120_000, 40_000, 156_000, "M1-28", "M2-03"),
    ("310120260015", "M1-22", 60_000, "USD", 7.2000, 15, 400_000, 0, 432_000, "M2-05", "M2-08"),
    ("310120260016", "M1-25", 30_000, "USD", 7.2000, 0, 0, 0, 216_000, "M2-06", "M2-09"),
    ("310120260011", "M1-26", 90_000, "USD", 0, 13, 500_000, 0, 0, "", "M2-10"),
    ("310120260018", "M1-28", -5_000, "USD", 7.2000, 13, 30_000, 0, 0, "", "M2-11"),
    ("310120260019", "F1-05", 120_000, "USD", 7.2000, 13, 700_000, 0, 300_000, "M2-04", "M2-12"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(getattr(a, "today", None)) if getattr(a, "today", None) else date.today()
    if today is None:
        raise hk.UserError(f"--today 要写日期（比如 2026-12-01 或 2026-12）：{a.today}")
    # 上月、本月；M1 = 上月，M2 = 本月，F1 = 下月（故意留的未来日期）
    y, mo = today.year, today.month
    pm, py = (mo - 1, y) if mo > 1 else (12, y - 1)
    nm, ny = (mo + 1, y) if mo < 12 else (1, y + 1)
    rep = {"M1": f"{py:04d}-{pm:02d}", "M2": f"{y:04d}-{mo:02d}", "F1": f"{ny:04d}-{nm:02d}"}

    def fix(v):
        if isinstance(v, str) and "-" in v and v[:2] in rep:
            m, d = v.split("-")
            return f"{rep[m]}-{int(d):02d}"
        return v

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "出口台账.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "出口台账.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "出口台账"
    ws["A1"] = "出口台账（示例，报关单号、金额都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["报关单号", "出口日期", "FOB 金额", "币种", "汇率", "退税率%", "进项发票金额",
            "已申报退税", "收汇金额", "收汇日期", "申报日期"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE_ROWS, 4):
        vals = [fix(v) if k in (1, 9, 10) else v for k, v in enumerate(row)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (3, 5, 7, 8, 9):
                c.number_format = "#,##0.00"
    for j, w in enumerate([20, 12, 14, 7, 10, 9, 15, 14, 14, 12, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "9 笔出口：2 笔正常、报关单重复 1 笔、退税率越界 2 笔（15% 和 0%）。",
        "进项发票缺失 1 笔（退税率 0 那笔，进项 0）；汇率缺失 1 笔（310120260011 重复出现那行，汇率 0）。",
        "已申报退税超应退 1 笔：310120260014，应退 10,800、已申报 40,000。",
        "收汇不足 2 笔：310120260013 收 400,000 / 574,400 = 69.6%；最后一笔收 300,000 / 864,000 = 34.7%。",
        "FOB 金额为负 1 笔：310120260018，−5,000。",
        "出口日期晚于当前月 1 笔：最后一笔写在下个月（未来日期）。",
        "手算：310120260011 应退 = 600,000 × 13% = 78,000.00；FOB 人民币 = 100,000 × 7.2 = 720,000。",
        "跑 check 出口台账.xlsx 看风险清单；--method fob 换成生产企业口径；--collect-ratio 85 更严。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 96

    wb.save(str(out))
    print(f"已存：{out}（出口台账 {len(SAMPLE_ROWS)} 行 + 说明）")
    print("故意留的：报关单重复 1、退税率越界 1、进项缺失 1、汇率缺失 1、已退超应退 1、"
          "收汇不足 2、负数 1、未来日期 1。")
    print("\n接着跑：check 出口台账.xlsx　（默认购进法、收汇下限 80%）")
    print("　　　　check 出口台账.xlsx --method fob --collect-ratio 85")
    print("　　　　check（内置例子自检）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读写 Excel"
        except Exception:  # noqa: BLE001
            can, ok = "能 import，但写不了文件", False
        print(f"openpyxl {openpyxl.__version__}：{can}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import hk_route as _hk
        mod = Path(getattr(_hk, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(_hk, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    try:
        from decimal import Decimal as _D
        if _D("0.1") + _D("0.2") != _D("0.3"):
            ok = False
            print("Decimal 算得不对，Python 环境有问题")
    except Exception:  # noqa: BLE001
        ok = False
        print("标准库 decimal 用不了")
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="wm.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("check", help="不带文件：内置例子自检；带文件：体检并出三份表")
    c.add_argument("file", nargs="?", help="出口台账 Excel（不写就跑内置自检）")
    c.add_argument("--sheet", help="台账在 Excel 的第几张表")
    c.add_argument("--method", default="purchase",
                   help="应退算法：purchase（购进法，默认）或 fob（FOB 法）")
    c.add_argument("--collect-ratio", default=str(COLLECT_RATIO),
                   help="收汇比例下限，百分数，默认 80")
    c.add_argument("--today", help="按哪一天判断当前月（默认今天），试数据时用")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例出口台账：9 笔，含重复、越界、缺票、超退、收汇不足")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪个月排（默认本月）")

    return hk.run(p, {"check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
