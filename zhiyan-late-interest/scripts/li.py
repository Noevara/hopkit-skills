"""逾期利息与违约金计算：读欠款表（编号、债务人、本金、起算日或到期日、截止日、计息方式、参数）和可选的
还款记录（编号、还款日、金额），按 LPR 倍数（内置一年期 LPR 历史表，分段计息）、固定年利率、日万分之几、
一次性违约金四种方式算，部分还款按先息后本或先本后息冲抵，出利息计算 Excel 和计算说明 Word。
也可以命令行单笔算。全部在本机算，不联网、不调模型。"""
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

DISCLAIM = "本计算仅供参考，不构成法律意见；利率、起算日和冲抵顺序以合同约定和生效裁判文书为准。"

# 一年期 LPR（全国银行间同业拆借中心公布）：(公布日, 年利率%)。公布当日起适用新利率。
# 只收录调整的那几次；两次调整之间的月份利率没变。
LPR_1Y = [
    (date(2019, 8, 20), 4.25),
    (date(2019, 9, 20), 4.20),
    (date(2019, 11, 20), 4.15),
    (date(2020, 2, 20), 4.05),
    (date(2020, 4, 20), 3.85),
    (date(2021, 12, 20), 3.80),
    (date(2022, 1, 20), 3.70),
    (date(2022, 8, 22), 3.65),
    (date(2023, 6, 20), 3.55),
    (date(2023, 8, 21), 3.45),
    (date(2024, 7, 22), 3.35),
    (date(2024, 10, 21), 3.10),
    (date(2025, 5, 20), 3.00),
]
# 2019-08-20 之前没有新 LPR，按人民银行一年期贷款基准利率 4.35%（2015-10-24 起）
BENCH = (date(2015, 10, 24), 4.35)
LPR_NOTE = "内置表收录到 2025-05-20 的 3.00%，已核对到 2026-11-20 公布期仍为 3.00%（全国银行间同业拆借中心）；以后如有调整，用 --lpr-table 自备表覆盖。"

METHOD_NAME = {"lpr": "LPR 倍数", "rate": "固定年利率", "daily": "日万分之几", "penalty": "一次性违约金"}

ALIASES = {
    "no": ("编号", "欠款编号", "序号", "单号", "合同编号", "借据号", "案号", "欠款单号"),
    "who": ("债务人", "欠款人", "借款人", "客户", "客户名称", "对方", "付款方", "被告", "单位名称"),
    "principal": ("本金", "欠款本金", "欠款金额", "借款金额", "欠款", "金额", "货款", "应付金额", "未付金额"),
    "start": ("起算日", "计息起算日", "起息日", "逾期起算日", "起算日期", "计息开始日", "借款日", "放款日"),
    "due": ("到期日", "还款到期日", "应还日", "约定还款日", "付款期限", "到期日期", "应付日期"),
    "until": ("截止日", "计算截止日", "计息截止日", "止算日", "截至日", "实际清偿日", "清偿日"),
    "method": ("计息方式", "计息方法", "利息方式", "方式", "计算方式", "类型"),
    "param": ("参数", "倍数", "利率", "费率", "比例", "标准", "约定利率", "lpr倍数"),
    "contract": ("合同成立日", "合同签订日", "签订日", "合同日期", "借款合同日", "成立日"),
    "cap": ("上限", "封顶", "违约金上限", "上限比例"),
}
ROLE_ORDER = ["no", "who", "principal", "start", "due", "until", "method", "param", "contract", "cap"]
ROLE_NAME = {"no": "编号", "who": "债务人", "principal": "本金", "start": "起算日", "due": "到期日",
             "until": "截止日", "method": "计息方式", "param": "参数", "contract": "合同成立日", "cap": "上限"}

PAY_ALIASES = {
    "no": ("编号", "欠款编号", "单号", "合同编号", "借据号", "对应编号"),
    "date": ("还款日", "还款日期", "付款日", "付款日期", "回款日", "回款日期", "日期", "到账日"),
    "amount": ("金额", "还款金额", "付款金额", "回款金额", "实还金额", "还款额"),
}
PAY_ORDER = ["no", "date", "amount"]

LPRT_ALIASES = {
    "date": ("生效日", "公布日", "日期", "调整日", "起始日", "执行日"),
    "rate": ("利率", "一年期lpr", "lpr", "年利率", "1年期lpr", "一年期"),
}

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
            if i in used or not h:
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


def find_header(rows, aliases, order, score):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = score(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


def score_debt(c):
    return len(c) + (4 if "principal" in c else 0) + (3 if ("start" in c or "due" in c) else 0) \
        + (2 if "method" in c else 0) + (1 if "no" in c else 0)


def score_pay(c):
    if "date" not in c or "amount" not in c:
        return 0
    return len(c) + (3 if "no" in c else 0)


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
    m = DATE_RE.search(str(v).strip())
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace(" ", "").replace("　", "").replace("元", "")
    if not s or s in ("-", "—", "/", "无", "N/A", "--"):
        return None
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)(万)?", s)
    if not m:
        return None
    return float(m.group(1)) * (1e4 if m.group(2) else 1)


def cli_date(s, flag):
    d = parse_date(s)
    if d is None:
        raise hk.UserError(f"{flag} 要写成 2026-12-06 这样，现在是「{s}」")
    return d


def fmt_d(d):
    return "" if d is None else d.isoformat()


def r2(x):
    """四舍五入到分（避免二进制误差：3016.665 → 3016.67）"""
    from decimal import ROUND_HALF_UP, Decimal
    return float(Decimal(repr(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def money(x):
    return "" if x is None else f"{x:,.2f}"


def pct(x, nd=4):
    s = f"{x:.{nd}f}".rstrip("0").rstrip(".")
    return s + "%"


# ---------- 计息方式和参数 ----------

def parse_method(s):
    t = norm(s)
    if not t:
        return None
    if "违约金" in t or "penalty" in t or "一次性" in t:
        return "penalty"
    if "lpr" in t or "市场报价" in t or "报价利率" in t:
        return "lpr"
    if "万分之" in t or "日息" in t or "按日" in t or "daily" in t or "日利率" in t or "每日" in t:
        return "daily"
    if "年利率" in t or "固定" in t or "rate" in t or "年息" in t or "年化" in t or t == "利率":
        return "rate"
    return None


def parse_param(method, v):
    """返回数字：lpr=倍数；rate=年利率%；daily=万分之几；penalty=本金的%"""
    if v is None:
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        x = float(v)
        if method in ("rate", "penalty") and 0 < x < 1:
            return x * 100  # Excel 里写成 6% 读进来是 0.06
        return x
    s = str(v).strip().replace(" ", "").replace("　", "")
    if not s:
        return None
    m = re.search(r"\d+(?:\.\d+)?", s)
    if not m:
        return None
    x = float(m.group())
    if method == "daily":
        if "%" in s or "百分之" in s:  # 日 0.05% = 万分之 5
            return x * 100
        if "千分之" in s:
            return x * 10
        return x
    if method == "lpr":
        return x
    return x


# ---------- LPR ----------

def load_lpr_table(path):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv")
    best = None
    for name, rows in open_book(f):
        hrow, cols, sc = find_header(rows, LPRT_ALIASES, ["date", "rate"],
                                     lambda c: len(c) * 2 if ("date" in c and "rate" in c) else 0)
        if hrow is not None and sc > 0 and (best is None or sc > best[0]):
            best = (sc, rows, hrow, cols)
    if best is None:
        raise hk.UserError("--lpr-table 没认出来：要两列，表头写 生效日 和 利率（利率写 3.45 或 3.45%）")
    _, rows, hrow, cols = best
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i] or []
        d = parse_date(r[cols["date"]] if cols["date"] < len(r) else None)
        raw = r[cols["rate"]] if cols["rate"] < len(r) else None
        x = to_num(str(raw).replace("%", "")) if raw is not None else None
        if d is None and x is None:
            continue
        if d is None or x is None:
            raise hk.UserError(f"--lpr-table 第 {i + 1} 行日期或利率认不出：{r}")
        if isinstance(raw, (int, float)) and x < 0.5:
            x *= 100  # 0.0345 → 3.45
        out.append((d, x))
    if not out:
        raise hk.UserError("--lpr-table 里一行利率也没读到")
    return sorted(out)


class Lpr:
    def __init__(self, table, next_day=False, custom=False):
        shift = timedelta(days=1 if next_day else 0)
        self.custom = custom
        self.table = [(d + shift, r) for d, r in table]
        if not custom:
            self.table = [(BENCH[0], BENCH[1])] + self.table
        self.next_day = next_day

    def rate_on(self, d):
        cur = None
        for eff, r in self.table:
            if eff <= d:
                cur = (eff, r)
            else:
                break
        if cur is None:
            raise hk.UserError(f"{d} 早于利率表最早一条（{self.table[0][0]}），用 --lpr-table 补上更早的利率")
        return cur

    def changes_between(self, a, b):
        return [eff for eff, _ in self.table if a < eff < b]

    def label(self, eff):
        if not self.custom and eff == BENCH[0]:
            return "贷款基准利率"
        return "一年期 LPR"


# ---------- 计算 ----------

def calc_debt(d, pays, opt, lpr):
    """d: {no, who, principal, start, until, method, param, contract, cap}；pays: [(date, amount, row)]
    返回 (segments, applications, summary)"""
    P0 = d["principal"]
    P = P0
    S, U = d["start"], d["until"]
    if opt["inclusive"]:
        U = U + timedelta(days=1)  # 算头又算尾：截止日当天也计息
    basis = opt["basis"]
    m, k = d["method"], d["param"]
    cap_amt = P0 * d["cap"] / 100 if d.get("cap") else None
    unpaid = 0.0       # 已计未付利息/违约金
    accrued = 0.0      # 累计应计
    segs, apps, notes = [], [], []
    capped = False

    def add_charge(x):
        nonlocal unpaid, accrued, capped
        x = r2(x)
        if cap_amt is not None and accrued + x > cap_amt:
            x = r2(max(cap_amt - accrued, 0))
            capped = True
        accrued = r2(accrued + x)
        unpaid = r2(unpaid + x)
        return x

    fixed_rate = None
    if m == "lpr" and opt["lpr_fixed"]:
        fixed_rate = lpr.rate_on(S)

    if m == "penalty":
        x = add_charge(P0 * k / 100)
        segs.append({"no": d["no"], "a": S, "b": None, "days": None, "principal": P0, "rate": None,
                     "basis": "", "interest": x,
                     "note": f"违约金 = 本金 {money(P0)} × {pct(k)}" + ("（已到上限）" if capped else "")})

    pay_in = sorted([p for p in pays if S <= p[0] < U], key=lambda p: p[0])
    pay_out = [p for p in pays if not (S <= p[0] < U)]
    for p in pay_out:
        notes.append(f"还款 {fmt_d(p[0])} {money(p[1])} 不在计息区间内，没参与冲抵")

    cuts = sorted(set([p[0] for p in pay_in]))
    if m == "lpr" and fixed_rate is None:
        cuts = sorted(set(cuts) | set(lpr.changes_between(S, U)))
    points = [S] + [c for c in cuts if S < c < U] + [U]
    pays_by_day = {}
    for p in pay_in:
        pays_by_day.setdefault(p[0], []).append(p)

    def accrue(a, b):
        if b <= a or P <= 0 or m == "penalty":
            return
        days = (b - a).days
        if m == "rate":
            yr, bs, src = k, basis, f"固定年利率 {pct(k)}"
            x = P * k / 100 * days / basis
        elif m == "daily":
            yr, bs, src = k / 100 * basis, "", f"日万分之 {k:g}"
            x = P * k / 10000 * days
        else:
            eff, base = fixed_rate if fixed_rate else lpr.rate_on(a)
            yr, bs = base * k, basis
            src = f"{lpr.label(eff)} {pct(base)}（{fmt_d(eff)} 起）× {k:g}"
            x = P * yr / 100 * days / basis
        if cap_amt is not None and capped:
            x = 0
        got = add_charge(x)
        segs.append({"no": d["no"], "a": a, "b": b - timedelta(days=1), "days": days, "principal": r2(P),
                     "rate": yr, "basis": bs, "interest": got,
                     "note": src + ("（已到上限，之后不再计）" if capped else "")})

    for i in range(len(points) - 1):
        a, b = points[i], points[i + 1]
        accrue(a, b)
        for pd, amt, row in pays_by_day.get(b, []):
            left = amt
            to_i = to_p = 0.0
            order = ("interest", "principal") if opt["order"] == "interest-first" else ("principal", "interest")
            for what in order:
                if what == "interest":
                    to_i = r2(min(left, unpaid))
                    unpaid = r2(unpaid - to_i)
                    left = r2(left - to_i)
                else:
                    to_p = r2(min(left, P))
                    P = r2(P - to_p)
                    left = r2(left - to_p)
            apps.append({"no": d["no"], "date": pd, "amount": amt, "to_interest": to_i, "to_principal": to_p,
                         "over": left, "principal_after": P, "unpaid_after": unpaid})
            if left > 0:
                notes.append(f"{fmt_d(pd)} 还款多出 {money(left)}，本息已还清")

    paid = r2(sum(x["amount"] for x in apps))
    # 民间借贷上限：合同成立时一年期 LPR 的 4 倍
    cdate = d.get("contract") or S
    over = ""
    cap4 = None
    try:
        _, base_c = lpr.rate_on(cdate)
        cap4 = base_c * 4
        yr_max = None
        if m == "rate":
            yr_max = k
        elif m == "daily":
            yr_max = k / 100 * basis
        elif m == "lpr":
            yr_max = max([s["rate"] for s in segs if s["rate"] is not None], default=None)
        if yr_max is not None and yr_max > cap4 + 1e-9:
            over = f"超出司法保护上限：年利率 {pct(yr_max)} > 合同成立时（{fmt_d(cdate)}）一年期 LPR {pct(base_c)} × 4 = {pct(cap4)}"
    except hk.UserError:
        pass
    if capped:
        notes.append(f"利息/违约金已按上限 本金 × {pct(d['cap'])} = {money(cap_amt)} 封顶")
    summ = {
        "no": d["no"], "who": d["who"], "principal": P0, "start": S, "until": d["until"],
        "method": METHOD_NAME[m], "param": param_text(m, k), "basis": basis if m in ("rate", "lpr") else "",
        "days": (U - S).days, "accrued": accrued, "paid": paid,
        "paid_i": r2(sum(x["to_interest"] for x in apps)), "paid_p": r2(sum(x["to_principal"] for x in apps)),
        "principal_left": r2(P), "unpaid": unpaid, "owe": r2(P + unpaid), "cap4": cap4, "over": over,
        "notes": notes, "row": d.get("row"),
    }
    return segs, apps, summ


def param_text(m, k):
    if m == "lpr":
        return f"{k:g} 倍"
    if m == "rate":
        return f"年 {pct(k)}"
    if m == "daily":
        return f"日万分之 {k:g}"
    return f"本金 × {pct(k)}"


# ---------- 读表 ----------

def load_table(a, lpr):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    best = None
    for name, rows in sheets:
        hrow, cols, sc = find_header(rows, ALIASES, ROLE_ORDER, score_debt)
        if hrow is not None and "principal" in cols and (best is None or sc > best[0]):
            best = (sc, name, rows, hrow, cols)
    if best is None:
        raise hk.UserError("没认出欠款表：表头至少要有 本金 和 起算日（或到期日），表头放在前几行，别合并单元格")
    _, sheet, rows, hrow, cols = best
    if "start" not in cols and "due" not in cols:
        raise hk.UserError("没认出「起算日」或「到期日」列：表头写成 起算日 / 到期日")

    until_default = cli_date(a.until, "--until") if a.until else date.today()
    debts, prob = [], []
    seen = {}
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        no = str(g("no") or "").strip()
        if no.startswith("合计") or no in ("小计", "总计"):
            continue
        rn = i + 1
        no = no or f"第{rn}行"
        d = {"row": rn, "no": no, "who": str(g("who") or "").strip(), "ok": True}
        if no in seen:
            prob.append(("⚠", no, rn, f"编号和第 {seen[no]} 行重复", "一笔欠款一个编号；还款记录按编号对，重复会冲抵错"))
        seen.setdefault(no, rn)

        p = to_num(g("principal"))
        d["principal"] = p
        if p is None:
            prob.append(("✘", no, rn, f"本金认不出：「{g('principal')}」", "本金写数字，如 100000 或 10万"))
            d["ok"] = False
        elif p <= 0:
            prob.append(("✘", no, rn, f"本金 ≤ 0（{p:g}）", "本金要大于 0；已经还清的不用算，删掉这一行"))
            d["ok"] = False

        s_raw, due_raw = g("start"), g("due")
        s, due = parse_date(s_raw), parse_date(due_raw)
        for raw, val, nm in ((s_raw, s, "起算日"), (due_raw, due, "到期日"), (g("until"), parse_date(g("until")), "截止日"),
                             (g("contract"), parse_date(g("contract")), "合同成立日")):
            if str(raw if raw is not None else "").strip() and val is None:
                prob.append(("✘", no, rn, f"{nm}认不出：「{raw}」", "日期写成 2026-01-01 / 2026年1月1日，别只写月日"))
                if nm in ("起算日", "到期日", "截止日"):
                    d["ok"] = False
        if s is None and due is not None:
            s = due + timedelta(days=1)  # 到期日次日起算逾期
            d["from_due"] = True
        d["start"] = s
        if s is None and d["ok"]:
            prob.append(("✘", no, rn, "起算日和到期日都没填", "填起算日（当天起计息），或填到期日（次日起算）"))
            d["ok"] = False
        u = parse_date(g("until")) or until_default
        d["until"] = u
        if s is not None and u is not None and u < s:
            prob.append(("✘", no, rn, f"截止日 {fmt_d(u)} 早于起算日 {fmt_d(s)}", "核对两个日期是不是填反了，或年份写错"))
            d["ok"] = False
        d["contract"] = parse_date(g("contract"))

        mraw = g("method")
        if not str(mraw or "").strip():
            mraw = a.method_default or ""
        mth = parse_method(mraw)
        d["method"] = mth
        if mth is None:
            prob.append(("✘", no, rn, f"计息方式认不出：「{mraw or '空'}」",
                         "写 LPR / 固定年利率 / 日万分之 / 违约金 四种之一"))
            d["ok"] = False
        k = parse_param(mth, g("param")) if mth else None
        d["param"] = k
        if mth and (k is None or k <= 0):
            hint = {"lpr": "LPR 倍数，如 1 / 1.5 / 4", "rate": "年利率，如 6 或 6%",
                    "daily": "日万分之几，如 5（即日 0.05%）", "penalty": "违约金占本金的比例，如 10 或 10%"}[mth]
            prob.append(("✘", no, rn, f"计息方式是{METHOD_NAME[mth]}，但参数缺失或不是正数：「{g('param') or '空'}」",
                         f"参数列填 {hint}"))
            d["ok"] = False
        cap = g("cap")
        capv = to_num(str(cap).replace("%", "")) if cap is not None and str(cap).strip() else None
        if isinstance(cap, float) and capv is not None and capv < 1:
            capv *= 100
        d["cap"] = capv if capv else (a.cap or None)
        if mth == "lpr" and k and s and s < date(2019, 8, 20) and not getattr(a, "lpr_table", None):
            prob.append(("·", no, rn, f"起算日 {fmt_d(s)} 在 2019-08-20 之前，那段按贷款基准利率 4.35% 算",
                         "合同或判决另有口径的，用 --lpr-table 给自己的利率表"))
        if mth == "rate" and k and k > 36:
            prob.append(("⚠", no, rn, f"年利率 {k:g}% 偏高", "确认是年利率不是月息（月 1.5% = 年 18%）"))
        debts.append(d)

    if not debts:
        raise hk.UserError("表头认出来了，但一笔欠款也没读到")

    # 还款记录
    pays, pay_src = [], ""
    psheets = []
    if a.repay:
        pf = hk.need_file(a.repay, ".xlsx", ".xlsm", ".csv", ".xls")
        psheets = open_book(pf)
        pay_src = pf.name
    else:
        psheets = [(n, r) for n, r in sheets if n != sheet]
        pay_src = f.name
    pbest = None
    for name, rws in psheets:
        hr, pc, sc = find_header(rws, PAY_ALIASES, PAY_ORDER, score_pay)
        if hr is not None and sc > 0 and (pbest is None or sc > pbest[0]):
            pbest = (sc, name, rws, hr, pc)
    if a.repay and pbest is None:
        raise hk.UserError("--repay 文件里没认出还款记录：表头要有 编号、还款日、金额")
    by_no = {d["no"]: d for d in debts}
    if pbest:
        _, pname, rws, hr, pc = pbest
        pay_src = f"{pay_src} · {pname}"
        for i in range(hr + 1, len(rws)):
            r = rws[i] or []

            def g(role):
                j = pc.get(role)
                return r[j] if j is not None and j < len(r) else None

            if not any(str(v if v is not None else "").strip() for v in r):
                continue
            rn = i + 1
            no = str(g("no") or "").strip()
            pd, amt = parse_date(g("date")), to_num(g("amount"))
            tag = f"还款·{no or '?'}"
            if "no" not in pc and len(debts) == 1:
                no = debts[0]["no"]
            if no not in by_no:
                prob.append(("✘", tag, rn, f"还款编号「{no or '空'}」在欠款表里找不到", "还款记录的编号要和欠款表一致"))
                continue
            if pd is None:
                prob.append(("✘", tag, rn, f"还款日认不出：「{g('date')}」", "日期写成 2026-03-15 这样"))
                continue
            if amt is None or amt <= 0:
                prob.append(("✘", tag, rn, f"还款金额认不出或不是正数：「{g('amount')}」", "金额写正数"))
                continue
            dd = by_no[no]
            if dd.get("start") and pd < dd["start"]:
                prob.append(("✘", tag, rn, f"还款日 {fmt_d(pd)} 早于起算日 {fmt_d(dd['start'])}",
                             "起算前还的钱应先从本金里扣掉，或核对日期"))
                continue
            if dd.get("until") and pd >= dd["until"] + (timedelta(days=1) if a.inclusive else timedelta(0)):
                prob.append(("·", tag, rn, f"还款日 {fmt_d(pd)} 不早于截止日 {fmt_d(dd['until'])}，不参与本次计算",
                             "要算到这笔还款，把截止日往后改"))
                continue
            pays.append((no, pd, amt, rn))

    # 上限提示（只要能算就算）
    for d in debts:
        if not d["ok"]:
            continue
        cdate = d["contract"] or d["start"]
        try:
            _, base = lpr.rate_on(cdate)
        except hk.UserError as e:
            prob.append(("✘", d["no"], d["row"], str(e), "用 --lpr-table 补上更早的利率"))
            d["ok"] = False
            continue
        yr = None
        if d["method"] == "rate":
            yr = d["param"]
        elif d["method"] == "daily":
            yr = d["param"] / 100 * a.basis
        elif d["method"] == "lpr" and d["param"] > 4:
            yr = None
            prob.append(("⚠", d["no"], d["row"], f"LPR 倍数 {d['param']:g} 超过 4 倍，超出民间借贷司法保护上限",
                         "民间借贷约定利率超过合同成立时一年期 LPR 4 倍的部分不受保护"))
        if yr is not None and yr > base * 4 + 1e-9:
            prob.append(("⚠", d["no"], d["row"],
                         f"年利率 {pct(yr)} 超过合同成立时一年期 LPR {pct(base)} 的 4 倍（{pct(base * 4)}），超出司法保护上限",
                         "民间借贷超出部分法院一般不支持；企业间货款逾期违约金另看合同和买卖合同司法解释"))
    return f, sheet, cols, debts, pays, prob, pay_src


# ---------- 输出 ----------

def write_xlsx(out, results, opt, lpr, title_src):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    bold = Font(bold=True)
    wb = Workbook()

    def sheet(ws, title, head, rows, widths=None, money_cols=(), red_col=None):
        ws.title = title
        ws.append(head)
        for c in ws[1]:
            c.font = bold
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for r in rows:
            ws.append(r)
        for row in ws.iter_rows(min_row=2):
            for c in row:
                if c.column in money_cols and isinstance(c.value, (int, float)):
                    c.number_format = "#,##0.00"
            if red_col and row[red_col - 1].value:
                for c in row:
                    c.fill = red
        for i, h in enumerate(head, 1):
            w = (widths or {}).get(i) or max(10, min(40, len(str(h)) * 2 + 2))
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"

    head = ["编号", "债务人", "本金", "起算日", "截止日", "计息方式", "参数", "年基准天数", "计息天数",
            "应计利息/违约金", "已还合计", "冲抵利息", "冲抵本金", "剩余本金", "未付利息", "尚欠合计",
            "合同成立时 4 倍 LPR", "提示"]
    rows = []
    tot = [0.0] * 8
    for _, _, s in results:
        rows.append([s["no"], s["who"], s["principal"], s["start"], s["until"], s["method"], s["param"],
                     s["basis"], s["days"], s["accrued"], s["paid"], s["paid_i"], s["paid_p"], s["principal_left"],
                     s["unpaid"], s["owe"], (pct(s["cap4"]) if s["cap4"] else ""),
                     "；".join(([s["over"]] if s["over"] else []) + s["notes"])])
        for j, key in enumerate(("principal", "accrued", "paid", "paid_i", "paid_p", "principal_left", "unpaid", "owe")):
            tot[j] += s[key]
    rows.append(["合计", f"{len(results)} 笔", r2(tot[0]), None, None, None, None, None, None, r2(tot[1]), r2(tot[2]),
                 r2(tot[3]), r2(tot[4]), r2(tot[5]), r2(tot[6]), r2(tot[7]), None, None])
    ws = wb.active
    sheet(ws, "每笔汇总", head, rows, {2: 14, 6: 14, 7: 14, 18: 60}, money_cols=(3, 10, 11, 12, 13, 14, 15, 16))
    for r in range(2, ws.max_row + 1):
        for c in (4, 5):
            ws.cell(r, c).number_format = "yyyy-mm-dd"
        if str(ws.cell(r, 18).value or "").startswith("超出"):
            ws.cell(r, 18).fill = red
    for c in ws[ws.max_row]:
        c.font = bold

    seg_rows = []
    for segs, _, _ in results:
        for g in segs:
            seg_rows.append([g["no"], g["a"], g["b"], g["days"], g["principal"],
                             (round(g["rate"], 6) if g["rate"] is not None else None), g["basis"], g["interest"],
                             g["note"]])
    sheet(wb.create_sheet(), "分段明细", ["编号", "起日", "止日（含）", "天数", "计息本金", "年利率%", "年基准天数",
                                         "利息", "利率来源"], seg_rows, {9: 56}, money_cols=(5, 8))
    ws = wb["分段明细"]
    for r in range(2, ws.max_row + 1):
        for c in (2, 3):
            ws.cell(r, c).number_format = "yyyy-mm-dd"

    app_rows = []
    for _, apps, _ in results:
        for x in apps:
            app_rows.append([x["no"], x["date"], x["amount"], x["to_interest"], x["to_principal"], x["over"] or None,
                             x["principal_after"], x["unpaid_after"]])
    sheet(wb.create_sheet(), "还款冲抵", ["编号", "还款日", "还款金额", "冲抵利息", "冲抵本金", "多还", "冲抵后本金",
                                         "冲抵后未付利息"], app_rows, money_cols=(3, 4, 5, 6, 7, 8))
    ws = wb["还款冲抵"]
    for r in range(2, ws.max_row + 1):
        ws.cell(r, 2).number_format = "yyyy-mm-dd"

    lrows = [[eff, rate, lpr.label(eff)] for eff, rate in lpr.table]
    sheet(wb.create_sheet(), "利率表", ["起用日", "年利率%", "类型"], lrows)
    ws = wb["利率表"]
    for r in range(2, ws.max_row + 1):
        ws.cell(r, 1).number_format = "yyyy-mm-dd"

    ws = wb.create_sheet("说明")
    lines = [
        f"数据来源：{title_src}",
        f"年基准天数：{opt['basis']}；天数口径：{'算头又算尾（截止日当天计息）' if opt['inclusive'] else '算头不算尾（起算日当天计息、截止日当天不计）'}",
        f"还款冲抵：{'先息后本（民法典第 561 条：费用、利息、主债务）' if opt['order'] == 'interest-first' else '先本后息（按约定）'}",
        f"LPR：{'固定取起算日的 LPR' if opt['lpr_fixed'] else '按调整日分段计息'}；{'自备利率表' if lpr.custom else '内置一年期 LPR 表，公布当日起适用'}"
        + ("（已按 --lpr-next-day 改成公布次日起适用）" if lpr.next_day else ""),
        "公式：固定年利率 / LPR：利息 = 本金 × 年利率 × 天数 ÷ 年基准天数；日万分之 k：利息 = 本金 × k ÷ 10000 × 天数；违约金 = 本金 × 比例（一次性）。",
        "每段利息四舍五入到分；未付利息不再计息（不计复利）。",
        DISCLAIM,
    ]
    for t in lines:
        ws.append([t])
    ws.column_dimensions["A"].width = 120
    wb.save(str(out))


def write_docx(out, results, opt, lpr, title_src):
    from docx import Document
    from docx.shared import Pt

    doc = Document()
    st = doc.styles["Normal"]
    st.font.size = Pt(10.5)
    try:
        from docx.oxml.ns import qn
        st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    except Exception:  # noqa: BLE001
        pass
    doc.add_heading("逾期利息与违约金计算说明", 0)
    doc.add_paragraph(f"数据来源：{title_src}　计算日期：{date.today().isoformat()}")

    doc.add_heading("一、计算结果", 1)
    t = doc.add_table(rows=1, cols=8)
    t.style = "Table Grid"
    for c, h in zip(t.rows[0].cells, ["编号", "债务人", "本金", "计息区间", "方式", "应计利息/违约金", "已还", "尚欠合计"]):
        c.text = h
    tot_acc = tot_owe = 0.0
    for _, _, s in results:
        c = t.add_row().cells
        vals = [s["no"], s["who"], money(s["principal"]), f"{fmt_d(s['start'])} 至 {fmt_d(s['until'])}（{s['days']} 天）",
                f"{s['method']} {s['param']}", money(s["accrued"]), money(s["paid"]), money(s["owe"])]
        for cell, v in zip(c, vals):
            cell.text = str(v)
        tot_acc += s["accrued"]
        tot_owe += s["owe"]
    doc.add_paragraph(f"合计应计利息/违约金 {money(r2(tot_acc))} 元，尚欠本息合计 {money(r2(tot_owe))} 元。")
    for _, _, s in results:
        if s["over"]:
            doc.add_paragraph(f"{s['no']}：{s['over']}。", style="List Bullet")

    doc.add_heading("二、计算方法和公式", 1)
    for x in [
        "计息天数按实际天数；" + ("算头又算尾，截止日当天也计息。" if opt["inclusive"]
                          else "算头不算尾：起算日当天计息，截止日当天不计，天数 = 截止日 − 起算日。"),
        "填的是到期日的，按到期日次日起算逾期。",
        f"年基准天数取 {opt['basis']} 天。司法实践中 360 天和 365 天都常见，按合同约定和判决口径选。",
        "固定年利率：利息 = 本金 × 年利率 × 天数 ÷ 年基准天数。",
        "LPR 倍数：年利率 = 一年期 LPR × 倍数，利息 = 本金 × 年利率 × 天数 ÷ 年基准天数；"
        + ("固定取起算日当时的 LPR。" if opt["lpr_fixed"] else "LPR 在计息期间调整的，按调整日分段计息。"),
        "日万分之 k：利息 = 本金 × k ÷ 10000 × 天数（与年基准天数无关）。",
        "违约金：违约金 = 本金 × 约定比例，一次性计；设了上限的，利息或违约金累计不超过 本金 × 上限比例。",
        "部分还款：还款日前的利息先算到还款日，再按" +
        ("「先息后本」冲抵：先抵未付利息，再抵本金；之后按剩余本金继续计息。" if opt["order"] == "interest-first"
         else "「先本后息」冲抵：先抵本金，再抵未付利息；之后按剩余本金继续计息。"),
        "每段利息四舍五入到分；未付利息不再计息（不计复利）。",
    ]:
        doc.add_paragraph(x, style="List Bullet")

    doc.add_heading("三、LPR 口径", 1)
    if lpr.custom:
        doc.add_paragraph("本次使用用户提供的利率表（见 Excel「利率表」）。")
    else:
        doc.add_paragraph("一年期 LPR 由全国银行间同业拆借中心每月 20 日（遇节假日顺延）公布。本计算按"
                          + ("公布次日起适用新利率。" if lpr.next_day else "公布当日起适用新利率（即生效日 = 公布日）；合同或判决约定次日起适用的，加 --lpr-next-day。")
                          + " 2019-08-20 之前按人民银行一年期贷款基准利率 4.35%。" + LPR_NOTE)
        t = doc.add_table(rows=1, cols=2)
        t.style = "Table Grid"
        t.rows[0].cells[0].text = "公布日"
        t.rows[0].cells[1].text = "一年期 LPR"
        for eff, r in LPR_1Y:
            c = t.add_row().cells
            c[0].text = eff.isoformat()
            c[1].text = pct(r)

    doc.add_heading("四、依据", 1)
    for x in [
        "《民法典》第五百六十一条：债务人除主债务之外还应当支付利息和实现债权的有关费用，给付不足以清偿全部债务的，"
        "除当事人另有约定外，按实现债权的有关费用、利息、主债务的顺序履行。",
        "《最高人民法院关于审理民间借贷案件适用法律若干问题的规定》：约定利率超过合同成立时一年期贷款市场报价利率四倍的，超过部分不予支持。",
        "《民法典》第五百八十五条：约定的违约金过分高于造成的损失的，当事人可以请求人民法院或者仲裁机构适当减少。",
        "买卖合同没有约定逾期付款违约金的，司法实践中常以同期 LPR 为基础加计 30%–50% 计算（可用 1.3 或 1.5 倍试算）。",
    ]:
        doc.add_paragraph(x, style="List Bullet")

    doc.add_heading("五、声明", 1)
    doc.add_paragraph("本计算仅供参考，不构成法律意见。利率、起算日、截止日、冲抵顺序和是否受司法保护，"
                      "以合同约定、生效裁判文书和律师意见为准；实现债权的费用（诉讼费、律师费等）未计入。")
    doc.save(str(out))


# ---------- 命令 ----------

def make_lpr(a):
    if getattr(a, "lpr_table", None):
        return Lpr(load_lpr_table(a.lpr_table), a.lpr_next_day, custom=True)
    return Lpr(LPR_1Y, a.lpr_next_day)


def opts(a):
    if a.basis not in (360, 365):
        raise hk.UserError("--basis 只能是 360 或 365")
    return {"basis": a.basis, "order": a.order, "lpr_fixed": a.lpr_fixed, "inclusive": a.inclusive}


def single_debt(a):
    flags = [(m, getattr(a, m)) for m in ("lpr", "rate", "daily", "penalty") if getattr(a, m) is not None]
    if len(flags) != 1:
        raise hk.UserError("单笔计算要且只能给一种方式：--lpr 倍数 / --rate 年利率 / --daily 万分之几 / --penalty 比例")
    m, k = flags[0]
    if k <= 0:
        raise hk.UserError(f"--{m} 要大于 0")
    if a.principal is None or a.principal <= 0:
        raise hk.UserError("--principal 本金要大于 0")
    if not a.date_from:
        raise hk.UserError("单笔计算要给 --from 起算日")
    s = cli_date(a.date_from, "--from")
    u = cli_date(a.until, "--until") if a.until else date.today()
    if u < s:
        raise hk.UserError(f"截止日 {u} 早于起算日 {s}")
    pays = []
    for p in a.pay or []:
        mm = re.fullmatch(r"\s*([^=:：]+)[=:：]\s*([\d.,]+)\s*", p)
        if not mm:
            raise hk.UserError(f"--pay 写成 2025-06-01=20000，现在是「{p}」")
        pd = cli_date(mm.group(1), "--pay")
        amt = to_num(mm.group(2))
        if pd < s:
            raise hk.UserError(f"还款日 {pd} 早于起算日 {s}")
        pays.append((pd, amt, None))
    d = {"no": "单笔", "who": a.who or "", "principal": a.principal, "start": s, "until": u, "method": m,
         "param": k, "contract": cli_date(a.contract_date, "--contract-date") if a.contract_date else None,
         "cap": a.cap}
    return d, pays


def cmd_calc(a):
    lpr = make_lpr(a)
    opt = opts(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    results = []
    if a.file:
        f, sheet, cols, debts, pays, prob, pay_src = load_table(a, lpr)
        src = f"{f.name} · {sheet}" + (f"；还款记录 {pay_src}" if pays else "")
        bad = [p for p in prob if p[0] == "✘"]
        print(f"读到 {len(debts)} 笔欠款（{f.name}「{sheet}」），{len(pays)} 笔还款")
        print("认出列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
        for d in debts:
            if not d["ok"]:
                continue
            dp = [(p[1], p[2], p[3]) for p in pays if p[0] == d["no"]]
            results.append(calc_debt(d, dp, opt, lpr))
        skipped = [d for d in debts if not d["ok"]]
        if skipped:
            print(f"⚠ 跳过 {len(skipped)} 笔有问题的：" + "、".join(d["no"] for d in skipped) + "（跑 check 看原因）")
        if bad:
            print(f"⚠ 数据有 {len(bad)} 处必须改的问题，跑 check 看详情")
    else:
        d, pays = single_debt(a)
        results.append(calc_debt(d, pays, opt, lpr))
        src = "命令行单笔"
    if not results:
        raise hk.UserError("没有能算的欠款：先跑 check 把 ✘ 改掉")

    print(f"\n年基准 {opt['basis']} 天　冲抵 {'先息后本' if opt['order'] == 'interest-first' else '先本后息'}　"
          f"LPR {'固定取起算日' if opt['lpr_fixed'] else '分段'}\n")
    for segs, apps, s in results:
        print(f"【{s['no']}】{s['who']}　本金 {money(s['principal'])}　{fmt_d(s['start'])} 至 {fmt_d(s['until'])}"
              f"（{s['days']} 天）　{s['method']} {s['param']}")
        for g in segs:
            if g["days"] is None:
                print(f"    违约金 {money(g['interest'])}　{g['note']}")
            else:
                print(f"    {fmt_d(g['a'])} ~ {fmt_d(g['b'])}　{g['days']:>4} 天　本金 {money(g['principal'])}　"
                      f"年 {pct(g['rate'])}　利息 {money(g['interest'])}")
        for x in apps:
            print(f"    还款 {fmt_d(x['date'])} {money(x['amount'])} → 抵息 {money(x['to_interest'])}，"
                  f"抵本 {money(x['to_principal'])}，剩本金 {money(x['principal_after'])}")
        print(f"    应计 {money(s['accrued'])}　已还 {money(s['paid'])}　尚欠本金 {money(s['principal_left'])}"
              f" + 利息 {money(s['unpaid'])} = {money(s['owe'])}")
        if s["over"]:
            print(f"    ⚠ {s['over']}")
        for n in s["notes"]:
            print(f"    · {n}")
    tot = r2(sum(s["accrued"] for _, _, s in results))
    print(f"\n合计应计利息/违约金 {money(tot)}，尚欠合计 {money(r2(sum(s['owe'] for _, _, s in results)))}")

    xlsx = hk.new_path(out_dir / "利息计算.xlsx")
    write_xlsx(xlsx, results, opt, lpr, src)
    print(f"\n✔ {xlsx}（每笔汇总、分段明细、还款冲抵、利率表、说明）")
    try:
        docx = hk.new_path(out_dir / "计算说明.docx")
        write_docx(docx, results, opt, lpr, src)
        print(f"✔ {docx}（方法、公式、LPR 口径、依据、声明）")
    except ImportError:
        print("⚠ python-docx 没装，计算说明.docx 没出：pip install -r requirements.txt")
    print(DISCLAIM)
    return 0


def cmd_check(a):
    lpr = make_lpr(a)
    f, sheet, cols, debts, pays, prob, pay_src = load_table(a, lpr)
    print(f"欠款数据检查：{f.name}（工作表「{sheet}」）　{len(debts)} 笔欠款　{len(pays)} 笔有效还款")
    print("认出列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    if "until" not in cols:
        print(f"  · 没有截止日列：全部算到 {a.until or date.today().isoformat()}（--until 可改）")
    print()
    groups = [("✘", "必须改：不改这几笔算不了或算错"), ("⚠", "留意：利率偏高、超司法保护上限、编号重复"),
              ("·", "看情况")]
    for tag, head in groups:
        xs = [p for p in prob if p[0] == tag]
        print(f"{tag} {head}（{len(xs)}）")
        for i, (_, no, rn, what, fix) in enumerate(xs, 1):
            print(f"  {i}. {no}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")
        print()
    nb = sum(1 for p in prob if p[0] == "✘")
    print(f"合计：✘ {nb} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条，· {sum(1 for p in prob if p[0] == '·')} 条")
    print("先把 ✘ 改掉再跑 calc；有 ✘ 的那几笔 calc 会跳过。" if nb else "✘ 没有；可以跑 calc。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "欠款表.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "欠款表.xlsx"
    out = hk.new_path(out)
    D = date.fromisoformat
    debts = [
        # 编号, 债务人, 本金, 起算日, 到期日, 截止日, 计息方式, 参数, 合同成立日, 上限
        ("D01", "华东机械", 100000, D("2026-01-01"), None, D("2026-07-01"), "固定年利率", "6%", None, None),
        ("D02", "南方电子", 100000, D("2024-06-01"), None, D("2024-12-01"), "LPR", "1倍", None, None),
        ("D03", "恒信装备", 250000, None, D("2025-02-28"), D("2026-12-06"), "LPR", "1.5倍", None, None),
        ("D04", "张某", 50000, D("2025-01-10"), None, D("2026-06-30"), "日万分之", "5", D("2024-12-01"), None),
        ("D05", "远达自动化", 80000, None, D("2025-09-30"), None, "违约金", "20%", None, 30),
        ("D06", "李某", 200000, D("2024-03-01"), None, D("2026-03-01"), "年利率", "15%", D("2024-02-20"), None),
        ("D07", "金泰精密", 120000, D("2025-06-01"), None, D("2026-11-30"), "LPR", "4.5", None, None),
        ("D08", "新元重工", 60000, D("2025-04-01"), None, D("2026-10-31"), "固定年利率", 0.08, None, None),
        # 故意留的问题
        ("D09", "宏达商贸", 30000, D("2026-05-01"), None, D("2026-03-01"), "固定年利率", "6%", None, None),
        ("D10", "顺风物流", 0, D("2025-08-01"), None, D("2026-08-01"), "LPR", "1", None, None),
        ("D11", "博远科技", 45000, D("2025-07-01"), None, D("2026-07-01"), "按季加收", "2", None, None),
        ("D12", "利华包装", 70000, D("2025-05-15"), None, D("2026-05-15"), "日万分之", None, None, None),
    ]
    pays = [
        ("D03", D("2025-10-15"), 50000),
        ("D03", D("2026-06-30"), 80000),
        ("D04", D("2025-07-10"), 20000),
        ("D06", D("2025-03-01"), 30000),
        ("D08", D("2026-01-20"), 20000),
        # 故意留的问题
        ("D07", D("2025-05-20"), 10000),     # 还款日早于起算日
        ("D99", D("2026-02-01"), 5000),      # 编号找不到
    ]
    wb = Workbook()
    ws = wb.active
    ws.title = "欠款表"
    head = ["编号", "债务人", "本金", "起算日", "到期日", "截止日", "计息方式", "参数", "合同成立日", "上限（本金%）"]
    ws.append(head)
    for r in debts:
        ws.append(list(r))
    ws2 = wb.create_sheet("还款记录")
    ws2.append(["编号", "还款日", "金额"])
    for r in pays:
        ws2.append(list(r))
    for w in (ws, ws2):
        for c in w[1]:
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DCE6F1")
        for i in range(1, w.max_column + 1):
            w.column_dimensions[get_column_letter(i)].width = 14
        for row in w.iter_rows(min_row=2):
            for c in row:
                if isinstance(c.value, date):
                    c.number_format = "yyyy-mm-dd"
    wb.save(str(out))
    print(f"✔ 示例表：{out}")
    print("  「欠款表」12 笔：D01 固定年利率 6%（手算核对用）、D02 LPR 1 倍跨两次调整、D03 填到期日 + 两笔部分还款、")
    print("  D04 日万分之 5、D05 违约金 20% 封顶 30%、D06 年利率 15%（超 4 倍 LPR）、D07 LPR 4.5 倍、D08 年利率 8%；")
    print("  「还款记录」7 笔。")
    print("  故意留了 6 处问题：D09 截止日早于起算日、D10 本金为 0、D11 计息方式「按季加收」认不出、")
    print("  D12 参数没填、D07 一笔还款早于起算日、还款编号 D99 在欠款表里找不到。")
    print("\n接着跑：check 欠款表.xlsx　和　calc 欠款表.xlsx --basis 360")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读欠款表、能写利息计算 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx  # noqa: F401
        print("python-docx 已装：能出计算说明 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：计算说明.docx 出不了，运行 pip install -r requirements.txt")
    print(f"内置一年期 LPR {len(LPR_1Y)} 条：{LPR_1Y[0][0]} {pct(LPR_1Y[0][1])} 至 {LPR_1Y[-1][0]} {pct(LPR_1Y[-1][1])}。{LPR_NOTE}")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def add_common(c):
    c.add_argument("--until", help="截止日（表里截止日空着的用它，默认今天）")
    c.add_argument("--basis", type=int, default=360, help="年基准天数 360 或 365（默认 360）")
    c.add_argument("--order", choices=["interest-first", "principal-first"], default="interest-first",
                   help="还款冲抵顺序：先息后本（默认）或先本后息")
    c.add_argument("--lpr-fixed", action="store_true", help="LPR 固定取起算日那天的，不分段")
    c.add_argument("--lpr-table", help="自备利率表（两列：生效日、利率），覆盖内置 LPR")
    c.add_argument("--lpr-next-day", action="store_true", help="LPR 改成公布次日起适用（默认公布当日起）")
    c.add_argument("--inclusive", action="store_true", help="算头又算尾：截止日当天也计息")
    c.add_argument("--cap", type=float, help="利息/违约金上限，占本金的百分比，如 30")


def main(argv=None):
    p = argparse.ArgumentParser(prog="li.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("calc", help="算逾期利息/违约金，出利息计算 Excel 和计算说明 Word")
    c.add_argument("file", nargs="?", help="欠款表（不给就按命令行单笔算）")
    c.add_argument("--sheet", help="Excel 里哪张是欠款表")
    c.add_argument("--repay", help="单独的还款记录文件（编号、还款日、金额）")
    c.add_argument("--method-default", help="表里计息方式空着时用哪种")
    c.add_argument("--principal", type=float, help="单笔：本金")
    c.add_argument("--from", dest="date_from", help="单笔：起算日（当天起计息）")
    c.add_argument("--lpr", type=float, help="单笔：LPR 倍数，如 1.5")
    c.add_argument("--rate", type=float, help="单笔：固定年利率%，如 6")
    c.add_argument("--daily", type=float, help="单笔：日万分之几，如 5")
    c.add_argument("--penalty", type=float, help="单笔：违约金占本金的%，如 20")
    c.add_argument("--pay", action="append", help="单笔：还款，写成 2025-06-01=20000，可写多次")
    c.add_argument("--contract-date", help="单笔：合同成立日（核对 4 倍 LPR 上限用，默认起算日）")
    c.add_argument("--who", help="单笔：债务人")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    add_common(c)
    c = s.add_parser("check", help="查欠款表：日期倒挂、本金、还款对不上、计息方式和参数")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--repay")
    c.add_argument("--method-default")
    add_common(c)
    c = s.add_parser("sample", help="造一份 12 笔欠款 + 7 笔还款的示例表，故意留 6 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"calc": cmd_calc, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
