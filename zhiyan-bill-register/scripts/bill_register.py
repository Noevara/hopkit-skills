"""票据登记簿：读票据登记表（票据号、类型 支票/银行承兑汇票/商业承兑汇票、出票日、到期日、
金额、出票人、收款人、背书次数、状态、贴现日、贴现率），算在库金额（在库 + 已背书）、已贴现、
在外合计、贴现利息、逾期未兑付和未来 6 个月的到期分布，标出周末到期顺延到下一工作日的票据，
查票据号重复、到期日早于出票日、金额不是正数、已兑付却填了贴现、状态为空；
出票据登记簿 Excel、到期日历 Excel 和风险清单 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("票据登记簿只按表里的登记算：票据真伪、背书连续性、票据权利时效要拿票面原件和银行查询结果核对；"
            "贴现利息按登记的年贴现率和 360 天折算，实际以银承贴现凭证为准。")

MONTHS_AHEAD = 6      # 到期分布看未来几个月
DISCOUNT_BASIS = 360  # 贴现利息按一年多少天折算
CENT = Decimal("0.01")

# ---------- 表头 ----------

BILL_ALIASES = {
    "no": ("票据号", "票号", "票据编号", "票据号码", "号码", "单据号", "支票号"),
    "kind": ("票据类型", "类型", "种类", "票据种类", "票种"),
    "issue": ("出票日", "出票日期", "签发日", "签发日期", "开票日", "开票日期"),
    "due": ("到期日", "到期日期", "承兑到期日", "付款日", "兑付日", "到期"),
    "amount": ("金额", "票面金额", "面值", "票面", "票据金额", "金额（元）"),
    "drawer": ("出票人", "出票单位", "开票人", "付款人", "出票方"),
    "payee": ("收款人", "收款单位", "收票人", "收款方"),
    "endorse": ("背书次数", "背书", "转让次数", "已背书次数"),
    "status": ("状态", "票据状态", "当前状态", "使用状态"),
    "disc_date": ("贴现日", "贴现日期", "办理贴现日"),
    "disc_rate": ("贴现率", "贴现利率", "年利率", "利率", "贴现年利率"),
    "note": ("备注", "说明"),
}
BILL_ORDER = ["no", "kind", "issue", "due", "amount", "drawer", "payee", "endorse",
              "status", "disc_date", "disc_rate", "note"]
BILL_NAME = {"no": "票据号", "kind": "类型", "issue": "出票日", "due": "到期日",
             "amount": "金额", "drawer": "出票人", "payee": "收款人",
             "endorse": "背书次数", "status": "状态", "disc_date": "贴现日",
             "disc_rate": "贴现率", "note": "备注"}

ST_IN = ("在库", "库存", "在手", "未使用", "持有", "未到期")
ST_END = ("已背书", "背书", "背书转让", "已转让", "已背书转让")
ST_DISC = ("已贴现", "贴现", "已办理贴现", "已贴")
ST_PAID = ("已兑付", "兑付", "已付款", "已收款", "已结算", "已到期兑付", "已入账")
ST_RET = ("退票", "已退票", "拒付", "被拒付", "退票中")
ST_VOID = ("作废", "已作废", "注销", "已注销", "撤销")

TYPE_CHECK = ("支票", "现金支票", "转账支票", "银行支票")
TYPE_BA = ("银行承兑汇票", "银承", "银票", "银行承兑", "银行承兑票据", "银行承兑汇票（电）")
TYPE_CA = ("商业承兑汇票", "商承", "商票", "商业承兑", "商业承兑票据")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)
WK = "一二三四五六日"

STATUS_ORDER = ["在库", "已背书", "已贴现", "已兑付", "退票", "作废", "认不出"]
TYPE_ORDER = ["支票", "银行承兑汇票", "商业承兑汇票", "认不出"]


# ---------- 文本工具 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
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


def score_bill(cols):
    if "no" not in cols:
        return -1
    if "amount" not in cols and "due" not in cols:
        return -1
    return (len(cols) + (3 if "due" in cols else 0) + (2 if "amount" in cols else 0)
            + (2 if "status" in cols else 0) + (1 if "kind" in cols else 0))


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, BILL_ALIASES, BILL_ORDER)
        sc = score_bill(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


# ---------- 读文件 ----------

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


# ---------- 日期和金额 ----------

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


def to_dec(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip()
    for ch in ("￥", "¥", "元", "RMB", "rmb", ",", "，", " ", " ", "　"):
        s = s.replace(ch, "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    try:
        x = Decimal(s)
    except InvalidOperation:
        return None
    return -x if neg else x


def parse_rate(v):
    """贴现率统一换成百分数：3.6、3.6%、0.036 都算 3.6（%）。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float, Decimal)):
        x = Decimal(str(v))
    else:
        s = str(v).strip().replace("％", "%").replace(" ", "")
        s = s.replace("百分之", "").rstrip("%").rstrip("个点")
        if not s:
            return None
        try:
            x = Decimal(s)
        except InvalidOperation:
            return None
    if x < 0:
        return None
    return x if x > 1 else x * 100


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def dsum(xs):
    t = Decimal("0")
    for x in xs:
        if x is not None:
            t += x
    return q(t)


def money(x):
    if x is None:
        return "—"
    return f"{x:,.2f}"


def fmt_d(d):
    return d.isoformat() if d else ""


def wk(d):
    return "星期" + WK[d.weekday()] if d else ""


def next_workday(d):
    if not d or d.weekday() < 5:
        return None
    return d + timedelta(days=7 - d.weekday())


def pct(x):
    if x is None:
        return "—"
    return f"{x.normalize():f}%"


# ---------- 解析 ----------

def cell(r, cols, role):
    i = cols.get(role)
    if i is None or i >= len(r):
        return None
    return r[i]


def s_of(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).replace(" ", " ").strip()


def norm_status(v):
    s = norm(v)
    if not s:
        return ""
    for name, keys in (("在库", ST_IN), ("已背书", ST_END), ("已贴现", ST_DISC),
                       ("已兑付", ST_PAID), ("退票", ST_RET), ("作废", ST_VOID)):
        if s == norm(name) or any(norm(k) == s for k in keys):
            return name
    for name, keys in (("在库", ST_IN), ("已背书", ST_END), ("已贴现", ST_DISC),
                       ("已兑付", ST_PAID), ("退票", ST_RET), ("作废", ST_VOID)):
        if any(norm(k) in s for k in keys):
            return name
    return "认不出"


def norm_type(v):
    s = norm(v)
    if not s:
        return ""
    if any(norm(k) == s for k in TYPE_CHECK):
        return "支票"
    if any(norm(k) == s for k in TYPE_BA):
        return "银行承兑汇票"
    if any(norm(k) == s for k in TYPE_CA):
        return "商业承兑汇票"
    if any(norm(k) in s for k in TYPE_BA):
        return "银行承兑汇票"
    if any(norm(k) in s for k in TYPE_CA):
        return "商业承兑汇票"
    if "支票" in s:
        return "支票"
    return "认不出"


def parse_bills(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(s_of(x) for x in r):
            continue
        end_raw = cell(r, cols, "endorse")
        endors = None
        if end_raw is not None and s_of(end_raw):
            x = to_dec(end_raw)
            if x is not None and x >= 0:
                endors = int(x)
        out.append({
            "row": i + 1,
            "no": s_of(cell(r, cols, "no")),
            "kind_raw": s_of(cell(r, cols, "kind")),
            "kind": norm_type(cell(r, cols, "kind")),
            "issue": parse_date(cell(r, cols, "issue")),
            "due": parse_date(cell(r, cols, "due")),
            "amount": to_dec(cell(r, cols, "amount")),
            "drawer": s_of(cell(r, cols, "drawer")),
            "payee": s_of(cell(r, cols, "payee")),
            "endorse": endors,
            "status_raw": s_of(cell(r, cols, "status")),
            "status": norm_status(cell(r, cols, "status")),
            "disc_date": parse_date(cell(r, cols, "disc_date")),
            "disc_rate": parse_rate(cell(r, cols, "disc_rate")),
            "note": s_of(cell(r, cols, "note")),
            "raw": {"issue": cell(r, cols, "issue"), "due": cell(r, cols, "due"),
                    "amount": cell(r, cols, "amount"), "disc_date": cell(r, cols, "disc_date"),
                    "disc_rate": cell(r, cols, "disc_rate")},
        })
    return out


# ---------- 计算 ----------

def month_add(y, m, k):
    m2 = m - 1 + k
    return y + m2 // 12, m2 % 12 + 1


def analyze(bills, today, months_ahead=MONTHS_AHEAD, basis=DISCOUNT_BASIS):
    rows = []
    problems = []

    def add(lv, who, row, what, fix):
        problems.append({"lv": lv, "who": who, "row": row, "what": what, "fix": fix})

    seen = {}
    dup = {}
    for b in bills:
        if b["no"]:
            dup[b["no"]] = dup.get(b["no"], 0) + 1
            seen.setdefault(b["no"], []).append(b["row"])
    flagged = set()
    for b in bills:
        who = b["no"] or "（没写票据号）"
        valid = True
        b["active"] = b["status"] in ("在库", "已背书")
        b["disc_interest"] = None
        b["overdue"] = None
        b["defer"] = None

        if not b["no"]:
            add("⚠", who, b["row"], "票据号空着", "补上票据号：查重、对账、去银行查询都靠它")
            valid = False
        elif dup.get(b["no"], 0) > 1:
            valid = False
            if b["no"] not in flagged:
                flagged.add(b["no"])
                rws = "、".join(str(x) for x in seen[b["no"]])
                add("✘", who, b["row"],
                    f"票据号「{b['no']}」重复 {dup[b['no']]} 次（第 {rws} 行）",
                    "把重复的那张票删掉或者改成正确的票据号；票号重复时分不清是哪一张，"
                    "这两行都不计入在库合计，改对之后再跑")

        if b["amount"] is None:
            add("✘", who, b["row"],
                f"金额认不出：{s_of(b['raw']['amount']) or '（空）'}",
                "票面金额只写数字（500000 或 500,000.00）")
            valid = False
        elif b["amount"] <= 0:
            add("✘", who, b["row"], f"金额是 {money(b['amount'])}，不是正数",
                "票面金额一律写正数；0 或负数说明这张票没填全或者填错了")
            valid = False

        if b["issue"] is None or b["due"] is None:
            add("✘", who, b["row"],
                f"出票日或到期日认不出：{s_of(b['raw']['issue']) or '（空）'} / "
                f"{s_of(b['raw']['due']) or '（空）'}",
                "日期写 2026-12-05、2026/12/5、2026年12月5日 或 Excel 日期；"
                "算到期分布、逾期和贴现天数都要它")
            valid = False
        elif b["due"] < b["issue"]:
            add("✘", who, b["row"],
                f"到期日 {fmt_d(b['due'])} 早于出票日 {fmt_d(b['issue'])}",
                "票据到期日一定在出票日之后；支票见票即付的，到期日写出票日后 10 天内的提示付款日")
            valid = False

        if not b["status_raw"]:
            add("⚠", who, b["row"], "状态空着",
                "写清楚是在库、已背书、已贴现、已兑付、退票还是作废；"
                "状态决定这张票算不算在库，空着在库金额就没法算")
        elif b["status"] == "认不出":
            add("⚠", who, b["row"], f"状态「{b['status_raw']}」认不出",
                "只能写：在库、已背书、已贴现、已兑付、退票、作废")
        if not b["kind_raw"]:
            add("⚠", who, b["row"], "票据类型空着", "写支票、银行承兑汇票或商业承兑汇票：按类型汇总要看它")
        elif b["kind"] == "认不出":
            add("⚠", who, b["row"], f"票据类型「{b['kind_raw']}」认不出",
                "只能写：支票、银行承兑汇票、商业承兑汇票")

        has_disc = b["disc_date"] is not None or b["disc_rate"] is not None
        if b["status"] == "已兑付" and has_disc:
            add("✘", who, b["row"], "已经兑付的票还填了贴现日和贴现率",
                "兑付的票不该再算贴现：把贴现日、贴现率清空，或者状态改成已贴现")
        if b["status"] == "已贴现":
            if b["disc_date"] is None:
                add("✘", who, b["row"], "状态是已贴现，但没填贴现日",
                    "补上贴现日：贴现利息 = 金额 × 贴现率 × （到期日 − 贴现日）/ 360")
            if b["disc_rate"] is None:
                add("✘", who, b["row"], "状态是已贴现，但没填贴现率",
                    "补上年贴现率（如 3.6% 或 0.036）：没利率算不出贴现利息")
        if b["status"] == "已背书" and not b["endorse"]:
            add("⚠", who, b["row"], "状态是已背书，但背书次数是 0 或空着",
                "补上背书次数：背书链条不连续，到期被拒付时很难追索前手")

        if b["amount"] and b["amount"] > 0 and b["due"] and b["issue"] and b["due"] >= b["issue"]:
            nd = next_workday(b["due"])
            if nd and b["active"]:
                b["defer"] = nd
                add("·", who, b["row"],
                    f"到期日 {fmt_d(b['due'])}（{wk(b['due'])}）是周末，按下一工作日 {fmt_d(nd)} 提示付款",
                    "法定节假日顺延还要看当地清算安排：把日历上的提示付款日往后挪，别等到期当天才去")
            if b["status"] in ("在库", "已背书") and b["due"] < today:
                b["overdue"] = (today - b["due"]).days
                add("⚠", who, b["row"],
                    f"到期日 {fmt_d(b['due'])} 已过 {b['overdue']} 天，状态还是{b['status']}",
                    "赶紧去银行提示付款或追索前手；超过票据权利时效（支票 6 个月、汇票 2 年）就麻烦了")
            if b["status"] == "已贴现" and b["disc_date"] and b["disc_rate"] is not None:
                days = (b["due"] - b["disc_date"]).days
                if days < 0:
                    add("⚠", who, b["row"],
                        f"贴现日 {fmt_d(b['disc_date'])} 晚于到期日 {fmt_d(b['due'])}",
                        "贴现不可能在到期之后办：核对贴现日，多半是记成了到期后的托收日")
                elif b["amount"] > 0:
                    b["disc_interest"] = q(b["amount"] * b["disc_rate"] / Decimal("100")
                                           * Decimal(days) / Decimal(basis))
                    b["disc_days"] = days

        b["valid"] = valid
        b["exposure"] = bool(valid and (b["active"] or b["status"] == "已贴现"))
        rows.append(b)

    counts, amounts = {}, {}
    for k in STATUS_ORDER:
        counts[k] = 0
        amounts[k] = Decimal("0")
    for b in rows:
        key = b["status"] if b["status"] else "认不出"
        counts[key] = counts.get(key, 0) + 1
        if b["amount"] and b["amount"] > 0:
            amounts[key] = amounts.get(key, Decimal("0")) + b["amount"]
    amounts = {k: q(v) for k, v in amounts.items()}

    in_hand = dsum(b["amount"] for b in rows if b["valid"] and b["active"] and b["amount"])
    excluded = [b for b in rows if not b["valid"] and b["active"]]
    excluded_amt = dsum(b["amount"] for b in excluded if b["amount"] and b["amount"] > 0)
    disc = dsum(b["amount"] for b in rows if b["valid"] and b["status"] == "已贴现" and b["amount"])
    face = dsum(b["amount"] for b in rows if b["amount"] and b["amount"] > 0)
    interest = dsum(b["disc_interest"] for b in rows)
    overdue_rows = [b for b in rows if b["overdue"] is not None]
    overdue_amt = dsum(b["amount"] for b in overdue_rows)

    # 到期分布
    y0, m0 = today.year, today.month
    buckets = [("已过到期日", None)]
    for k in range(months_ahead):
        yy, mm = month_add(y0, m0, k)
        buckets.append((f"{yy}-{mm:02d}", (yy, mm)))
    buckets.append((f"{months_ahead} 个月以上", "far"))
    dist = {name: {"n": 0, "amt": Decimal("0"), "n_active": 0, "amt_active": Decimal("0"),
                   "n_disc": 0, "amt_disc": Decimal("0"), "defer": 0} for name, _ in buckets}
    bad_dist = {"n": 0, "amt": Decimal("0")}
    for b in rows:
        if not b["due"] or not b["issue"] or b["due"] < b["issue"]:
            bad_dist["n"] += 1
            bad_dist["amt"] += b["amount"] if b["amount"] and b["amount"] > 0 else Decimal("0")
            continue
        due = b["due"]
        key = None
        if due < today:
            key = "已过到期日"
        else:
            for k in range(months_ahead):
                yy, mm = month_add(y0, m0, k)
                if due.year == yy and due.month == mm:
                    key = f"{yy}-{mm:02d}"
                    break
            if key is None:
                key = f"{months_ahead} 个月以上"
        d = dist[key]
        amt = b["amount"] if b["amount"] and b["amount"] > 0 else Decimal("0")
        d["n"] += 1
        d["amt"] += amt
        if b["valid"] and b["active"]:
            d["n_active"] += 1
            d["amt_active"] += amt
        if b["valid"] and b["status"] == "已贴现":
            d["n_disc"] += 1
            d["amt_disc"] += amt
        if b["defer"]:
            d["defer"] += 1
    for d in dist.values():
        for k in ("amt", "amt_active", "amt_disc"):
            d[k] = q(d[k])

    by_type, by_status = {}, {}
    for b in rows:
        key = b["kind"] or "认不出"
        t = by_type.setdefault(key, {"n": 0, "amt": Decimal("0"), "hand": Decimal("0"),
                                     "disc": Decimal("0"), "paid": Decimal("0")})
        t["n"] += 1
        amt = b["amount"] if b["amount"] and b["amount"] > 0 else Decimal("0")
        t["amt"] += amt
        if b["valid"] and b["active"]:
            t["hand"] += amt
        elif b["valid"] and b["status"] == "已贴现":
            t["disc"] += amt
        elif b["valid"] and b["status"] == "已兑付":
            t["paid"] += amt
    for t in by_type.values():
        for k in ("amt", "hand", "disc", "paid"):
            t[k] = q(t[k])

    for b in rows:
        key = b["status"] or "认不出"
        s = by_status.setdefault(key, {"n": 0, "amt": Decimal("0")})
        s["n"] += 1
        s["amt"] += b["amount"] if b["amount"] and b["amount"] > 0 else Decimal("0")
    for s in by_status.values():
        s["amt"] = q(s["amt"])

    # 风险分类汇总
    risk = {}
    for p in problems:
        r = risk.setdefault(p["what"][:14], {"lv": p["lv"], "n": 0, "amt": Decimal("0")})
        r["n"] += 1
        for b in rows:
            if b["row"] == p["row"]:
                r["amt"] += b["amount"] if b["amount"] and b["amount"] > 0 else Decimal("0")
                break
    for r in risk.values():
        r["amt"] = q(r["amt"])

    return {
        "rows": rows, "problems": problems, "counts": counts, "amounts": amounts,
        "in_hand": in_hand, "discounted": disc, "face_total": face,
        "excluded": excluded, "excluded_amt": excluded_amt,
        "out_total": q(in_hand + disc), "interest": interest,
        "overdue_rows": overdue_rows, "overdue_amt": overdue_amt,
        "dist": dist, "dist_keys": [k for k, _ in buckets], "bad_dist": bad_dist,
        "by_type": by_type, "by_status": by_status, "risk": risk,
        "defer_rows": [b for b in rows if b["defer"]], "today": today,
        "params": {"months": months_ahead, "basis": basis},
    }


# ---------- 打印 ----------

def dw(s):
    return sum(2 if ord(ch) > 127 else 1 for ch in str(s))


def pad(s, n, right=False):
    s = str(s)
    gap = max(0, n - dw(s))
    return (" " * gap + s) if right else (s + " " * gap)


def _num(c):
    s = str(c).replace(",", "").replace("%", "").replace("—", "")
    try:
        Decimal(s)
        return True
    except Exception:  # noqa: BLE001
        return False


def print_table(head, rows):
    widths = [dw(h) for h in head]
    for r in rows:
        for i, c in enumerate(r):
            widths[i] = max(widths[i], dw(c))
    print("  " + "  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  " + "  ".join("-" * widths[i] for i in range(len(head))))
    for r in rows:
        print("  " + "  ".join(pad(c, widths[i], right=(i > 0 and _num(c)))
                               for i, c in enumerate(r)))


def build_summary(res, meta):
    print(f"读表：{meta['src']}")
    print("认出 " + str(len(meta["cols"])) + " 列：" +
          "、".join(BILL_NAME[r] for r in BILL_ORDER if r in meta["cols"]))
    print(f"\n一、在库和贴现（按 {meta['today']} 算）")
    print(f"  票据 {len(res['rows'])} 张　票面合计 {money(res['face_total'])}")
    print(f"  在库（在库 + 已背书）{money(res['in_hand'])}　已贴现 {money(res['discounted'])}"
          f"　在外合计 {money(res['out_total'])}")
    if res["excluded"]:
        print(f"  另有 {len(res['excluded'])} 张在库/已背书的票因为数据有问题没计入在库："
              f"{money(res['excluded_amt'])}（票号重复、日期倒挂、金额不对的，见风险清单）")
    print(f"  贴现利息合计 {money(res['interest'])}（按年贴现率、一年 {meta['params']['basis']} 天折算）")
    print(f"  逾期未兑付 {len(res['overdue_rows'])} 张 {money(res['overdue_amt'])}"
          f"　周末到期顺延 {len(res['defer_rows'])} 张")

    print("\n二、按状态")
    rows = []
    for k in STATUS_ORDER:
        if res["counts"].get(k):
            rows.append([k if k != "认不出" else "状态认不出", str(res["counts"][k]),
                         money(res["amounts"].get(k, Decimal("0")))])
    print_table(["状态", "张数", "金额"], rows)

    print("\n三、按类型")
    rows = []
    for k in TYPE_ORDER:
        t = res["by_type"].get(k)
        if t:
            rows.append([k if k != "认不出" else "类型认不出", str(t["n"]), money(t["amt"]),
                         money(t["hand"]), money(t["disc"]), money(t["paid"])])
    print_table(["类型", "张数", "票面", "在库", "已贴现", "已兑付"], rows)

    print(f"\n四、到期分布（未来 {meta['params']['months']} 个月）")
    rows = []
    for k in res["dist_keys"]:
        d = res["dist"][k]
        rows.append([k, str(d["n"]), money(d["amt"]), money(d["amt_active"]),
                     money(d["amt_disc"]), str(d["defer"])])
    if res["bad_dist"]["n"]:
        rows.append(["日期待核", str(res["bad_dist"]["n"]), money(res["bad_dist"]["amt"]), "—", "—", "—"])
    print_table(["月份", "张数", "票面", "其中在库", "其中已贴现", "顺延"], rows)

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n五、数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:10]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 10:
        print(f"  （还有 {len(res['problems']) - 10} 条，见「风险清单.xlsx」）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- Excel ----------

def _head(ws, row, head, fill, box, center, font):
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = font
        c.fill = fill
        c.alignment = center
        c.border = box


def _widths(ws, widths):
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def _palette():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "grey": PatternFill("solid", fgColor="EDEDED"),
        "box": Border(left=Side(style="thin", color="B0B0B0"),
                      right=Side(style="thin", color="B0B0B0"),
                      top=Side(style="thin", color="B0B0B0"),
                      bottom=Side(style="thin", color="B0B0B0")),
        "center": Alignment(horizontal="center", vertical="center"),
        "bold": Font(bold=True),
        "font": Font,
        "align": Alignment,
    }


def build_register(out, res, meta):
    from openpyxl import Workbook

    c = _palette()
    head_fill, red, yellow, green, grey = c["head"], c["red"], c["yellow"], c["green"], c["grey"]
    box, center, Font = c["box"], c["center"], c["font"]

    def m(x):
        return float(x) if x is not None else None

    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws.append(["票据登记簿（" + meta["today"] + "）"])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append([meta["src"]])
    ws.append([DISCLAIM])
    ws.merge_cells("A2:F2")
    ws.merge_cells("A3:F3")
    ws.append([])
    _head(ws, 5, ["指标", "数值", "说明"], head_fill, box, center, Font(bold=True))
    items = [
        ("票据张数", len(res["rows"]), "登记表里的行数"),
        ("票面合计", m(res["face_total"]), "所有金额为正的票据加总"),
        ("在库金额", m(res["in_hand"]), "= 状态为「在库」+「已背书」的金额（日期金额都有效的）"),
        ("已贴现金额", m(res["discounted"]), "已经贴给银行、钱提前拿到了，单列"),
        ("在外合计", m(res["out_total"]), "= 在库金额 + 已贴现（都还在外面，没兑付）"),
        ("未计入在库", m(res["excluded_amt"]),
         f"{len(res['excluded'])} 张在库/已背书的票数据有问题（票号重复、日期倒挂、金额不对），没算进在库"),
        ("贴现利息合计", m(res["interest"]),
         f"= 金额 × 贴现率 × 剩余天数 / {meta['params']['basis']}"),
        ("逾期未兑付张数", len(res["overdue_rows"]), "到期日已过、状态还是在库/已背书"),
        ("逾期未兑付金额", m(res["overdue_amt"]), "这部分要马上提示付款或追索前手"),
        ("周末到期张数", len(res["defer_rows"]), "到期日落在周六周日，顺延到下一工作日提示付款"),
        ("数据问题", len(res["problems"]),
         f"✘ {len([p for p in res['problems'] if p['lv'] == '✘'])} 条，"
         f"⚠ {len([p for p in res['problems'] if p['lv'] == '⚠'])} 条"),
    ]
    for name, val, note in items:
        ws.append([name, val, note])
        r = ws.max_row
        ws.cell(r, 2).alignment = c["align"](horizontal="right")
        if isinstance(val, float):
            ws.cell(r, 2).number_format = "#,##0.00"
        for j in range(1, 4):
            ws.cell(r, j).border = box
    _widths(ws, [20, 16, 58])

    ws2 = wb.create_sheet("明细")
    head = ["序号", "票据号", "类型", "出票日", "到期日", "星期", "顺延到", "金额", "出票人",
            "收款人", "背书次数", "状态", "贴现日", "贴现率", "贴现利息", "逾期天数", "在外", "备注"]
    ws2.append(["票据明细（在外 = 还没兑付：在库、已背书、已贴现）"])
    ws2["A1"].font = Font(bold=True, size=12)
    _head(ws2, 3, head, head_fill, box, center, Font(bold=True))
    for i, b in enumerate(res["rows"], 1):
        note = b["note"]
        if not b["valid"]:
            note = "（这一行没计入在库合计）" + ("；" + note if note else "")
        ws2.append([i, b["no"], b["kind"] if b["kind"] else "（空）", fmt_d(b["issue"]),
                    fmt_d(b["due"]), wk(b["due"]), fmt_d(b["defer"]), m(b["amount"]),
                    b["drawer"], b["payee"], b["endorse"], b["status"] if b["status"] else "（空）",
                    fmt_d(b["disc_date"]), pct(b["disc_rate"]) if b["disc_rate"] is not None else "",
                    m(b["disc_interest"]), b["overdue"],
                    "是" if b["exposure"] else "否", note])
        r = ws2.max_row
        for j in range(1, len(head) + 1):
            ws2.cell(r, j).border = box
        for j in (8, 15):
            ws2.cell(r, j).number_format = "#,##0.00"
        ws2.cell(r, 16).number_format = "0"
        if b["overdue"] is not None:
            for j in range(1, len(head) + 1):
                ws2.cell(r, j).fill = red
        elif not b["valid"]:
            for j in range(1, len(head) + 1):
                ws2.cell(r, j).fill = grey
        elif b["defer"]:
            for j in (5, 6, 7):
                ws2.cell(r, j).fill = yellow
    tot = ws2.max_row + 1
    ws2.cell(tot, 1, "合计").font = Font(bold=True)
    ws2.cell(tot, 3, f"共 {len(res['rows'])} 张").font = Font(bold=True)
    ws2.cell(tot, 8, m(res["face_total"])).number_format = "#,##0.00"
    ws2.cell(tot, 15, m(res["interest"])).number_format = "#,##0.00"
    for j in range(1, len(head) + 1):
        ws2.cell(tot, j).font = Font(bold=True)
        ws2.cell(tot, j).fill = green
        ws2.cell(tot, j).border = box
    _widths(ws2, [6, 16, 14, 12, 12, 9, 12, 14, 18, 18, 9, 9, 12, 8, 12, 9, 6, 26])
    ws2.freeze_panes = "C4"

    ws3 = wb.create_sheet("按类型")
    head = ["类型", "张数", "票面金额", "在库（含已背书）", "已贴现", "已兑付"]
    ws3.append(["按票据类型汇总"])
    ws3["A1"].font = Font(bold=True, size=12)
    _head(ws3, 3, head, head_fill, box, center, Font(bold=True))
    for k in TYPE_ORDER:
        t = res["by_type"].get(k)
        if not t:
            continue
        ws3.append([k, t["n"], m(t["amt"]), m(t["hand"]), m(t["disc"]), m(t["paid"])])
        for j in (3, 4, 5, 6):
            ws3.cell(ws3.max_row, j).number_format = "#,##0.00"
    tot = ws3.max_row + 1
    ws3.append(["合计", len(res["rows"]), m(res["face_total"]), m(res["in_hand"]),
                m(res["discounted"]),
                m(dsum(v["paid"] for v in res["by_type"].values()))])
    for j in range(1, len(head) + 1):
        ws3.cell(tot, j).font = Font(bold=True)
        ws3.cell(tot, j).fill = green
        ws3.cell(tot, j).border = box
        if j >= 3:
            ws3.cell(tot, j).number_format = "#,##0.00"
    _widths(ws3, [16, 8, 16, 18, 16, 16])

    ws4 = wb.create_sheet("按状态")
    head = ["状态", "张数", "金额", "算不算在外"]
    ws4.append(["按状态汇总（在外 = 在库、已背书、已贴现）"])
    ws4["A1"].font = Font(bold=True, size=12)
    _head(ws4, 3, head, head_fill, box, center, Font(bold=True))
    for k in STATUS_ORDER:
        if not res["counts"].get(k):
            continue
        ws4.append([k if k != "认不出" else "状态认不出", res["counts"][k],
                    m(res["amounts"].get(k)), "是" if k in ("在库", "已背书", "已贴现") else "否"])
        ws4.cell(ws4.max_row, 3).number_format = "#,##0.00"
    _widths(ws4, [16, 8, 16, 12])
    wb.save(str(out))


def build_calendar(out, res, meta):
    from openpyxl import Workbook

    c = _palette()
    head_fill, red, yellow, green = c["head"], c["red"], c["yellow"], c["green"]
    box, center, Font = c["box"], c["center"], c["font"]

    def m(x):
        return float(x) if x is not None else None

    wb = Workbook()
    ws = wb.active
    ws.title = "月度分布"
    ws.append([f"票据到期日历（按 {meta['today']} 算，未来 {meta['params']['months']} 个月）"])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append(["金额按票面算；顺延 = 到期日落在周六周日，提示付款顺延到下一工作日"])
    ws.merge_cells("A2:F2")
    ws.append([])
    head = ["月份", "张数", "票面金额", "其中在库", "其中已贴现", "周末顺延张数"]
    _head(ws, 4, head, head_fill, box, center, Font(bold=True))
    for k in res["dist_keys"]:
        d = res["dist"][k]
        ws.append([k, d["n"], m(d["amt"]), m(d["amt_active"]), m(d["amt_disc"]), d["defer"]])
        r = ws.max_row
        for j in (3, 4, 5):
            ws.cell(r, j).number_format = "#,##0.00"
        for j in range(1, 7):
            ws.cell(r, j).border = box
        if k == "已过到期日" and d["n"]:
            for j in range(1, 7):
                ws.cell(r, j).fill = red
        elif d["defer"]:
            ws.cell(r, 6).fill = yellow
    ws.append(["日期待核", res["bad_dist"]["n"], m(res["bad_dist"]["amt"]), None, None, None])
    ws.cell(ws.max_row, 3).number_format = "#,##0.00"
    _widths(ws, [16, 8, 16, 16, 16, 14])

    ws2 = wb.create_sheet("日历明细")
    head = ["月份", "票据号", "类型", "出票日", "到期日", "星期", "是否顺延", "顺延到",
            "金额", "状态", "出票人", "收款人"]
    ws2.append(["按月排的票据，拿着这张表安排提示付款"])
    ws2["A1"].font = Font(bold=True, size=12)
    _head(ws2, 3, head, head_fill, box, center, Font(bold=True))
    order = {k: i for i, k in enumerate(res["dist_keys"])}
    sel = [b for b in res["rows"] if b["due"] and b["issue"] and b["due"] >= b["issue"]]
    for b in sel:
        key = "已过到期日" if b["due"] < res["today"] else None
        if key is None:
            for k in res["dist_keys"]:
                if k.startswith(str(b["due"].year)) and k.endswith(f"-{b['due'].month:02d}"):
                    key = k
                    break
        b["_mk"] = key or f"{meta['params']['months']} 个月以上"
    sel.sort(key=lambda b: (order.get(b["_mk"], 99), b["due"]))
    for b in sel:
        ws2.append([b["_mk"], b["no"], b["kind"] if b["kind"] else "（空）", fmt_d(b["issue"]),
                    fmt_d(b["due"]), wk(b["due"]), "是" if b["defer"] else "",
                    fmt_d(b["defer"]), m(b["amount"]),
                    b["status"] if b["status"] else "（空）", b["drawer"], b["payee"]])
        r = ws2.max_row
        for j in range(1, len(head) + 1):
            ws2.cell(r, j).border = box
        ws2.cell(r, 9).number_format = "#,##0.00"
        if b["defer"]:
            for j in (5, 6, 7, 8):
                ws2.cell(r, j).fill = yellow
        if b["overdue"] is not None:
            ws2.cell(r, 10).fill = red
    if not sel:
        ws2.append(["", "没有能排进日历的票据", "", "", "", "", "", "", "", "", "", ""])
    _widths(ws2, [14, 16, 14, 12, 12, 9, 10, 12, 14, 9, 18, 18])
    ws2.freeze_panes = "C4"

    ws3 = wb.create_sheet("逾期未兑付")
    head = ["序号", "票据号", "类型", "到期日", "逾期天数", "金额", "出票人", "收款人",
            "状态", "背书次数", "建议动作"]
    ws3.append(["到期日已过、状态还是在库或已背书的票据：赶紧提示付款，不行就追索前手"])
    ws3["A1"].font = Font(bold=True, size=12)
    _head(ws3, 3, head, head_fill, box, center, Font(bold=True))
    for i, b in enumerate(sorted(res["overdue_rows"], key=lambda x: -(x["overdue"] or 0)), 1):
        act = ("立即去开户行提示付款并留存回单；拒付的当天出具拒付证明，向所有前手追索"
               if b["overdue"] > 30 else "到开户行提示付款，当天确认是否兑付")
        ws3.append([i, b["no"], b["kind"] if b["kind"] else "（空）", fmt_d(b["due"]),
                    b["overdue"], m(b["amount"]), b["drawer"], b["payee"],
                    b["status"], b["endorse"], act])
        r = ws3.max_row
        for j in range(1, len(head) + 1):
            ws3.cell(r, j).border = box
            ws3.cell(r, j).alignment = c["align"](vertical="top", wrap_text=(j == 11))
        ws3.cell(r, 6).number_format = "#,##0.00"
        ws3.cell(r, 1).fill = red
    if not res["overdue_rows"]:
        ws3.append(["", "没有逾期未兑付的票据", "", "", "", "", "", "", "", "", ""])
    _widths(ws3, [6, 16, 14, 12, 10, 14, 18, 18, 9, 10, 50])
    wb.save(str(out))


def build_risk(out, res, meta):
    from openpyxl import Workbook

    c = _palette()
    head_fill, red, yellow = c["head"], c["red"], c["yellow"]
    box, center, Font = c["box"], c["center"], c["font"]

    wb = Workbook()
    ws = wb.active
    ws.title = "风险汇总"
    ws.append(["票据风险清单（" + meta["today"] + "）"])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append([f"✘ 必须改（{len([p for p in res['problems'] if p['lv'] == '✘'])} 条）　"
               f"⚠ 建议核对（{len([p for p in res['problems'] if p['lv'] == '⚠'])} 条）　"
               f"· 看一眼（{len([p for p in res['problems'] if p['lv'] == '·'])} 条）"])
    ws.merge_cells("A2:E2")
    ws.append([])
    head = ["风险类型", "级别", "条数", "涉及金额", "处理建议"]
    _head(ws, 4, head, head_fill, box, center, Font(bold=True))
    fix = {}
    for p in res["problems"]:
        fix.setdefault(p["what"][:14], p["fix"])
    order = {"✘": 0, "⚠": 1, "·": 2}
    for key, v in sorted(res["risk"].items(), key=lambda kv: (order.get(kv[1]["lv"], 3), -kv[1]["n"])):
        ws.append([key, v["lv"], v["n"], float(v["amt"]), fix.get(key, "")])
        r = ws.max_row
        ws.cell(r, 4).number_format = "#,##0.00"
        for j in range(1, 6):
            ws.cell(r, j).border = box
            ws.cell(r, j).alignment = c["align"](vertical="top", wrap_text=(j == 5))
        ws.cell(r, 2).fill = red if v["lv"] == "✘" else (yellow if v["lv"] == "⚠" else c["grey"])
    if not res["problems"]:
        ws.append(["没发现问题", "", "", "", ""])
    _widths(ws, [22, 6, 8, 16, 66])

    ws2 = wb.create_sheet("风险明细")
    head = ["级别", "行号", "票据号", "问题", "怎么处理", "金额", "状态", "到期日"]
    ws2.append(["一条一行，按级别排：先改 ✘，再看 ⚠"])
    ws2["A1"].font = Font(bold=True, size=12)
    _head(ws2, 3, head, head_fill, box, center, Font(bold=True))
    order2 = {"✘": 0, "⚠": 1, "·": 2}
    for p in sorted(res["problems"], key=lambda x: (order2.get(x["lv"], 3), x["row"] or 0)):
        b = next((x for x in res["rows"] if x["row"] == p["row"]), None)
        ws2.append([p["lv"], p["row"] or "", b["no"] if b else p["who"], p["what"], p["fix"],
                    float(b["amount"]) if b and b["amount"] else None,
                    (b["status"] if b and b["status"] else ""), fmt_d(b["due"]) if b else ""])
        r = ws2.max_row
        for j in range(1, len(head) + 1):
            ws2.cell(r, j).border = box
            ws2.cell(r, j).alignment = c["align"](vertical="top", wrap_text=(j in (4, 5)))
        ws2.cell(r, 6).number_format = "#,##0.00"
        ws2.cell(r, 1).fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else c["grey"])
    if not res["problems"]:
        ws2.append(["", "", "", "没发现问题", "", None, "", ""])
    _widths(ws2, [6, 7, 16, 56, 62, 14, 9, 12])
    wb.save(str(out))


# ---------- 命令 ----------

def parse_common(a):
    today = parse_date(a.today) or date.today()
    months = int(getattr(a, "months", MONTHS_AHEAD))
    basis = int(getattr(a, "basis", DISCOUNT_BASIS))
    if months <= 0:
        raise hk.UserError("--months 要填正数（看未来几个月）")
    if basis not in (360, 365):
        raise hk.UserError("--basis 只能填 360 或 365（贴现利息按一年多少天折算）")
    return today, months, basis


def load_bills(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, getattr(a, "sheet", None))
    pick = None
    for name, rows in sheets:
        hrow, cols, sc = find_header(rows)
        if sc > 0 and (pick is None or sc > pick[3]):
            pick = (name, rows, hrow, sc, cols)
    if pick is None:
        raise hk.UserError("没找到票据表：表头里要有「票据号」，还要有「金额」或「到期日」；"
                           "表头放在前几行，别合并单元格")
    name, rows, hrow, _sc, cols = pick
    bills = parse_bills(rows, hrow, cols)
    return f, name, cols, bills


def cmd_ledger(a):
    today, months, basis = parse_common(a)
    f, name, cols, bills = load_bills(a)
    if not bills:
        raise hk.UserError(f"「{name}」里只有表头，没有票据；先跑 sample 看看表该怎么填")
    res = analyze(bills, today, months, basis)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    reg = hk.new_path(out_dir / "票据登记簿.xlsx")
    cal = hk.new_path(out_dir / "到期日历.xlsx")
    risk = hk.new_path(out_dir / "风险清单.xlsx")
    src = f"{f.name}（工作表「{name}」）"
    meta = {"today": today.isoformat(), "src": src, "cols": cols, "params": res["params"]}
    build_register(reg, res, meta)
    build_calendar(cal, res, meta)
    build_risk(risk, res, meta)

    build_summary(res, meta)

    print("\n六、已生成")
    print(f"  {reg}")
    print("    4 张表：总览、明细（逐张在外/贴现利息/逾期天数）、按类型、按状态")
    print(f"  {cal}")
    print("    3 张表：月度分布、日历明细（带周末顺延提示）、逾期未兑付")
    print(f"  {risk}")
    print("    2 张表：风险汇总、风险明细")
    print("\n改过表之后重新跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    if getattr(a, "file", None):
        return check_file(a)
    print("内置例子自检（票据登记簿）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    today = date(2026, 12, 6)
    D = Decimal

    def B(no, kind, issue, due, amount, status, disc_date=None, rate=None, row=0, endorse=0):
        return {"row": row, "no": no, "kind_raw": kind, "kind": norm_type(kind),
                "issue": issue, "due": due,
                "amount": D(str(amount)) if amount is not None else None,
                "drawer": "甲公司", "payee": "乙公司", "endorse": endorse,
                "status_raw": status, "status": norm_status(status),
                "disc_date": disc_date,
                "disc_rate": D(str(rate)) if rate is not None else None,
                "note": "", "raw": {}}

    base = [
        B("B-1", "银行承兑汇票", date(2026, 9, 1), date(2027, 3, 1), 500000, "在库", row=3, endorse=1),
        B("B-2", "银行承兑汇票", date(2026, 9, 1), date(2026, 11, 20), 800000, "在库", row=4),
        B("B-3", "商业承兑汇票", date(2026, 9, 1), date(2026, 12, 28), 300000, "已背书", row=5,
          endorse=2),
        B("B-4", "银行承兑汇票", date(2026, 9, 1), date(2027, 3, 20), 1000000, "已贴现",
          date(2026, 11, 22), "3.6", row=6),
        B("B-5", "商业承兑汇票", date(2026, 9, 1), date(2026, 12, 5), 260000, "已兑付", row=7),
        B("B-6", "支票", date(2026, 12, 1), date(2026, 12, 6), 20000, "在库", row=8),
    ]
    r = analyze(base, today, 6, 360)

    print("\n例子 1：在库金额")
    ok(r["in_hand"] == D("1620000.00"),
       f"在库（在库 + 已背书）= 500,000 + 800,000 + 300,000 + 20,000 = {money(r['in_hand'])}"
       "（应 1,620,000.00）")
    ok(r["discounted"] == D("1000000.00"), "已贴现单列 1,000,000.00")
    ok(r["out_total"] == D("2620000.00"), f"在外合计 {money(r['out_total'])}（应 2,620,000.00）")

    print("\n例子 2：贴现利息 = 金额 × 贴现率 × 剩余天数 / 360")
    days = (date(2027, 3, 20) - date(2026, 11, 22)).days
    ok(days == 118, f"剩余天数 = 到期日 − 贴现日 = {days} 天（应 118）")
    ok(r["rows"][3]["disc_interest"] == D("11800.00"),
       f"1,000,000 × 3.6% × 118 / 360 = {money(r['rows'][3]['disc_interest'])}（应 11,800.00）")
    ok(r["interest"] == D("11800.00"), "贴现利息合计 11,800.00")

    print("\n例子 3：逾期未兑付（到期日已过，状态还是在库/已背书）")
    ok(len(r["overdue_rows"]) == 1 and r["overdue_rows"][0]["no"] == "B-2",
       "B-2 到期 2026-11-20 已过 16 天 → 逾期未兑付")
    ok(r["overdue_amt"] == D("800000.00"), "逾期未兑付金额 800,000.00")
    ok(r["rows"][0]["overdue"] is None, "B-1 还没到期，不算逾期")

    print("\n例子 4：周末到期顺延")
    ok(r["rows"][5]["defer"] == date(2026, 12, 7),
       "2026-12-06 是星期天 → 顺延到 2026-12-07（星期一）")
    ok(r["rows"][2]["defer"] is None, "2026-12-28 是星期一，不用顺延")
    ok(len(r["defer_rows"]) == 1, "只有 1 张周末到期")

    print("\n例子 5：到期分布（未来 6 个月）")
    ok(r["dist"]["已过到期日"]["n"] == 2, "已过到期日 2 张（B-2、B-5）")
    ok(r["dist"]["2026-12"]["n"] == 2 and r["dist"]["2026-12"]["amt"] == D("320000.00"),
       "2026-12 有 2 张 320,000.00（B-3 300,000 + B-6 20,000）")
    ok(r["dist"]["2027-03"]["n"] == 2 and r["dist"]["2027-03"]["amt"] == D("1500000.00"),
       "2027-03 有 2 张 1,500,000.00")
    ok(r["dist_keys"][0] == "已过到期日" and r["dist_keys"][-1] == "6 个月以上",
       "分档：已过到期日 … 6 个月以上")

    print("\n例子 6：按状态、按类型")
    ok(r["counts"]["在库"] == 3 and r["counts"]["已背书"] == 1 and r["counts"]["已贴现"] == 1,
       "状态计数：在库 3、已背书 1、已贴现 1")
    ok(r["by_type"]["银行承兑汇票"]["n"] == 3, "按类型：银行承兑汇票 3 张")
    ok(r["by_type"]["支票"]["amt"] == D("20000.00"), "支票 1 张 20,000.00")

    print("\n例子 7：重复票号、日期倒挂、金额不是正数")
    bad = [
        B("B-1", "银行承兑汇票", date(2026, 9, 1), date(2027, 1, 1), 100000, "在库", row=3),
        B("B-1", "银行承兑汇票", date(2026, 9, 1), date(2027, 2, 1), 120000, "在库", row=4),
        B("B-7", "支票", date(2026, 11, 1), date(2026, 10, 1), 30000, "在库", row=5),
        B("B-8", "商业承兑汇票", date(2026, 9, 1), date(2027, 1, 1), 0, "在库", row=6),
        B("B-9", "", date(2026, 9, 1), date(2027, 1, 1), 100000, "", row=7),
    ]
    r7 = analyze(bad, today, 6, 360)
    ok(any(p["lv"] == "✘" and "重复" in p["what"] for p in r7["problems"]),
       "票据号重复 → 报 ✘")
    ok(any(p["lv"] == "✘" and "早于出票日" in p["what"] for p in r7["problems"]),
       "到期日早于出票日 → 报 ✘")
    ok(any(p["lv"] == "✘" and "不是正数" in p["what"] for p in r7["problems"]),
       "金额 0 → 报 ✘")
    ok(any(p["lv"] == "⚠" and "状态空着" in p["what"] for p in r7["problems"]),
       "状态为空 → 报 ⚠")
    ok(any(p["lv"] == "⚠" and "类型空着" in p["what"] for p in r7["problems"]),
       "类型为空 → 报 ⚠")
    ok(r7["in_hand"] == D("0.00"),
       f"重复、日期倒挂、金额 0 的行都不计入在库，在库 = {money(r7['in_hand'])}（应 0.00）")

    print("\n例子 8：已兑付却填了贴现、已贴现却没填贴现日")
    bad2 = [
        B("B-10", "银行承兑汇票", date(2026, 9, 1), date(2026, 12, 20), 100000, "已兑付",
          date(2026, 11, 1), "3.0", row=3),
        B("B-11", "银行承兑汇票", date(2026, 9, 1), date(2027, 1, 20), 200000, "已贴现",
          None, None, row=4),
    ]
    r8 = analyze(bad2, today, 6, 360)
    ok(any(p["lv"] == "✘" and "已经兑付" in p["what"] for p in r8["problems"]),
       "已兑付又填贴现 → 报 ✘")
    ok(any(p["lv"] == "✘" and "没填贴现日" in p["what"] for p in r8["problems"]),
       "已贴现缺贴现日 → 报 ✘")
    ok(any(p["lv"] == "✘" and "没填贴现率" in p["what"] for p in r8["problems"]),
       "已贴现缺贴现率 → 报 ✘")

    print("\n例子 9：状态和类型写法")
    ok(norm_status("库存") == "在库" and norm_status("已背书转让") == "已背书",
       "库存 → 在库；已背书转让 → 已背书")
    ok(norm_status("拒付") == "退票" and norm_status("已作废") == "作废", "拒付 → 退票；已作废 → 作废")
    ok(norm_type("银承") == "银行承兑汇票" and norm_type("商承") == "商业承兑汇票",
       "银承 → 银行承兑汇票；商承 → 商业承兑汇票")
    ok(norm_type("转账支票") == "支票", "转账支票 → 支票")

    print("\n例子 10：贴现率写法（3.6 / 3.6% / 0.036 都是 3.6）")
    ok(parse_rate("3.6") == D("3.6") and parse_rate("3.6%") == D("3.6")
       and parse_rate("0.036") == D("3.6"), "3.6、3.6%、0.036 都解析成 3.6（%）")

    print("\n例子 11：一年按 365 天折算")
    r11 = analyze(base, today, 6, 365)
    ok(r11["rows"][3]["disc_interest"] == q(D("1000000") * D("0.036") * D("118") / D("365")),
       f"按 365 天算 {money(r11['rows'][3]['disc_interest'])}（可配）")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：在库金额、贴现利息、逾期未兑付、周末顺延、到期分布、按类型状态、"
          "重复票号、日期倒挂、金额非正、状态为空、贴现校验都对。")
    return 0


def check_file(a):
    today, months, basis = parse_common(a)
    f, name, cols, bills = load_bills(a)
    res = analyze(bills, today, months, basis)
    p = res["problems"]
    bad = [x for x in p if x["lv"] == "✘"]
    warn = [x for x in p if x["lv"] == "⚠"]
    info = [x for x in p if x["lv"] == "·"]
    print(f"检查：{f.name}（工作表「{name}」）{len(bills)} 张票据")
    print(f"✘ {len(bad)} 条　⚠ {len(warn)} 条　· {len(info)} 条，共 {len(p)} 条\n")
    for x in p:
        where = f"第 {x['row']} 行" if x["row"] else "汇总"
        print(f"  {x['lv']} {where}　{x['who']}：{x['what']}")
        print(f"      → {x['fix']}")
    if not p:
        print("  没发现问题。")
    print(f"\n汇总：票面 {money(res['face_total'])}　在库 {money(res['in_hand'])}　"
          f"已贴现 {money(res['discounted'])}　贴现利息 {money(res['interest'])}　"
          f"逾期未兑付 {money(res['overdue_amt'])}")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(a.today) or date.today()
    mon = today - timedelta(days=today.weekday())   # 本周一，周末到期的情况每天都一样

    def d(n):
        return mon + timedelta(days=int(n))

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "票据登记.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "票据登记.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "票据登记"
    ws["A1"] = "票据登记表（示例，票号和金额是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = ("16 张票覆盖：支票/银行承兑/商业承兑、在库/已背书/已贴现/已兑付/退票/作废、"
                "逾期未兑付、周末到期顺延、重复票号、日期倒挂、金额 0、已兑付又填贴现、状态空。")
    ws.merge_cells("A2:L2")
    head = ["票据号", "类型", "出票日", "到期日", "金额", "出票人", "收款人", "背书次数",
            "状态", "贴现日", "贴现率", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    rows = [
        ("B2026-001", "银行承兑汇票", d(-91), d(91), 500000, "华东建设集团", "本公司", 1,
         "在库", None, None, ""),
        ("B2026-002", "商业承兑汇票", d(-63), d(28), 300000, "北方能源", "本公司", 2,
         "已背书", None, None, "背书给供应商抵货款"),
        ("B2026-003", "支票", d(-14), d(6), 20000, "南方水务", "本公司", 0,
         "在库", None, None, "到期日是星期天"),
        ("B2026-004", "银行承兑汇票", d(-119), d(-7), 800000, "西部交通", "本公司", 0,
         "在库", None, None, "到期了还没去提示付款"),
        ("B2026-005", "银行承兑汇票", d(-182), d(-35), 450000, "西部交通", "本公司", 2,
         "已背书", None, None, "背书出去又被退回来，没改状态"),
        ("B2026-006", "商业承兑汇票", d(-154), d(-14), 260000, "中部机械", "本公司", 0,
         "已兑付", d(-90), "3.0%", "已兑付但填了贴现"),
        ("B2026-007", "银行承兑汇票", d(-105), d(-4), 90000, "东部电子", "本公司", 0,
         "退票", None, None, "出票人账户余额不足"),
        ("B2026-008", "银行承兑汇票", d(-28), d(98), 1000000, "华东建设集团", "本公司", 0,
         "已贴现", d(-14), "3.6%", "贴现利息 11,200.00"),
        ("B2026-009", "商业承兑汇票", d(-21), d(56), 360000, "北方能源", "本公司", 0,
         "已贴现", d(-7), "4.0%", "贴现利息 2,520.00"),
        ("B2026-010", "支票", d(-7), d(201), 50000, "南方水务", "本公司", 0,
         "在库", None, None, "到期日是星期六"),
        ("B2026-011", "银行承兑汇票", d(-42), d(175), 600000, "中部机械", "本公司", 3,
         "已背书", None, None, ""),
        ("B2026-012", "商业承兑汇票", d(-70), d(42), 320000, "东部电子", "本公司", 0,
         "作废", None, None, "开错了，已作废"),
        ("B2026-001", "银行承兑汇票", d(-14), d(70), 150000, "华东建设集团", "本公司", 0,
         "在库", None, None, "票号抄重了"),
        ("B2026-014", "支票", d(-28), d(-35), 30000, "西部交通", "本公司", 0,
         "在库", None, None, "到期日早于出票日"),
        ("B2026-015", "银行承兑汇票", d(-49), d(49), 400000, "北方能源", "本公司", 0,
         "", None, None, "状态没填"),
        ("B2026-016", "商业承兑汇票", d(-56), d(252), 0, "中部机械", "本公司", 0,
         "在库", None, None, "金额没填"),
    ]
    for i, r in enumerate(rows, 5):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (3, 4, 10):
                c.number_format = "yyyy-mm-dd"
            if j == 5:
                c.number_format = "#,##0.00"
    for j, w in enumerate([16, 14, 12, 12, 14, 16, 10, 8, 9, 12, 8, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    print(f"已存：{out}（一张表：票据登记）")
    print("16 张票，票面合计 5,330,000.00；在库（在库 + 已背书）2,220,000.00；"
          "已贴现 1,360,000.00；在外合计 3,580,000.00。")
    print("注意：B2026-001 票号重复两行（500,000 + 150,000）、B2026-014 到期日早于出票日（30,000），"
          "这 680,000.00 没算进在库，单列在「未计入在库」里。")
    print("贴现利息：B2026-008 是 1,000,000 × 3.6% × 112 / 360 = 11,200.00；"
          "B2026-009 是 360,000 × 4.0% × 63 / 360 = 2,520.00；合计 13,720.00。")
    print("故意留的问题：票号重复（B2026-001 出现两次）、到期日早于出票日（B2026-014）、"
          "金额 0（B2026-016）、已兑付又填贴现（B2026-006）、状态空（B2026-015）、"
          "逾期未兑付（B2026-004、B2026-005）。")
    print("\n接着跑：ledger 票据登记.xlsx")
    print("　　　　check（内置例子自检）、check 票据登记.xlsx（检查这批数据）")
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
    print("只用 openpyxl 和标准库（decimal 做金额），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="bill_register.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("ledger", help="出票据登记簿、到期日历和风险清单三个 Excel")
    c.add_argument("file", help="票据登记表（xlsx/csv）")
    c.add_argument("--sheet", help="票据表在 Excel 的第几张表")
    c.add_argument("--months", type=int, default=MONTHS_AHEAD, help="到期分布看未来几个月，默认 6")
    c.add_argument("--basis", type=int, default=DISCOUNT_BASIS,
                   help="贴现利息一年按多少天折算，默认 360（可填 365）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算到期和逾期（默认今天）")

    c = s.add_parser("check", help="不带文件时自检算法；带文件时检查这批票据")
    c.add_argument("file", nargs="?", help="要检查的票据表（可省）")
    c.add_argument("--sheet", help="票据表在 Excel 的第几张表")
    c.add_argument("--months", type=int, default=MONTHS_AHEAD)
    c.add_argument("--basis", type=int, default=DISCOUNT_BASIS)
    c.add_argument("--today", help="按哪天算到期（默认今天）")

    c = s.add_parser("sample", help="造示例：票据登记表（故意留了 7 处问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪一周排（默认本周）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
