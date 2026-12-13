"""应收账款催收：读应收明细（客户、发票号、金额、开票日、账期天数、已收金额、约定回款日），
回款记录（客户、发票号或回款日、金额）和可选的客户分级表，按账龄分段（未到期、1-30、31-60、
61-90、91-180、180 天以上）算逾期金额和占比，按客户汇总应收/已收/逾期/最大逾期/回款率，
按「逾期金额×逾期天数」加权排催收优先级，按约定回款日预测未来 4 周回款；
出应收账龄表 Excel、催收计划 Markdown 和催收清单。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# ---------- 口径常量 ----------

BUCKETS = [("未到期", 0, 0), ("1-30 天", 1, 30), ("31-60 天", 31, 60),
           ("61-90 天", 61, 90), ("91-180 天", 91, 180), ("180 天以上", 181, None)]
BUCKET_ORDER = [b[0] for b in BUCKETS] + ["已结清", "日期不全"]

GRADE_WEIGHT = {
    "A": 1.2, "甲": 1.2, "重点": 1.2, "核心": 1.2,
    "B": 1.0, "乙": 1.0, "一般": 1.0,
    "C": 0.8, "丙": 0.8, "普通": 0.8,
}

TIER_ACTION = {
    "高": "本周内专人上门或电话跟进，发书面催款函，要书面付款承诺",
    "中": "本周电话确认到账日，发对账单，财务和业务对口径",
    "低": "例行提醒：邮件或微信发对账单，月底再看一次",
    "—": "没有逾期，维持正常账期管理",
}

BUCKET_TALK = {
    "未到期": "到期前 7 天提醒对方走付款流程，问清审批节点和付款日",
    "1-30 天": "先电话确认是不是流程卡住，发对账单请对方书面确认金额和付款日",
    "31-60 天": "发正式催款函（邮件+盖章件），要求书面承诺付款日期，暂停赊销额度新增",
    "61-90 天": "财务和业务双线跟进，评估暂停发货/停止新单，核对合同违约条款",
    "91-180 天": "发律师函预警，整理合同、发票、送货单、对账单证据，评估诉讼或仲裁",
    "180 天以上": "评估坏账计提，按合同走诉讼/仲裁（注意 3 年诉讼时效），先保全证据",
    "已结清": "已收完，不用催",
    "日期不全": "补开票日或账期，否则没法判断逾期",
}

TEMPLATES = [
    ("到期前 7 天提醒", "到期前"),
    ("逾期 1-30 天", "1-30 天"),
    ("逾期 31-90 天", "31-60 天"),
    ("逾期 90 天以上", "91-180 天"),
]

DISCLAIM = ("催收计划按表里的发票和回款记录算：账龄从到期日（开票日 + 账期）起算，"
            "约定回款日只用于预测。金额以财务账和双方对账单为准；涉及诉讼、仲裁、坏账计提的，"
            "先让财务负责人和律师复核，别拿本表直接起诉或核销。")

# ---------- 列识别 ----------

ALIASES_AR = {
    "customer": ("客户", "客户名称", "客户名", "单位名称", "对方单位", "往来单位", "债务人", "购货单位"),
    "invoice": ("发票号", "发票号码", "发票编号", "票据号", "单据号", "发票单号", "发票"),
    "amount": ("应收金额", "发票金额", "开票金额", "价税合计", "应收款", "应收", "金额"),
    "issue": ("开票日", "开票日期", "发票日期", "出票日", "出票日期", "开票时间"),
    "terms": ("账期天数", "账期(天)", "账期（天）", "账期", "信用期", "信用天数", "付款期限", "付款天数"),
    "paid": ("已收金额", "已收款", "已回款", "已收回", "实收金额", "收款金额", "已收"),
    "promise": ("约定回款日", "约定回款日期", "约定还款日", "承诺回款日", "预计回款日", "承诺付款日"),
}
ORDER_AR = ["customer", "invoice", "amount", "issue", "terms", "paid", "promise"]
NAME_AR = {"customer": "客户", "invoice": "发票号", "amount": "应收金额", "issue": "开票日",
           "terms": "账期天数", "paid": "已收金额", "promise": "约定回款日"}

ALIASES_PAY = {
    "customer": ("客户", "客户名称", "客户名", "单位名称", "对方单位", "往来单位", "付款单位"),
    "invoice": ("发票号", "发票号码", "发票编号", "单据号", "对应发票"),
    "paydate": ("回款日", "回款日期", "收款日", "收款日期", "到账日", "到账日期", "付款日", "日期"),
    "amount": ("回款金额", "收款金额", "到账金额", "实收金额", "付款金额", "金额"),
}
ORDER_PAY = ["customer", "invoice", "paydate", "amount"]
NAME_PAY = {"customer": "客户", "invoice": "发票号", "paydate": "回款日", "amount": "回款金额"}

ALIASES_GRADE = {
    "customer": ("客户", "客户名称", "客户名", "单位名称", "往来单位"),
    "grade": ("客户分级", "分级", "客户等级", "等级", "信用等级", "客户类别", "类别", "级别"),
}
ORDER_GRADE = ["customer", "grade"]
NAME_GRADE = {"customer": "客户", "grade": "客户分级"}

EXCLUDE = ("合计", "小计", "总计", "备注", "说明", "序号")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def unit_of(h):
    s = str(h or "")
    if "亿元" in s:
        return 1e8
    if "千元" in s:
        return 1e3
    if "万元" in s or "万" in s:
        return 1e4
    return 1


def detect_columns(headers, aliases, order):
    """先精确匹配，再按最长别名匹配，避免「已收金额」被「金额」抢走"""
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
    for i, r in enumerate(rows[:20]):
        cols = detect_columns(r, aliases, order)
        score = len(cols) + (3 if "customer" in cols else 0) + (2 if "amount" in cols else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def read_rows(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        import csv
        import io
        delim = "\t" if head.count("\t") > head.count(",") else ","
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
            rows = rows[:20000]
            _, cols = find_header(rows, ALIASES_AR, ORDER_AR)
            score = len(cols) + (3 if "customer" in cols else 0) + (2 if "amount" in cols else 0)
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError("这个 Excel 是空的")
        return best[2], best[1]
    finally:
        wb.close()


# ---------- 日期和数字 ----------

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)

EXCEL_EPOCH = date(1899, 12, 30)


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


def fmt_d(d):
    return "" if d is None else d.isoformat()


def money(x, dec=0):
    if x is None:
        return "—"
    return f"{x:,.{dec}f}"


def pct(x, dec=1):
    return "—" if x is None else f"{x * 100:.{dec}f}%"


def rate_of(paid, amt):
    """回款率封顶 100%：多收的由 check 单独列出来，别让比例超过 100% 看着像算错"""
    if not amt:
        return None
    return min(paid / amt, 1.0)


def add_days(d, n):
    return None if d is None else d + timedelta(days=n)


# ---------- 读入和解析 ----------

def parse_ar(rows, hrow, cols, units):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        customer = str(g("customer") or "").strip()
        if customer in ("合计", "小计", "总计") or customer.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "customer": customer, "bad": [],
               "invoice": str(g("invoice") or "").strip()}
        rec["amount_raw"] = g("amount")
        rec["paid_raw"] = g("paid")
        rec["issue_raw"] = g("issue")
        rec["terms_raw"] = g("terms")
        rec["promise_raw"] = g("promise")
        rec["amount"] = to_num(g("amount"))
        rec["paid"] = to_num(g("paid"))
        rec["issue"] = parse_date(g("issue"))
        rec["promise"] = parse_date(g("promise"))
        t = to_num(str(g("terms") or "").replace("天", "").replace("日", ""))
        rec["terms"] = int(t) if t is not None and float(t).is_integer() else t
        if rec["amount"] is not None and units.get("amount", 1) != 1:
            rec["amount"] *= units["amount"]
        if rec["paid"] is not None and units.get("paid", 1) != 1:
            rec["paid"] *= units["paid"]
        for role, label in (("amount", "应收金额"), ("paid", "已收金额")):
            raw = str(g(role) if g(role) is not None else "").strip()
            if raw and rec[role] is None:
                rec["bad"].append((role, "num", raw))
        for role, label in (("issue", "开票日"), ("promise", "约定回款日")):
            raw = str(g(role) if g(role) is not None else "").strip()
            if raw and rec[role] is None:
                rec["bad"].append((role, "date", raw))
        if str(g("terms") or "").strip() and rec["terms"] is None:
            rec["bad"].append(("terms", "num", str(g("terms")).strip()))
        out.append(rec)
    return out


def parse_payments(rows, hrow, cols, units):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        customer = str(g("customer") or "").strip()
        if customer in ("合计", "小计", "总计") or customer.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "customer": customer, "bad": [],
               "invoice": str(g("invoice") or "").strip()}
        rec["date"] = parse_date(g("paydate"))
        rec["amount"] = to_num(g("amount"))
        if rec["amount"] is not None and units.get("amount", 1) != 1:
            rec["amount"] *= units["amount"]
        raw = str(g("amount") if g("amount") is not None else "").strip()
        if raw and rec["amount"] is None:
            rec["bad"].append(("amount", "num", raw))
        raw = str(g("paydate") if g("paydate") is not None else "").strip()
        if raw and rec["date"] is None:
            rec["bad"].append(("paydate", "date", raw))
        out.append(rec)
    return out


def parse_grades(rows, hrow, cols):
    out = {}
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        customer = str(g("customer") or "").strip()
        if not customer or customer in ("合计", "小计", "总计"):
            continue
        out[customer] = str(g("grade") or "").strip()
    return out


def grade_key(g):
    s = str(g or "").strip().replace("级", "").replace("类", "").upper()
    return s


def grade_weight(g):
    return GRADE_WEIGHT.get(grade_key(g), 1.0)


# ---------- 算数 ----------

def bucket_of(rec, today):
    if rec.get("due") is None:
        return "日期不全"
    if rec.get("outstanding") is None or rec["outstanding"] <= 0.005:
        return "已结清"
    if rec["overdue"] <= 0:
        return "未到期"
    for name, lo, hi in BUCKETS[1:]:
        if rec["overdue"] >= lo and (hi is None or rec["overdue"] <= hi):
            return name
    return "180 天以上"


def enrich(rec, today, grades):
    d = dict(rec)
    if rec["issue"] is not None and rec["terms"] is not None:
        d["due"] = rec["issue"] + timedelta(days=int(rec["terms"]))
    else:
        d["due"] = None
    d["schedule"] = rec["promise"] or d["due"]
    if rec["amount"] is not None:
        d["outstanding"] = rec["amount"] - (rec["paid"] if rec["paid"] is not None else 0.0)
    else:
        d["outstanding"] = None
    if d["due"] is not None and d["outstanding"] is not None and d["outstanding"] > 0.005:
        d["overdue"] = max((today - d["due"]).days, 0)
    else:
        d["overdue"] = 0
    d["bucket"] = bucket_of(d, today)
    d["grade"] = grades.get(rec["customer"], "")
    d["weight"] = grade_weight(d["grade"])
    d["score"] = (d["outstanding"] or 0) * d["overdue"] if (d["outstanding"] or 0) > 0 else 0.0
    d["promise_note"] = ""
    return d


def valid_amounts(items):
    """负数金额（红字）不参与合计和回款率，只在总表里列出来让人核对"""
    return [x for x in items if (x["amount"] or 0) >= 0]


def customer_summary(items, today):
    groups = {}
    for d in items:
        groups.setdefault(d["customer"], []).append(d)
    rows = []
    for cust, inv in groups.items():
        amt = sum(x["amount"] or 0 for x in valid_amounts(inv))
        paid = sum(x["paid"] or 0 for x in valid_amounts(inv))
        out = sum(max(x["outstanding"] or 0, 0) for x in inv)
        overdue_out = sum(max(x["outstanding"] or 0, 0) for x in inv
                          if x["overdue"] > 0 and (x["outstanding"] or 0) > 0)
        not_due = sum(max(x["outstanding"] or 0, 0) for x in inv
                      if x["overdue"] <= 0 and (x["outstanding"] or 0) > 0
                      and x["bucket"] != "日期不全")
        undated = sum(max(x["outstanding"] or 0, 0) for x in inv if x["bucket"] == "日期不全")
        overdue_inv = [x for x in inv if x["overdue"] > 0 and (x["outstanding"] or 0) > 0]
        max_od = max([x["overdue"] for x in overdue_inv], default=0)
        avg_od = (sum(x["overdue"] for x in overdue_inv) / len(overdue_inv)) if overdue_inv else 0
        rate = (min(paid / amt, 1.0) if amt > 0 else None)
        score = sum(x["score"] for x in inv) * (inv[0]["weight"] if inv else 1.0)
        rows.append({
            "customer": cust, "grade": inv[0]["grade"] if inv else "",
            "n": len(inv), "amount": amt, "paid": paid, "outstanding": out,
            "overdue_out": overdue_out, "not_due": not_due, "undated": undated,
            "max_overdue": max_od, "avg_overdue": avg_od, "rate": rate,
            "score": score, "invoices": inv,
        })
    rows.sort(key=lambda x: (-x["score"], -x["overdue_out"]))
    total = sum(x["score"] for x in rows) or 0
    cum = 0.0
    for r in rows:
        if r["score"] <= 0 or total <= 0:
            r["tier"] = "—"
            continue
        cum += r["score"]
        share = cum / total
        r["tier"] = "高" if share <= 0.60 + 1e-9 else ("中" if share <= 0.85 + 1e-9 else "低")
    return rows


def aging_table(items):
    out = []
    for name in BUCKET_ORDER:
        sel = [x for x in items if x["bucket"] == name and (x["outstanding"] or 0) > 0.005]
        amt = sum(x["outstanding"] for x in sel)
        out.append({"bucket": name, "amount": amt, "n": len(sel),
                    "customers": len({x["customer"] for x in sel}),
                    "max_overdue": max([x["overdue"] for x in sel], default=0)})
    return out


def forecast_rows(items, today, rate):
    periods = [("已到期未收", None, today - timedelta(days=1)),
               ("第 1 周", today, today + timedelta(days=6)),
               ("第 2 周", today + timedelta(days=7), today + timedelta(days=13)),
               ("第 3 周", today + timedelta(days=14), today + timedelta(days=20)),
               ("第 4 周", today + timedelta(days=21), today + timedelta(days=27)),
               ("第 4 周以后", today + timedelta(days=28), None),
               ("没填到期日", None, None)]
    rows = {p[0]: {"period": p[0], "start": p[1], "end": p[2], "amount": 0.0,
                   "n": 0, "customers": set()} for p in periods}
    for d in items:
        out = max(d["outstanding"] or 0, 0)
        if out <= 0.005:
            continue
        sch = d["schedule"]
        if sch is None:
            key = "没填到期日"
        elif sch < today:
            key = "已到期未收"
        elif sch <= today + timedelta(days=6):
            key = "第 1 周"
        elif sch <= today + timedelta(days=13):
            key = "第 2 周"
        elif sch <= today + timedelta(days=20):
            key = "第 3 周"
        elif sch <= today + timedelta(days=27):
            key = "第 4 周"
        else:
            key = "第 4 周以后"
        rows[key]["amount"] += out
        rows[key]["n"] += 1
        rows[key]["customers"].add(d["customer"])
    out = []
    for p in periods:
        r = rows[p[0]]
        r["forecast"] = r["amount"] * rate
        out.append(r)
    return out


def forecast_total(fc):
    """4 周合计：已到期未收 + 第 1-4 周。已到期的那部分按同一回款率估，口径写在文件里"""
    keep = ("已到期未收", "第 1 周", "第 2 周", "第 3 周", "第 4 周")
    return sum(f["forecast"] for f in fc if f["period"] in keep)


def priority_invoices(items):
    sel = [x for x in items if x["overdue"] > 0 and (x["outstanding"] or 0) > 0.005]
    sel.sort(key=lambda x: (-(x["score"] * x["weight"]), -x["overdue"], -x["outstanding"]))
    return sel


# ---------- 检查 ----------

def validate_ar(items, cols, grades, grade_given):
    prob = []

    def add(lv, d, what, fix):
        prob.append((lv, d["customer"] or "（没写客户）", d["row"], what, fix))

    def bad_role(d, role):
        return any(b[0] == role for b in d["bad"])

    seen = {}
    for d in items:
        if d["invoice"]:
            seen.setdefault(d["invoice"], []).append(d)

    for d in items:
        for role, kind, raw in d["bad"]:
            label = NAME_AR.get(role, role)
            if kind == "date":
                add("✘", d, f"「{label}」认不出日期：{raw}",
                    "改成 2026-09-01 这样（或 Excel 日期格式、2026年9月1日、20260901）；"
                    "只写「9月1日」没有年份认不出，补上年份；没有这一项的留空")
            else:
                add("✘", d, f"「{label}」不是数字：{raw}",
                    "只填数字，不要写「元」「天」「月结」；金额可以带千分位，账期只写天数")
        if not d["customer"]:
            add("✘", d, "客户空着", "每一行都要写客户名称：账龄、汇总和催收清单都按客户归集")
        if not d["invoice"]:
            add("⚠", d, "发票号空着", "补上发票号：回款记录的发票号靠它对上，重复发票也靠它查")
        elif len(seen.get(d["invoice"], [])) > 1:
            rows = "、".join(str(x["row"]) for x in seen[d["invoice"]])
            add("✘", d, f"发票号「{d['invoice']}」重复（第 {rows} 行）",
                "一张发票一行：重复的合并金额或改成正确的发票号；"
                "一张发票拆成多行收款的，写成「发票号-1」「发票号-2」，不然应收和账龄会算重")
        if d["amount"] is None:
            if not bad_role(d, "amount"):
                add("✘", d, "应收金额空着", "补上这张发票的应收金额（价税合计），账龄和催收优先级都要用")
        elif d["amount"] < 0:
            add("✘", d, f"应收金额是负数：{money(d['amount'])}",
                "确认是不是红字发票或退货冲销：是的话在备注写清「红字」并单独核对；"
                "不是就改成正数。本脚本不自动用红字冲抵蓝字")
        if d["paid"] is not None and d["paid"] < 0:
            add("✘", d, f"已收金额是负数：{money(d['paid'])}",
                "已收不能为负：退款、红冲请在回款记录里单独记，别写成负数")
        if (d["amount"] is not None and d["amount"] >= 0 and d["paid"] is not None
                and d["paid"] > d["amount"] + 0.005):
            add("✘", d, f"已收 {money(d['paid'], 2)} 大于应收 {money(d['amount'], 2)}"
                        f"（多 {money(d['paid'] - d['amount'], 2)}）",
                "先核对：多收的钱是不是别的发票的回款记错了行，或者要退款/抵下一张；"
                "改对之后未收才不会变成负数，账龄才算得准")
        if d["issue"] is None and not bad_role(d, "issue"):
            add("✘", d, "缺开票日", "补上开票日：到期日 = 开票日 + 账期，没有它算不出账龄")
        if d["terms"] is None:
            if not bad_role(d, "terms"):
                add("✘", d, "缺账期", "补上账期天数（合同或订单上约定的付款期限，比如 30、60、90）")
        elif d["terms"] < 0:
            add("✘", d, f"账期是负数：{d['terms']:g} 天", "账期填正数天数；预收款不是应收，别放这张表")
        elif d["terms"] > 365:
            add("⚠", d, f"账期 {d['terms']:g} 天，超过一年", "确认是不是把账期写成了金额或年份；"
                                                          "确实是长账期的，在备注里写清合同依据")
        if d["promise"] and d["due"] and d["promise"] < d["due"] - timedelta(days=1):
            add("·", d, f"约定回款日 {fmt_d(d['promise'])} 早于到期日 {fmt_d(d['due'])}",
                "按约定回款日排预测，但账龄仍从到期日起算；确认是不是双方另行约定了提前付款")
        if d["promise"] is None and str(d["promise_raw"] or "").strip() and not bad_role(d, "promise"):
            add("⚠", d, f"约定回款日认不出：{d['promise_raw']}", "改成 2026-12-20 这样；没有就留空，预测按到期日排")
        if grade_given and d["customer"] and d["customer"] not in grades:
            add("·", d, f"客户「{d['customer']}」不在分级表里", "按一般客户（权重 1.0）算；"
                                                             "要区分轻重缓急就在分级表里补上 A/B/C")
        elif grade_given and d["customer"] in grades and grade_key(grades[d["customer"]]) not in GRADE_WEIGHT:
            add("⚠", d, f"客户「{d['customer']}」的分级「{grades[d['customer']]}」认不出",
                "分级写 A、B、C（或甲、乙、丙、重点、一般、普通）；认不出的按 1.0 算")
    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[2]))
    return prob


def validate_pay(pays, ar_items):
    prob = []
    by_inv = {}
    for d in ar_items:
        if d["invoice"]:
            by_inv.setdefault(d["invoice"], []).append(d)
    customers = {d["customer"] for d in ar_items}
    paid_by_inv = {}
    paid_by_cust = {}
    for p in pays:
        for role, kind, raw in p["bad"]:
            label = NAME_PAY.get(role, role)
            if kind == "date":
                prob.append(("✘", "回款记录", p["row"], f"「{label}」认不出日期：{raw}",
                             "改成 2026-11-20 这样；日期用来算回款节奏，认不出就不参与"))
            else:
                prob.append(("✘", "回款记录", p["row"], f"「{label}」不是数字：{raw}", "只填数字"))
        if not p["customer"]:
            prob.append(("✘", "回款记录", p["row"], "客户空着", "补上客户名称"))
        elif p["customer"] not in customers:
            prob.append(("⚠", "回款记录", p["row"],
                         f"客户「{p['customer']}」在应收明细里没有", "确认名称写法是不是和应收明细一致（别多空格、别用简称）"))
        if p["amount"] is None:
            prob.append(("✘", "回款记录", p["row"], "回款金额空着或不是数字", "补上金额；只填数字"))
        elif p["amount"] < 0:
            prob.append(("✘", "回款记录", p["row"], f"回款金额是负数：{money(p['amount'])}", "退款请单独记，不要写成负数"))
        if p["invoice"]:
            if p["invoice"] not in by_inv:
                prob.append(("⚠", "回款记录", p["row"],
                             f"发票号「{p['invoice']}」在应收明细里找不到", "核对发票号写法；找不到的这笔按客户汇总，不摊到具体发票"))
            else:
                paid_by_inv[p["invoice"]] = paid_by_inv.get(p["invoice"], 0) + (p["amount"] or 0)
        else:
            paid_by_cust[p["customer"]] = paid_by_cust.get(p["customer"], 0) + (p["amount"] or 0)
    # 回款记录合计和已收金额列核对：按客户比
    ar_paid = {}
    for d in ar_items:
        ar_paid[d["customer"]] = ar_paid.get(d["customer"], 0) + (d["paid"] or 0)
    by_cust_inv = {}
    for inv, s in paid_by_inv.items():
        for d in by_inv.get(inv, []):
            by_cust_inv[d["customer"]] = by_cust_inv.get(d["customer"], 0) + s
    for cust in sorted(set(ar_paid) | set(by_cust_inv) | set(paid_by_cust)):
        rec_sum = by_cust_inv.get(cust, 0) + paid_by_cust.get(cust, 0)
        col = ar_paid.get(cust, 0)
        if rec_sum and abs(rec_sum - col) > 0.01:
            prob.append(("⚠", cust, "", f"回款记录合计 {money(rec_sum, 2)}，已收金额列合计 {money(col, 2)}，"
                                        f"差 {money(rec_sum - col, 2)}",
                         "两处口径要一致：以财务到账为准，把已收金额列补上，或者在回款记录里补录；"
                         "本脚本的未收按已收金额列算，回款记录只用来核对和预测"))
    return prob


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,]+(?:\.\d+)?", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

HEAD_FILL = "DCE6F1"
RED = "FFC7CE"
YELLOW = "FFEB9C"
GREEN = "C6EFCE"
GREY = "EDEDED"


def write_head(ws, head, widths, row=1, freeze=None):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    if freeze:
        ws.freeze_panes = freeze
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def aging_xlsx(out, items, cust_rows, aging, priority, fc, rate, today, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    red = PatternFill("solid", fgColor=RED)
    yellow = PatternFill("solid", fgColor=YELLOW)
    green = PatternFill("solid", fgColor=GREEN)
    grey = PatternFill("solid", fgColor=GREY)

    # 一、总表
    ws = wb.active
    ws.title = "总表"
    head = ["序号", "客户", "分级", "发票号", "开票日", "账期(天)", "到期日", "约定回款日",
            "应收金额", "已收金额", "未收金额", "逾期天数", "账龄段", "提示"]
    write_head(ws, head, [5, 20, 6, 16, 11, 8, 11, 12, 13, 13, 13, 8, 12, 34], freeze="C2")
    ws.auto_filter.ref = f"A1:N{len(items) + 1}"
    cust_order = {r["customer"]: i for i, r in enumerate(cust_rows)}
    rows = sorted(items, key=lambda x: (cust_order.get(x["customer"], 999), -x["overdue"], x["invoice"]))
    for i, d in enumerate(rows, 2):
        tips = []
        if d["bucket"] == "日期不全":
            tips.append("缺开票日或账期，算不出账龄")
        if d["bucket"] == "已结清":
            tips.append("已收完")
        if d["promise"] and d["due"] and d["promise"] < d["due"] - timedelta(days=1):
            tips.append("约定回款日早于到期日")
        if d["overdue"] > 180:
            tips.append("超 180 天，注意 3 年诉讼时效")
        vals = [i - 1, d["customer"], d["grade"], d["invoice"], d["issue"], d["terms"],
                d["due"], d["promise"], d["amount"], d["paid"], d["outstanding"],
                d["overdue"], d["bucket"], "；".join(tips)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (5, 7, 8):
                c.number_format = "yyyy-mm-dd"
            elif j in (9, 10, 11):
                c.number_format = "#,##0.00"
            if j in (1, 3, 6, 12, 13):
                c.alignment = Alignment(horizontal="center")
        if d["bucket"] == "已结清":
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = grey
        elif d["overdue"] > 90:
            for j in (7, 11, 12, 13):
                ws.cell(i, j).fill = red
        elif d["overdue"] > 0:
            for j in (7, 11, 12, 13):
                ws.cell(i, j).fill = yellow

    # 二、按客户
    ws2 = wb.create_sheet("按客户")
    head = ["顺位", "客户", "分级", "发票数", "应收合计", "已收合计", "未收合计",
            "其中逾期", "其中未到期", "最大逾期天数", "平均逾期天数", "回款率",
            "加权分", "优先级", "本周动作"]
    write_head(ws2, head, [5, 20, 6, 7, 14, 14, 14, 14, 13, 10, 10, 8, 14, 7, 46], freeze="C2")
    for i, r in enumerate(cust_rows, 2):
        vals = [i - 1, r["customer"], r["grade"], r["n"], r["amount"], r["paid"], r["outstanding"],
                r["overdue_out"], r["not_due"], r["max_overdue"],
                round(r["avg_overdue"], 1), r["rate"], round(r["score"], 0), r["tier"],
                TIER_ACTION.get(r["tier"], "")]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i, j, v)
            if j in (5, 6, 7, 8, 9):
                c.number_format = "#,##0.00"
            elif j == 12:
                c.number_format = "0.0%"
            elif j == 13:
                c.number_format = "#,##0"
            if j in (1, 3, 4, 10, 11, 14):
                c.alignment = Alignment(horizontal="center")
        if r["tier"] == "高":
            ws2.cell(i, 14).fill = red
        elif r["tier"] == "中":
            ws2.cell(i, 14).fill = yellow
        elif r["tier"] == "低":
            ws2.cell(i, 14).fill = green

    # 三、账龄分段
    ws3 = wb.create_sheet("账龄分段")
    total_out = sum(a["amount"] for a in aging)
    total_amt = sum(max(x["amount"] or 0, 0) for x in valid_amounts(items))
    total_paid = sum(max(x["paid"] or 0, 0) for x in valid_amounts(items))
    ws3["A1"] = f"应收账款账龄分段（基准日 {today.isoformat()}）"
    ws3["A1"].font = Font(bold=True, size=13)
    lines = [
        f"应收合计 {money(total_amt)} 元，已收 {money(total_paid)} 元，"
        f"回款率 {pct(rate_of(total_paid, total_amt))}，未收 {money(total_out)} 元",
        f"逾期未收 {money(sum(a['amount'] for a in aging if a['bucket'] not in ('未到期', '已结清', '日期不全')))} 元，"
        f"占未收 {pct(sum(a['amount'] for a in aging if a['bucket'] not in ('未到期', '已结清', '日期不全')) / total_out if total_out else None)}；"
        f"预测用历史回款率 {pct(rate)}",
    ]
    for i, t in enumerate(lines, 2):
        ws3.cell(i, 1, t)
    hrow = 4
    head = ["账龄段", "未收金额", "占未收比例", "发票数", "客户数", "最长逾期天数", "口径说明"]
    write_head(ws3, head, [14, 16, 12, 8, 8, 12, 52], row=hrow, freeze=f"C{hrow + 1}")
    for i, a in enumerate(aging, hrow + 1):
        vals = [a["bucket"], a["amount"], (a["amount"] / total_out if total_out else 0),
                a["n"], a["customers"], a["max_overdue"], BUCKET_TALK.get(a["bucket"], "")]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(i, j, v)
            if j == 2:
                c.number_format = "#,##0.00"
            elif j == 3:
                c.number_format = "0.0%"
            elif j in (4, 5, 6):
                c.alignment = Alignment(horizontal="center")
        if a["bucket"] == "180 天以上" and a["amount"] > 0:
            ws3.cell(i, 1).fill = red
        elif a["bucket"] in ("91-180 天",) and a["amount"] > 0:
            ws3.cell(i, 1).fill = yellow
    r = hrow + 1 + len(aging)
    vals = ["合计", total_out, 1 if total_out else 0, sum(a["n"] for a in aging),
            len({x["customer"] for x in items if (x["outstanding"] or 0) > 0.005}), "", ""]
    for j, v in enumerate(vals, 1):
        c = ws3.cell(r, j, v)
        c.font = Font(bold=True)
        if j == 2:
            c.number_format = "#,##0.00"
            c.value = total_out
        elif j == 3:
            c.number_format = "0.0%"
            c.value = 1 if total_out else 0

    # 四、催收清单（工作簿里的只读版）
    ws4 = wb.create_sheet("催收清单")
    head = ["顺位", "优先级", "客户", "分级", "发票号", "未收金额", "到期日", "约定回款日",
            "逾期天数", "账龄段", "建议动作", "沟通要点"]
    write_head(ws4, head, [5, 7, 20, 6, 16, 14, 11, 12, 8, 12, 40, 52], freeze="C2")
    for i, d in enumerate(priority, 2):
        tier = next((x["tier"] for x in cust_rows if x["customer"] == d["customer"]), "—")
        vals = [i - 1, tier, d["customer"], d["grade"], d["invoice"], d["outstanding"],
                d["due"], d["promise"], d["overdue"], d["bucket"],
                TIER_ACTION.get(tier, ""), BUCKET_TALK.get(d["bucket"], "")]
        for j, v in enumerate(vals, 1):
            c = ws4.cell(i, j, v)
            if j in (7, 8):
                c.number_format = "yyyy-mm-dd"
            elif j == 6:
                c.number_format = "#,##0.00"
            if j in (1, 2, 4, 9, 10):
                c.alignment = Alignment(horizontal="center")
        if tier == "高":
            ws4.cell(i, 2).fill = red
        elif tier == "中":
            ws4.cell(i, 2).fill = yellow

    # 五、回款预测
    ws5 = wb.create_sheet("回款预测")
    ws5["A1"] = f"未来 4 周回款预测（基准日 {today.isoformat()}，历史回款率 {pct(rate)}）"
    ws5["A1"].font = Font(bold=True, size=13)
    ws5["A2"] = ("口径：每张发票按「约定回款日」排期，没填的按到期日（开票日 + 账期）；"
                 "预计回款 = 该期到期未收金额 × 历史回款率，只做资金安排参考，不是承诺。")
    ws5["A2"].alignment = Alignment(wrap_text=False)
    hrow = 4
    head = ["期间", "起始", "结束", "到期未收金额", "发票数", "客户数", "预计回款", "说明"]
    write_head(ws5, head, [14, 11, 11, 16, 8, 8, 16, 46], row=hrow, freeze=f"C{hrow + 1}")
    for i, f in enumerate(fc, hrow + 1):
        vals = [f["period"], f["start"], f["end"], f["amount"], f["n"], len(f["customers"]),
                f["forecast"], "已过约定回款日，先催这部分" if f["period"] == "已到期未收"
                else ("不计入 4 周合计" if f["period"] in ("第 4 周以后", "没填到期日") else "")]
        for j, v in enumerate(vals, 1):
            c = ws5.cell(i, j, v)
            if j in (2, 3):
                c.number_format = "yyyy-mm-dd"
            elif j in (4, 7):
                c.number_format = "#,##0.00"
            if j in (5, 6):
                c.alignment = Alignment(horizontal="center")
    four = forecast_total(fc)
    r = hrow + 1 + len(fc)
    ws5.cell(r, 1, "未来 4 周合计（含已到期未收）").font = Font(bold=True)
    ws5.cell(r, 4, sum(f["amount"] for f in fc if f["period"] != "第 4 周以后"
                       and f["period"] != "没填到期日")).number_format = "#,##0.00"
    ws5.cell(r, 7, four).number_format = "#,##0.00"
    r += 2
    for line in meta:
        ws5.cell(r, 1, line)
        r += 1
    wb.save(str(out))


def call_xlsx(out, priority, cust_rows, today):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    wb = Workbook()
    ws = wb.active
    ws.title = "催收清单"
    ws["A1"] = f"催收清单（基准日 {today.isoformat()}，按优先级排序；后四列留空，打电话时填）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["顺位", "优先级", "客户", "分级", "发票号", "未收金额", "到期日", "逾期天数",
            "账龄段", "建议动作", "沟通要点", "负责人", "联系日期", "承诺回款日", "跟进结果"]
    write_head(ws, head, [5, 7, 20, 6, 16, 14, 11, 8, 12, 40, 52, 10, 12, 12, 30], row=2,
               freeze="C3")
    for i, d in enumerate(priority, 3):
        tier = next((x["tier"] for x in cust_rows if x["customer"] == d["customer"]), "—")
        vals = [i - 2, tier, d["customer"], d["grade"], d["invoice"], d["outstanding"],
                d["due"], d["overdue"], d["bucket"], TIER_ACTION.get(tier, ""),
                BUCKET_TALK.get(d["bucket"], ""), "", "", "", ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (7, 13, 14):
                c.number_format = "yyyy-mm-dd"
            elif j == 6:
                c.number_format = "#,##0.00"
            if j in (1, 2, 4, 8, 9):
                c.alignment = Alignment(horizontal="center")
    ws2 = wb.create_sheet("填表说明")
    notes = [
        "这份清单一行一张逾期发票，按「未收金额 × 逾期天数 × 客户分级权重」从高到低排。",
        "负责人：填跟这个客户的业务或财务负责人，一家客户固定一个人，别轮流打。",
        "联系日期：写下这次沟通的日期；承诺回款日：对方口头或书面答应的到账日。",
        "跟进结果：写「已承诺 / 流程中 / 有争议 / 联系不上 / 待法务」，下次打之前先看上一行。",
        "账龄段和沟通要点是按逾期天数自动给的，实际说什么按双方关系和合同来。",
        "已经收完或金额为 0 的发票不在清单里；回款到账后回应收明细里更新已收金额再重跑。",
    ]
    for i, t in enumerate(notes, 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 100
    wb.save(str(out))


# ---------- Markdown ----------

def plan_md(out, items, cust_rows, aging, priority, fc, rate, today, meta):
    total_amt = sum(max(x["amount"] or 0, 0) for x in valid_amounts(items))
    total_paid = sum(max(x["paid"] or 0, 0) for x in valid_amounts(items))
    total_out = sum(max(x["outstanding"] or 0, 0) for x in items)
    overdue_out = sum(max(x["outstanding"] or 0, 0) for x in items if x["overdue"] > 0)
    overdue_inv = [x for x in items if x["overdue"] > 0 and (x["outstanding"] or 0) > 0.005]
    L = []
    L.append(f"# 应收账款催收计划（基准日 {today.isoformat()}）\n")
    L.append("## 一、总体情况\n")
    L.append(f"- 应收合计 **{money(total_amt)} 元**，已收 {money(total_paid)} 元，"
             f"回款率 **{pct(rate_of(total_paid, total_amt))}**，未收 **{money(total_out)} 元**。")
    L.append(f"- 逾期未收 **{money(overdue_out)} 元**，占未收 {pct(overdue_out / total_out if total_out else None)}，"
             f"涉及 {len({x['customer'] for x in overdue_inv})} 家客户、{len(overdue_inv)} 张发票。")
    top = [r for r in cust_rows if r["score"] > 0][:3]
    if top:
        L.append("- 按加权分排在前三家：" + "、".join(
            f"{r['customer']}（逾期 {money(r['overdue_out'])} 元，最长 {r['max_overdue']} 天）" for r in top) + "。")
    L.append(f"- 未来 4 周预计回款 **{money(forecast_total(fc))} 元**"
             f"（按历史回款率 {pct(rate)} 估，含已到期未收）。\n")

    L.append("## 二、账龄分布\n")
    L.append("| 账龄段 | 未收金额（元） | 占未收 | 发票数 | 客户数 | 最长逾期 | 口径 |")
    L.append("|---|---:|---:|---:|---:|---:|---|")
    for a in aging:
        if a["n"] == 0:
            continue
        L.append(f"| {a['bucket']} | {money(a['amount'], 2)} | "
                 f"{pct(a['amount'] / total_out if total_out else 0)} | {a['n']} | "
                 f"{a['customers']} | {a['max_overdue']} 天 | {BUCKET_TALK.get(a['bucket'], '')} |")
    L.append(f"| **合计** | **{money(total_out, 2)}** | 100.0% | "
             f"{sum(a['n'] for a in aging)} | — | — | |\n")

    L.append("## 三、催收优先级\n")
    L.append("排序口径：每家客户 Σ（未收金额 × 逾期天数）× 客户分级权重；"
             "A 级 ×1.2、B 级 ×1.0、C 级 ×0.8、没分级的 ×1.0。"
             "按分数从高到低累计，累计前 60% 为高、60%–85% 为中、其余为低。\n")
    L.append("| 顺位 | 客户 | 分级 | 逾期未收（元） | 最大逾期 | 平均逾期 | 回款率 | 加权分 | 优先级 | 本周动作 |")
    L.append("|---:|---|---|---:|---:|---:|---:|---:|---|---|")
    for i, r in enumerate([x for x in cust_rows if x["score"] > 0], 1):
        L.append(f"| {i} | {r['customer']} | {r['grade'] or '—'} | {money(r['overdue_out'], 2)} | "
                 f"{r['max_overdue']} 天 | {r['avg_overdue']:.0f} 天 | {pct(r['rate'])} | "
                 f"{money(r['score'])} | {r['tier']} | {TIER_ACTION.get(r['tier'], '')} |")
    L.append("")

    L.append("## 四、逐户催收要点\n")
    for i, r in enumerate([x for x in cust_rows if x["score"] > 0], 1):
        inv = sorted([x for x in r["invoices"] if x["overdue"] > 0 and (x["outstanding"] or 0) > 0.005],
                     key=lambda x: (-x["overdue"], -x["outstanding"]))
        L.append(f"### {i}. {r['customer']}（{r['grade'] or '未分级'}）—— 优先级：{r['tier']}\n")
        L.append(f"- 逾期未收 **{money(r['overdue_out'], 2)} 元**，{len(inv)} 张发票，"
                 f"最长逾期 {r['max_overdue']} 天，回款率 {pct(r['rate'])}。")
        L.append(f"- 本周动作：{TIER_ACTION.get(r['tier'], '')}。")
        L.append("")
        L.append("| 发票号 | 未收金额（元） | 到期日 | 约定回款日 | 逾期天数 | 账龄段 | 沟通要点 |")
        L.append("|---|---:|---|---|---:|---|---|")
        for d in inv:
            L.append(f"| {d['invoice'] or '—'} | {money(d['outstanding'], 2)} | {fmt_d(d['due'])} | "
                     f"{fmt_d(d['promise']) or '—'} | {d['overdue']} | {d['bucket']} | "
                     f"{BUCKET_TALK.get(d['bucket'], '')} |")
        L.append("")
        talk = BUCKET_TALK.get(inv[0]["bucket"] if inv else "未到期", "")
        L.append(f"**沟通要点**：{talk}。开口先对账（金额、发票号、到期日），再问付款流程卡在哪一步，"
                 f"最后要一个明确的到账日期；对方说没钱，就问分期方案和能先付多少。\n")

    L.append("## 五、未来 4 周回款预测\n")
    L.append(f"口径：每张发票按「约定回款日」排期，没填约定回款日的按到期日（开票日 + 账期）排；"
             f"预计回款 = 该期间到期未收金额 × 历史回款率 **{pct(rate)}**"
             f"（历史回款率 = 已收合计 ÷ 应收合计，最高按 100%）。已到期未收单独一行，先催这部分；"
             f"4 周合计把它也算进来（按同一回款率估 4 周内能收回多少）。\n")
    L.append("| 期间 | 起始 | 结束 | 到期未收（元） | 发票数 | 客户数 | 预计回款（元） |")
    L.append("|---|---|---|---:|---:|---:|---:|")
    for f in fc:
        if f["n"] == 0 and f["period"] != "第 1 周":
            continue
        L.append(f"| {f['period']} | {fmt_d(f['start']) or '—'} | {fmt_d(f['end']) or '—'} | "
                 f"{money(f['amount'], 2)} | {f['n']} | {len(f['customers'])} | {money(f['forecast'], 2)} |")
    L.append(f"| **未来 4 周合计（含已到期未收）** | | | | | | **{money(forecast_total(fc), 2)}** |\n")

    L.append("## 六、沟通模板\n")
    L.append("把 {客户}、{发票号}、{金额}、{到期日}、{逾期天数} 换成实际内容；语气按客户分级和合作年限调，"
             "别一上来就提诉讼。\n")
    L.append("### 模板 1：到期前 7 天提醒（未到期）\n")
    L.append("> 您好，{客户}财务：贵司 {发票号} 发票金额 {金额} 元，{到期日} 到期。"
             "想提前确认一下付款审批走到哪一步、预计哪天能到账，我们好安排资金。"
             "随信附对账单，金额有出入请回复，我们当天核对。谢谢！\n")
    L.append("### 模板 2：逾期 1-30 天\n")
    L.append("> 您好，{客户}财务：{发票号} 发票金额 {金额} 元，{到期日} 已到期，今天逾期 {逾期天数} 天，"
             "系统里还没看到到账。麻烦确认是不是流程上卡住了，或者需要我们补什么单据。"
             "如果已经安排付款，请告知预计到账日，我们先在账上做个备注。\n")
    L.append("### 模板 3：逾期 31-90 天（书面催款函）\n")
    L.append("> 致 {客户}：截至今日，贵司下列发票已逾期：{发票号}，金额 {金额} 元，到期日 {到期日}，"
             "逾期 {逾期天数} 天。请于收到本函 7 个工作日内安排付款，或书面说明付款计划。"
             "如对金额或货物有异议，请在 3 个工作日内提出并附依据，逾期未回复我们将按合同约定处理。\n")
    L.append("### 模板 4：逾期 90 天以上（升级）\n")
    L.append("> 致 {客户}：{发票号} 项下 {金额} 元已逾期 {逾期天数} 天，经多次沟通仍未到账。"
             "现正式通知：请于 {承诺日} 前付清；逾期我们将按合同第 X 条暂停供货/服务，"
             "并保留通过诉讼或仲裁追索本金、违约金和实现债权费用的权利。如已付款，请提供付款凭证。\n")
    L.append("**内部升级路径**：逾期 30 天业务负责人 → 60 天财务负责人 → 90 天总经理/法务 →"
             "180 天评估诉讼、仲裁或坏账计提。每一步留书面记录（邮件、盖章催款函、快递单）。\n")

    L.append("## 七、口径和没算的\n")
    for t in [
        f"基准日 {today.isoformat()}；账龄从到期日（开票日 + 账期天数）起算，"
        f"逾期天数 = 基准日 − 到期日，只对未收金额大于 0 的发票算。",
        "账龄分段：未到期（≤0 天）、1-30、31-60、61-90、91-180、180 天以上（>180）；"
        "已收完的发票不进账龄表，缺开票日或账期的单列「日期不全」。",
        "逾期金额只算未收部分（应收金额 − 已收金额），不是发票全额。",
        "回款率 = 已收合计 ÷ 应收合计，按客户和整体各算一次；超过 100% 的按 100% 显示，"
        "多收的情况 check 会单独列出来。",
        "催收优先级 = Σ（每张逾期发票的未收金额 × 逾期天数）× 客户分级权重；"
        "分级只改排序，不改金额。",
        "回款预测只按约定回款日（没有就按到期日）排期，再乘历史回款率；"
        "没有考虑对方实际资金状况、季节性、争议扣款，不能当现金流预算用。",
        "没算的：违约金、逾期利息、坏账准备、催收费用、诉讼时效中断；这些按合同和财务制度单独算。",
        "表里的已收金额列是主口径；回款记录用来核对和估回款率，两边不一致会在 check 里提示。",
    ]:
        L.append(f"- {t}")
    L.append("")
    L.append(f"> {DISCLAIM}")
    out.write_text("\n".join(L), encoding="utf-8")


# ---------- 读入 ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-15 这样")
        return d
    return date.today()


def load_ar(a, need_grades=False):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    rows, sheet = read_rows(f, getattr(a, "sheet", None))
    hrow, cols = find_header(rows, ALIASES_AR, ORDER_AR)
    if hrow is None or "customer" not in cols:
        raise hk.UserError("没认出「客户」列：表头写上 客户 / 客户名称，表头放在前几行，别合并单元格")
    for role in ("amount", "issue", "terms"):
        if role not in cols:
            raise hk.UserError(f"没认出「{NAME_AR[role]}」列：账龄靠 开票日 + 账期 算，"
                               f"表头写成 {NAME_AR[role]} / {ALIASES_AR[role][0]}")
    head = rows[hrow] or []
    units = {}
    for k in ("amount", "paid"):
        if k in cols and cols[k] < len(head):
            units[k] = unit_of(head[cols[k]])
    recs = parse_ar(rows, hrow, cols, units)
    if not recs:
        raise hk.UserError("表头认出来了，但一行应收也没读到：检查是不是从表头下面就开始空着")
    return f, sheet, cols, recs, units


def load_payments(a, ar_items):
    if not getattr(a, "payments", None):
        return None, None, None, {}
    f = hk.need_file(a.payments, ".xlsx", ".xlsm", ".csv", ".xls")
    rows, sheet = read_rows(f)
    hrow, cols = find_header(rows, ALIASES_PAY, ORDER_PAY)
    if hrow is None or "customer" not in cols or "amount" not in cols:
        raise hk.UserError("回款记录里没认出「客户」或「回款金额」列：表头写成 客户 / 回款日 / 发票号 / 金额")
    head = rows[hrow] or []
    units = {}
    if "amount" in cols and cols["amount"] < len(head):
        units["amount"] = unit_of(head[cols["amount"]])
    recs = parse_payments(rows, hrow, cols, units)
    return f, sheet, recs, cols


def load_grades(a, need=False):
    if not getattr(a, "grades", None):
        if need:
            raise hk.UserError("要按客户分级加权，请用 --grades 指分级表（客户、客户分级 两列）")
        return None, None, {}
    f = hk.need_file(a.grades, ".xlsx", ".xlsm", ".csv", ".xls")
    rows, sheet = read_rows(f)
    hrow, cols = find_header(rows, ALIASES_GRADE, ORDER_GRADE)
    if hrow is None or "customer" not in cols or "grade" not in cols:
        raise hk.UserError("分级表里没认出「客户」或「客户分级」列：表头写成 客户 / 分级")
    return f, sheet, parse_grades(rows, hrow, cols)


def parse_rate(a):
    if getattr(a, "rate", None) in (None, ""):
        return None
    s = str(a.rate).strip()
    try:
        v = float(s[:-1]) / 100 if s.endswith("%") else float(s)
    except ValueError:
        raise hk.UserError("--rate 写成 0.6 或 60% 这样")
    if not 0 <= v <= 1:
        raise hk.UserError("--rate 要在 0 到 1 之间（或 0%–100%）")
    return v


# ---------- 命令 ----------

def cmd_plan(a):
    f, sheet, cols, ar_recs, units = load_ar(a)
    today = base_date(a)
    gf, gsheet, grades = load_grades(a)
    pf, psheet, pays, pcols = load_payments(a, ar_recs)
    items = [enrich(r, today, grades) for r in ar_recs]
    prob = validate_ar(items, cols, grades, gf is not None)
    if pays is not None:
        prob += validate_pay(pays, items)
    cust_rows = customer_summary(items, today)
    aging = aging_table(items)
    total_amt = sum(max(x["amount"] or 0, 0) for x in valid_amounts(items))
    total_paid = sum(max(x["paid"] or 0, 0) for x in valid_amounts(items))
    hist_rate = (min(total_paid / total_amt, 1.0) if total_amt > 0 else 0.0)
    rate_arg = parse_rate(a)
    rate = rate_arg if rate_arg is not None else hist_rate
    fc = forecast_rows(items, today, rate)
    priority = priority_invoices(items)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "应收账龄表.xlsx")
    doc = hk.new_path(out_dir / "催收计划.md")
    call = hk.new_path(out_dir / "催收清单.xlsx")

    meta = [f"数据来源：{f.name}" + (f"（工作表「{sheet}」）" if sheet else "")
            + (f"；回款记录 {pf.name}" if pf else "") + (f"；分级表 {gf.name}" if gf else ""),
            "算法：到期日 = 开票日 + 账期；逾期天数 = 基准日 − 到期日；"
            "优先级 = Σ（未收 × 逾期天数）× 分级权重；预测 = 到期未收 × 历史回款率。"]
    aging_xlsx(xls, items, cust_rows, aging, priority, fc, rate, today, meta)
    plan_md(doc, items, cust_rows, aging, priority, fc, rate, today, meta)
    call_xlsx(call, priority, cust_rows, today)

    total_out = sum(max(x["outstanding"] or 0, 0) for x in items)
    overdue_out = sum(max(x["outstanding"] or 0, 0) for x in items if x["overdue"] > 0)
    bad = [p for p in prob if p[0] == "✘"]
    print(f"读表：{f.name}" + (f"（工作表「{sheet}」）" if sheet else "")
          + f"　{len(items)} 张发票、{len(cust_rows)} 家客户"
          + (f"；回款记录 {len(pays)} 行" if pays is not None else "；没给回款记录")
          + (f"；分级表 {len(grades)} 家" if gf else "；没给分级表"))
    print(f"基准日 {today.isoformat()}　历史回款率 {pct(hist_rate)}"
          + (f"（用 --rate 指定为 {pct(rate)}）" if rate_arg is not None else ""))
    print("认出 " + str(len(cols)) + " 列：" + "、".join(NAME_AR[r] for r in ORDER_AR if r in cols))

    print(f"\n一、总体：应收 {money(total_amt)}　已收 {money(total_paid)}　"
          f"未收 {money(total_out)}　逾期 {money(overdue_out)}"
          f"（占未收 {pct(overdue_out / total_out if total_out else None)}）")

    print("\n二、账龄分布")
    rows = [[a["bucket"], money(a["amount"], 2),
             pct(a["amount"] / total_out if total_out else 0), a["n"], a["customers"],
             a["max_overdue"]] for a in aging if a["n"] > 0]
    print_table(["账龄段", "未收金额", "占未收", "发票", "客户", "最长逾期"], rows)

    print("\n三、催收优先级")
    rows = [[i, r["customer"], r["grade"] or "—", money(r["overdue_out"]), r["max_overdue"],
             r["tier"]] for i, r in enumerate([x for x in cust_rows if x["score"] > 0][:8], 1)]
    print_table(["顺位", "客户", "分级", "逾期未收", "最长", "优先级"], rows)

    print("\n四、未来 4 周回款预测")
    rows = [[x["period"], money(x["amount"]), x["n"], money(x["forecast"])]
            for x in fc if x["n"] > 0]
    print_table(["期间", "到期未收", "发票", "预计回款"], rows)

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条"
          + ("（先跑 check 看怎么改）" if bad else ""))

    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：总表（一行一张发票）、按客户、账龄分段、催收清单、回款预测")
    print(f"  {doc}")
    print("    七个部分：总体、账龄分布、优先级、逐户要点（带话术）、4 周预测、沟通模板、口径")
    print(f"  {call}")
    print("    一张可打印的催收清单：后四列留空，打电话时填负责人、联系日期、承诺日和结果")
    return 0


def cmd_check(a):
    f, sheet, cols, ar_recs, units = load_ar(a)
    today = base_date(a)
    gf, gsheet, grades = load_grades(a)
    pf, psheet, pays, pcols = load_payments(a, ar_recs)
    items = [enrich(r, today, grades) for r in ar_recs]
    prob = validate_ar(items, cols, grades, gf is not None)
    if pays is not None:
        prob += validate_pay(pays, items)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"应收数据检查：{f.name}" + (f"（工作表「{sheet}」）" if sheet else "")
          + f"　{len(items)} 张发票　基准日 {today.isoformat()}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(NAME_AR[r] for r in ORDER_AR if r in cols)
          + ("；回款记录 " + "、".join(NAME_PAY[r] for r in ORDER_PAY if r in pcols) if pays is not None else ""))
    if "paid" not in cols:
        print("  ⚠ 没有「已收金额」列：全部按未收算，回款率会是 0")
    if "promise" not in cols:
        print("  · 没有「约定回款日」列：预测按到期日排，不影响账龄")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, nm, rn, what, fix) in enumerate(items_, 1):
            where = f"（第 {rn} 行）" if rn else ""
            print(f"  {i}. {nm}{where}　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话账龄、优先级和预测都会算歪")
    print()
    dump(warn, "⚠", "留意：数据缺口和两边对不上的地方")
    print()
    dump(info, "·", "看情况：提醒一下，不算错")

    print(f"\n合计：{len(items)} 张发票，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 plan；不然逾期金额和优先级都不可信。")
    else:
        print("✘ 没有；可以跑 plan 出账龄表、催收计划和催收清单。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()

    def d(days):
        return today - timedelta(days=days)

    def due_date(issue, terms):
        return issue + timedelta(days=terms)

    def future(base, days):
        # 给「约定回款日」一个未来日期
        return base + timedelta(days=days)

    # 客户, 发票号, 金额, 开票日(多少天前), 账期, 已收, 约定回款日
    rows = [
        # 华远建设（A）：验收用的那一张：开票日 = 基准日 −105 天，账期 30 → 逾期 75 天
        ["华远建设", "INV-2601-01", 480000, 105, 30, 100000, None],
        ["华远建设", "INV-2601-02", 260000, 40, 30, 0, None],
        ["华远建设", "INV-2601-03", 150000, 10, 60, 0, future(today, 75)],
        # 明远科技（B）
        ["明远科技", "INV-2602-01", 180000, 200, 30, 0, None],
        ["明远科技", "INV-2602-02", 96000, 95, 30, 96000, None],
        ["明远科技", "INV-2602-03", 210000, 65, 30, 60000, None],
        # 恒达物流（C）
        ["恒达物流", "INV-2603-01", 88000, 260, 30, 10000, None],
        ["恒达物流", "INV-2603-02", 45000, 20, 30, 0, future(today, 75)],
        # 新光电子（B）
        ["新光电子", "INV-2604-01", 130000, 8, 45, 0, None],
        ["新光电子", "INV-2604-02", 76000, 33, 30, 76000, None],
        # 海川建材（A）
        ["海川建材", "INV-2605-01", 260000, 150, 30, 0, None],
        ["海川建材", "INV-2605-02", 75000, 33, 30, 75000, None],
        # 蓝湾餐饮（C）
        ["蓝湾餐饮", "INV-2606-01", 52000, 300, 60, 12000, None],
        ["蓝湾餐饮", "INV-2606-02", 18000, 45, 30, 0, future(today, 75)],
        # 正泰机械（B）
        ["正泰机械", "INV-2607-01", 340000, 75, 30, 0, None],
        ["正泰机械", "INV-2607-02", 120000, 15, 30, 30000, None],
        # 故意留的数据问题
        ["蓝湾餐饮", "INV-2606-03", 30000, 45, 30, 32000, None],          # 已收 > 应收
        ["华远建设", "INV-2601-04", -20000, 60, 30, 0, None],             # 金额负数（红字）
        ["正泰机械", "INV-2607-03", 60000, 30, "月结30天", 0, None],      # 账期不是数字
        ["新光电子", "INV-2604-01", 130000, 8, 45, 0, None],              # 发票号重复
        ["恒达物流", "INV-2603-03", 25000, 30, 30, 0, "12月20日"],        # 日期认不出
    ]
    head = ["客户", "发票号", "应收金额（元）", "开票日", "账期(天)", "已收金额（元）", "约定回款日"]
    ar = Workbook()
    ws = ar.active
    ws.title = "应收明细"
    ws["A1"] = "示例应收明细（客户、发票号、金额都是编的，只用来试 check / plan）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, (cust, inv, amt, back, terms, paid, promise) in enumerate(rows, 3):
        issue = d(back)
        vals = [cust, inv, amt, issue, terms, paid,
                promise if isinstance(promise, date) else promise]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 4:
                c.number_format = "yyyy-mm-dd"
            elif j in (3, 6):
                c.number_format = "#,##0.00"
    for j, w in enumerate([16, 16, 16, 12, 10, 15, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"
    ar_out = hk.new_path(out_dir / "应收明细.xlsx")
    ar.save(str(ar_out))

    # 回款记录：大部分和已收金额一致，故意留一笔对不上、一笔发票号找不到
    pay_rows = [
        ["华远建设", "INV-2601-01", d(60), 100000],
        ["明远科技", "INV-2602-02", d(70), 96000],
        ["明远科技", "INV-2602-03", d(30), 60000],
        ["恒达物流", "INV-2603-01", d(80), 10000],
        ["蓝湾餐饮", "INV-2606-01", d(100), 12000],
        ["蓝湾餐饮", "INV-2606-03", d(40), 32000],
        ["海川建材", "INV-2605-02", d(20), 75000],
        ["正泰机械", "INV-2607-02", "不是日期", 30000],
        ["华远建设", "INV-2601-99", d(5), 30000],      # 发票号在应收明细里找不到
    ]
    pay = Workbook()
    ws2 = pay.active
    ws2.title = "回款记录"
    ws2["A1"] = "示例回款记录（一行一笔到账；发票号可以不填，只按客户汇总）"
    ws2["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["客户", "发票号", "回款日", "回款金额（元）"], 1):
        c = ws2.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(pay_rows, 3):
        for j, v in enumerate(row, 1):
            c = ws2.cell(i, j, v)
            if j == 3:
                c.number_format = "yyyy-mm-dd"
            elif j == 4:
                c.number_format = "#,##0.00"
    for j, w in enumerate([16, 16, 12, 15], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    pay_out = hk.new_path(out_dir / "回款记录.xlsx")
    pay.save(str(pay_out))

    # 客户分级
    grades = [["华远建设", "A"], ["海川建材", "A"], ["明远科技", "B"],
              ["新光电子", "B"], ["正泰机械", "B"], ["恒达物流", "C"], ["蓝湾餐饮", "C"]]
    gr = Workbook()
    ws3 = gr.active
    ws3.title = "客户分级"
    ws3["A1"] = "示例客户分级（A 重点 / B 一般 / C 普通，只影响催收排序）"
    ws3["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["客户", "客户分级"], 1):
        c = ws3.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(grades, 3):
        for j, v in enumerate(row, 1):
            ws3.cell(i, j, v)
    for j, w in enumerate([18, 12], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    gr_out = hk.new_path(out_dir / "客户分级.xlsx")
    gr.save(str(gr_out))

    check_row = due_date(d(105), 30)
    od = (today - check_row).days
    print(f"已存：{ar_out}")
    print(f"      {pay_out}")
    print(f"      {gr_out}")
    print(f"\n这份示例有 {len(rows)} 张发票、{len(grades)} 家客户，故意留了 5 处问题，"
          "用来试 check 能不能找出来：")
    print("  1. 蓝湾餐饮 INV-2606-03：已收 32,000 大于应收 30,000")
    print("  2. 华远建设 INV-2601-04：金额 -20,000（红字发票）")
    print("  3. 正泰机械 INV-2607-03：账期写成「月结30天」，不是数字")
    print("  4. 新光电子 INV-2604-01：发票号重复（两张一样的）")
    print("  5. 恒达物流 INV-2603-03：约定回款日写成「12月20日」，认不出")
    print("  回款记录里还有两处：一笔发票号找不到、一笔回款日不是日期。")
    print(f"\n账龄核对：华远建设 INV-2601-01 开票 {d(105).isoformat()}、账期 30 天、"
          f"到期 {check_row.isoformat()}，按 {today.isoformat()} 算逾期 {od} 天，"
          f"账龄段 {'61-90 天' if 61 <= od <= 90 else '（换基准日会变）'}。")
    print("\n接着跑：check 应收明细.xlsx --payments 回款记录.xlsx --grades 客户分级.xlsx"
          "\n　　　　plan 应收明细.xlsx --payments 回款记录.xlsx --grades 客户分级.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读应收明细、能写账龄表和催收清单"
        except Exception:  # noqa: BLE001
            can, ok = "能 import，但写不了文件", False
        print(f"openpyxl {openpyxl.__version__}：{can}")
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
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    print("Markdown 和 Excel 都是本机生成，不需要额外的包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    for name, help_text in (("plan", "出应收账龄表 Excel、催收计划 Markdown 和催收清单"),
                            ("check", "查应收明细和回款记录：金额、已收、日期、账期、发票号")):
        c = s.add_parser(name, help=help_text)
        c.add_argument("file", help="应收明细（Excel 或 CSV）")
        c.add_argument("--sheet", help="Excel 里第几张表")
        c.add_argument("--payments", help="回款记录（Excel 或 CSV），可选")
        c.add_argument("--grades", help="客户分级表（客户、分级），可选")
        c.add_argument("--today", help="按哪天算（默认今天），试数据时用")
        if name == "plan":
            c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
            c.add_argument("--rate", help="回款率覆盖：写 0.6 或 60%%（默认按历史回款率）")

    c = s.add_parser("sample", help="造示例：应收明细、回款记录、客户分级三个表，故意留 5 处问题")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天）")

    return hk.run(p, {"plan": cmd_plan, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
