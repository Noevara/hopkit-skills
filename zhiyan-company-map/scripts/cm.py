"""企业画像·上下游：读一张企业交易/合作记录表，在本机算清上下游关系、客户/供应商集中度、
账期与回款、风险对象和地区/行业分布，出《上下游关系.xlsx》和《企业画像.docx》。
只按这张表算，不联网、不调模型、不上传数据。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from collections import Counter
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

MAX_ROWS = 5000
CAP_AMOUNT = 100000000.0   # 单笔超过 1 亿，疑似单位写错
DORMANT_DAYS = 180         # 超过这么多天没交易，算休眠
LONG_TERMS = 90            # 账期超过这么多天，算长账期
HIGH_SHARE = 0.30          # 单一对象占比超过 30%，高度依赖
MID_SHARE = 0.15           # 单一对象占比超过 15%，较高依赖

DISCLAIM = ("口径：只按用户提供的这张交易/合作记录表计算，不代表完整工商信息、股权关系、诉讼和征信记录；"
            "金额单位按表头判断（表头写「万元」「千元」「百万元」「亿元」会自动换算，没写按元）；"
            "集中度以同一方向（采购/销售）的金额合计为分母；负数按原值计入并单独标记。")

# (内部字段, 中文名, 表头别名；按这个顺序认列，先认中的先占)
FIELDS = [
    ("date", "日期", ("日期", "交易日期", "成交日期", "业务日期", "记账日期", "发生日期", "时间")),
    ("ours", "我方主体", ("我方主体", "我方", "本企业", "本公司", "企业名称", "公司名称", "主体")),
    ("them", "对方主体", ("对方主体", "对方", "交易对方", "客户名称", "客户", "供应商名称", "供应商",
                          "对手方", "往来单位", "单位名称")),
    ("direction", "方向", ("方向", "交易类型", "业务类型", "收付方向", "类型")),
    ("amount", "金额", ("金额", "交易金额", "发生额", "含税金额", "不含税金额", "应收金额", "应付金额",
                        "付款金额", "收款金额", "采购金额", "销售金额")),
    ("terms", "账期", ("账期天数", "账期", "付款期限", "回款周期", "信用期", "付款周期", "结算周期")),
    ("status", "结算状态", ("结算状态", "回款状态", "收款状态", "付款状态", "结算情况", "状态")),
    ("region", "地区", ("地区", "区域", "省份", "所在地", "省市")),
    ("industry", "行业", ("行业", "所属行业", "行业类别", "行业类型")),
]
LABEL = {k: v for k, v, _ in FIELDS}

SALES_ALIAS = ("销售", "销项", "销售方", "收入", "卖", "出货", "发货", "下游", "应收", "sale", "sales")
BUY_ALIAS = ("采购", "采购方", "进项", "买", "进货", "上游", "应付", "purchase", "buy")
UNPAID_ALIAS = ("未结清", "未结算", "未回款", "未收款", "未付款", "未结", "未付", "未收",
                "欠款", "挂账", "待结", "待回款", "逾期", "未支付")
PARTIAL_ALIAS = ("部分结算", "部分回款", "部分收款", "部分付款", "已部分", "部分", "分期", "已结部分")
PAID_ALIAS = ("已结清", "已结算", "已结账", "已回款", "已收款", "已付款", "已支付", "结清", "已付",
              "已收", "已完成", "现结", "现金")


# ---------- 读数和认列 ----------

def norm_header(s):
    """表头归一：去括号里的单位/说明、去空格和标点。"""
    t = "" if s is None else str(s)
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　:：*]", "", t)


def clean(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def unit_of(h):
    """从表头判断金额单位。"""
    t = str(h or "")
    if "亿元" in t:
        return 100000000.0
    if "百万元" in t:
        return 1000000.0
    if "万元" in t:
        return 10000.0
    if "千元" in t:
        return 1000.0
    return 1.0


def unit_label(u):
    return {1.0: "元", 1000.0: "千元", 10000.0: "万元", 1000000.0: "百万元", 100000000.0: "亿元"}.get(u, "元")


def to_num(v, unit=1.0):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return round(float(v) * unit, 2)
    s = str(v).strip()
    if not s:
        return None
    s = s.replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    s = s.replace("￥", "").replace("¥", "").replace("$", "").replace("元", "")
    if s in ("", "-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    neg = neg or s.startswith("负") or s.startswith("-")
    s = s.lstrip("负-")
    if not re.fullmatch(r"[+]?\d+(?:\.\d+)?", s):
        return None
    x = float(s) * unit
    return round(-x if neg else x, 2)


def to_terms(v):
    """账期天数：支持 60、60天、月结60天、2个月。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return round(float(v), 1)
    s = str(v).strip()
    if not s:
        return None
    nums = re.findall(r"\d+(?:\.\d+)?", s.replace(",", ""))
    if not nums:
        return None
    x = float(nums[0])
    if "月" in s and "天" not in s:
        x *= 30
    elif "年" in s and "天" not in s and "月" not in s:
        x *= 365
    return round(x, 1)


def to_date(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        if 20000 < v < 80000:          # Excel 序列号
            return date(1899, 12, 30) + timedelta(days=int(v))
        s = str(int(v))
        if len(s) == 8:
            return _ymd(s)
        return None
    s = str(v).strip()
    if not s:
        return None
    s = s.replace("年", "-").replace("月", "-").replace("日", "")
    s = s.replace("/", "-").replace(".", "-").split("T")[0].split(" ")[0]
    m = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    if re.fullmatch(r"\d{8}", s):
        return _ymd(s)
    return None


def _ymd(s):
    try:
        return date(int(s[:4]), int(s[4:6]), int(s[6:8]))
    except ValueError:
        return None


def norm_direction(v):
    t = norm_header(v).lower()
    if not t:
        return None
    for k in SALES_ALIAS:
        if t == k or t.startswith(k):
            return "sales"
    for k in BUY_ALIAS:
        if t == k or t.startswith(k):
            return "purchase"
    return None


def dir_label(direction):
    return {"sales": "销售（下游/客户）", "purchase": "采购（上游/供应商）"}.get(direction, "—")


def norm_status(v):
    t = norm_header(v)
    if not t:
        return None
    for k in UNPAID_ALIAS:
        if t == k or t.startswith(k):
            return "unpaid"
    for k in PARTIAL_ALIAS:
        if t == k or t.startswith(k):
            return "partial"
    for k in PAID_ALIAS:
        if t == k or t.startswith(k):
            return "paid"
    return "other"


def grade(share):
    if share is None:
        return "—"
    if share > HIGH_SHARE:
        return "高度依赖"
    if share > MID_SHARE:
        return "较高"
    return "分散"


def find_header(rows):
    """在前 12 行里找表头，返回 (行号, {字段: 列号}, 金额单位)。

    三列齐全（对方/方向/金额）的行优先；缺列时也返回认得最多的那行，
    好让 load_records 报「少了哪一列」，而不是笼统说没找到表头。
    """
    best = (None, None, 1.0, -1)
    for i, r in enumerate(rows[:12]):
        cols, unit = {}, 1.0
        for j, cell in enumerate(r):
            h = norm_header(cell)
            if not h:
                continue
            for key, _, aliases in FIELDS:
                if key in cols:
                    continue
                if any(h == a or h.startswith(a) for a in aliases):
                    cols[key] = j
                    if key == "amount":
                        unit = unit_of(cell)
                    break
        if not cols:
            continue
        req = sum(1 for k in ("them", "direction", "amount") if k in cols)
        score = req * 100 + len(cols)
        if score > best[3]:
            best = (i, cols, unit, score)
    return best[0], best[1], best[2]


def read_table(f):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        rows = [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]
        return rows, "CSV", len(rows) > MAX_ROWS + 20
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise hk.UserError("没装 openpyxl：运行 pip install -r requirements.txt")
    try:
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        best = None
        for name in wb.sheetnames:
            rows = []
            for r in wb[name].iter_rows(values_only=True):
                rows.append(list(r))
                if len(rows) > MAX_ROWS + 20:
                    break
            if not rows:
                continue
            hr, cols, _ = find_header(rows)
            score = len(cols) if hr is not None else 0
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None or best[0] == 0:
            raise hk.UserError("这个 Excel 是空的，或者没找到表头")
        rows = best[2]
        return rows, best[1], len(rows) > MAX_ROWS + 20
    finally:
        wb.close()


def add_issue(issues, row, level, kind, detail, them="", amount=None):
    issues.append({"row": row, "level": level, "kind": kind, "detail": detail,
                   "them": them or "", "amount": amount})


def load_records(f):
    """读表、认列、逐行解析；返回 (记录, 数据问题, 元信息)。重复行去重，方向认不出的不算。"""
    rows, sheet, truncated = read_table(f)
    hrow, cols, unit = find_header(rows)
    if hrow is None or not cols:
        raise hk.UserError("没认出表头：至少要有「对方主体」「方向」「金额」三列"
                           "（客户/供应商、采购/销售、金额），表头写在最上面几行")
    missing = [LABEL[k] for k in ("them", "direction", "amount") if k not in cols]
    if missing:
        raise hk.UserError("表里少了" + "、".join(f"「{m}」" for m in missing) + "列；表头照 SKILL.md 的对照写")

    recs, issues, seen = [], [], {}
    raw_rows = 0
    for idx in range(hrow + 1, min(len(rows), MAX_ROWS + hrow + 1)):
        r = rows[idx]
        if not any(c is not None and str(c).strip() != "" for c in r):
            continue
        raw_rows += 1
        rn = idx + 1

        def cell(key):
            j = cols.get(key)
            return r[j] if j is not None and j < len(r) else None

        them = clean(cell("them"))
        ours = clean(cell("ours"))
        if not them:
            add_issue(issues, rn, "中", "对方为空", "「对方主体」是空的，这一行没算")
            continue
        raw_dir = cell("direction")
        direction = norm_direction(raw_dir)
        if direction is None:
            add_issue(issues, rn, "中", "方向认不出",
                      f"方向写的是「{clean(raw_dir)}」，只认采购/销售，这一行没算", them=them)
            continue
        amount = to_num(cell("amount"), unit)
        if amount is None:
            add_issue(issues, rn, "中", "金额不是数字",
                      f"金额「{clean(cell('amount'))}」不是数字，这一行没算", them=them)
            continue
        raw_date = cell("date")
        d = to_date(raw_date)
        if cols.get("date") is not None and clean(raw_date) and d is None:
            add_issue(issues, rn, "低", "日期认不出",
                      f"日期「{clean(cell('date'))}」认不出，按无日期处理", them=them)
        terms = to_terms(cell("terms"))
        if terms is not None and terms < 0:
            add_issue(issues, rn, "低", "账期为负", f"账期 {terms:g} 天是负数，按 0 处理", them=them)
            terms = 0.0
        elif terms is not None and terms > 365:
            add_issue(issues, rn, "低", "账期偏长", f"账期 {terms:g} 天超过一年，确认没把月数写成天数", them=them)
        raw_status = clean(cell("status"))
        status = norm_status(cell("status"))
        if raw_status and status in (None, "other"):
            add_issue(issues, rn, "低", "结算状态认不出",
                      f"「{raw_status}」认不出，按「其他」统计", them=them)
            status = "other"

        rec = {"row": rn, "date": d, "ours": ours, "them": them, "direction": direction,
               "amount": amount, "terms": terms, "status": status,
               "region": clean(cell("region")), "industry": clean(cell("industry"))}
        if amount < 0:
            add_issue(issues, rn, "高", "金额为负",
                      f"{them} 金额 {amount:,.2f} 元为负，按原值计入并单独提示",
                      them=them, amount=amount)
        if abs(amount) >= CAP_AMOUNT:
            add_issue(issues, rn, "中", "金额异常偏大",
                      f"{them} 单笔 {amount:,.0f} 元，确认单位没写错（万元要乘 10000）",
                      them=them, amount=amount)
        sig = (d, ours, them, direction, round(amount, 2), terms, status,
               rec["region"], rec["industry"])
        if sig in seen:
            add_issue(issues, rn, "低", "重复记录",
                      f"和第 {seen[sig]} 行完全相同，已去重", them=them, amount=amount)
            continue
        seen[sig] = rn
        recs.append(rec)

    if not recs:
        msg = f"{f.name} 里没有能算的数据行：检查对方主体、方向（采购/销售）、金额是否填了"
        if issues:
            msg += "\n" + "\n".join(
                f"  · 第 {it['row']} 行（{it['kind']}）：{it['detail']}" for it in issues[:8])
        raise hk.UserError(msg)
    meta = {"src": f.name, "sheet": sheet, "unit": unit, "truncated": truncated,
            "header_row": hrow + 1, "columns": cols, "raw_rows": raw_rows}
    return recs, issues, meta


# ---------- 汇总和风险 ----------

def concentration(groups, side_total):
    if not groups or not side_total or side_total <= 0:
        return None, None
    amts = sorted((g["amount"] for g in groups), reverse=True)
    return round(amts[0] / side_total, 6), round(sum(amts[:3]) / side_total, 6)


def is_overdue(r):
    return (r["terms"] or 0) > LONG_TERMS and r["status"] in ("unpaid", "partial")


def analyze(recs, issues, meta):
    sales_total = round(sum(r["amount"] for r in recs if r["direction"] == "sales"), 2)
    purchase_total = round(sum(r["amount"] for r in recs if r["direction"] == "purchase"), 2)
    total = round(sales_total + purchase_total, 2)
    max_date = max((r["date"] for r in recs if r["date"]), default=None)

    groups = {}
    for r in recs:
        key = (r["them"], r["direction"])
        g = groups.get(key)
        if g is None:
            g = groups[key] = {"them": r["them"], "direction": r["direction"], "amount": 0.0,
                               "n": 0, "dates": [], "terms": [], "status": Counter(),
                               "unpaid_n": 0, "unpaid_amount": 0.0,
                               "regions": Counter(), "industries": Counter(), "rows": []}
        g["amount"] += r["amount"]
        g["n"] += 1
        g["rows"].append(r)
        if r["date"]:
            g["dates"].append(r["date"])
        if r["terms"] is not None:
            g["terms"].append(r["terms"])
        g["status"][r["status"] or "none"] += 1
        if r["status"] == "unpaid":
            g["unpaid_n"] += 1
            g["unpaid_amount"] += r["amount"]
        if r["region"]:
            g["regions"][r["region"]] += 1
        if r["industry"]:
            g["industries"][r["industry"]] += 1

    for g in groups.values():
        g["amount"] = round(g["amount"], 2)
        side = sales_total if g["direction"] == "sales" else purchase_total
        g["share"] = round(g["amount"] / side, 6) if side > 0 else None
        g["avg_terms"] = round(sum(g["terms"]) / len(g["terms"]), 1) if g["terms"] else None
        g["max_terms"] = max(g["terms"]) if g["terms"] else None
        g["last"] = max(g["dates"]) if g["dates"] else None
        g["days_since"] = (max_date - g["last"]).days if (max_date and g["last"]) else None
        g["grade"] = grade(g["share"])
        g["region"] = g["regions"].most_common(1)[0][0] if g["regions"] else ""
        g["industry"] = g["industries"].most_common(1)[0][0] if g["industries"] else ""
        g["paid_n"] = g["status"]["paid"]
        g["partial_n"] = g["status"]["partial"]
        g["other_n"] = g["status"]["other"] + g["status"]["none"]
        g["status_text"] = f"已结 {g['paid_n']} / 部分 {g['partial_n']} / 未结 {g['unpaid_n']}"
        if g["other_n"]:
            g["status_text"] += f" / 其他 {g['other_n']}"
        g["unpaid_amount"] = round(g["unpaid_amount"], 2)
        g["risk_kinds"] = []

    relations = {}
    for r in recs:
        key = (r["ours"], r["them"], r["direction"])
        x = relations.get(key)
        if x is None:
            x = relations[key] = {"ours": r["ours"], "them": r["them"], "direction": r["direction"],
                                  "amount": 0.0, "n": 0, "dates": [], "terms": [],
                                  "status": Counter(), "rows": []}
        x["amount"] += r["amount"]
        x["n"] += 1
        x["rows"].append(r)
        if r["date"]:
            x["dates"].append(r["date"])
        if r["terms"] is not None:
            x["terms"].append(r["terms"])
        x["status"][r["status"] or "none"] += 1
    for x in relations.values():
        x["amount"] = round(x["amount"], 2)
        side = sales_total if x["direction"] == "sales" else purchase_total
        x["share"] = round(x["amount"] / side, 6) if side > 0 else None
        x["avg_terms"] = round(sum(x["terms"]) / len(x["terms"]), 1) if x["terms"] else None
        x["last"] = max(x["dates"]) if x["dates"] else None
        x["paid_n"] = x["status"]["paid"]
        x["partial_n"] = x["status"]["partial"]
        x["unpaid_n"] = x["status"]["unpaid"]
        x["status_text"] = f"已结 {x['paid_n']} / 部分 {x['partial_n']} / 未结 {x['unpaid_n']}"
        x["risk_kinds"] = []

    cust_groups = [g for g in groups.values() if g["direction"] == "sales"]
    sup_groups = [g for g in groups.values() if g["direction"] == "purchase"]
    cr1_c, cr3_c = concentration(cust_groups, sales_total)
    cr1_s, cr3_s = concentration(sup_groups, purchase_total)

    # 账期和结算分布
    term_buckets = Counter()
    term_bucket_amt = Counter()
    for r in recs:
        t = r["terms"]
        if t is None:
            k = "未填"
        elif t <= 30:
            k = "0–30 天"
        elif t <= 60:
            k = "31–60 天"
        elif t <= 90:
            k = "61–90 天"
        else:
            k = ">90 天"
        term_buckets[k] += 1
        term_bucket_amt[k] += r["amount"]
    term_order = ["0–30 天", "31–60 天", "61–90 天", ">90 天", "未填"]
    terms_dist = [{"name": k, "n": term_buckets[k], "amount": round(term_bucket_amt[k], 2)}
                  for k in term_order if term_buckets[k]]

    status_map = {"paid": "已结清", "partial": "部分结算", "unpaid": "未结清", "other": "其他", "none": "未填"}
    st, st_amt = Counter(), Counter()
    for r in recs:
        k = r["status"] or "none"
        st[k] += 1
        st_amt[k] += r["amount"]
    status_dist = [{"key": k, "name": status_map[k], "n": st[k], "amount": round(st_amt[k], 2)}
                   for k in ("paid", "partial", "unpaid", "other", "none") if st[k]]

    all_terms = [r["terms"] for r in recs if r["terms"] is not None]
    avg_terms = round(sum(all_terms) / len(all_terms), 1) if all_terms else None
    overdue_rows = [r for r in recs if is_overdue(r)]
    overdue_amt = round(sum(r["amount"] for r in overdue_rows), 2)
    unpaid_rows = [r for r in recs if r["status"] == "unpaid"]
    unpaid_amt = round(sum(r["amount"] for r in unpaid_rows), 2)
    partial_rows = [r for r in recs if r["status"] == "partial"]
    partial_amt = round(sum(r["amount"] for r in partial_rows), 2)

    def dist(key):
        c = {}
        for r in recs:
            v = r[key]
            if not v:
                continue
            x = c.setdefault(v, {"name": v, "n": 0, "amount": 0.0})
            x["n"] += 1
            x["amount"] += r["amount"]
        out = sorted(c.values(), key=lambda x: -x["amount"])[:5]
        for x in out:
            x["amount"] = round(x["amount"], 2)
            x["share"] = round(x["amount"] / total, 6) if total > 0 else None
        return out

    region_rows = dist("region")
    industry_rows = dist("industry")

    risks = build_risks(groups, issues, max_date)

    by_them = {}
    for rk in risks:
        by_them.setdefault(rk["object"], []).append(rk["kind"])
    for g in groups.values():
        g["risk_kinds"] = by_them.get(g["them"], [])
    for x in relations.values():
        x["risk_kinds"] = by_them.get(x["them"], [])

    return {
        "recs": recs, "issues": issues, "meta": meta,
        "sales_total": sales_total, "purchase_total": purchase_total, "total": total,
        "groups": list(groups.values()), "relations": list(relations.values()),
        "cust_groups": sorted(cust_groups, key=lambda g: -g["amount"]),
        "sup_groups": sorted(sup_groups, key=lambda g: -g["amount"]),
        "cr1_c": cr1_c, "cr3_c": cr3_c, "cr1_s": cr1_s, "cr3_s": cr3_s,
        "max_date": max_date, "avg_terms": avg_terms,
        "terms_dist": terms_dist, "status_dist": status_dist,
        "overdue_rows": overdue_rows, "overdue_amt": overdue_amt,
        "unpaid_rows": unpaid_rows, "unpaid_amt": unpaid_amt,
        "partial_rows": partial_rows, "partial_amt": partial_amt,
        "region_rows": region_rows, "industry_rows": industry_rows,
        "risks": risks,
        "n_customers": len(cust_groups), "n_suppliers": len(sup_groups),
    }


def build_risks(groups, issues, max_date):
    risks = []
    for g in groups.values():
        share = g["share"]
        side = "销售额" if g["direction"] == "sales" else "采购额"
        if share is not None and share > HIGH_SHARE:
            kind = "客户集中" if g["direction"] == "sales" else "供应商集中"
            risks.append({
                "level": "高", "object": g["them"], "kind": kind,
                "detail": f"占{side} {pct(share)}（{g['n']} 笔、{fmt(g['amount'])} 元），单一对象超过 30%，"
                          f"议价、断供或流失都会直接打到收入/成本",
                "amount": g["amount"],
                "advice": "签框架协议锁价格和账期，同时培育第二家；单一大客户/供应商的占比压到 30% 以下",
            })
        bad = [r for r in g["rows"] if is_overdue(r)]
        if bad:
            has_unpaid = any(r["status"] == "unpaid" for r in bad)
            risks.append({
                "level": "高" if has_unpaid else "中", "object": g["them"], "kind": "账期风险",
                "detail": f"{len(bad)} 笔账期超过 {LONG_TERMS} 天且没结清"
                          f"（最高 {fmt(max(r['terms'] for r in bad))} 天），"
                          f"涉及 {fmt(sum(r['amount'] for r in bad))} 元"
                          + (f"，其中未结清 {fmt(g['unpaid_amount'])} 元" if g["unpaid_amount"] else ""),
                "amount": round(sum(r["amount"] for r in bad), 2),
                "advice": "先对账再催收；超过 90 天的停止赊销，改成预付款或缩短账期，必要时走法律程序",
            })
        if max_date and g["last"] and share is not None and share >= MID_SHARE:
            days = (max_date - g["last"]).days
            if days > DORMANT_DAYS:
                risks.append({
                    "level": "中", "object": g["them"], "kind": "长期无交易",
                    "detail": f"最近一笔 {dstr(g['last'])}，已 {days} 天没交易，但占{side} {pct(share)}；"
                              f"关系可能在流失，或者已经换了合作方",
                    "amount": g["amount"],
                    "advice": "回访确认还要不要合作；占比高的老客户/老供应商断档，要提前补新对象",
                })

    data_kinds = ("金额为负", "金额异常偏大", "方向认不出", "重复记录",
                  "金额不是数字", "对方为空")
    for it in issues:
        if it["kind"] not in data_kinds:
            continue
        advice = {
            "金额为负": "回原表核对；负数如果是红冲/退货，单独加一列说明，别混在正常交易里",
            "金额异常偏大": "核对单位：表头写「万元」就填万元数，别把元数再乘 10000",
            "方向认不出": "把这一行的方向改成「采购」或「销售」；退货用负数金额表示",
            "重复记录": "确认是不是同一笔：是就删掉重复行，不是就补单号/备注区分",
            "金额不是数字": "金额只填数字，去掉「元」「约」「待定」等字样",
            "对方为空": "补上对方主体全称；补不了就删掉这一行",
        }.get(it["kind"], "回原表改这一行")
        risks.append({
            "level": it["level"],
            "object": it["them"] or f"第 {it['row']} 行",
            "kind": "数据异常·" + it["kind"],
            "detail": f"第 {it['row']} 行：{it['detail']}",
            "amount": it["amount"] or 0.0,
            "advice": advice,
        })
    order = {"高": 0, "中": 1, "低": 2}
    risks.sort(key=lambda x: (order.get(x["level"], 3), -abs(x["amount"] or 0)))
    return risks


# ---------- 输出小工具 ----------

def fmt(x, nd=0):
    try:
        return f"{float(x):,.{nd}f}"
    except (TypeError, ValueError):
        return "—"


def pct(x, nd=1):
    if x is None:
        return "—"
    return f"{x * 100:,.{nd}f}%"


def dstr(d):
    return d.strftime("%Y-%m-%d") if d else ""


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    gap = max(0, n - dw(s))
    return (" " * gap + s) if right else (s + " " * gap)


def head_row(cols, widths):
    print("  ".join(pad(c, w) for c, w in zip(cols, widths)))
    print("  ".join("-" * w for w in widths))


def row_out(cells, widths, rights):
    print("  ".join(pad(c, w, r) for c, w, r in zip(cells, widths, rights)))


# ---------- Excel ----------

def _head(ws, row, cols, fill="DCE6F1"):
    from openpyxl.styles import Alignment, Font, PatternFill
    for j, h in enumerate(cols, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _widths(ws, widths):
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def write_xlsx(out, d):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    meta = d["meta"]
    unit = unit_label(meta["unit"])
    src = meta["src"]
    wb = Workbook()

    # 1. 上下游关系
    ws = wb.active
    ws.title = "上下游关系"
    ws["A1"] = "上下游关系（我方 → 对方，按金额降序）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = f"数据来源：{src}；金额单位：{unit}；计入 {len(d['recs'])} 行"
    ws["A2"].font = Font(size=9, color="787878")
    head = ["我方主体", "对方主体", "方向", "金额（元）", "占比", "笔数", "平均账期（天）",
            "最近交易", "状态（已结/部分/未结）", "风险标记"]
    _head(ws, 4, head)
    rels = sorted(d["relations"], key=lambda x: -x["amount"])
    for i, x in enumerate(rels, 5):
        vals = [x["ours"] or "—", x["them"], dir_label(x["direction"]), x["amount"], x["share"],
                x["n"], x["avg_terms"], dstr(x["last"]), x["status_text"],
                "、".join(x["risk_kinds"]) or ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v if v is not None else "—")
            if j == 4:
                c.number_format = "#,##0.00"
            if j == 5:
                c.number_format = "0.0%"
        if x["risk_kinds"]:
            ws.cell(i, 10).font = Font(color="C00000")
    r = 5 + len(rels) + 1
    ws.cell(r, 1, "汇总").font = Font(bold=True)
    summary = [
        ("销售合计", f"{fmt(d['sales_total'])} 元（{d['n_customers']} 个客户，CR3 {pct(d['cr3_c'])}）"),
        ("采购合计", f"{fmt(d['purchase_total'])} 元（{d['n_suppliers']} 个供应商，CR3 {pct(d['cr3_s'])}）"),
        ("平均账期", f"{fmt(d['avg_terms'], 1)} 天"),
        ("风险条目", f"{len(d['risks'])} 条（高 {sum(1 for x in d['risks'] if x['level'] == '高')}、"
                     f"中 {sum(1 for x in d['risks'] if x['level'] == '中')}、"
                     f"低 {sum(1 for x in d['risks'] if x['level'] == '低')}）"),
    ]
    for i, (k, v) in enumerate(summary, r + 1):
        ws.cell(i, 1, k).font = Font(bold=True)
        ws.cell(i, 2, v)
    ws.cell(r + len(summary) + 2, 1, "口径").font = Font(bold=True)
    ws.cell(r + len(summary) + 2, 2, DISCLAIM)
    _widths(ws, [22, 28, 18, 15, 9, 7, 13, 12, 20, 28])
    ws.freeze_panes = "A5"

    # 2/3. 客户、供应商汇总
    def side_sheet(title, groups, label):
        w = wb.create_sheet(title)
        w["A1"] = f"{label}汇总（按交易金额降序）"
        w["A1"].font = Font(bold=True, size=13)
        w["A2"] = f"数据来源：{src}；金额单位：{unit}"
        w["A2"].font = Font(size=9, color="787878")
        hd = [label, "地区", "行业", "金额（元）", "占比", "笔数", "依赖度", "最近交易",
              "距观察日（天）", "平均账期（天）", "最高账期（天）", "已结清", "部分结算",
              "未结清", "未结金额（元）"]
        _head(w, 4, hd)
        for i, g in enumerate(groups, 5):
            vals = [g["them"], g["region"] or "—", g["industry"] or "—", g["amount"], g["share"],
                    g["n"], g["grade"], dstr(g["last"]), g["days_since"] if g["days_since"] is not None else "—",
                    g["avg_terms"] if g["avg_terms"] is not None else "—",
                    g["max_terms"] if g["max_terms"] is not None else "—",
                    g["paid_n"], g["partial_n"], g["unpaid_n"], g["unpaid_amount"]]
            for j, v in enumerate(vals, 1):
                c = w.cell(i, j, v)
                if j == 4 or j == 15:
                    c.number_format = "#,##0.00"
                if j == 5:
                    c.number_format = "0.0%"
            if g["grade"] == "高度依赖":
                w.cell(i, 7).font = Font(color="C00000", bold=True)
        _widths(w, [26, 10, 12, 15, 9, 7, 11, 12, 13, 13, 13, 8, 9, 8, 15])
        w.freeze_panes = "A5"

    side_sheet("客户汇总", d["cust_groups"], "客户")
    side_sheet("供应商汇总", d["sup_groups"], "供应商")

    # 4. 风险清单
    w = wb.create_sheet("风险清单")
    w["A1"] = "风险清单（按等级和涉及金额排序）"
    w["A1"].font = Font(bold=True, size=13)
    w["A2"] = f"数据来源：{src}；规则见 SKILL.md「风险规则」"
    w["A2"].font = Font(size=9, color="787878")
    hd = ["等级", "对象", "风险类型", "说明", "涉及金额（元）", "建议动作"]
    _head(w, 4, hd, "FCE4D6")
    for i, rk in enumerate(d["risks"], 5):
        vals = [rk["level"], rk["object"], rk["kind"], rk["detail"], rk["amount"], rk["advice"]]
        for j, v in enumerate(vals, 1):
            c = w.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=j in (3, 4, 6))
            if j == 5:
                c.number_format = "#,##0.00"
        w.cell(i, 1).font = Font(bold=True,
                                 color={"高": "C00000", "中": "BF8F00", "低": "808080"}.get(rk["level"], "000000"))
    if not d["risks"]:
        w.cell(5, 1, "没有触发规则内的风险。")
    _widths(w, [7, 26, 18, 62, 15, 46])
    w.freeze_panes = "A5"

    # 5. 分布
    w = wb.create_sheet("分布")
    w["A1"] = "地区 / 行业分布与集中度"
    w["A1"].font = Font(bold=True, size=13)
    w["A2"] = f"数据来源：{src}；占比以全部交易金额为分母"
    w["A2"].font = Font(size=9, color="787878")
    row = 4
    for title, rows, empty in (("地区分布 Top 5", d["region_rows"], "表里没有地区列，或地区都空着"),
                               ("行业分布 Top 5", d["industry_rows"], "表里没有行业列，或行业都空着")):
        w.cell(row, 1, title).font = Font(bold=True, size=11)
        _head(w, row + 1, ["名称", "笔数", "金额（元）", "占比"], "E2EFDA")
        if rows:
            for i, x in enumerate(rows, row + 2):
                w.cell(i, 1, x["name"])
                w.cell(i, 2, x["n"])
                w.cell(i, 3, x["amount"]).number_format = "#,##0.00"
                c = w.cell(i, 4, x["share"])
                c.number_format = "0.0%"
            row = row + 2 + len(rows) + 1
        else:
            w.cell(row + 2, 1, empty)
            row = row + 4
    w.cell(row, 1, "集中度").font = Font(bold=True, size=11)
    _head(w, row + 1, ["指标", "数值"], "FFF2CC")
    metrics = [
        ("客户数", d["n_customers"]),
        ("客户 CR3（前 3 大占销售额）", pct(d["cr3_c"])),
        ("最大客户占比", pct(d["cr1_c"])),
        ("供应商数", d["n_suppliers"]),
        ("供应商 CR3（前 3 大占采购额）", pct(d["cr3_s"])),
        ("最大供应商占比", pct(d["cr1_s"])),
    ]
    for i, (k, v) in enumerate(metrics, row + 2):
        w.cell(i, 1, k)
        w.cell(i, 2, v)
    _widths(w, [30, 18, 16, 10])

    wb.save(str(out))


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.4)

    def run(self, p, text, size=11, font="宋体", bold=False, color=None):
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        r = p.add_run("" if text is None else str(text))
        r.font.name = "Times New Roman"
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r.font.size = Pt(size)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor(*color)
        return r

    def p(self, text="", size=11, font="宋体", bold=False, center=False, before=0, after=2, color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.4
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


def docx_report(out, d):
    meta = d["meta"]
    unit = unit_label(meta["unit"])
    doc = Doc()
    doc.p("企业画像：上下游与交易风险", 20, "黑体", True, center=True, after=2)
    doc.p(f"数据来源：{meta['src']} ｜ 计入 {len(d['recs'])} 条记录 ｜ 金额单位：{unit} ｜ 本机算，不上传",
          9.5, color=(110, 110, 110), center=True, after=10)

    # 一、交易结构
    doc.h("一、交易结构")
    doc.p(f"这张表能用的记录 {len(d['recs'])} 条（原表 {meta['raw_rows']} 行，重复或认不出的没算）。"
          f"销售 {fmt(d['sales_total'])} 元、{d['n_customers']} 个客户；"
          f"采购 {fmt(d['purchase_total'])} 元、{d['n_suppliers']} 个供应商；"
          f"两边合计 {fmt(d['total'])} 元。")
    doc.table(["指标", "数值"], [
        ["有效记录", f"{len(d['recs'])} 条"],
        ["销售金额（下游/客户）", f"{fmt(d['sales_total'])} 元"],
        ["客户数", f"{d['n_customers']} 个"],
        ["采购金额（上游/供应商）", f"{fmt(d['purchase_total'])} 元"],
        ["供应商数", f"{d['n_suppliers']} 个"],
        ["平均账期", f"{fmt(d['avg_terms'], 1)} 天" if d["avg_terms"] is not None else "表里没填账期"],
        ["未结清金额", f"{fmt(d['unpaid_amt'])} 元（{len(d['unpaid_rows'])} 笔）"],
        ["观察截止日", dstr(d["max_date"]) or "表里没有日期列"],
    ], [5.6, 10.4])
    doc.hint("「观察截止日」取表里最后一笔交易的日期，休眠关系按这个日子往前推 180 天算。")

    if d["region_rows"]:
        doc.p("地区分布 Top 5：", bold=True, after=2)
        doc.table(["地区", "笔数", "金额（元）", "占比"],
                  [[x["name"], str(x["n"]), fmt(x["amount"]), pct(x["share"])] for x in d["region_rows"]],
                  [5.0, 3.0, 5.0, 3.0])
    if d["industry_rows"]:
        doc.p("行业分布 Top 5：", bold=True, after=2)
        doc.table(["行业", "笔数", "金额（元）", "占比"],
                  [[x["name"], str(x["n"]), fmt(x["amount"]), pct(x["share"])] for x in d["industry_rows"]],
                  [5.0, 3.0, 5.0, 3.0])
    if not d["region_rows"] and not d["industry_rows"]:
        doc.p("表里没有地区、行业列，这两块分布留空；补上列后重跑就能出。")

    # 二、依赖关系
    doc.h("二、依赖关系")
    top_c = d["cust_groups"][0] if d["cust_groups"] else None
    top_s = d["sup_groups"][0] if d["sup_groups"] else None
    doc.p(f"客户侧：前 3 大客户占销售额 {pct(d['cr3_c'])}（CR3），"
          + (f"最大一家是{top_c['them']}，占 {pct(top_c['share'])}，依赖度「{top_c['grade']}」。" if top_c else "表里没有销售记录。"))
    doc.p(f"供应商侧：前 3 大供应商占采购额 {pct(d['cr3_s'])}（CR3），"
          + (f"最大一家是{top_s['them']}，占 {pct(top_s['share'])}，依赖度「{top_s['grade']}」。" if top_s else "表里没有采购记录。"))
    doc.hint("依赖度分级：单一对象占比 >30% 高度依赖；>15% 较高；其余分散。客户和供应商同一把尺子。")

    for title, groups in (("客户 Top 5", d["cust_groups"]), ("供应商 Top 5", d["sup_groups"])):
        if not groups:
            continue
        doc.p(title + "：", bold=True, after=2)
        doc.table(["对象", "金额（元）", "占比", "依赖度", "平均账期（天）", "最近交易", "风险"],
                  [[g["them"], fmt(g["amount"]), pct(g["share"]), g["grade"],
                    fmt(g["avg_terms"], 1) if g["avg_terms"] is not None else "—",
                    dstr(g["last"]) or "—", "、".join(g["risk_kinds"]) or "—"]
                   for g in groups[:5]],
                  [4.6, 3.0, 2.2, 2.4, 2.6, 2.6, 3.8], 8)

    # 三、账期与回款
    doc.h("三、账期与回款")
    doc.p(f"平均账期 {fmt(d['avg_terms'], 1)} 天；账期超过 {LONG_TERMS} 天且没结清的 {len(d['overdue_rows'])} 笔、"
          f"{fmt(d['overdue_amt'])} 元；未结清 {len(d['unpaid_rows'])} 笔、{fmt(d['unpaid_amt'])} 元；"
          f"部分结算 {len(d['partial_rows'])} 笔、{fmt(d['partial_amt'])} 元。")
    if d["terms_dist"]:
        doc.table(["账期区间", "笔数", "金额（元）"],
                  [[x["name"], str(x["n"]), fmt(x["amount"])] for x in d["terms_dist"]],
                  [5.6, 4.0, 6.4])
    if d["status_dist"]:
        doc.table(["结算状态", "笔数", "金额（元）"],
                  [[x["name"], str(x["n"]), fmt(x["amount"])] for x in d["status_dist"]],
                  [5.6, 4.0, 6.4])
    doc.hint("「部分结算」的未结部分表里没写，按整笔金额统计，只作提示，不当作欠款金额。")

    # 四、风险
    doc.h("四、风险")
    n_high = sum(1 for x in d["risks"] if x["level"] == "高")
    n_mid = sum(1 for x in d["risks"] if x["level"] == "中")
    n_low = sum(1 for x in d["risks"] if x["level"] == "低")
    if d["risks"]:
        doc.p(f"共 {len(d['risks'])} 条：高 {n_high}、中 {n_mid}、低 {n_low}。", bold=True)
        doc.table(["等级", "对象", "类型", "说明", "建议动作"],
                  [[x["level"], x["object"], x["kind"], x["detail"], x["advice"]]
                   for x in d["risks"][:15]],
                  [1.3, 3.2, 2.8, 5.2, 3.7], 8)
        if len(d["risks"]) > 15:
            doc.hint(f"还有 {len(d['risks']) - 15} 条在《上下游关系.xlsx》的「风险清单」页。")
    else:
        doc.p("没有触发规则内的风险：没有单一对象占比超过 30%，没有超 90 天未结清，"
              "没有占比高又超过 180 天没交易的关系，数据也没有负数或重复。")

    # 五、建议动作
    doc.h("五、建议动作")
    for i, text in enumerate(suggestions(d), 1):
        doc.p(f"{i}. {text}", after=3)

    # 六、口径
    doc.h("六、口径和没算的")
    doc.p(DISCLAIM, 10, color=(90, 90, 90))
    doc.save(out)


def suggestions(d):
    out = []
    top_c = d["cust_groups"][0] if d["cust_groups"] else None
    top_s = d["sup_groups"][0] if d["sup_groups"] else None
    if top_c and top_c["share"] is not None and top_c["share"] > HIGH_SHARE:
        out.append(f"先降客户集中度：{top_c['them']} 占销售额 {pct(top_c['share'])}，"
                   f"今年至少再谈下 1–2 个能补量的客户，把单一客户压到 30% 以下。")
    if top_s and top_s["share"] is not None and top_s["share"] > HIGH_SHARE:
        out.append(f"再补供应商备份：{top_s['them']} 占采购额 {pct(top_s['share'])}，"
                   f"先找 1 家可替代的，关键料号做双源，防止断供和涨价。")
    if d["overdue_rows"]:
        out.append(f"把超 {LONG_TERMS} 天未结的清一遍：{len(d['overdue_rows'])} 笔、{fmt(d['overdue_amt'])} 元，"
                   "先对账再发催款函；对反复逾期的对象停止赊销，改预付款或缩短账期。")
    if d["unpaid_amt"] > 0:
        out.append(f"回款排期：未结清 {fmt(d['unpaid_amt'])} 元，按到期日排序，"
                   "把 30 天内到期的和已经逾期的分开跟，别只看总额。")
    dormant = [x for x in d["risks"] if x["kind"] == "长期无交易"]
    if dormant:
        out.append(f"回访休眠关系：{dormant[0]['object']} 等 {len(dormant)} 个对象占比不低却已超 180 天没交易，"
                   "问清是换供应商、换客户还是暂时停单，别等报表上才发现。")
    fallbacks = [
        "每月固定更新这张表：日期、金额、账期、结算状态四列别缺，口径不变才能看出趋势。",
        "重要客户和供应商补签框架协议，把价格、账期、最低采购量写进去，降低口头承诺的风险。",
        "按季度复核一次集中度和账期，超过 30% 的对象列入重点名单，提前准备替代方案。",
        "把这张表和财务的应收、应付明细对一次，确认口径一致，别让表外欠款漏掉。",
        "对外报价、采购谈判、授信审批前，先看前 3 大对象和账期，再决定给什么条件。",
    ]
    for x in fallbacks:
        if len(out) >= 5:
            break
        if x not in out:
            out.append(x)
    return out[:5]


# ---------- 命令 ----------

def cmd_map(a):
    if not a.file:
        raise hk.UserError("请给一张交易记录表：map 交易记录.xlsx（.xlsx / .xlsm / .csv）")
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    recs, issues, meta = load_records(f)
    d = analyze(recs, issues, meta)

    skipped = meta["raw_rows"] - len(recs)
    print(f"读到 {meta['raw_rows']} 行（计入 {len(recs)} 行，跳过 {skipped} 行）"
          f"｜工作表「{meta['sheet']}」，金额单位：{unit_label(meta['unit'])}")
    print(f"销售 {fmt(d['sales_total'])} 元 / {d['n_customers']} 个客户"
          f"　｜　采购 {fmt(d['purchase_total'])} 元 / {d['n_suppliers']} 个供应商")
    print(f"客户 CR3 {pct(d['cr3_c'])}，最大客户占 {pct(d['cr1_c'])}"
          f"　｜　供应商 CR3 {pct(d['cr3_s'])}，最大供应商占 {pct(d['cr1_s'])}")
    avg_txt = f"{fmt(d['avg_terms'], 1)} 天" if d["avg_terms"] is not None else "表里没填"
    print(f"平均账期 {avg_txt}；超 {LONG_TERMS} 天未结清 {len(d['overdue_rows'])} 笔、"
          f"{fmt(d['overdue_amt'])} 元；未结清 {len(d['unpaid_rows'])} 笔、{fmt(d['unpaid_amt'])} 元")

    if d["cust_groups"]:
        print("\n【客户 Top 5】")
        widths = [26, 13, 9, 8, 11, 12]
        head_row(["客户", "金额", "占比", "笔数", "依赖度", "最近交易"], widths)
        for g in d["cust_groups"][:5]:
            row_out([g["them"], fmt(g["amount"]), pct(g["share"]), str(g["n"]),
                     g["grade"], dstr(g["last"]) or "—"], widths, [0, 1, 1, 1, 0, 0])
    if d["sup_groups"]:
        print("\n【供应商 Top 5】")
        widths = [26, 13, 9, 8, 11, 12]
        head_row(["供应商", "金额", "占比", "笔数", "依赖度", "最近交易"], widths)
        for g in d["sup_groups"][:5]:
            row_out([g["them"], fmt(g["amount"]), pct(g["share"]), str(g["n"]),
                     g["grade"], dstr(g["last"]) or "—"], widths, [0, 1, 1, 1, 0, 0])

    if d["risks"]:
        print(f"\n【风险 {len(d['risks'])} 条】")
        for rk in d["risks"][:6]:
            print(f"  · [{rk['level']}] {rk['object']}｜{rk['kind']}：{rk['detail']}")
        if len(d["risks"]) > 6:
            print(f"  ……还有 {len(d['risks']) - 6} 条在 Excel「风险清单」页")
    else:
        print("\n【风险】没有触发规则内的风险。")

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_x = hk.new_path(out_dir / "上下游关系.xlsx")
    out_d = hk.new_path(out_dir / "企业画像.docx")
    write_xlsx(out_x, d)
    docx_report(out_d, d)
    print(f"\n已存：{out_x}")
    print(f"已存：{out_d}")
    print(f"（{DISCLAIM}）")
    return 0


def cmd_check(a):
    if not a.file:
        return self_test()
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    recs, issues, meta = load_records(f)
    print(f"检查 {f.name}：工作表「{meta['sheet']}」，表头第 {meta['header_row']} 行，"
          f"金额单位 {unit_label(meta['unit'])}")
    print(f"读到 {meta['raw_rows']} 行，能算 {len(recs)} 行\n")
    for key, label in (("date", "日期"), ("terms", "账期"), ("status", "结算状态"),
                       ("region", "地区"), ("industry", "行业")):
        if key not in meta["columns"]:
            print(f"  说明：没有「{label}」列，相关指标会留空。")
    if issues:
        for it in sorted(issues, key=lambda x: (x["row"], x["level"])):
            flag = "⚠" if it["level"] != "低" else "·"
            print(f"  {flag} 第 {it['row']} 行（{it['level']}·{it['kind']}）：{it['detail']}")
    print()
    if not issues:
        print("结论：数据和表头都没问题，可以 map。")
        return 0
    n_high = sum(1 for x in issues if x["level"] == "高")
    n_mid = sum(1 for x in issues if x["level"] == "中")
    n_low = sum(1 for x in issues if x["level"] == "低")
    print(f"结论：{len(issues)} 处要改（高 {n_high} / 中 {n_mid} / 低 {n_low}），改完再 map。"
          "标「低」的可以不改，但会在报告里留提示。")
    return 2


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "交易记录示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "交易记录"
    ws["A1"] = "示例：企业的销售/采购交易记录（39 行，数字是编的，只用来试 check / map）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["日期", "我方主体", "对方主体", "方向（采购/销售）", "金额", "账期天数", "结算状态", "地区"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, (ds, them, direction, amount, terms, status, region) in enumerate(SAMPLE_ROWS, 3):
        vals = [date.fromisoformat(ds), OUR, them, direction, amount, terms, status, region]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            if j == 5:
                c.number_format = "#,##0"
    for j, w in enumerate([12, 26, 28, 18, 12, 10, 12, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("填表说明")
    notes = [
        "日期：交易发生日，写 2025-06-20 或 2025/6/20 都行。",
        "我方主体：开票/签约的公司全称，一张表里最好只放一个主体。",
        "对方主体：客户或供应商全称；同一家在不同方向会分别汇总。",
        "方向：只能写「采购」或「销售」——销售是下游客户，采购是上游供应商。",
        "金额：填正数；退货/红冲写成负数，check 会标出来。表头写「万元」「千元」会自动换算。",
        "账期天数：写 60 或「月结60天」，脚本会认。",
        "结算状态：已结清 / 部分结算 / 未结清（回款、收款、付款状态都认）。",
        "地区：省或市都行，用来出地区分布 Top 5。",
        "行业：可选列，补上就能出行业分布 Top 5。",
        "这张示例故意留了 3 处问题：一笔负数、一个方向写成「调账」、一条完全重复的行。",
    ]
    for i, t in enumerate(notes, 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 92
    wb.save(str(out))

    print(f"已存：{out}")
    print("39 行示例，故意留了 3 处问题，试 check 时会报出来：")
    print("  · 第 39 行：金额 -30,000（负数）")
    print("  · 第 40 行：方向写「调账」（不是采购/销售）")
    print("  · 第 41 行：和第 3 行完全重复")
    print("\n接着跑：check 交易记录示例.xlsx　然后　map 交易记录示例.xlsx")
    return 0


OUR = "杭州星合科技有限公司"

# (日期, 对方主体, 方向, 金额, 账期, 结算状态, 地区)
SAMPLE_ROWS = [
    # 大客户：上海远海（8 笔，含 1 笔负数）
    ("2025-06-20", "上海远海贸易有限公司", "销售", 320000, 60, "已结清", "上海"),
    ("2025-06-05", "上海远海贸易有限公司", "销售", 280000, 60, "已结清", "上海"),
    ("2025-05-12", "上海远海贸易有限公司", "销售", 260000, 90, "已结清", "上海"),
    ("2025-04-18", "上海远海贸易有限公司", "销售", 240000, 60, "已结清", "上海"),
    ("2025-03-22", "上海远海贸易有限公司", "销售", 210000, 60, "已结清", "上海"),
    ("2025-02-14", "上海远海贸易有限公司", "销售", 190000, 60, "已结清", "上海"),
    ("2025-01-16", "上海远海贸易有限公司", "销售", 230000, 90, "部分结算", "上海"),
    ("2024-12-10", "上海远海贸易有限公司", "销售", 180000, 60, "已结清", "上海"),
    # 长账期客户：苏州新程（120 天，2 笔未结）
    ("2025-06-25", "苏州新程电子有限公司", "销售", 180000, 120, "未结清", "江苏"),
    ("2025-05-28", "苏州新程电子有限公司", "销售", 160000, 120, "未结清", "江苏"),
    ("2025-04-09", "苏州新程电子有限公司", "销售", 140000, 120, "部分结算", "江苏"),
    ("2025-02-27", "苏州新程电子有限公司", "销售", 130000, 120, "已结清", "江苏"),
    ("2024-12-20", "苏州新程电子有限公司", "销售", 110000, 90, "已结清", "江苏"),
    # 休眠客户：广州启明（最后一笔 2024-11-20，占比 16%）
    ("2024-11-20", "广州启明商贸有限公司", "销售", 170000, 45, "已结清", "广东"),
    ("2024-09-15", "广州启明商贸有限公司", "销售", 160000, 45, "已结清", "广东"),
    ("2024-07-08", "广州启明商贸有限公司", "销售", 140000, 45, "部分结算", "广东"),
    ("2024-06-03", "广州启明商贸有限公司", "销售", 130000, 45, "已结清", "广东"),
    # 普通客户
    ("2025-06-10", "南京云帆自动化有限公司", "销售", 160000, 45, "已结清", "江苏"),
    ("2025-03-05", "南京云帆自动化有限公司", "销售", 90000, 45, "已结清", "江苏"),
    ("2025-01-20", "南京云帆自动化有限公司", "销售", 50000, 30, "已结清", "江苏"),
    ("2025-06-18", "宁波海川机械有限公司", "销售", 120000, 30, "已结清", "浙江"),
    ("2025-05-02", "宁波海川机械有限公司", "销售", 80000, 30, "已结清", "浙江"),
    # 大供应商：深圳华芯（5 笔）
    ("2025-06-22", "深圳华芯电子有限公司", "采购", 220000, 30, "已结清", "广东"),
    ("2025-05-30", "深圳华芯电子有限公司", "采购", 200000, 30, "已结清", "广东"),
    ("2025-04-25", "深圳华芯电子有限公司", "采购", 180000, 30, "已结清", "广东"),
    ("2025-03-18", "深圳华芯电子有限公司", "采购", 160000, 30, "已结清", "广东"),
    ("2025-02-10", "深圳华芯电子有限公司", "采购", 150000, 30, "已结清", "广东"),
    # 长账期供应商：东莞精工（100 天，2 笔未结）
    ("2025-06-15", "东莞精工制造有限公司", "采购", 160000, 100, "未结清", "广东"),
    ("2025-05-20", "东莞精工制造有限公司", "采购", 140000, 100, "未结清", "广东"),
    ("2025-04-02", "东莞精工制造有限公司", "采购", 120000, 90, "部分结算", "广东"),
    ("2025-02-18", "东莞精工制造有限公司", "采购", 100000, 60, "已结清", "广东"),
    # 普通供应商
    ("2025-06-08", "昆山恒信材料有限公司", "采购", 130000, 45, "已结清", "江苏"),
    ("2025-04-14", "昆山恒信材料有限公司", "采购", 110000, 45, "已结清", "江苏"),
    ("2025-01-25", "昆山恒信材料有限公司", "采购", 90000, 45, "已结清", "江苏"),
    ("2025-06-02", "宁波塑胶制品有限公司", "采购", 80000, 60, "已结清", "浙江"),
    ("2025-03-27", "宁波塑胶制品有限公司", "采购", 70000, 60, "已结清", "浙江"),
    # 故意留的问题 1：负数
    ("2025-05-16", "上海远海贸易有限公司", "销售", -30000, 60, "已结清", "上海"),
    # 故意留的问题 2：方向写「调账」
    ("2025-04-04", "杭州本地服务商", "调账", 25000, 60, "未结清", "浙江"),
    # 故意留的问题 3：和第 3 行完全重复
    ("2025-06-20", "上海远海贸易有限公司", "销售", 320000, 60, "已结清", "上海"),
]


def self_test():
    print("参数校验：用内置算例检查识别和计算引擎")
    fails, done = [], []

    def ck(name, got, want):
        if isinstance(want, float):
            ok = got is not None and abs(float(got) - want) < 1e-6
        else:
            ok = got == want
        print(("  ✔ " if ok else "  ✘ ") + name + ("" if ok else f"：得到 {got!r}，应为 {want!r}"))
        done.append(name)
        if not ok:
            fails.append(name)

    ck("方向·销售", norm_direction("销售"), "sales")
    ck("方向·销售（含税）", norm_direction("销售（含税）"), "sales")
    ck("方向·采购/销售", norm_direction("采购/销售"), "purchase")
    ck("方向·调账认不出", norm_direction("调账"), None)
    ck("状态·已结清", norm_status("已结清"), "paid")
    ck("状态·部分结算", norm_status("部分结算"), "partial")
    ck("状态·未结清", norm_status("未结清"), "unpaid")
    ck("状态·认不出", norm_status("已开票"), "other")
    ck("金额·千分位", to_num("1,234.5"), 1234.5)
    ck("金额·带符号", to_num("￥1,000元"), 1000.0)
    ck("金额·括号负数", to_num("(500)"), -500.0)
    ck("金额·无", to_num("无"), None)
    ck("金额·数值", to_num(123), 123.0)
    ck("单位·万元", unit_of("交易金额（万元）"), 10000.0)
    ck("单位·千元", unit_of("金额(千元)"), 1000.0)
    ck("单位·元", unit_of("金额"), 1.0)
    ck("账期·月结60天", to_terms("月结60天"), 60.0)
    ck("账期·2个月", to_terms("2个月"), 60.0)
    ck("账期·数值", to_terms(45), 45.0)
    ck("日期·2025/1/31", to_date("2025/1/31"), date(2025, 1, 31))
    ck("日期·20250131", to_date("20250131"), date(2025, 1, 31))
    ck("日期·2025年3月5日", to_date("2025年3月5日"), date(2025, 3, 5))

    rows = [["交易日期", "我方", "客户名称", "方向", "交易金额（万元）", "账期", "回款状态"]]
    hrow, cols, unit = find_header(rows)
    ck("表头·行号", hrow, 0)
    ck("表头·认出 7 列", len(cols), 7)
    ck("表头·金额单位", unit, 10000.0)

    ck("依赖度·31%", grade(0.31), "高度依赖")
    ck("依赖度·16%", grade(0.16), "较高")
    ck("依赖度·10%", grade(0.10), "分散")
    ck("依赖度·空", grade(None), "—")

    gs = [{"amount": 500.0}, {"amount": 300.0}, {"amount": 200.0}]
    c1, c3 = concentration(gs, 1000.0)
    ck("集中度·CR1", c1, 0.5)
    ck("集中度·CR3", c3, 1.0)
    ck("集中度·空", concentration([], 0.0), (None, None))

    ck("逾期·120天未结", is_overdue({"terms": 120, "status": "unpaid"}), True)
    ck("逾期·90天不算", is_overdue({"terms": 90, "status": "unpaid"}), False)
    ck("逾期·已结不算", is_overdue({"terms": 120, "status": "paid"}), False)

    if fails:
        print(f"\n结论：{len(fails)} 项不对，先别用。")
        return 2
    print(f"\n结论：{len(done)} 项内置算例全部通过，可以 map。")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读交易表、能写分析 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写企业画像 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("认列：日期/我方/对方/方向/金额/账期/结算状态/地区/行业，表头单位自动换算")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cm.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("map", help="算上下游关系、集中度、账期和风险，出 Excel 和 Word")
    c.add_argument("file", nargs="?", help="交易/合作记录表（.xlsx / .xlsm / .csv）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")

    c = s.add_parser("check", help="检查表头和数据（缺列、方向、金额、重复、账期）")
    c.add_argument("file", nargs="?", help="要检查的表；不给就用内置算例自检")

    c = s.add_parser("sample", help="造一份 39 行的交易记录示例表")
    c.add_argument("--out", help="示例表存到哪（默认当前目录 交易记录示例.xlsx）")

    return hk.run(p, {"map": cmd_map, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
