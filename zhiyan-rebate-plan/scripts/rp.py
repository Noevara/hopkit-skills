"""阶梯返利核算：读销售表（客户、期间、销售额、回款额）和条款表（客户可空=通用、口径、
阶梯下限、阶梯上限、返利率），按客户累计落档，算返利金额、距下一档差额、返利后毛利率，
支持整档/超额累进、销售额涨幅模拟和毛利红线预警。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 hk_route 从 ../_common 导入，根目录会指到 skills/；打包后它在 scripts/ 里。
# 这里把根目录改回本技能目录，find/list 才能读到自己的 references/routes.json。
_SKILL_DIR = Path(__file__).resolve().parent.parent
if not (hk.ROOT / "references" / "routes.json").is_file() \
        and (_SKILL_DIR / "references" / "routes.json").is_file():
    hk.ROOT = _SKILL_DIR

BASIS_NAME = {"sales": "销售额", "receipt": "回款额", "?": "认不出"}
GENERAL_NAMES = ("", "通用", "通用条款", "全部", "全部客户", "所有客户", "全公司", "全部经销商", "*", "默认")

SALES_ALIASES = {
    "cust": ("客户", "客户名称", "客户简称", "经销商", "客户名", "买方"),
    "period": ("期间", "月份", "月度", "所属期间", "账期", "期间月份", "年月", "会计期间"),
    "sales": ("销售额", "销售金额", "含税销售额", "销售收入", "销售", "开票金额", "营收"),
    "receipt": ("回款额", "回款", "回款金额", "收款额", "实收", "到账额", "已回款"),
    "cost": ("成本率", "成本比例", "成本占比", "成本率%"),
}
SALES_ORDER = ["cust", "period", "sales", "receipt", "cost"]

TERM_ALIASES = {
    "cust": ("客户", "客户名称", "客户简称", "经销商", "客户名"),
    "basis": ("口径", "计算口径", "返利口径", "基数", "基数口径", "按"),
    "low": ("阶梯下限", "下限", "起始金额", "起始额", "门槛", "起返点", "最低金额"),
    "high": ("阶梯上限", "上限", "截止金额", "封顶", "最高金额", "结束金额"),
    "rate": ("返利率", "返利比例", "返点", "返点率", "比例", "返利百分比"),
}
TERM_ORDER = ["cust", "basis", "low", "high", "rate"]

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?!\d)"
)
QUARTER_RE = re.compile(r"(?<!\d)(\d{4})\s*[-/]?\s*[Qq]\s*([1-4])(?!\d)")
QUARTER_CN = re.compile(r"(?<!\d)(\d{4})\s*年?\s*第?\s*([一二三四1-4])\s*季度")
Q_CN = {"一": "1", "二": "2", "三": "3", "四": "4"}


# ---------- 表头 ----------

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


def find_header(rows, aliases, order, min_roles):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        if not all(k in cols for k in min_roles):
            continue
        sc = len(cols) * 2 + 4 * sum(1 for k in min_roles if k in cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f):
    suffix = f.suffix.lower()
    if suffix == ".csv":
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
        out = []
        for name in wb.sheetnames:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


# ---------- 数字、期间 ----------

def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace("%", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "以上"):
        return None
    s = s.replace("元", "")
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    return float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)


def parse_period(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return f"{v.year}-{v.month:02d}"
    if isinstance(v, date):
        return f"{v.year}-{v.month:02d}"
    if isinstance(v, (int, float)):
        x = int(v)
        if 19000101 <= x <= 21001231:
            try:
                d = date(x // 10000, x // 100 % 100, x % 100)
                return f"{d.year}-{d.month:02d}"
            except ValueError:
                return None
        if 200001 <= x <= 209912:
            y, mo = x // 100, x % 100
            return f"{y}-{mo:02d}" if 1 <= mo <= 12 else None
        return None
    s = str(v).strip()
    m = QUARTER_RE.search(s)
    if m:
        return f"{m.group(1)}Q{m.group(2)}"
    m = QUARTER_CN.search(s)
    if m:
        q = Q_CN.get(m.group(2), m.group(2))
        return f"{m.group(1)}Q{q}"
    m = DATE_RE.search(s)
    if not m:
        return None
    if m.group("y4"):
        y, mo = int(m.group("y4")), int(m.group("m4"))
    else:
        y, mo = int(m.group("y8")), int(m.group("m8"))
    if not 1 <= mo <= 12:
        return None
    return f"{y}-{mo:02d}"


def fmt_amt(x):
    if x is None:
        return ""
    if x != 0 and abs(x - round(x)) < 1e-9 and int(x) % 10000 == 0:
        return f"{int(x) // 10000}万"
    if abs(x - round(x)) < 1e-9:
        return f"{int(x):,}"
    return f"{x:,.2f}"


def tier_label(low, high):
    if high is None:
        return f"{fmt_amt(low)}以上"
    return f"{fmt_amt(low)}-{fmt_amt(high)}"


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def pct(x, digits=2):
    return "—" if x is None else f"{x:.{digits}f}%"


# ---------- 解析 ----------

def parse_sales(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        cust = str(g("cust") or "").strip()
        raw_p = g("period")
        rec = {"row": i + 1, "cust": cust, "period_raw": "" if raw_p is None else str(raw_p).strip(),
               "period": parse_period(raw_p), "bad": []}
        for role, label in (("sales", "销售额"), ("receipt", "回款额")):
            raw = g(role)
            rec[role] = to_num(raw)
            if raw is not None and str(raw).strip() and rec[role] is None:
                rec["bad"].append((label, str(raw).strip()))
        raw_cost = g("cost")
        c = to_num(raw_cost)
        if c is not None and c > 1:
            c = c / 100.0
        rec["cost_raw"] = "" if raw_cost is None else str(raw_cost).strip()
        rec["cost"] = c
        if raw_cost is not None and str(raw_cost).strip() and c is None:
            rec["bad"].append(("成本率", str(raw_cost).strip()))
        out.append(rec)
    return out


def parse_terms(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        cust = str(g("cust") or "").strip()
        if norm(cust) in GENERAL_NAMES:
            cust = ""
        raw_b = str(g("basis") or "").strip()
        b = norm(raw_b)
        if b in ("销售额", "销售", "销售金额", "开票额", "含税销售额", "销售收入"):
            basis = "sales"
        elif b in ("回款额", "回款", "回款金额", "收款额", "实收", "到账额", "已回款"):
            basis = "receipt"
        else:
            basis = "?"
        rec = {"row": i + 1, "cust": cust, "basis_raw": raw_b, "basis": basis,
               "low": to_num(g("low")), "high": to_num(g("high")),
               "rate": to_num(g("rate")), "bad": []}
        raw_low, raw_high, raw_rate = g("low"), g("high"), g("rate")
        rec["low_raw"] = "" if raw_low is None else str(raw_low).strip()
        rec["high_raw"] = "" if raw_high is None else str(raw_high).strip()
        rec["rate_raw"] = "" if raw_rate is None else str(raw_rate).strip()
        for role, raw, label in (("low", raw_low, "阶梯下限"), ("high", raw_high, "阶梯上限"),
                                 ("rate", raw_rate, "返利率")):
            if raw is not None and str(raw).strip() and rec[role] is None:
                rec["bad"].append((label, str(raw).strip()))
        if rec["rate"] is not None and abs(rec["rate"]) <= 1:
            rec["rate"] = rec["rate"] * 100  # 0.05 当 5%，0.5 当 50%
        out.append(rec)
    return out


# ---------- 选表、读入 ----------

def pick_sales(sheets, only=None):
    best = None
    for name, rows in sheets:
        if only and name != only:
            continue
        hrow, cols = find_header(rows, SALES_ALIASES, SALES_ORDER, ("cust", "period"))
        if hrow is None or not any(k in cols for k in ("sales", "receipt")):
            continue
        sc = len(cols) * 2 + (3 if "sales" in cols else 0) + (2 if "receipt" in cols else 0)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def pick_terms(sheets, only=None):
    best = None
    for name, rows in sheets:
        if only and name != only:
            continue
        hrow, cols = find_header(rows, TERM_ALIASES, TERM_ORDER, ("low", "rate"))
        if hrow is None:
            continue
        sc = len(cols) * 2
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f)
    pick = pick_sales(sheets, getattr(a, "sheet", None))
    if pick is None:
        if getattr(a, "sheet", None):
            raise hk.UserError(f"没有叫「{a.sheet}」的表；这个文件里有：" + "、".join(n for n, _ in sheets))
        raise hk.UserError("没认出销售表：表头至少要有 客户、期间、销售额（或回款额）三列")
    _, sname, srows, shrow, scols = pick
    if "cust" not in scols:
        raise hk.UserError("没认出「客户」列：表头写 客户 / 客户名称 / 经销商")
    if "period" not in scols:
        raise hk.UserError("没认出「期间」列：表头写 期间 / 月份 / 账期")
    if not any(k in scols for k in ("sales", "receipt")):
        raise hk.UserError("没认出金额列：表头写 销售额、回款额")
    sales = parse_sales(srows, shrow, scols)
    if not sales:
        raise hk.UserError("表头认出来了，但一行销售数据也没读到：检查是不是从表头下面就开始空着")

    if not getattr(a, "terms", None):
        raise hk.UserError("要指定条款表：--terms 返利条款.xlsx（客户、口径、阶梯下限、阶梯上限、返利率）")
    tf = hk.need_file(a.terms, ".xlsx", ".xlsm", ".csv", ".xls")
    tp = pick_terms(open_book(tf), getattr(a, "terms_sheet", None))
    if tp is None:
        raise hk.UserError("条款表里没认出阶梯：表头要有 阶梯下限 和 返利率"
                           "（客户、口径、阶梯上限可选，客户空着就是通用条款）")
    _, tname, trows, throw, tcols = tp
    terms = parse_terms(trows, throw, tcols)
    if not terms:
        raise hk.UserError("条款表表头认出来了，但一行阶梯也没读到")
    return f, sname, scols, sales, tf, tname, tcols, terms


# ---------- 校验 ----------

def validate(sales, terms):
    prob = []

    def add(lv, row, who, what, fix):
        prob.append((lv, row, who, what, fix))

    cust_sales = {}
    for r in sales:
        if r["cust"]:
            cust_sales.setdefault(r["cust"], []).append(r)

    periods = {}
    for r in sales:
        who = r["cust"] or "（没写客户）"
        if not r["cust"]:
            add("✘", r["row"], who, "缺客户", "每一行都要有客户：按客户累计返利，没客户分不到档")
        if not r["period_raw"]:
            add("✘", r["row"], who, "缺期间", "补上期间，写 2026-11 或 2026年11月")
        elif r["period"] is None:
            add("✘", r["row"], who, f"期间认不出：{r['period_raw']}",
                "改成 2026-11、2026年11月、202611、2026Q4 这样；只写「十月」认不出")
        for label, raw in r["bad"]:
            add("✘", r["row"], who, f"{label}认不出：{raw}", "只写数字（可带「万」），别写文字或区间")
        if r["sales"] is None and r["receipt"] is None:
            add("✘", r["row"], who, "销售额和回款额都没填或都不是数字",
                "至少填一个：按条款口径取数，两个都没有就算不出返利")
        for role, label in (("sales", "销售额"), ("receipt", "回款额")):
            if r[role] is not None and r[role] < 0:
                add("✘", r["row"], who, f"{label}是负数：{r[role]:,.2f}",
                    "退货、冲红要单独列一行正负相抵，别直接写负数")
        if r["cost"] is not None and not (0 <= r["cost"] < 1):
            add("⚠", r["row"], who, f"成本率 {r['cost_raw']} 不在 0-100% 之间",
                "写 70% 或 0.7 表示成本占七成；超过 100% 的先核对")
        if r["cust"] and r["period"]:
            periods.setdefault((r["cust"], r["period"]), []).append(r)
    for (cust, p), rs in periods.items():
        if len(rs) > 1:
            rows = "、".join(str(x["row"]) for x in rs)
            add("⚠", rs[0]["row"], cust, f"{cust} {p} 有 {len(rs)} 行（第 {rows} 行）",
                "同一客户同一期间合并成一行；确实是两个合同的，在客户名后加 -1、-2 区分")

    for cust, rs in cust_sales.items():
        costs = {round(r["cost"], 6) for r in rs if r["cost"] is not None}
        if len(costs) > 1:
            add("⚠", rs[0]["row"], cust, "同一客户几行的成本率不一样",
                "统一成本率，或按客户拆成两行再算；现在按第一行的成本率算")

    # 条款
    groups = {}
    for t in terms:
        who = t["cust"] or "通用条款"
        if t["low"] is None:
            add("✘", t["row"], who, "阶梯下限没填或认不出",
                "下限写数字（可带「万」）；0 就写 0，别空着")
        if t["rate"] is None:
            add("✘", t["row"], who, "返利率没填或认不出", "返利率写 3 或 3%（0.03 也认，按 3% 算）")
        elif t["rate"] > 100 or t["rate"] < 0:
            add("✘", t["row"], who, f"返利率 {t['rate']:g}% 超出合理范围",
                "返利率应在 0-100% 之间；超过 100% 或负数的先核对")
        if t["high"] is not None and t["low"] is not None and t["high"] < t["low"]:
            add("✘", t["row"], who, f"阶梯上限 {fmt_amt(t['high'])} 小于下限 {fmt_amt(t['low'])}",
                "上下限写反了：改成 下限-上限 从小到大")
        if t["basis"] == "?":
            add("✘", t["row"], who, f"口径「{t['basis_raw'] or '空'}」认不出",
                "口径只能写 销售额 或 回款额（按哪个金额算返利）")
        groups.setdefault(t["cust"], []).append(t)

    for cust, ts in groups.items():
        who = cust or "通用条款"
        bases = {t["basis"] for t in ts if t["basis"] != "?"}
        if len(bases) > 1:
            add("✘", ts[0]["row"], who, "同一组条款里口径混用（销售额和回款额都有）",
                "一个客户只能按一种口径；拆成两组条款或统一口径")
        if cust and cust not in cust_sales:
            add("⚠", ts[0]["row"], who, "条款里有这个客户，销售表里没有",
                "核对客户名是不是写法不一致；没有销售的客户不会进返利预算")
        valid = [t for t in ts if t["low"] is not None]
        valid.sort(key=lambda t: t["low"])
        for prev, nxt in zip(valid, valid[1:]):
            if prev["high"] is None:
                add("✘", nxt["row"], who,
                    f"「{tier_label(prev['low'], prev['high'])}」没有上限，后面还有「{tier_label(nxt['low'], nxt['high'])}」",
                    "只有最高一档才能不填上限；把上一档的上限补上，否则后面几档永远用不到")
            elif prev["high"] < nxt["low"]:
                add("✘", nxt["row"], who,
                    f"区间断档：{fmt_amt(prev['high'])} 到 {fmt_amt(nxt['low'])} 之间没有档位",
                    "把上一档上限改成下一档下限，或补一档；落在断档里的客户算不出返利")
            elif prev["high"] > nxt["low"]:
                add("✘", nxt["row"], who,
                    f"区间重叠：{tier_label(prev['low'], prev['high'])} 和 "
                    f"{tier_label(nxt['low'], nxt['high'])} 压在一起",
                    "上一档上限要等于下一档下限；重叠时脚本会落进其中一档，结果不可信")
        if valid and valid[0]["low"] > 0:
            add("·", valid[0]["row"], who,
                f"最低一档从 {fmt_amt(valid[0]['low'])} 起",
                f"低于 {fmt_amt(valid[0]['low'])} 的客户算未达起返点，返利为 0；不是错，提前知道")

    # 销售客户有没有条款
    for cust, rs in cust_sales.items():
        mine = groups.get(cust, [])
        if not mine and not groups.get(""):
            add("⚠", rs[0]["row"], cust, "这个客户没有专属条款，也没有通用条款",
                "在条款表里加这个客户，或加一组客户空着的通用条款")

    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[1]))
    return prob


# ---------- 计算 ----------

def customer_totals(sales):
    out = {}
    for r in sales:
        if not r["cust"]:
            continue
        d = out.setdefault(r["cust"], {"sales": 0.0, "receipt": 0.0, "cost": None,
                                       "rows": 0, "periods": []})
        d["rows"] += 1
        if r["sales"] is not None:
            d["sales"] += r["sales"]
        if r["receipt"] is not None:
            d["receipt"] += r["receipt"]
        if r["cost"] is not None and d["cost"] is None:
            d["cost"] = r["cost"]
        if r["period"]:
            d["periods"].append(r["period"])
    return out


def tier_set(cust, groups):
    if cust in groups:
        return groups[cust], "客户专属"
    return groups.get("", []), "通用"


def pick_basis(ts):
    for t in ts:
        if t["basis"] in ("sales", "receipt"):
            return t["basis"]
    return "sales"


def match_tier(ts, base):
    valid = sorted([t for t in ts if t["low"] is not None], key=lambda t: t["low"])
    hit = [t for t in valid if t["low"] <= base and (t["high"] is None or base < t["high"])]
    tier = max(hit, key=lambda t: t["low"]) if hit else None
    if tier is not None and tier["high"] is not None:
        # 下一档从当前档的上限往上找，免得把重叠的坏档位当成下一档
        nxt = [t for t in valid if t["low"] >= tier["high"]]
    else:
        nxt = [t for t in valid if t["low"] > base]
    nxt = min(nxt, key=lambda t: t["low"]) if nxt else None
    return valid, tier, nxt


def rebate_for(ts, base, mode):
    valid, tier, nxt = match_tier(ts, base)
    if not ts:
        return 0.0, None, "没有返利条款", nxt, valid
    if tier is None:
        if valid and base < valid[0]["low"]:
            label = "未达起返点"
        else:
            label = "未落档（区间断档）"
        if mode == "tiered":
            total = 0.0
            for t in valid:
                hi = t["high"] if t["high"] is not None else base
                part = max(0.0, min(base, hi) - t["low"])
                if part > 0 and t["rate"] is not None:
                    total += part * t["rate"] / 100.0
            return total, None, label, nxt, valid
        return 0.0, None, label, nxt, valid
    if mode == "tiered":
        total = 0.0
        for t in valid:
            hi = t["high"] if t["high"] is not None else base
            part = max(0.0, min(base, hi) - t["low"])
            if part > 0 and t["rate"] is not None:
                total += part * t["rate"] / 100.0
        return total, tier, tier_label(tier["low"], tier["high"]), nxt, valid
    if tier["rate"] is None:
        return 0.0, tier, tier_label(tier["low"], tier["high"]), nxt, valid
    return base * tier["rate"] / 100.0, tier, tier_label(tier["low"], tier["high"]), nxt, valid


def margin(sales_amt, cost, rebate):
    if sales_amt is None or sales_amt <= 0 or cost is None:
        return None, None
    gross = sales_amt - sales_amt * cost - rebate
    return round(gross, 2), round(gross / sales_amt, 6)


def compute(sales, terms, mode):
    groups = {}
    for t in terms:
        groups.setdefault(t["cust"], []).append(t)
    totals = customer_totals(sales)
    rows = []
    for cust in sorted(totals):
        tot = totals[cust]
        ts, kind = tier_set(cust, groups)
        basis = pick_basis(ts)
        base = tot["sales"] if basis == "sales" else tot["receipt"]
        rebate = rebate_for(ts, base, mode)
        reb = round(rebate[0], 2)
        _, tier, label, nxt, valid = rebate
        gap = round(nxt["low"] - base, 2) if nxt else None
        gross, rate = margin(tot["sales"], tot["cost"], reb)
        notes = []
        if not ts:
            notes.append("没有条款，返利按 0 算")
        elif tier is None:
            notes.append("落在断档或未达起返点，返利按 0 算" if mode == "full"
                         else "未落档，按已覆盖区间累进")
        overlaps = False
        for p, n in zip(valid, valid[1:]):
            if p["high"] is None:
                overlaps = True
            elif p["high"] != n["low"]:
                overlaps = True
        if overlaps:
            notes.append("条款区间有重叠或断档，先跑 check 修正")
        rows.append({
            "cust": cust, "kind": kind, "basis": basis, "sales": tot["sales"],
            "receipt": tot["receipt"], "base": base, "cost": tot["cost"],
            "tier": tier, "label": label, "rate": tier["rate"] if tier else None,
            "rebate": reb, "gap": gap, "next_rate": nxt["rate"] if nxt else None,
            "gross": gross, "margin": rate, "notes": notes, "periods": tot["periods"],
        })
    rows.sort(key=lambda r: (-r["rebate"], -(r["base"] or 0)))
    return rows


def simulate(rows, terms, mode, sim):
    groups = {}
    for t in terms:
        groups.setdefault(t["cust"], []).append(t)
    factor = 1 + sim / 100.0
    out = []
    for r in rows:
        ts, _ = tier_set(r["cust"], groups)
        new_base = round(r["base"] * factor, 2)
        new_reb, new_tier, new_label, _, _ = rebate_for(ts, new_base, mode)
        new_reb = round(new_reb, 2)
        new_sales = (r["sales"] or 0) * factor
        new_gross, new_rate = margin(new_sales, r["cost"], new_reb) if r["sales"] else (None, None)
        if new_label != r["label"]:
            change = f"{r['label']} → {new_label}"
        else:
            change = "档位不变"
        out.append({
            "cust": r["cust"], "base": r["base"], "new_base": new_base,
            "label": r["label"], "new_label": new_label, "rebate": r["rebate"],
            "new_rebate": new_reb, "delta": round(new_reb - r["rebate"], 2),
            "margin": r["margin"], "new_margin": new_rate, "change": change,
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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+%?", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def write_xlsx(out, rows, sales, terms, mode, floor, sim_rows, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")

    mode_txt = "整档" if mode == "full" else "超额累进"

    wb = Workbook()
    ws = wb.active
    ws.title = "客户明细"
    ws["A1"] = "阶梯返利核算（客户明细）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"返利口径：按客户累计金额落档；返利方式：{mode_txt}；毛利红线 {floor:g}%。",
        f"销售 {len(sales)} 行、条款 {len(terms)} 条；计返基数按条款口径取销售额或回款额，跨期间累计。",
    ] + list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["客户", "条款类型", "口径", "销售额", "回款额", "计返基数", "成本率", "档位",
            "返利率%", "返利金额", "距下一档差额", "下一档返利率%", "返利后毛利额",
            "返利后毛利率", "预警", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 2)
    for j, w in enumerate([16, 9, 8, 13, 13, 13, 9, 18, 9, 13, 13, 12, 13, 11, 12, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    for r, d in enumerate(rows, hrow + 1):
        warn = "低于毛利红线" if (d["margin"] is not None and d["margin"] * 100 < floor) else ""
        vals = [d["cust"], d["kind"], BASIS_NAME[d["basis"]], d["sales"], d["receipt"],
                d["base"], d["cost"], d["label"], d["rate"], d["rebate"], d["gap"],
                d["next_rate"], d["gross"],
                d["margin"] if d["margin"] is not None else None,
                warn, "；".join(d["notes"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (4, 5, 6, 10, 11, 13):
                c.number_format = "#,##0.00"
            elif j in (7, 14):
                c.number_format = "0.00%"
            elif j in (9, 12):
                c.number_format = "0.00"
            if j in (2, 3, 7, 8, 9, 12, 15):
                c.alignment = Alignment(horizontal="center")
        if warn:
            for j in (14, 15):
                ws.cell(r, j).fill = red
        elif d["gap"] is not None and d["gap"] <= (d["base"] * 0.1 if d["base"] else 0):
            ws.cell(r, 11).fill = yellow
        if d["label"].startswith("未"):
            ws.cell(r, 8).fill = yellow
    if not rows:
        ws.cell(hrow + 1, 1, "—")

    # 档位分布
    sh = wb.create_sheet("档位分布")
    head2 = ["档位", "口径", "客户数", "计返基数合计", "返利合计", "平均返利率%", "返利占比"]
    for j, h in enumerate(head2, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    dist = {}
    total_reb = sum(d["rebate"] for d in rows)
    for d in rows:
        key = (d["label"], BASIS_NAME[d["basis"]])
        g = dist.setdefault(key, {"n": 0, "base": 0.0, "reb": 0.0})
        g["n"] += 1
        g["base"] += d["base"] or 0
        g["reb"] += d["rebate"] or 0
    r = 2
    for (label, basis), g in sorted(dist.items(), key=lambda x: (-x[1]["reb"], x[0][0])):
        sh.cell(r, 1, label)
        sh.cell(r, 2, basis)
        sh.cell(r, 3, g["n"])
        c = sh.cell(r, 4, g["base"])
        c.number_format = "#,##0.00"
        c = sh.cell(r, 5, g["reb"])
        c.number_format = "#,##0.00"
        c = sh.cell(r, 6, (g["reb"] / g["base"] * 100) if g["base"] else None)
        c.number_format = "0.00"
        c = sh.cell(r, 7, (g["reb"] / total_reb) if total_reb else None)
        c.number_format = "0.00%"
        r += 1
    if r == 2:
        sh.cell(2, 1, "—")
    for j, w in enumerate([20, 9, 8, 15, 14, 12, 10], 1):
        sh.column_dimensions[get_column_letter(j)].width = w

    # 预算汇总
    sh = wb.create_sheet("预算汇总")
    sh["A1"] = "返利预算汇总"
    sh["A1"].font = Font(bold=True, size=13)
    sh.cell(2, 1, f"返利方式：{mode_txt}；毛利红线 {floor:g}%")
    heads = ["指标", "数值", "说明"]
    for j, h in enumerate(heads, 1):
        c = sh.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    n = len(rows)
    sales_sum = sum(d["sales"] or 0 for d in rows)
    receipt_sum = sum(d["receipt"] or 0 for d in rows)
    base_sum = sum(d["base"] or 0 for d in rows)
    reb_sum = sum(d["rebate"] or 0 for d in rows)
    covered = [d for d in rows if d["gross"] is not None]
    gross_sum = sum(d["gross"] or 0 for d in covered)
    sales_covered = sum(d["sales"] or 0 for d in covered)
    cost_n = sum(1 for d in rows if d["cost"] is not None)
    warn_n = sum(1 for d in rows if d["margin"] is not None and d["margin"] * 100 < floor)
    rows_s = [
        ("客户数", n, "进了返利核算的客户（有销售、有客户名）"),
        ("销售额合计", sales_sum, "所有客户所有期间合计"),
        ("回款额合计", receipt_sum, "所有客户所有期间合计"),
        ("计返基数合计", base_sum, "按各客户条款口径取销售额或回款额"),
        ("返利预算合计", reb_sum, f"{mode_txt}口径"),
        ("综合返利率", reb_sum / base_sum * 100 if base_sum else None, "返利合计 ÷ 计返基数合计"),
        ("返利后毛利合计", gross_sum if covered else None, f"给了成本率的 {cost_n} 个客户；毛利 = 销售额 − 成本 − 返利"),
        ("综合毛利率", gross_sum / sales_covered * 100 if sales_covered else None, "返利后毛利 ÷ 有成本率客户的销售额"),
        ("毛利红线", floor, "低于红线在客户明细标红"),
        ("低于红线客户数", warn_n, "毛利率低于红线的客户"),
    ]
    for cust, g in sorted(((d["cust"], d["gap"]) for d in rows if d["gap"] is not None),
                          key=lambda x: x[1])[:3]:
        rows_s.append((f"距下一档最近：{cust}", g, "再做到这个金额就跳下一档"))
    for i, (k, v, note) in enumerate(rows_s, 5):
        sh.cell(i, 1, k)
        c = sh.cell(i, 2, v)
        if k in ("综合返利率", "综合毛利率", "毛利红线"):
            c.number_format = "0.00"
        elif isinstance(v, (int, float)) and k not in ("客户数", "低于红线客户数"):
            c.number_format = "#,##0.00"
        sh.cell(i, 3, note)
    for j, w in enumerate([30, 18, 56], 1):
        sh.column_dimensions[get_column_letter(j)].width = w

    # 模拟对比
    sh = wb.create_sheet("模拟对比")
    sh["A1"] = "跳档模拟"
    sh["A1"].font = Font(bold=True, size=13)
    if sim_rows:
        sh.cell(2, 1, f"假设销售额（回款口径客户按回款同步）再涨 {sim_rows[0]['sim']:g}%：返利和档位变化")
        head3 = ["客户", "当前基数", "模拟基数", "当前档位", "模拟档位", "当前返利",
                 "模拟返利", "返利增量", "当前毛利率", "模拟毛利率", "变化"]
        for j, h in enumerate(head3, 1):
            c = sh.cell(4, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        for i, d in enumerate(sim_rows, 5):
            vals = [d["cust"], d["base"], d["new_base"], d["label"], d["new_label"],
                    d["rebate"], d["new_rebate"], d["delta"],
                    d["margin"] if d["margin"] is not None else None,
                    d["new_margin"] if d["new_margin"] is not None else None, d["change"]]
            for j, v in enumerate(vals, 1):
                c = sh.cell(i, j, v)
                if j in (2, 3, 6, 7, 8):
                    c.number_format = "#,##0.00"
                elif j in (9, 10):
                    c.number_format = "0.00%"
            if d["new_label"] != d["label"]:
                for j in (4, 5, 8, 11):
                    sh.cell(i, j).fill = green
        for j, w in enumerate([16, 14, 14, 18, 18, 13, 13, 13, 11, 11, 28], 1):
            sh.column_dimensions[get_column_letter(j)].width = w
    else:
        sh.cell(2, 1, "这次没做模拟。加 --simulate 10 表示销售额再加 10%，看各客户返利和档位变化。")

    wb.save(str(out))


# ---------- 命令 ----------

def parse_floor(v):
    try:
        x = float(str(v).replace("%", ""))
    except ValueError:
        raise hk.UserError("--floor 要写 15 或 15% 这样")
    if x > 1:
        x = x / 100.0
    if not 0 <= x < 1:
        raise hk.UserError("--floor 应在 0-100% 之间")
    return x


def parse_cost(v):
    if v is None:
        return None
    try:
        x = float(str(v).replace("%", ""))
    except ValueError:
        raise hk.UserError("--cost 要写 0.7 或 70% 这样")
    if x > 1:
        x = x / 100.0
    if not 0 <= x < 1:
        raise hk.UserError("--cost 应在 0-1（或 0-100%）之间")
    return x


def cmd_calc(a):
    f, sname, scols, sales, tf, tname, tcols, terms = load(a)
    mode = a.mode
    floor = parse_floor(a.floor)
    cost = parse_cost(a.cost)
    if cost is not None:
        for r in sales:
            if r["cost"] is None:
                r["cost"] = cost
    if a.simulate is not None and a.simulate <= -100:
        raise hk.UserError("--simulate 不能小于等于 -100（那样销售额就归零了）")

    rows = compute(sales, terms, mode)
    sim_rows = []
    if a.simulate is not None:
        sim_rows = simulate(rows, terms, mode, a.simulate)
        for d in sim_rows:
            d["sim"] = a.simulate

    prob = validate(sales, terms)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "返利核算.xlsx")
    meta = [f"销售表：{f.name}（工作表「{sname}」）；条款表：{tf.name}（工作表「{tname}」）。"]
    write_xlsx(xls, rows, sales, terms, mode, floor * 100, sim_rows, meta)

    sales_sum = sum(d["sales"] or 0 for d in rows)
    receipt_sum = sum(d["receipt"] or 0 for d in rows)
    base_sum = sum(d["base"] or 0 for d in rows)
    reb_sum = sum(d["rebate"] or 0 for d in rows)
    warn_rows = [d for d in rows if d["margin"] is not None and d["margin"] * 100 < floor * 100]

    print(f"读表：{f.name}（工作表「{sname}」）　{len(sales)} 行销售　{len(rows)} 个客户")
    print(f"  条款表：{tf.name}（工作表「{tname}」）　{len(terms)} 条阶梯　"
          f"返利方式：{'整档' if mode == 'full' else '超额累进'}")
    print("  认出销售列：" + "、".join({"cust": "客户", "period": "期间", "sales": "销售额",
                                       "receipt": "回款额", "cost": "成本率"}[r]
                                      for r in SALES_ORDER if r in scols))

    print(f"\n一、返利核算（按返利金额）")
    print(f"  销售额 {sales_sum:,.2f}　回款额 {receipt_sum:,.2f}　计返基数 {base_sum:,.2f}　"
          f"返利合计 {reb_sum:,.2f}（综合返利率 {pct(reb_sum / base_sum * 100 if base_sum else None)}）")
    table = [[d["cust"], BASIS_NAME[d["basis"]], f"{d['base']:,.0f}", d["label"],
              pct(d["rate"]) if d["rate"] is not None else "—", money(d["rebate"]),
              f"{d['gap']:,.0f}" if d["gap"] is not None else "最高档",
              pct(d["margin"] * 100) if d["margin"] is not None else "—"] for d in rows[:15]]
    if table:
        print_table(["客户", "口径", "基数", "档位", "费率", "返利", "距下一档", "毛利率"], table)
        if len(rows) > 15:
            print(f"  （还有 {len(rows) - 15} 个客户，见「客户明细」表）")

    near = sorted([d for d in rows if d["gap"] is not None], key=lambda x: x["gap"])[:5]
    print(f"\n二、离跳档最近（前 {len(near)} 个）")
    if near:
        for d in near:
            if d["next_rate"] is not None and d["rate"] is not None:
                tail = f"，下一档费率 {pct(d['next_rate'])}（现在 {pct(d['rate'])}）"
            else:
                tail = ""
            print(f"  {d['cust']}：再做到 {d['gap']:,.0f} 就到下一档{tail}")
    else:
        print("  所有客户都已在最高档，或没有更高档。")

    print(f"\n三、毛利预警（红线 {floor * 100:g}%）")
    if warn_rows:
        for d in warn_rows:
            print(f"  ✘ {d['cust']}：返利后毛利率 {pct(d['margin'] * 100)}，"
                  f"返利 {money(d['rebate'])}，成本率 {pct(d['cost'] * 100)}")
    elif any(d["margin"] is not None for d in rows):
        print("  没有低于红线的客户。")
    else:
        print("  没给成本率，毛利率算不出来（加 --cost 0.7，或在销售表加「成本率」列）。")

    if sim_rows:
        print(f"\n四、模拟销售额 +{a.simulate:g}%")
        tbl = [[d["cust"], f"{d['base']:,.0f}", f"{d['new_base']:,.0f}", d["label"],
                d["new_label"], money(d["rebate"]), money(d["new_rebate"]),
                f"{d['delta']:,.0f}", d["change"]] for d in sim_rows]
        print_table(["客户", "当前基数", "模拟基数", "当前档位", "模拟档位", "当前返利", "模拟返利", "增量", "变化"], tbl)
        print(f"  模拟返利合计 {sum(d['new_rebate'] for d in sim_rows):,.0f}"
              f"（比现在多 {sum(d['delta'] for d in sim_rows):,.0f}）")

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条" + ("（先跑 check 看怎么改）" if bad else ""))
    print("\n已生成：")
    print(f"  {xls}")
    print("    4 张表：客户明细（档位、返利率、返利、距下一档、毛利率、预警）、"
          "档位分布、预算汇总、模拟对比")
    return 0


def cmd_check(a):
    f, sname, scols, sales, tf, tname, tcols, terms = load(a)
    prob = validate(sales, terms)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"返利数据检查：销售 {f.name}（工作表「{sname}」）　条款 {tf.name}（工作表「{tname}」）")
    print(f"  销售 {len(sales)} 行　条款 {len(terms)} 条")
    print()

    def dump(items, tag, head):
        if not items:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items)}）")
        for i, (lv, rn, who, what, fix) in enumerate(items, 1):
            print(f"  {i}. {who}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话档位、返利金额和预算都会算错")
    print()
    dump(warn, "⚠", "留意：客户、期间或成本率对不上")
    print()
    dump(info, "·", "看情况：提前知道总比算完才发现好")
    print(f"\n合计：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 calc；不然返利预算不可信。")
    else:
        print("✘ 没有；可以跑 calc 出返利核算表和模拟对比。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    sales_out = hk.new_path(out_dir / "销售数据.xlsx")
    terms_out = hk.new_path(out_dir / "返利条款.xlsx")

    sales = [
        ("华东经销", "2026-10", 1300000, 1150000, 0.72),
        ("华东经销", "2026-11", 1300000, 1150000, 0.72),
        ("南方商贸", "2026-10", 900000, 850000, 0.70),
        ("南方商贸", "2026-11", 900000, 850000, 0.70),
        ("西部物资", "2026-10", 900000, 800000, 0.75),
        ("西部物资", "2026年11月", 800000, 700000, 0.75),
        ("北方机电", "2026-10", 1400000, 1300000, 0.68),
        ("北方机电", "2026-11", 1400000, 1300000, 0.68),
        ("江城五交", "十月", 450000, 430000, 0.88),
    ]
    terms = [
        ("", "销售额", 500000, 1000000, 2),
        ("", "销售额", 1000000, 3000000, 3),
        ("", "销售额", 3000000, None, 5),
        ("华东经销", "回款额", 0, 2000000, 1.5),
        ("华东经销", "回款额", 2000000, 5000000, 2.5),
        ("华东经销", "回款额", 5000000, None, 3.5),
        ("南方商贸", "销售额", 0, 1500000, 2.2),
        ("南方商贸", "销售额", 1500000, 4000000, 3.2),
        ("南方商贸", "销售额", 4000000, None, 4.2),
        ("南方商贸", "销售额", 3500000, 5000000, 3.8),
        ("江城五交", "销售额", 0, 400000, 2),
        ("江城五交", "销售额", 500000, None, 3),
        ("海通贸易", "销售额", 0, 1000000, 120),
        ("海通贸易", "销售额", 1000000, 800000, 3),
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "销售"
    ws["A1"] = "示例销售表（客户、金额都是编的，只用来试 check / calc）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["客户", "期间", "销售额", "回款额", "成本率"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(sales, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (3, 4):
                c.number_format = "#,##0"
            elif j == 5:
                c.number_format = "0%"
    for j, w in enumerate([14, 12, 14, 14, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"
    wb.save(str(sales_out))

    wb = Workbook()
    ws = wb.active
    ws.title = "返利条款"
    ws["A1"] = "示例返利条款（客户空着 = 通用条款）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["客户", "口径", "阶梯下限", "阶梯上限", "返利率"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(terms, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (3, 4):
                c.number_format = "#,##0"
            elif j == 5:
                c.number_format = "0.0"
    for j, w in enumerate([14, 10, 14, 14, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(terms_out))

    print(f"已存：{sales_out}（销售表）")
    print(f"已存：{terms_out}（条款表）")
    print("故意留了 6 处问题：")
    print("  1. 南方商贸 350万-500万 3.8% 和 150万-400万 3.2% 区间重叠")
    print("  2. 江城五交 0-40万 之后直接 50万以上，40万-50万 区间断档")
    print("  3. 海通贸易返利率写成 120%，超过 100%")
    print("  4. 海通贸易 100万-80万，上限小于下限")
    print("  5. 海通贸易在条款表里有，销售表里没有")
    print("  6. 江城五交的期间写成「十月」，认不出")
    print("  另：江城五交 45万落在断档里，返利按 0；成本率 88%，返利后毛利率 12%，会进毛利预警；"
          "北方机电模拟 +10% 会从 3% 档跳到 5% 档。")
    print("\n接着跑：check 销售数据.xlsx --terms 返利条款.xlsx")
    print("        calc  销售数据.xlsx --terms 返利条款.xlsx --simulate 10")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读销售表和条款表、能写返利核算 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("本技能只用标准库和 openpyxl；不联网、不用 Key、不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="rp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c, calc=False):
        c.add_argument("--terms", help="条款表文件（客户、口径、阶梯下限、阶梯上限、返利率）")
        c.add_argument("--terms-sheet", help="条款表在第几张工作表")
        c.add_argument("--sheet", help="销售表在第几张工作表")
        if calc:
            c.add_argument("--mode", choices=("full", "tiered"), default="full",
                           help="full 整档（默认）/ tiered 超额累进")
            c.add_argument("--cost", help="默认成本率，0.7 或 70%%（销售表有成本率列时以列为准）")
            c.add_argument("--floor", default="15%", help="毛利红线，默认 15%%")
            c.add_argument("--simulate", type=float, help="销售额再加百分之几（如 10 表示 +10%%）")
            c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("calc", help="算返利、档位、距下一档差额和返利后毛利率")
    c.add_argument("file")
    common(c, calc=True)
    c = s.add_parser("check", help="数据检查：区间重叠/断档、返利率、上下限、客户、期间")
    c.add_argument("file")
    common(c)
    c = s.add_parser("sample", help="造销售表和条款表示例，故意留 6 处问题")
    c.add_argument("--out-dir", help="存到哪个目录")
    return hk.run(p, {"calc": cmd_calc, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
