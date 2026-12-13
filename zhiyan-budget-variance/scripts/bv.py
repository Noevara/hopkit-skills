"""预算执行差异：读预算表和实际支出表（部门、科目、期间、金额），算执行率、差异额（实际−预算）、
差异率、超支预警（执行率超过阈值且剩余月份不足，或差异率超过阈值），按部门×科目做矩阵、按月做
趋势，标出金额大且差异大的异常项；出《预算执行差异.xlsx》（总表、部门×科目矩阵、月度趋势、
异常清单）、《差异说明.docx》（概览、重点部门、异常科目、建议）和《异常清单.md》。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import math
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("差异只按两张表里的金额算：执行率 = 实际 ÷ 预算，差异额 = 实际 − 预算，差异率 = 差异额 ÷ 预算；"
            "预算为 0 的算不出执行率，单独列。含税/不含税、是否含分摊、跨年结转这些预算口径以公司"
            "财务制度为准，脚本不改数、不替人猜。")

DFL_RATE = 90.0        # 执行率预警线（%）
DFL_VAR = 20.0         # 差异率异常线（%）
DFL_MONTHS = 3         # 剩余月份少于这个数才算「快用完」
DFL_MIN = 10000.0      # 异常项的金额门槛（差异额绝对值）

HEAD_FILL = "DCE6F1"
RED_FILL = "FFC7CE"
YEL_FILL = "FFEB9C"
GRN_FILL = "C6EFCE"
GREY_FILL = "EDEDED"

ALIASES = {
    "dept": ("部门", "所属部门", "部门名称", "一级部门", "所在部门", "成本中心", "责任中心", "业务部门"),
    "subject": ("科目", "预算科目", "费用科目", "会计科目", "科目名称", "费用类别", "费用项目",
                "支出科目", "明细科目"),
    "period": ("期间", "月份", "年月", "月度", "所属期间", "会计期间", "预算期间", "季度", "年度",
               "发生月份", "日期"),
    "budget": ("预算金额", "预算数", "预算额", "年度预算", "预算", "批复预算", "预算数（元）"),
    "actual": ("实际金额", "实际数", "实际支出", "实际发生额", "实际发生", "实际", "支出金额",
               "发生额", "实际支出额", "报销金额"),
}
ROLE_ORDER = ["dept", "subject", "period", "budget", "actual"]
ROLE_NAME = {"dept": "部门", "subject": "科目", "period": "期间", "budget": "预算金额",
             "actual": "实际金额"}
EXCLUDE = ("合计", "小计", "总计", "备注", "说明", "序号", "占比", "比例")

MONTH_RE = re.compile(r"(?<!\d)(20\d{2})\s*[-/.年]\s*(\d{1,2})\s*月?(?!\d)")
QUARTER_RE = re.compile(r"(?<!\d)(20\d{2})\s*[-/]?\s*(?:年\s*)?(?:第\s*)?([1-4一二三四])\s*(?:季度|季|Q|q)")
YEAR_RE = re.compile(r"(?<!\d)(20\d{2})\s*年?\s*$")


# ---------- 表头 ----------

def norm(h):
    s = str(h if h is not None else "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def unit_of(h):
    s = str(h if h is not None else "")
    if "亿元" in s:
        return 1e8
    if "千元" in s:
        return 1e3
    if "万元" in s or "万" in s:
        return 1e4
    return 1.0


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
            if i in used or not h or any(t in h for t in EXCLUDE):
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


def score_cols(cols, need):
    return len(cols) * 2 + sum(3 for k in need if k in cols)


def find_header(rows, need=()):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        s = score_cols(cols, need)
        if s > best[0]:
            best = (s, i, cols)
    return best[1], best[2]


# ---------- 读表 ----------

def read_book(f, sheet, need):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        import csv
        import io
        rows = [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]
        return rows, "CSV"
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
                raise hk.UserError(f"「{f.name}」里没有叫「{sheet}」的表；有：{'、'.join(wb.sheetnames)}")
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
            _, cols = find_header(rows, need)
            s = score_cols(cols, need)
            if best is None or s > best[0]:
                best = (s, name, rows)
        if best is None:
            raise hk.UserError(f"「{f.name}」是空的")
        return best[2], best[1]
    finally:
        wb.close()


# ---------- 期间和数字 ----------

CN_NUM = {"一": 1, "二": 2, "三": 3, "四": 4}


def parse_period(v, default_year=None):
    """认期间：2026-01、2026/1、2026年1月、2026Q1、2026年第1季度、2026、2026年、Excel 日期。
    返回 {"kind","key","label","year","month","sort"}；认不出返回 None。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        d = v.date()
        return {"kind": "month", "key": f"{d.year}-{d.month:02d}", "label": f"{d.year}-{d.month:02d}",
                "year": d.year, "month": d.month, "sort": (d.year, 0, d.month)}
    if isinstance(v, date):
        return {"kind": "month", "key": f"{v.year}-{v.month:02d}", "label": f"{v.year}-{v.month:02d}",
                "year": v.year, "month": v.month, "sort": (v.year, 0, v.month)}
    if isinstance(v, (int, float)):
        x = int(v)
        if 19000101 <= x <= 21001231:
            try:
                d = date(x // 10000, x // 100 % 100, x % 100)
            except ValueError:
                return None
            return {"kind": "month", "key": f"{d.year}-{d.month:02d}",
                    "label": f"{d.year}-{d.month:02d}", "year": d.year, "month": d.month,
                    "sort": (d.year, 0, d.month)}
        if 20000 <= x <= 80000:
            d = date(1899, 12, 30) + timedelta(days=x)
            return {"kind": "month", "key": f"{d.year}-{d.month:02d}",
                    "label": f"{d.year}-{d.month:02d}", "year": d.year, "month": d.month,
                    "sort": (d.year, 0, d.month)}
        if 2000 <= x <= 2100:
            return {"kind": "year", "key": str(x), "label": f"{x} 年", "year": x, "month": 12,
                    "sort": (x, 2, 0)}
        return None
    s = str(v).strip().replace("　", " ")
    if not s:
        return None
    m = QUARTER_RE.search(s)
    if m:
        q = int(m.group(2)) if m.group(2).isdigit() else CN_NUM.get(m.group(2), 0)
        if 1 <= q <= 4:
            y = int(m.group(1))
            return {"kind": "quarter", "key": f"{y}-Q{q}", "label": f"{y} 年 Q{q}",
                    "year": y, "month": q * 3, "sort": (y, 1, q)}
    m = MONTH_RE.search(s)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        if 1 <= mo <= 12:
            return {"kind": "month", "key": f"{y}-{mo:02d}", "label": f"{y}-{mo:02d}",
                    "year": y, "month": mo, "sort": (y, 0, mo)}
    m = YEAR_RE.search(s)
    if m:
        y = int(m.group(1))
        return {"kind": "year", "key": str(y), "label": f"{y} 年", "year": y, "month": 12,
                "sort": (y, 2, 0)}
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
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


# ---------- 解析 ----------

def parse_rows(rows, hrow, cols, units, default_period):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(str(v if v is not None else "").strip() for v in row):
            continue

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        dept = str(g("dept") or "").strip()
        subject = str(g("subject") or "").strip()
        if dept in ("合计", "小计", "总计") or subject in ("合计", "小计", "总计"):
            continue
        rec = {"row": i + 1, "dept": dept, "subject": subject, "bad": [],
               "budget": None, "actual": None}
        pv = g("period")
        rec["period_raw"] = pv
        p = parse_period(pv)
        if p is None and str(pv if pv is not None else "").strip():
            rec["bad"].append(("period", "period", str(pv).strip()))
        rec["period"] = p or default_period
        for role in ("budget", "actual"):
            if role not in cols:
                continue
            v = g(role)
            rec["raw_" + role] = v
            rec[role] = to_num(v)
            if str(v if v is not None else "").strip() and rec[role] is None:
                rec["bad"].append((role, "num", str(v).strip()))
            elif rec[role] is not None and units.get(role, 1) != 1:
                rec[role] *= units[role]
        out.append(rec)
    return out


# ---------- 算数 ----------

def pct(x, digits=1):
    return "—" if x is None else f"{x * 100:.{digits}f}%"


def money(x):
    return "—" if x is None else f"{x:,.0f}"


def fmt_period(p):
    return p["label"]


class Cfg:
    def __init__(self, rate, var, months, min_amount):
        self.rate = rate / 100.0
        self.var = var / 100.0
        self.months = months
        self.min_amount = min_amount


def safe_rate(a, b):
    if b is None or b == 0:
        return None
    return a / b


def ref_month(args, period_objs):
    """参考月：--asof 优先；否则取今天，但不超过数据里最后一个月，方便试历史数据"""
    if getattr(args, "asof", None):
        p = parse_period(args.asof)
        if p is None:
            raise hk.UserError("--asof 要写成 2026-10 或 2026年10月")
        return p["year"], p["month"], "指定的参考月"
    today = date.today()
    if not period_objs:
        return today.year, today.month, "今天"
    same_year = [p for p in period_objs if p["year"] == today.year]
    if same_year:
        last = max(p["month"] for p in same_year)
        if last < today.month:
            return today.year, last, "数据里最后一个月份"
        return today.year, today.month, "今天"
    last_p = max(period_objs, key=lambda p: p["sort"])
    return last_p["year"], last_p["month"], "数据里最后一个期间"


def build(bud, act):
    bmap, amap = {}, {}
    dorder, sorder = {}, {}
    for r in bud + act:
        d = r["dept"] or "（没写部门）"
        s = r["subject"] or "（没写科目）"
        dorder.setdefault(d, len(dorder))
        sorder.setdefault(s, len(sorder))
    for r in bud:
        if r["budget"] is None:
            continue
        k = (r["dept"] or "（没写部门）", r["subject"] or "（没写科目）", r["period"]["key"])
        bmap.setdefault(k, {"amt": 0.0, "p": r["period"], "rows": []})
        bmap[k]["amt"] += r["budget"]
        bmap[k]["rows"].append(r["row"])
    for r in act:
        if r["actual"] is None:
            continue
        k = (r["dept"] or "（没写部门）", r["subject"] or "（没写科目）", r["period"]["key"])
        amap.setdefault(k, {"amt": 0.0, "p": r["period"], "rows": []})
        amap[k]["amt"] += r["actual"]
        amap[k]["rows"].append(r["row"])

    keys = sorted(set(bmap) | set(amap),
                  key=lambda k: (dorder.get(k[0], 99), sorder.get(k[1], 99),
                                 (bmap.get(k) or amap.get(k))["p"]["sort"]))
    detail = []
    for k in keys:
        dept, subject, _ = k
        p = (bmap.get(k) or amap.get(k))["p"]
        b = bmap[k]["amt"] if k in bmap else None
        a = amap[k]["amt"] if k in amap else None
        bb, aa = b or 0.0, a or 0.0
        diff = aa - bb
        er = safe_rate(aa, bb)
        vr = safe_rate(diff, bb)
        if bb == 0 and aa > 0:
            tag = "无预算"
        elif bb == 0:
            tag = "预算为 0"
        elif aa == 0:
            tag = "未执行"
        elif er > 1:
            tag = "超支"
        elif er > 0.9:
            tag = "接近预算"
        else:
            tag = "正常"
        detail.append({"dept": dept, "subject": subject, "p": p, "budget": b, "actual": a,
                       "bb": bb, "aa": aa, "diff": diff, "exec": er, "var": vr, "tag": tag,
                       "has_b": k in bmap, "has_a": k in amap})

    annual = {}
    for d in detail:
        key = (d["dept"], d["subject"])
        x = annual.setdefault(key, {"dept": d["dept"], "subject": d["subject"], "bb": 0.0,
                                    "aa": 0.0, "n": 0, "rows": []})
        x["bb"] += d["bb"]
        x["aa"] += d["aa"]
        x["n"] += 1
    for x in annual.values():
        x["diff"] = x["aa"] - x["bb"]
        x["exec"] = safe_rate(x["aa"], x["bb"])
        x["var"] = safe_rate(x["diff"], x["bb"])

    depts = {}
    for x in annual.values():
        y = depts.setdefault(x["dept"], {"dept": x["dept"], "bb": 0.0, "aa": 0.0, "subs": 0})
        y["bb"] += x["bb"]
        y["aa"] += x["aa"]
        y["subs"] += 1
    for y in depts.values():
        y["diff"] = y["aa"] - y["bb"]
        y["exec"] = safe_rate(y["aa"], y["bb"])
        y["var"] = safe_rate(y["diff"], y["bb"])

    months = {}
    for d in detail:
        if d["p"]["kind"] != "month":
            continue
        m = d["p"]["key"]
        z = months.setdefault(m, {"key": m, "p": d["p"], "bb": 0.0, "aa": 0.0})
        z["bb"] += d["bb"]
        z["aa"] += d["aa"]
    trend, cb, ca = [], 0.0, 0.0
    for m in sorted(months):
        z = months[m]
        cb += z["bb"]
        ca += z["aa"]
        trend.append({"key": m, "budget": z["bb"], "actual": z["aa"], "diff": z["aa"] - z["bb"],
                      "exec": safe_rate(z["aa"], z["bb"]),
                      "var": safe_rate(z["aa"] - z["bb"], z["bb"]),
                      "cum_b": cb, "cum_a": ca, "cum_diff": ca - cb,
                      "cum_exec": safe_rate(ca, cb)})
    return detail, annual, depts, trend


def warnings(annual, cfg, months_left):
    out = []
    for x in annual.values():
        reasons = []
        if x["exec"] is not None and x["exec"] > cfg.rate and months_left < cfg.months:
            reasons.append(f"执行率 {pct(x['exec'])} 已超过 {cfg.rate * 100:.0f}%，"
                           f"只剩 {months_left} 个整月")
        if x["var"] is not None and x["var"] > cfg.var:
            reasons.append(f"差异率 {pct(x['var'])} 超过 {cfg.var * 100:.0f}%（超 {money(x['diff'])} 元）")
        if x["bb"] == 0 and x["aa"] > 0:
            reasons.append(f"没有预算却花了 {money(x['aa'])} 元")
        if reasons:
            out.append(dict(x, reasons=reasons))
    out.sort(key=lambda x: (-abs(x["diff"]), x["dept"], x["subject"]))
    return out


def anomalies(annual, cfg):
    out = []
    for x in annual.values():
        reasons = []
        if x["bb"] == 0 and x["aa"] > 0:
            reasons.append("无预算支出")
        if x["exec"] is not None and x["exec"] > 1:
            reasons.append(f"超支 {pct(x['exec'] - 1)}")
        if x["var"] is not None and abs(x["var"]) >= cfg.var:
            reasons.append(f"差异率 {pct(x['var'])}")
        if not reasons:
            continue
        if abs(x["diff"]) < cfg.min_amount and not (x["bb"] == 0 and x["aa"] > 0):
            continue
        out.append(dict(x, reasons=reasons, big=abs(x["diff"])))
    out.sort(key=lambda x: -x["big"])
    return out


# ---------- 检查 ----------

def validate(bud, act, cb, ca, bpath, apath):
    prob = []

    def add(lv, where, what, fix):
        prob.append((lv, where, what, fix))

    def check_file(recs, cols, kind, fname):
        seen = {}
        kinds = {r["period"]["kind"] for r in recs if r["period"]["kind"] != "all"}
        if len(kinds) > 1:
            add("⚠", fname, "同一张表里混了月度、季度、年度期间：年度合计可能重复计算",
                "统一成一种粒度（建议全部按月），或者把年度预算单独放一张表")
        for r in recs:
            where = f"{fname} 第 {r['row']} 行"
            if not r["dept"]:
                add("⚠", where, "部门空着", "补上部门；部门空了会和别的数混在一起，矩阵里排不出来")
            if not r["subject"]:
                add("✘", where, "科目空着", "补上科目：矩阵、异常清单都按科目归集，科目空了就归不了类")
            if not r["period"]["key"] and r["period"]["kind"] != "all":
                add("✘", where, "期间认不出", "写成 2026-01、2026年1月、2026Q1、2026 这样")
            elif str(r.get("period_raw") if r.get("period_raw") is not None else "").strip() \
                    and not parse_period(r.get("period_raw")):
                add("✘", where, f"期间认不出：{r['period_raw']}",
                    "写成 2026-01、2026年1月、2026Q1、2026 这样；不确定是月还是年的先问财务")
            for role, kind_, raw in r["bad"]:
                if kind_ == "period":
                    continue
                if role == kind:  # 只看本表自己的金额列
                    add("✘", where, f"「{ROLE_NAME[role]}」不是数字：{raw}",
                        "只填数字，不要写「元」「万」以外的字；没有的留空")
            amt_role = "budget" if kind == "budget" else "actual"
            amt = r[amt_role]
            v = r.get("raw_" + amt_role)
            if amt is not None and amt < 0:
                add("✘", where, f"{ROLE_NAME[amt_role]}是负数：{money(amt)}",
                    "金额不做负数：冲销、退款单独起一行写正数并在备注里说明，或者拆成「冲减」科目")
            if amt_role == "budget" and amt == 0:
                add("⚠", where, "预算为 0",
                    "确认是真的没有预算（比如临时项目）：有预算就补上；确实为 0 的，"
                    "执行率和差异率都算不出来，会单列成「无预算」")
            key = (r["dept"], r["subject"], r["period"]["key"])
            if str(v if v is not None else "").strip():
                seen.setdefault(key, []).append(r["row"])
        for key, rows in seen.items():
            if len(rows) > 1:
                add("✘", fname, f"同一部门、科目、期间重复 {len(rows)} 行（第 "
                    f"{'、'.join(str(x) for x in rows)} 行）：{'／'.join(x for x in key[:2])} "
                    f"{key[2]}",
                    "同一部门、科目、期间只留一行；分月填的检查期间有没有写错；确实是分批的，先合计成一行")

    check_file(bud, cb, "budget", bpath.name)
    check_file(act, ca, "actual", apath.name)

    bk = {(r["dept"], r["subject"], r["period"]["key"]) for r in bud if r["budget"] is not None}
    ak = {(r["dept"], r["subject"], r["period"]["key"]) for r in act if r["actual"] is not None}
    for k in sorted(ak - bk):
        add("⚠", apath.name, f"实际有支出、预算表里没有：{k[0]}／{k[1]}／{k[2]}",
            "补预算行，或确认是不是无预算支出；不补的话报告里会标「无预算」")
    for k in sorted(bk - ak):
        add("⚠", bpath.name, f"预算表里有、实际没有记录：{k[0]}／{k[1]}／{k[2]}",
            "确认是还没发生（正常）还是漏填实际支出；漏填会让执行率偏低")

    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[1]))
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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,]+(?:\.\d+)?%?", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def write_xlsx(out, detail, annual, depts, trend, warns, anoms, cfg, ref, months_left, meta,
               subjects):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor=HEAD_FILL)
    red = PatternFill("solid", fgColor=RED_FILL)
    yellow = PatternFill("solid", fgColor=YEL_FILL)
    green = PatternFill("solid", fgColor=GRN_FILL)
    grey = PatternFill("solid", fgColor=GREY_FILL)
    center = Alignment(horizontal="center", vertical="center")
    wb = Workbook()

    tb = sum(x["bb"] for x in annual.values())
    ta = sum(x["aa"] for x in annual.values())
    tdiff = ta - tb
    texec = safe_rate(ta, tb)

    def head_row(ws, row, head, widths=None):
        for j, h in enumerate(head, 1):
            c = ws.cell(row, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        if widths:
            for j, w in enumerate(widths, 1):
                ws.column_dimensions[get_column_letter(j)].width = w

    # 一、总表
    ws = wb.active
    ws.title = "总表"
    ws["A1"] = f"预算执行差异（参考月 {ref[0]}-{ref[1]:02d}，剩余 {months_left} 个整月）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"预算合计 {money(tb)} 元，实际合计 {money(ta)} 元，差异 {money(tdiff)} 元，"
        f"整体执行率 {pct(texec)}",
        f"部门 {len(depts)} 个，部门×科目 {len(annual)} 项，明细 {len(detail)} 行；"
        f"超支预警 {len(warns)} 项，异常 {len(anoms)} 项",
        f"预警口径：执行率 > {cfg.rate * 100:.0f}% 且剩余月份 < {cfg.months}，或差异率 > "
        f"{cfg.var * 100:.0f}%；异常项金额门槛 {money(cfg.min_amount)} 元",
    ]
    lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 1 + len(lines) + 1
    head = ["序号", "部门", "科目", "期间", "预算", "实际", "差异额", "差异率", "执行率", "判定"]
    head_row(ws, hrow, head, [5, 14, 14, 11, 13, 13, 13, 9, 9, 11])
    ws.freeze_panes = ws.cell(hrow + 1, 4)
    for r, d in enumerate(detail, hrow + 1):
        vals = [r - hrow, d["dept"], d["subject"], fmt_period(d["p"]),
                d["budget"] if d["has_b"] else None,
                d["actual"] if d["has_a"] else None,
                d["diff"], d["var"], d["exec"], d["tag"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (5, 6):
                c.number_format = "#,##0"
            elif j == 7:
                c.number_format = "#,##0;[Red]-#,##0"
            elif j in (8, 9):
                c.number_format = "0.0%"
            if j == 10:
                c.alignment = center
        if d["tag"] == "无预算":
            for j in (5, 6, 7, 8, 9, 10):
                ws.cell(r, j).fill = red
        elif d["tag"] in ("超支", "接近预算"):
            for j in (7, 8, 9, 10):
                ws.cell(r, j).fill = yellow
        elif d["tag"] == "未执行":
            for j in (5, 6, 10):
                ws.cell(r, j).fill = grey
    r = hrow + len(detail) + 1
    ws.cell(r, 1, "合计").font = Font(bold=True)
    for j, v in ((5, tb), (6, ta), (7, tdiff), (9, texec)):
        c = ws.cell(r, j, v)
        c.font = Font(bold=True)
        c.number_format = "#,##0" if j in (5, 6, 7) else "0.0%"
    ws.cell(r, 4, "全部期间").font = Font(bold=True)

    # 二、部门×科目矩阵
    ws2 = wb.create_sheet("部门×科目矩阵")
    dp = sorted(depts.values(), key=lambda x: -abs(x["diff"]))
    ws2["A1"] = "部门×科目矩阵：执行率（实际 ÷ 预算）"
    ws2["A1"].font = Font(bold=True, size=13)
    ws2["A2"] = (f"红：超支（>100%）　黄：超过 {cfg.rate * 100:.0f}% 且剩 {months_left} 个整月　"
                 "灰：有预算没花　橙字：无预算有支出")
    ws2["A2"].font = Font(size=9, color="808080")
    cols = ["部门"] + list(subjects) + ["合计"]
    head_row(ws2, 4, cols, [16] + [13] * len(subjects) + [12])
    ws2.freeze_panes = "B5"
    row0 = 5
    for i, y in enumerate(dp):
        r = row0 + i
        ws2.cell(r, 1, y["dept"]).font = Font(bold=True)
        for j, sub in enumerate(subjects, 2):
            x = annual.get((y["dept"], sub))
            c = ws2.cell(r, j)
            if x is None:
                c.value = "—"
                c.alignment = center
                continue
            if x["bb"] == 0:
                c.value = "无预算" if x["aa"] > 0 else "—"
                c.alignment = center
                if x["aa"] > 0:
                    c.fill = red
                continue
            c.value = x["exec"]
            c.number_format = "0.0%"
            c.alignment = center
            if x["exec"] > 1:
                c.fill = red
            elif x["exec"] > cfg.rate and months_left < cfg.months:
                c.fill = yellow
            elif x["aa"] == 0:
                c.fill = grey
        c = ws2.cell(r, len(cols), y["exec"])
        c.number_format = "0.0%"
        c.font = Font(bold=True)
        c.alignment = center
    rt = row0 + len(dp)
    ws2.cell(rt, 1, "合计").font = Font(bold=True)
    for j, sub in enumerate(subjects, 2):
        bb = sum(x["bb"] for x in annual.values() if x["subject"] == sub)
        aa = sum(x["aa"] for x in annual.values() if x["subject"] == sub)
        c = ws2.cell(rt, j, safe_rate(aa, bb))
        c.number_format = "0.0%"
        c.font = Font(bold=True)
        c.alignment = center
        c.fill = yellow if safe_rate(aa, bb) and safe_rate(aa, bb) > 1 else PatternFill()
    c = ws2.cell(rt, len(cols), texec)
    c.number_format = "0.0%"
    c.font = Font(bold=True)
    c.alignment = center

    r2 = rt + 2
    ws2.cell(r2, 1, "差异额矩阵：实际 − 预算（元）").font = Font(bold=True, size=12)
    head_row(ws2, r2 + 1, cols)
    for i, y in enumerate(dp):
        r = r2 + 2 + i
        ws2.cell(r, 1, y["dept"])
        for j, sub in enumerate(subjects, 2):
            x = annual.get((y["dept"], sub))
            c = ws2.cell(r, j, None if x is None else x["diff"])
            if x is not None:
                c.number_format = "#,##0;[Red]-#,##0"
                if x["diff"] > 0:
                    c.fill = red
        c = ws2.cell(r, len(cols), y["diff"])
        c.number_format = "#,##0;[Red]-#,##0"
        c.font = Font(bold=True)
    r3 = r2 + 2 + len(dp)
    ws2.cell(r3, 1, "合计").font = Font(bold=True)
    for j, sub in enumerate(subjects, 2):
        d = sum(x["diff"] for x in annual.values() if x["subject"] == sub)
        c = ws2.cell(r3, j, d)
        c.number_format = "#,##0;[Red]-#,##0"
        c.font = Font(bold=True)
    c = ws2.cell(r3, len(cols), tdiff)
    c.number_format = "#,##0;[Red]-#,##0"
    c.font = Font(bold=True)

    # 三、月度趋势
    ws3 = wb.create_sheet("月度趋势")
    ws3["A1"] = "月度趋势：按月汇总，带累计"
    ws3["A1"].font = Font(bold=True, size=13)
    if not trend:
        ws3["A3"] = "表里没有月度期间（只有季度或年度），趋势图排不出来；把期间改成 2026-01 这样再跑。"
        ws3["A3"].font = Font(color="C00000")
    else:
        head = ["月份", "预算", "实际", "差异额", "差异率", "执行率", "累计预算", "累计实际",
                "累计差异额", "累计执行率"]
        head_row(ws3, 3, head, [11, 13, 13, 13, 9, 9, 14, 14, 14, 10])
        ws3.freeze_panes = "B4"
        for i, t in enumerate(trend, 4):
            vals = [t["key"], t["budget"], t["actual"], t["diff"], t["var"], t["exec"],
                    t["cum_b"], t["cum_a"], t["cum_diff"], t["cum_exec"]]
            for j, v in enumerate(vals, 1):
                c = ws3.cell(i, j, v)
                if j in (2, 3, 4, 7, 8, 9):
                    c.number_format = "#,##0;[Red]-#,##0"
                elif j in (5, 6, 10):
                    c.number_format = "0.0%"
            if t["exec"] is not None and t["exec"] > 1:
                ws3.cell(i, 6).fill = red
        rt = 4 + len(trend)
        ws3.cell(rt, 1, "合计").font = Font(bold=True)
        for j, v in ((2, tb), (3, ta), (4, tdiff), (6, texec)):
            c = ws3.cell(rt, j, v)
            c.font = Font(bold=True)
            c.number_format = "#,##0" if j in (2, 3, 4) else "0.0%"

    # 四、异常清单
    ws4 = wb.create_sheet("异常清单")
    ws4["A1"] = f"异常清单（金额门槛 {money(cfg.min_amount)} 元；按差异额从大到小）"
    ws4["A1"].font = Font(bold=True, size=13)
    head = ["序号", "部门", "科目", "预算", "实际", "差异额", "差异率", "执行率", "问题", "建议"]
    head_row(ws4, 3, head, [5, 14, 14, 13, 13, 13, 9, 9, 34, 40])
    ws4.freeze_panes = "D4"
    for i, x in enumerate(anoms, 1):
        r = 3 + i
        tip = "先查台账和付款记录，确认是不是多花或提前花"
        if x["bb"] == 0:
            tip = "补预算、走追加审批，或者把支出转到有预算的科目"
        elif x["exec"] is not None and x["exec"] > 1:
            tip = "超支：要么追加预算，要么压后面的支出，并说明原因"
        elif x["var"] is not None and x["var"] < 0:
            tip = "明显低于预算：确认是省下来了还是漏记支出"
        vals = [i, x["dept"], x["subject"], x["bb"], x["aa"], x["diff"], x["var"], x["exec"],
                "；".join(x["reasons"]), tip]
        for j, v in enumerate(vals, 1):
            c = ws4.cell(r, j, v)
            if j in (4, 5, 6):
                c.number_format = "#,##0;[Red]-#,##0"
            elif j in (7, 8):
                c.number_format = "0.0%"
            if j in (9, 10):
                c.alignment = Alignment(wrap_text=True, vertical="top")
        if x["diff"] > 0:
            ws4.cell(r, 6).fill = red
        else:
            ws4.cell(r, 6).fill = green
    if not anoms:
        ws4.cell(4, 1, "·")
        ws4.cell(4, 5, "没有达到门槛的异常项")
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
        sec.left_margin = sec.right_margin = Cm(2.2)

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

    def p(self, text="", size=11, font="宋体", bold=False, center=False, before=0, after=2,
          color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.38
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

    def save(self, out):
        self.d.save(str(out))


def write_docx(out, detail, annual, depts, warns, anoms, cfg, ref, months_left, src):
    d = Doc()
    tb = sum(x["bb"] for x in annual.values())
    ta = sum(x["aa"] for x in annual.values())
    tdiff = ta - tb
    texec = safe_rate(ta, tb)
    dp = sorted(depts.values(), key=lambda x: -abs(x["diff"]))
    over = [y for y in dp if y["exec"] is not None and y["exec"] > 1]

    d.p("预算执行差异说明", 20, "黑体", True, center=True, after=2)
    d.p(f"参考月 {ref[0]}-{ref[1]:02d}（{ref[2]}）　｜　剩余 {months_left} 个整月　｜　来源：{src}",
        9.5, color=(110, 110, 110), center=True, after=10)

    d.h("一、概览")
    d.p(f"本期预算 {money(tb)} 元，实际支出 {money(ta)} 元，差异 {money(tdiff)} 元"
        f"（{'超支' if tdiff > 0 else '结余' if tdiff < 0 else '持平'}），整体执行率 {pct(texec)}。", after=3)
    d.p(f"覆盖 {len(depts)} 个部门、{len(annual)} 个部门×科目组合、{len(detail)} 行明细；"
        f"超支预警 {len(warns)} 项，异常项 {len(anoms)} 项。", after=3)
    if over:
        names = "、".join(y["dept"] for y in over[:5])
        d.p(f"整体超支的部门 {len(over)} 个：{names}{'等' if len(over) > 5 else ''}。", after=3)
    d.p(f"预警口径：执行率 > {cfg.rate * 100:.0f}% 且剩余月份 < {cfg.months}，或差异率 > "
        f"{cfg.var * 100:.0f}%；异常项要求差异额绝对值 ≥ {money(cfg.min_amount)} 元。", after=3)

    d.h("二、重点部门")
    rows = []
    for y in dp[:10]:
        rows.append([y["dept"], money(y["bb"]), money(y["aa"]), money(y["diff"]),
                     pct(y["var"]), pct(y["exec"]),
                     "超支" if y["exec"] is not None and y["exec"] > 1 else "正常"])
    d.table(["部门", "预算", "实际", "差异额", "差异率", "执行率", "判定"], rows,
            [3.0, 2.7, 2.7, 2.6, 2.0, 2.0, 1.6])
    d.hint("按差异额绝对值排序，前 10 个部门；完整的部门×科目明细见 Excel 的矩阵页。")

    d.h("三、异常科目")
    if anoms:
        rows = []
        for x in anoms[:12]:
            rows.append([x["dept"], x["subject"], money(x["bb"]), money(x["aa"]),
                         money(x["diff"]), pct(x["var"]), pct(x["exec"]), "；".join(x["reasons"])])
        d.table(["部门", "科目", "预算", "实际", "差异额", "差异率", "执行率", "问题"], rows,
                [2.6, 2.6, 2.2, 2.2, 2.2, 1.6, 1.6, 1.6])
        d.hint(f"共 {len(anoms)} 项，这里列前 12 项；全部在 Excel 的「异常清单」页和 异常清单.md。")
    else:
        d.p("没有达到门槛的异常项：各部门各科目都在预算内，差异也不大。")

    if warns:
        d.h("四、超支预警")
        rows = []
        for x in warns[:12]:
            rows.append([x["dept"], x["subject"], pct(x["exec"]), money(x["diff"]),
                         "；".join(x["reasons"])])
        d.table(["部门", "科目", "执行率", "已超/超支", "原因"], rows, [3.0, 3.0, 2.2, 2.8, 5.6])
    else:
        d.h("四、超支预警")
        d.p("没有触发预警的项。")

    d.h("五、建议")
    acts = []
    if anoms:
        top = anoms[0]
        acts.append(f"先查差异最大的 {top['dept']}／{top['subject']}：差异 {money(top['diff'])} 元，"
                    f"{'；'.join(top['reasons'])}。核对付款记录和合同，确认真实原因。")
    if over:
        acts.append(f"{len(over)} 个部门整体超支：" + "、".join(
            f"{y['dept']}（{pct(y['exec'])}）" for y in over[:5]) +
            "。按部门找负责人要超支说明，下个月起压支出或走预算追加。")
    if warns:
        acts.append(f"{len(warns)} 项触发超支预警：预算快用完的，先冻结非必要支出；"
                    "确实不够的走追加审批，别到年底再解释。")
    zero = [d for d in detail if d["tag"] == "未执行"]
    if zero:
        acts.append(f"{len(zero)} 个部门×科目×期间有预算没支出：确认是计划延后还是漏记，"
                    "漏记的补上，计划取消的调整预算。")
    if not acts:
        acts.append("本期没有明显差异：保持现有预算控制节奏，下期继续按部门×科目看执行率。")
    acts.append("把这张说明连同 Excel 一起发给部门负责人，让他们在异常项后面写原因，"
                "财务汇总后再决定追加还是压减。")
    for i, t in enumerate(acts, 1):
        d.p(f"{i}. {t}", 11, after=3)

    d.h("六、口径和没算的")
    for t in [
        f"参考月 {ref[0]}-{ref[1]:02d}（{ref[2]}），剩余 {months_left} 个整月；"
        "剩余月份 = 12 − 参考月，只用来判断「预算快用完了」。",
        "执行率 = 实际 ÷ 预算；差异额 = 实际 − 预算（正数是超支）；差异率 = 差异额 ÷ 预算。",
        "预算为 0 的项算不出执行率和差异率，单独标「无预算」；它的实际金额照样计入整体实际合计，"
        "所以整体执行率的分母只算有预算的项，分子是全部实际支出。",
        "部门×科目矩阵用全年合计：把表里所有期间的预算和实际分别加总；表里混了月度和季度期间时，"
        "合计可能重复，check 会提示。",
        "月度趋势只统计月度期间的行；只有季度或年度期间时趋势页会空着。",
        "没有做的：含税/不含税换算、跨年结转、预算调整审批流、摊销和预提；这些按公司财务制度单独处理。",
    ]:
        d.p("· " + t)
    d.p()
    d.hint(DISCLAIM)
    d.save(out)


def write_md(out, anoms, warns, cfg, ref, months_left, src):
    lines = [f"# 预算执行异常清单", "",
             f"来源：{src}　｜　参考月 {ref[0]}-{ref[1]:02d}（{ref[2]}），剩余 {months_left} 个整月",
             "",
             f"口径：执行率 = 实际 ÷ 预算；差异额 = 实际 − 预算；差异率 = 差异额 ÷ 预算。"
             f"预警线：执行率 > {cfg.rate * 100:.0f}% 且剩余月份 < {cfg.months}，或差异率 > "
             f"{cfg.var * 100:.0f}%；异常项金额门槛 {money(cfg.min_amount)} 元。", ""]
    lines += ["## 一、差异异常（按差异额从大到小）", ""]
    if anoms:
        lines += ["| # | 部门 | 科目 | 预算 | 实际 | 差异额 | 差异率 | 执行率 | 问题 |",
                  "|---|---|---|---:|---:|---:|---:|---:|---|"]
        for i, x in enumerate(anoms, 1):
            lines.append(f"| {i} | {x['dept']} | {x['subject']} | {money(x['bb'])} | "
                         f"{money(x['aa'])} | {money(x['diff'])} | {pct(x['var'])} | "
                         f"{pct(x['exec'])} | {'；'.join(x['reasons'])} |")
    else:
        lines.append("没有达到门槛的异常项。")
    lines += ["", "## 二、超支预警", ""]
    if warns:
        lines += ["| # | 部门 | 科目 | 执行率 | 差异额 | 原因 |", "|---|---|---|---:|---:|---|"]
        for i, x in enumerate(warns, 1):
            lines.append(f"| {i} | {x['dept']} | {x['subject']} | {pct(x['exec'])} | "
                         f"{money(x['diff'])} | {'；'.join(x['reasons'])} |")
    else:
        lines.append("没有触发预警的项。")
    lines += ["", "## 三、怎么用", "",
              "1. 每条异常先找部门负责人确认原因：多花、提前花、科目记错，三种处理不一样。",
              "2. 超支的：要么预算追加，要么压后面月份的支出，别等年底一次性调账。",
              "3. 无预算支出的：先补预算或转科目，再报销；财务把这条件拦在报销环节。",
              "4. 差异为负且金额大的：确认是省下来了还是漏记了支出，漏记的下期要补进来。",
              "", "## 四、口径", "",
              "只按两张表里的金额算，不改数；含税/不含税、分摊、跨年结转以公司财务制度为准。",
              ""]
    out.write_text("\n".join(lines), encoding="utf-8")


# ---------- 命令 ----------

def default_period_of(year):
    return {"kind": "all", "key": "ALL", "label": "全期", "year": year, "month": 12,
            "sort": (year, -1, 0)}


def load(a):
    bf = hk.need_file(a.budget, ".xlsx", ".xlsm", ".csv", ".xls")
    af = hk.need_file(a.actual, ".xlsx", ".xlsm", ".csv", ".xls")
    brows, bsheet = read_book(bf, getattr(a, "sheet_budget", None), ("dept", "subject", "budget"))
    arows, asheet = read_book(af, getattr(a, "sheet_actual", None), ("dept", "subject", "actual"))
    hb, cb = find_header(brows, ("dept", "subject", "budget"))
    ha, ca = find_header(arows, ("dept", "subject", "actual"))
    if hb is None or "budget" not in cb:
        raise hk.UserError("预算表里没认出「预算金额」列：表头写 预算金额 / 预算数 / 预算，"
                           "表头放在前几行，别合并单元格")
    if ha is None or "actual" not in ca:
        raise hk.UserError("实际支出表里没认出「实际金额」列：表头写 实际金额 / 实际支出 / 实际数")
    for name, cols in (("预算表", cb), ("实际支出表", ca)):
        if "dept" not in cols:
            raise hk.UserError(f"{name}里没认出「部门」列：表头写 部门 / 所属部门 / 成本中心")
        if "subject" not in cols:
            raise hk.UserError(f"{name}里没认出「科目」列：表头写 科目 / 预算科目 / 费用科目")

    year = date.today().year
    if "period" in cb:
        for i in range(hb + 1, len(brows)):
            row = brows[i] or []
            j = cb["period"]
            p = parse_period(row[j] if j < len(row) else None)
            if p:
                year = p["year"]
                break
    dp = default_period_of(year)

    def units_of(cols, hrow, rows):
        head = rows[hrow] if hrow is not None and hrow < len(rows) else []
        u = {}
        for k in ("budget", "actual"):
            if k in cols and cols[k] < len(head):
                u[k] = unit_of(head[cols[k]])
        return u

    bud = parse_rows(brows, hb, cb, units_of(cb, hb, brows), dp)
    act = parse_rows(arows, ha, ca, units_of(ca, ha, arows), dp)
    if not bud and not act:
        raise hk.UserError("两张表都是空的：检查表头下面有没有数据")
    return {"bf": bf, "af": af, "bsheet": bsheet, "asheet": asheet, "cb": cb, "ca": ca,
            "bud": bud, "act": act, "year": year}


def make_cfg(a):
    if a.exec_rate <= 0 or a.var_rate <= 0 or a.months < 0 or a.min_amount < 0:
        raise hk.UserError("阈值要填正数：--exec-rate 90 --var-rate 20 --months 3 --min-amount 10000")
    return Cfg(a.exec_rate, a.var_rate, a.months, a.min_amount)


def cmd_report(a):
    d = load(a)
    cfg = make_cfg(a)
    bud, act = d["bud"], d["act"]
    periods = [r["period"] for r in bud + act if r["period"]["kind"] != "all"]
    ry, rm, why = ref_month(a, periods)
    months_left = max(0, min(12, 12 - rm))
    ref = (ry, rm, why)

    detail, annual, depts, trend = build(bud, act)
    warns = warnings(annual, cfg, months_left)
    anoms = anomalies(annual, cfg)
    prob = validate(bud, act, d["cb"], d["ca"], d["bf"], d["af"])

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "预算执行差异.xlsx")
    doc = hk.new_path(out_dir / "差异说明.docx")
    md = hk.new_path(out_dir / "异常清单.md")

    subjects = sorted({x["subject"] for x in annual.values()})
    meta = [f"数据来源：{d['bf'].name}（工作表「{d['bsheet']}」）、"
            f"{d['af'].name}（工作表「{d['asheet']}」）；表改过之后要重新跑。"]
    write_xlsx(xls, detail, annual, depts, trend, warns, anoms, cfg, ref, months_left, meta,
               subjects)
    write_docx(doc, detail, annual, depts, warns, anoms, cfg, ref, months_left,
               f"{d['bf'].name} + {d['af'].name}")
    write_md(md, anoms, warns, cfg, ref, months_left, f"{d['bf'].name} + {d['af'].name}")

    tb = sum(x["bb"] for x in annual.values())
    ta = sum(x["aa"] for x in annual.values())
    texec = safe_rate(ta, tb)
    bad = [p for p in prob if p[0] == "✘"]

    print(f"读表：{d['bf'].name}（工作表「{d['bsheet']}」）预算 {len(bud)} 行；"
          f"{d['af'].name}（工作表「{d['asheet']}」）实际 {len(act)} 行")
    print(f"认出列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in d["cb"])
          + "（预算表）；" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in d["ca"])
          + "（实际表）")
    print(f"参考月 {ref[0]}-{ref[1]:02d}（{ref[2]}）　剩余 {months_left} 个整月　"
          f"预警：执行率 > {cfg.rate * 100:.0f}% 且剩余 < {cfg.months} 个月，或差异率 > "
          f"{cfg.var * 100:.0f}%")
    print(f"\n一、整体：预算 {money(tb)}，实际 {money(ta)}，差异 {money(ta - tb)}，"
          f"执行率 {pct(texec)}")

    print("\n二、部门执行率（按差异额绝对值排序）")
    rows = []
    for y in sorted(depts.values(), key=lambda x: -abs(x["diff"]))[:10]:
        rows.append([y["dept"], money(y["bb"]), money(y["aa"]), money(y["diff"]),
                     pct(y["var"]), pct(y["exec"])])
    if rows:
        print_table(["部门", "预算", "实际", "差异额", "差异率", "执行率"], rows)

    print(f"\n三、超支预警：{len(warns)} 项")
    for x in warns[:8]:
        print(f"  【{x['dept']}／{x['subject']}】{'；'.join(x['reasons'])}")
    if len(warns) > 8:
        print(f"  （还有 {len(warns) - 8} 项，见异常清单）")

    print(f"\n四、异常项（差异额绝对值 ≥ {money(cfg.min_amount)} 元）：{len(anoms)} 项")
    rows = [[x["dept"], x["subject"], money(x["bb"]), money(x["aa"]), money(x["diff"]),
             pct(x["var"]), pct(x["exec"])] for x in anoms[:8]]
    if rows:
        print_table(["部门", "科目", "预算", "实际", "差异额", "差异率", "执行率"], rows)
    else:
        print("  没有达到门槛的异常项。")
    if len(anoms) > 8:
        print(f"  （还有 {len(anoms) - 8} 项，见异常清单）")

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条"
          + ("（先跑 check 看怎么改）" if bad else ""))
    print("\n已生成：")
    print(f"  {xls}")
    print("    4 张表：总表（一行一个部门×科目×期间）、部门×科目矩阵（执行率 + 差异额，着色）、"
          "月度趋势（带累计）、异常清单")
    print(f"  {doc}")
    print("    六个部分：概览、重点部门、异常科目、超支预警、建议、口径")
    print(f"  {md}")
    print("    差异异常、超支预警两张表，可以直接发给部门负责人")
    if not trend:
        print("\n注意：表里没有月度期间，趋势页空着；要月度趋势请把期间写成 2026-01 这样。")
    return 0


def cmd_check(a):
    d = load(a)
    bud, act = d["bud"], d["act"]
    prob = validate(bud, act, d["cb"], d["ca"], d["bf"], d["af"])
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]

    print(f"预算数据检查：{d['bf'].name}（{len(bud)} 行）+ {d['af'].name}（{len(act)} 行）")
    print("认出列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in d["cb"])
          + "（预算表）；" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in d["ca"])
          + "（实际表）\n")

    def dump(items, tag, head):
        if not items:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items)}）")
        for i, (lv, where, what, fix) in enumerate(items, 1):
            print(f"  {i}. {where}　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话差异和矩阵都不可信")
    print()
    dump(warn, "⚠", "留意：数据缺口和口径问题")
    print(f"\n合计：✘ {len(bad)} 条，⚠ {len(warn)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 report；不然执行率和差异额都会算歪。")
    else:
        print("✘ 没有；可以跑 report 出差异分析 Excel、说明 Word 和异常清单。")
    return 0


# ---------- 示例 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    year = date.today().year
    months = list(range(1, 11))
    depts = [("综合管理部", 9000, 1.00), ("财务部", 7000, 0.92), ("销售部", 11000, 1.35),
             ("研发部", 12000, 1.55), ("生产部", 10000, 1.15), ("市场部", 8000, 1.20)]
    subjects = [("办公费", 1.0, 1.00), ("差旅费", 3.0, 1.05), ("业务招待费", 1.2, 0.95),
                ("设备折旧", 4.0, 1.02), ("人员培训费", 0.8, 0.85), ("咨询服务费", 2.0, 1.10)]

    brows, arows = [], []
    for di, (dept, base, df) in enumerate(depts):
        for si, (sub, ratio, sf) in enumerate(subjects):
            monthly = int(round(base * ratio * df / 1000.0)) * 1000
            for m in months:
                budget = monthly
                if dept == "市场部" and sub == "业务招待费":
                    # 预算为 0、却有支出：3 个月各花 6000
                    if m in (3, 6, 9):
                        brows.append([dept, sub, f"{year}-{m:02d}", 0])
                        arows.append([dept, sub, f"{year}-{m:02d}", 6000])
                    continue
                f = 1.0 + 0.26 * math.sin(di * 1.7 + si * 0.9 + m * 0.35) \
                    + 0.12 * math.cos(m * 0.8 + si)
                f *= sf
                if dept == "研发部" and sub == "设备折旧":
                    f *= 1.35
                if dept == "销售部" and sub == "差旅费":
                    f *= 0.55
                if dept == "综合管理部" and sub == "办公费":
                    f *= 1.22
                actual = int(round(budget * f / 100.0)) * 100
                if dept == "生产部" and sub == "咨询服务费":
                    actual = 0
                if budget:
                    brows.append([dept, sub, f"{year}-{m:02d}", budget])
                arows.append([dept, sub, f"{year}-{m:02d}", actual])

    # 故意留的问题
    brows.append(["综合管理部", "办公费", f"{year}-03", 9000])       # 同部门科目期间重复
    brows.append(["财务部", "", f"{year}-07", 5000])                # 科目空着
    arows.append(["财务部", "办公费", f"{year}-05", -2000])          # 负数（退款）
    arows.append(["综合管理部", "会议费", f"{year}-08", 3200])       # 预算表里没有

    out_dir = Path(a.out).expanduser() if getattr(a, "out", None) else Path.cwd()
    if out_dir.suffix.lower() == ".xlsx":
        out_dir = out_dir.parent
    bp = hk.new_path(out_dir / "预算表.xlsx")
    ap = hk.new_path(out_dir / "实际支出表.xlsx")

    for path, head, rows, title in (
            (bp, ["部门", "科目", "期间", "预算金额（元）"], brows,
             "示例预算表（部门、科目、期间、金额都是编的，只用来试 check / report）"),
            (ap, ["部门", "科目", "期间", "实际金额（元）"], arows,
             "示例实际支出表（和预算表配套；故意留了负数和无预算支出）")):
        wb = Workbook()
        ws = wb.active
        ws.title = "预算" if path == bp else "实际"
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=12)
        for j, h in enumerate(head, 1):
            c = ws.cell(2, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor=HEAD_FILL)
            c.alignment = Alignment(horizontal="center")
        for i, row in enumerate(rows, 3):
            for j, v in enumerate(row, 1):
                c = ws.cell(i, j, v)
                if j == 4:
                    c.number_format = "#,##0"
        for j, w in enumerate([14, 14, 11, 15], 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A3"
        wb.save(str(path))

    print(f"已存：{bp}（{len(brows)} 行）")
    print(f"      {ap}（{len(arows)} 行）")
    print(f"数据是 {year} 年 1–10 月的，6 个部门 × 6 个科目，故意留了 4 处问题：")
    print("  1. 综合管理部／办公费／3 月：预算表里重复两行")
    print("  2. 财务部／7 月：科目空着")
    print("  3. 财务部／办公费／5 月：实际金额 -2000（退款写成负数）")
    print("  4. 综合管理部／会议费：实际有支出，预算表里没有这个科目")
    print(f"\n另外：研发部设备折旧超支、市场部业务招待费预算为 0 却有支出、"
          f"生产部咨询服务费没花，都是用来试预警和异常项的。")
    print(f"\n接着跑：check 预算表.xlsx 实际支出表.xlsx")
    print(f"        report 预算表.xlsx 实际支出表.xlsx --asof {year}-10")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读预算表和实际支出表、能写差异分析 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写差异说明 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="bv.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("report", help="出差异分析 Excel、说明 Word 和异常清单 Markdown")
    c.add_argument("budget", help="预算表")
    c.add_argument("actual", help="实际支出表")
    c.add_argument("--sheet-budget", help="预算表里用哪张工作表")
    c.add_argument("--sheet-actual", help="实际支出表里用哪张工作表")
    c.add_argument("--asof", help="参考月，写 2026-10；默认取今天，但不超过数据里最后一个月")
    c.add_argument("--exec-rate", type=float, default=DFL_RATE, help="执行率预警线（%%，默认 90）")
    c.add_argument("--var-rate", type=float, default=DFL_VAR, help="差异率预警/异常线（%%，默认 20）")
    c.add_argument("--months", type=int, default=DFL_MONTHS, help="剩余月份少于几才算快用完（默认 3）")
    c.add_argument("--min-amount", type=float, default=DFL_MIN, help="异常项金额门槛（元，默认 10000）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查两张表：科目空、金额非数字或负数、预算为 0、重复行")
    c.add_argument("budget")
    c.add_argument("actual")
    c.add_argument("--sheet-budget")
    c.add_argument("--sheet-actual")
    c = s.add_parser("sample", help="造示例预算表和实际支出表，故意留 4 处问题")
    c.add_argument("--out", help="存到哪个目录")
    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
