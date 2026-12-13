"""质量成本（PAF）：读质量成本明细（期间、产品线/部门、类别、科目、金额）和可选的销售额表，
按预防/鉴定/内部失败/外部失败四类汇总，算质量成本总额、占销售额比、各类占比、COPQ 占比，
做月度趋势和环比，标出环比或同比涨超阈值的科目，出《质量成本表.xlsx》和《改善建议.md》。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import random
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("质量成本按 PAF 四类算：预防、鉴定、内部失败、外部失败。质量成本占销售额比 = 质量成本总额 ÷ 同期销售额；"
            "COPQ（不良质量成本）= 内部失败 + 外部失败。销售额表可以不填，不填就只算结构、不算占销售额比。"
            "增长异常是按科目比出来的提醒，不等于这笔钱花错了。")

HEAD_FILL = "DCE6F1"
WARN_FILL = "FFF2CC"
BAD_FILL = "F8CBAD"
OK_FILL = "E2EFDA"
GREY_FILL = "F2F2F2"

PCT = "0.0%"
MONEY = "#,##0.00"
MONEY0 = "#,##0"

WEEK = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")
EXCLUDE = ("合计", "小计", "总计", "汇总", "平均")
FW = str.maketrans("０１２３４５６７８９．／－：　，", "0123456789./-: ,")
EXCEL_EPOCH = datetime(1899, 12, 30)
SERIAL_MIN, SERIAL_MAX = 20000, 80000

CATS = ("预防", "鉴定", "内部失败", "外部失败")
CAT_KEYS = [
    ("预防", ("预防", "prevention")),
    ("鉴定", ("鉴定", "评估", "检验", "检测", "试验", "appraisal", "detection")),
    ("内部失败", ("内部失败", "内部损失", "内部故障", "内部不良", "internal failure")),
    ("外部失败", ("外部失败", "外部损失", "外部故障", "外部不良", "external failure")),
]
CAT_DESC = {
    "预防": "预防不良发生：培训、体系审核、供应商评估、预防性维护",
    "鉴定": "发现不良：进料/过程/成品检验、试验、检测设备校准",
    "内部失败": "交付前发现不良：废品、返工、返修、停工损失",
    "外部失败": "交付后发现不良：客诉、退货、售后、运输损坏、索赔、罚款",
}

FIELD_CN = {"period": "期间", "org": "产品线/部门", "cat": "类别", "account": "科目",
            "amount": "金额", "remark": "备注"}
ALIASES = {
    "period": ("期间", "月份", "年月", "会计期间", "统计期间", "日期"),
    "org": ("产品线/部门", "产品线", "部门", "事业部", "成本中心", "组织", "公司", "车间", "工厂"),
    "cat": ("质量成本类别", "类别", "成本类别", "paf类别", "质量成本分类", "分类"),
    "account": ("科目名称", "成本科目", "明细科目", "质量成本科目", "费用项目", "科目", "项目"),
    "amount": ("金额", "金额（元）", "成本金额", "发生额", "费用金额", "费用", "支出"),
    "remark": ("备注", "说明", "注释", "原因"),
}
FIELD_ORDER = ["period", "org", "cat", "account", "amount", "remark"]
NEED = {
    "period": "「期间」列（表头写 期间 / 月份 / 年月）",
    "cat": "「类别」列（表头写 类别 / 质量成本类别，值是 预防/鉴定/内部失败/外部失败）",
    "account": "「科目」列（表头写 科目 / 科目名称 / 成本科目）",
    "amount": "「金额」列（表头写 金额 / 成本金额 / 发生额）",
}

SALES_ALIASES = {
    "period": ("期间", "月份", "年月", "会计期间", "统计期间", "日期"),
    "sales": ("销售额", "销售收入", "营业收入", "销售金额", "主营业务收入",
              "含税销售额", "不含税销售额", "收入"),
}

KINDS = [
    ("period", "✘", "期间认不出"),
    ("cat", "✘", "类别认不出"),
    ("num", "✘", "金额不是数字"),
    ("negative", "⚠", "金额是负数"),
    ("blank", "⚠", "科目或金额空着"),
    ("dup", "⚠", "同一期间同一科目重复行"),
]

ACCOUNT_HINT = {
    "预防": "看这笔投入是不是一次性项目（认证、培训、体系审核）；值不值，用后面几个月失败成本有没有降来验证",
    "鉴定": "看检验频次、抽检比例是不是上调了；来料和过程稳定后，鉴定成本应当能回调",
    "内部失败": "拆到工序、批次和产品：先查是不是来料、设备参数或作业标准的问题，返工报废要记到具体产品",
    "外部失败": "先处理客诉和退货、按批次追溯，再查出货检验的漏检点；同一问题重复发生要立项改",
}


# ---------- 通用小工具 ----------

def sval(v):
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def norm(s):
    t = str(s or "").replace("\n", "").replace("\r", "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t).lower().replace("*", "").replace("＊", "")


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
        return f"{int(v):,}" if abs(v) >= 10000 else str(int(v))
    return f"{v:,.{nd}f}"


def fmt_pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def fmt_money(x):
    return "—" if x is None else f"¥{x:,.2f}"


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def clip(s, n):
    s = str(s or "")
    return s if dw(s) <= n else s[:max(1, n - 1)] + "…"


def wd_cn(d):
    return WEEK[d.weekday()]


# ---------- 日期和数字 ----------

def parse_period(v):
    """统一成 2026-11。认 2026-11、2026/11、2026.11、2026年11月、202611、2026-11-03 和 Excel 日期。"""
    if v is None:
        return None
    if isinstance(v, datetime):
        return f"{v.year:04d}-{v.month:02d}"
    if isinstance(v, date):
        return f"{v.year:04d}-{v.month:02d}"
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        f = float(v)
        if SERIAL_MIN <= f <= SERIAL_MAX:
            d = (EXCEL_EPOCH + timedelta(days=f)).date()
            return f"{d.year:04d}-{d.month:02d}"
        s = str(int(f))
        if len(s) == 6 and 200001 <= int(s) <= 209912:
            y, mo = int(s[:4]), int(s[4:])
            return f"{y:04d}-{mo:02d}" if 1 <= mo <= 12 else None
        if len(s) == 8 and 20000101 <= int(s) <= 20991231:
            y, mo = int(s[:4]), int(s[4:6])
            return f"{y:04d}-{mo:02d}" if 1 <= mo <= 12 else None
        return None
    s = str(v).strip().translate(FW).strip()
    if not s:
        return None
    s = s.split("T")[0].split(" ")[0]
    m = re.fullmatch(r"(\d{4})[-/.年]?(\d{1,2})月?(?:[-/.日]\d{1,2}日?)?", s)
    if not m:
        return None
    y, mo = int(m.group(1)), int(m.group(2))
    if not (2000 <= y <= 2099 and 1 <= mo <= 12):
        return None
    return f"{y:04d}-{mo:02d}"


def to_amount(v):
    if v is None:
        return None, True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        return float(v), True
    s = str(v).strip().translate(FW)
    if not s:
        return None, True
    s = re.sub(r"[¥￥元\s,]", "", s)
    s = re.sub(r"^(约|≈|~)", "", s)
    m = re.fullmatch(r"(-?\d+(?:\.\d+)?)(万|千)?", s)
    if not m:
        return None, False
    x = float(m.group(1))
    if m.group(2) == "万":
        x *= 10000
    elif m.group(2) == "千":
        x *= 1000
    return x, True


def parse_month(text):
    mk = parse_period(str(text).strip().translate(FW))
    if not mk:
        raise hk.UserError("--month 要写成 2026-11 这样（年-月）")
    return mk


def prev_month(mk):
    y, mo = map(int, mk.split("-"))
    return f"{y - 1:04d}-12" if mo == 1 else f"{y:04d}-{mo - 1:02d}"


def prev_year(mk):
    y, mo = map(int, mk.split("-"))
    return f"{y - 1:04d}-{mo:02d}"


def norm_cat(s):
    t = norm(s)
    if not t:
        return None
    for cat, keys in CAT_KEYS:
        for k in keys:
            k = norm(k)
            if t == k or t.startswith(k) or k in t:
                return cat
    return None


# ---------- 读表 ----------

def read_sheets(f):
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
        return [(f.name, [list(r) for r in csv.reader(io.StringIO(text))])]

    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx、.xlsm、.csv")
    out = [(nm, [list(r) for r in wb[nm].iter_rows(values_only=True)]) for nm in wb.sheetnames]
    wb.close()
    return out


def match_headers(cells, aliases, order):
    found, used = {}, set()
    for j, raw in enumerate(cells):
        h = norm(raw)
        if not h:
            continue
        best, best_score, best_len = None, 0, 0
        for field in order:
            for a in aliases.get(field, ()):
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


def detect_cost(rows):
    best = None
    for i, r in enumerate(rows[:15]):
        cols = match_headers(r, ALIASES, FIELD_ORDER)
        if len(cols) < 4 or not {"period", "cat", "amount"} <= set(cols):
            continue
        score = len(cols) + (3 if "amount" in cols else 0) + (2 if "cat" in cols else 0) \
            + (2 if "account" in cols else 0)
        if best is None or score > best[0]:
            best = (score, cols, i)
    return (best[2], best[1]) if best else None


def detect_sales(rows):
    best = None
    for i, r in enumerate(rows[:15]):
        cols = match_headers(r, SALES_ALIASES, ["period", "sales"])
        if {"period", "sales"} <= set(cols):
            score = len(cols) + (2 if "sales" in cols else 0)
            if best is None or score > best[0]:
                best = (score, cols, i)
    return (best[2], best[1]) if best else None


def no_header_msg(name):
    return (f"{name} 里没认出表头。表头放前几行、别合并单元格，至少要写「期间」「类别」「科目」「金额」；"
            f"类别写 预防 / 鉴定 / 内部失败 / 外部失败 四种；没有示例表可以先跑 sample 造一份。")


def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


def parse_records(rows, hrow, cols):
    recs = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        if any(t in sval(cell(r, cols[k])) for t in EXCLUDE
               for k in ("account", "cat") if k in cols):
            continue
        raw_period = cell(r, cols.get("period"))
        raw_amount = cell(r, cols.get("amount"))
        amount, ok_amount = to_amount(raw_amount)
        rec = {
            "row": i + 1,
            "period": parse_period(raw_period),
            "raw_period": raw_period,
            "org": sval(cell(r, cols.get("org"))),
            "cat_raw": sval(cell(r, cols.get("cat"))),
            "cat": norm_cat(cell(r, cols.get("cat"))),
            "account": sval(cell(r, cols.get("account"))),
            "amount": amount,
            "amount_ok": ok_amount,
            "raw_amount": raw_amount,
            "remark": sval(cell(r, cols.get("remark"))),
        }
        recs.append(rec)
    return recs


def parse_sales(rows, hrow, cols):
    out = {}
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        mk = parse_period(cell(r, cols.get("period")))
        if not mk:
            continue
        v, ok = to_amount(cell(r, cols.get("sales")))
        if not ok or v is None:
            continue
        out[mk] = out.get(mk, 0.0) + v
    return out


# ---------- 检查 ----------

def audit(recs):
    issues = []

    def add(kind, row, period, org, account, text, fix):
        issues.append({"kind": kind, "row": row, "period": period, "org": org,
                       "account": account, "text": text, "fix": fix})

    for r in recs:
        if r["period"] is None:
            if sval(r["raw_period"]).strip() == "":
                add("period", r["row"], None, r["org"], r["account"], "期间空着",
                    "填上月份，写成 2026-11（或 Excel 日期，按月份归集）")
            else:
                add("period", r["row"], None, r["org"], r["account"],
                    f"期间写的是「{clip(sval(r['raw_period']), 14)}」，认不出",
                    "改成 2026-11 或 2026年11月；只写「11月」没有年份，认不出")
        if r["cat"] is None:
            add("cat", r["row"], r["period"], r["org"], r["account"],
                f"类别写的是「{clip(r['cat_raw'] or '（空）', 14)}」，认不出",
                "改成 预防 / 鉴定 / 内部失败 / 外部失败 四种之一；返工、报废、检验这些是科目，不是类别")
        if not r["amount_ok"]:
            add("num", r["row"], r["period"], r["org"], r["account"],
                f"金额写的是「{clip(sval(r['raw_amount']), 12)}」，不是数字",
                "改成数字（元），千分位逗号可以留；负数只用于冲销")
        elif r["amount"] is not None and r["amount"] < 0:
            add("negative", r["row"], r["period"], r["org"], r["account"],
                f"金额是 {num(r['amount'])}，负数",
                "是冲销或调整就在备注里写清原因；不是的话改成正数")
        if not r["account"]:
            add("blank", r["row"], r["period"], r["org"], "（空）", "科目空着",
                "补上科目名（如 质量培训、成品检验、客户索赔），按科目才能看增长")
        elif r["amount_ok"] and r["amount"] is None:
            add("blank", r["row"], r["period"], r["org"], r["account"], "金额空着",
                "补上这一笔的金额；确实为 0 就填 0")

    dup = {}
    for r in recs:
        if r["period"] is None or not r["account"]:
            continue
        dup.setdefault((r["period"], norm(r["org"]), norm(r["account"])), []).append(r)
    for (mk, _, _), rs in sorted(dup.items()):
        if len(rs) < 2:
            continue
        if any(x["amount"] is not None and x["amount"] < 0 for x in rs):
            continue          # 冲销/调整行和原行同科目是正常的，不判重复（负数单独标）
        rows = "、".join(str(r["row"]) for r in rs)
        where = f"（{rs[0]['org']}）" if rs[0]["org"] else ""
        add("dup", None, mk, rs[0]["org"], rs[0]["account"],
            f"{where}第 {rows} 行重复，合计 {num(sum(x['amount'] or 0 for x in rs))}",
            "同一期间同一科目应该是行：合并成一行；如果确实是两笔，按明细拆到不同科目或加备注区分")
    return issues


def kind_level(kind):
    return dict((k, lv) for k, lv, _ in KINDS).get(kind, "✘")


def kind_label(kind):
    return dict((k, s) for k, _, s in KINDS).get(kind, kind)


def issue_count(issues):
    return (sum(1 for i in issues if kind_level(i["kind"]) == "✘"),
            sum(1 for i in issues if kind_level(i["kind"]) == "⚠"))


def print_issues(issues, limit=8):
    for key, lv, label in KINDS:
        items = [i for i in issues if i["kind"] == key]
        if not items:
            continue
        print(f"\n{lv} {label}（{len(items)} 条）")
        for it in items[:limit]:
            where = f"第 {it['row']} 行｜" if it["row"] else ""
            when = f"{it['period']}｜" if it["period"] else ""
            who = "｜".join(x for x in (it["org"], it["account"]) if x)
            print(f"  · {where}{when}{who}：{it['text']}")
            print(f"      → {it['fix']}")
        if len(items) > limit:
            print(f"  …另有 {len(items) - limit} 条，改完这几条重跑一遍")


# ---------- 汇总 ----------

def cat_totals(recs):
    out = {c: 0.0 for c in CATS}
    for r in recs:
        if r["cat"] and r["amount"] is not None:
            out[r["cat"]] += r["amount"]
    return {k: round(v, 2) for k, v in out.items()}


def by_month_cat(recs):
    out = {}
    for r in recs:
        if r["period"] is None or r["cat"] is None or r["amount"] is None:
            continue
        e = out.setdefault(r["period"], {c: 0.0 for c in CATS})
        e[r["cat"]] += r["amount"]
    for e in out.values():
        for k in e:
            e[k] = round(e[k], 2)
    return out


def account_month(recs):
    """(期间, 科目) -> 金额；同科目跨产品线/部门合并。"""
    out = {}
    for r in recs:
        if r["period"] is None or not r["account"] or r["amount"] is None:
            continue
        k = (r["period"], r["account"])
        out[k] = round(out.get(k, 0.0) + r["amount"], 2)
    return out


def account_cat(recs, month):
    out = {}
    for r in recs:
        if r["period"] != month or not r["account"] or not r["cat"]:
            continue
        out.setdefault(r["account"], r["cat"])
    return out


def growth(cur, past):
    if past is None or past == 0:
        return None
    return cur / past - 1


def find_growth(recs, view, th, min_amount, months):
    am = account_month(recs)
    cats = account_cat(recs, view)
    has_prev = prev_month(view) in months
    has_yoy = prev_year(view) in months
    if not has_prev and not has_yoy:
        return []           # 表里连上一个月都没有，没法判增长，不硬标「新增」
    accounts = {a for (m, a) in am if m == view}
    out = []
    for acct in accounts:
        cur = am.get((view, acct), 0.0)
        if cur <= 0 or cur < min_amount:
            continue
        pm = am.get((prev_month(view), acct), 0.0)
        ym = am.get((prev_year(view), acct), 0.0)
        mom = growth(cur, pm)
        yoy = growth(cur, ym)
        hits = []
        if has_prev:
            if pm == 0:
                hits.append("环比新增")
            elif mom is not None and mom >= th:
                hits.append(f"环比 +{mom * 100:.0f}%")
        if has_yoy:
            if ym == 0:
                hits.append("同比新增")
            elif yoy is not None and yoy >= th:
                hits.append(f"同比 +{yoy * 100:.0f}%")
        if not hits:
            continue
        out.append({"account": acct, "cat": cats.get(acct, ""), "cur": cur,
                    "prev": pm if has_prev else None, "yoy": ym if has_yoy else None,
                    "mom": mom if (has_prev and pm) else None,
                    "yoy_g": yoy if (has_yoy and ym) else None, "hits": "；".join(hits)})
    return sorted(out, key=lambda x: (-x["cur"], x["account"]))


def build_context(src, recs, sales, month, th, min_amount):
    vals = [r for r in recs if r["period"] and r["cat"] and r["amount"] is not None]
    months = sorted({r["period"] for r in vals})
    if not months:
        raise hk.UserError(f"{src} 里没有能用的质量成本记录（期间、类别、金额都要认得出）。"
                           f"先跑 check 看哪几列写错了。")
    view = month or months[-1]
    if month and month not in months:
        raise hk.UserError("表里的月份是 " + "、".join(months) + f"，没有 {month}。换一个月，或者去掉 --month。")
    vvals = [r for r in vals if r["period"] == view]

    mc = by_month_cat(vals)
    cats = cat_totals(vvals)
    total = round(sum(cats.values()), 2)
    internal = cats["内部失败"]
    external = cats["外部失败"]
    copq = round(internal + external, 2)
    sales_view = sales.get(view)

    trend = []
    for mk in months:
        c = mc[mk]
        t = round(sum(c.values()), 2)
        cp = round(c["内部失败"] + c["外部失败"], 2)
        pm = mc.get(prev_month(mk))
        pm_t = round(sum(pm.values()), 2) if pm else None
        pm_c = round(pm["内部失败"] + pm["外部失败"], 2) if pm else None
        s = sales.get(mk)
        trend.append({"month": mk, "cats": c, "total": t, "copq": cp,
                      "sales": s, "ratio": (t / s) if s else None,
                      "copq_ratio": (cp / t) if t else None,
                      "copq_sales": (cp / s) if s else None,
                      "mom": growth(t, pm_t) if pm else None,
                      "copq_mom": growth(cp, pm_c) if pm else None})

    detail = {}
    for r in vvals:
        k = (r["org"], r["cat"], r["account"])
        e = detail.setdefault(k, {"org": r["org"], "cat": r["cat"], "account": r["account"],
                                  "amount": 0.0, "n": 0})
        e["amount"] = round(e["amount"] + r["amount"], 2)
        e["n"] += 1
    detail = sorted(detail.values(), key=lambda x: (CATS.index(x["cat"]), -x["amount"], x["account"]))

    return {
        "src": src, "recs": recs, "vals": vals, "months": months, "view": view,
        "vvals": vvals, "cats": cats, "total": total, "copq": copq,
        "sales": sales, "sales_view": sales_view,
        "ratio": (total / sales_view) if sales_view else None,
        "share": {c: (cats[c] / total if total else None) for c in CATS},
        "copq_share": (copq / total) if total else None,
        "copq_sales": (copq / sales_view) if sales_view else None,
        "trend": trend, "detail": detail,
        "growth": find_growth(vals, view, th, min_amount, months),
        "issues": audit(recs), "th": th, "min_amount": min_amount,
    }


def load(a, with_sales=True):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = read_sheets(f)
    best = None
    for nm, rows in sheets:
        if getattr(a, "sheet", None) and nm != a.sheet:
            continue
        hit = detect_cost(rows)
        if hit and (best is None or len(hit[1]) > len(best[2])):
            best = (nm, rows, hit[1], hit[0])
    if best is None:
        if getattr(a, "sheet", None):
            raise hk.UserError(f"{f.name} 里没有「{a.sheet}」这张表，或者这张表认不出列。")
        raise hk.UserError(no_header_msg(f.name))
    sheet, rows, cols, hrow = best[0], best[1], best[2], best[3]
    miss = [NEED[k] for k in ("period", "cat", "account", "amount") if k not in cols]
    if miss:
        raise hk.UserError("没认出 " + "；".join(miss) + "。表头放前几行、别合并单元格；"
                           "没有表可以先跑 sample 造一份示例。")
    recs = parse_records(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"{f.name} 里表头在第 {hrow + 1} 行，下面一条数据都没有。"
                           f"一行写一个期间、一个类别、一个科目、一笔金额；没有表先跑 sample 造一份。")

    sales, sales_src = {}, ""
    if with_sales:
        sf = None
        if getattr(a, "sales_file", None):
            sf = hk.need_file(a.sales_file, ".xlsx", ".xlsm", ".csv")
        if sf is not None:
            for nm, srows in read_sheets(sf):
                hit = detect_sales(srows)
                if hit:
                    sales = parse_sales(srows, hit[0], hit[1])
                    sales_src = f"{sf.name}（工作表「{nm}」）"
                    break
            if not sales_src:
                raise hk.UserError(f"{sf.name} 里没认出销售额表：要有「期间」和「销售额」两列。")
        else:
            for nm, srows in sheets:
                if nm == sheet:
                    continue
                hit = detect_sales(srows)
                if hit:
                    sales = parse_sales(srows, hit[0], hit[1])
                    sales_src = f"{f.name}（工作表「{nm}」）"
                    break
    return f, sheet, cols, recs, sales, sales_src


# ---------- Excel 小工具 ----------

def sheet_head(ws, head, widths, row=1):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True, size=10)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[row].height = 30


def title(ws, text, span=8, size=14):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=size)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.row_dimensions[1].height = 26


def put(ws, r, j, v, border, fmt=None, align=None, bold=False, fill=None):
    from openpyxl.styles import Alignment, Font, PatternFill
    c = ws.cell(r, j, v)
    if border is not None:
        c.border = border
    if fmt:
        c.number_format = fmt
    if align:
        c.alignment = Alignment(horizontal=align, vertical="center")
    if bold:
        c.font = Font(bold=True)
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    return c


def write_cost_xlsx(out, ctx):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.styles import Border, Side

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()
    view = ctx["view"]
    sales_txt = f"　销售额 {num(ctx['sales_view'])}" if ctx["sales_view"] else "　（没有销售额表，不算占比）"

    # --- 明细汇总 ---
    ws = wb.active
    ws.title = "明细汇总"
    title(ws, f"质量成本明细汇总（{view}）", 6)
    ws["A2"] = (f"来源：{ctx['src']}　质量成本总额 {num(ctx['total'])}"
                f"　COPQ {num(ctx['copq'])}（占 {fmt_pct(ctx['copq_share'])}）{sales_txt}")
    ws["A2"].font = Font(size=10, color="555555")
    head = ["产品线/部门", "类别", "科目", "金额（元）", "占质量成本比", "行数"]
    sheet_head(ws, head, [18, 12, 26, 14, 13, 7], row=4)
    r = 5
    for d in ctx["detail"]:
        vals = [d["org"] or "（未填）", d["cat"], d["account"], d["amount"],
                (d["amount"] / ctx["total"]) if ctx["total"] else None, d["n"]]
        fmts = [None, None, None, MONEY, PCT, None]
        for j, (v, fmt) in enumerate(zip(vals, fmts), 1):
            c = put(ws, r, j, "—" if v is None else v, border, fmt)
            if j == 4:
                c.alignment = Alignment(horizontal="right", vertical="center")
            if j == 5:
                c.alignment = Alignment(horizontal="right", vertical="center")
        r += 1
    vals = ["合计", "", "", ctx["total"], 1.0 if ctx["total"] else None, sum(d["n"] for d in ctx["detail"])]
    fmts = [None, None, None, MONEY, PCT, None]
    for j, (v, fmt) in enumerate(zip(vals, fmts), 1):
        c = put(ws, r, j, v, border, fmt, bold=True)
        c.fill = PatternFill("solid", fgColor=GREY_FILL)
        if j >= 4:
            c.alignment = Alignment(horizontal="right", vertical="center")
    ws.freeze_panes = "A5"

    # --- 四类占比 ---
    ws = wb.create_sheet("四类占比")
    title(ws, f"PAF 四类占比（{view}）", 5)
    ws["A2"] = "COPQ（不良质量成本）= 内部失败 + 外部失败"
    ws["A2"].font = Font(size=10, color="555555")
    head = ["类别", "金额（元）", "占质量成本比", "占销售额比", "说明"]
    sheet_head(ws, head, [16, 15, 14, 13, 46], row=4)
    r = 5
    for cat in CATS:
        amt = ctx["cats"][cat]
        vals = [cat, amt, ctx["share"][cat],
                (amt / ctx["sales_view"]) if ctx["sales_view"] else None, CAT_DESC[cat]]
        fmts = [None, MONEY, PCT, PCT, None]
        for j, (v, fmt) in enumerate(zip(vals, fmts), 1):
            c = put(ws, r, j, "—" if v is None else v, border, fmt)
            if j in (2, 3, 4):
                c.alignment = Alignment(horizontal="right", vertical="center")
        r += 1
    vals = ["合计", ctx["total"], 1.0 if ctx["total"] else None, ctx["ratio"], "质量成本总额"]
    fmts = [None, MONEY, PCT, PCT, None]
    for j, (v, fmt) in enumerate(zip(vals, fmts), 1):
        c = put(ws, r, j, v, border, fmt, bold=True)
        c.fill = PatternFill("solid", fgColor=GREY_FILL)
        if j in (2, 3, 4):
            c.alignment = Alignment(horizontal="right", vertical="center")
    r += 1
    vals = ["其中：COPQ", ctx["copq"], ctx["copq_share"], ctx["copq_sales"], "内部失败 + 外部失败"]
    fmts = [None, MONEY, PCT, PCT, None]
    for j, (v, fmt) in enumerate(zip(vals, fmts), 1):
        c = put(ws, r, j, "—" if v is None else v, border, fmt, bold=True)
        c.fill = PatternFill("solid", fgColor=WARN_FILL)
        if j in (2, 3, 4):
            c.alignment = Alignment(horizontal="right", vertical="center")
    ws.freeze_panes = "A5"

    # --- 趋势 ---
    ws = wb.create_sheet("趋势")
    title(ws, "月度趋势（四类金额、占销售额比、COPQ、环比）", 12)
    ws["A2"] = "环比比的是表里的上一个月；销售额没有的月份，占比留空"
    ws["A2"].font = Font(size=10, color="555555")
    head = ["期间", "预防", "鉴定", "内部失败", "外部失败", "质量成本合计", "销售额",
            "占销售额比", "COPQ", "COPQ 占比", "合计环比", "COPQ 环比"]
    sheet_head(ws, head, [9, 12, 12, 12, 12, 14, 14, 12, 12, 11, 11, 11], row=4)
    r = 5
    for t in ctx["trend"]:
        vals = [t["month"], t["cats"]["预防"], t["cats"]["鉴定"], t["cats"]["内部失败"],
                t["cats"]["外部失败"], t["total"], t["sales"], t["ratio"], t["copq"],
                t["copq_ratio"], t["mom"], t["copq_mom"]]
        fmts = [None, MONEY, MONEY, MONEY, MONEY, MONEY, MONEY, PCT, MONEY, PCT, PCT, PCT]
        for j, (v, fmt) in enumerate(zip(vals, fmts), 1):
            c = put(ws, r, j, "—" if v is None else v, border, fmt)
            if j >= 2:
                c.alignment = Alignment(horizontal="right", vertical="center")
        if t["month"] == ctx["view"]:
            for j in range(1, 13):
                ws.cell(r, j).fill = PatternFill("solid", fgColor=OK_FILL)
        r += 1
    ws.freeze_panes = "B5"

    # --- 异常清单 ---
    ws = wb.create_sheet("异常清单")
    title(ws, f"增长异常科目（{view}，阈值 {ctx['th'] * 100:.0f}%，本期金额 ≥ {num(ctx['min_amount'])}）", 9)
    ws["A2"] = "环比或同比涨幅超过阈值就列出来；「新增」表示上期或去年同期没有这个科目"
    ws["A2"].font = Font(size=10, color="555555")
    head = ["科目", "类别", "本期金额", "上期金额", "环比", "去年同期", "同比", "触发", "处理建议"]
    sheet_head(ws, head, [22, 12, 14, 14, 10, 14, 10, 22, 46], row=4)
    r = 5
    for g in ctx["growth"]:
        vals = [g["account"], g["cat"], g["cur"], g["prev"], g["mom"], g["yoy"], g["yoy_g"],
                g["hits"], ACCOUNT_HINT.get(g["cat"], "")]
        fmts = [None, None, MONEY, MONEY, PCT, MONEY, PCT, None, None]
        for j, (v, fmt) in enumerate(zip(vals, fmts), 1):
            c = put(ws, r, j, "—" if v is None else v, border, fmt)
            if j in (3, 4, 5, 6, 7):
                c.alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(r, 8).fill = PatternFill("solid", fgColor=WARN_FILL)
        r += 1
    if not ctx["growth"]:
        ws.cell(5, 1, "本期没有涨超阈值的科目。")
    ws.freeze_panes = "A5"
    wb.save(str(out))


# ---------- 改善建议 ----------

def suggestion_md(ctx):
    view = ctx["view"]
    cats, share, total, copq = ctx["cats"], ctx["share"], ctx["total"], ctx["copq"]
    lines = [f"# 质量成本改善建议（{view}）", "",
             f"- 来源：{ctx['src']}",
             f"- 质量成本总额：{fmt_money(total)}"
             + (f"，占销售额 {fmt_pct(ctx['ratio'])}（销售额 {fmt_money(ctx['sales_view'])}）"
                if ctx["sales_view"] else "（没有销售额表，占销售额比算不了）"),
             f"- COPQ（内部失败 + 外部失败）：{fmt_money(copq)}，占质量成本 {fmt_pct(ctx['copq_share'])}"
             + (f"，占销售额 {fmt_pct(ctx['copq_sales'])}" if ctx["copq_sales"] is not None else ""),
             f"- 增长异常：{len(ctx['growth'])} 个科目（环比或同比涨超 {ctx['th'] * 100:.0f}%，"
             f"本期金额 ≥ {num(ctx['min_amount'])}）",
             ""]

    lines += ["## 一、四类结构", "",
              "| 类别 | 金额 | 占质量成本 | " + ("占销售额 | " if ctx["sales_view"] else "") + "内容 |",
              "|---|---|---|" + ("---|" if ctx["sales_view"] else "") + "---|"]
    for cat in CATS:
        amt = cats[cat]
        row = f"| {cat} | {money(amt)} | {fmt_pct(share[cat])} | "
        if ctx["sales_view"]:
            row += f"{fmt_pct(amt / ctx['sales_view'])} | "
        row += f"{CAT_DESC[cat]} |"
        lines.append(row)
    row = f"| **合计** | {money(total)} | 100% | "
    if ctx["sales_view"]:
        row += f"{fmt_pct(ctx['ratio'])} | "
    row += "质量成本总额 |"
    lines.append(row)
    row = f"| **其中 COPQ** | {money(copq)} | {fmt_pct(ctx['copq_share'])} | "
    if ctx["sales_view"]:
        row += f"{fmt_pct(ctx['copq_sales'])} | "
    row += "内部失败 + 外部失败 |"
    lines.append(row)
    lines.append("")

    lines += ["## 二、增长异常科目", ""]
    if ctx["growth"]:
        lines += ["| 科目 | 类别 | 本期 | 上期 | 环比 | 去年同期 | 同比 | 触发 |",
                  "|---|---|---|---|---|---|---|---|"]
        for g in ctx["growth"]:
            lines.append(f"| {g['account']} | {g['cat']} | {money(g['cur'])} | {money(g['prev'])} | "
                         f"{fmt_pct(g['mom'])} | {money(g['yoy'])} | {fmt_pct(g['yoy_g'])} | {g['hits']} |")
        lines += ["", "逐个科目问三件事：这笔钱对应哪些批次/客户/工序？是一次性投入还是持续发生？"
                  "下个月能不能看到对应的失败成本下降？问不出答案的，先在台账里补明细再下结论。"]
    else:
        lines.append("本期没有环比或同比涨超阈值的科目。")
    lines.append("")

    # 改善方向
    bullets = []
    if ctx["copq_share"] is not None and ctx["copq_share"] >= 0.60:
        bullets.append(f"COPQ 占质量成本 {fmt_pct(ctx['copq_share'])}，失败成本为主：先削内部失败"
                       f"（占 {fmt_pct(share['内部失败'])}），再压外部失败（占 {fmt_pct(share['外部失败'])}）。"
                       "内部失败每降 1 个点，通常比多投检验更省钱。")
    if share["预防"] is not None and share["预防"] < 0.10:
        bullets.append(f"预防只占 {fmt_pct(share['预防'])}，偏低：把培训、供应商评估、体系审核、"
                       "预防性维护这些前置动作排进预算，别等出了不良再补。")
    if share["鉴定"] is not None and share["鉴定"] >= 0.35:
        bullets.append(f"鉴定占 {fmt_pct(share['鉴定'])}，偏高：核对检验频次和抽检比例是不是层层加码，"
                       "来料和过程稳定后应该能回调；检验本身不产生价值。")
    if share["内部失败"] is not None and share["内部失败"] >= 0.30:
        bullets.append(f"内部失败占 {fmt_pct(share['内部失败'])}：按工序和批次拆废品、返工、返修，"
                       "找出前三个高发点做专项改善。")
    if share["外部失败"] is not None and share["外部失败"] >= 0.15:
        bullets.append(f"外部失败占 {fmt_pct(share['外部失败'])}：先抓客诉和退货的批次追溯，"
                       "再看出货检验有没有漏检点；外部失败的单价通常是内部失败的好几倍。")
    if not bullets:
        bullets.append("四类结构没有明显失衡：保持预防投入，盯住增长异常的科目，按月复核。")
    if ctx["sales_view"] and ctx["ratio"] is not None:
        bullets.append(f"质量成本占销售额 {fmt_pct(ctx['ratio'])}。行业里常引用的参考位大约 2%–4%，"
                       "只作参照——和自家历史月份比、和同产品线比更有意义。")
    lines += ["## 三、改善方向", ""] + [f"{i}. {b}" for i, b in enumerate(bullets, 1)] + [""]

    actions = []
    for g in ctx["growth"][:5]:
        actions.append(f"- [ ] {g['account']}（{g['cat']}）：本期 {money(g['cur'])}，{g['hits']}，"
                       f"拆明细、找根因。{ACCOUNT_HINT.get(g['cat'], '')}")
    if share["预防"] is not None and share["预防"] < 0.10:
        actions.append("- [ ] 下个月给预防类留出预算：培训、供应商评估、体系审核至少各一项。")
    if share["内部失败"] is not None and share["内部失败"] >= 0.30:
        actions.append("- [ ] 把返工和废品按产品、批次、工序记细，月度出一次前三大不良。")
    if ctx["sales_view"]:
        actions.append("- [ ] 确认销售额口径（含税/不含税、是否含其他业务收入），和财务对一次。")
    actions.append("- [ ] 下个月用同一份表重跑，看 COPQ 占比和增长科目有没有回落。")
    lines += ["## 四、行动清单", ""] + actions + [""]

    lines += ["## 五、口径和没算的", "",
              "- 类别按 PAF 分：预防、鉴定、内部失败、外部失败；科目归到哪一类以表里的「类别」为准，脚本不猜。",
              "- 质量成本占销售额比 = 当期质量成本总额 ÷ 当期销售额；销售额按表里的合计算。",
              "- COPQ = 内部失败 + 外部失败；COPQ 占比的分母是质量成本总额。",
              "- 增长异常按科目比：同科目跨产品线/部门合并；上期或去年同期没有这个科目，标「新增」。",
              "- 没算：质量成本预算、部门分摊、人均质量成本、与同行的标杆对比（口径不同，比了容易误导）。",
              "- 金额是表里填的账面数；冲销、跨期调整以财务账面为准。",
              "", f"> {DISCLAIM}"]
    return "\n".join(lines) + "\n"


# ---------- 命令 ----------

def cmd_check(a):
    f, sheet, cols, recs, sales, sales_src = load(a)
    print(f"检查：{f.name}（工作表「{sheet}」，数据 {len(recs)} 行）")
    print("认出：" + "、".join(FIELD_CN[k] for k in FIELD_ORDER if k in cols))
    if "org" not in cols:
        print("提示：没有「产品线/部门」列，明细汇总里都归到「（未填）」。")
    vals = [r for r in recs if r["period"]]
    if vals:
        print(f"范围：{min(r['period'] for r in vals)} 至 {max(r['period'] for r in vals)}，"
              f"{len({r['period'] for r in vals})} 个月")
    if sales_src:
        print(f"销售额表：{sales_src}，{len(sales)} 个月")
    else:
        print("销售额表：没找到（没有也能出，只是不算占销售额比）。")
    issues = audit(recs)
    if not issues:
        print("\n没发现问题：期间、类别、金额都认得出，没有重复行，可以直接 report。")
    else:
        print_issues(issues)
    nbad, nwarn = issue_count(issues)
    print(f"\n汇总：{len(recs)} 行；✘ {nbad} 条，⚠ {nwarn} 条")
    if nbad:
        print("先改 ✘ 的，再跑一遍 check；类别认不出的行不会进四类汇总，改完再 report。")
    elif issues:
        print("只有提醒项，不影响出数；report 之前顺手改掉更干净。")
    return 0


def cmd_report(a):
    f, sheet, cols, recs, sales, sales_src = load(a)
    th = a.grow / 100.0
    if not 0 < a.grow <= 1000:
        raise hk.UserError("--grow 要写 0–1000 的百分数，例如 50")
    if a.min_amount < 0:
        raise hk.UserError("--min-amount 不能是负数")
    month = parse_month(a.month) if a.month else None
    ctx = build_context(f.name + f"（工作表「{sheet}」）", recs, sales, month, th, a.min_amount)

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(recs)} 行，{len(ctx['months'])} 个月")
    print("认出：" + "、".join(FIELD_CN[k] for k in FIELD_ORDER if k in cols))
    if sales_src:
        print(f"销售额：{sales_src}，{len(sales)} 个月"
              + ("" if ctx["sales_view"] else f"（{ctx['view']} 没有销售额，占销售额比留空）"))
    else:
        print("销售额：没有（只算结构和趋势，不算占销售额比）")

    rows = []
    for cat in CATS:
        rows.append([cat, num(ctx["cats"][cat]), fmt_pct(ctx["share"][cat])])
    rows.append(["合计", num(ctx["total"]), "100%"])
    rows.append(["其中 COPQ", num(ctx["copq"]), fmt_pct(ctx["copq_share"])])
    print(f"\n{ctx['view']} PAF 四类：")
    print_table(["类别", "金额", "占质量成本"], rows)
    if ctx["sales_view"]:
        print(f"占销售额 {fmt_pct(ctx['ratio'])}（销售额 {num(ctx['sales_view'])}）；"
              f"COPQ 占销售额 {fmt_pct(ctx['copq_sales'])}")

    trows = []
    for t in ctx["trend"]:
        trows.append([t["month"], num(t["total"]), fmt_pct(t["ratio"]),
                      fmt_pct(t["copq_ratio"]), fmt_pct(t["mom"])])
    print("\n趋势：")
    print_table(["期间", "质量成本", "占销售额", "COPQ 占比", "合计环比"], trows)

    print(f"\n增长异常：{len(ctx['growth'])} 个科目（涨超 {a.grow:.0f}%，本期 ≥ {num(a.min_amount)}）")
    for g in ctx["growth"][:6]:
        print(f"  · {g['account']}（{g['cat']}）：本期 {num(g['cur'])}，{g['hits']}")
    if len(ctx["growth"]) > 6:
        print(f"  …另有 {len(ctx['growth']) - 6} 个，见异常清单")
    nbad, nwarn = issue_count(ctx["issues"])
    if nbad or nwarn:
        print(f"数据问题：✘ {nbad} 条、⚠ {nwarn} 条（先跑 check 看怎么改，改完再出一遍）")

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(outdir / "质量成本表.xlsx")
    md = hk.new_path(outdir / "改善建议.md")
    write_cost_xlsx(xlsx, ctx)
    md.write_text(suggestion_md(ctx), encoding="utf-8")

    print("\n已生成：")
    print(f"  {xlsx}（明细汇总、四类占比、趋势、异常清单 四张表）")
    print(f"  {md}（四类结构、增长科目、改善方向、行动清单、口径）")
    print("\n下一步：把增长异常的前几个科目拆到批次和产品，核实是一次性投入还是真失控，再定改善项。")
    print("\n" + DISCLAIM)
    return 0


# ---------- 示例 ----------

ACCOUNTS = [
    ("预防", "质量培训", 6000), ("预防", "供应商质量评估", 9000),
    ("预防", "质量体系审核", 7000), ("预防", "预防性维护", 5000),
    ("鉴定", "进料检验", 12000), ("鉴定", "过程检验", 15000),
    ("鉴定", "成品检验", 10000), ("鉴定", "检测设备校准", 4000),
    ("内部失败", "废品损失", 18000), ("内部失败", "返工工时", 22000),
    ("内部失败", "内部返修", 8000), ("内部失败", "停工损失", 6000),
    ("外部失败", "客户索赔", 14000), ("外部失败", "退货处理", 7000),
    ("外部失败", "售后维修", 5000), ("外部失败", "运输损坏", 3000),
]
ORGS = ("装配厂", "注塑厂")


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()

    today = date.today()
    first = date(today.year, today.month, 1)
    end = first - timedelta(days=1)
    months = []
    y, m = end.year, end.month
    for _ in range(13):                       # 13 个月，最后一个月能算同比
        months.append(f"{y:04d}-{m:02d}")
        m -= 1
        if m == 0:
            y, m = y - 1, 12
    months.reverse()
    last = months[-1]

    rng = random.Random(20261205)
    rows = []
    for i, mk in enumerate(months):
        season = 0.88 if mk.endswith("-02") else (1.06 if mk.endswith("-12") else 1.0)
        for org in ORGS:
            share = 0.62 if org == "装配厂" else 0.38
            for cat, acct, base in ACCOUNTS:
                amt = base * share * (1 + 0.008 * i) * season * (0.92 + 0.16 * rng.random())
                if acct == "客户索赔" and mk == last:
                    amt *= 1.9                                  # 环比涨约 90%
                rows.append([mk, org, cat, acct, round(amt, 2), ""])
    # 本月新增一个科目（环比、同比都算新增）
    rows.append([last, "装配厂", "外部失败", "客户罚款", 5000.0, "本月新发生"])
    rows.append([last, "注塑厂", "内部失败", "废品损失", -2000.0, "冲销上月多计"])
    # 故意留的几处数据问题
    rows.append([last, "装配厂", "返工", "返工损失", 3000.0, ""])          # 类别认不出
    dup = [r for r in rows if r[0] == last and r[1] == "装配厂" and r[3] == "质量培训"][0]
    rows.append([dup[0], dup[1], dup[2], dup[3], 1500.0, "重复录入"])      # 重复行
    rows.append(["11月", "装配厂", "预防", "质量培训", 2000.0, ""])        # 期间认不出
    rows.sort(key=lambda r: (str(r[0]), r[1], r[2], r[3]))

    sales = []
    for i, mk in enumerate(months):
        season = 0.78 if mk.endswith("-02") else (1.12 if mk.endswith("-12") else 1.0)
        sales.append([mk, round(8000000 * (1 + 0.006 * i) * season * (0.97 + 0.06 * rng.random()), 0)])

    wb = Workbook()
    ws = wb.active
    ws.title = "质量成本明细"
    head = ["期间", "产品线/部门", "类别", "科目", "金额", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    for i, row in enumerate(rows, 2):
        for j, v in enumerate(row, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([10, 14, 12, 20, 12, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("销售额")
    for j, h in enumerate(["期间", "销售额"], 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
    for i, row in enumerate(sales, 2):
        ws2.cell(i, 1, row[0])
        ws2.cell(i, 2, row[1])
    ws2.column_dimensions["A"].width = 10
    ws2.column_dimensions["B"].width = 14

    xlsx = hk.new_path(outdir / "质量成本明细.xlsx")
    wb.save(str(xlsx))

    print(f"已存：{xlsx}（明细 {len(rows)} 行，{months[0]}~{last} 共 {len(months)} 个月，"
          f"2 个产品线 × 16 个科目；另有一张销售额表）")
    print("这份示例故意留了几处问题，用来试 check 能不能找出来：")
    print(f"  · 上个月 客户索赔 环比大幅上涨（增长异常）")
    print("  · 上个月新增「客户罚款」科目（算新增）")
    print("  · 一笔 -2000 的冲销")
    print("  · 一行类别写「返工」（认不出，不是 PAF 四类）")
    print("  · 一行和「质量培训」重复（同一期间同一科目两行）")
    print("  · 一行期间只写「11月」（没有年份，认不出）")
    print("\n接着跑：check 质量成本明细.xlsx　→　report 质量成本明细.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can_write = "能读明细和销售额、能写成本表"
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
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="qc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("check", help="数据检查：期间、类别、金额、重复行")
    c.add_argument("file")
    c.add_argument("sales_file", nargs="?", help="销售额表（可选）")
    c.add_argument("--sheet", help="Excel 里哪张是质量成本明细")

    c = s.add_parser("report", help="出质量成本表和改善建议")
    c.add_argument("file")
    c.add_argument("sales_file", nargs="?", help="销售额表（可选，同一个文件里有「销售额」表也行）")
    c.add_argument("--sheet")
    c.add_argument("--month", help="本期是哪个月，写 2026-11（默认表里最后一个月）")
    c.add_argument("--grow", type=float, default=50.0, help="增长异常阈值，默认 50（%%）")
    c.add_argument("--min-amount", type=float, default=1000.0,
                   help="只标本期金额不小于这个数的科目，默认 1000 元")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造一份示例质量成本明细和销售额表")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    return hk.run(p, {"check": cmd_check, "report": cmd_report, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
