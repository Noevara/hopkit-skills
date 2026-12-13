"""税务风险自查：读申报汇总（期间、增值税销项、增值税进项、应纳税额、营业收入、利润总额、
所得税、附加税、是否零申报）和发票汇总（期间、类型、开票金额、作废张数、红冲张数、作废金额），
算增值税税负率、所得税税负率、连续留抵、进项环比、作废红冲占比，查零申报有开票、销项与收入
不匹配、期间缺失或重复、数值为负、附加税与增值税比例异常。
出税负分析、风险清单、汇总三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("税务风险自查只按表里的申报数和发票汇总数算：税负率、留抵、作废红冲都是账面指标，"
            "不等于税务机关的认定结论；申报口径以申报表为准，发票口径以开票系统为准。")

VAT_WARN = Decimal("0.01")      # 增值税税负率预警线
CIT_WARN = Decimal("0.02")      # 所得税税负率预警线
SPIKE = Decimal("0.5")          # 进项环比突增
VOID_WARN = Decimal("0.05")     # 作废+红冲金额占开票金额
REV_TOL = Decimal("0.05")       # 销项÷1.13 与营业收入差异
SURTAX_LO = Decimal("0.05")     # 附加税 / 应纳税额 下限
SURTAX_HI = Decimal("0.15")     # 附加税 / 应纳税额 上限
LIULIU_MONTHS = 2               # 连续留抵几个月要提醒
R4 = Decimal("0.0001")
D0 = Decimal("0")

# ---------- 表头 ----------

DECL_ALIASES = {
    "period": ("期间", "所属期", "税款所属期", "所属期间", "申报期间", "申报月份", "月份", "年月"),
    "vat_out": ("增值税销项", "销项", "销项税额", "增值税销项税额", "销项金额", "销项税"),
    "vat_in": ("增值税进项", "进项", "进项税额", "增值税进项税额", "进项金额", "进项税"),
    "vat_pay": ("应纳税额", "增值税应纳税额", "应纳增值税", "应交增值税", "实缴增值税",
                "应纳税款", "本期应纳税额", "增值税"),
    "revenue": ("营业收入", "销售收入", "主营业务收入", "收入合计", "营业收入合计", "收入"),
    "profit": ("利润总额", "本期利润", "利润", "利润表利润总额"),
    "cit": ("所得税", "企业所得税", "所得税费用", "应纳所得税", "企业所得税额"),
    "surtax": ("附加税", "附加税费", "城建税及附加", "税金及附加", "税费附加", "附加税合计"),
    "zero": ("是否零申报", "零申报", "是否零申报（是/否）", "零申报标志"),
}
DECL_ORDER = ["period", "vat_out", "vat_in", "vat_pay", "revenue", "profit", "cit", "surtax", "zero"]
DECL_NAME = {"period": "期间", "vat_out": "增值税销项", "vat_in": "增值税进项",
             "vat_pay": "应纳税额", "revenue": "营业收入", "profit": "利润总额",
             "cit": "所得税", "surtax": "附加税", "zero": "是否零申报"}

INV_ALIASES = {
    "period": ("期间", "所属期", "税款所属期", "所属期间", "月份", "年月"),
    "kind": ("类型", "进销项", "发票类型", "进项销项", "收支类型"),
    "amount": ("开票金额", "发票金额", "开票额", "含税金额", "价税合计", "金额"),
    "void_n": ("作废张数", "作废数量", "作废份数"),
    "red_n": ("红冲张数", "红冲数量", "红冲份数"),
    "void_amt": ("作废金额", "作废红冲金额", "红冲金额", "作废及红冲金额", "作废税额"),
}
INV_ORDER = ["period", "kind", "amount", "void_n", "red_n", "void_amt"]

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
PERIOD_RE = re.compile(r"(?P<y>\d{4})\s*[-/.年]?\s*(?P<m>\d{1,2})(?!\d)")
LEVEL_RANK = {"✘": 0, "⚠": 1, "·": 2}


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


def score_decl(cols):
    if "period" not in cols:
        return -1
    if "vat_pay" not in cols and "revenue" not in cols:
        return -1
    return (len(cols) + (3 if "vat_pay" in cols else 0) + (2 if "revenue" in cols else 0)
            + (2 if "vat_out" in cols else 0) + (1 if "zero" in cols else 0))


def score_inv(cols):
    if "period" not in cols or "kind" not in cols or "amount" not in cols:
        return -1
    return len(cols) + (2 if "void_amt" in cols else 0)


def find_header(rows, aliases, order, scorer):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = scorer(cols)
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
            return date(1899, 12, 30) + timedelta(days=x)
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


def parse_period(v):
    """期间统一成 YYYY-MM；2026-01、202601、2026年1月、2026/1、Excel 日期都认"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return f"{v.year:04d}-{v.month:02d}"
    if isinstance(v, date):
        return f"{v.year:04d}-{v.month:02d}"
    if isinstance(v, (int, float)):
        x = int(v)
        if 190001 <= x <= 210012:
            y, m = x // 100, x % 100
            return f"{y:04d}-{m:02d}" if 1 <= m <= 12 else None
        if 19000101 <= x <= 21001231:
            d = parse_date(x)
            return f"{d.year:04d}-{d.month:02d}" if d else None
        return None
    s = str(v).strip()
    m = PERIOD_RE.search(s)
    if not m:
        return None
    y, mo = int(m.group("y")), int(m.group("m"))
    return f"{y:04d}-{mo:02d}" if 1 <= mo <= 12 else None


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


def q(x, unit=Decimal("0.01")):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(unit, rounding=ROUND_HALF_UP)


def dsum(xs):
    return q(sum((x for x in xs if x is not None), D0))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def rate(x):
    return "—" if x is None else f"{x * 100:.2f}%"


def pct(v, default):
    if v is None:
        return default
    s = str(v).strip()
    try:
        x = Decimal(s.rstrip("%"))
    except InvalidOperation:
        raise hk.UserError(f"比例认不出：{v}（写 1 表示 1%，也可以写 1% 或 0.01）")
    if "%" in s:
        x = x / Decimal("100")
    elif x >= 1:
        x = x / Decimal("100")
    if x < 0:
        raise hk.UserError(f"比例不能是负数：{v}")
    return x


def parse_bool(v):
    s = norm(v)
    if s in ("是", "有", "y", "yes", "true", "1", "零申报"):
        return True
    if s in ("否", "无", "n", "no", "false", "0", "非零申报"):
        return False
    return None


def month_index(p):
    y, m = p.split("-")
    return int(y) * 12 + int(m) - 1


def month_of(k):
    return f"{k // 12:04d}-{k % 12 + 1:02d}"


# ---------- 解析 ----------

def parse_decl(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(g("period") or "").strip()
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        raw = g("period")
        out.append({
            "row": i + 1,
            "period": parse_period(raw),
            "raw_period": "" if raw is None else str(raw).strip(),
            "vat_out": to_dec(g("vat_out")),
            "vat_in": to_dec(g("vat_in")),
            "vat_pay": to_dec(g("vat_pay")),
            "revenue": to_dec(g("revenue")),
            "profit": to_dec(g("profit")),
            "cit": to_dec(g("cit")),
            "surtax": to_dec(g("surtax")),
            "zero": parse_bool(g("zero")),
            "raw_zero": "" if g("zero") is None else str(g("zero")).strip(),
        })
    return out


def parse_inv(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(g("period") or "").strip()
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        kind_raw = str(g("kind") or "").strip()
        k = norm(kind_raw)
        kind = "in" if "进" in k else ("out" if "销" in k else "?")
        raw = g("period")
        out.append({
            "row": i + 1,
            "period": parse_period(raw),
            "raw_period": "" if raw is None else str(raw).strip(),
            "kind": kind,
            "kind_raw": kind_raw,
            "amount": to_dec(g("amount")),
            "void_n": to_dec(g("void_n")),
            "red_n": to_dec(g("red_n")),
            "void_amt": to_dec(g("void_amt")),
        })
    return out


# ---------- 计算 ----------

def analyze(decls, invs, opt):
    problems = []

    def add(lv, period, item, what, fix, row=None):
        problems.append({"lv": lv, "period": period or "", "item": item,
                         "what": what, "fix": fix, "row": row})

    # 1. 期间去重
    kept, months = {}, []
    for d in decls:
        p = d["period"]
        if p is None:
            add("✘", "", "期间认不出",
                f"申报汇总第 {d['row']} 行期间认不出：{d['raw_period'] or '（空）'}",
                "改成 2026-01、202601、2026年1月、2026/1 或 Excel 日期；税负按期间算，这一行没法入表",
                d["row"])
            continue
        if p in kept:
            add("✘", p, "期间重复",
                f"{p} 在申报汇总里出现两次（第 {kept[p]['row']} 行和第 {d['row']} 行）",
                "重复期间只按第一次出现算；确认是不是同一期填了两行，删掉重复的那行再跑", d["row"])
            continue
        kept[p] = d
        months.append(p)
    months.sort()

    # 2. 期间缺失
    if months:
        idx = {p: month_index(p) for p in months}
        have = set(idx.values())
        first_, last_ = idx[months[0]], idx[months[-1]]
        missing = [month_of(k) for k in range(first_, last_ + 1) if k not in have]
        if missing:
            add("⚠", missing[0], "期间缺失",
                "申报汇总少这些期间：" + "、".join(missing),
                "按月连续申报的，缺的那几期要补；不是按月申报的（按季等），确认后在表里写清楚，别留空")

    # 3. 负数
    NEG = (("vat_out", "增值税销项"), ("vat_in", "增值税进项"), ("vat_pay", "应纳税额"),
           ("revenue", "营业收入"), ("cit", "所得税"), ("surtax", "附加税"))
    for p in months:
        d = kept[p]
        for k, label in NEG:
            v = d[k]
            if v is not None and v < 0:
                add("⚠", p, "数值为负",
                    f"{label}是 {money(v)}，不是正数",
                    "负数多半是填反了或者把红字冲销当成了本月数；核对申报表原值，"
                    "确认是更正申报的，在备注里写清楚", d["row"])
        if d["profit"] is not None and d["profit"] < 0:
            add("·", p, "本期亏损",
                f"利润总额 {money(d['profit'])}，所得税税负率不适用",
                "亏损期不按税负率看，重点看亏损是否合理、以后年度能不能弥补", d["row"])
        if d["zero"] is None:
            add("·", p, "零申报没填",
                f"「是否零申报」填的是「{d['raw_zero'] or '空'}」，认不出是或否",
                "填 是 / 否；填 是 的月份会拿去和开票金额比", d["row"])

    # 4. 发票汇总：期间、类型、负数
    inv_by = {}
    for r in invs:
        p = r["period"]
        if p is None:
            add("✘", "", "期间认不出",
                f"发票汇总第 {r['row']} 行期间认不出：{r['raw_period'] or '（空）'}",
                "改成 2026-01、202601、2026年1月 或 Excel 日期", r["row"])
            continue
        agg = inv_by.setdefault(p, {"in": D0, "out": D0, "unknown": D0,
                                    "void_amt": D0, "void_n": D0, "red_n": D0, "rows": 0})
        agg["rows"] += 1
        if r["amount"] is not None and r["amount"] < 0:
            add("⚠", p, "数值为负",
                f"开票金额是 {money(r['amount'])}，不是正数",
                "开票金额写正数；红冲金额放在「作废金额」里，别用负数冲减开票金额", r["row"])
        if r["void_amt"] is not None and r["void_amt"] < 0:
            add("⚠", p, "数值为负",
                f"作废金额是 {money(r['void_amt'])}，不是正数",
                "作废、红冲金额写正数，按发生额填", r["row"])
        if r["kind"] == "in":
            agg["in"] += r["amount"] or D0
        elif r["kind"] == "out":
            agg["out"] += r["amount"] or D0
        else:
            agg["unknown"] += r["amount"] or D0
            add("⚠", p, "发票类型认不出",
                f"「{r['kind_raw'] or '空'}」不是进项也不是销项",
                "类型只能写 进项 / 销项；认不出的这一行只计入开票合计，不参与销项、进项分析", r["row"])
        agg["void_amt"] += r["void_amt"] or D0
        agg["void_n"] += r["void_n"] or D0
        agg["red_n"] += r["red_n"] or D0

    for p in sorted(inv_by):
        if p not in kept:
            add("⚠", p, "申报里没有这个期间",
                f"发票汇总有 {p}，申报汇总里没有",
                "核对是不是漏申报；确实不该有的，从发票汇总里去掉这个期间")

    if not months:
        raise hk.UserError("申报汇总里没有可用的期间：至少要有「期间」「应纳税额」「营业收入」三列，"
                           "表头放在前几行，别合并单元格")

    # 5. 逐月指标和检查
    rows = []
    for p in months:
        d = kept[p]
        a = inv_by.get(p) or {"in": D0, "out": D0, "unknown": D0,
                              "void_amt": D0, "void_n": D0, "red_n": D0, "rows": 0}
        revenue, vat_pay = d["revenue"], d["vat_pay"]
        profit, cit = d["profit"], d["cit"]
        surtax = d["surtax"]
        total_amt = a["in"] + a["out"] + a["unknown"]

        if revenue is None:
            add("✘", p, "营业收入缺失", "营业收入认不出，税负率和销项对比都没法算",
                "填本期营业收入（元）；实在没有的填 0", d["row"])
        if vat_pay is None:
            add("✘", p, "应纳税额缺失", "应纳税额认不出，增值税税负率没法算",
                "填本期增值税应纳税额（元），留抵期填 0", d["row"])
        if d["vat_out"] is None or d["vat_in"] is None:
            add("⚠", p, "销项或进项缺失", "增值税销项、进项有一项认不出，留抵和进项环比会漏判",
                "两列都填上；留抵期进项大于销项也要按实际填", d["row"])

        vat_rate = None
        if revenue is not None and vat_pay is not None and revenue > 0:
            vat_rate = q(vat_pay / revenue, R4)
            if vat_rate < opt["vat_warn"]:
                add("⚠", p, "增值税税负率",
                    f"增值税税负率 {rate(vat_rate)}，低于预警 {rate(opt['vat_warn'])}"
                    f"（应纳税额 {money(vat_pay)} ÷ 营业收入 {money(revenue)}）",
                    "先看是不是留抵、进项集中抵扣或收入确认滞后；长期偏低要有合理解释，"
                    "准备好进项明细和收入台账备查")
        elif revenue is not None and revenue <= 0:
            add("·", p, "营业收入为零", "营业收入是 0 或负数，算不出增值税税负率",
                "核对本期有没有收入；确实没有收入的，和零申报一起看", d["row"])

        cit_rate = None
        if profit is not None and cit is not None and profit > 0:
            cit_rate = q(cit / profit, R4)
            if cit_rate < opt["cit_warn"]:
                add("⚠", p, "所得税税负率",
                    f"所得税税负率 {rate(cit_rate)}，低于预警 {rate(opt['cit_warn'])}"
                    f"（所得税 {money(cit)} ÷ 利润总额 {money(profit)}）",
                    "看是不是有税收优惠、以前年度亏损弥补或免税收入；没有依据的低税负容易被约谈")
            if cit == 0:
                add("⚠", p, "有所得税为零", f"利润总额 {money(profit)}，所得税是 0",
                    "核对是不是享受了优惠或弥补亏损；不符合条件的要补提", d["row"])
        if profit is not None and cit is not None and profit <= 0 and cit > 0:
            add("⚠", p, "亏损却有所得税",
                f"利润总额 {money(profit)}，所得税却有 {money(cit)}",
                "核对所得税是不是预缴、汇算调整或纳税调增来的；和利润表对不上要写说明", d["row"])

        # 留抵
        liuliu = (d["vat_in"] is not None and d["vat_out"] is not None
                  and d["vat_in"] > d["vat_out"])
        if liuliu:
            add("·", p, "期末留抵",
                f"进项 {money(d['vat_in'])} 大于销项 {money(d['vat_out'])}，本期留抵 "
                f"{money(d['vat_in'] - d['vat_out'])}",
                "留抵本身不违规；连续多个月留抵要看是不是进项集中、存货积压或收入少计")

        # 作废红冲
        void_rate = None
        if total_amt > 0:
            void_rate = q(a["void_amt"] / total_amt, R4)
            if void_rate > opt["void_warn"]:
                add("✘", p, "作废红冲超限",
                    f"作废+红冲金额 {money(a['void_amt'])} 占开票金额 {money(total_amt)} 的 "
                    f"{rate(void_rate)}，超过 {rate(opt['void_warn'])}",
                    "作废红冲比例高会被重点关注；逐张核对作废原因，能重开的重开，"
                    "别用作废冲减收入")
        elif a["void_amt"] > 0:
            add("⚠", p, "作废金额没有对应开票",
                f"作废+红冲 {money(a['void_amt'])}，但本月开票金额是 0",
                "核对作废的是哪个月的发票；跨月作废的，作废金额记在开票当月")
        if (a["void_n"] + a["red_n"]) > 0 and a["void_amt"] == 0:
            add("⚠", p, "有作废红冲张数没有金额",
                f"作废 {int(a['void_n'])} 张、红冲 {int(a['red_n'])} 张，作废金额却是 0",
                "补上作废、红冲的金额；只写张数算不出占比")
        if a["void_amt"] > 0 and (a["void_n"] + a["red_n"]) == 0:
            add("⚠", p, "有作废金额没有张数",
                f"作废+红冲金额 {money(a['void_amt'])}，张数却是 0",
                "补上作废、红冲张数；一张多张都要写")

        # 零申报有开票
        if d["zero"] is True:
            if (a["out"] + a["in"] + a["unknown"]) > 0:
                add("✘", p, "零申报有开票",
                    f"申报填了零申报，发票汇总却有开票 {money(total_amt)}"
                    f"（销项 {money(a['out'])}、进项 {money(a['in'])}）",
                    "零申报期间不能有开票；有这个月开票的，按实际收入更正申报")
            elif revenue is not None and revenue > 0:
                add("✘", p, "零申报有收入",
                    f"申报填了零申报，营业收入却是 {money(revenue)}",
                    "零申报和收入不能同时成立；核对后更正申报")

        # 销项与营业收入
        if a["out"] > 0 and revenue is not None and revenue > 0:
            derived = q(a["out"] / Decimal("1.13"))
            base = revenue if revenue > 0 else derived
            if base > 0:
                diff = q(abs(revenue - derived) / base, R4)
                if diff > opt["rev_tol"]:
                    add("⚠", p, "销项与收入不符",
                        f"销项开票 {money(a['out'])} ÷ 1.13 = {money(derived)}，"
                        f"和营业收入 {money(revenue)} 差 {rate(diff)}，超过 {rate(opt['rev_tol'])}",
                        "核对是不是有未开票收入、价外费用、13% 以外的税率或跨期确认；"
                        "差额大的要能说清楚")
        elif a["out"] == 0 and revenue is not None and revenue > 0:
            add("⚠", p, "销项与收入不符",
                f"营业收入 {money(revenue)}，发票汇总里却没有销项开票",
                "核对是不是漏记销项发票，或者收入来自未开票业务；未开票收入也要申报")

        # 附加税
        if vat_pay is not None and surtax is not None:
            if vat_pay > 0:
                sratio = q(surtax / vat_pay, R4)
                if sratio < SURTAX_LO or sratio > SURTAX_HI:
                    add("⚠", p, "附加税比例异常",
                        f"附加税 {money(surtax)} ÷ 应纳税额 {money(vat_pay)} = {rate(sratio)}，"
                        f"不在 {rate(SURTAX_LO)}–{rate(SURTAX_HI)} 之间",
                        "城建税加教育费附加一般在这个区间；差太多看是不是漏提、多提或"
                        "把别的税费混进附加税")
            elif surtax > 0:
                add("⚠", p, "附加税比例异常",
                    f"应纳税额是 {money(vat_pay)}，附加税却有 {money(surtax)}",
                    "没有增值税一般没有附加税；核对是不是补缴以前期间或记错了期间")

        rows.append({
            "period": p, "revenue": revenue, "vat_out": d["vat_out"], "vat_in": d["vat_in"],
            "vat_pay": vat_pay, "vat_rate": vat_rate, "profit": profit, "cit": cit,
            "cit_rate": cit_rate, "surtax": surtax, "liuliu": liuliu,
            "inv_out": a["out"], "inv_in": a["in"], "inv_total": total_amt,
            "void_amt": a["void_amt"], "void_rate": void_rate,
            "void_n": a["void_n"], "red_n": a["red_n"], "zero": d["zero"],
        })

    # 6. 连续留抵
    streaks, cur = [], []
    for p in months:
        d = kept[p]
        if d["vat_in"] is not None and d["vat_out"] is not None and d["vat_in"] > d["vat_out"]:
            cur.append(p)
        else:
            if cur:
                streaks.append(cur)
            cur = []
    if cur:
        streaks.append(cur)
    for st in streaks:
        if len(st) >= LIULIU_MONTHS:
            add("⚠", st[-1], "连续留抵",
                f"连续 {len(st)} 个月留抵（{st[0]} 至 {st[-1]}）",
                "连续留抵要看进项构成：存货、固定资产、预付款集中抵扣是正常原因；"
                "没有对应业务的进项要查清楚")

    # 7. 进项环比突增
    for i in range(1, len(months)):
        p, prev = months[i], months[i - 1]
        if month_index(p) - month_index(prev) != 1:
            continue
        a, b = kept[prev]["vat_in"], kept[p]["vat_in"]
        if a is None or b is None:
            continue
        if a > 0:
            growth = q((b - a) / a, R4)
            if growth > opt["spike"]:
                add("⚠", p, "进项环比突增",
                    f"进项 {money(a)} → {money(b)}，环比 +{rate(growth)}，超过 {rate(opt['spike'])}",
                    "核对大额进项发票的品名、数量和业务合同；突增没有对应采购的，"
                    "可能是虚开、提前抵扣或记错期间")
        elif b > 0:
            add("·", p, "进项从零起步",
                f"上期进项是 0，本期进项 {money(b)}，算不出环比",
                "看一眼本期大额进项是什么业务")

    # 8. 汇总
    def total_of(key):
        return dsum(kept[p][key] for p in months)

    tot = {
        "revenue": total_of("revenue"), "vat_pay": total_of("vat_pay"),
        "vat_out": total_of("vat_out"), "vat_in": total_of("vat_in"),
        "profit": total_of("profit"), "cit": total_of("cit"), "surtax": total_of("surtax"),
        "inv_out": dsum(r["inv_out"] for r in rows),
        "inv_in": dsum(r["inv_in"] for r in rows),
        "inv_total": dsum(r["inv_total"] for r in rows),
        "void_amt": dsum(r["void_amt"] for r in rows),
        "void_n": dsum(r["void_n"] for r in rows),
        "red_n": dsum(r["red_n"] for r in rows),
        "periods": len(months),
    }
    tot["vat_rate"] = q(tot["vat_pay"] / tot["revenue"], R4) if tot["revenue"] > 0 else None
    tot["cit_rate"] = q(tot["cit"] / tot["profit"], R4) if tot["profit"] > 0 else None
    tot["void_rate"] = q(tot["void_amt"] / tot["inv_total"], R4) if tot["inv_total"] > 0 else None

    problems.sort(key=lambda x: (x["period"] or "9999-99", LEVEL_RANK.get(x["lv"], 9), x["item"]))

    return {"rows": rows, "problems": problems, "totals": tot, "months": months,
            "kept": kept, "inv_by": inv_by, "streaks": streaks, "opt": opt,
            "decl_rows": len(decls), "inv_rows": len(invs)}


def month_tags(res, period):
    seen, out = set(), []
    for p in res["problems"]:
        if p["period"] == period and p["item"] not in seen:
            seen.add(p["item"])
            out.append(p["item"])
    return "；".join(out)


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.%]+", str(v)))))
                       for i, v in enumerate(r)))


def build_summary(res, meta):
    t = res["totals"]
    print(f"\n一、税负")
    print(f"  期间 {t['periods']} 个　营业收入 {money(t['revenue'])}　应纳税额 {money(t['vat_pay'])}")
    print(f"  综合增值税税负率 {rate(t['vat_rate'])}（预警 {rate(res['opt']['vat_warn'])}）")
    print(f"  综合所得税税负率 {rate(t['cit_rate'])}（预警 {rate(res['opt']['cit_warn'])}）"
          f"　利润总额 {money(t['profit'])}　所得税 {money(t['cit'])}")

    print(f"\n二、留抵与进项波动")
    if res["streaks"]:
        for st in res["streaks"]:
            print(f"  留抵 {len(st)} 个月：{st[0]} 至 {st[-1]}" if len(st) > 1
                  else f"  留抵 1 个月：{st[0]}")
    else:
        print("  没有留抵期。")
    spikes = [p for p in res["problems"] if p["item"] == "进项环比突增"]
    print(f"  进项环比突增 {len(spikes)} 次" + ("：" + "；".join(p["period"] for p in spikes) if spikes else ""))

    print(f"\n三、发票与申报")
    print(f"  开票金额 {money(t['inv_total'])}（销项 {money(t['inv_out'])}、进项 {money(t['inv_in'])}）"
          f"　作废+红冲 {money(t['void_amt'])}（{rate(t['void_rate'])}）")
    print(f"  零申报但有收入的期间：" +
          ("、".join(r["period"] for r in res["rows"] if r["zero"] is True) or "无"))

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n四、数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:12]:
        where = f"{p['period']}" if p["period"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 12:
        print(f"  （还有 {len(res['problems']) - 12} 条，见「风险清单」）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- Excel ----------

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    return {
        "head_fill": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=Side(style="thin", color="B0B0B0"),
                      right=Side(style="thin", color="B0B0B0"),
                      top=Side(style="thin", color="B0B0B0"),
                      bottom=Side(style="thin", color="B0B0B0")),
        "center": Alignment(horizontal="center", vertical="center"),
    }


def build_analysis_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    st = _styles()
    head_fill, red, yellow, green = st["head_fill"], st["red"], st["yellow"], st["green"]
    head = ["期间", "营业收入", "增值税销项", "增值税进项", "应纳税额", "增值税税负率",
            "利润总额", "所得税", "所得税税负率", "销项开票（含税）", "开票合计",
            "作废+红冲金额", "作废红冲率", "零申报", "提示"]

    wb = Workbook()
    ws = wb.active
    ws.title = "按月税负"
    ws.append([f"税负分析（按月）　{meta['decl']} + {meta['inv']}"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([DISCLAIM])
    ws.append(head)
    for j in range(1, len(head) + 1):
        c = ws.cell(3, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = st["center"]
        c.border = st["box"]
    r0 = 4
    for i, r in enumerate(res["rows"], 1):
        ws.append([r["period"], float(r["revenue"]) if r["revenue"] is not None else None,
                   float(r["vat_out"]) if r["vat_out"] is not None else None,
                   float(r["vat_in"]) if r["vat_in"] is not None else None,
                   float(r["vat_pay"]) if r["vat_pay"] is not None else None,
                   float(r["vat_rate"]) if r["vat_rate"] is not None else None,
                   float(r["profit"]) if r["profit"] is not None else None,
                   float(r["cit"]) if r["cit"] is not None else None,
                   float(r["cit_rate"]) if r["cit_rate"] is not None else None,
                   float(r["inv_out"]), float(r["inv_total"]),
                   float(r["void_amt"]), float(r["void_rate"]) if r["void_rate"] is not None else None,
                   "是" if r["zero"] is True else ("否" if r["zero"] is False else ""),
                   month_tags(res, r["period"])])
        rr = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(rr, j).border = st["box"]
            ws.cell(rr, j).alignment = Alignment(vertical="top", wrap_text=(j == len(head)))
        for j in (2, 3, 4, 5, 7, 8, 10, 11, 12):
            ws.cell(rr, j).number_format = "#,##0.00"
        for j in (6, 9, 13):
            ws.cell(rr, j).number_format = "0.00%"
        vat_low = r["vat_rate"] is not None and r["vat_rate"] < res["opt"]["vat_warn"]
        cit_low = r["cit_rate"] is not None and r["cit_rate"] < res["opt"]["cit_warn"]
        void_high = r["void_rate"] is not None and r["void_rate"] > res["opt"]["void_warn"]
        if void_high or (r["zero"] is True and r["inv_total"] > 0):
            for j in range(1, len(head) + 1):
                ws.cell(rr, j).fill = red
        elif vat_low or cit_low or r["liuliu"]:
            for j in range(1, len(head) + 1):
                ws.cell(rr, j).fill = yellow
    tr = r0 + len(res["rows"])
    ws.cell(tr, 1, "合计").font = Font(bold=True)
    t = res["totals"]
    for j, v in ((2, t["revenue"]), (3, t["vat_out"]), (4, t["vat_in"]), (5, t["vat_pay"]),
                 (7, t["profit"]), (8, t["cit"]), (10, t["inv_out"]), (11, t["inv_total"]),
                 (12, t["void_amt"])):
        c = ws.cell(tr, j, float(v))
        c.number_format = "#,##0.00"
    for j, v in ((6, t["vat_rate"]), (9, t["cit_rate"]), (13, t["void_rate"])):
        c = ws.cell(tr, j, float(v) if v is not None else None)
        c.number_format = "0.00%"
    ws.cell(tr, 15, f"✘ {sum(1 for p in res['problems'] if p['lv'] == '✘')}　"
                    f"⚠ {sum(1 for p in res['problems'] if p['lv'] == '⚠')}")
    for j in range(1, len(head) + 1):
        ws.cell(tr, j).font = Font(bold=True)
        ws.cell(tr, j).fill = green
        ws.cell(tr, j).border = st["box"]
    for j, w in enumerate([10, 14, 13, 13, 13, 12, 13, 12, 13, 15, 14, 14, 11, 8, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B4"

    ws2 = wb.create_sheet("口径说明")
    notes = [
        ("指标", "怎么算"),
        ("增值税税负率", "应纳税额 ÷ 营业收入；营业收入为 0 的期间不计算"),
        ("所得税税负率", "所得税 ÷ 利润总额；利润总额小于等于 0 的期间不计算"),
        ("销项开票（含税）", "发票汇总里类型=销项的开票金额合计"),
        ("开票合计", "发票汇总里进项 + 销项 + 类型认不出的开票金额"),
        ("作废红冲率", "（作废+红冲金额）÷ 开票合计，逐月算"),
        ("留抵", "增值税进项大于增值税销项；连续 2 个月及以上在风险清单里提醒"),
        ("销项与收入", "销项开票金额 ÷ 1.13 与营业收入比，差异超过阈值提醒"),
        ("附加税比例", "附加税 ÷ 应纳税额，正常在 5%–15% 之间"),
        ("", ""),
        ("提醒", "本表只按两张汇总表算，是自查参考，不是税务机关的认定结论。"),
    ]
    for i, (a, b) in enumerate(notes, 1):
        ws2.cell(i, 1, a).font = Font(bold=True)
        ws2.cell(i, 2, b)
        ws2.cell(i, 1).alignment = Alignment(vertical="top", wrap_text=True)
        ws2.cell(i, 2).alignment = Alignment(vertical="top", wrap_text=True)
        ws2.cell(i, 1).border = st["box"]
        ws2.cell(i, 2).border = st["box"]
    ws2.column_dimensions["A"].width = 18
    ws2.column_dimensions["B"].width = 72

    wb.save(str(out))
    return len(res["rows"])


def build_risk_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    st = _styles()
    head_fill, red, yellow, green = st["head_fill"], st["red"], st["yellow"], st["green"]
    wb = Workbook()
    ws = wb.active
    ws.title = "风险清单"
    head = ["级别", "期间", "检查项", "问题", "怎么改", "来源行"]
    ws.append(head)
    for j in range(1, len(head) + 1):
        c = ws.cell(1, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = st["center"]
        c.border = st["box"]
    for i, p in enumerate(res["problems"], 2):
        ws.append([p["lv"], p["period"], p["item"], p["what"], p["fix"], p["row"] or ""])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = st["box"]
            ws.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                ws.cell(i, j).fill = fill
    for j, w in enumerate([6, 10, 18, 52, 54, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("统计")
    ws2.append(["口径", "名称", "条数"])
    for j in range(1, 4):
        c = ws2.cell(1, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = st["center"]
        c.border = st["box"]
    r = 2
    for lv in ("✘", "⚠", "·"):
        n = sum(1 for p in res["problems"] if p["lv"] == lv)
        ws2.append(["级别", lv, n])
        r += 1
    items = {}
    for p in res["problems"]:
        items[p["item"]] = items.get(p["item"], 0) + 1
    for item, n in sorted(items.items(), key=lambda x: (-x[1], x[0])):
        ws2.append(["检查项", item, n])
        r += 1
    ws2.append(["合计", "全部", len(res["problems"])])
    for rr in range(2, r + 2):
        for j in range(1, 4):
            ws2.cell(rr, j).border = st["box"]
    ws2.cell(r + 1, 1).font = Font(bold=True)
    ws2.cell(r + 1, 3).font = Font(bold=True)
    ws2.cell(r + 1, 3).fill = green
    for j, w in enumerate([10, 22, 10], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return len(res["problems"])


def build_overview_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    st = _styles()
    head_fill, green = st["head_fill"], st["green"]
    t = res["totals"]
    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws.append(["指标", "数值", "说明"])
    for j in range(1, 4):
        c = ws.cell(1, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = st["center"]
        c.border = st["box"]
    lines = [
        ("期间数", t["periods"], "申报汇总里去重后的期间个数"),
        ("营业收入合计", t["revenue"], "各期营业收入相加"),
        ("应纳税额合计", t["vat_pay"], "各期增值税应纳税额相加"),
        ("综合增值税税负率", t["vat_rate"], "应纳税额合计 ÷ 营业收入合计"),
        ("利润总额合计", t["profit"], "各期利润总额相加"),
        ("所得税合计", t["cit"], "各期所得税相加"),
        ("综合所得税税负率", t["cit_rate"], "所得税合计 ÷ 利润总额合计"),
        ("销项开票合计（含税）", t["inv_out"], "发票汇总类型=销项的金额合计"),
        ("进项开票合计（含税）", t["inv_in"], "发票汇总类型=进项的金额合计"),
        ("开票合计", t["inv_total"], "进项 + 销项 + 类型认不出"),
        ("作废+红冲金额", t["void_amt"], "发票汇总作废金额合计"),
        ("作废红冲率", t["void_rate"], "作废+红冲金额 ÷ 开票合计"),
        ("留抵期间数", sum(1 for r in res["rows"] if r["liuliu"]), "进项大于销项的期间数"),
        ("连续留抵最长月数", max([len(x) for x in res["streaks"]] or [0]), "连续留抵的最长跨度"),
        ("✘ 必须改", sum(1 for p in res["problems"] if p["lv"] == "✘"), "见风险清单"),
        ("⚠ 留意", sum(1 for p in res["problems"] if p["lv"] == "⚠"), "见风险清单"),
        ("· 看一眼", sum(1 for p in res["problems"] if p["lv"] == "·"), "见风险清单"),
    ]
    for i, (k, v, note) in enumerate(lines, 2):
        ws.cell(i, 1, k)
        c = ws.cell(i, 2, float(v) if isinstance(v, (Decimal, int)) else (v or ""))
        if k.endswith("率"):
            c.number_format = "0.00%"
        elif isinstance(v, Decimal):
            c.number_format = "#,##0.00"
        ws.cell(i, 3, note)
        for j in range(1, 4):
            ws.cell(i, j).border = st["box"]
            ws.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
    for j, w in enumerate([20, 16, 46], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("按月")
    head = ["期间", "营业收入", "应纳税额", "增值税税负率", "利润总额", "所得税", "留抵", "风险条数"]
    ws2.append(head)
    for j in range(1, len(head) + 1):
        c = ws2.cell(1, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = st["center"]
        c.border = st["box"]
    for i, r in enumerate(res["rows"], 2):
        n = sum(1 for p in res["problems"] if p["period"] == r["period"])
        ws2.append([r["period"], float(r["revenue"]) if r["revenue"] is not None else None,
                    float(r["vat_pay"]) if r["vat_pay"] is not None else None,
                    float(r["vat_rate"]) if r["vat_rate"] is not None else None,
                    float(r["profit"]) if r["profit"] is not None else None,
                    float(r["cit"]) if r["cit"] is not None else None,
                    "是" if r["liuliu"] else "", n])
        for j in range(1, len(head) + 1):
            ws2.cell(i, j).border = st["box"]
        for j in (2, 3, 5, 6):
            ws2.cell(i, j).number_format = "#,##0.00"
        ws2.cell(i, 4).number_format = "0.00%"
    for j, w in enumerate([10, 14, 13, 12, 13, 12, 7, 9], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("留抵明细")
    head3 = ["序号", "开始期间", "结束期间", "连续月数", "说明", "建议"]
    ws3.append(head3)
    for j in range(1, len(head3) + 1):
        c = ws3.cell(1, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = st["center"]
        c.border = st["box"]
    for i, stk in enumerate(res["streaks"], 2):
        ws3.append([i - 1, stk[0], stk[-1], len(stk),
                    f"进项大于销项，连续 {len(stk)} 个月",
                    "看进项构成：存货、设备、预付款是常见原因；没有业务的进项要查"])
        for j in range(1, len(head3) + 1):
            ws3.cell(i, j).border = st["box"]
            ws3.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
    ws3.cell(len(res["streaks"]) + 2, 1, "合计").font = Font(bold=True)
    ws3.cell(len(res["streaks"]) + 2, 4, sum(len(x) for x in res["streaks"])).font = Font(bold=True)
    ws3.cell(len(res["streaks"]) + 2, 4).fill = green
    for j, w in enumerate([6, 11, 11, 10, 38, 52], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return len(res["rows"])


# ---------- 命令 ----------

def load_pair(decl_file, inv_file, decl_sheet=None, inv_sheet=None):
    fd = hk.need_file(decl_file, ".xlsx", ".xlsm", ".csv")
    fi = hk.need_file(inv_file, ".xlsx", ".xlsm", ".csv")
    sd = open_book(fd, decl_sheet)
    si = open_book(fi, inv_sheet)
    pick_d = (-1, None)
    for name, rows in sd:
        _, _, sc = find_header(rows, DECL_ALIASES, DECL_ORDER, score_decl)
        if sc > pick_d[0]:
            pick_d = (sc, (name, rows))
    if pick_d[0] < 0:
        raise hk.UserError(f"「{fd.name}」里没找到申报表头：至少要有「期间」「应纳税额」「营业收入」三列，"
                           "表头放在前几行，别合并单元格")
    pick_i = (-1, None)
    for name, rows in si:
        _, _, sc = find_header(rows, INV_ALIASES, INV_ORDER, score_inv)
        if sc > pick_i[0]:
            pick_i = (sc, (name, rows))
    if pick_i[0] < 0:
        raise hk.UserError(f"「{fi.name}」里没找到发票汇总表头：至少要有「期间」「类型」「开票金额」三列")
    dname, drows = pick_d[1]
    iname, irows = pick_i[1]
    hd, cd, _ = find_header(drows, DECL_ALIASES, DECL_ORDER, score_decl)
    hi, ci, _ = find_header(irows, INV_ALIASES, INV_ORDER, score_inv)
    decls = parse_decl(drows, hd, cd)
    invs = parse_inv(irows, hi, ci)
    if not decls:
        raise hk.UserError(f"「{dname}」里只有表头，没有申报数据；先跑 sample 看看表该怎么填")
    return {"fd": fd, "fi": fi, "dname": dname, "iname": iname,
            "decls": decls, "invs": invs, "dcols": cd, "icols": ci}


def read_opts(a):
    return {"vat_warn": pct(getattr(a, "vat_warn", None), VAT_WARN),
            "cit_warn": pct(getattr(a, "cit_warn", None), CIT_WARN),
            "spike": pct(getattr(a, "spike", None), SPIKE),
            "void_warn": pct(getattr(a, "void_warn", None), VOID_WARN),
            "rev_tol": pct(getattr(a, "rev_tol", None), REV_TOL)}


def cmd_risk(a):
    opt = read_opts(a)
    data = load_pair(a.decl_file, a.inv_file, a.decl_sheet, a.inv_sheet)
    res = analyze(data["decls"], data["invs"], opt)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "税负分析.xlsx")
    x2 = hk.new_path(out_dir / "风险清单.xlsx")
    x3 = hk.new_path(out_dir / "汇总.xlsx")
    meta = {"decl": data["fd"].name, "inv": data["fi"].name}
    build_analysis_xlsx(x1, res, meta)
    build_risk_xlsx(x2, res, meta)
    build_overview_xlsx(x3, res, meta)

    print(f"读表：{data['fd'].name}（工作表「{data['dname']}」）　{len(data['decls'])} 行"
          f"　认 {len(data['dcols'])} 列："
          + "、".join(DECL_NAME[r] for r in DECL_ORDER if r in data["dcols"]))
    print(f"      {data['fi'].name}（工作表「{data['iname']}」）　{len(data['invs'])} 行")
    build_summary(res, meta)
    print("\n已生成：")
    print(f"  {x1}")
    print(f"    按月税负（税负率、留抵、开票、作废红冲、提示）+ 口径说明")
    print(f"  {x2}")
    print(f"    风险清单（✘ 必须改、⚠ 留意、· 看一眼）+ 统计")
    print(f"  {x3}")
    print(f"    总览、按月、留抵明细")
    print("\n阈值都能改：--vat-warn 1 --cit-warn 2 --spike 50 --void-warn 5 --rev-tol 5（数字是百分数）。"
          "改完重跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def _decl(row, period, vo, vi, vp, rev, prof, cit, sur, zero):
    def d(x):
        return None if x is None else q(Decimal(str(x)))
    return {"row": row, "period": period, "raw_period": period, "vat_out": d(vo), "vat_in": d(vi),
            "vat_pay": d(vp), "revenue": d(rev), "profit": d(prof), "cit": d(cit),
            "surtax": d(sur), "zero": parse_bool(zero), "raw_zero": zero}


def _inv(row, period, kind, amt, vn=0, rn=0, va=0):
    def d(x):
        return None if x is None else q(Decimal(str(x)))
    return {"row": row, "period": period, "raw_period": period, "kind": kind,
            "kind_raw": {"in": "进项", "out": "销项", "?": "其他"}.get(kind, kind),
            "amount": d(amt), "void_n": d(vn), "red_n": d(rn), "void_amt": d(va)}


def selftest():
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    opt = {"vat_warn": VAT_WARN, "cit_warn": CIT_WARN, "spike": SPIKE,
           "void_warn": VOID_WARN, "rev_tol": REV_TOL}
    base = [
        _decl(2, "2026-01", 130000, 80000, 50000, 1000000, 250000, 50000, 6000, "否"),
        _decl(3, "2026-02", 104000, 64000, 5000, 1000000, 200000, 40000, 600, "否"),
        _decl(4, "2026-03", 117000, 130000, 0, 900000, 60000, 9000, 0, "否"),
        _decl(5, "2026-04", 130000, 140000, 0, 1000000, 70000, 10500, 0, "否"),
        _decl(6, "2026-05", 123500, 220000, 0, 950000, 55000, 8250, 0, "否"),
        _decl(7, "2026-06", 156000, 100000, 56000, 1200000, 300000, 60000, -100, "是"),
        _decl(8, "2026-02", 104000, 64000, 5000, 1000000, 200000, 40000, 600, "否"),
    ]
    invs = [
        _inv(2, "2026-01", "out", 1130000),
        _inv(3, "2026-02", "out", 1130000),
        _inv(4, "2026-03", "in", 169000),
        _inv(5, "2026-04", "in", 135600),
        _inv(6, "2026-05", "in", 226000),
        _inv(7, "2026-06", "out", 1500000, 5, 0, 100000),
        _inv(8, "2026-06", "in", 113000),
    ]
    r = analyze(base, invs, opt)
    items = [p["item"] for p in r["problems"]]

    print("\n例子 1：期间重复、税负、留抵、进项突增、作废红冲、零申报、销项收入、负数")
    ok("期间重复" in items, "2026-02 出现两行 → 报「期间重复」")
    ok(r["totals"]["periods"] == 6,
       f"去重后 6 期（实际 {r['totals']['periods']}），重复行不重复计入")
    low = [p for p in r["problems"] if p["item"] == "增值税税负率"]
    ok(any("0.50%" in p["what"] for p in low), "2026-02 税负 0.50% < 预警 1.00% → 报税负偏低")
    ok(any(p["item"] == "连续留抵" and "连续 3 个月" in p["what"] for p in r["problems"]),
       "2026-03 至 2026-05 连续 3 个月留抵 → 报连续留抵")
    ok(any(p["item"] == "进项环比突增" and "+57.14%" in p["what"] for p in r["problems"]),
       "2026-05 进项 140,000 → 220,000（+57.14%）→ 报进项突增")
    ok(any(p["item"] == "作废红冲超限" and p["lv"] == "✘" for p in r["problems"]),
       "2026-06 作废 100,000 ÷ 开票 1,613,000 = 6.20% > 5% → 报 ✘")
    ok(any(p["item"] == "零申报有开票" and p["lv"] == "✘" for p in r["problems"]),
       "2026-06 零申报却有开票 1,613,000 → 报 ✘")
    ok(any(p["item"] == "销项与收入不符" for p in r["problems"]),
       "2026-06 销项 1,500,000÷1.13 = 1,327,433.63，与营业收入 1,200,000 差 10.62% → 报 ⚠")
    ok(any(p["item"] == "数值为负" for p in r["problems"]),
       "2026-06 附加税 -100 → 报「数值为负」")
    ok(not any(p["item"] == "本期亏损" for p in r["problems"]), "没有亏损期，不报亏损")

    print("\n例子 2：期间缺失（2026-02 没有）")
    r2 = analyze([base[0], base[2]], [], opt)
    ok(any(p["item"] == "期间缺失" and "2026-02" in p["what"] for p in r2["problems"]),
       "2026-01 和 2026-03 之间缺 2026-02 → 报「期间缺失」")
    ok(not any(p["item"] == "连续留抵" for p in r2["problems"]), "没有留抵期，不报连续留抵")

    print("\n例子 3：附加税比例、亏损却有所得税")
    r3 = analyze([
        _decl(2, "2026-01", 130000, 80000, 50000, 1000000, -50000, 5000, 20000, "否"),
    ], [], opt)
    ok(any(p["item"] == "附加税比例异常" and "40.00%" in p["what"] for p in r3["problems"]),
       "附加税 20,000 ÷ 应纳税额 50,000 = 40% → 报附加税比例异常")
    ok(any(p["item"] == "亏损却有所得税" for p in r3["problems"]),
       "利润总额 -50,000 却有所得税 5,000 → 报 ⚠")
    ok(any(p["item"] == "本期亏损" and p["lv"] == "·" for p in r3["problems"]),
       "亏损期只记一条「本期亏损」，不按税负率预警")

    print("\n例子 4：所得税税负率")
    r4 = analyze([
        _decl(2, "2026-01", 130000, 80000, 50000, 1000000, 500000, 5000, 6000, "否"),
    ], [], opt)
    ok(any(p["item"] == "所得税税负率" and "1.00%" in p["what"] for p in r4["problems"]),
       "所得税 5,000 ÷ 利润总额 500,000 = 1.00% < 预警 2.00% → 报所得税税负偏低")
    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：税负率、留抵、进项突增、作废红冲、零申报、销项收入、期间重复和缺失、"
          "负数、附加税比例、亏损都对。")
    return 0


def cmd_check(a):
    print("内置例子自检（税务风险自查）")
    rc = selftest()
    files = a.files or []
    if len(files) == 1:
        raise hk.UserError("体检要给两个文件：check 申报汇总.xlsx 发票汇总.xlsx；"
                           "不带文件就是内置例子自检")
    if len(files) >= 2:
        opt = read_opts(a)
        data = load_pair(files[0], files[1], a.decl_sheet, a.inv_sheet)
        res = analyze(data["decls"], data["invs"], opt)
        print(f"\n体检：{data['fd'].name}（{data['dname']}）+ {data['fi'].name}（{data['iname']}）")
        print("认出 " + str(len(data["dcols"])) + " 列：" +
              "、".join(DECL_NAME[r] for r in DECL_ORDER if r in data["dcols"]))
        bad = [p for p in res["problems"] if p["lv"] == "✘"]
        warn = [p for p in res["problems"] if p["lv"] == "⚠"]
        info = [p for p in res["problems"] if p["lv"] == "·"]
        print(f"✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
        for p in res["problems"]:
            where = f"（{p['period']}）" if p["period"] else ""
            print(f"  {p['lv']} {p['item']}：{p['what']}{where}")
            print(f"     怎么改：{p['fix']}")
        if not res["problems"]:
            print("  ✔ 没发现问题")
        else:
            print("\n完整清单见 risk 生成的「风险清单.xlsx」。")
    print()
    if rc:
        return rc
    if files:
        return 0
    print("自检通过。接着跑：sample 造示例，risk 申报汇总.xlsx 发票汇总.xlsx 出报告。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    f1 = hk.new_path(out_dir / "申报汇总.xlsx")
    f2 = hk.new_path(out_dir / "发票汇总.xlsx")
    head_fill = PatternFill("solid", fgColor="DCE6F1")

    decl_rows = [
        ("2026-01", 130000, 80000, 50000, 1000000, 250000, 50000, 6000, "否"),
        ("2026-02", 104000, 64000, 40000, 800000, 180000, 36000, 4800, "否"),
        ("2026-03", 143000, 90000, 53000, 1100000, 280000, 56000, 6360, "否"),
        ("2026-04", 117000, 130000, 0, 900000, 60000, 9000, 0, "否"),
        ("2026-05", 130000, 140000, 0, 1000000, 70000, 10500, 0, "否"),
        ("2026-06", 123500, 125000, 0, 950000, 55000, 8250, 0, "否"),
        ("2026-07", 136500, 210000, 0, 1050000, 40000, 6000, 0, "否"),
        ("2026-08", 156000, 100000, 56000, 1200000, 300000, 60000, 6720, "否"),
        ("2026-09", 149500, 95000, 54500, 1150000, 290000, 58000, 6540, "否"),
        ("2026-10", 0, -20000, 0, 0, -30000, 0, 0, "是"),
        ("2026-03", 143000, 90000, 53000, 1100000, 280000, 56000, 6360, "否"),
    ]
    inv_rows = [
        ("2026-01", "销项", 1130000, 1, 0, 5000),
        ("2026-01", "进项", 90400, 0, 0, 0),
        ("2026-02", "销项", 904000, 0, 0, 0),
        ("2026-02", "进项", 72320, 0, 0, 0),
        ("2026-03", "销项", 1243000, 0, 0, 0),
        ("2026-03", "进项", 101700, 0, 0, 0),
        ("2026-04", "销项", 1017000, 0, 0, 0),
        ("2026-04", "进项", 146900, 0, 0, 0),
        ("2026-05", "销项", 1130000, 3, 0, 80000),
        ("2026-05", "进项", 158200, 0, 0, 0),
        ("2026-06", "销项", 1073500, 0, 0, 0),
        ("2026-06", "进项", 141250, 0, 0, 0),
        ("2026-07", "销项", 1186500, 0, 0, 0),
        ("2026-07", "进项", 237300, 0, 0, 0),
        ("2026-08", "销项", 1500000, 0, 0, 0),
        ("2026-08", "进项", 113000, 0, 0, 0),
        ("2026-09", "销项", 1299500, 0, 0, 0),
        ("2026-09", "进项", 107350, 0, 0, 0),
        ("2026-10", "销项", 130000, 0, 0, 0),
        ("2026-10", "进项", 0, 0, 0, 0),
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "申报汇总"
    ws["A1"] = "申报汇总（示例，数字是编的）：一行一个期间"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["期间", "增值税销项", "增值税进项", "应纳税额", "营业收入", "利润总额", "所得税", "附加税", "是否零申报"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(decl_rows, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if 2 <= j <= 8:
                c.number_format = "#,##0.00"
    for j, w in enumerate([10, 13, 13, 13, 14, 13, 12, 12, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws_note = wb.create_sheet("说明")
    notes = [
        "这份示例故意留了几处问题，用来试检查：",
        "1. 2026-03 出现两次（期间重复）；",
        "2. 2026-02 应纳税额 40,000 ÷ 营业收入 800,000 = 5.00%，正常；",
        "3. 2026-04 至 2026-07 进项大于销项，连续 4 个月留抵；",
        "4. 2026-07 进项 210,000，比上月 125,000 涨 68.00%（进项环比较突增阈值为 50%）；",
        "5. 2026-05 作废 80,000 ÷ 开票 1,288,200 = 6.21%（超过 5%）；",
        "6. 2026-08 销项开票 1,500,000 ÷ 1.13 = 1,327,433.63，营业收入 1,200,000，差 10.62%；",
        "7. 2026-10 填了零申报，发票汇总却有开票 130,000；",
        "8. 2026-10 增值税进项 -20,000，是负数。",
        "",
        "手算核对：2026-01 税负 50,000 ÷ 1,000,000 = 5.00%；综合税负 253,500 ÷ 9,150,000 = 2.77%。",
    ]
    for i, t in enumerate(notes, 1):
        ws_note.cell(i, 1, t)
    ws_note.column_dimensions["A"].width = 100

    wb.save(str(f1))

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "发票汇总"
    ws2["A1"] = "发票汇总（示例）：一个期间可以有多行，进项、销项各一行"
    ws2["A1"].font = Font(bold=True, size=12)
    head2 = ["期间", "类型", "开票金额", "作废张数", "红冲张数", "作废金额"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(inv_rows, 4):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if j in (3, 6):
                c.number_format = "#,##0.00"
    for j, w in enumerate([10, 8, 14, 10, 10, 13], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws2n = wb2.create_sheet("说明")
    for i, t in enumerate([
        "开票金额是价税合计（含税），作废金额是作废和红冲的合计金额。",
        "2026-05 销项作废 80,000、3 张；2026-06 之前一直正常。",
        "2026-08 销项 1,500,000 比营业收入对应的 1,356,000 多 144,000。",
        "2026-10 零申报，却开了 130,000 的销项发票。",
    ], 1):
        ws2n.cell(i, 1, t)
    ws2n.column_dimensions["A"].width = 90

    wb2.save(str(f2))

    print(f"已存：{f1}")
    print(f"已存：{f2}")
    print("申报 11 行（2026-01 至 2026-10，外加一行重复的 2026-03），发票 20 行。")
    print("跑完 risk 应该看到：综合增值税税负率 2.77%、连续留抵 4 个月、进项突增 +68.00%、"
          "作废红冲 6.21%、零申报有开票、销项与收入差 10.62%、期间重复、负数。")
    print("\n接着跑：risk 申报汇总.xlsx 发票汇总.xlsx　和　check 申报汇总.xlsx 发票汇总.xlsx")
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
    p = argparse.ArgumentParser(prog="sf.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("risk", help="出税负分析、风险清单、汇总三份 Excel")
    c.add_argument("decl_file", help="申报汇总文件（xlsx/csv：期间、增值税销项、增值税进项、应纳税额、"
                                     "营业收入、利润总额、所得税、附加税、是否零申报）")
    c.add_argument("inv_file", help="发票汇总文件（xlsx/csv：期间、类型、开票金额、作废张数、红冲张数、作废金额）")
    c.add_argument("--decl-sheet", help="申报表在 Excel 的第几张表")
    c.add_argument("--inv-sheet", help="发票汇总在 Excel 的第几张表")
    c.add_argument("--vat-warn", help="增值税税负率预警线，默认 1（即 1%%）")
    c.add_argument("--cit-warn", help="所得税税负率预警线，默认 2（即 2%%）")
    c.add_argument("--spike", help="进项环比突增阈值，默认 50（即 50%%）")
    c.add_argument("--void-warn", help="作废+红冲金额占开票金额阈值，默认 5（即 5%%）")
    c.add_argument("--rev-tol", help="销项÷1.13 与营业收入差异阈值，默认 5（即 5%%）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带两个文件=体检并列出问题")
    c.add_argument("files", nargs="*", help="申报汇总 发票汇总（两个都给才是体检）")
    c.add_argument("--decl-sheet")
    c.add_argument("--inv-sheet")
    c.add_argument("--vat-warn")
    c.add_argument("--cit-warn")
    c.add_argument("--spike")
    c.add_argument("--void-warn")
    c.add_argument("--rev-tol")

    c = s.add_parser("sample", help="造示例：申报汇总.xlsx + 发票汇总.xlsx（含问题）")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"risk": cmd_risk, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
