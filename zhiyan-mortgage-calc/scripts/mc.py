"""房贷计算器：等额本息 / 等额本金月供和总利息，商贷 + 公积金组合贷，LPR 加点、
从第 N 期起调利率，一次或多次提前还款后「缩短期限」和「减少月供」两种方式的利息对比；
出逐月还款计划 Excel 和对比说明 Markdown。参数可以命令行给，也可以读一份参数 Excel。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import math
import re
import sys
from datetime import date
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import hk_route as hk

DISCLAIM = ("本结果按公认的等额本息 / 等额本金公式逐月计算，利息按月利率 = 年利率 ÷ 12、"
            "每期利息四舍五入到分；不是银行合同，实际月供、利息和提前还款规则以贷款银行为准。")

MAX_YEARS = 30
RATE_HARD = (0.0, 15.0)                 # 超出直接算错（年利率 %）
RATE_SOFT = {"商贷": (2.5, 7.0), "公积金": (1.5, 4.5)}   # 超出提醒
BP_SOFT = (-150, 200)

METHODS = {"等额本息": "等额本息", "本息": "等额本息", "ei": "等额本息", "annuity": "等额本息",
           "等额本金": "等额本金", "本金": "等额本金", "ep": "等额本金", "linear": "等额本金"}

PARAM_ALIASES = {
    "loan": ("商贷金额", "商业贷款金额", "商业贷款", "贷款金额", "贷款总额", "商贷本金", "商贷"),
    "rate": ("商贷年利率", "商贷利率", "商业贷款利率", "执行利率", "年利率", "利率"),
    "lpr": ("lpr", "贷款市场报价利率", "lpr利率"),
    "bp": ("加点", "加点基点", "基点", "lpr加点"),
    "years": ("商贷年限", "商业贷款年限", "贷款年限", "年限", "期限"),
    "method": ("商贷还款方式", "还款方式"),
    "fund": ("公积金金额", "公积金贷款金额", "公积金贷款", "公积金本金"),
    "fund_rate": ("公积金年利率", "公积金利率", "公积金贷款利率"),
    "fund_years": ("公积金年限", "公积金贷款年限"),
    "fund_method": ("公积金还款方式",),
    "start": ("首次还款月份", "首期还款月份", "首次还款日期", "首期还款日期", "首次还款"),
    "loan_date": ("放款日期", "放款月份", "放款日"),
}
PARAM_NAME = {"loan": "商贷金额", "rate": "商贷年利率", "lpr": "LPR", "bp": "加点",
              "years": "商贷年限", "method": "还款方式", "fund": "公积金金额",
              "fund_rate": "公积金年利率", "fund_years": "公积金年限",
              "fund_method": "公积金还款方式", "start": "首次还款月份", "loan_date": "放款日期"}


# ---------- 小工具 ----------

def r2(x):
    return float(Decimal(repr(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def money(x):
    return f"{x:,.2f}"


def wan(x):
    return f"{x / 1e4:,.2f} 万"


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return re.sub(r"[\s:：]+", "", s)


def add_months(d, n):
    y, m = divmod(d.month - 1 + n, 12)
    return date(d.year + y, m + 1, 1)


def parse_month(v):
    """认月份：2026-01、2026/1、2026年1月、2026-01-15、Excel 日期"""
    if v is None:
        return None
    if hasattr(v, "year") and hasattr(v, "month"):
        return date(v.year, v.month, 1)
    s = str(v).strip()
    m = re.fullmatch(r"(\d{4})\s*[-/.年]\s*(\d{1,2})(?:\s*[-/.月]\s*(\d{1,2})\s*日?|\s*月)?", s) \
        or re.fullmatch(r"(\d{4})(\d{2})(\d{2})?", s)
    if not m:
        return None
    y, mo = int(m.group(1)), int(m.group(2))
    if not 1 <= mo <= 12 or not 1990 <= y <= 2100:
        return None
    return date(y, mo, 1)


def ym(d):
    return f"{d.year}-{d.month:02d}"


def parse_amount(v, unit=None):
    """金额：带「万」按万元，带「元」按元；表头写了单位按表头；都没写时 <10000 当万元，否则当元"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        x = float(v)
        if unit:
            return x * unit
        return x * 1e4 if abs(x) < 1e4 else x
    s = str(v).strip().replace(",", "").replace("，", "").replace("¥", "").replace("￥", "").replace(" ", "")
    if not s:
        return None
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)(万元|万|元)?", s)
    if not m:
        raise hk.UserError(f"金额「{v}」认不出：写成 100万、1000000元 或纯数字")
    x = float(m.group(1))
    u = m.group(2)
    if u in ("万", "万元"):
        return x * 1e4
    if u == "元":
        return x
    if unit:
        return x * unit
    return x * 1e4 if abs(x) < 1e4 else x


def parse_rate(v):
    """年利率：3.6、3.6%、0.036（小于 0.3 的按小数）都认，统一成百分数"""
    if v is None or isinstance(v, bool) or str(v).strip() == "":
        return None
    if isinstance(v, (int, float)):
        x = float(v)
    else:
        s = str(v).strip().replace("％", "%").replace(" ", "")
        m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)%?", s)
        if not m:
            raise hk.UserError(f"利率「{v}」认不出：写成 3.6 或 3.6%")
        x = float(m.group(1))
    return x * 100 if 0 < abs(x) < 0.3 else x


def parse_num(v, what):
    if v is None or str(v).strip() == "":
        return None
    try:
        return float(str(v).strip().replace("年", "").replace("基点", "").replace("bp", ""))
    except ValueError:
        raise hk.UserError(f"{what}「{v}」不是数字")


def parse_method(v):
    if v is None or str(v).strip() == "":
        return None
    s = str(v).strip().lower()
    if s not in METHODS:
        raise hk.UserError(f"还款方式「{v}」认不出：写 等额本息 或 等额本金")
    return METHODS[s]


# ---------- 参数 ----------

def blank_params():
    return {"loan": None, "rate": None, "lpr": None, "bp": None, "years": None, "method": None,
            "fund": None, "fund_rate": None, "fund_years": None, "fund_method": None,
            "start": None, "loan_date": None,
            "resets": [], "prepays": [], "src": []}


def read_params_xlsx(f, P):
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        sheets = {name: [list(r) for r in wb[name].iter_rows(values_only=True)] for name in wb.sheetnames}
    finally:
        wb.close()
    got = 0
    for name, rows in sheets.items():
        n = norm(name)
        if "提前" in n:
            got += read_prepay_rows(rows, P, name)
        elif "利率调整" in n or "调整" in n or "重定价" in n:
            got += read_reset_rows(rows, P, name)
        else:
            got += read_kv_rows(rows, P, name)
    if not got:
        raise hk.UserError("参数表里一个参数也没认出：第一张表写两列「项目 | 值」，项目写 商贷金额、年利率、年限 这类名字")
    P["src"].append(f.name)


def read_kv_rows(rows, P, sheet):
    got = 0
    for i, r in enumerate(rows, 1):
        if not r or len(r) < 2 or r[0] is None:
            continue
        label = str(r[0])
        key = norm(label)
        role = None
        for k, al in PARAM_ALIASES.items():
            if key in al:
                role = k
                break
        if role is None:
            for k, al in sorted(PARAM_ALIASES.items(), key=lambda kv: -max(len(a) for a in kv[1])):
                if any(a in key for a in al if len(a) >= 3):
                    role = k
                    break
        if role is None:
            continue
        v = r[1]
        if v is None or str(v).strip() == "":
            continue
        unit = 1e4 if "万" in label else (1 if "元" in label else None)
        set_param(P, role, v, unit, f"{sheet} 第 {i} 行")
        got += 1
    return got


def set_param(P, role, v, unit=None, where="命令行"):
    if role in ("loan", "fund"):
        P[role] = parse_amount(v, unit)
    elif role in ("rate", "lpr", "fund_rate"):
        P[role] = parse_rate(v)
    elif role in ("years", "fund_years", "bp"):
        P[role] = parse_num(v, PARAM_NAME[role])
    elif role in ("method", "fund_method"):
        P[role] = parse_method(v)
    elif role in ("start", "loan_date"):
        d = parse_month(v)
        if d is None:
            raise hk.UserError(f"{where}：{PARAM_NAME[role]}「{v}」认不出，写成 2026-01")
        P[role] = d


def header_index(rows, keys):
    for i, r in enumerate(rows[:5]):
        hs = [norm(x) for x in (r or [])]
        idx = {}
        for k, al in keys.items():
            for j, h in enumerate(hs):
                if h and any(a in h for a in al):
                    idx[k] = j
                    break
        if len(idx) >= 2:
            return i, idx, [str(x or "") for x in r]
    return None, {}, []


def which_loan(v):
    s = str(v or "").strip()
    return "公积金" if "公积金" in s else "商贷"


def read_prepay_rows(rows, P, sheet):
    h, idx, head = header_index(rows, {"loan": ("贷款", "类型"), "when": ("期", "月份", "日期", "时间"),
                                       "amt": ("金额", "还款额")})
    if h is None or "when" not in idx or "amt" not in idx:
        return 0
    unit = 1e4 if "万" in head[idx["amt"]] else (1 if "元" in head[idx["amt"]] else None)
    got = 0
    for i, r in enumerate(rows[h + 1:], h + 2):
        if not r or all(x is None or str(x).strip() == "" for x in r):
            continue
        when, amt = r[idx["when"]], r[idx["amt"]]
        if when is None or amt is None:
            continue
        P["prepays"].append({"loan": which_loan(r[idx["loan"]]) if "loan" in idx else "商贷",
                             "when": when, "amt": parse_amount(amt, unit), "where": f"{sheet} 第 {i} 行"})
        got += 1
    return got


def read_reset_rows(rows, P, sheet):
    h, idx, _ = header_index(rows, {"loan": ("贷款", "类型"), "when": ("期", "月份", "日期", "时间"),
                                    "lpr": ("lpr",), "rate": ("利率",)})
    if h is None or "when" not in idx:
        return 0
    got = 0
    for i, r in enumerate(rows[h + 1:], h + 2):
        if not r or r[idx["when"]] is None:
            continue
        lpr = parse_rate(r[idx["lpr"]]) if "lpr" in idx and idx.get("lpr") != idx.get("rate") else None
        rate = parse_rate(r[idx["rate"]]) if "rate" in idx and idx.get("rate") != idx.get("lpr") else None
        if lpr is None and rate is None:
            continue
        P["resets"].append({"loan": which_loan(r[idx["loan"]]) if "loan" in idx else "商贷",
                            "when": r[idx["when"]], "rate": rate, "lpr": lpr, "where": f"{sheet} 第 {i} 行"})
        got += 1
    return got


def split_spec(s, what):
    m = re.fullmatch(r"\s*(.+?)\s*[:：=]\s*(.+?)\s*", str(s))
    if not m:
        raise hk.UserError(f"{what}「{s}」格式不对：写成 期数或月份:值，例如 13:3.3 或 2027-06:20万")
    return m.group(1), m.group(2)


def gather(a):
    P = blank_params()
    if getattr(a, "file", None):
        f = hk.need_file(a.file, ".xlsx", ".xlsm")
        read_params_xlsx(f, P)
    for role in ("loan", "rate", "lpr", "bp", "years", "method", "fund", "fund_rate",
                 "fund_years", "fund_method", "start", "loan_date"):
        v = getattr(a, role, None)
        if v is not None:
            set_param(P, role, v)
    for s in a.reset or []:
        w, v = split_spec(s, "--reset")
        P["resets"].append({"loan": "商贷", "when": w, "rate": parse_rate(v), "lpr": None, "where": f"--reset {s}"})
    for s in a.lpr_reset or []:
        w, v = split_spec(s, "--lpr-reset")
        P["resets"].append({"loan": "商贷", "when": w, "rate": None, "lpr": parse_rate(v), "where": f"--lpr-reset {s}"})
    for s in a.fund_reset or []:
        w, v = split_spec(s, "--fund-reset")
        P["resets"].append({"loan": "公积金", "when": w, "rate": parse_rate(v), "lpr": None, "where": f"--fund-reset {s}"})
    for s in a.prepay or []:
        w, v = split_spec(s, "--prepay")
        P["prepays"].append({"loan": "商贷", "when": w, "amt": parse_amount(v), "where": f"--prepay {s}"})
    for s in a.fund_prepay or []:
        w, v = split_spec(s, "--fund-prepay")
        P["prepays"].append({"loan": "公积金", "when": w, "amt": parse_amount(v), "where": f"--fund-prepay {s}"})
    if P["start"] is None:
        P["start"] = add_months(date.today(), 1)
        P["start_default"] = True
    return P


def period_of(when, start):
    """第几期：写 24、第24期，或写月份 2027-06（那个月还完月供后）"""
    if isinstance(when, (int, float)) and not isinstance(when, bool):
        return int(when), None
    s = str(when).strip()
    m = re.fullmatch(r"第?\s*(\d{1,3})\s*期?(?:后|起)?", s)
    if m:
        return int(m.group(1)), None
    d = parse_month(when)
    if d is None:
        return None, f"「{when}」既不是期数也不是月份"
    return (d.year - start.year) * 12 + d.month - start.month + 1, d


# ---------- 校验 ----------

def validate(P):
    """返回 (问题列表, 两笔贷款的规格)；问题 = (级别, 位置, 说明, 怎么改)"""
    prob = []

    def add(lv, where, what, fix):
        prob.append((lv, where, what, fix))

    loans, declared = [], set()
    if (P["loan"] or 0) <= 0 and (P["fund"] or 0) <= 0:
        add("✘", "金额", "商贷金额和公积金金额都没给（或 ≤0）", "至少给一笔：--loan 100万 或参数表里写「商贷金额（万元）」")
    for kind, amt_k, rate_k, years_k, meth_k in (("商贷", "loan", "rate", "years", "method"),
                                                  ("公积金", "fund", "fund_rate", "fund_years", "fund_method")):
        amt = P[amt_k]
        if amt is None or amt == 0:
            continue
        declared.add(kind)
        if amt < 0:
            add("✘", f"{kind}金额", f"金额是负数 {amt:,.0f}", "改成正数")
            continue
        if amt < 1e4:
            add("⚠", f"{kind}金额", f"只有 {amt:,.2f} 元，像是把万元写成了元", "金额带上单位：100万 或 1000000元")
        rate = P[rate_k]
        if kind == "商贷" and rate is None and P["lpr"] is not None:
            rate = P["lpr"] + (P["bp"] or 0) / 100
        if kind == "商贷" and P["lpr"] is not None and P["rate"] is not None:
            add("⚠", "商贷利率", f"同时给了年利率 {P['rate']:g}% 和 LPR {P['lpr']:g}%，按年利率算",
                "只留一种：固定利率写年利率，LPR 浮动写 LPR + 加点")
        if P["bp"] is not None and not BP_SOFT[0] <= P["bp"] <= BP_SOFT[1]:
            add("⚠", "加点", f"加点 {P['bp']:g} 基点不常见（1 基点 = 0.01%）",
                "核对一下：减 45 个基点写 -45，不是 -0.45")
        if rate is None:
            add("✘", f"{kind}利率", "没给年利率", f"{'--rate 3.6 或 --lpr 3.5 --bp -30' if kind == '商贷' else '--fund-rate 2.85'}")
            continue
        if not RATE_HARD[0] < rate <= RATE_HARD[1]:
            add("✘", f"{kind}利率", f"年利率 {rate:g}% 不合理", "年利率写百分数，例如 3.6 表示 3.6%；0.036 也认")
        elif not RATE_SOFT[kind][0] <= rate <= RATE_SOFT[kind][1]:
            lo, hi = RATE_SOFT[kind]
            add("⚠", f"{kind}利率", f"年利率 {rate:g}% 超出常见范围 {lo:g}%–{hi:g}%", "核对合同上的执行利率；没错就忽略")
        years = P[years_k] if P[years_k] is not None else (P["years"] if kind == "公积金" else None)
        if years is None:
            add("✘", f"{kind}年限", "没给贷款年限", "--years 30（公积金不写就跟商贷一样）")
            continue
        if years <= 0 or abs(years * 12 - round(years * 12)) > 1e-6:
            add("✘", f"{kind}年限", f"年限 {years:g} 不对", "写正数，按月能整除（例如 30、25、0.5）")
            continue
        if years > MAX_YEARS:
            add("✘", f"{kind}年限", f"年限 {years:g} 年超过 {MAX_YEARS} 年上限", f"房贷最长 {MAX_YEARS} 年，改成 30 或更短")
            continue
        method = P[meth_k] or (P["method"] if kind == "公积金" else None) or "等额本息"
        loans.append({"kind": kind, "P": amt, "n": int(round(years * 12)), "rate": rate, "method": method,
                      "lpr_bp": (P["bp"] or 0) if (kind == "商贷" and P["rate"] is None and P["lpr"] is not None) else None,
                      "resets": {}, "prepays": {}})

    start = P["start"]
    if P["loan_date"] and start <= P["loan_date"]:
        add("✘", "日期", f"首次还款月份 {ym(start)} 不晚于放款月份 {ym(P['loan_date'])}",
            "首次还款一般在放款的下个月，改其中一个")
    by = {L["kind"]: L for L in loans}

    for rs in P["resets"]:
        L = by.get(rs["loan"])
        if L is None and rs["loan"] in declared:
            continue          # 这笔贷款本身参数有错，上面已经报过
        if L is None:
            add("⚠", rs["where"], f"给了{rs['loan']}的利率调整，但没有{rs['loan']}", "删掉这条或补上这笔贷款")
            continue
        k, d = period_of(rs["when"], start)
        if k is None:
            add("✘", rs["where"], f"利率调整时间{d}", "写第几期（13）或月份（2027-01）")
            continue
        if k < 1:
            add("✘", rs["where"], f"利率调整月份 {ym(d)} 早于首次还款月份 {ym(start)}", "调整只能从第 1 期以后开始，改月份")
            continue
        if k > L["n"]:
            add("✘", rs["where"], f"从第 {k} 期起调，但{L['kind']}一共只有 {L['n']} 期", "改小期数，或核对年限")
            continue
        if rs["lpr"] is not None:
            if L["lpr_bp"] is None:
                add("⚠", rs["where"], "给的是新 LPR，但商贷不是按 LPR 加点定的，按「新 LPR + 0 基点」算",
                    "固定利率的调整用 --reset 写新执行利率")
            new = rs["lpr"] + (L["lpr_bp"] or 0) / 100
        else:
            new = rs["rate"]
        if new is None or not RATE_HARD[0] < new <= RATE_HARD[1]:
            add("✘", rs["where"], f"调整后年利率 {new}% 不合理", "写百分数，例如 3.3")
            continue
        if k in L["resets"]:
            add("⚠", rs["where"], f"第 {k} 期有两条利率调整，按后一条", "删掉重复的")
        L["resets"][k] = new

    order = []
    for pp in P["prepays"]:
        L = by.get(pp["loan"])
        if L is None and pp["loan"] in declared:
            continue
        if L is None:
            add("✘", pp["where"], f"给了{pp['loan']}的提前还款，但没有{pp['loan']}", "删掉这条或补上这笔贷款")
            continue
        k, d = period_of(pp["when"], start)
        if k is None:
            add("✘", pp["where"], f"提前还款时间{d}", "写第几期后（24）或月份（2027-06）")
            continue
        if k < 1:
            add("✘", pp["where"], f"提前还款月份 {ym(d)} 早于首次还款月份 {ym(start)}",
                "提前还款至少在还完第 1 期之后，改月份")
            continue
        if k >= L["n"]:
            add("✘", pp["where"], f"第 {k} 期后提前还款，但{L['kind']}只有 {L['n']} 期", "改小期数")
            continue
        if pp["amt"] is None or pp["amt"] <= 0:
            add("✘", pp["where"], "提前还款金额 ≤0", "写正数，例如 20万")
            continue
        order.append((pp["where"], k))
        L["prepays"][k] = L["prepays"].get(k, 0) + pp["amt"]
    ks = [k for _, k in order]
    if ks != sorted(ks):
        add("⚠", "提前还款", "提前还款不是按时间先后写的，已按期数排好再算", "按时间顺序写，方便自己核对")

    # 金额超剩余本金：按「缩短期限」和「减少月供」各模拟一遍
    for L in loans:
        if not L["prepays"]:
            continue
        for mode in ("缩短期限", "减少月供"):
            try:
                simulate(L, mode)
            except PrepayTooBig as e:
                add("✘", f"{L['kind']}提前还款", f"第 {e.k} 期后提前还 {money(e.amt)} 元，"
                    f"超过当时剩余本金 {money(e.left)} 元（{mode}）",
                    f"最多还 {money(e.left)} 元（等于一次结清）")
                break
    return prob, loans


# ---------- 计算 ----------

class PrepayTooBig(Exception):
    def __init__(self, k, amt, left):
        super().__init__(k)
        self.k, self.amt, self.left = k, amt, left


def annuity(B, n, r):
    if n <= 0:
        return B
    if r == 0:
        return r2(B / n)
    q = (1 + r) ** n
    return r2(B * r * q / (q - 1))


def simulate(L, mode=None):
    """逐月算一笔贷款。mode=None 不提前还款；缩短期限 / 减少月供 两种方式处理提前还款。
    每期：利息 = 上期剩余本金 × 月利率（四舍五入到分）；最后一期把零头收掉。"""
    B = float(L["P"])
    n_cur = L["n"]
    rate = L["rate"]
    r = rate / 100 / 12
    method = L["method"]
    pay = annuity(B, n_cur, r) if method == "等额本息" else None
    pp = r2(B / n_cur) if method == "等额本金" else None
    rows, cum, k = [], 0.0, 0
    while B > 0.004 and k < 1000:
        k += 1
        if k in L["resets"]:
            rate = L["resets"][k]
            r = rate / 100 / 12
            if method == "等额本息":
                pay = annuity(B, n_cur - k + 1, r)
        interest = r2(B * r)
        if method == "等额本息":
            principal = r2(pay - interest)
        else:
            principal = pp
        if k >= n_cur or principal >= B:
            principal = r2(B)
        B = r2(B - principal)
        cum = r2(cum + interest)
        extra = 0.0
        if mode and k in L["prepays"] and B > 0:
            amt = r2(L["prepays"][k])
            if amt > B + 0.004:
                raise PrepayTooBig(k, amt, B)
            extra = amt
            B = r2(B - amt)
            if B > 0:
                if mode == "缩短期限":
                    if method == "等额本息":
                        if r == 0:
                            n_rem = math.ceil(B / pay - 1e-9)
                        else:
                            x = 1 - B * r / pay
                            n_rem = math.ceil(-math.log(x) / math.log(1 + r) - 1e-9) if x > 0 else n_cur - k
                        n_rem = max(1, min(n_rem, n_cur - k))
                        n_cur = k + n_rem
                        pay = annuity(B, n_rem, r)
                    else:
                        n_rem = max(1, min(math.ceil(B / pp - 1e-9), n_cur - k))
                        n_cur = k + n_rem
                        pp = r2(B / n_rem)
                else:
                    rem = n_cur - k
                    if method == "等额本息":
                        pay = annuity(B, rem, r)
                    else:
                        pp = r2(B / rem)
        rows.append({"k": k, "pay": r2(principal + interest), "principal": principal, "interest": interest,
                     "extra": extra, "left": B, "cum": cum, "rate": rate})
    return rows


def summarize(rows):
    return {"n": len(rows), "interest": r2(sum(x["interest"] for x in rows)),
            "total": r2(sum(x["pay"] + x["extra"] for x in rows)),
            "first": rows[0]["pay"] if rows else 0, "last": rows[-1]["pay"] if rows else 0,
            "max": max((x["pay"] for x in rows), default=0)}


def merge(parts):
    """多笔贷款按期数合并"""
    n = max(len(p) for p in parts.values())
    out = []
    cum = 0.0
    for i in range(n):
        row = {"k": i + 1, "pay": 0.0, "principal": 0.0, "interest": 0.0, "extra": 0.0, "left": 0.0, "by": {}}
        for kind, p in parts.items():
            if i < len(p):
                x = p[i]
                row["by"][kind] = x
                for f in ("pay", "principal", "interest", "extra", "left"):
                    row[f] = r2(row[f] + x[f])
        cum = r2(cum + row["interest"])
        row["cum"] = cum
        out.append(row)
    return out


def scenarios(loans):
    has_pre = any(L["prepays"] for L in loans)
    modes = [("不提前还款", None)] + ([("缩短期限", "缩短期限"), ("减少月供", "减少月供")] if has_pre else [])
    res = {}
    for name, mode in modes:
        parts = {L["kind"]: simulate(L, mode) for L in loans}
        res[name] = {"parts": parts, "rows": merge(parts),
                     "sum": {k: summarize(v) for k, v in parts.items()}}
        res[name]["all"] = summarize(res[name]["rows"])
    return res


def alt_method(loans):
    """同样的钱换另一种还款方式（不提前还款），对比总利息"""
    out = {}
    for m in ("等额本息", "等额本金"):
        parts = {L["kind"]: simulate(dict(L, method=m, prepays={}), None) for L in loans}
        rows = merge(parts)
        out[m] = summarize(rows)
    return out


# ---------- 输出 ----------

def write_xlsx(out, P, loans, res, alt, prob):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    pre_fill = PatternFill("solid", fgColor="FFEB9C")
    rate_fill = PatternFill("solid", fgColor="E2EFDA")
    wb = Workbook()
    ws = wb.active
    ws.title = "汇总"
    ws["A1"] = "房贷还款计划汇总"
    ws["A1"].font = Font(bold=True, size=13)
    row = 3

    def line(*vals, bold=False, fill=None):
        nonlocal row
        for j, v in enumerate(vals, 1):
            c = ws.cell(row, j, v)
            if bold:
                c.font = Font(bold=True)
            if fill:
                c.fill = fill
            if isinstance(v, float):
                c.number_format = "#,##0.00"
        row += 1

    line("一、贷款参数", bold=True)
    line("贷款", "金额（元）", "年利率（%）", "期数（月）", "还款方式", "利率调整", "提前还款", bold=True, fill=head_fill)
    for L in loans:
        line(L["kind"], float(L["P"]), L["rate"], L["n"], L["method"],
             "；".join(f"第{k}期起 {v:g}%" for k, v in sorted(L["resets"].items())) or "无",
             "；".join(f"第{k}期后 {money(v)}" for k, v in sorted(L["prepays"].items())) or "无")
    line(f"首次还款月份：{ym(P['start'])}" + ("（没给，按下个月算）" if P.get("start_default") else ""))
    row += 1
    line("二、方案对比", bold=True)
    line("方案", "总期数", "结清月份", "首期月供", "最高月供", "总利息", "提前还款合计", "比不提前省利息",
         bold=True, fill=head_fill)
    base_i = res["不提前还款"]["all"]["interest"]
    for name, s in res.items():
        a = s["all"]
        extra = r2(sum(x["extra"] for x in s["rows"]))
        line(name, a["n"], ym(add_months(P["start"], a["n"] - 1)), a["first"], a["max"], a["interest"],
             extra, r2(base_i - a["interest"]))
    row += 1
    line("三、还款方式对比（同样的钱、不提前还款）", bold=True)
    line("还款方式", "首期月供", "末期月供", "总利息", "总还款", bold=True, fill=head_fill)
    for m, a in alt.items():
        line(m, a["first"], a["last"], a["interest"], a["total"])
    row += 1
    line("口径", bold=True)
    for t in (DISCLAIM,
              "月利率 = 年利率 ÷ 12；每期利息 = 上期剩余本金 × 月利率，四舍五入到分；最后一期把零头收掉。",
              "利率调整：从指定那一期起按新利率计息，等额本息按剩余本金和剩余期数重算月供。",
              "提前还款：在指定那一期正常还款之后立刻还，不算当月零散天数的利息，不算违约金。"):
        line(t)
    if prob:
        row += 1
        line("参数提醒", bold=True)
        for lv, where, what, _ in prob:
            line(f"{lv} {where}：{what}")
    for j, w in enumerate([16, 14, 14, 14, 12, 16, 22, 16], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    combo = len(loans) > 1
    for name, s in res.items():
        ws = wb.create_sheet(f"计划-{name}")
        head = ["期数", "还款月份", "月供", "本金", "利息", "提前还款", "剩余本金", "累计利息"]
        if combo:
            for L in loans:
                head += [f"{L['kind']}月供", f"{L['kind']}本金", f"{L['kind']}利息", f"{L['kind']}剩余",
                         f"{L['kind']}年利率%"]
        else:
            head.append("年利率%")
        for j, h in enumerate(head, 1):
            c = ws.cell(1, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center")
        prev_rate = {}
        for i, x in enumerate(s["rows"], 2):
            vals = [x["k"], ym(add_months(P["start"], x["k"] - 1)), x["pay"], x["principal"], x["interest"],
                    x["extra"] or None, x["left"], x["cum"]]
            changed = False
            if combo:
                for L in loans:
                    y = x["by"].get(L["kind"])
                    if y:
                        vals += [y["pay"], y["principal"], y["interest"], y["left"], y["rate"]]
                        changed |= prev_rate.get(L["kind"], y["rate"]) != y["rate"]
                        prev_rate[L["kind"]] = y["rate"]
                    else:
                        vals += [None] * 5
            else:
                y = x["by"][loans[0]["kind"]]
                vals.append(y["rate"])
                changed = prev_rate.get(0, y["rate"]) != y["rate"]
                prev_rate[0] = y["rate"]
            for j, v in enumerate(vals, 1):
                c = ws.cell(i, j, v)
                if isinstance(v, float) and not head[j - 1].endswith("%"):
                    c.number_format = "#,##0.00"
                if x["extra"] and j == 6:
                    c.fill = pre_fill
            if changed:
                ws.cell(i, 1).fill = rate_fill
        n = len(s["rows"]) + 2
        ws.cell(n, 1, "合计").font = Font(bold=True)
        for j, f in ((3, "pay"), (4, "principal"), (5, "interest"), (6, "extra")):
            c = ws.cell(n, j, r2(sum(x[f] for x in s["rows"])))
            c.number_format = "#,##0.00"
            c.font = Font(bold=True)
        ws.freeze_panes = "C2"
        for j in range(1, len(head) + 1):
            ws.column_dimensions[get_column_letter(j)].width = 9 if j == 1 else 13
    wb.save(str(out))


def write_md(out, P, loans, res, alt, prob):
    L_ = []
    w = L_.append
    w("# 房贷还款对比说明\n")
    w(f"> {DISCLAIM}\n")
    w("## 一、贷款情况\n")
    w("| 贷款 | 金额 | 年利率 | 期数 | 还款方式 | 利率调整 | 提前还款 |")
    w("|---|---:|---:|---:|---|---|---|")
    for L in loans:
        w(f"| {L['kind']} | {wan(L['P'])} | {L['rate']:g}%"
          + (f"（LPR {'减' if L['lpr_bp'] < 0 else '加'} {abs(L['lpr_bp']):g} 基点）" if L["lpr_bp"] is not None else "")
          + f" | {L['n']} | {L['method']} | "
          + ("；".join(f"第 {k} 期起 {v:g}%" for k, v in sorted(L["resets"].items())) or "无") + " | "
          + ("；".join(f"第 {k} 期后 {wan(v)}" for k, v in sorted(L["prepays"].items())) or "无") + " |")
    w(f"\n首次还款月份 {ym(P['start'])}" + ("（没给，按下个月算）。" if P.get("start_default") else "。"))
    base = res["不提前还款"]
    w("\n## 二、不提前还款\n")
    a = base["all"]
    w(f"- 首期月供 **{money(a['first'])} 元**，" + (f"末期月供 {money(a['last'])} 元，" if abs(a["last"] - a["first"]) > 1 else "")
      + f"共 {a['n']} 期，到 {ym(add_months(P['start'], a['n'] - 1))} 还清。")
    w(f"- 总利息 **{money(a['interest'])} 元**，本息合计 {money(a['total'])} 元。")
    if len(loans) > 1:
        for k, s in base["sum"].items():
            w(f"- 其中{k}：首期 {money(s['first'])} 元，总利息 {money(s['interest'])} 元。")
    if any(L["resets"] for L in loans):
        w("- 已按利率调整算：等额本息在调整那一期按剩余本金、剩余期数重算月供。")
    if "缩短期限" in res:
        w("\n## 三、提前还款：缩短期限 vs 减少月供\n")
        w("| 方案 | 总期数 | 结清月份 | 总利息 | 比不提前省利息 | 提前还款后首期月供 |")
        w("|---|---:|---|---:|---:|---:|")
        first_k = min(k for L in loans for k in L["prepays"])
        for name, s in res.items():
            aa = s["all"]
            after = s["rows"][first_k]["pay"] if len(s["rows"]) > first_k else 0
            w(f"| {name} | {aa['n']} | {ym(add_months(P['start'], aa['n'] - 1))} | {money(aa['interest'])} | "
              f"{money(r2(a['interest'] - aa['interest']))} | {money(after)} |")
        sh, rd = res["缩短期限"]["all"], res["减少月供"]["all"]
        diff = r2(rd["interest"] - sh["interest"])
        w("")
        less = "、".join(f"{k}少还 {res['减少月供']['sum'][k]['n'] - res['缩短期限']['sum'][k]['n']} 期"
                         f"（{res['缩短期限']['sum'][k]['n']} 期结清）"
                         for k in res["缩短期限"]["sum"] if any(L["kind"] == k and L["prepays"] for L in loans))
        w(f"- **缩短期限**比减少月供再多省 **{money(diff)} 元**利息，{less}，"
          "但月供基本不变，每月压力和原来一样。")
        w("- **减少月供**：期限不变，之后每月少还一些，现金流更松，总利息省得少。")
        w("- 怎么选：手上现金充裕、收入稳定、想少付利息 → 缩短期限；收入有波动、想留现金应急或另作他用 → 减少月供。"
          "部分银行只允许其中一种，或限制提前还款次数和起点金额，先问清楚。")
    w("\n## 四、等额本息 vs 等额本金（同样的钱、不提前还款）\n")
    w("| 还款方式 | 首期月供 | 末期月供 | 总利息 |")
    w("|---|---:|---:|---:|")
    for m, x in alt.items():
        w(f"| {m} | {money(x['first'])} | {money(x['last'])} | {money(x['interest'])} |")
    ei, ep = alt["等额本息"], alt["等额本金"]
    w(f"\n等额本金少付利息 {money(r2(ei['interest'] - ep['interest']))} 元，但首期多还 "
      f"{money(r2(ep['first'] - ei['first']))} 元，前几年压力大；等额本息每月一样，好安排。")
    w("\n## 五、口径\n")
    w("- 月利率 = 年利率 ÷ 12；每期利息 = 上期剩余本金 × 月利率，四舍五入到分；最后一期把零头收掉。")
    w("- 等额本息月供 = 本金 × 月利率 × (1+月利率)^期数 ÷ [(1+月利率)^期数 − 1]，四舍五入到分。")
    w("- 等额本金每月本金 = 本金 ÷ 期数（到分），利息按剩余本金逐月递减。")
    w("- LPR 加点：执行利率 = LPR + 加点 ÷ 100（1 基点 = 0.01%）；调整从指定那一期起生效，银行的重定价日以合同为准。")
    w("- 提前还款：在指定那一期正常还款后立刻还；缩短期限 = 月供尽量不变、按剩余本金重算期数（向上取整后月供略降）；"
      "减少月供 = 期数不变、按剩余本金重算月供。不算违约金、不算当月零散天数利息。")
    w("- 组合贷：商贷和公积金分开算再逐月相加。")
    if prob:
        w("\n## 六、参数提醒\n")
        for lv, where, what, fix in prob:
            w(f"- {lv} {where}：{what}（{fix}）")
    w("\n> 以上是测算，不是银行合同；实际以贷款银行的还款计划为准。")
    out.write_text("\n".join(L_) + "\n", encoding="utf-8")


# ---------- 命令 ----------

def cmd_calc(a):
    P = gather(a)
    prob, loans = validate(P)
    bad = [p for p in prob if p[0] == "✘"]
    if bad:
        msg = "；".join(f"{w}：{t}" for _, w, t, _ in bad[:3])
        raise hk.UserError(f"参数有 {len(bad)} 处不对（{msg}）。先跑 check 看怎么改")
    res = scenarios(loans)
    alt = alt_method(loans)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "还款计划.xlsx")
    md = hk.new_path(out_dir / "还款对比说明.md")
    write_xlsx(xls, P, loans, res, alt, prob)
    write_md(md, P, loans, res, alt, prob)

    print("参数：" + ("、".join(P["src"]) + " + 命令行" if P["src"] else "命令行"))
    for L in loans:
        print(f"  {L['kind']}：{wan(L['P'])}，年利率 {L['rate']:g}%，{L['n']} 期，{L['method']}"
              + (f"，第 {'、'.join(str(k) for k in sorted(L['resets']))} 期起调利率" if L["resets"] else "")
              + (f"，提前还款 {len(L['prepays'])} 次" if L["prepays"] else ""))
    print(f"  首次还款 {ym(P['start'])}" + ("（没给，按下个月）" if P.get("start_default") else ""))
    base = res["不提前还款"]["all"]
    print(f"\n不提前还款：首期月供 {money(base['first'])} 元，总利息 {money(base['interest'])} 元，"
          f"本息合计 {money(base['total'])} 元，{base['n']} 期")
    if len(loans) > 1:
        for k, s in res["不提前还款"]["sum"].items():
            print(f"  {k}：首期 {money(s['first'])} 元，总利息 {money(s['interest'])} 元")
    if "缩短期限" in res:
        for name in ("缩短期限", "减少月供"):
            s = res[name]["all"]
            print(f"{name}：总利息 {money(s['interest'])} 元（省 {money(r2(base['interest'] - s['interest']))}），"
                  f"{s['n']} 期，到 {ym(add_months(P['start'], s['n'] - 1))} 还清"
                  + ("（" + "；".join(f"{k} {v['n']} 期、利息 {money(v['interest'])}"
                                     for k, v in res[name]["sum"].items()) + "）" if len(loans) > 1 else ""))
    print("\n还款方式对比（不提前还款）：" + "；".join(
        f"{m} 首期 {money(x['first'])}、总利息 {money(x['interest'])}" for m, x in alt.items()))
    warn = [p for p in prob if p[0] == "⚠"]
    if warn:
        print(f"\n⚠ 参数提醒 {len(warn)} 条（跑 check 看详情）：" + "；".join(f"{w}：{t}" for _, w, t, _ in warn[:3]))
    print("\n已生成：")
    print(f"  {xls}")
    print(f"    {len(res) + 1} 张表：汇总、" + "、".join(f"计划-{n}" for n in res) + "（逐月本金、利息、剩余本金、累计利息）")
    print(f"  {md}")
    print("\n测算按公认公式、利息到分，不是银行合同，以银行为准。")
    return 0


def cmd_check(a):
    P = gather(a)
    prob, loans = validate(P)
    print("房贷参数检查：" + ("、".join(P["src"]) + " + 命令行" if P["src"] else "命令行"))
    for L in loans:
        print(f"  {L['kind']}：{wan(L['P'])}，{L['rate']:g}%，{L['n']} 期，{L['method']}")
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    for tag, items, head in (("✘", bad, "必须改：不改算不了或算出来是错的"), ("⚠", warn, "留意：可能填错")):
        print(f"\n{tag} {head}（{len(items)}）")
        for i, (_, where, what, fix) in enumerate(items, 1):
            print(f"  {i}. {where}　{what}")
            print(f"     怎么改：{fix}")
    print(f"\n合计：✘ {len(bad)} 条，⚠ {len(warn)} 条")
    print("先把 ✘ 改掉再跑 calc。" if bad else "✘ 没有；可以跑 calc 出还款计划和对比说明。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "房贷参数.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "房贷参数.xlsx"
    out = hk.new_path(out)
    fill = PatternFill("solid", fgColor="DCE6F1")
    start = add_months(date.today(), 1)
    wb = Workbook()
    ws = wb.active
    ws.title = "参数"
    rows = [("项目", "值", "说明"),
            ("商贷金额（万元）", 150, "只有公积金贷款就填 0"),
            ("LPR（%）", 3.5, "5 年期以上 LPR；固定利率就删掉这行和加点，改填「商贷年利率（%）」"),
            ("加点（基点）", -45, "1 基点 = 0.01%，减 45 个基点写 -45；执行利率 = 3.5% − 0.45% = 3.05%"),
            ("商贷年限", 30, "最长 30 年"),
            ("还款方式", "等额本息", "等额本息 或 等额本金"),
            ("公积金金额（万元）", 60, "纯商贷填 0"),
            ("公积金年利率（%）", 2.85, ""),
            ("公积金年限", 30, "不填就跟商贷一样"),
            ("公积金还款方式", "等额本息", "不填就跟商贷一样"),
            ("放款日期", ym(add_months(start, -1)), "可不填；填了会检查首次还款是不是在放款之后"),
            ("首次还款月份", ym(start), "第 1 期是哪个月")]
    for i, r in enumerate(rows, 1):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if i == 1:
                c.font = Font(bold=True)
                c.fill = fill
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 60

    ws = wb.create_sheet("利率调整")
    for i, r in enumerate([("贷款", "从第几期起（或月份）", "新LPR（%）", "新年利率（%）"),
                           ("商贷", 13, 3.45, None),
                           ("公积金", 13, None, 2.6)], 1):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if i == 1:
                c.font = Font(bold=True)
                c.fill = fill
    ws.cell(5, 1, "商贷按 LPR 加点的写「新LPR」，加点不变；固定利率和公积金写「新年利率」。")
    for col in "ABCD":
        ws.column_dimensions[col].width = 18

    ws = wb.create_sheet("提前还款")
    for i, r in enumerate([("贷款", "第几期后（或月份）", "金额（万元）"),
                           ("商贷", 36, 20),
                           ("商贷", ym(add_months(start, 59)), 30)], 1):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if i == 1:
                c.font = Font(bold=True)
                c.fill = fill
    ws.cell(5, 1, "在那一期正常还完月供之后提前还；写月份就是那个月。缩短期限和减少月供两种都会算出来对比。")
    for col in "ABC":
        ws.column_dimensions[col].width = 18
    wb.save(str(out))

    print(f"已存：{out}")
    print("示例：商贷 150 万（LPR 3.5% 减 45 基点 = 3.05%，30 年等额本息）+ 公积金 60 万（2.85%，30 年），")
    print("      第 13 期起商贷 LPR 调到 3.45%、公积金调到 2.6%；商贷第 36 期后提前还 20 万，第 60 期后再还 30 万。")
    print(f"\n接着跑：calc {out.name}　和　check {out.name}")
    print("命令行参数会覆盖表里的同名值，例如 calc 房贷参数.xlsx --method 等额本金")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读参数 Excel、能写还款计划 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    L = {"kind": "商贷", "P": 1e6, "n": 360, "rate": 3.6, "method": "等额本息", "resets": {}, "prepays": {}}
    a = simulate(L)[0]["pay"]
    b = simulate(dict(L, method="等额本金"))[0]["pay"]
    good = abs(a - 4546.45) < 0.01 and abs(b - 5777.78) < 0.01
    ok &= good
    print(f"自检：100 万、30 年、3.6%：等额本息月供 {money(a)}，等额本金首月 {money(b)}"
          + ("（对）" if good else "（不对，脚本可能被改坏了）"))
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "有问题，看上面。"))
    return 0 if ok else 2


def add_common(c):
    c.add_argument("file", nargs="?", help="参数 Excel（可不给，全用命令行）")
    c.add_argument("--loan", help="商贷金额，如 100万 或 1000000元")
    c.add_argument("--rate", help="商贷年利率 %，如 3.6")
    c.add_argument("--lpr", help="LPR %，和 --bp 一起用")
    c.add_argument("--bp", help="LPR 加点（基点），减 45 写 -45")
    c.add_argument("--years", help="商贷年限，最长 30")
    c.add_argument("--method", help="等额本息 / 等额本金（默认等额本息）")
    c.add_argument("--fund", help="公积金金额，如 60万")
    c.add_argument("--fund-rate", dest="fund_rate", help="公积金年利率 %")
    c.add_argument("--fund-years", dest="fund_years", help="公积金年限（默认同商贷）")
    c.add_argument("--fund-method", dest="fund_method", help="公积金还款方式（默认同商贷）")
    c.add_argument("--start", help="首次还款月份，如 2026-01（默认下个月）")
    c.add_argument("--loan-date", dest="loan_date", help="放款月份，用来检查日期顺序")
    c.add_argument("--reset", action="append", help="商贷从第 N 期起改执行利率：13:3.3，可写多次")
    c.add_argument("--lpr-reset", dest="lpr_reset", action="append", help="商贷从第 N 期起 LPR 变为：13:3.45（加点不变）")
    c.add_argument("--fund-reset", dest="fund_reset", action="append", help="公积金从第 N 期起改利率：13:2.6")
    c.add_argument("--prepay", action="append", help="商贷第 N 期后（或某月）提前还：36:20万 或 2028-06:20万，可写多次")
    c.add_argument("--fund-prepay", dest="fund_prepay", action="append", help="公积金提前还款，格式同 --prepay")


def main(argv=None):
    p = argparse.ArgumentParser(prog="mc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("calc", help="算月供和总利息，出还款计划 Excel 和对比说明")
    add_common(c)
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查参数：利率范围、年限、提前还款金额、日期顺序")
    add_common(c)
    c = s.add_parser("sample", help="造一份示例参数表（组合贷 + LPR 调整 + 两次提前还款）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"calc": cmd_calc, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
