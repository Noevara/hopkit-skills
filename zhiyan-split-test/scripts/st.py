"""A/B 测试显著性：读实验数据（汇总表：组别、访客、转化数、可选收入；或逐条用户表：用户 ID、组别、
是否转化 0/1、可选金额，自动聚合），算各组转化率、相对提升、两比例 z 检验 p 值、差值 95% 置信区间、
事后功效、达到 80% 功效所需样本量；有逐条金额时做人均收入 Welch t 检验（正态近似）；多组和对照两两比，
Bonferroni 校正；查 SRM（分流不均）。出《AB测试结论.xlsx》和《AB测试报告.docx》。
全部在本机算，只用标准库做统计（不需要 numpy/scipy），不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import math
import random
import re
import sys
from datetime import date
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("显著性检验只回答“差异是不是偶然波动”，不回答“差异值不值得上线”；"
            "实验期间有活动、改版、节假日，或者中途看数提前停，结论都会偏，上线前请结合业务判断。")

ALPHA = 0.05
POWER = 0.80
MIN_N = 100
MIN_CONV = 10
SRM_P = 0.001

# ---------- 表头 ----------

ALIASES = {
    "group": ("组别", "分组", "组", "实验组", "版本", "变体", "方案", "group", "variant", "arm", "bucket", "实验分组"),
    "visitors": ("访客数", "访客", "样本数", "样本量", "用户数", "人数", "曝光人数", "曝光数", "曝光", "uv", "访问人数",
                 "参与人数", "visitors", "users", "n", "sessions", "进组人数"),
    "conv": ("转化数", "转化人数", "转化", "成交数", "成交人数", "下单人数", "购买人数", "订单数", "点击数",
             "conversions", "conv", "转化量"),
    "revenue": ("收入", "总收入", "营收", "销售额", "gmv", "revenue", "成交金额", "总金额"),
    "user": ("用户id", "用户", "用户编号", "uid", "userid", "user_id", "user", "会员id", "会员号", "客户id", "设备id", "openid"),
    "flag": ("是否转化", "转化标记", "是否购买", "是否下单", "是否成交", "是否点击", "converted", "is_convert", "转化与否"),
    "amount": ("金额", "消费金额", "订单金额", "支付金额", "付款金额", "amount", "消费", "实付金额"),
}
ORDER = ["user", "flag", "group", "visitors", "conv", "amount", "revenue"]
CONTROL_NAMES = ("a", "对照", "对照组", "control", "ctrl", "原版", "基线", "baseline", "旧版", "a组", "0")
YES = ("1", "1.0", "是", "y", "yes", "true", "t", "转化", "已转化")
NO = ("0", "0.0", "否", "n", "no", "false", "f", "未转化", "")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    s = re.sub(r"[\s ]+", "", s)
    return s.replace("：", "").replace(":", "")


def detect(headers):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in ORDER:
        for i, h in enumerate(hs):
            if i not in used and h and h in ALIASES[role]:
                found[role] = i
                used.add(i)
                break
    for role in ORDER:
        if role in found:
            continue
        best = None
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            hit = [a for a in ALIASES[role] if len(a) >= 2 and a in h]
            if hit and (best is None or max(map(len, hit)) > best[0]):
                best = (max(map(len, hit)), i)
        if best:
            found[role] = best[1]
            used.add(best[1])
    return found


def open_rows(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except ImportError:
        raise hk.UserError("没装 openpyxl：运行 pip install -r requirements.txt")
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        if sheet:
            if sheet not in wb.sheetnames:
                raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(wb.sheetnames)}")
            ws = wb[sheet]
        else:
            ws = wb[wb.sheetnames[0]]
        return [list(r) for r in ws.iter_rows(values_only=True)][:300000]
    finally:
        wb.close()


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("¥", "").replace("￥", "").replace("元", "")
    if not s or s in ("-", "—", "/", "无", "NA", "N/A", "n/a"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def txt(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", " ", str(v)).strip()


# ---------- 读数据 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    rows = open_rows(f, getattr(a, "sheet", None))
    best = (-1, None, {})
    for i, r in enumerate(rows[:20]):
        cols = detect(r or [])
        sc = len(cols) + (3 if "group" in cols else 0) + (2 if "user" in cols or "visitors" in cols else 0)
        if sc > best[0]:
            best = (sc, i, cols)
    hrow, cols = best[1], best[2]
    if hrow is None or "group" not in cols:
        raise hk.UserError("没认出「组别」列：表头写 组别 / 分组 / 版本 / group 之一，放在前 20 行里")
    mode = "user" if "user" in cols else "summary"
    if mode == "user":
        if "flag" not in cols and "conv" in cols:
            cols["flag"] = cols.pop("conv")
        if "amount" not in cols and "revenue" in cols:
            cols["amount"] = cols.pop("revenue")
        if "flag" not in cols:
            raise hk.UserError("逐条用户表没认出「是否转化」列：表头写 是否转化 / 转化 / converted，值填 0 或 1")
    else:
        miss = [n for n, k in (("访客数", "visitors"), ("转化数", "conv")) if k not in cols]
        if miss:
            raise hk.UserError(f"汇总表缺 {'、'.join(miss)} 列；如果是一行一个用户，请加「用户ID」列")
    data = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i] or []
        if not any(txt(v) for v in r):
            continue

        def g(role):
            j = cols.get(role)
            return r[j] if j is not None and j < len(r) else None
        if re.match(r"^(合计|总计|小计|汇总)$", txt(r[0]) if r else ""):
            continue
        data.append({"row": i + 1, **{k: g(k) for k in cols}})
    if not data:
        raise hk.UserError("表头下面没有数据")
    names = {k: txt(rows[hrow][j]) for k, j in cols.items()}
    return mode, data, names


def parse_flag(v):
    s = txt(v).lower()
    if s in YES:
        return 1
    if s in NO:
        return 0
    return None


def issues_of(mode, data):
    """返回 (问题列表, 能用的记录)。问题 = (类别, 行号, 说明, 怎么改)"""
    iss = []
    good = []
    if mode == "summary":
        seen = {}
        for d in data:
            g = txt(d.get("group"))
            n = to_num(d.get("visitors"))
            c = to_num(d.get("conv"))
            rev = to_num(d.get("revenue")) if "revenue" in d else None
            bad = False
            if not g:
                iss.append(("组别缺失", d["row"], "组别是空的", "填上组别名（如 A / B），否则这行没法算"))
                bad = True
            elif g in seen:
                iss.append(("组别重复", d["row"], f"组别「{g}」在第 {seen[g]} 行已出现", "同一组合并成一行，或改成不同组名"))
                bad = True
            if n is None or n <= 0:
                iss.append(("访客为 0", d["row"], f"访客数是「{txt(d.get('visitors')) or '空'}」",
                            "访客/样本数必须是正数；这组没进人就删掉这一行"))
                bad = True
            if c is None or c < 0:
                iss.append(("转化数无效", d["row"], f"转化数是「{txt(d.get('conv')) or '空'}」", "转化数填 0 或正整数"))
                bad = True
            elif n is not None and n > 0 and c > n:
                iss.append(("转化数 > 访客数", d["row"], f"转化 {c:g} 比访客 {n:g} 还多",
                            "转化要按“转化的人数”填，不是订单数；一人多单请去重"))
                bad = True
            if rev is not None and rev < 0:
                iss.append(("金额为负", d["row"], f"收入是 {rev:g}", "退款单独记，收入填非负数"))
            if not bad:
                seen[g] = d["row"]
                good.append({"group": g, "n": int(n), "conv": int(c), "rev": rev, "amounts": None})
        return iss, good
    # 逐条用户
    by_user = {}
    recs = []
    for d in data:
        g = txt(d.get("group"))
        u = txt(d.get("user"))
        fl = parse_flag(d.get("flag"))
        amt = to_num(d.get("amount")) if "amount" in d else None
        bad = False
        if not g:
            iss.append(("组别缺失", d["row"], f"用户 {u or '（空）'} 没有组别", "补上组别；查不到就删掉这行"))
            bad = True
        if not u:
            iss.append(("用户 ID 缺失", d["row"], "用户 ID 是空的", "补上用户 ID，否则查不了重复进组"))
        if fl is None:
            iss.append(("转化值不是 0/1", d["row"], f"转化列是「{txt(d.get('flag'))}」",
                        "只填 0（没转化）或 1（转化）；是/否 也认"))
            bad = True
        if amt is not None and amt < 0:
            iss.append(("金额为负", d["row"], f"金额 {amt:g}", "退款冲减单独算；这行金额先按 0 处理"))
            amt = 0.0
        if fl == 0 and amt is not None and amt > 0:
            iss.append(("没转化却有金额", d["row"], f"转化=0，金额 {amt:g}", "核对转化标记：有付款通常应记 1"))
        rec = {"row": d["row"], "group": g, "user": u, "flag": fl, "amt": amt, "bad": bad}
        recs.append(rec)
        if u:
            by_user.setdefault(u, []).append(rec)
    cross = set()
    for u, rs in by_user.items():
        gs = {r["group"] for r in rs if r["group"]}
        if len(gs) > 1:
            cross.add(u)
            iss.append(("用户 ID 重复（进了多个组）", rs[0]["row"],
                        f"用户 {u} 同时在 {'、'.join(sorted(gs))}（第 {'、'.join(str(r['row']) for r in rs)} 行）",
                        "同一个人看过两个版本会污染结果；分析时已剔除，并检查分流是否按用户固定"))
        elif len(rs) > 1:
            iss.append(("用户 ID 重复（同组多行）", rs[1]["row"],
                        f"用户 {u} 在 {rs[0]['group']} 组出现 {len(rs)} 次", "已合并成一人：转化取最大，金额相加"))
    merged = {}
    for r in recs:
        if r["bad"] or r["user"] in cross:
            continue
        key = r["user"] or f"#row{r['row']}"
        m = merged.get(key)
        if m is None:
            merged[key] = {"group": r["group"], "flag": r["flag"], "amt": r["amt"] or 0.0}
        else:
            m["flag"] = max(m["flag"], r["flag"])
            m["amt"] += r["amt"] or 0.0
    has_amt = any(r["amt"] is not None for r in recs)
    groups = {}
    for m in merged.values():
        g = groups.setdefault(m["group"], {"group": m["group"], "n": 0, "conv": 0, "amounts": [], "rev": 0.0})
        g["n"] += 1
        g["conv"] += m["flag"]
        g["amounts"].append(m["amt"])
        g["rev"] += m["amt"]
    out = sorted(groups.values(), key=lambda g: g["group"])
    if not has_amt:
        for g in out:
            g["amounts"] = None
            g["rev"] = None
    return iss, out


# ---------- 统计（纯标准库） ----------

def ncdf(x):
    return 0.5 * (1.0 + math.erf(x / math.sqrt(2.0)))


def nppf(p):
    """标准正态分位数：Acklam 有理逼近 + 一步牛顿修正，误差 < 1e-12"""
    if not 0 < p < 1:
        raise ValueError("分位数的 p 要在 0 和 1 之间")
    a = (-3.969683028665376e+01, 2.209460984245205e+02, -2.759285104469687e+02,
         1.383577518672690e+02, -3.066479806614716e+01, 2.506628277459239e+00)
    b = (-5.447609879822406e+01, 1.615858368580409e+02, -1.556989798598866e+02,
         6.680131188771972e+01, -1.328068155288572e+01)
    c = (-7.784894002430293e-03, -3.223964580411365e-01, -2.400758277161838e+00,
         -2.549732539343734e+00, 4.374664141464968e+00, 2.938163982698783e+00)
    d = (7.784695709041462e-03, 3.224671290700398e-01, 2.445134137142996e+00, 3.754408661907416e+00)
    lo = 0.02425
    if p < lo:
        q = math.sqrt(-2 * math.log(p))
        x = (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / \
            ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1)
    elif p > 1 - lo:
        q = math.sqrt(-2 * math.log(1 - p))
        x = -(((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / \
            ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1)
    else:
        q = p - 0.5
        r = q * q
        x = (((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q / \
            (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1)
    e = ncdf(x) - p
    u = e * math.sqrt(2 * math.pi) * math.exp(x * x / 2)
    return x - u / (1 + x * u / 2)


def chi2_sf(x, k):
    """卡方分布右尾概率 = 正则化上不完全伽马 Q(k/2, x/2)"""
    if x <= 0:
        return 1.0
    s, z = k / 2.0, x / 2.0
    lg = math.lgamma(s)
    if z < s + 1:
        term = total = 1.0 / s
        ap = s
        for _ in range(1000):
            ap += 1
            term *= z / ap
            total += term
            if abs(term) < abs(total) * 1e-15:
                break
        return max(0.0, 1.0 - total * math.exp(-z + s * math.log(z) - lg))
    b = z + 1 - s
    c = 1e300
    d = 1 / b
    h = d
    for i in range(1, 1000):
        an = -i * (i - s)
        b += 2
        d = an * d + b
        d = 1e-300 if abs(d) < 1e-300 else d
        c = b + an / c
        c = 1e-300 if abs(c) < 1e-300 else c
        d = 1 / d
        delta = d * c
        h *= delta
        if abs(delta - 1) < 1e-15:
            break
    return math.exp(-z + s * math.log(z) - lg) * h


def compare(A, B, alpha):
    nA, nB, xA, xB = A["n"], B["n"], A["conv"], B["conv"]
    pA, pB = xA / nA, xB / nB
    d = pB - pA
    pp = (xA + xB) / (nA + nB)
    se0 = math.sqrt(pp * (1 - pp) * (1 / nA + 1 / nB))
    se1 = math.sqrt(pA * (1 - pA) / nA + pB * (1 - pB) / nB)
    za = nppf(1 - alpha / 2)
    if se0 > 0:
        z = d / se0
        p = 2 * (1 - ncdf(abs(z)))
    else:
        z, p = 0.0, 1.0
    lo, hi = d - za * se1, d + za * se1
    if se1 > 0 and d != 0:
        power = ncdf((abs(d) - za * se0) / se1) + ncdf((-abs(d) - za * se0) / se1)
    else:
        power = None
    n80 = need_n(pA, pB, alpha, POWER)
    r = {"A": A["group"], "B": B["group"], "pA": pA, "pB": pB, "diff": d,
         "lift": (d / pA) if pA > 0 else None, "pooled": pp, "se0": se0, "se1": se1, "z": z, "p": p,
         "lo": lo, "hi": hi, "power": power, "n80": n80, "alpha": alpha, "za": za}
    small = [g["group"] for g in (A, B) if g["n"] < MIN_N or g["conv"] < MIN_CONV]
    if small:
        r["verdict"] = "样本太少"
        r["why"] = f"{'、'.join(small)} 组访客 < {MIN_N} 或转化 < {MIN_CONV}，正态近似不可靠，先别下结论"
    elif p < alpha and (lo > 0 or hi < 0):
        r["verdict"] = "显著提升" if d > 0 else "显著下降"
        r["why"] = f"p = {fp(p)} < α = {alpha:g}，且置信区间不跨 0"
    elif p < alpha:
        r["verdict"] = "边缘，不下结论"
        r["why"] = "p < α 但置信区间跨 0（合并与非合并方差口径不一致），建议继续收集数据"
    else:
        r["verdict"] = "不显著"
        r["why"] = f"p = {fp(p)} ≥ α = {alpha:g}" + ("，置信区间跨 0" if lo <= 0 <= hi else "")
    # 收入
    if A.get("amounts") and B.get("amounts"):
        r.update(welch(A["amounts"], B["amounts"], alpha))
    return r


def need_n(pA, pB, alpha, power):
    d = abs(pB - pA)
    if d <= 0 or not (0 < pA < 1) or not (0 < pB < 1):
        return None
    za, zb = nppf(1 - alpha / 2), nppf(power)
    pbar = (pA + pB) / 2
    n = (za * math.sqrt(2 * pbar * (1 - pbar)) + zb * math.sqrt(pA * (1 - pA) + pB * (1 - pB))) ** 2 / d ** 2
    return math.ceil(n)


def mean_var(xs):
    n = len(xs)
    m = sum(xs) / n
    v = sum((x - m) ** 2 for x in xs) / (n - 1) if n > 1 else 0.0
    return m, v


def welch(a, b, alpha):
    mA, vA = mean_var(a)
    mB, vB = mean_var(b)
    nA, nB = len(a), len(b)
    se = math.sqrt(vA / nA + vB / nB)
    if se == 0:
        return {"arpuA": mA, "arpuB": mB, "t": None, "tp": None, "df": None, "tlo": None, "thi": None}
    t = (mB - mA) / se
    df = (vA / nA + vB / nB) ** 2 / ((vA / nA) ** 2 / max(nA - 1, 1) + (vB / nB) ** 2 / max(nB - 1, 1))
    za = nppf(1 - alpha / 2)
    return {"arpuA": mA, "arpuB": mB, "t": t, "tp": 2 * (1 - ncdf(abs(t))), "df": df,
            "tlo": mB - mA - za * se, "thi": mB - mA + za * se}


def srm(groups, ratio):
    tot = sum(g["n"] for g in groups)
    w = ratio if ratio else [1.0] * len(groups)
    sw = sum(w)
    exp = [tot * x / sw for x in w]
    chi = sum((g["n"] - e) ** 2 / e for g, e in zip(groups, exp))
    return chi, chi2_sf(chi, len(groups) - 1), exp


def fp(p):
    if p is None:
        return "—"
    if p < 0.0001:
        return f"{p:.2e}"
    return f"{p:.4f}"


def pct(x, nd=2):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


# ---------- 分析 ----------

def pick_control(groups, want):
    if want:
        for i, g in enumerate(groups):
            if g["group"] == want or g["group"].lower() == want.lower():
                return i
        raise hk.UserError(f"--control 指定的「{want}」不在组别里；现有组别：{'、'.join(g['group'] for g in groups)}")
    for i, g in enumerate(groups):
        if g["group"].strip().lower() in CONTROL_NAMES:
            return i
    return 0


def parse_ratio(s, k):
    if not s:
        return None
    parts = [to_num(x) for x in re.split(r"[:：/,，]", s) if x.strip()]
    if len(parts) != k or any(p is None or p <= 0 for p in parts):
        raise hk.UserError(f"--ratio 要写 {k} 个正数，用冒号隔开，如 {':'.join(['50'] * k)}（顺序同表里组别顺序）")
    return parts


def analyze_data(a):
    mode, data, names = load(a)
    iss, groups = issues_of(mode, data)
    if len(groups) < 2:
        raise hk.UserError(f"能用的组只有 {len(groups)} 个，至少要 2 组；先跑 check 看哪些行有问题")
    ci = pick_control(groups, a.control)
    groups.insert(0, groups.pop(ci))
    alpha = a.alpha
    if not 0 < alpha < 0.5:
        raise hk.UserError("--alpha 要在 0 和 0.5 之间，常用 0.05 或 0.01")
    k = len(groups)
    adj = alpha / (k - 1) if k > 2 else alpha
    comps = [compare(groups[0], g, adj) for g in groups[1:]]
    ratio = parse_ratio(a.ratio, k)
    chi, sp, exp = srm(groups, ratio)
    return {"mode": mode, "names": names, "issues": iss, "groups": groups, "alpha": alpha, "adj": adj,
            "comps": comps, "srm": (chi, sp, exp), "ratio": ratio, "file": Path(a.file).name, "rows": len(data)}


# ---------- 输出 ----------

def write_xlsx(R, out):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    head = PatternFill("solid", fgColor="DCE6F1")
    green = PatternFill("solid", fgColor="E2EFDA")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    wb = Workbook()

    def sheet(ws, title, header, rows, widths=None):
        ws.append([title])
        ws["A1"].font = Font(bold=True, size=13)
        ws.append(header)
        for c in ws[2]:
            c.font = Font(bold=True)
            c.fill = head
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for r in rows:
            ws.append(r)
        for i, w in enumerate(widths or [14] * len(header)):
            ws.column_dimensions[chr(65 + i) if i < 26 else "A" + chr(65 + i - 26)].width = w
        ws.freeze_panes = "A3"

    ws = wb.active
    ws.title = "汇总"
    has_rev = any(g.get("rev") is not None for g in R["groups"])
    hdr = ["组别", "角色", "访客/样本数", "转化数", "转化率", "相对对照提升"]
    if has_rev:
        hdr += ["收入合计", "人均收入"]
    rows = []
    base = R["groups"][0]["conv"] / R["groups"][0]["n"]
    for i, g in enumerate(R["groups"]):
        p = g["conv"] / g["n"]
        r = [g["group"], "对照" if i == 0 else "实验", g["n"], g["conv"], round(p, 6),
             "—" if i == 0 else (round((p - base) / base, 6) if base > 0 else "—")]
        if has_rev:
            r += [None if g["rev"] is None else round(g["rev"], 2),
                  None if g["rev"] is None else round(g["rev"] / g["n"], 4)]
        rows.append(r)
    sheet(ws, f"A/B 测试汇总（{R['file']}，{'逐条用户聚合' if R['mode'] == 'user' else '汇总表'}）", hdr, rows,
          [14, 8, 14, 10, 12, 14, 14, 12])
    for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
        row[4].number_format = "0.00%"
        if isinstance(row[5].value, float):
            row[5].number_format = "0.00%"
    ws.append([])
    ws.append([f"检验水准 α = {R['alpha']:g}" + (f"；{len(R['groups']) - 1} 个实验组和对照比，Bonferroni 校正后 α = {R['adj']:.4g}"
                                              if len(R["groups"]) > 2 else "")])
    for c in R["comps"]:
        ws.append([f"{c['B']} vs {c['A']}：{c['verdict']}（{c['why']}）"])
    ws.append([DISCLAIM])

    ws = wb.create_sheet("两两比较")
    cl = 1 - R["adj"]
    hdr = ["实验组", "对照组", "对照转化率", "实验转化率", "差值 p_B−p_A", "相对提升", "合并比例", "合并标准误",
           "z 值", "双侧 p 值", "校正后 α", f"差值 {cl * 100:.4g}% CI 下限", "CI 上限", "事后功效", "结论", "说明"]
    has_t = any("t" in c for c in R["comps"])
    if has_t:
        hdr += ["对照人均收入", "实验人均收入", "Welch t", "Welch 自由度", "t 检验 p 值（正态近似）", "人均差 CI 下限", "CI 上限"]
    rows = []
    for c in R["comps"]:
        r = [c["B"], c["A"], round(c["pA"], 6), round(c["pB"], 6), round(c["diff"], 6),
             None if c["lift"] is None else round(c["lift"], 6), round(c["pooled"], 6), round(c["se0"], 6),
             round(c["z"], 4), float(f"{c['p']:.6g}"), round(c["alpha"], 6), round(c["lo"], 6), round(c["hi"], 6),
             None if c["power"] is None else round(c["power"], 4), c["verdict"], c["why"]]
        if has_t:
            r += [round(c["arpuA"], 4), round(c["arpuB"], 4), None if c["t"] is None else round(c["t"], 4),
                  None if c["df"] is None else round(c["df"], 1), None if c["tp"] is None else float(f"{c['tp']:.6g}"),
                  None if c["tlo"] is None else round(c["tlo"], 4), None if c["thi"] is None else round(c["thi"], 4)]
        rows.append(r)
    sheet(ws, "每个实验组和对照组比", hdr, rows, [10, 10, 11, 11, 12, 10, 10, 11, 9, 11, 9, 13, 11, 9, 12, 46] + [12] * 7)
    for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
        for j in (2, 3, 4, 5, 6, 11, 12, 13):
            row[j].number_format = "0.00%"
        v = row[14].value or ""
        row[14].fill = green if "显著提升" in v else red if "显著下降" in v else yellow if v in ("样本太少", "边缘，不下结论") else PatternFill()

    ws = wb.create_sheet("样本量建议")
    rows = []
    for c in R["comps"]:
        cur = min(g["n"] for g in R["groups"] if g["group"] in (c["A"], c["B"]))
        need = c["n80"]
        if need is None:
            tip = "两组转化率一样（或为 0/100%），按观测效应算不出所需样本量；请按你想检测的最小提升另算"
        elif cur >= need:
            tip = "已够：每组样本量达到按观测效应 80% 功效所需"
        else:
            tip = f"还差约 {need - cur:,} /组；按目前每组流量估算需再跑 {math.ceil(need / cur * 100 - 100)}% 的时间"
        rows.append([f"{c['B']} vs {c['A']}", round(c["pA"], 6), round(c["pB"], 6), None if c["lift"] is None else round(c["lift"], 6),
                     round(c["alpha"], 6), POWER, need, cur, None if c["power"] is None else round(c["power"], 4), tip])
    sheet(ws, "要达到 80% 功效，每组需要多少样本（按观测到的转化率和差值）", ["比较", "对照转化率", "实验转化率", "相对提升",
          "α（双侧）", "目标功效", "每组所需样本", "当前每组（取小）", "当前事后功效", "建议"], rows,
          [14, 11, 11, 10, 10, 9, 13, 14, 12, 60])
    for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
        for j in (1, 2, 3):
            row[j].number_format = "0.00%"
    ws.append([])
    ws.append(["公式：n = [z(1−α/2)·√(2·p̄(1−p̄)) + z(功效)·√(pA(1−pA)+pB(1−pB))]² ÷ (pB−pA)²，p̄ = (pA+pB)/2"])
    ws.append(["观测效应很小时所需样本会非常大：那往往说明这个改动的真实效果接近 0，不值得再跑。"])

    ws = wb.create_sheet("数据质量")
    chi, sp, exp = R["srm"]
    rows = [["SRM 分流检查", "—", f"卡方 = {chi:.3f}，自由度 {len(R['groups']) - 1}，p = {fp(sp)}；期望 " +
             "、".join(f"{g['group']} {e:,.0f}" for g, e in zip(R["groups"], exp)),
             "分流不均：先查分流逻辑、埋点丢失、机器人流量，结论暂不可信" if sp < SRM_P else "正常（p ≥ 0.001）"]]
    for t, r, desc, fix in R["issues"]:
        rows.append([t, r, desc, fix])
    if len(rows) == 1:
        rows.append(["没发现问题", "—", "", ""])
    sheet(ws, "数据质量（SRM + 逐行问题）", ["类别", "行号", "情况", "怎么处理"], rows, [24, 8, 60, 60])
    if sp < SRM_P:
        ws["A3"].fill = red
    wb.save(str(out))


def write_docx(R, out):
    from docx import Document
    from docx.shared import Pt
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "微软雅黑"
    st.font.size = Pt(10.5)
    try:
        from docx.oxml.ns import qn
        st.element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    except (AttributeError, ImportError):
        pass
    doc.add_heading("A/B 测试报告", 0)
    doc.add_paragraph(f"数据：{R['file']}（{'逐条用户记录聚合' if R['mode'] == 'user' else '汇总表'}），生成日期 {date.today().isoformat()}")
    chi, sp, exp = R["srm"]
    doc.add_heading("一、结论", 1)
    if sp < SRM_P:
        doc.add_paragraph(f"⚠ 分流不均（SRM）：各组样本量与期望比例差异显著（p = {fp(sp)}）。在查清原因前，下面的结论都不可信。")
    for c in R["comps"]:
        lift = "—" if c["lift"] is None else f"{c['lift'] * 100:+.2f}%"
        doc.add_paragraph(f"{c['B']} 对比 {c['A']}：{c['verdict']}。转化率 {pct(c['pA'])} → {pct(c['pB'])}，"
                          f"相对提升 {lift}，p = {fp(c['p'])}，差值 {(1 - c['alpha']) * 100:.4g}% 置信区间 "
                          f"[{c['lo'] * 100:+.2f}, {c['hi'] * 100:+.2f}] 个百分点。{c['why']}。", style="List Bullet")
        if c["power"] is not None and c["verdict"] == "不显著":
            doc.add_paragraph(f"事后功效 {c['power'] * 100:.1f}%；要在这个效应下达到 80% 功效，每组约需 "
                              f"{c['n80']:,} 个样本。" if c["n80"] else "", style="List Bullet 2")
        if c.get("t") is not None:
            doc.add_paragraph(f"人均收入 {c['arpuA']:.2f} → {c['arpuB']:.2f}，Welch t = {c['t']:.3f}，p ≈ {fp(c['tp'])}"
                              f"（正态近似）{'，差异显著' if c['tp'] < c['alpha'] else '，差异不显著'}。", style="List Bullet 2")
    doc.add_heading("二、数据", 1)
    has_rev = any(g.get("rev") is not None for g in R["groups"])
    cols = ["组别", "样本数", "转化数", "转化率"] + (["人均收入"] if has_rev else [])
    t = doc.add_table(rows=1, cols=len(cols))
    t.style = "Table Grid"
    for i, h in enumerate(cols):
        t.rows[0].cells[i].text = h
    for i, g in enumerate(R["groups"]):
        cells = t.add_row().cells
        vals = [g["group"] + ("（对照）" if i == 0 else ""), f"{g['n']:,}", f"{g['conv']:,}", pct(g["conv"] / g["n"])]
        if has_rev:
            vals.append("—" if g["rev"] is None else f"{g['rev'] / g['n']:.2f}")
        for j, v in enumerate(vals):
            cells[j].text = v
    nbad = len(R["issues"])
    doc.add_paragraph(f"读到 {R['rows']} 行；数据问题 {nbad} 条（明细见 Excel「数据质量」）。"
                      f"SRM 卡方 = {chi:.3f}，p = {fp(sp)}。")
    doc.add_heading("三、方法", 1)
    for s in (
        "转化率 p = 转化数 ÷ 样本数；相对提升 = (p_B − p_A) ÷ p_A。",
        "两比例 z 检验（合并方差）：p̂ = (x_A + x_B) ÷ (n_A + n_B)，SE₀ = √(p̂(1−p̂)(1/n_A + 1/n_B))，z = (p_B − p_A) ÷ SE₀，双侧 p = 2(1 − Φ(|z|))。",
        "差值置信区间（非合并方差 Wald）：(p_B − p_A) ± z(1−α/2) × √(p_A(1−p_A)/n_A + p_B(1−p_B)/n_B)。",
        "事后功效（按观测效应）：Φ((|d| − z·SE₀)/SE₁) + Φ((−|d| − z·SE₀)/SE₁)，SE₁ 为非合并标准误。",
        "所需样本量（每组）：[z(1−α/2)√(2p̄(1−p̄)) + z(0.8)√(p_A(1−p_A)+p_B(1−p_B))]² ÷ d²。",
        "多组：每个实验组只和对照组比，Bonferroni 校正 α' = α ÷ (组数 − 1)，置信区间同步用 1 − α'。",
        "人均收入：仅逐条数据可做，Welch t = (均值差) ÷ √(s_A²/n_A + s_B²/n_B)，p 值用标准正态近似（样本量大时与 t 分布几乎一样，小样本会偏小）。",
        "判“显著”的条件：p < α' 且置信区间不跨 0；任一组样本 < 100 或转化 < 10 一律标“样本太少”。",
        "SRM：各组样本量与期望比例（默认均分）做卡方拟合优度检验，p < 0.001 报“分流不均”。",
    ):
        doc.add_paragraph(s, style="List Bullet")
    doc.add_heading("四、注意事项", 1)
    for s in (
        "不要中途反复看数、一显著就停：这样会把假阳性率抬得远高于 5%。事先定好样本量或实验天数。",
        "至少跑满一个完整周期（通常 1–2 周），避开大促、节假日和改版当天。",
        "事后功效是按观测到的效应算的，只能说明“这次样本量够不够看出这么大的差”，不能证明没有效果。",
        "转化要按人去重；同一人进了两个组的已剔除，数量见“数据质量”。",
        DISCLAIM,
    ):
        doc.add_paragraph(s, style="List Bullet")
    doc.save(str(out))


def cmd_analyze(a):
    R = analyze_data(a)
    g = R["groups"]
    print(f"读到 {R['rows']} 行（{'逐条用户，已按组聚合' if R['mode'] == 'user' else '汇总表'}）；"
          f"认出列：{'、'.join(R['names'].values())}")
    print(f"对照组：{g[0]['group']}；实验组：{'、'.join(x['group'] for x in g[1:])}")
    if R["issues"]:
        print(f"数据问题 {len(R['issues'])} 条（有问题的行已跳过或修正，详情跑 check 或看 Excel「数据质量」）")
    print("\n一、各组")
    for x in g:
        extra = "" if x.get("rev") is None else f"，人均收入 {x['rev'] / x['n']:.2f}"
        print(f"  {x['group']}：样本 {x['n']:,}，转化 {x['conv']:,}，转化率 {pct(x['conv'] / x['n'], 3)}{extra}")
    print("\n二、和对照比" + (f"（Bonferroni：α' = {R['alpha']:g} ÷ {len(g) - 1} = {R['adj']:.4g}）" if len(g) > 2 else ""))
    for c in R["comps"]:
        lift = "—" if c["lift"] is None else f"{c['lift'] * 100:+.2f}%"
        print(f"  {c['B']} vs {c['A']}：差值 {c['diff'] * 100:+.3f} 个百分点，相对提升 {lift}；"
              f"合并 p̂ = {c['pooled']:.4f}，SE = {c['se0']:.6f}，z = {c['z']:.3f}，p = {fp(c['p'])}")
        pw = "—" if c["power"] is None else f"{c['power'] * 100:.1f}%"
        nn = "—" if c["n80"] is None else f"{c['n80']:,}"
        print(f"    {(1 - c['alpha']) * 100:.4g}% CI = [{c['lo']:.4f}, {c['hi']:.4f}]（±{c['za'] * c['se1']:.5f}）；"
              f"事后功效 {pw}；80% 功效每组需 {nn}")
        if c.get("t") is not None:
            print(f"    人均收入 {c['arpuA']:.3f} → {c['arpuB']:.3f}，Welch t = {c['t']:.3f}（df≈{c['df']:.0f}），"
                  f"p ≈ {fp(c['tp'])}（正态近似）")
        print(f"    结论：{c['verdict']} —— {c['why']}")
    chi, sp, exp = R["srm"]
    print(f"\n三、SRM 分流检查：卡方 = {chi:.3f}，p = {fp(sp)} → {'⚠ 分流不均，结论暂不可信' if sp < SRM_P else '正常'}")
    outdir = Path(a.out_dir) if a.out_dir else Path.cwd()
    x = hk.new_path(outdir / "AB测试结论.xlsx")
    write_xlsx(R, x)
    w = hk.new_path(outdir / "AB测试报告.docx")
    write_docx(R, w)
    print(f"\n已存：{x}（汇总、两两比较、样本量建议、数据质量）")
    print(f"已存：{w}（结论、数据、方法、注意事项）")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    mode, data, names = load(a)
    iss, groups = issues_of(mode, data)
    print(f"读到 {len(data)} 行（{'逐条用户表' if mode == 'user' else '汇总表'}）；认出列：{'、'.join(names.values())}")
    if mode == "summary":
        print("提示：汇总表做不了人均收入的 t 检验，也查不了同一用户进两个组；有逐条记录建议用逐条表。")
    if len(groups) >= 2:
        chi, sp, exp = srm(groups, parse_ratio(a.ratio, len(groups)))
        if sp < SRM_P:
            iss.append(("分流不均（SRM）", "—", "各组样本 " + "、".join(f"{g['group']} {g['n']:,}" for g in groups) +
                        f"，卡方 {chi:.2f}，p = {fp(sp)}", "查分流配置、埋点丢失、机器人流量；比例本来就不均的用 --ratio 写明"))
        for g in groups:
            if g["n"] < MIN_N or g["conv"] < MIN_CONV:
                iss.append(("样本太少", "—", f"{g['group']} 组样本 {g['n']}、转化 {g['conv']}",
                            f"每组至少 {MIN_N} 个样本、{MIN_CONV} 个转化再看显著性"))
    else:
        iss.append(("组数不足", "—", f"能用的组只有 {len(groups)} 个", "至少要对照组和一个实验组"))
    if not iss:
        print("✔ 没发现问题，可以直接跑 analyze。")
        return 0
    kinds = {}
    for t, *_ in iss:
        kinds[t] = kinds.get(t, 0) + 1
    print(f"发现 {len(iss)} 处问题，{len(kinds)} 类：" + "；".join(f"{k} {v}" for k, v in kinds.items()))
    for t, r, desc, fix in iss:
        print(f"  [{t}] 第 {r} 行：{desc} → {fix}")
    print("\n有问题的行在 analyze 时会被跳过（重复进组的用户整体剔除），改好后结论更可靠。")
    return 0


def cmd_sample(a):
    outdir = Path(a.out_dir) if a.out_dir else Path.cwd()
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "汇总"
    ws.append(["组别", "访客数", "转化数", "收入"])
    ws.append(["A", 10000, 1000, 152300])
    ws.append(["B", 10000, 1100, 168900])
    f1 = hk.new_path(outdir / "AB测试汇总.xlsx")
    wb.save(str(f1))

    rnd = random.Random(20261206)
    rows = []
    uid = 100000
    for g, n, p in (("A", 2000, 0.10), ("B", 2000, 0.125), ("C", 1700, 0.11)):
        for _ in range(n):
            uid += 1
            c = 1 if rnd.random() < p else 0
            amt = round(rnd.uniform(39, 299), 2) if c else 0
            rows.append([f"U{uid}", g, c, amt])
    rnd.shuffle(rows)
    # 埋问题
    rows[5][1] = ""                                  # 1 组别缺失
    rows[12][2] = 2                                  # 2 转化值 2
    rows[20][2] = "已购"                              # 3 转化值认不出
    rows[33][3] = -88.0                              # 4 金额为负（转化=1 的）
    rows[33][2] = 1
    dup = next(r for r in rows if r[1] == "A")
    rows.append([dup[0], "B", 0, 0])                 # 5 同一用户进 A 和 B
    rows[40][2], rows[40][3] = 0, 59.9               # 6 没转化却有金额
    wb = Workbook()
    ws = wb.active
    ws.title = "用户明细"
    ws.append(["用户ID", "组别", "是否转化", "金额"])
    for r in rows:
        ws.append(r)
    f2 = hk.new_path(outdir / "AB测试逐条.xlsx")
    wb.save(str(f2))
    print(f"已存：{f1}（两组汇总，干净数据，用来核对手算：A 10000/1000，B 10000/1100）")
    print(f"已存：{f2}（{len(rows)} 行逐条用户，A/B/C 三组，带金额，故意留了 6 处问题）：")
    print("  1. 有一行组别是空的")
    print("  2. 有一行是否转化填了 2")
    print("  3. 有一行是否转化写成「已购」，认不出")
    print("  4. 有一行金额是 -88（负数）")
    print(f"  5. 用户 {dup[0]} 同时出现在 A 组和 B 组（重复进组）")
    print("  6. C 组只分到约 1700 人，A、B 各约 2000 人：分流不均（SRM）")
    print("  另：有一行是否转化=0 却有金额 59.9（顺带检查的矛盾项）")
    print("\n接着跑：analyze AB测试汇总.xlsx　/　check AB测试逐条.xlsx　/　analyze AB测试逐条.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读实验数据、能写结论 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx  # noqa: F401
        print("python-docx 已装：能写报告 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    z = nppf(0.975)
    print(f"统计函数自检：z(0.975) = {z:.6f}（应为 1.959964），χ²(3.841, 1) 右尾 = {chi2_sf(3.841459, 1):.4f}（应为 0.0500）")
    if abs(z - 1.959964) > 1e-5:
        ok = False
    print("统计全部用标准库 math 实现，不需要 numpy / scipy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="st.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    for name, help_text in (("analyze", "算显著性：出 AB测试结论.xlsx 和 AB测试报告.docx"),
                            ("check", "查数据：转化>访客、访客为0、组别缺失、用户重复进组、转化非0/1、金额为负、分流不均")):
        c = s.add_parser(name, help=help_text)
        c.add_argument("file", help="实验数据（xlsx/csv）：汇总表或逐条用户表")
        c.add_argument("--sheet", help="Excel 里哪张表（默认第一张）")
        c.add_argument("--ratio", help="期望分流比例，如 50:50 或 40:30:30（默认均分），用于 SRM 检查")
        if name == "analyze":
            c.add_argument("--control", help="哪一组是对照组（默认 A / 对照 / control，没有就取第一组）")
            c.add_argument("--alpha", type=float, default=ALPHA, help="显著性水准，默认 0.05")
            c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("sample", help="造示例：AB测试汇总.xlsx（手算核对）+ AB测试逐条.xlsx（埋 6 处问题）")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"analyze": cmd_analyze, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
