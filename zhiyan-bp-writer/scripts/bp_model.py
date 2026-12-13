"""商业计划书的财务测算：读假设（JSON），逐月算 36 个月的收入、支出、利润、现金。"""
from __future__ import annotations

import json
import re

import hk_route as hk

MONTHS = 36

TEMPLATE = {
    "公司": "示例科技",
    "起始年月": "2027-01",
    "说明": "金额都按元、不含税填；比例写小数（0.15 = 15%）；月份从 1 数到 36。",
    "初始资金": 500000,
    "收入": [
        {"名称": "会员订阅", "单价": 99, "首月销量": 300, "月增长": 0.12, "开始月": 1, "直接支出占比": 0.1},
        {"名称": "企业版", "单价": 20000, "首月销量": 2, "月增长": 0.08, "开始月": 7, "直接支出占比": 0.2},
    ],
    "人员": [
        {"岗位": "技术", "月薪": 20000, "人数": [3, 5, 7]},
        {"岗位": "运营与销售", "月薪": 12000, "人数": [2, 4, 6]},
    ],
    "社保公积金比例": 0.3,
    "固定支出": [{"名称": "房租水电", "每月": 15000, "开始月": 1}, {"名称": "服务器与软件", "每月": 5000, "开始月": 1}],
    "营销占收入": 0.15,
    "其他占收入": 0.03,
    "一次性投入": [{"名称": "电脑设备", "金额": 120000, "月": 1, "折旧年": 3}],
    "回款天数": 0,
    "所得税率": 0.25,
    "融资": [{"名称": "天使轮", "金额": 3000000, "月": 3}],
}


def _num(v, where, lo=None, hi=None):
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        raise hk.UserError(f"{where} 要填数字，现在是 {v!r}")
    if lo is not None and v < lo or hi is not None and v > hi:
        raise hk.UserError(f"{where} 要在 {lo}～{hi} 之间，现在是 {v}")
    return float(v)


def _month(v, where):
    v = _num(v, where, 1, MONTHS)
    if not float(v).is_integer():
        raise hk.UserError(f"{where} 要填整数月份（1～{MONTHS}）")
    return int(v)


def load(path):
    f = hk.need_file(path, ".json")
    try:
        A = json.loads(hk.read_text(f))
    except json.JSONDecodeError as e:
        raise hk.UserError(f"假设文件不是合法的 JSON（第 {e.lineno} 行附近）：{e.msg}") from e
    return check(A)


def check(A):
    if not re.fullmatch(r"\d{4}-\d{1,2}", str(A.get("起始年月", ""))):
        raise hk.UserError("「起始年月」写成 2027-01 这样")
    y, m = map(int, A["起始年月"].split("-"))
    if not 1 <= m <= 12:
        raise hk.UserError("「起始年月」的月份要在 1～12")
    A["_y"], A["_m"] = y, m
    if not A.get("收入"):
        raise hk.UserError("「收入」至少要有一项（名称、单价、首月销量、月增长、开始月）")
    for i, p in enumerate(A["收入"], 1):
        w = f"收入第 {i} 项「{p.get('名称', '')}」"
        p.setdefault("名称", f"收入{i}")
        p["单价"] = _num(p.get("单价"), w + "的单价", 0)
        p["首月销量"] = _num(p.get("首月销量"), w + "的首月销量", 0)
        p["月增长"] = _num(p.get("月增长", 0), w + "的月增长", -0.5, 2)
        p["开始月"] = _month(p.get("开始月", 1), w + "的开始月")
        p["直接支出占比"] = _num(p.get("直接支出占比", 0), w + "的直接支出占比", 0, 1)
    for i, p in enumerate(A.setdefault("人员", []), 1):
        w = f"人员第 {i} 项「{p.get('岗位', '')}」"
        p.setdefault("岗位", f"岗位{i}")
        p["月薪"] = _num(p.get("月薪"), w + "的月薪", 0)
        n = p.get("人数")
        n = [n] * 3 if isinstance(n, (int, float)) and not isinstance(n, bool) else n
        if not isinstance(n, list) or not 1 <= len(n) <= 3:
            raise hk.UserError(w + "的人数写成 [第1年, 第2年, 第3年]，比如 [3, 5, 7]")
        n = [_num(x, w + "的人数", 0) for x in n]
        p["人数"] = n + [n[-1]] * (3 - len(n))
    for i, p in enumerate(A.setdefault("固定支出", []), 1):
        w = f"固定支出第 {i} 项「{p.get('名称', '')}」"
        p.setdefault("名称", f"固定支出{i}")
        p["每月"] = _num(p.get("每月"), w + "的每月", 0)
        p["开始月"] = _month(p.get("开始月", 1), w + "的开始月")
    for i, p in enumerate(A.setdefault("一次性投入", []), 1):
        w = f"一次性投入第 {i} 项「{p.get('名称', '')}」"
        p.setdefault("名称", f"投入{i}")
        p["金额"] = _num(p.get("金额"), w + "的金额", 0)
        p["月"] = _month(p.get("月", 1), w + "的月")
        p["折旧年"] = _num(p.get("折旧年", 0), w + "的折旧年（0 = 当月算作支出）", 0, 50)
    for i, p in enumerate(A.setdefault("融资", []), 1):
        w = f"融资第 {i} 项「{p.get('名称', '')}」"
        p.setdefault("名称", f"融资{i}")
        p["金额"] = _num(p.get("金额"), w + "的金额", 0)
        p["月"] = _month(p.get("月", 1), w + "的月")
    A["初始资金"] = _num(A.get("初始资金", 0), "初始资金", 0)
    A["社保公积金比例"] = _num(A.get("社保公积金比例", 0.3), "社保公积金比例", 0, 1)
    A["营销占收入"] = _num(A.get("营销占收入", 0), "营销占收入", 0, 1)
    A["其他占收入"] = _num(A.get("其他占收入", 0), "其他占收入", 0, 1)
    A["回款天数"] = _num(A.get("回款天数", 0), "回款天数", 0, 360)
    A["所得税率"] = _num(A.get("所得税率", 0.25), "所得税率", 0, 0.5)
    return A


def month_label(A, k):
    t = A["_y"] * 12 + A["_m"] - 1 + k - 1
    return f"{t // 12}-{t % 12 + 1:02d}"


def compute(A, vol=1.0, price=1.0):
    """返回 {行名: [36 个月]} 和 {行名: [3 年]}；vol、price 是销量、单价的倍数（做情景用）"""
    R = range(1, MONTHS + 1)
    yr = [(k - 1) // 12 + 1 for k in R]
    M = {}
    rev = [0.0] * MONTHS
    direct = [0.0] * MONTHS
    for p in A["收入"]:
        q = [p["首月销量"] * vol * (1 + p["月增长"]) ** (k - p["开始月"]) if k >= p["开始月"] else 0.0 for k in R]
        r = [x * p["单价"] * price for x in q]
        M[f"销量·{p['名称']}"] = q
        M[f"收入·{p['名称']}"] = r
        rev = [a + b for a, b in zip(rev, r)]
        direct = [a + b * p["直接支出占比"] for a, b in zip(direct, r)]
    M["营业收入"] = rev
    M["直接支出"] = direct
    M["贡献额"] = [a - b for a, b in zip(rev, direct)]
    staff = [0.0] * MONTHS
    for p in A["人员"]:
        s = [p["月薪"] * (1 + A["社保公积金比例"]) * p["人数"][y - 1] for y in yr]
        M[f"人员·{p['岗位']}"] = s
        staff = [a + b for a, b in zip(staff, s)]
    M["人员支出"] = staff
    fixed = [0.0] * MONTHS
    for p in A["固定支出"]:
        f = [p["每月"] if k >= p["开始月"] else 0.0 for k in R]
        M[f"固定·{p['名称']}"] = f
        fixed = [a + b for a, b in zip(fixed, f)]
    M["固定支出"] = fixed
    M["营销支出"] = [x * A["营销占收入"] for x in rev]
    M["其他支出"] = [x * A["其他占收入"] for x in rev]
    dep = [0.0] * MONTHS
    capex = [0.0] * MONTHS
    for p in A["一次性投入"]:
        n = p["折旧年"] * 12
        d = [(p["金额"] if k == p["月"] else 0.0) if n == 0 else (p["金额"] / n if p["月"] <= k < p["月"] + n else 0.0)
             for k in R]
        dep = [a + b for a, b in zip(dep, d)]
        capex[p["月"] - 1] += p["金额"]
    M["折旧摊销"] = dep
    M["经营利润"] = [c - s - f - mk - o - d for c, s, f, mk, o, d in
                 zip(M["贡献额"], staff, fixed, M["营销支出"], M["其他支出"], dep)]
    Y = {k: [sum(v[(y - 1) * 12:y * 12]) for y in (1, 2, 3)] for k, v in M.items()}
    loss, tax, left = 0.0, [], []
    for p in Y["经营利润"]:
        t = max(0.0, p - loss) * A["所得税率"]
        loss = max(0.0, loss - p)
        tax.append(t)
        left.append(loss)
    Y["可抵亏损（年末）"] = left
    Y["所得税"] = tax
    Y["净利润"] = [p - t for p, t in zip(Y["经营利润"], tax)]
    M["所得税"] = [tax[y - 1] if k % 12 == 0 else 0.0 for k, y in zip(R, yr)]
    ar = [x * A["回款天数"] / 30 for x in rev]
    M["应收账款（月末）"] = ar
    M["经营现金流"] = [p + d - t - (ar[i] - (ar[i - 1] if i else 0.0)) for i, (p, d, t) in
                  enumerate(zip(M["经营利润"], dep, M["所得税"]))]
    M["投资现金流"] = [-x for x in capex]
    fin = [0.0] * MONTHS
    for p in A["融资"]:
        fin[p["月"] - 1] += p["金额"]
    M["融资现金流"] = fin
    cash, c = [], A["初始资金"]
    for i in range(MONTHS):
        c += M["经营现金流"][i] + M["投资现金流"][i] + fin[i]
        cash.append(c)
    M["月末现金"] = cash
    for k in ("所得税", "经营现金流", "投资现金流", "融资现金流"):
        Y[k] = [sum(M[k][(y - 1) * 12:y * 12]) for y in (1, 2, 3)]
    Y["年末现金"] = [cash[11], cash[23], cash[35]]
    return M, Y


def metrics(A, M, Y):
    op = M["经营利润"]
    be = next((k + 1 for k in range(MONTHS) if op[k] > 0 and all(x > 0 for x in op[k:])), None)
    cash = M["月末现金"]
    lo = min(range(MONTHS), key=lambda k: cash[k])
    no_fin, c = [], A["初始资金"]
    for i in range(MONTHS):
        c += M["经营现金流"][i] + M["投资现金流"][i]
        no_fin.append(c)
    need = max(0.0, -min(no_fin))
    burn = [-(M["经营现金流"][i] + M["投资现金流"][i]) for i in range(MONTHS)]
    first_neg = next((k + 1 for k in range(MONTHS) if cash[k] < 0), None)
    return {"盈亏平衡月": be, "最低现金": cash[lo], "最低现金月": lo + 1, "现金变负月": first_neg,
            "不融资时还缺": need, "前6个月平均每月净流出": sum(burn[:6]) / 6,
            "三年收入": Y["营业收入"], "三年净利润": Y["净利润"],
            "第3年净利率": Y["净利润"][2] / Y["营业收入"][2] if Y["营业收入"][2] else None,
            "收入年增长": [Y["营业收入"][i] / Y["营业收入"][i - 1] - 1 if Y["营业收入"][i - 1] else None for i in (1, 2)]}


def wan(x):
    a = abs(x)
    if a >= 1e8:
        return f"{x / 1e8:.2f} 亿元"
    if a >= 1e4:
        return f"{x / 1e4:.1f} 万元"
    return f"{x:,.0f} 元"
