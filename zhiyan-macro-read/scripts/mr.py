"""宏观数据解读：读一张宏观指标表（CPI / PPI / PMI / GDP / 社融 / 失业率 / 进出口），
算同比环比、判趋势找拐点、按内置规则落到行业影响，出 Word 解读报告和图表数据长表。
全部本机算，不联网、不调模型、不上传数据。"""
from __future__ import annotations

import argparse
import csv
import io
import math
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

DISCLAIM = ("本报告只对表里已有的数据做算术和规则推演：同比、环比、趋势、拐点都是对「已经发生」的"
            "数据的描述；行业影响是按内置规则表推的，不是预测，也不构成投资建议。")

KIND_NAME = {
    "cpi": "CPI（居民消费价格）",
    "ppi": "PPI（工业生产者出厂价格）",
    "pmi": "PMI（制造业采购经理指数）",
    "gdp": "GDP（国内生产总值）",
    "social": "社融（社会融资规模）",
    "emp": "失业率",
    "trade": "进出口",
    "other": "其他指标",
}

RATE_KINDS = ("cpi", "ppi", "emp", "pmi")

ALIAS = {
    "ind": ("指标", "指标名称", "经济指标", "名称", "项目"),
    "period": ("期间", "时间", "月份", "日期", "期"),
    "value": ("数值", "值", "数据", "指标值", "现值"),
    "unit": ("单位", "计量单位"),
    "comp": ("分项", "子项", "细分项", "构成", "类别"),
}

# (指标类型, 信号, 环节, 触发描述, 受益行业, 承压行业, 理由)
RULES = [
    ("ppi", "up", "成本端", "PPI 上行（工业品价格涨）",
     "上游资源（煤炭、有色、钢铁、化工）、资源型龙头",
     "中下游制造（家电、机械、包装、食品加工）、原料占比高的出口代工",
     "上游售价先动、毛利扩张；中下游原料成本上行，提价滞后就压毛利"),
    ("ppi", "down", "成本端", "PPI 下行（工业品价格跌）",
     "中下游制造、包装、家电、汽车零部件",
     "上游资源（煤炭、有色、钢铁、化工）",
     "原料成本回落利好中下游；上游量价齐跌，收入与毛利一起承压"),
    ("cpi", "up", "成本端/需求端", "CPI 上行（消费价格涨）",
     "食品饮料、农业养殖、餐饮零售、必选消费",
     "以低价走量的可选消费、平台补贴型零售",
     "有定价权的必选消费能涨价转嫁成本；靠低价换量的品类涨价就丢量"),
    ("cpi", "down", "需求端", "CPI 下行或进入通缩区间",
     "必选消费（相对抗跌）、公用事业",
     "可选消费（汽车、家电、家居）、白酒、珠宝",
     "价格下行期消费者推迟大额可选支出；必选需求刚性，相对占优"),
    ("pmi", "above50", "需求端", "PMI 在 50 荣枯线以上（扩张）",
     "通用设备、工业自动化、原材料、物流运输",
     "防御性板块（公用事业、必选消费）",
     "新订单和生产的扩张先落到设备和中间品；风险偏好抬升时防御板块吸引力下降"),
    ("pmi", "below50", "需求端", "PMI 在 50 荣枯线以下（收缩）",
     "公用事业、必选消费、医疗（防御）",
     "通用设备、工业自动化、原材料、可选制造",
     "订单收缩先砍资本开支，设备和中间品最先受影响；防御性需求相对稳"),
    ("gdp", "up", "需求端", "GDP 增速上行",
     "建材、工程机械、可选消费、出行链（航空、酒店、餐饮）",
     "纯防御资产（长端利率债、避险类）",
     "总量扩张带动顺周期的量和周转；避险资产在增长上行时机会成本上升"),
    ("gdp", "down", "需求端", "GDP 增速下行",
     "防御性板块、必选消费、公用事业",
     "建材、工程机械、可选消费、出行链",
     "总量走弱时顺周期收入承压，资金偏向现金流稳定的防御方向"),
    ("social", "up", "融资端", "社融同比多增 / 增速回升（宽信用）",
     "银行、券商、地产链、基建、工程机械",
     "纯债（利率下行空间被压缩）",
     "信用扩张先改善金融机构的资产投放，再传导到地产和基建的订单"),
    ("social", "down", "融资端", "社融同比少增 / 增速回落（紧信用）",
     "利率债、高股息（防御）",
     "银行（资产扩张放缓）、地产链、基建、工程机械",
     "信用收缩时实体融资需求弱，银行规模扩张受限，债券相对受益"),
    ("emp", "up", "就业端", "失业率上升（就业压力加大）",
     "灵活用工、职业培训、招聘平台、性价比消费",
     "可选消费、耐用消费品、高端服务",
     "收入预期转弱时大额可选支出先被推迟；企业更愿意用灵活用工、个人更愿意充电"),
    ("emp", "down", "就业端", "失业率下降（就业改善）",
     "可选消费、服务业、出行链、招聘平台",
     "纯防御资产（利率债、高股息）",
     "就业和收入预期改善，消费倾向回升，服务业先受益"),
    ("trade", "up", "需求端", "进出口增速上行（出口/进口回暖）",
     "出口链（家电、纺服、机械、跨境电商）、航运港口、大宗商品",
     "纯内需防御板块（公用事业、必选消费）",
     "外需回暖直接抬升出口链的订单和产能利用率；进口回暖同时利好大宗需求"),
    ("trade", "down", "需求端", "进出口增速下行（外需走弱）",
     "内需链、必选消费、高股息",
     "出口链（家电、纺服、机械、跨境电商）、航运港口",
     "外需走弱时出口链订单和运价一起回落，内需和防御方向相对占优"),
]


# ---------- 期间 ----------

P_Q = re.compile(r"^(\d{4})[-/年]?第?([一二三四1-4])季度$")
P_Q2 = re.compile(r"^(\d{4})[-/]?[Qq]([1-4])$")
P_M = re.compile(r"^(\d{4})[-/年.]?(\d{1,2})(?:月份?)?$")
CN_NUM = {"一": 1, "二": 2, "三": 3, "四": 4}


def parse_period(s):
    """「2025-03」「2025年3月」「2025-3」「202503」「2025Q1」「2025年一季度」
    → (规范写法, 粒度 M/Q, 年, 期内序号)；认不出返回 None。"""
    if s is None:
        return None
    t = unicodedata.normalize("NFKC", str(s)).strip()
    t = re.sub(r"[\s　]", "", t)
    t = t.replace("－", "-").replace("—", "-").replace("–", "-").replace("／", "/").replace("．", ".")
    if not t:
        return None
    m = P_Q.match(t)
    if m:
        sub = CN_NUM.get(m.group(2)) or int(m.group(2))
        return (f"{int(m.group(1))}-Q{sub}", "Q", int(m.group(1)), sub)
    m = P_Q2.match(t)
    if m:
        y, q = int(m.group(1)), int(m.group(2))
        return (f"{y}-Q{q}", "Q", y, q)
    m = P_M.match(t)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        if 1 <= mo <= 12:
            return (f"{y:04d}-{mo:02d}", "M", y, mo)
    return None


def pkey(p):
    return (p["year"], 0 if p["kind"] == "M" else 1, p["sub"])


def gap_between(a, b):
    """b 比 a 晚几期（月数或季度数）；粒度不同返回 None。"""
    if a["kind"] != b["kind"]:
        return None
    n = 12 if a["kind"] == "M" else 4
    return (b["year"] - a["year"]) * n + (b["sub"] - a["sub"])


def period_add(p, n):
    """往后推 n 期（n 可以为负），返回规范写法。"""
    if p["kind"] == "M":
        total = p["year"] * 12 + (p["sub"] - 1) + n
        return f"{total // 12:04d}-{total % 12 + 1:02d}"
    total = p["year"] * 4 + (p["sub"] - 1) + n
    return f"{total // 4}-Q{total % 4 + 1}"


# ---------- 单位 ----------

def norm_unit(u):
    return re.sub(r"\s", "", str(u or "")).replace("％", "%")


def is_rate_unit(u):
    u = norm_unit(u)
    return any(k in u for k in ("%", "百分点", "个百分点", "点", "指数"))


def rate_like(kind, unit):
    """百分比、百分点、指数点这类「本身就是率」的指标，变动用差值；其余用比例。"""
    u = norm_unit(unit)
    if u:
        return is_rate_unit(u)
    return kind in RATE_KINDS


def diff_unit(unit, rate):
    """同比/环比这一列的单位。"""
    u = norm_unit(unit)
    if rate:
        if "%" in u:
            return "百分点"
        if "点" in u:
            return "点"
        return "百分点"
    return "%"


# ---------- 计算 ----------

def enrich(points, rate=None):
    """给每期补同比、环比、跨期数、年化。同比按「去年同期」，环比按「表内上一期」。"""
    pts = sorted(points, key=pkey)
    if rate is None:
        rate = is_rate_unit(pts[0]["unit"]) if pts else False
    by_key = {(p["year"], p["kind"], p["sub"]): p for p in pts if p.get("value") is not None}
    out, prev = [], None
    for p in pts:
        q = dict(p)
        q["yoy"] = q["mom"] = q["annual"] = q["annual_value"] = None
        q["mom_gap"] = None
        q["yoy_base"] = None
        v = p.get("value")
        if v is None:
            out.append(q)
            continue
        base = by_key.get((p["year"] - 1, p["kind"], p["sub"]))
        if base is not None:
            bv = base["value"]
            q["yoy_base"] = base["period"]
            if rate:
                q["yoy"] = round(v - bv, 2)
            elif bv:
                q["yoy"] = round((v / bv - 1) * 100, 2)
        if prev is not None:
            pv = prev["value"]
            g = gap_between(prev, p)
            q["mom_gap"] = g
            if g is None:          # 月度接季度，环比没有可比口径，不算
                q["mom"] = None
            elif rate:
                q["mom"] = round(v - pv, 2)
            elif pv:
                q["mom"] = round((v / pv - 1) * 100, 2)
            if not rate and g == 1 and q["mom"] is not None:
                n = 12 if p["kind"] == "M" else 4
                q["annual"] = round(((1 + q["mom"] / 100) ** n - 1) * 100, 2)
        if not rate and p["kind"] == "Q":
            q["annual_value"] = round(v * 4, 2)
        out.append(q)
        prev = p
    return out


def runs(points):
    """连续同向期数：方向一变或断期就从头数。第一期和缺值点为 0。"""
    res, prev_dir, prev_p, n = [], 0, None, 0
    for p in points:
        m = p.get("mom")
        if m is None:
            prev_dir, prev_p, n = 0, None, 0
            res.append(0)
            continue
        d = 1 if m > 0 else (-1 if m < 0 else 0)
        if d == 0:
            n = 0
        elif prev_p is not None and p.get("mom_gap") == 1 and d == prev_dir:
            n += 1
        else:
            n = 1
        prev_dir, prev_p = d, p
        res.append(n)
    return res


def turning_points(points):
    """方向改变的点：由升转降 / 由降转升。"""
    out, prev = [], None
    for p in points:
        m = p.get("mom")
        if m is None:
            prev = None
            continue
        if prev is not None and p.get("mom_gap") == 1:
            a, b = prev["mom"], m
            if a > 0 > b or a < 0 < b:
                out.append({"period": p["period"], "label": "由升转降" if a > 0 else "由降转升",
                            "before": a, "after": b, "point": p})
        prev = p
    return out


def state(kind, value, mom, yoy):
    """→ (状态说法, 信号)。PMI 看 50 荣枯线，CPI/PPI 看 0 轴，失业率看方向。"""
    d = mom if mom is not None else yoy
    sgn = 0 if d is None else (1 if d > 1e-9 else (-1 if d < -1e-9 else 0))
    if kind == "pmi":
        if value is None:
            return ("没有最新值", "flat")
        if value > 50:
            return ("扩张（50 以上）", "above50")
        if value < 50:
            return ("收缩（50 以下）", "below50")
        return ("荣枯线（50）", "at50")
    if kind in ("cpi", "ppi"):
        if value is None:
            return ("没有最新值", "flat")
        if value > 0:
            return ("上涨", "up")
        if value < 0:
            return ("下降（通缩区间）", "down")
        return ("持平（0 轴）", "flat")
    if kind == "emp":
        if sgn > 0:
            return ("上升（就业压力加大）", "up")
        if sgn < 0:
            return ("下降（就业改善）", "down")
        return ("持平", "flat")
    if sgn > 0:
        return ("上行", "up")
    if sgn < 0:
        return ("下行", "down")
    return ("持平", "flat")


def polarity(kind, sig):
    """+1 偏强、-1 偏弱、0 持平。失业率是反过来的：升＝偏弱。"""
    if sig in ("flat", "at50"):
        return 0
    if kind == "emp":
        return -1 if sig == "up" else 1
    return 1 if sig in ("up", "above50") else -1


def kind_of(name):
    n = re.sub(r"[\s　（）()]", "", str(name or "")).upper()
    if "PMI" in n or "采购经理" in n:
        return "pmi"
    if "PPI" in n or "工业生产者" in n or "出厂价格" in n:
        return "ppi"
    if "CPI" in n or "居民消费价格" in n or "消费价格" in n:
        return "cpi"
    if "GDP" in n or "国内生产总值" in n:
        return "gdp"
    if "社会融资" in n or "社融" in n:
        return "social"
    if "失业率" in n or "就业" in n:
        return "emp"
    if "进出口" in n or "出口" in n or "进口" in n or "外贸" in n:
        return "trade"
    return "other"


def impacts(states):
    """states: [(指标名, 类型, 信号, 状态文字)] → 行业影响行。"""
    rows = []
    for name, kind, sig, txt in states:
        for k, s, link, signal, pos, neg, why in RULES:
            if k == kind and s == sig:
                base = {"indicator": name, "link": link, "signal": signal, "why": why, "state": txt}
                rows.append(dict(base, industry=pos, direction="正面"))
                rows.append(dict(base, industry=neg, direction="负面"))
    return rows


def contributions(groups, name):
    """分项贡献：最新一期各分项 + 占合计变动的比例（结构占比只在绝对量指标上给）。"""
    comps = [g for g in groups if g["name"] == name and g["comp"]]
    if not comps:
        return None
    total = next((g for g in groups if g["name"] == name and not g["comp"]), None)

    def latest(s):
        vs = [p for p in s["points"] if p.get("value") is not None]
        return vs[-1] if vs else None

    pts = [latest(g) for g in comps]
    pts = [p for p in pts if p is not None]
    if not pts:
        return None
    per = max(pts, key=pkey)["period"]
    rows, sum_v, sum_d = [], 0.0, 0.0
    for g in comps:
        cur = next((p for p in g["points"] if p["period"] == per and p.get("value") is not None), None)
        if cur is None:
            continue
        pri = [p for p in g["points"] if pkey(p) < pkey(cur) and p.get("value") is not None]
        prev = pri[-1] if pri else None
        d = (cur["value"] - prev["value"]) if prev else None
        rows.append({"comp": g["comp"], "value": cur["value"],
                     "prev": prev["value"] if prev else None, "delta": d})
        sum_v += cur["value"]
        sum_d += d or 0.0
    if not rows:
        return None
    tot = next((p for p in (total["points"] if total else []) if p["period"] == per), None)
    if tot is not None and tot.get("value") is not None:
        pri = [p for p in total["points"] if pkey(p) < pkey(tot) and p.get("value") is not None]
        total_delta = (tot["value"] - pri[-1]["value"]) if pri else None
        total_value = tot["value"]
    else:
        total_delta, total_value = (sum_d if rows else None), sum_v
    for r in rows:
        r["contrib"] = (round(r["delta"] / total_delta * 100, 1)
                        if r["delta"] is not None and total_delta else None)
        r["share"] = round(r["value"] / sum_v * 100, 1) if sum_v else None
    return {"period": per, "rows": rows, "total_value": total_value,
            "total_delta": total_delta,
            "rate": rate_like(kind_of(name), total["points"][0]["unit"] if total else "")}


# ---------- 读表 ----------

def nh(s):
    t = str(s or "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t)


def to_num(v):
    if v is None or v == "":
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return None if v != v else float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    s = s.replace("¥", "").replace("￥", "").replace("元", "").replace("%", "").replace("％", "")
    if s in ("", "-", "—", "–", "无", "nan", "NaN"):
        return None
    try:
        return float(s)
    except ValueError:
        raise hk.UserError(f"「{v}」不是数字")


def load_rows(f):
    """→ (行列表, 工作表名)。支持 .xlsx 和 .csv。"""
    if f.suffix.lower() == ".csv":
        text = hk.read_text(f)
        rows = [list(r) for r in csv.reader(io.StringIO(text))]
        return rows, "CSV"
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。支持 .xlsx 和 .csv")
    try:
        best, best_rows = None, []
        for ws in wb.worksheets:
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            hit = find_header(rows[:15])
            if hit and (best is None or len(rows) > len(best_rows)):
                best, best_rows = ws.title, rows
        if best is None:
            raise hk.UserError(f"{f.name} 里没认出表头：第一行列上「指标」「期间」「数值」「单位」（可选「分项」）就行")
        return best_rows, best
    finally:
        wb.close()


def find_header(rows):
    """找到含 指标+期间+数值 的表头行，返回 (行号, 列映射)。"""
    for i, r in enumerate(rows):
        cells = [nh(c) for c in r]
        hit = {}
        for key in ("comp", "ind", "period", "value", "unit"):
            for j, c in enumerate(cells):
                if c and (c in ALIAS[key] or any(c.startswith(a) for a in ALIAS[key])):
                    hit[key] = j
                    break
        if "ind" in hit and "period" in hit and "value" in hit:
            return i, hit
    return None


def read_table(f):
    """读一张指标表，返回 {records, issues, header_row, sheet, ncols}。
    重复期间留第一条、空值留空、认不出的期间整行跳过——每处都记一条 issue。"""
    rows, sheet = load_rows(f)
    hit = find_header(rows[:15])
    if not hit:
        raise hk.UserError(f"{f.name} 里没认出表头：第一行列上「指标」「期间」「数值」「单位」（可选「分项」）就行")
    hrow, cols = hit
    records, issues = [], []
    seen = {}

    def cell(r, key):
        j = cols.get(key)
        return r[j] if j is not None and j < len(r) else None

    for i, r in enumerate(rows[hrow + 1:], start=hrow + 2):
        if not any(v not in (None, "", " ") for v in r):
            continue
        ind = str(cell(r, "ind") or "").strip()
        raw_p = cell(r, "period")
        raw_v = cell(r, "value")
        if not ind:
            if raw_p or raw_v not in (None, ""):
                issues.append({"level": "⚠", "row": i, "ind": "（空）",
                               "msg": f"第 {i} 行指标名空着，已跳过"})
            continue
        if nh(ind) in ("合计", "总计", "全部"):
            ind = "合计"
        q = parse_period(raw_p)
        if q is None:
            issues.append({"level": "✘", "row": i, "ind": ind,
                           "msg": f"第 {i} 行（{ind}）期间「{raw_p}」认不出格式，"
                                  f"要 YYYY-MM（如 2025-03）或 YYYY-Q1，这一行跳过"})
            continue
        unit = norm_unit(cell(r, "unit"))
        badnum = False
        try:
            val = to_num(raw_v)
        except hk.UserError:
            badnum, val = True, None
        if badnum:
            issues.append({"level": "✘", "row": i, "ind": ind,
                           "msg": f"第 {i} 行（{ind} {q[0]}）数值「{raw_v}」不是数字，这一期跳过"})
        elif val is None:
            issues.append({"level": "✘", "row": i, "ind": ind,
                           "msg": f"第 {i} 行（{ind} {q[0]}）数值为空，这一期跳过"})
        comp = str(cell(r, "comp") or "").strip()
        key = (ind, comp, q[0])
        if key in seen:
            issues.append({"level": "✘", "row": i, "ind": ind,
                           "msg": f"第 {i} 行（{ind}{('·' + comp) if comp else ''} {q[0]}）期间重复——"
                                  f"和第 {seen[key]} 行重复，这一行忽略"})
            continue
        seen[key] = i
        records.append({"name": ind, "comp": comp, "period": q[0], "kind": q[1],
                        "year": q[2], "sub": q[3], "value": val, "unit": unit,
                        "row": i, "raw_period": raw_p})
    if not records:
        raise hk.UserError(f"{f.name} 里一条能用的数据都没有：每行要有指标、期间（YYYY-MM）、数值")
    return {"records": records, "issues": issues, "header_row": hrow + 1, "sheet": sheet}


def group(records):
    gs = {}
    for r in records:
        gs.setdefault((r["name"], r["comp"]), []).append(r)
    out = []
    for (name, comp), rs in gs.items():
        rs.sort(key=pkey)
        out.append({"name": name, "comp": comp, "points": rs, "kind": kind_of(name)})
    return out


def audit(groups):
    """指标层面的问题：单位、粒度、连续性、缺基期、只有一期。"""
    issues = []
    names = list(dict.fromkeys(g["name"] for g in groups))
    for name in names:
        gs = [g for g in groups if g["name"] == name]
        pts = [p for g in gs for p in g["points"]]
        pts.sort(key=pkey)
        units = [p["unit"] for p in pts if p["unit"]]
        if not units:
            issues.append({"level": "⚠", "row": pts[0]["row"], "ind": name,
                           "msg": f"{name}：单位空着，按{('百分点差' if kind_of(name) in RATE_KINDS else '比例变化')}处理"
                                  f"——最好在「单位」列写上 %、百分点、点或亿元"})
        elif len(set(units)) > 1:
            main = max(set(units), key=units.count)
            issues.append({"level": "⚠", "row": pts[0]["row"], "ind": name,
                           "msg": f"{name}：单位不统一（{'、'.join(dict.fromkeys(units))} 混用），"
                                  f"解读时按「{main}」算；百分点和 % 不是一回事，最好统一"})
        kinds = list(dict.fromkeys(p["kind"] for p in pts))
        if len(kinds) > 1:
            ex = "、".join(dict.fromkeys(f"{p['period']}" for p in pts))[:40]
            issues.append({"level": "✘", "row": pts[0]["row"], "ind": name,
                           "msg": f"{name}：月度数据和季度数据混在一张表里（{ex}），"
                                  f"同比环比都对不齐，拆成两张表"})
        if len(pts) == 1:
            issues.append({"level": "⚠", "row": pts[0]["row"], "ind": name,
                           "msg": f"{name}：只有 1 期（{pts[0]['period']}），同比环比都算不出来"})
        elif len(kinds) == 1:
            k = kinds[0]
            missing, cur = [], 1
            while gap_between(pts[0], pts[-1]) and cur < gap_between(pts[0], pts[-1]):
                want = period_add(pts[0], cur)
                if want not in {p["period"] for p in pts}:
                    missing.append(want)
                cur += 1
            if missing:
                show = "、".join(missing[:8]) + (" 等" if len(missing) > 8 else "")
                issues.append({"level": "⚠", "row": pts[0]["row"], "ind": name,
                               "msg": f"{name}：期间不连续，缺 {show}（共 {len(missing)} 期），"
                                      f"跨期的那几行环比是按上一期算的"})
            latest = [p for p in pts if p["value"] is not None]
            if latest:
                last = latest[-1]
                has_base = any(p["year"] == last["year"] - 1 and p["kind"] == last["kind"]
                               and p["sub"] == last["sub"] and p["value"] is not None for p in pts)
                if not has_base:
                    issues.append({"level": "⚠", "row": last["row"], "ind": name,
                                   "msg": f"{name}：最新期 {last['period']} 缺去年同期，算不出同比"
                                          f"（补上 {last['year'] - 1} 年同期那一行）"})
        if not any(p["value"] is not None for p in pts):
            issues.append({"level": "✘", "row": pts[0]["row"], "ind": name,
                           "msg": f"{name}：整列数值都是空的"})
    return issues


def build(g, level):
    """一组（指标+分项）→ 带同比环比的序列。"""
    pts = [dict(p) for p in g["points"]]
    pts.sort(key=pkey)
    units = [p["unit"] for p in pts if p["unit"]]
    unit = max(set(units), key=units.count) if units else ""
    s = {"name": g["name"], "comp": g["comp"], "kind": g["kind"], "unit": unit,
         "points": enrich(pts, rate_like(g["kind"], unit))}
    s["rate"] = rate_like(g["kind"], unit)
    s["dunit"] = diff_unit(unit, s["rate"])
    rs = runs(s["points"])
    for p, n in zip(s["points"], rs):
        p["run"] = n
        p["state"], p["signal"] = state(s["kind"], p["value"], p["mom"], p["yoy"])
    best = None
    for i, (p, n) in enumerate(zip(s["points"], rs)):
        if n >= 2 and (best is None or n > best[0]):
            best = (n, s["points"][i - (n - 1)]["period"], p["period"],
                    "上行" if p["mom"] > 0 else "下行")
    s["best_run"] = best
    vals = [p for p in s["points"] if p["value"] is not None]
    s["latest"] = vals[-1] if vals else None
    s["first"], s["last"] = s["points"][0], s["points"][-1]
    s["n"] = len(vals)
    s["turns"] = turning_points(s["points"])
    hi = max(vals, key=lambda p: p["value"]) if vals else None
    lo = min(vals, key=lambda p: p["value"]) if vals else None
    s["hi"], s["lo"] = hi, lo
    if hi and lo and hi["value"] != lo["value"] and s["latest"]:
        s["pos"] = round((s["latest"]["value"] - lo["value"]) / (hi["value"] - lo["value"]) * 100, 0)
    else:
        s["pos"] = None
    return s


def series_all(groups):
    return [build(g, 0) for g in groups]


# ---------- 文字 ----------

def fmt(x, nd=2):
    try:
        return f"{float(x):,.{nd}f}"
    except (TypeError, ValueError):
        return "—"


def num(x):
    """数值列：小数留两位，整数位多的大数去掉没用的零（800.00 → 800）。"""
    if x is None:
        return "—"
    t = f"{x:,.2f}"
    return t.rstrip("0").rstrip(".") if abs(x) >= 100 else t


def sign(x, nd=2):
    if x is None:
        return "—"
    return f"{0.0:,.{nd}f}" if abs(x) < 0.5 * 10 ** (-nd) else f"{x:+,.{nd}f}"


def pct(x, nd=1):
    return "—" if x is None else f"{x:,.{nd}f}%"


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


def label(s):
    return f"{s['name']}·{s['comp']}" if s["comp"] else s["name"]


def latest_sentence(s):
    p = s["latest"]
    if p is None:
        return f"{label(s)}：表里没有可用的数值。"
    u = s["unit"]
    val = f"{num(p['value'])}{u}" if u == "%" else f"{num(p['value'])} {u}".rstrip()
    bits = [f"最新 {p['period']}：{val}"]
    bits.append(f"同比 {sign(p['yoy'])} {s['dunit']}" if p["yoy"] is not None
                else "同比算不出（缺去年同期）")
    if p["mom"] is not None:
        gap = "" if p["mom_gap"] == 1 else f"（跨 {p['mom_gap']} 期）"
        bits.append(f"环比 {sign(p['mom'])} {s['dunit']}{gap}")
    else:
        bits.append("环比算不出（表内没有上一期）")
    bits.append(f"状态：{p['state']}")
    if p.get("annual") is not None:
        bits.append(f"环比年化 {pct(p['annual'])}")
    if p.get("annual_value") is not None:
        bits.append(f"单季折年 {num(p['annual_value'])}")
    return f"{label(s)}：" + "；".join(bits) + "。"


def range_sentence(s):
    if not s["hi"] or not s["lo"]:
        return ""
    hi, lo, p = s["hi"], s["lo"], s["latest"]
    txt = (f"表内区间 {s['first']['period']} 至 {s['last']['period']}：最高 {num(hi['value'])}"
           f"（{hi['period']}）、最低 {num(lo['value'])}（{lo['period']}）")
    if p and hi["value"] != lo["value"]:
        txt += (f"；当前距最高 {sign(p['value'] - hi['value'])}、距最低 {sign(p['value'] - lo['value'])}，"
                f"位于区间 {int(s['pos'])}% 分位")
    return txt + "。"


def trend_sentence(s):
    p = s["latest"]
    if p is None:
        return ""
    n = p.get("run") or 0
    best = s.get("best_run")
    tail = ""
    if best:
        k, a, b, way = best
        tail = f"表内最长的一段是 {a} 至 {b} 连续 {k} 期{way}。"
    if n >= 3:
        way = "上行" if p["mom"] > 0 else "下行"
        return f"趋势：连续 {n} 期{way}（已满 3 期，方向成立）。"
    if n == 2:
        way = "上行" if p["mom"] > 0 else "下行"
        return f"趋势：已连续 2 期{way}，还差 1 期才够「连续 3 期同向」。{tail}"
    if s["turns"]:
        t = s["turns"][-1]
        return f"趋势：当前没有连续 3 期同向（最近一次转向在 {t['period']}，{t['label']}）。{tail}"
    return "趋势：当前没有连续 3 期同向的走势。" + (tail or "表内也没有连续 2 期同向。")


def turn_sentence(s):
    ts = s["turns"]
    if not ts:
        gaps = [p["period"] for p in s["points"] if p["value"] is None]
        if gaps:
            return (f"拐点：表内没有能确认的方向改变——{'、'.join(gaps)} 缺值，"
                    f"跨过缺值的那次转向看不出来。")
        return "拐点：表内没有出现方向改变。"
    t = ts[-1]
    core = (f"{t['period']} {t['label']}（前一期 {sign(t['before'])} → 本期 "
            f"{sign(t['after'])} {s['dunit']}）")
    if len(ts) == 1:
        return f"拐点：1 处，{core}。"
    tail = "、".join(x["period"] for x in ts[-3:-1])
    return f"拐点：{len(ts)} 处，最近一次 {core}；再往前 {tail}。"


def comp_sentence(c):
    if not c:
        return ""
    parts = []
    for r in c["rows"]:
        txt = f"{r['comp']} {num(r['value'])}"
        if r["share"] is not None:
            txt += f"（结构 {pct(r['share'])}）"
        if r["contrib"] is not None:
            txt += f"（占变动 {pct(r['contrib'])}）"
        parts.append(txt)
    return f"分项贡献（{c['period']}）：" + "；".join(parts) + "。贡献 = 分项本期变动 ÷ 合计本期变动，是估算不是官方口径。"


def conclusions(series, groups, imps):
    out = []
    vals = [s for s in series if s["latest"] is not None]
    if series:
        a, b = min(s["first"]["period"] for s in series), max(s["last"]["period"] for s in series)
        span = a if a == b else f"{a} 至 {b}"
    else:
        span = "—"
    up = sum(1 for s in vals if polarity(s["kind"], s["latest"]["signal"]) > 0)
    dn = sum(1 for s in vals if polarity(s["kind"], s["latest"]["signal"]) < 0)
    fl = len(vals) - up - dn
    names = "；".join(f"{label(s)} {s['latest']['state']}" for s in vals[:6])
    out.append(f"共 {len(series)} 个指标、{span}。偏强（价格/景气/融资上行或就业改善）{up} 个、"
               f"偏弱 {dn} 个、持平或说不清 {fl} 个：{names}。")

    runs3 = [(label(s), s["latest"]["run"]) for s in vals if (s["latest"].get("run") or 0) >= 3]
    flat = sorted((s["turns"][-1]["period"], label(s), s["turns"][-1]["label"])
                  for s in series if s["turns"])
    recent = [f"{n}（{pd} {lb}）" for pd, n, lb in flat[-3:]]
    if runs3:
        a = "、".join(f"{n} 连续 {k} 期同向" for n, k in runs3)
        b = ("；最近转向的是 " + "、".join(recent)) if recent else "；表内没有新的转向"
        out.append(f"趋势上，{a}{b}。连续 3 期同向才判趋势，不到 3 期只能说在动。")
    elif recent:
        out.append("趋势上，表内没有连续 3 期同向的走势；方向改变出现在 "
                   + "、".join(recent)
                   + "，拐点刚出现，还要看后面几期能不能站住。")
    else:
        out.append("趋势上，表内既没有连续 3 期同向，也没有方向改变，数据期内是一个方向，说明不了拐点。")

    links = []
    for r in imps:
        for x in r["link"].split("/"):
            if x not in links:
                links.append(x)
    if imps:
        out.append(f"行业影响：按内置规则表推演出 {len(imps)} 条（{'、'.join(links)}），"
                   f"规则只看「指标方向 + 位置」，不含幅度；这是规则推演，不是预测，也不构成投资建议。")
    else:
        out.append("行业影响：表里的指标没对上内置规则表（或方向是持平），这次不给行业结论；"
                   "要补 CPI / PPI / PMI / GDP / 社融 / 失业率 / 进出口 之一再看。")
    return out[:3]


# ---------- 控制台 ----------

def print_series_table(series):
    widths = [max([16] + [dw(label(s)) + 2 for s in series]), 9, 10, 10, 10, 17]
    head_row(["指标", "最新期", "数值", "同比", "环比", "状态"], widths)
    for s in series:
        p = s["latest"]
        if p is None:
            row_out([label(s), s["last"]["period"], "—", "—", "—", "没有数值"], widths, [0, 0, 1, 1, 1, 0])
            continue
        row_out([label(s), p["period"], num(p["value"]), sign(p["yoy"]), sign(p["mom"]), p["state"]],
                widths, [0, 0, 1, 1, 1, 0])
    print(f"（同比、环比列的单位：% 表示变化率，百分点/点表示差值；明细见文档）")


def issue_counts(issues):
    return (sum(1 for i in issues if i["level"] == "✘"), sum(1 for i in issues if i["level"] == "⚠"))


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

    def table(self, head, rows, widths, size=9.5):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=max(1, len(allr)), cols=len(widths))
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


def write_docx(out, series, groups, issues, src, span, comps):
    d = Doc()
    d.p("宏观数据解读", 20, "黑体", True, center=True, after=2)
    d.p(f"数据来源：{src}　｜　{len(series)} 个指标　｜　{span}　｜　本机生成，不联网、不上传",
        9.5, color=(110, 110, 110), center=True, after=10)

    imps = impacts([(label(s), s["kind"], s["latest"]["signal"], s["latest"]["state"])
                     for s in series if s["latest"]])
    cons = conclusions(series, groups, imps)

    d.h("一、结论摘要")
    for i, t in enumerate(cons, 1):
        d.p(f"{i}. {t}", after=3)
    d.hint("这三条只从表里能算出来的东西出发：方向、连续性、区间位置；凡是表里没有的，这里都不写。")

    d.h("二、逐指标解读")
    for s in series:
        d.p(f"{label(s)}　（单位：{s['unit'] or '未填'}；{s['n']} 个有效点）", 11.5, "黑体", True, before=6, after=3)
        rows = []
        for p in s["points"][-6:]:
            rows.append([p["period"], num(p["value"]), sign(p["yoy"]), sign(p["mom"]), p["state"]])
        d.table(["期间", "数值", f"同比（{s['dunit']}）", f"环比（{s['dunit']}）", "状态"],
                rows or [["—", "—", "—", "—", "没有数据"]], [2.8, 3.2, 3.4, 3.4, 3.2], 9)
        d.p(latest_sentence(s), after=2)
        if s["n"] >= 2:
            d.p(range_sentence(s), after=2)
        d.p(trend_sentence(s), after=2)
        d.p(turn_sentence(s), after=2)
        c = comps.get(label(s))
        if c:
            d.p(comp_sentence(c), after=2)
            d.table(["分项", "本期值", "上期值", "本期变动", "占合计变动", "结构占比"],
                    [[r["comp"], num(r["value"]), num(r["prev"]), sign(r["delta"]),
                      pct(r["contrib"]), pct(r["share"])] for r in c["rows"]],
                    [3.6, 2.8, 2.8, 2.4, 2.4, 2.2], 9)
        gaps = [p["period"] for p in s["points"] if p["value"] is None]
        if gaps:
            d.hint(f"缺口：{'、'.join(gaps)} 没有数值，这几期不参与同比环比，跨过它的那一期环比按上一期算。")

    d.h("三、拐点与趋势")
    d.p("「拐点」在这里只指方向改变（由升转降或由降转升），不是价格的高低点；「趋势」要求连续 3 期同向。"
        "跨期的两行之间（中间缺月）不计入连续同向。", after=3)
    trows = []
    for s in series:
        for t in s["turns"]:
            trows.append([label(s), t["period"], t["label"], sign(t["before"]),
                          sign(t["after"]), s["dunit"]])
    d.table(["指标", "期间", "方向", "前一期变动", "本期变动", "单位"],
            trows or [["—", "—", "表内没有方向改变", "—", "—", "—"]], [3.6, 2.4, 2.8, 2.8, 2.8, 1.8], 9)
    rrows = []
    for s in series:
        p = s["latest"]
        if p and (p.get("run") or 0) >= 2:
            way = "上行" if p["mom"] > 0 else "下行"
            rrows.append([label(s), way, f"{p['run']} 期",
                          "成立" if p["run"] >= 3 else "还差 1 期"])
    d.table(["指标", "方向", "连续期数", "是否构成趋势"],
            rrows or [["—", "—", "—", "没有连续 2 期以上的同向"]], [5.0, 3.4, 3.4, 4.2], 9)
    d.hint("只按表内期间数，不按自然月补数：缺的那期不补，连续性就断在那里。")

    d.h("四、行业影响")
    d.p("下面按内置的规则表推演：成本端看 PPI/CPI，需求端看 PMI/GDP/进出口，融资端看社融，就业端看失业率。"
        "规则只把「指标方向 + 相对位置」映到「受影响的行业和方向」，不含幅度，也没有考虑公司层面的差异。"
        "这是规则推演，不是预测，不构成投资建议。", after=3)
    d.table(["环节", "触发信号", "受影响行业", "方向", "理由"],
            [[r["link"], f"{r['indicator']}：{r['signal']}", r["industry"], r["direction"], r["why"]]
             for r in imps] or [["—", "表内指标没对上规则表", "—", "—", "补上 CPI/PPI/PMI/GDP/社融/失业率/进出口 之一再看"]],
            [2.4, 4.0, 4.4, 1.6, 3.8], 8.5)

    d.h("五、口径与数据局限")
    d.p("1. 同比：和去年同一期比。百分比、百分点、指数点这类「本身就是率」的指标（CPI、PPI、失业率、PMI）"
        "直接相减，单位是百分点/点；绝对量指标（亿元、万人）算变化率，单位是 %。", after=3)
    d.p("2. 环比：和表内上一期比，不是自然月的上一月。中间缺期时照算，但会标「跨 n 期」，"
        "这种跨期环比不年化。", after=3)
    d.p("3. 年化：只对绝对量、且环比是相邻两期的指标算，按月 ×12、按季 ×4 复利折算；"
        "季度绝对量另给「单季 ×4」的简单折年值。这是本机折算，不是官方季节调整折年率。", after=3)
    d.p("4. 距高低点、分位：只用这张表覆盖的区间，表外更早的高点低点这里看不到。", after=3)
    d.p("5. 分项贡献：分项本期变动 ÷ 合计本期变动；百分比类分项不能直接相加，这个占比是估算，"
        "不是官方权重口径。", after=3)
    bad = [i for i in issues if i["level"] == "✘"]
    warn = [i for i in issues if i["level"] == "⚠"]
    d.p(f"6. 表里的数据问题：必须改 {len(bad)} 处、提醒 {len(warn)} 处。"
        + ("这次按规则处理了：" if bad or warn else "这次没发现问题。"), after=2)
    for i in (bad + warn)[:16]:
        d.hint(f"　{i['level']} {i['msg']}")
    d.p("7. 不补数、不改数、不外推：表里没有的期间不插值，空值不当 0，缺的基期不拿别期顶。"
        "所有结论都能在表里找到对应的行。", after=3)
    d.p(DISCLAIM, 10, color=(120, 120, 120))
    d.save(out)


# ---------- Excel ----------

def write_xlsx(out, series):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "长表"
    head = ["指标", "期间", "数值", "同比", "环比"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    i = 2
    for s in series:
        for p in s["points"]:
            if p["value"] is None:
                continue
            ws.cell(i, 1, label(s))
            ws.cell(i, 2, p["period"])
            c = ws.cell(i, 3, p["value"])
            c.number_format = "#,##0.00"
            for j, v in ((4, p["yoy"]), (5, p["mom"])):
                if v is not None:
                    d = ws.cell(i, j, v)
                    d.number_format = "+0.00;-0.00;0.00"
            i += 1
    for j, w in enumerate([26, 10, 14, 10, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"
    wb.save(str(out))


# ---------- 命令 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    periods = []
    y, m = 2023, 7
    for _ in range(24):
        periods.append(f"{y:04d}-{m:02d}")
        m += 1
        if m > 12:
            y, m = y + 1, 1
    cpi = [0.3, 0.4, 0.5, 0.6, 0.7, 0.8, 0.9, 1.0, 1.2, 1.1, 0.9, 0.8,
           0.6, 0.5, 0.3, 0.2, 0.1, 0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.6]
    ppi = [-3.0, -2.9, -2.7, -2.5, -2.3, -2.1, -1.9, -1.7, -1.5, -1.3, -1.1, -0.9,
           -0.7, -0.5, -0.7, -0.9, -1.1, -1.3, -1.5, -1.6, -1.7, -1.8, -1.8, -1.7]
    pmi = [49.2, 49.5, 49.8, 50.1, 50.4, 50.2, 49.9, 49.6, 49.3, 49.8, 50.3, 50.6,
           50.9, 50.4, 50.0, 49.7, 49.4, 49.1, 49.6, 50.2, 50.5, 50.3, 50.1, 50.4]
    emp = [5.2, 5.2, 5.1, 5.1, 5.0, 5.0, 5.1, 5.1, 5.2, 5.2, 5.1, 5.0,
           4.9, 5.0, 5.1, 5.2, 5.3, 5.2, 5.1, 5.0, 5.0, 5.1, 5.2, 5.3]

    rows = []
    for i, p in enumerate(periods):
        unit = "百分点" if p in ("2024-01", "2024-02") else "%"   # 问题 3：单位不统一
        rows.append(["CPI同比", p, cpi[i], unit, ""])
    for i, p in enumerate(periods):
        val = ppi[i]
        if p == "2024-09":
            val = None                                             # 问题 2：数值为空
        rows.append(["PPI同比", p, val, "%", ""])
    rows.append(["PPI同比", "2024-03", -2.6, "%", ""])              # 问题 1：期间重复
    for i, p in enumerate(periods):
        rows.append(["制造业PMI", p, pmi[i], "点", ""])
    for i, p in enumerate(periods):
        rows.append(["城镇调查失业率", p, emp[i], "%", ""])

    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "宏观指标示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "宏观指标"
    ws["A1"] = "示例：4 个宏观指标、24 个月（数字是编的，只用来试 check / read）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["指标", "期间", "数值", "单位", "备注"], 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 3 and isinstance(v, float):
                c.number_format = "0.0#"
    for j, w in enumerate([16, 12, 10, 12, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("填表说明")
    for i, t in enumerate([
        "指标：写清是什么指标，带 CPI / PPI / PMI / GDP / 社融 / 失业率 / 进出口 字样就能自动归类。",
        "期间：YYYY-MM（2025-03）或 YYYY-Q1（2025-Q1），也认 2025年3月、2025Q1、202503。",
        "数值：只填数字；百分比填 0.3 而不是 0.3%，百分点就写「百分点」，别和 % 混用。",
        "单位：%，百分点，点，亿元，万人，万亿。同一个指标前后要一致。",
        "可选加一列「分项」：填了大类下的子项（如 人民币贷款、食品），会自动算分项贡献度。",
        "这张示例故意留了 3 处问题：PPI 2024-03 重复、PPI 2024-09 数值空、CPI 有两行写成百分点。",
    ], 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 96
    wb.save(str(out))

    print(f"已存：{out}")
    print(f"4 个指标、24 个月（{periods[0]} 至 {periods[-1]}），故意留了 3 处问题：")
    print("  · PPI同比 2024-03 出现两次，数值还不同（期间重复）")
    print("  · PPI同比 2024-09 数值空着（缺值）")
    print("  · CPI同比 2024-01、2024-02 的单位写成「百分点」（和 % 混用）")
    print("\n接着跑：check 宏观指标示例.xlsx　和　read 宏观指标示例.xlsx")
    return 0


def check_engine():
    bad = 0

    def eq(name, got, want, tol=0.02):
        nonlocal bad
        ok = (got == want) if isinstance(want, (str, tuple)) or want is None else (
            got is not None and abs(got - want) <= tol)
        if not ok:
            print(f"  ✘ {name}：算得 {got}，应为 {want}")
            bad += 1

    eq("期间 2025-03", parse_period("2025-03"), ("2025-03", "M", 2025, 3))
    eq("期间 2025年3月", parse_period("2025年3月"), ("2025-03", "M", 2025, 3))
    eq("期间 2025Q1", parse_period("2025Q1"), ("2025-Q1", "Q", 2025, 1))
    eq("期间 2025年一季度", parse_period("2025年一季度"), ("2025-Q1", "Q", 2025, 1))
    eq("期间 2025-13 应认不出", parse_period("2025-13"), None)

    e = enrich([pt_mk("2024-01", 100), pt_mk("2025-01", 120), pt_mk("2025-02", 126)])
    eq("同比 120/100", e[1]["yoy"], 20.0)
    eq("环比 126/120", e[2]["mom"], 5.0)
    eq("年化 5%×12", e[2]["annual"], 79.59)
    r = enrich([pt_mk("2024-01", 3.0, "%"), pt_mk("2025-01", 3.2, "%")])
    eq("率指标同比是百分点差", r[1]["yoy"], 0.2)
    eq("率指标不年化", r[1]["annual"], None)
    q = enrich([pt_mk("2024-Q1", 100), pt_mk("2024-Q2", 102)])
    eq("季度环比", q[1]["mom"], 2.0)
    eq("季度折年值", q[1]["annual_value"], 408.0)

    s = enrich([pt_mk(f"2025-0{i}", v) for i, v in enumerate([1, 2, 4, 8], 1)])
    eq("连续 3 期同向", runs(s)[-1], 3)
    t = turning_points(enrich([pt_mk(f"2025-0{i}", v) for i, v in enumerate([1, 2, 3, 2], 1)]))
    eq("拐点识别", (len(t), t[0]["label"] if t else ""), (1, "由升转降"))
    eq("PMI 50 以上", state("pmi", 50.3, 0.1, None)[1], "above50")
    eq("PMI 50 以下", state("pmi", 49.9, -0.1, None)[1], "below50")
    eq("CPI 0 轴以下", state("cpi", -0.3, -0.1, None)[1], "down")
    eq("失业率方向", state("emp", 5.2, 0.1, None)[1], "up")
    if bad:
        print(f"结论：{bad} 个算例不对，先别用。")
        return 2
    print("  ✔ 期间识别 5 个、同比环比年化 6 个、趋势拐点 2 个、状态判定 4 个，全部对得上")
    print("结论：引擎正常，可以 read。")
    print(f"（{DISCLAIM}）")
    return 0


def pt_mk(period, value, unit="亿元"):
    q = parse_period(period)
    return {"period": q[0], "kind": q[1], "year": q[2], "sub": q[3],
            "value": value, "unit": unit, "comp": "", "name": "自检"}


def cmd_check(a):
    if not a.file:
        print("自检：用已知算例检查期间识别、同比环比、趋势拐点、状态判定")
        return check_engine()
    f = hk.need_file(a.file, ".xlsx", ".csv")
    t = read_table(f)
    groups = group(t["records"])
    issues = t["issues"] + audit(groups)
    n_bad, n_warn = issue_counts(issues)
    dups = sum(1 for i in issues if "重复" in i["msg"])
    print(f"检查 {f.name}：{len(dict.fromkeys(r['name'] for r in t['records']))} 个指标，"
          f"{len(t['records'])} 条记录" + (f"（{dups} 行重复已忽略）" if dups else "") + "\n")

    order = {"✘": 0, "⚠": 1}
    for lev in ("✘", "⚠"):
        sel = [i for i in issues if i["level"] == lev]
        if not sel:
            continue
        print(f"{'必须改' if lev == '✘' else '提醒'}（{lev} {len(sel)} 处）")
        for i in sel:
            print(f"  {lev} {i['msg']}")
        print()

    print("信息（·）")
    for name in dict.fromkeys(r["name"] for r in t["records"]):
        pts = [p for r in t["records"] if r["name"] == name for p in [r]]
        pts.sort(key=pkey)
        units = [p["unit"] for p in pts if p["unit"]]
        vals = [p for p in pts if p["value"] is not None]
        print(f"  · {name}：{len(pts)} 行、{len(vals)} 个有效点，{pts[0]['period']} 至 {pts[-1]['period']}，"
              f"单位 {units[0] if units else '未填'}，类型 {KIND_NAME[kind_of(name)]}")
    print()
    if n_bad:
        print(f"结论：{n_bad} 处必须改（✘）、{n_warn} 处提醒（⚠）。read 会按规则跳过或取第一条，改完再解读更稳。")
        return 2
    if n_warn:
        print(f"结论：没有必须改的，{n_warn} 处提醒。可以直接 read。")
        return 0
    print("结论：表没问题，可以 read。")
    return 0


def cmd_read(a):
    f = hk.need_file(a.file, ".xlsx", ".csv")
    t = read_table(f)
    groups = group(t["records"])
    issues = t["issues"] + audit(groups)
    n_bad, n_warn = issue_counts(issues)
    series = series_all(groups)
    live = [s for s in series if s["latest"] is not None]
    if not live:
        raise hk.UserError("表里没有一个能用的数值：先补上「数值」列")
    comps = {}
    for name in dict.fromkeys(s["name"] for s in series):
        c = contributions(groups, name)
        if c:
            comps[name] = c
    first_p = min(s["first"]["period"] for s in series)
    last_p = max(s["last"]["period"] for s in series)
    span = first_p if first_p == last_p else f"{first_p} 至 {last_p}"

    print("宏观数据解读（本机算，不联网、不上传）\n")
    print(f"读到 {len(dict.fromkeys(s['name'] for s in series))} 个指标、{span}；"
          + (f"表里有 {n_bad} 处必须改、{n_warn} 处提醒（跑 check 看明细），已按规则处理"
             if n_bad or n_warn else "表没问题") + "\n")
    print_series_table(series)

    turns = [(label(s), s["turns"]) for s in series if s["turns"]]
    if turns:
        print("\n拐点（方向改变）：")
        for n, ts in turns:
            x = ts[-1]
            print(f"  · {n}：{len(ts)} 处，最近 {x['period']} {x['label']}"
                  f"（{sign(x['before'])} → {sign(x['after'])}）")
    else:
        print("\n拐点：表内没有方向改变。")
    r3 = [(label(s), s["latest"]["run"]) for s in series
          if s["latest"] and (s["latest"].get("run") or 0) >= 3]
    if r3:
        print("连续 3 期同向：" + "、".join(f"{n} {k} 期" for n, k in r3))
    ann = []
    for s in series:
        p = s["latest"]
        if not p:
            continue
        if p.get("annual") is not None:
            ann.append(f"{label(s)} 环比年化 {pct(p['annual'])}")
        if p.get("annual_value") is not None:
            ann.append(f"{label(s)} 单季折年 {num(p['annual_value'])}")
    if ann:
        print("年化：" + "；".join(ann) + "（按环比复利折算，不是官方季节调整折年率）")

    for n, c in comps.items():
        print(f"\n分项贡献（{n} {c['period']}）：")
        for r in c["rows"]:
            print(f"  · {r['comp']} {num(r['value'])}"
                  + (f"，结构 {pct(r['share'])}" if r["share"] is not None else "")
                  + (f"，占变动 {pct(r['contrib'])}" if r["contrib"] is not None else ""))

    imps = impacts([(label(s), s["kind"], s["latest"]["signal"], s["latest"]["state"])
                     for s in live])
    links = []
    for r in imps:
        for x in r["link"].split("/"):
            if x not in links:
                links.append(x)
    print("\n行业影响（规则推演，不是预测）：")
    if imps:
        for r in imps[:8]:
            print(f"  · [{r['link']}] {r['indicator']} → {r['industry']}（{r['direction']}）")
        if len(imps) > 8:
            print(f"  ……共 {len(imps)} 条，完整表格在 docx 里")
        print(f"  落在：{'、'.join(links)}；只按指标方向和位置推，不含幅度。")
    else:
        print("  · 表内指标没对上规则表，这次不给行业结论。")

    d = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_d = hk.new_path(d / "宏观解读.docx")
    out_x = hk.new_path(d / "图表数据.xlsx")
    write_docx(out_d, series, groups, issues, f.name, span, comps)
    write_xlsx(out_x, series)
    print(f"\n已存：{out_d}")
    print(f"已存：{out_x}（长表，指标/期间/数值/同比/环比，可直接给 hopkit-data-figure 画图）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读指标表、能写图表数据 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写解读报告 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("认得：xlsx / csv；期间 YYYY-MM 或 YYYY-Q1；指标自动归类 CPI/PPI/PMI/GDP/社融/失业率/进出口")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="mr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def add_common(c):
        c.add_argument("file", nargs="?", help="宏观指标表（.xlsx 或 .csv）")
        c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")

    c = s.add_parser("read", help="算同比环比、找拐点、落到行业影响，出 Word 报告和图表数据")
    add_common(c)
    c = s.add_parser("check", help="查表：期间格式、重复、缺值、单位；不带文件则自检引擎")
    add_common(c)
    c = s.add_parser("sample", help="造一份 24 个月的宏观指标示例表（故意留 3 处问题）")
    c.add_argument("--out")
    return hk.run(p, {"read": cmd_read, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
