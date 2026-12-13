"""销售提成核算：读业绩表（销售、团队、客户、合同号、合同额、回款额、毛利、期间、退款/坏账额）和
提成规则表（口径、阶梯下限、上限、提成率，可按团队或岗位分别设），按个人当期累计口径金额定档，
超额累进或整档计提，退款坏账按原提成率扣回，团队负责人按团队总口径拿分成，可单人封顶；
出提成核算 Excel 和每人一张的个人提成单。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from collections import Counter, OrderedDict
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("提成只按表里的业绩和规则算：回款、退款、坏账以财务入账为准，规则以公司正式发布的提成制度为准；"
            "算出来的是建议发放数，发放前请销售本人和财务各自核对签字。")

INF = float("inf")

PERF_ALIASES = {
    "sales": ("销售", "销售员", "业务员", "销售人员", "销售代表", "姓名", "人员", "员工", "客户经理", "负责人"),
    "team": ("团队", "所属团队", "销售团队", "部门", "小组", "组别", "区域", "大区"),
    "role": ("岗位", "职级", "职位", "岗位级别"),
    "cust": ("客户", "客户名称", "客户名", "单位名称"),
    "contract": ("合同号", "合同编号", "订单号", "订单编号", "合同", "单号"),
    "amt": ("合同额", "合同金额", "签约额", "签约金额", "订单金额", "销售额", "成交额"),
    "paid": ("回款额", "回款金额", "回款", "实收金额", "到账金额", "收款金额", "实收", "已回款"),
    "margin": ("毛利", "毛利额", "毛利润", "毛利金额"),
    "period": ("期间", "月份", "业绩期间", "所属期间", "结算月", "业绩月份", "核算期间", "日期", "回款日期"),
    "refund": ("退款/坏账额", "退款坏账额", "退款/坏账", "退款额", "退款金额", "退款", "扣回额", "扣回金额"),
    "bad": ("坏账额", "坏账金额", "坏账", "坏账损失"),
}
PERF_ORDER = ["sales", "team", "role", "cust", "contract", "amt", "paid", "margin", "period", "refund", "bad"]
PERF_NAME = {"sales": "销售", "team": "团队", "role": "岗位", "cust": "客户", "contract": "合同号",
             "amt": "合同额", "paid": "回款额", "margin": "毛利", "period": "期间", "refund": "退款", "bad": "坏账"}

RULE_ALIASES = {
    "scope": ("适用", "适用范围", "适用团队", "适用岗位", "适用对象", "团队/岗位", "规则名", "团队", "岗位", "部门"),
    "basis": ("口径", "提成口径", "计提口径", "计提基数", "基数"),
    "lower": ("下限", "阶梯下限", "起点", "金额下限", "从", "大于"),
    "upper": ("上限", "阶梯上限", "终点", "金额上限", "至", "到"),
    "rate": ("提成率", "提成比例", "费率", "比例", "提成点", "点数"),
}
RULE_ORDER = ["scope", "basis", "lower", "upper", "rate"]

TEAM_ALIASES = {
    "team": ("团队", "所属团队", "部门", "小组", "组别"),
    "leader": ("负责人", "团队负责人", "组长", "经理", "主管", "团队长"),
    "share": ("分成比例", "负责人分成", "分成率", "团队分成", "分成", "管理提成比例"),
}
TEAM_ORDER = ["team", "leader", "share"]

BASIS_NAME = {"amt": "合同额", "paid": "回款额", "margin": "毛利"}
DEFAULT_SCOPE = ("", "全部", "默认", "通用", "所有", "全员", "公司", "*")

NUMERIC_ROLES = {"amt", "paid", "margin", "refund", "bad", "lower", "upper", "rate", "share"}


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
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
            if role in NUMERIC_ROLES and ("日期" in h or "时间" in h):
                continue
            hit = [a for a in aliases[role] if len(a) >= 2 and a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


KINDS = {
    "perf": (PERF_ALIASES, PERF_ORDER,
             lambda c: (5 if "sales" in c else 0) + (4 if {"amt", "paid", "margin"} & set(c) else 0)
             + (2 if "period" in c else 0) + len(c) if "sales" in c and {"amt", "paid", "margin"} & set(c) else -1),
    "rule": (RULE_ALIASES, RULE_ORDER,
             lambda c: (5 if "lower" in c else 0) + (5 if "rate" in c else 0) + len(c)
             if "lower" in c and "rate" in c else -1),
    "team": (TEAM_ALIASES, TEAM_ORDER,
             lambda c: (5 if "leader" in c else 0) + (5 if "share" in c else 0) + len(c)
             if "leader" in c and "share" in c else -1),
}


def find_header(rows, kind):
    aliases, order, sc = KINDS[kind]
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        s = sc(cols)
        if s > best[0]:
            best = (s, i, cols)
    return best


def open_book(f, sheet=None):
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
    except ImportError:
        raise hk.UserError("openpyxl 没装：运行 pip install -r requirements.txt")
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        names = list(wb.sheetnames)
        if sheet:
            if sheet not in names:
                raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(names)}")
        out = []
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:50000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


def pick(sheets, kind, prefer=None, skip=()):
    best = None
    for name, rows in sheets:
        if name in skip:
            continue
        s, hrow, cols = find_header(rows, kind)
        if s < 0:
            continue
        s += 100 if prefer and name == prefer else 0
        if best is None or s > best[0]:
            best = (s, name, rows, hrow, cols)
    return best


# ---------- 数值、期间 ----------

def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "").replace("元", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "不限", "以上", "∞"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千|w|k)?", s, re.I)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3, "w": 1e4, "k": 1e3}.get((m.group(2) or "").lower(), 1)
    return -x if neg else x


def to_rate(v):
    """2% / 0.02 / 2 都认成 0.02；返回 (值, 原文)"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        x = float(v)
        return x if abs(x) <= 1 else x / 100
    s = str(v).strip().replace(" ", "").replace("％", "%")
    if not s:
        return None
    pct = s.endswith("%")
    s2 = s.rstrip("%").replace("‰", "")
    try:
        x = float(s2)
    except ValueError:
        return "?"
    if "‰" in s:
        return x / 1000
    if pct:
        return x / 100
    return x if abs(x) <= 1 else x / 100


PER_RE = [
    (re.compile(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*月?"), lambda m: (int(m[1]), int(m[2]))),
    (re.compile(r"^(\d{4})(\d{2})(?:\d{2})?$"), lambda m: (int(m[1]), int(m[2]))),
]
Q_RE = re.compile(r"(\d{4})\s*年?\s*(?:q|第)\s*([1-4一二三四])\s*季?度?", re.I)
EXCEL_EPOCH = date(1899, 12, 30)


def parse_period(v):
    """认成 YYYY-MM 或 YYYY-Qn；认不出返回 None"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return f"{v.year}-{v.month:02d}"
    if isinstance(v, date):
        return f"{v.year}-{v.month:02d}"
    if isinstance(v, (int, float)):
        x = int(v)
        if 190001 <= x <= 210012 and 1 <= x % 100 <= 12:
            return f"{x // 100}-{x % 100:02d}"
        if 19000101 <= x <= 21001231:
            return f"{x // 10000}-{x // 100 % 100:02d}"
        if 20000 <= x <= 80000:
            d = EXCEL_EPOCH + timedelta(days=x)
            return f"{d.year}-{d.month:02d}"
        return None
    s = str(v).strip()
    m = Q_RE.search(s)
    if m:
        q = "一二三四".find(m[2]) + 1 if m[2] in "一二三四" else int(m[2])
        return f"{m[1]}-Q{q}"
    for rx, fn in PER_RE:
        m = rx.search(s)
        if m:
            y, mo = fn(m)
            if 1900 <= y <= 2100 and 1 <= mo <= 12:
                return f"{y}-{mo:02d}"
    return None


def parse_basis(v):
    s = norm(v)
    if not s:
        return ""
    if "回款" in s or "实收" in s or "到账" in s or "收款" in s:
        return "paid"
    if "毛利" in s:
        return "margin"
    if "合同" in s or "签约" in s or "销售额" in s or "订单" in s or "成交" in s:
        return "amt"
    return "?"


def wan(x):
    if x is None:
        return "—"
    if x == INF:
        return "以上"
    if abs(x) >= 1e4 and abs(x) % 1e4 == 0:
        return f"{x / 1e4:g}万"
    return f"{x:,.0f}"


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def pct(x):
    return "—" if x is None else f"{x * 100:.4g}%"


# ---------- 解析 ----------

def cell(row, cols, role):
    j = cols.get(role)
    return row[j] if j is not None and j < len(row) else None


def parse_perf(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = " ".join(str(v or "") for v in row[:3])
        if re.search(r"合计|小计|总计", first):
            continue
        r = {"row": i + 1}
        for k in ("sales", "team", "role", "cust", "contract"):
            v = cell(row, cols, k)
            r[k] = str(v).strip() if v is not None else ""
            if isinstance(v, float) and v.is_integer():
                r[k] = str(int(v))
        r["period_raw"] = str(cell(row, cols, "period") or "").strip()
        pv = cell(row, cols, "period")
        r["period"] = parse_period(pv)
        r["badnum"] = []
        for k in ("amt", "paid", "margin", "refund", "bad"):
            v = cell(row, cols, k)
            x = to_num(v)
            if x is None and str(v if v is not None else "").strip() not in ("", "-", "—", "无"):
                r["badnum"].append((k, str(v)))
            r[k] = x
        r["back"] = (r["refund"] or 0) + (r["bad"] or 0)
        out.append(r)
    return out


def parse_rules(rows, hrow, cols):
    sets = OrderedDict()
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        lo_raw = cell(row, cols, "lower")
        rate_raw = cell(row, cols, "rate")
        if lo_raw is None and rate_raw is None:
            continue
        scope = str(cell(row, cols, "scope") or "").strip()
        key = "默认" if scope in DEFAULT_SCOPE else scope
        lo = to_num(lo_raw)
        up = to_num(cell(row, cols, "upper"))
        rate = to_rate(rate_raw)
        b_raw = str(cell(row, cols, "basis") or "").strip()
        sets.setdefault(key, []).append({
            "row": i + 1, "scope": key, "basis_raw": b_raw, "basis": parse_basis(b_raw),
            "lo": lo if lo is not None else 0.0, "lo_raw": lo_raw,
            "hi": up if up is not None else INF, "rate": rate, "rate_raw": rate_raw,
        })
    rules = OrderedDict()
    for k, ts in sets.items():
        ts.sort(key=lambda t: (t["lo"], t["hi"]))
        bs = [t["basis"] for t in ts if t["basis"] and t["basis"] != "?"]
        rules[k] = {"name": k, "tiers": ts, "basis": bs[0] if bs else "paid",
                    "basis_set": set(t["basis"] for t in ts if t["basis"])}
    return rules


def parse_teams(rows, hrow, cols):
    out = OrderedDict()
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        team = str(cell(row, cols, "team") or "").strip()
        leader = str(cell(row, cols, "leader") or "").strip()
        if not team and not leader:
            continue
        share = to_rate(cell(row, cols, "share"))
        out[team or leader] = {"row": i + 1, "team": team, "leader": leader, "share": share}
    return out


# ---------- 计算 ----------

def tier_calc(B, tiers, mode):
    """返回 (提成, 明细[(下限, 上限, 费率, 计提金额, 提成)], 落档费率)"""
    ok = [t for t in tiers if isinstance(t["rate"], float)]
    if B <= 0 or not ok:
        return 0.0, [], None
    if mode == "full":
        hit = None
        for t in ok:
            if (t["lo"] < B <= t["hi"]) or (B <= t["lo"] == 0 and t is ok[0]):
                hit = t
                break
        if hit is None:  # 落在断档里或超过最后一档上限：按下限不超过它的最高一档
            cands = [t for t in ok if t["lo"] <= B]
            hit = cands[-1] if cands else ok[0]
        c = B * hit["rate"]
        return c, [(hit["lo"], hit["hi"], hit["rate"], B, c)], hit["rate"]
    parts, total = [], 0.0
    for t in ok:
        seg = min(B, t["hi"]) - t["lo"]
        if seg <= 0:
            continue
        c = seg * t["rate"]
        parts.append((t["lo"], t["hi"], t["rate"], seg, c))
        total += c
    return total, parts, (parts[-1][2] if parts else None)


def pick_rule(rules, team, role):
    if team and team in rules:
        return rules[team]
    if role and role in rules:
        return rules[role]
    return rules.get("默认")


def compute(perf, rules, teams, mode, cap, period=None):
    rows = [r for r in perf if r["sales"]]
    if period:
        rows = [r for r in rows if (r["period"] or r["period_raw"]) == period]
        if not rows:
            raise hk.UserError(f"业绩表里没有期间是 {period} 的行；表里有："
                               + "、".join(sorted({r['period'] or r['period_raw'] for r in perf if r['sales']})))
    groups = OrderedDict()
    for r in rows:
        per = r["period"] or (r["period_raw"] or "期间不明")
        groups.setdefault((r["sales"], per), []).append(r)

    persons = OrderedDict()
    for (name, per), rs in groups.items():
        team = Counter(r["team"] for r in rs if r["team"]).most_common(1)
        team = team[0][0] if team else ""
        role = Counter(r["role"] for r in rs if r["role"]).most_common(1)
        role = role[0][0] if role else ""
        rule = pick_rule(rules, team, role)
        basis = rule["basis"] if rule else "paid"
        B = sum(r[basis] or 0 for r in rs)
        if rule:
            comm, parts, top = tier_calc(B, rule["tiers"], mode)
        else:
            comm, parts, top = 0.0, [], None
        eff = comm / B if B > 0 else 0.0
        for r in rs:
            r["basis"] = basis
            r["base_amt"] = r[basis] or 0
            r["comm"] = r["base_amt"] * eff
            r["eff"] = eff
            r["deduct"] = r["back"] * eff
        persons[(name, per)] = {
            "name": name, "period": per, "team": team, "role": role,
            "rule": rule["name"] if rule else "（没有适用规则）", "basis": basis, "B": B,
            "amt": sum(r["amt"] or 0 for r in rs), "paid": sum(r["paid"] or 0 for r in rs),
            "margin": sum(r["margin"] or 0 for r in rs), "n": len(rs),
            "comm": comm, "parts": parts, "top": top, "eff": eff,
            "deduct": sum(r["deduct"] for r in rs), "back": sum(r["back"] for r in rs),
            "share": 0.0, "share_from": "", "rows": rs,
        }

    # 团队汇总 + 负责人分成
    tsum = OrderedDict()
    for p in persons.values():
        k = (p["team"] or "（未填团队）", p["period"])
        t = tsum.setdefault(k, {"team": k[0], "period": k[1], "members": [], "amt": 0.0, "paid": 0.0,
                                "margin": 0.0, "B": 0.0, "comm": 0.0, "deduct": 0.0,
                                "leader": "", "ratio": None, "share": 0.0})
        t["members"].append(p["name"])
        for f in ("amt", "paid", "margin", "B", "comm", "deduct"):
            t[f] += p[f]
    if teams:
        for t in tsum.values():
            info = teams.get(t["team"])
            if not info or not info["leader"] or not isinstance(info["share"], float) or info["share"] < 0:
                continue
            t["leader"], t["ratio"] = info["leader"], info["share"]
            t["share"] = t["B"] * info["share"]
            key = (info["leader"], t["period"])
            if key not in persons:
                persons[key] = {"name": info["leader"], "period": t["period"], "team": t["team"], "role": "",
                                "rule": "（只拿团队分成）", "basis": "", "B": 0.0, "amt": 0.0, "paid": 0.0,
                                "margin": 0.0, "n": 0, "comm": 0.0, "parts": [], "top": None, "eff": 0.0,
                                "deduct": 0.0, "back": 0.0, "share": 0.0, "share_from": "", "rows": []}
            persons[key]["share"] += t["share"]
            persons[key]["share_from"] = "、".join(x for x in (persons[key]["share_from"], t["team"]) if x)

    for p in persons.values():
        gross = p["comm"] - p["deduct"] + p["share"]
        p["gross"] = gross
        p["capcut"] = max(gross - cap, 0.0) if cap is not None else 0.0
        p["pay"] = gross - p["capcut"]
    return persons, tsum, rows


# ---------- 检查 ----------

def validate(perf, pcols, rules, teams):
    P = []

    def add(lv, where, what, fix):
        P.append((lv, where, what, fix))

    for k, rs in rules.items():
        ts = rs["tiers"]
        for t in ts:
            r = t["rate"]
            if r == "?" or r is None:
                add("✘", f"规则「{k}」第 {t['row']} 行", f"提成率「{t['rate_raw']}」认不出",
                    "写成 3% 或 0.03")
            elif r > 1 or r < 0:
                add("✘", f"规则「{k}」第 {t['row']} 行", f"提成率 {pct(r)}：大于 100% 或是负数",
                    "多半是多打了一位或把 3% 写成了 300%，按制度改回来")
            if t["hi"] <= t["lo"]:
                add("✘", f"规则「{k}」第 {t['row']} 行", f"上限 {wan(t['hi'])} 不大于下限 {wan(t['lo'])}",
                    "下限写小的、上限写大的；最后一档上限留空表示不封顶")
            if t["basis"] == "?":
                add("✘", f"规则「{k}」第 {t['row']} 行", f"口径「{t['basis_raw']}」认不出",
                    "口径只认 合同额 / 回款额 / 毛利")
        for a, b in zip(ts, ts[1:]):
            if b["lo"] < a["hi"]:
                add("✘", f"规则「{k}」第 {a['row']}、{b['row']} 行",
                    f"阶梯重叠：{wan(a['lo'])}–{wan(a['hi'])} 和 {wan(b['lo'])}–{wan(b['hi'])} 有交叉",
                    f"下一档的下限应等于上一档的上限（{wan(a['hi'])}）")
            elif b["lo"] > a["hi"]:
                add("✘", f"规则「{k}」第 {a['row']}、{b['row']} 行",
                    f"阶梯断档：{wan(a['hi'])}–{wan(b['lo'])} 之间没有费率",
                    f"把下一档的下限改成 {wan(a['hi'])}，否则落在中间的金额超额累进时这段不计提")
        if ts and ts[0]["lo"] > 0:
            add("⚠", f"规则「{k}」", f"第一档从 {wan(ts[0]['lo'])} 起，低于它的部分没有提成",
                "如果是起提门槛就不用改；不是的话第一档下限写 0")
        if ts and ts[-1]["hi"] != INF:
            add("⚠", f"规则「{k}」", f"最后一档有上限 {wan(ts[-1]['hi'])}，超过的部分没有提成",
                "最后一档上限留空表示不封顶；要限制单人总额用 --cap")
        if len(rs["basis_set"] - {"?"}) > 1:
            add("✘", f"规则「{k}」", "同一套规则里口径不一致：" + "、".join(BASIS_NAME[b] for b in rs["basis_set"] if b in BASIS_NAME),
                "一套规则只用一个口径；要分口径就按团队或岗位分开写")
        b = rs["basis"]
        if b not in pcols:
            add("✘", f"规则「{k}」", f"口径是 {BASIS_NAME[b]}，但业绩表里没有这一列", f"业绩表加一列 {BASIS_NAME[b]}")

    names = {r["team"] for r in perf} | {r["role"] for r in perf}
    for k in rules:
        if k != "默认" and k not in names:
            add("·", f"规则「{k}」", "业绩表里没有这个团队或岗位，这套规则用不上", "看看是不是团队名写法不一致")
    if "默认" not in rules:
        miss = sorted({r["sales"] for r in perf if r["sales"] and r["team"] not in rules and r["role"] not in rules})
        if miss:
            add("✘", "提成规则", f"没有默认规则，{len(miss)} 人找不到适用规则：{'、'.join(miss[:8])}",
                "加一套「适用」留空或写「全部」的默认规则，或者给他们的团队单独设规则")

    for t in teams.values():
        s = t["share"]
        if s is None or s == "?":
            add("✘", f"团队分成第 {t['row']} 行", f"「{t['team']}」分成比例认不出", "写成 0.5% 或 0.005")
        elif s > 1 or s < 0:
            add("✘", f"团队分成第 {t['row']} 行", f"「{t['team']}」分成比例 {pct(s)}：大于 100% 或是负数",
                "一般在 0.2%–2% 之间，按制度改")
        if t["team"] and t["team"] not in {r["team"] for r in perf}:
            add("·", f"团队分成第 {t['row']} 行", f"业绩表里没有团队「{t['team']}」", "团队名写法要和业绩表一致")

    seen = {}
    contract_paid = {}
    for r in perf:
        w = f"业绩第 {r['row']} 行" + (f"（{r['contract']}）" if r["contract"] else "")
        if not r["sales"]:
            add("✘", w, "销售名为空，这一行不会算进任何人的提成", "补上销售姓名")
        if r["period"] is None:
            add("✘", w, f"期间「{r['period_raw'] or '空'}」认不出", "写成 2026-10、2026年10月 或 202610；按季写 2026Q3")
        for k, raw in r["badnum"]:
            add("✘", w, f"{PERF_NAME[k]}「{raw}」不是数字", "只写数字，别带文字说明")
        if r["amt"] is not None and r["paid"] is not None and r["paid"] > r["amt"] + 0.005:
            add("✘", w, f"回款 {money(r['paid'])} 大于合同额 {money(r['amt'])}",
                "核对是不是把两单的回款记到一行，或合同额少录了")
        if r["margin"] is not None and r["amt"] is not None and r["margin"] > r["amt"] + 0.005:
            add("⚠", w, f"毛利 {money(r['margin'])} 大于合同额 {money(r['amt'])}", "毛利一般小于合同额，核对一下")
        for k in ("amt", "paid", "margin"):
            if r[k] is not None and r[k] < 0:
                add("⚠", w, f"{PERF_NAME[k]} 是负数 {money(r[k])}",
                    "退款和坏账请写在「退款/坏账额」列（正数），按原提成率扣回；负数会直接压低口径金额")
        if r["back"] and r["paid"] is not None and r["back"] > r["paid"] + 0.005:
            add("⚠", w, f"退款/坏账 {money(r['back'])} 大于回款 {money(r['paid'])}", "核对退款金额")
        if r["contract"]:
            key = (r["contract"], r["period"] or r["period_raw"])
            if key in seen:
                add("✘", w, f"合同号 {r['contract']} 在同一期间重复（和第 {seen[key]} 行）",
                    "疑似重复录入，会重复计提；分期回款请分别写在不同期间")
            else:
                seen[key] = r["row"]
            c = contract_paid.setdefault(r["contract"], [0.0, r["amt"], []])
            c[0] += r["paid"] or 0
            c[2].append(r["row"])
    for no, (paid, amt, rws) in contract_paid.items():
        if len(rws) > 1 and amt and paid > amt + 0.005:
            add("⚠", f"合同 {no}（第 {'、'.join(map(str, rws))} 行）",
                f"几期回款累计 {money(paid)} 超过合同额 {money(amt)}", "核对有没有重复记回款")
    return P


# ---------- 读入 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    best = pick(sheets, "perf", prefer=getattr(a, "sheet", None))
    if best is None:
        raise hk.UserError("没认出业绩表：表头至少要有 销售 和 合同额 / 回款额 / 毛利 中的一列，表头放在前几行")
    _, psheet, prows, phrow, pcols = best
    perf = parse_perf(prows, phrow, pcols)
    if not perf:
        raise hk.UserError("业绩表表头认出来了，但下面没有数据")

    rsrc = sheets
    rname = f.name
    if getattr(a, "rules", None):
        rf = hk.need_file(a.rules, ".xlsx", ".xlsm", ".csv", ".xls")
        rsrc = open_book(rf)
        rname = rf.name
    rb = pick(rsrc, "rule", skip=(psheet,) if rsrc is sheets else ())
    if rb is None:
        raise hk.UserError("没认出提成规则表：要有 下限、提成率 两列（再加 上限、口径、适用团队/岗位），"
                           "可以放在业绩表同一个 Excel 的另一张表里，或用 --rules 指定")
    _, rsheet, rrows, rhrow, rcols = rb
    rules = parse_rules(rrows, rhrow, rcols)
    if not rules:
        raise hk.UserError("提成规则表是空的")

    teams, tsrc = {}, ""
    tb = pick(rsrc, "team", skip=(psheet, rsheet))
    if tb is None and rsrc is not sheets:
        tb = pick(sheets, "team", skip=(psheet,))
    if tb is not None:
        _, tsheet, trows, throw, tcols = tb
        teams = parse_teams(trows, throw, tcols)
        tsrc = tsheet
    prob = validate(perf, pcols, rules, teams)
    src = {"file": f.name, "psheet": psheet, "rfile": rname, "rsheet": rsheet, "tsheet": tsrc}
    return src, pcols, perf, rules, teams, prob


# ---------- 输出 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def padc(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  " + "  ".join(padc(h, widths[i]) for i, h in enumerate(head)))
    print("  " + "  ".join("-" * w for w in widths))
    for r in rows:
        print("  " + "  ".join(padc(v, widths[i], right=bool(re.fullmatch(r"-?[\d,.%]+", str(v))))
                               for i, v in enumerate(r)))


def seg_name(lo, hi):
    return f"{wan(lo)}以上" if hi == INF else f"{wan(lo)}–{wan(hi)}"


def tier_text(parts, mode):
    if not parts:
        return "—"
    if mode == "full":
        lo, hi, r, seg, c = parts[0]
        return f"落在 {seg_name(lo, hi)} 档，{money(seg)}×{pct(r)}={money(c)}"
    return "；".join(f"{seg_name(lo, hi)}：{money(seg)}×{pct(r)}={money(c)}" for lo, hi, r, seg, c in parts)


def _style():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="BFBFBF")
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"), "bold": Font(bold=True),
        "title": Font(bold=True, size=13), "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"), "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(wrap_text=True, vertical="top"), "border": Border(left=thin, right=thin, top=thin, bottom=thin),
        "grey": Font(color="808080", size=9),
    }


def write_table(ws, r0, head, rows, widths=None, money_cols=(), pct_cols=(), st=None):
    st = st or _style()
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(r0, j, h)
        c.font, c.fill, c.alignment, c.border = st["bold"], st["head"], st["center"], st["border"]
    for i, row in enumerate(rows, r0 + 1):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.border = st["border"]
            if j in money_cols and isinstance(v, (int, float)):
                c.number_format = "#,##0.00"
            elif j in pct_cols and isinstance(v, (int, float)):
                c.number_format = "0.00%"
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    return r0 + len(rows) + 1


def calc_xlsx(out, persons, tsum, rows, rules, mode, cap, src, prob):
    from openpyxl import Workbook
    st = _style()
    mname = "超额累进" if mode == "tiered" else "整档计提"
    wb = Workbook()
    ws = wb.active
    ws.title = "个人汇总"
    ws["A1"] = f"销售提成核算（{mname}" + (f"，单人封顶 {money(cap)}" if cap is not None else "") + "）"
    ws["A1"].font = st["title"]
    ws["A2"] = (f"业绩：{src['file']}「{src['psheet']}」；规则：{src['rfile']}「{src['rsheet']}」"
                + (f"；团队分成：「{src['tsheet']}」" if src["tsheet"] else "；没有团队分成表"))
    ws["A2"].font = st["grey"]
    head = ["销售", "团队", "岗位", "期间", "适用规则", "口径", "单数", "合同额", "回款额", "毛利", "口径金额",
            "落档费率", "综合提成率", "个人提成", "扣回", "团队分成", "封顶扣减", "应发提成", "阶梯计算"]
    data = []
    for p in persons.values():
        data.append([p["name"], p["team"], p["role"], p["period"], p["rule"], BASIS_NAME.get(p["basis"], ""),
                     p["n"], p["amt"], p["paid"], p["margin"], p["B"], p["top"], p["eff"],
                     round(p["comm"], 2), round(p["deduct"], 2), round(p["share"], 2), round(p["capcut"], 2),
                     round(p["pay"], 2), tier_text(p["parts"], mode)])
    tot = ["合计", "", "", "", "", "", sum(p["n"] for p in persons.values())] + \
          [sum(p[k] for p in persons.values()) for k in ("amt", "paid", "margin", "B")] + ["", ""] + \
          [round(sum(p[k] for p in persons.values()), 2) for k in ("comm", "deduct", "share", "capcut", "pay")] + [""]
    end = write_table(ws, 4, head, data + [tot],
                      [10, 12, 8, 9, 12, 8, 6, 13, 13, 12, 13, 9, 10, 12, 10, 10, 10, 12, 60],
                      money_cols=(8, 9, 10, 11, 14, 15, 16, 17, 18), pct_cols=(12, 13), st=st)
    for j in range(1, len(head) + 1):
        ws.cell(end - 1, j).font = st["bold"]
    for i, p in enumerate(persons.values(), 5):
        if p["capcut"] > 0:
            ws.cell(i, 17).fill = st["yellow"]
        if p["rule"].startswith("（没有"):
            ws.cell(i, 5).fill = st["red"]
    ws.cell(end + 1, 1, "口径：个人当期累计口径金额定档。" + (
        "超额累进＝各档(本档内金额×本档费率)求和；" if mode == "tiered" else "整档＝口径金额×落档费率；")
        + "综合提成率＝个人提成÷口径金额；扣回＝退款坏账×综合提成率；团队分成＝团队口径合计×分成比例；"
        "应发＝个人提成−扣回＋团队分成−封顶扣减。").font = st["grey"]
    ws.cell(end + 2, 1, DISCLAIM).font = st["grey"]
    ws.freeze_panes = "B5"

    ws = wb.create_sheet("逐单明细")
    head = ["行号", "销售", "团队", "期间", "客户", "合同号", "合同额", "回款额", "毛利", "口径", "口径金额",
            "综合提成率", "本单提成", "退款/坏账", "扣回"]
    data = [[r["row"], r["sales"], r["team"], r["period"] or r["period_raw"], r["cust"], r["contract"],
             r["amt"], r["paid"], r["margin"], BASIS_NAME.get(r.get("basis"), ""), r.get("base_amt", 0),
             r.get("eff", 0), round(r.get("comm", 0), 2), r["back"] or None, round(r.get("deduct", 0), 2)]
            for r in rows]
    write_table(ws, 1, head, data, [6, 10, 12, 9, 18, 14, 13, 13, 12, 8, 13, 10, 12, 11, 10],
                money_cols=(7, 8, 9, 11, 13, 14, 15), pct_cols=(12,), st=st)
    ws.freeze_panes = "C2"

    ws = wb.create_sheet("团队汇总")
    head = ["团队", "期间", "人数", "成员", "合同额", "回款额", "毛利", "口径金额合计", "个人提成合计", "扣回合计",
            "负责人", "分成比例", "负责人分成"]
    data = [[t["team"], t["period"], len(t["members"]), "、".join(t["members"]), t["amt"], t["paid"], t["margin"],
             t["B"], round(t["comm"], 2), round(t["deduct"], 2), t["leader"], t["ratio"], round(t["share"], 2)]
            for t in tsum.values()]
    write_table(ws, 1, head, data, [12, 9, 6, 30, 13, 13, 12, 14, 13, 11, 10, 9, 12],
                money_cols=(5, 6, 7, 8, 9, 10, 13), pct_cols=(12,), st=st)

    ws = wb.create_sheet("扣回明细")
    head = ["行号", "销售", "期间", "客户", "合同号", "退款额", "坏账额", "合计", "原提成率", "扣回金额"]
    data = [[r["row"], r["sales"], r["period"] or r["period_raw"], r["cust"], r["contract"], r["refund"],
             r["bad"], r["back"], r.get("eff", 0), round(r.get("deduct", 0), 2)] for r in rows if r["back"]]
    if not data:
        data = [["", "没有退款或坏账", "", "", "", None, None, None, None, None]]
    write_table(ws, 1, head, data, [6, 10, 9, 18, 14, 12, 12, 12, 10, 12],
                money_cols=(6, 7, 8, 10), pct_cols=(9,), st=st)

    ws = wb.create_sheet("提成规则")
    head = ["规则", "口径", "下限", "上限", "提成率", "原表行"]
    data = []
    for k, rs in rules.items():
        for t in rs["tiers"]:
            data.append([k, BASIS_NAME.get(rs["basis"], ""), t["lo"], "不封顶" if t["hi"] == INF else t["hi"],
                         t["rate"] if isinstance(t["rate"], float) else str(t["rate_raw"]), t["row"]])
    write_table(ws, 1, head, data, [14, 8, 13, 13, 9, 7], money_cols=(3, 4), pct_cols=(5,), st=st)

    if prob:
        ws = wb.create_sheet("数据问题")
        write_table(ws, 1, ["级别", "位置", "问题", "怎么改"], [list(p) for p in prob], [6, 26, 50, 50], st=st)
    wb.save(str(out))


def safe_sheet(name, used):
    s = re.sub(r"[\[\]:*?/\\]", "_", name)[:28] or "未命名"
    base, i = s, 2
    while s in used:
        s = f"{base[:26]}_{i}"
        i += 1
    used.add(s)
    return s


def slips_xlsx(out, persons, mode, cap):
    from openpyxl import Workbook
    st = _style()
    wb = Workbook()
    wb.remove(wb.active)
    by = OrderedDict()
    for p in persons.values():
        by.setdefault(p["name"], []).append(p)
    used = set()
    for name, ps in by.items():
        ws = wb.create_sheet(safe_sheet(name, used))
        ws.page_setup.orientation = "portrait"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_options.horizontalCentered = True
        ws.merge_cells("A1:F1")
        ws["A1"] = "个人提成单"
        ws["A1"].font = st["title"]
        ws["A1"].alignment = st["center"]
        pers = "、".join(p["period"] for p in ps)
        info = [("姓名", name, "团队", ps[0]["team"] or "—"), ("岗位", ps[0]["role"] or "—", "期间", pers),
                ("计提方式", "超额累进" if mode == "tiered" else "整档计提",
                 "单人封顶", money(cap) if cap is not None else "不封顶")]
        r = 3
        for a, b, c, d in info:
            for j, v in enumerate((a, b, c, d), 1):
                x = ws.cell(r, j if j <= 2 else j + 1, v)
                x.border = st["border"]
                if j in (1, 3):
                    x.font, x.fill = st["bold"], st["head"]
            ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
            r += 1
        r += 1
        r = write_table(ws, r, ["期间", "适用规则", "口径", "口径金额", "个人提成", "扣回"],
                        [[p["period"], p["rule"], BASIS_NAME.get(p["basis"], ""), p["B"], round(p["comm"], 2),
                          round(p["deduct"], 2)] for p in ps], money_cols=(4, 5, 6), st=st)
        r = write_table(ws, r + 1, ["期间", "团队分成", "封顶扣减", "应发提成", "", ""],
                        [[p["period"], round(p["share"], 2), round(p["capcut"], 2), round(p["pay"], 2), "", ""]
                         for p in ps], money_cols=(2, 3, 4), st=st)
        tot = sum(p["pay"] for p in ps)
        ws.cell(r, 1, "应发合计").font = st["bold"]
        c = ws.cell(r, 4, round(tot, 2))
        c.font, c.number_format = st["bold"], "#,##0.00"
        r += 2
        ws.cell(r, 1, "阶梯计算").font = st["bold"]
        r += 1
        for p in ps:
            if p["parts"]:
                rows = [[p["period"], wan(lo), "不封顶" if hi == INF else wan(hi), rt, seg, round(cc, 2)]
                        for lo, hi, rt, seg, cc in p["parts"]]
                r = write_table(ws, r, ["期间", "下限", "上限", "费率", "计提金额", "提成"], rows,
                                money_cols=(5, 6), pct_cols=(4,), st=st)
            if p["share"]:
                ws.cell(r, 1, f"{p['period']} 团队分成：{p['share_from']} 团队口径合计 × 分成比例 = {money(p['share'])}")
                r += 1
        r += 1
        ws.cell(r, 1, "业绩明细").font = st["bold"]
        r += 1
        od = [[x["period"] or x["period_raw"], x["cust"], x["contract"], x.get("base_amt", 0),
               round(x.get("comm", 0), 2), round(x.get("deduct", 0), 2)] for p in ps for x in p["rows"]]
        if od:
            r = write_table(ws, r, ["期间", "客户", "合同号", "口径金额", "本单提成", "扣回"], od,
                            money_cols=(4, 5, 6), st=st)
        r += 2
        ws.cell(r, 1, "本人确认：")
        ws.cell(r, 3, "部门负责人：")
        ws.cell(r, 5, "财务复核：")
        ws.cell(r + 1, 1, "日期：")
        ws.cell(r + 3, 1, DISCLAIM).font = st["grey"]
        for j, w in enumerate([11, 16, 16, 15, 14, 12], 1):
            ws.column_dimensions["ABCDEF"[j - 1]].width = w
    wb.save(str(out))
    return len(by)


# ---------- 命令 ----------

def cmd_calc(a):
    if a.cap is not None and a.cap < 0:
        raise hk.UserError("--cap 不能是负数")
    src, pcols, perf, rules, teams, prob = load(a)
    for k, rs in rules.items():
        if rs["basis"] not in pcols:
            raise hk.UserError(f"规则「{k}」按 {BASIS_NAME[rs['basis']]} 算，但业绩表里没有这一列；先跑 check")
    if a.no_leader:
        teams = {}
    persons, tsum, rows = compute(perf, rules, teams, a.mode, a.cap, a.period)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "提成核算.xlsx")
    x2 = hk.new_path(out_dir / "个人提成单.xlsx")
    calc_xlsx(x1, persons, tsum, rows, rules, a.mode, a.cap, src, prob)
    n = slips_xlsx(x2, persons, a.mode, a.cap)

    bad = [p for p in prob if p[0] == "✘"]
    skipped = sum(1 for r in perf if not r["sales"])
    print(f"业绩：{src['file']}「{src['psheet']}」 {len(perf)} 行" + (f"（{skipped} 行没写销售名，没算）" if skipped else ""))
    print("认出列：" + "、".join(PERF_NAME[k] for k in PERF_ORDER if k in pcols))
    print(f"规则：{src['rfile']}「{src['rsheet']}」 {len(rules)} 套（" +
          "；".join(f"{k}·{BASIS_NAME[v['basis']]}·{len(v['tiers'])} 档" for k, v in rules.items()) + "）")
    print("团队分成：" + (f"「{src['tsheet']}」{len(teams)} 个团队" if teams else ("已关闭（--no-leader）" if a.no_leader else "没有")))
    print(f"计提方式：{'超额累进' if a.mode == 'tiered' else '整档计提'}" + (f"；单人封顶 {money(a.cap)}" if a.cap is not None else ""))
    print()
    rows_p = [[p["name"], p["period"], p["rule"][:8], BASIS_NAME.get(p["basis"], "—"), money(p["B"]),
               pct(p["top"]), money(p["comm"]), money(p["deduct"]), money(p["share"]), money(p["capcut"]), money(p["pay"])]
              for p in persons.values()]
    print_table(["销售", "期间", "规则", "口径", "口径金额", "落档费率", "个人提成", "扣回", "团队分成", "封顶扣减", "应发"], rows_p)
    tot = sum(p["pay"] for p in persons.values())
    print(f"\n应发合计 {money(tot)}　（个人提成 {money(sum(p['comm'] for p in persons.values()))}，"
          f"扣回 {money(sum(p['deduct'] for p in persons.values()))}，"
          f"团队分成 {money(sum(p['share'] for p in persons.values()))}，"
          f"封顶扣减 {money(sum(p['capcut'] for p in persons.values()))}）")
    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条" + ("（先跑 check 看怎么改，结果先别发）" if bad else ""))
    print("\n已生成：")
    print(f"  {x1}\n    个人汇总、逐单明细、团队汇总、扣回明细、提成规则" + ("、数据问题" if prob else ""))
    print(f"  {x2}\n    {n} 人，每人一张表，可直接打印签字")
    return 0


def cmd_check(a):
    src, pcols, perf, rules, teams, prob = load(a)
    print(f"提成数据检查：业绩 {src['file']}「{src['psheet']}」{len(perf)} 行；规则「{src['rsheet']}」{len(rules)} 套；"
          + (f"团队分成「{src['tsheet']}」{len(teams)} 个团队" if teams else "没有团队分成表"))
    print("认出列：" + "、".join(PERF_NAME[k] for k in PERF_ORDER if k in pcols))
    for k in ("sales", "period"):
        if k not in pcols:
            print(f"  ✘ 缺列：{PERF_NAME[k]}")
    print()
    for tag, head in (("✘", "必须改：不改提成会算错"), ("⚠", "留意：数对不上，核对一下"), ("·", "看情况")):
        items = [p for p in prob if p[0] == tag]
        print(f"{tag} {head}（{len(items)}）")
        for i, (_, w, what, fix) in enumerate(items, 1):
            print(f"  {i}. {w}　{what}")
            print(f"     怎么改：{fix}")
        print()
    nb = sum(1 for p in prob if p[0] == "✘")
    print(f"合计 ✘ {nb} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条，· {sum(1 for p in prob if p[0] == '·')} 条")
    print("先把 ✘ 改掉再跑 calc；提成单发出去之前数据要干净。" if nb else "✘ 没有，可以跑 calc。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    st = _style()
    out = Path(a.out).expanduser() if a.out else Path.cwd() / "销售业绩.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "销售业绩.xlsx"
    out = hk.new_path(out)
    P = "2026-10"
    perf = [
        # 销售, 团队, 岗位, 客户, 合同号, 合同额, 回款额, 毛利, 期间, 退款/坏账
        ("张伟", "华东一组", "销售", "宏达机电", "HT-2610-001", 180000, 150000, 54000, P, 20000),
        ("张伟", "华东一组", "销售", "远航物流", "HT-2610-002", 120000, 120000, 30000, P, None),
        ("张伟", "华东一组", "销售", "金桥建材", "HT-2610-003", 100000, 80000, 26000, P, None),
        ("李娜", "华东一组", "销售主管", "恒信电子", "HT-2610-004", 90000, 60000, 21000, P, None),
        ("李娜", "华东一组", "销售主管", "瑞丰食品", "HT-2610-005", 40000, 40000, 9000, P, None),
        ("王强", "华东一组", "销售", "博远科技", "HT-2610-006", 260000, 210000, 63000, P, 10000),
        ("王强", "华东一组", "销售", "安泰医疗", "HT-2610-007", 60000, 75000, 15000, P, None),   # 回款>合同
        ("刘洋", "华东二组", "销售", "鼎盛家居", "HT-2610-008", 50000, 50000, 12000, P, None),
        ("刘洋", "华东二组", "销售", "嘉禾农业", "HT-2610-009", 30000, 20000, 7000, P, None),
        ("刘洋", "华东二组", "销售", "嘉禾农业", "HT-2610-009", 30000, 20000, 7000, P, None),   # 合同号重复
        ("陈静", "华东二组", "销售", "华美印务", "HT-2610-010", 150000, 150000, 41000, P, None),
        ("陈静", "华东二组", "销售", "天成钢构", "HT-2610-011", 220000, 120000, 50000, "十月", None),  # 期间认不出
        ("", "华东二组", "销售", "星辰传媒", "HT-2610-012", 35000, 35000, 9000, P, None),       # 销售名空
        ("赵磊", "大客户部", "大客户经理", "中联集团", "DK-2610-001", 680000, 300000, 170000, P, None),
        ("赵磊", "大客户部", "大客户经理", "国泰能源", "DK-2610-002", 420000, 200000, 98000, P, 30000),
        ("孙悦", "大客户部", "大客户经理", "长江水务", "DK-2610-003", 160000, 160000, 42000, P, None),
        ("周婷", "渠道部", "渠道经理", "华南代理", "QD-2610-001", 300000, 260000, 52000, P, None),
        ("周婷", "渠道部", "渠道经理", "西南代理", "QD-2610-002", 120000, 100000, 21000, P, None),
        ("吴昊", "渠道部", "渠道经理", "华北代理", "QD-2610-003", 90000, 90000, 18000, P, 5000),
        ("张伟", "华东一组", "销售", "宏达机电", "HT-2609-021", 80000, 60000, 20000, "2026-09", None),
        ("李娜", "华东一组", "销售主管", "恒信电子", "HT-2609-022", 50000, 50000, 12000, "2026-09", None),
        ("王强", "华东一组", "销售", "博远科技", "HT-2609-023", 70000, 70000, 18000, "2026-09", None),
    ]
    rules = [
        ("全部", "回款额", 0, 100000, "2%"),
        ("全部", "回款额", 100000, 300000, "3%"),
        ("全部", "回款额", 300000, None, "5%"),
        ("大客户部", "合同额", 0, 200000, "1.5%"),
        ("大客户部", "合同额", 150000, 500000, "2.5%"),   # 和上一档重叠
        ("大客户部", "合同额", 500000, None, "4%"),
        ("渠道部", "毛利", 0, 50000, "8%"),
        ("渠道部", "毛利", 60000, None, "12%"),           # 50000–60000 断档
    ]
    teams = [("华东一组", "李娜", "0.5%"), ("华东二组", "陈静", "0.5%"), ("大客户部", "赵磊", "0.3%")]

    wb = Workbook()
    ws = wb.active
    ws.title = "业绩"
    ws["A1"] = "示例业绩表（人名、客户、合同号都是编的，只用来试 check / calc）"
    ws["A1"].font = st["bold"]
    write_table(ws, 2, ["销售", "团队", "岗位", "客户", "合同号", "合同额（元）", "回款额（元）", "毛利（元）",
                        "期间", "退款/坏账额"], [list(r) for r in perf],
                [8, 10, 11, 12, 14, 13, 13, 12, 9, 12], money_cols=(6, 7, 8, 10), st=st)
    ws.freeze_panes = "B3"
    ws = wb.create_sheet("提成规则")
    write_table(ws, 1, ["适用团队/岗位", "口径", "阶梯下限", "阶梯上限", "提成率"],
                [list(r) for r in rules], [14, 9, 12, 12, 9], money_cols=(3, 4), st=st)
    ws.cell(len(rules) + 3, 1, "适用写「全部」是默认规则；写团队名或岗位名就只管这个团队/岗位。上限留空表示不封顶。")
    ws = wb.create_sheet("团队分成")
    write_table(ws, 1, ["团队", "负责人", "分成比例"], [list(r) for r in teams], [12, 10, 10], st=st)
    wb.save(str(out))

    print(f"已存：{out}（三张表：业绩、提成规则、团队分成）")
    print(f"{len(perf)} 行业绩（2026-10 为主，带几行 2026-09），故意留了 6 处问题，用来试 check：")
    print("  1. 规则「大客户部」：0–20万 和 15万–50万 两档重叠")
    print("  2. 规则「渠道部」：5万–6万 之间断档，没有费率")
    print("  3. 第 9 行 HT-2610-007：回款 75,000 大于合同额 60,000")
    print("  4. 第 12 行 HT-2610-009：同一期间合同号重复")
    print("  5. 第 14 行 HT-2610-011：期间写成「十月」，认不出")
    print("  6. 第 15 行 HT-2610-012：销售名为空")
    print("  手算对照：张伟 2026-10 回款 15万+12万+8万=35万，默认规则（回款口径 0–10万 2%、10–30万 3%、30万以上 5%）"
          "超额累进 10500、整档（--mode full）17500；他有 2 万退款，按原提成率扣回。")
    print("\n接着跑：check 销售业绩.xlsx　和　calc 销售业绩.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读业绩表、能写提成核算和个人提成单")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="scm.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("calc", help="算提成：出提成核算 Excel 和个人提成单")
    c.add_argument("file", help="业绩表（提成规则、团队分成可以放在同一个 Excel 的别的表里）")
    c.add_argument("--rules", help="提成规则在另一个文件里时指定它")
    c.add_argument("--sheet", help="业绩在哪张表")
    c.add_argument("--mode", choices=["tiered", "full"], default="tiered",
                   help="tiered 超额累进（默认）/ full 整档按落档费率")
    c.add_argument("--cap", type=float, help="单人单期应发封顶金额（元）")
    c.add_argument("--period", help="只算某一期，如 2026-10")
    c.add_argument("--no-leader", action="store_true", help="不算团队负责人分成")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查规则和业绩：阶梯重叠断档、费率、回款大于合同、销售名空、期间、合同号重复")
    c.add_argument("file")
    c.add_argument("--rules")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="造一份示例业绩表（含规则和团队分成），故意留 6 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"calc": cmd_calc, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
