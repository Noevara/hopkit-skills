"""费用分摊：读费用表（期间、费用类目、金额、分摊口径）和基数表（单位、面积、人数、用量、工时、自定义比例），
按面积 / 人数 / 用量 / 工时 / 平均 / 自定义比例分摊，支持一类费用多口径组合（面积:70,人数:30），
保留到分，尾差放到基数最大的单位（或最后一个、或不处理）。出费用分摊 Excel（矩阵、明细、按单位汇总、核对表）
和每个单位一张的分摊通知单。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("分摊只按表里的金额和基数算：口径怎么定、基数怎么取，以单位内部的费用分摊办法或物业合同为准；"
            "通知单发出前请核对基数（面积、人数、表读数）。")

CENT = Decimal("0.01")

FEE_ALIASES = {
    "period": ("期间", "月份", "会计期间", "所属期间", "账期", "期别", "年月"),
    "cat": ("费用类目", "类目", "费用名称", "费用项目", "项目", "费用类别", "科目", "费用"),
    "amount": ("金额", "费用金额", "总金额", "应分摊金额", "待分摊金额", "发生额", "合计金额"),
    "basis": ("分摊口径", "口径", "分摊方式", "分摊依据", "分摊标准", "分摊基数"),
    "note": ("备注", "说明"),
}
FEE_ORDER = ["period", "basis", "amount", "cat", "note"]
FEE_NAME = {"period": "期间", "cat": "费用类目", "amount": "金额", "basis": "分摊口径", "note": "备注"}

BASES = ("面积", "人数", "用量", "工时", "平均", "比例")
BASE_ALIASES = {
    "面积": ("面积", "建筑面积", "使用面积", "占地面积", "办公面积", "面积㎡", "面积m2", "平米", "平方米", "㎡"),
    "人数": ("人数", "人头", "员工数", "在职人数", "编制人数", "人员数", "人口", "居住人数", "人"),
    "用量": ("用量", "使用量", "耗用量", "读数", "度数", "表数", "消耗量"),
    "工时": ("工时", "机时", "人工工时", "工时数", "小时数", "机器工时"),
    "平均": ("平均", "平均分摊", "均摊", "平摊", "等额", "按户", "按户均摊", "户数"),
    "比例": ("自定义比例", "自定义", "比例", "约定比例", "分摊比例", "固定比例", "权重"),
}
UNIT_ALIASES = ("单位", "部门", "住户", "户号", "房号", "门牌", "成本中心", "车间", "分公司", "门店", "租户", "单位名称",
                "部门名称", "业主", "房间")

# 类目没写口径、也没给 --default 时按名字猜
CAT_RULES = [
    (("电", "水", "燃气", "天然气", "蒸汽", "空调"), "用量"),
    (("物业", "租金", "房租", "取暖", "暖气", "保洁", "清洁", "绿化", "安保", "保安", "房产税", "土地"), "面积"),
    (("餐", "食堂", "福利", "团建", "体检", "工会", "培训", "班车", "饮用水", "办公用品"), "人数"),
    (("维修", "折旧", "设备", "机器", "模具", "动力"), "工时"),
    (("网络", "宽带", "电话", "软件", "审计", "咨询", "年费"), "平均"),
]


# ---------- 读表 ----------

def norm(h):
    s = unicodedata.normalize("NFKC", str(h or "")).strip().lower()
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"[（(]([^）)]*)[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases, order):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i not in used and h and h in aliases[role]:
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
        if role not in found and i not in used:
            found[role] = i
            used.add(i)
    return found


def base_kind(h):
    """基数表的一列是哪种基数；用量列可能带类目前缀（电用量、水用量），返回 (类型, 前缀)"""
    n = norm(h)
    if not n:
        return None
    for k in ("用量", "工时", "面积", "人数", "比例"):
        for a in sorted(BASE_ALIASES[k], key=len, reverse=True):
            if n == a:
                return (k, "")
    for k in ("用量", "工时", "比例"):
        for a in sorted(BASE_ALIASES[k], key=len, reverse=True):
            if len(a) >= 2 and n.endswith(a):
                pre = n[: -len(a)]
                if k == "比例" and pre in ("自定义", "约定", "分摊", "固定"):
                    pre = ""
                return (k, pre)
    for k in ("面积", "人数"):
        for a in sorted(BASE_ALIASES[k], key=len, reverse=True):
            if len(a) >= 2 and a in n:
                return (k, "")
    return None


def scan_base_header(r):
    unit = None
    cols = []
    for i, h in enumerate(r):
        n = norm(h)
        if not n:
            continue
        if unit is None and (n in UNIT_ALIASES or any(n.startswith(a) for a in UNIT_ALIASES if len(a) >= 2)):
            if base_kind(h) is None:
                unit = i
                continue
        k = base_kind(h)
        if k:
            cols.append((i, k[0], k[1], str(h).strip()))
    return unit, cols


def open_book(f):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        import csv
        import io
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [("CSV", [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except ImportError:
        raise hk.UserError("没装 openpyxl：运行 pip install -r requirements.txt")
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


def txt(v):
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    if hasattr(v, "strftime"):
        return v.strftime("%Y-%m")
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = unicodedata.normalize("NFKC", str(v)).strip()
    s = s.replace(",", "").replace("¥", "").replace("元", "").replace(" ", "").replace("%", "")
    if not s or s in ("-", "—", "/", "无", "N/A", "--"):
        return None
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)", s)
    return float(m.group(1)) if m else None


def D(x):
    return Decimal(str(x))


def cents(x):
    return x.quantize(CENT, rounding=ROUND_HALF_UP)


def money(x):
    return "—" if x is None else f"{float(x):,.2f}"


def fnum(x):
    if x is None:
        return ""
    return f"{x:g}"


def find_fee_table(sheets):
    best = (-1, None, None, None, None)
    for name, rows in sheets:
        for i, r in enumerate(rows[:15]):
            cols = detect_columns(r, FEE_ALIASES, FEE_ORDER)
            sc = 4 * ("cat" in cols) + 4 * ("amount" in cols) + 2 * ("basis" in cols) + ("period" in cols)
            if sc > best[0]:
                best = (sc, name, rows, i, cols)
    return best


def find_base_table(sheets, skip=None):
    best = (-1, None, None, None, None, None)
    for name, rows in sheets:
        if name == skip:
            continue
        for i, r in enumerate(rows[:15]):
            unit, cols = scan_base_header(r)
            sc = (4 if unit is not None else 0) + 2 * len(cols)
            if sc > best[0]:
                best = (sc, name, rows, i, unit, cols)
    return best


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f)
    sc, fname, frows, fhr, fcols = find_fee_table(sheets)
    if sc < 8:
        raise hk.UserError("没找到费用表：要有 费用类目、金额 两列（口径、期间可选），表头放在前几行")
    if getattr(a, "base", None):
        bf = hk.need_file(a.base, ".xlsx", ".xlsm", ".csv")
        bsheets = [(f"{bf.name}/{n}", r) for n, r in open_book(bf)]
        bsc, bname, brows, bhr, bunit, bcols = find_base_table(bsheets)
    else:
        bsc, bname, brows, bhr, bunit, bcols = find_base_table(sheets, skip=fname)
    if bsc < 6 or bunit is None:
        raise hk.UserError("没找到基数表：同一个 Excel 里加一张表（单位/部门/住户、面积、人数、用量、工时、自定义比例），"
                           "或者用 --base 指定基数表文件")
    fees = []
    for i, r in enumerate(frows[fhr + 1:], start=fhr + 2):
        def g(role):
            j = fcols.get(role)
            return r[j] if j is not None and j < len(r) else None
        if not any(txt(x) for x in r):
            continue
        cat = txt(g("cat"))
        if not cat or cat in ("合计", "总计", "小计"):
            continue
        raw = g("amount")
        fees.append({"row": i, "period": txt(g("period")), "cat": cat, "amount_raw": raw, "amount": to_num(raw),
                     "basis_raw": txt(g("basis")), "note": txt(g("note"))})
    units = []
    for i, r in enumerate(brows[bhr + 1:], start=bhr + 2):
        name = txt(r[bunit]) if bunit < len(r) else ""
        if not name or name in ("合计", "总计", "小计"):
            continue
        vals = {}
        raws = {}
        for j, k, pre, h in bcols:
            v = r[j] if j < len(r) else None
            vals[(k, pre)] = to_num(v)
            raws[(k, pre)] = v
        units.append({"row": i, "name": name, "vals": vals, "raws": raws})
    if not fees:
        raise hk.UserError(f"费用表「{fname}」里没有数据行")
    if not units:
        raise hk.UserError(f"基数表「{bname}」里没有单位")
    return {"file": f, "fname": fname, "bname": bname, "fcols": fcols, "bcols": bcols, "fees": fees, "units": units}


# ---------- 口径 ----------

def basis_word(s):
    n = norm(s).replace("按", "").replace("分摊", "") or norm(s)
    for k in BASES:
        if n == k or n in BASE_ALIASES[k]:
            return k
    for k in BASES:
        if any(len(a) >= 2 and a in n for a in BASE_ALIASES[k]) or k in n:
            return k
    return None


def parse_basis(s):
    """返回 [(口径, 权重%)]；认不出返回 (None, 原因)"""
    t = unicodedata.normalize("NFKC", s or "").strip()
    if not t:
        return None, "空"
    parts = [p for p in re.split(r"[,，;；、+/]+|\s+", t) if p]
    if len(parts) == 1 and not re.search(r"[:=]|\d", parts[0]):
        k = basis_word(parts[0])
        return ([(k, 100.0)], "") if k else (None, f"「{t}」认不出")
    out = []
    for p in parts:
        m = re.fullmatch(r"(.+?)[:=]?(\d+(?:\.\d+)?)%?", p)
        if not m:
            return None, f"「{p}」要写成 口径:比例，比如 面积:70"
        k = basis_word(m.group(1))
        if not k:
            return None, f"「{m.group(1)}」认不出"
        out.append((k, float(m.group(2))))
    return out, ""


def rule_for(cat, rules, default):
    for c, b in rules:
        if c == cat or c in cat:
            return b, f"--rule {c}={b}"
    if default:
        return default, "--default"
    for words, b in CAT_RULES:
        if any(w in cat for w in words):
            return b, "按类目名推断"
    return None, ""


def usage_key(cat, bcols, kind):
    """用量/工时/比例：先找带类目前缀的列（电费 → 电用量），找不到用不带前缀的列"""
    pres = [pre for _, k, pre, _ in bcols if k == kind and pre]
    c = norm(cat)
    best = None
    for pre in pres:
        p2 = pre.rstrip("费")
        if pre and (pre in c or (p2 and p2 in c)):
            if best is None or len(pre) > len(best):
                best = pre
    if best is not None:
        return (kind, best)
    if any(k == kind and not pre for _, k, pre, _ in bcols):
        return (kind, "")
    return None


def col_label(t, key_):
    for _, k, pre, h in t["bcols"]:
        if (k, pre) == key_:
            return h
    return key_[1] + key_[0]


def parse_excludes(items):
    out = []
    for s in items or []:
        s = unicodedata.normalize("NFKC", s)
        if ":" in s:
            cat, us = s.split(":", 1)
        else:
            cat, us = "", s
        for u in re.split(r"[,，、;；]+", us):
            if u.strip():
                out.append((cat.strip(), u.strip()))
    return out


def parse_rules(items):
    out = []
    for s in items or []:
        s = unicodedata.normalize("NFKC", s)
        if "=" not in s:
            raise hk.UserError(f"--rule 写的是「{s}」：要写成 类目=口径，比如 物业费=面积:70,人数:30")
        c, b = s.split("=", 1)
        out.append((c.strip(), b.strip()))
    return out


# ---------- 计算 ----------

def plan_fee(fee, t, rules, default):
    """确定一笔费用的口径和每个单位的权重；问题放到 fee['err'] / fee['warn']"""
    fee["err"], fee["warn"] = [], []
    src = "表里写的"
    raw = fee["basis_raw"]
    if not raw:
        raw, src = rule_for(fee["cat"], rules, default)
        if not raw:
            fee["err"].append(("口径认不出", "口径空着，类目名也猜不出", "在口径列写上 面积/人数/用量/工时/平均/自定义比例，或者加 --default"))
            return
    fee["basis_src"] = src
    parts, why = parse_basis(raw)
    fee["basis"] = raw
    if parts is None:
        fee["err"].append(("口径认不出", f"口径{why}",
                           "口径只认：面积、人数、用量、工时、平均、自定义比例；组合写成 面积:70,人数:30"))
        return
    tot = sum(w for _, w in parts)
    if len(parts) > 1 and abs(tot - 100) > 1e-6:
        fee["err"].append(("组合比例合计不是 100", f"「{raw}」各口径比例合计 {fnum(tot)}",
                           "改到合计 100，比如 面积:70,人数:30"))
        return
    if len(parts) == 1:
        parts = [(parts[0][0], 100.0)]
    comps = []
    for k, w in parts:
        if k == "平均":
            comps.append({"kind": k, "w": w, "key": None, "label": "平均"})
            continue
        if k in ("用量", "工时", "比例"):
            key_ = usage_key(fee["cat"], t["bcols"], k)
        else:
            key_ = (k, "") if any(kk == k and not pre for _, kk, pre, _ in t["bcols"]) else None
        if key_ is None:
            fee["err"].append(("基数表缺列", f"按「{k}」分摊，但基数表里没有{k}列",
                               f"基数表加一列「{k}」" + ("（按类目分列可写 电用量、水用量）" if k == "用量" else "")))
            return
        comps.append({"kind": k, "w": w, "key": key_, "label": col_label(t, key_)})
    fee["comps"] = comps


def allocate(fee, t, excludes, tail):
    comps = fee["comps"]
    ex = {u for c, u in excludes if not c or c == fee["cat"] or c in fee["cat"]}
    units = []
    seen = set()
    for u in t["units"]:
        if u["name"] in seen:
            continue
        seen.add(u["name"])
        units.append(u)
    part = [u for u in units if u["name"] not in ex]
    weight = {u["name"]: Decimal(0) for u in part}
    comp_info = []
    for c in comps:
        share = D(c["w"]) / 100
        if c["kind"] == "平均":
            vals = {u["name"]: Decimal(1) for u in part}
        else:
            vals = {}
            for u in part:
                v = u["vals"].get(c["key"])
                if v is not None and v < 0:
                    fee["warn"].append(f"{u['name']} 的{c['label']}是 {fnum(v)}，负数按 0 算")
                    v = 0
                vals[u["name"]] = D(v or 0)
        total = sum(vals.values())
        comp_info.append({**c, "vals": vals, "total": total})
        if total == 0:
            fee["err"].append(("基数合计为 0", f"按「{c['label']}」分摊，参与单位的基数合计是 0",
                               "填上基数，或者换个口径；全是 0 没法分"))
            continue
        for n, v in vals.items():
            weight[n] += share * v / total
    if fee["err"]:
        return
    amt = D(fee["amount"])
    lines = []
    for u in part:
        w = weight[u["name"]]
        if w == 0:
            continue
        raw = amt * w
        lines.append({"unit": u["name"], "w": w, "raw": raw, "share": cents(raw), "adj": Decimal(0)})
    if not lines:
        fee["err"].append(("基数合计为 0", "没有基数大于 0 的单位参与", "检查 --exclude 是不是把单位都排掉了"))
        return
    diff = cents(amt) - sum(x["share"] for x in lines)
    fee["tail_unit"] = ""
    if diff != 0 and tail != "none":
        tgt = lines[-1] if tail == "last" else max(lines, key=lambda x: (x["w"], -lines.index(x)))
        tgt["share"] += diff
        tgt["adj"] = diff
        fee["tail_unit"] = tgt["unit"]
    fee["diff"] = diff
    fee["lines"] = lines
    fee["comp_info"] = comp_info
    fee["excluded"] = sorted(ex & {u["name"] for u in units})
    fee["zero"] = [u["name"] for u in part if weight[u["name"]] == 0]


def run_share(t, a):
    rules = parse_rules(getattr(a, "rule", None))
    default = getattr(a, "default", None)
    if default:
        parts, why = parse_basis(default)
        if parts is None:
            raise hk.UserError(f"--default {why}；可写 面积、人数、用量、工时、平均、自定义比例")
    excludes = parse_excludes(getattr(a, "exclude", None))
    for f in t["fees"]:
        plan_fee(f, t, rules, default)
        if f["amount"] is None:
            f["err"].append(("费用金额为空", f"金额「{txt(f['amount_raw']) or '空'}」不是数字", "补上金额（只写数字）"))
        if not f["err"]:
            allocate(f, t, excludes, getattr(a, "tail", "largest"))
    return excludes


def validate(t, excludes):
    prob = []
    names = {}
    for u in t["units"]:
        names.setdefault(u["name"], []).append(u["row"])
    for n, rows in names.items():
        if len(rows) > 1:
            prob.append(("✘", f"基数表第 {'、'.join(map(str, rows))} 行", f"单位「{n}」重复",
                         "一个单位一行：重复的只按第一行算，合并或改名后再跑"))
    for u in t["units"]:
        for key_, v in u["vals"].items():
            lab = col_label(t, key_)
            raw = u["raws"].get(key_)
            if v is not None and v < 0:
                prob.append(("✘", f"基数表第 {u['row']} 行 {u['name']}", f"{lab}是 {fnum(v)}，基数为负",
                             "基数不能是负数（表读数倒了？面积写错？），分摊时按 0 算"))
            elif v is None and txt(raw):
                prob.append(("✘", f"基数表第 {u['row']} 行 {u['name']}", f"{lab}写的是「{txt(raw)}」，不是数字",
                             "只写数字，单位放表头里"))
    for f in t["fees"]:
        w = f"费用表第 {f['row']} 行 {f['period'] + ' ' if f['period'] else ''}{f['cat']}"
        for kind, what, fix in f["err"]:
            prob.append(("✘", w, f"{kind}：{what}", fix))
        if f["amount"] is not None and f["amount"] < 0:
            prob.append(("⚠", w, f"金额是 {money(f['amount'])}，是负数", "冲红 / 退款可以是负数；否则核对金额"))
        if f.get("basis_src") and f["basis_src"] != "表里写的":
            prob.append(("·", w, f"口径没写，{f['basis_src']}用「{f['basis']}」", "确认对不对；不对就在口径列写明"))
        for x in dict.fromkeys(f["warn"]):
            prob.append(("⚠", w, x, "改成 0 或正数"))
        if f.get("zero"):
            prob.append(("·", w, f"{'、'.join(f['zero'])} 的基数是 0，不参与这笔分摊", "确认是真没有发生，还是忘了填"))
    unit_names = set(names)
    for c, u in excludes:
        if u not in unit_names:
            prob.append(("⚠", "--exclude", f"单位「{u}」在基数表里找不到", "检查写法，和基数表的单位名完全一致"))
    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: order[p[0]])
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
    print("  " + "  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  " + "  ".join("-" * w for w in widths))
    for r in rows:
        print("  " + "  ".join(pad(v, widths[i], right=bool(re.fullmatch(r"-?[\d,.]+", str(v))))
                               for i, v in enumerate(r)))


# ---------- Excel ----------

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="999999")
    return {"head": PatternFill("solid", fgColor="DCE6F1"), "red": PatternFill("solid", fgColor="FFC7CE"),
            "green": PatternFill("solid", fgColor="E2EFDA"), "bold": Font(bold=True), "title": Font(bold=True, size=14),
            "center": Alignment(horizontal="center", vertical="center", wrap_text=True),
            "border": Border(left=thin, right=thin, top=thin, bottom=thin)}


def fee_label(f, multi):
    return f"{f['period']} {f['cat']}".strip() if multi else f["cat"]


def ok_fees(t):
    return [f for f in t["fees"] if not f["err"] and f.get("lines")]


def unit_order(t):
    return list(dict.fromkeys(u["name"] for u in t["units"]))


def share_xlsx(out, t, tail):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter as L
    st = _styles()
    fees = ok_fees(t)
    multi = len({f["period"] for f in fees}) > 1
    units = unit_order(t)
    wb = Workbook()

    ws = wb.active
    ws.title = "分摊矩阵"
    ws.cell(1, 1, "单位").font = st["bold"]
    for j, f in enumerate(fees, 2):
        c = ws.cell(1, j, fee_label(f, multi))
        c.font, c.fill, c.alignment = st["bold"], st["head"], st["center"]
    tc = len(fees) + 2
    c = ws.cell(1, tc, "合计")
    c.font, c.fill = st["bold"], st["head"]
    ws.cell(1, 1).fill = st["head"]
    for i, n in enumerate(units, 2):
        ws.cell(i, 1, n)
        for j, f in enumerate(fees, 2):
            x = next((x for x in f["lines"] if x["unit"] == n), None)
            if x:
                c = ws.cell(i, j, float(x["share"]))
                c.number_format = "#,##0.00"
        c = ws.cell(i, tc, f"=SUM(B{i}:{L(tc - 1)}{i})" if fees else 0)
        c.number_format, c.font = "#,##0.00", st["bold"]
    sr = len(units) + 2
    ws.cell(sr, 1, "分摊合计").font = st["bold"]
    ws.cell(sr + 1, 1, "原金额").font = st["bold"]
    ws.cell(sr + 2, 1, "差额").font = st["bold"]
    for j, f in enumerate(fees, 2):
        c = ws.cell(sr, j, f"=SUM({L(j)}2:{L(j)}{sr - 1})")
        c.number_format = "#,##0.00"
        c = ws.cell(sr + 1, j, float(cents(D(f["amount"]))))
        c.number_format = "#,##0.00"
        c = ws.cell(sr + 2, j, f"=ROUND({L(j)}{sr}-{L(j)}{sr + 1},2)")
        c.number_format = "#,##0.00"
    for r_ in (sr, sr + 1):
        c = ws.cell(r_, tc, f"=SUM(B{r_}:{L(tc - 1)}{r_})")
        c.number_format, c.font = "#,##0.00", st["bold"]
    ws.column_dimensions["A"].width = 14
    for j in range(2, tc + 1):
        ws.column_dimensions[L(j)].width = 13
    ws.freeze_panes = "B2"

    ws2 = wb.create_sheet("明细")
    head = ["期间", "费用类目", "金额", "口径", "单位", "基数说明", "分摊比例", "计算值（未舍入）", "分摊额", "尾差调整", "公式说明"]
    for j, h in enumerate(head, 1):
        c = ws2.cell(1, j, h)
        c.font, c.fill, c.alignment = st["bold"], st["head"], st["center"]
    r = 2
    for f in fees:
        for x in f["lines"]:
            parts = []
            formula = []
            for ci in f["comp_info"]:
                v = ci["vals"].get(x["unit"], Decimal(0))
                pre = f"{fnum(ci['w'])}% × " if len(f["comp_info"]) > 1 else ""
                if ci["kind"] == "平均":
                    parts.append(f"平均 1/{fnum(float(ci['total']))}")
                    formula.append(f"{pre}1 ÷ {fnum(float(ci['total']))}")
                else:
                    parts.append(f"{ci['label']} {fnum(float(v))}/{fnum(float(ci['total']))}")
                    formula.append(f"{pre}{fnum(float(v))} ÷ {fnum(float(ci['total']))}")
            fm = f"{money(f['amount'])} × " + (" + ".join(formula) if len(formula) == 1
                                               else "（" + " + ".join(formula) + "）") + f" = {float(x['raw']):,.4f}"
            if x["adj"]:
                fm += f"，舍入到分后加尾差 {float(x['adj']):+.2f}"
            vals = [f["period"], f["cat"], f["amount"], f["basis"], x["unit"], "；".join(parts), float(x["w"]),
                    float(x["raw"]), float(x["share"]), float(x["adj"]) or None, fm]
            for j, v in enumerate(vals, 1):
                c = ws2.cell(r, j, v)
                if j in (3, 9, 10):
                    c.number_format = "#,##0.00"
                elif j == 7:
                    c.number_format = "0.0000%"
                elif j == 8:
                    c.number_format = "#,##0.0000"
            if x["adj"]:
                ws2.cell(r, 10).fill = st["green"]
            r += 1
    for j, w in enumerate([9, 12, 11, 18, 12, 30, 10, 14, 11, 9, 60], 1):
        ws2.column_dimensions[L(j)].width = w
    ws2.freeze_panes = "A2"
    ws2.cell(r + 1, 1, "分摊额 = 金额 × 单位基数 ÷ 基数合计（组合口径按比例加权）；保留两位小数（四舍五入），"
                       f"尾差 = 金额 − 已分摊合计，规则：{TAIL_NAME[tail]}。")

    ws3 = wb.create_sheet("按单位汇总")
    periods = list(dict.fromkeys(f["period"] for f in fees))
    head = ["单位"] + ([p or "（未写期间）" for p in periods] if multi else []) + ["分摊合计", "占比"]
    for j, h in enumerate(head, 1):
        c = ws3.cell(1, j, h)
        c.font, c.fill = st["bold"], st["head"]
    grand = sum((x["share"] for f in fees for x in f["lines"]), Decimal(0))
    for i, n in enumerate(units, 2):
        ws3.cell(i, 1, n)
        j = 2
        if multi:
            for p in periods:
                v = sum((x["share"] for f in fees if f["period"] == p for x in f["lines"] if x["unit"] == n), Decimal(0))
                ws3.cell(i, j, float(v)).number_format = "#,##0.00"
                j += 1
        v = sum((x["share"] for f in fees for x in f["lines"] if x["unit"] == n), Decimal(0))
        ws3.cell(i, j, float(v)).number_format = "#,##0.00"
        ws3.cell(i, j + 1, float(v / grand) if grand else 0).number_format = "0.00%"
    r = len(units) + 2
    ws3.cell(r, 1, "合计").font = st["bold"]
    for j in range(2, len(head)):
        c = ws3.cell(r, j, f"=SUM({L(j)}2:{L(j)}{r - 1})")
        c.number_format, c.font = "#,##0.00", st["bold"]
    for j in range(1, len(head) + 1):
        ws3.column_dimensions[L(j)].width = 14

    ws4 = wb.create_sheet("核对表")
    head = ["期间", "费用类目", "口径", "原金额", "分摊合计", "差额", "舍入尾差", "尾差落在", "参与单位", "排除单位", "结论"]
    for j, h in enumerate(head, 1):
        c = ws4.cell(1, j, h)
        c.font, c.fill = st["bold"], st["head"]
    r = 2
    for f in t["fees"]:
        if f["err"] or not f.get("lines"):
            vals = [f["period"], f["cat"], f.get("basis") or f["basis_raw"], f["amount"], None, None, None, "", "", "",
                    "未分摊：" + "；".join(k for k, _, _ in f["err"])]
        else:
            tot = sum(x["share"] for x in f["lines"])
            vals = [f["period"], f["cat"], f["basis"], f["amount"], float(tot), f"=ROUND(E{r}-D{r},2)",
                    float(f["diff"]) or None, f["tail_unit"], len(f["lines"]), "、".join(f["excluded"]),
                    "相符" if tot == cents(D(f["amount"])) else "差 " + money(tot - cents(D(f["amount"]))) + "（--tail none）"]
        for j, v in enumerate(vals, 1):
            c = ws4.cell(r, j, v)
            if j in (4, 5, 6, 7):
                c.number_format = "#,##0.00"
        ws4.cell(r, 11).fill = st["green"] if vals[-1] == "相符" else st["red"]
        r += 1
    for j, w in enumerate([9, 12, 18, 12, 12, 9, 9, 10, 9, 16, 30], 1):
        ws4.column_dimensions[L(j)].width = w
    ws4.cell(r + 1, 1, DISCLAIM)
    wb.save(str(out))


def notice_xlsx(out, t, title):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter as L
    st = _styles()
    fees = ok_fees(t)
    wb = Workbook()
    wb.remove(wb.active)
    used = set()
    for n in unit_order(t):
        items = [(f, x) for f in fees for x in f["lines"] if x["unit"] == n]
        if not items:
            continue
        sn = re.sub(r"[\\/*?:\[\]]", "", n)[:28] or "单位"
        base, k = sn, 2
        while sn in used:
            sn = f"{base}{k}"
            k += 1
        used.add(sn)
        s = wb.create_sheet(sn)
        s.page_setup.paperSize = s.PAPERSIZE_A4
        s.page_setup.fitToWidth = 1
        s.page_setup.fitToHeight = 0
        s.sheet_properties.pageSetUpPr.fitToPage = True
        s.merge_cells("A1:G1")
        s["A1"] = title
        s["A1"].font, s["A1"].alignment = st["title"], st["center"]
        periods = "、".join(dict.fromkeys(f["period"] for f, _ in items if f["period"]))
        s["A2"] = f"单位：{n}"
        s["E2"] = f"期间：{periods}"
        head = ["期间", "费用类目", "费用总额", "分摊口径", "本单位基数", "分摊比例", "本单位分摊"]
        for j, h in enumerate(head, 1):
            c = s.cell(4, j, h)
            c.font, c.fill, c.alignment, c.border = st["bold"], st["head"], st["center"], st["border"]
        r = 5
        for f, x in items:
            basev = "；".join(("平均" if ci["kind"] == "平均" else
                               f"{ci['label']} {fnum(float(ci['vals'].get(n, 0)))}/{fnum(float(ci['total']))}")
                              for ci in f["comp_info"])
            vals = [f["period"], f["cat"], f["amount"], f["basis"], basev, float(x["w"]), float(x["share"])]
            for j, v in enumerate(vals, 1):
                c = s.cell(r, j, v)
                c.border = st["border"]
                if j in (3, 7):
                    c.number_format = "#,##0.00"
                elif j == 6:
                    c.number_format = "0.00%"
            r += 1
        s.cell(r, 6, "合计").font = st["bold"]
        c = s.cell(r, 7, f"=SUM(G5:G{r - 1})")
        c.number_format, c.font, c.border = "#,##0.00", st["bold"], st["border"]
        r += 2
        s.cell(r, 1, "说明：分摊额 = 费用总额 × 本单位基数 ÷ 基数合计，保留到分，尾差按规则落在一个单位。")
        s.cell(r + 1, 1, "对基数有异议的，请在收到通知后 5 个工作日内提出。")
        s.cell(r + 4, 1, "经办：")
        s.cell(r + 4, 4, "单位确认：")
        s.cell(r + 4, 6, "日期：")
        for j, w in enumerate([10, 14, 12, 18, 26, 10, 13], 1):
            s.column_dimensions[L(j)].width = w
    if not wb.sheetnames:
        wb.create_sheet("空")
    wb.save(str(out))


TAIL_NAME = {"largest": "放到基数（分摊比例）最大的单位", "last": "放到最后一个参与单位", "none": "不处理（分摊合计可能差几分）"}


# ---------- 命令 ----------

def _head(t):
    print(f"读到：费用表「{t['fname']}」{len(t['fees'])} 笔，基数表「{t['bname']}」{len(t['units'])} 个单位")
    print("费用表认出：" + "、".join(FEE_NAME[r] for r in ("period", "cat", "amount", "basis", "note") if r in t["fcols"]))
    print("基数表认出：" + "、".join(h for _, _, _, h in t["bcols"]))


def cmd_share(a):
    t = load(a)
    _head(t)
    run_share(t, a)
    fees = ok_fees(t)
    bad = [f for f in t["fees"] if f["err"]]
    if not fees:
        raise hk.UserError("一笔都没分出来：先跑 check 看问题")
    out_dir = Path(a.out_dir or ".")
    x1 = hk.new_path(out_dir / "费用分摊.xlsx")
    share_xlsx(x1, t, a.tail)
    x2 = hk.new_path(out_dir / "分摊通知单.xlsx")
    notice_xlsx(x2, t, a.title)
    print(f"\n尾差规则：{TAIL_NAME[a.tail]}")
    print("\n一、每笔费用")
    rows = []
    for f in t["fees"]:
        if f["err"]:
            rows.append([f["period"], f["cat"], money(f["amount"]), f.get("basis") or f["basis_raw"] or "—", "—", "—",
                         "未分：" + f["err"][0][0]])
        else:
            tot = sum(x["share"] for x in f["lines"])
            rows.append([f["period"], f["cat"], money(f["amount"]), f["basis"], money(tot),
                         f"{float(f['diff']):+.2f}" if f["diff"] else "0", f["tail_unit"] or ""])
    print_table(["期间", "类目", "金额", "口径", "分摊合计", "尾差", "尾差落在/备注"], rows)
    print("\n二、按单位汇总")
    rows = []
    for n in unit_order(t):
        v = sum((x["share"] for f in fees for x in f["lines"] if x["unit"] == n), Decimal(0))
        rows.append([n, money(v)])
    print_table(["单位", "分摊合计"], rows)
    if bad:
        print(f"\n⚠ {len(bad)} 笔没分出来（{'、'.join(f['cat'] for f in bad)}），跑 check 看怎么改")
    print(f"\n已生成：\n  {x1}\n    4 张表：分摊矩阵、明细（带公式说明）、按单位汇总、核对表")
    print(f"  {x2}\n    每个单位一张通知单，A4 可直接打印")
    return 0


def cmd_check(a):
    t = load(a)
    _head(t)
    a.tail = "largest"
    ex = run_share(t, a)
    if "amount" not in t["fcols"]:
        print("  ✘ 费用表缺列：金额")
    if "basis" not in t["fcols"]:
        print("  ⚠ 费用表没有「分摊口径」列：全部按 --default 或类目名推断")
    prob = validate(t, ex)
    print()
    for lv, head in (("✘", "必须改：不改的话这笔费用分不出来，或者分错"), ("⚠", "留意"), ("·", "看情况")):
        xs = [p for p in prob if p[0] == lv]
        print(f"{lv} {head}（{len(xs)}）")
        for i, (_, w, what, fix) in enumerate(xs, 1):
            print(f"  {i}. {w}　{what}")
            print(f"     怎么改：{fix}")
        print()
    nb = sum(1 for p in prob if p[0] == "✘")
    print(f"合计：✘ {nb} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条，· {sum(1 for p in prob if p[0] == '·')} 条")
    print("先把 ✘ 改掉再跑 share。" if nb else "✘ 没有；可以跑 share 出分摊表和通知单。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    st = _styles()
    fees = [
        ("2026-11", "电费", 10000, "用量"),
        ("2026-11", "水费", 1860, "用量"),
        ("2026-11", "物业费", 9000, "面积:70,人数:30"),
        ("2026-11", "房租", 36000, "面积"),
        ("2026-11", "网络费", 100, "平均"),
        ("2026-11", "食堂补贴", 12600, "人数"),
        ("2026-11", "设备维修", 4800, "工时"),
        ("2026-11", "保洁费", 3000, ""),
        # 故意留的问题
        ("2026-11", "宣传费", 5000, "按产值"),              # 1. 口径认不出
        ("2026-11", "空调费", 6000, "面积:60,用量:30"),      # 2. 组合比例合计 90
        ("2026-11", "专项审计费", 8000, "自定义比例"),       # 3. 自定义比例全空，基数合计 0
        ("2026-11", "快递费", None, "平均"),                 # 5. 金额为空
    ]
    # 单位, 面积, 人数, 电用量, 水用量, 工时, 自定义比例
    base = [
        ("行政部", 120, 8, 1200, 30, 0, None),
        ("销售部", 200, 15, 1800, 45, 0, None),
        ("研发部", 300, 25, 3500, 60, 120, None),
        ("生产部", 600, 40, 9000, 180, 680, None),
        ("财务部", 80, 5, 500, 12, 0, None),
        ("仓储部", -50, 6, 1000, 20, 160, None),  # 4. 面积为负
        ("财务部", 80, 5, 500, 12, 0, None),      # 6. 单位重复
    ]
    wb = Workbook()
    ws = wb.active
    ws.title = "费用"
    for j, h in enumerate(["期间", "费用类目", "金额", "分摊口径"], 1):
        c = ws.cell(1, j, h)
        c.font, c.fill = st["bold"], st["head"]
    for i, r in enumerate(fees, 2):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for col, w in zip("ABCD", (10, 12, 10, 20)):
        ws.column_dimensions[col].width = w
    ws2 = wb.create_sheet("基数")
    for j, h in enumerate(["部门", "面积", "人数", "电用量", "水用量", "工时", "自定义比例"], 1):
        c = ws2.cell(1, j, h)
        c.font, c.fill = st["bold"], st["head"]
    for i, r in enumerate(base, 2):
        for j, v in enumerate(r, 1):
            ws2.cell(i, j, v)
    for col in "ABCDEFG":
        ws2.column_dimensions[col].width = 11
    target = Path(a.out or ".")
    if target.suffix.lower() != ".xlsx":
        target = target / "费用分摊表.xlsx"
    out = hk.new_path(target)
    wb.save(str(out))
    print(f"已生成示例：{out}")
    print(f"  费用 {len(fees)} 笔（2026-11），基数表 {len(base)} 行（部门、面积、人数、电用量、水用量、工时、自定义比例）")
    print("  电费按电用量、水费按水用量、物业费 面积 70% + 人数 30%、网络费 100 元平均（除不尽，看尾差）、"
          "保洁费口径空着按类目名推断为面积。")
    print("  故意留的 6 处问题：宣传费口径「按产值」认不出；空调费组合比例合计 90；专项审计费按自定义比例但全空（合计 0）；"
          "仓储部面积 -50；快递费金额为空；财务部重复两行。")
    print(f"\n接着跑：check {out.name}　和　share {out.name}")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读费用表和基数表、能写分摊表和通知单")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    mod = Path(getattr(hk, "__file__", ""))
    print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
    for fn in ("UserError", "new_path", "need_file", "run"):
        if not hasattr(hk, fn):
            ok = False
            print(f"公共库缺 {fn}，换一份新的 _common 再试")
    print("金额用 Decimal 算到分，四舍五入；CSV 用标准库读。本技能不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="fs.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c):
        c.add_argument("file", help="费用表（xlsx/csv）；基数表可以是同一个 Excel 里的另一张表")
        c.add_argument("--base", help="基数表在另一个文件里时指定")
        c.add_argument("--default", help="口径空着时用什么：面积 / 人数 / 用量 / 工时 / 平均 / 自定义比例，或 面积:70,人数:30")
        c.add_argument("--rule", action="append", help="按类目指定口径，可写多次：物业费=面积:70,人数:30")
        c.add_argument("--exclude", action="append",
                       help="不参与分摊的单位，可写多次：仓储部（全部类目）或 食堂补贴:生产部,仓储部（只排这一类）")

    c = s.add_parser("share", help="分摊：出费用分摊 Excel（矩阵、明细、按单位汇总、核对表）和分摊通知单")
    common(c)
    c.add_argument("--tail", choices=("largest", "last", "none"), default="largest",
                   help="尾差放哪：largest 基数最大的单位（默认）、last 最后一个、none 不处理")
    c.add_argument("--title", default="费用分摊通知单", help="通知单标题")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查数据：口径认不出、组合比例不是 100、基数合计 0、基数为负、金额为空、单位重复")
    common(c)
    c = s.add_parser("sample", help="造示例：费用分摊表.xlsx（费用 + 基数），故意留 6 处问题")
    c.add_argument("--out", help="存到哪个文件或目录")
    return hk.run(p, {"share": cmd_share, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
