"""造价稽核·报价单核对：读工程报价/结算 Excel，核对合价 = 数量 × 单价（允许 1 元或 0.5% 误差）、
同一项目重复列、清单漏项（给了对照清单时）、取费（管理费/利润/税金/规费）比例是否离谱、
单价与合价对不上、数量为负或 0，出《造价审核表.xlsx》和《审核意见.docx》。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

DISCLAIM = ("审核只按报价单里的数字核，不替代合同约定和现场计量。单价本身合不合理（人材机、信息价、"
            "企业定额）要看综合单价分析表和合同条款，本表只标「数对不上」「比例离谱」的地方；"
            "最终以双方确认的结算口径为准。")

TOL_ABS = 1.0      # 合价允许差 1 元
TOL_RATE = 0.005   # 或者 0.5%

ROLE_NAME = {"seq": "序号", "name": "项目名称", "unit": "单位", "qty": "数量/工程量",
             "price": "单价", "amount": "合价", "note": "备注"}
ROLE_ORDER = ["seq", "name", "unit", "qty", "price", "amount", "note"]
DISPLAY = ["name", "unit", "qty", "price", "amount", "note"]

ALIASES = {
    "seq": ["序号", "项次", "序列号", "编号", "no.", "no", "序"],
    "name": ["分部分项工程名称", "清单项目名称", "子目名称", "工程名称", "项目名称", "项目", "名称", "内容"],
    "unit": ["计量单位", "单位"],
    "qty": ["工程量", "工程数量", "数量合计", "数量", "量"],
    "price": ["综合单价", "含税单价", "除税单价", "全费用单价", "单价", "报价"],
    "amount": ["综合合价", "合价", "金额", "合计", "总价", "小计"],
    "note": ["备注", "说明", "项目特征"],
}
EXCLUDE = ("率", "占比", "比例", "比重", "累计", "单价分析")

# 取费：名称、合理区间（下限、上限）、区间说明
FEE_ORDER = ["安全文明施工费", "企业管理费", "现场管理费", "管理费", "规费", "利润", "增值税", "税金"]
FEE_CANON = {"企业管理费": "管理费", "现场管理费": "管理费", "增值税": "税金"}
FEE_RULES = {
    "管理费": (0.02, 0.15, "一般 3%–10%，按企业资质和地区调整"),
    "利润": (0.02, 0.07, "工程量清单计价一般不超 7%"),
    "规费": (0.005, 0.05, "按当地规定，一般 1%–3%"),
    "税金": (0.01, 0.13, "建筑服务增值税 9%，小规模 3%"),
    "安全文明施工费": (0.01, 0.05, "一般 2%–4%"),
}

TOTAL_RE = re.compile(r"^(合价合计|分部分项合计|含税合计|不含税合计|总合计|本页小计|合计|小计|总计|总价)")

CAT_ORDER = {"calc": 0, "noamt": 1, "noprice": 2, "qty": 3, "dup": 4, "miss": 5, "fee": 6, "sum": 7}
CAT_NAME = {"calc": "合价不符", "noamt": "合价缺失", "noprice": "单价缺失", "qty": "工程量异常",
            "dup": "重复列项", "miss": "清单漏项", "fee": "取费比例", "sum": "合计不符"}

FIX = {
    "calc": "按「数量 × 单价」重算合价，差多少改多少；单价有小数位的按合同约定的精度进位，别只改合价不改单价。",
    "noamt": "补上合价（数量 × 单价），并说明是漏填还是这一项不单独计价。",
    "noprice": "补上综合单价，或书面说明这一项已包含在其他项里、不单独计价。",
    "qty": "工程量为负或 0 的，要么是按负变更冲减（附签证单），要么是填错；先让对方书面说明再进结算。",
    "dup": "同一项目只保留一项；确实分两个部位做的，在项目名称里写清部位和范围，否则按重复计。",
    "miss": "让报价方对清单里缺的项逐条书面答复：是漏报（补报价），还是已含在其他项里（写清含在哪一项）。",
    "fee": "让对方提供取费依据（合同计价条款、当地费用定额、企业资质）；超出上限的部分核减。",
    "sum": "让报价方重出汇总表，分项相加必须等于合计；合计对不上，后面所有取费都会跟着错。",
}

# 要对方补的材料：按问题类别
NEED_DOCS = {
    "calc": ["问题项的工程量计算书（含计算式、部位、图纸编号）", "综合单价分析表（人工、材料、机械、管理费、利润拆分）"],
    "dup": ["重复项的施工部位说明和图纸（证明是不是两个部位）"],
    "qty": ["工程量为负或 0 的依据：负变更签证单、取消施工的书面通知"],
    "miss": ["对照清单缺项的书面答复：漏报补价，还是已含在其他项内"],
    "fee": ["取费依据：合同计价条款、当地费用定额、企业资质等级证明"],
    "noamt": ["补全合价的修订版报价单"],
    "noprice": ["补全综合单价，或书面说明已含项"],
    "sum": ["重出的汇总表（分项相加 = 合计）"],
}
DOCS_BASE = ["施工合同及计价方式条款（固定总价/固定单价/可调）",
             "招标工程量清单或甲方提供的对照清单",
             "设计图纸、做法说明、材料品牌规格确认单",
             "签证变更单及审批记录（有变更才要）",
             "投标承诺、优惠让利说明（报价低于成本或大幅让利的要）"]


# ---------- 通用小工具 ----------

def dw(s):
    """显示宽度：中文算 2"""
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max(dw(h), *(dw(r[i]) for r in rows)) if rows else dw(h) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0)) for i, v in enumerate(r)))


def fmt_amt(x, nd=2):
    if x is None:
        return "—"
    if abs(x) >= 1e6:
        return f"{x / 1e4:,.2f} 万元"
    return f"{x:,.{nd}f} 元"


def fmt_qty(x):
    if x is None:
        return "—"
    if abs(x - round(x)) < 1e-9:
        return f"{x:,.0f}"
    return f"{x:,.3f}".rstrip("0").rstrip(".")


def fmt_price(x):
    return "—" if x is None else f"{x:,.2f}"


def fmt_pct(x, nd=2):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def norm(s):
    s = unicodedata.normalize("NFKC", "" if s is None else str(s)).strip().lower()
    s = re.sub(r"[\s　]+", "", s)
    return s.replace("：", "").replace(":", "")


UNIT_MAP = {"m2": "m2", "㎡": "m2", "m²": "m2", "平方米": "m2", "平米": "m2",
            "m3": "m3", "m³": "m3", "立方米": "m3", "立方": "m3",
            "m": "m", "米": "m", "延长米": "m", "延米": "m",
            "kg": "kg", "公斤": "kg", "t": "t", "吨": "t", "l": "l", "升": "l",
            "个": "个", "只": "个", "项": "项", "套": "套", "樘": "樘", "组": "组", "台": "台", "座": "座"}


def norm_unit(u):
    """单位归一：㎡、m²、平米都当 m2，免得同一个项目被当成单位不统一"""
    s = re.sub(r"[\s　]", "", norm(u))
    return UNIT_MAP.get(s, s)


def norm_h(h):
    """表头比较：去掉括号里的单位再比"""
    return re.sub(r"\([^)]*\)", "", norm(h))


def unit_of(h):
    s = str(h or "")
    if "亿元" in s:
        return 1e8
    if "千元" in s:
        return 1e3
    if "万元" in s:
        return 1e4
    return 1


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "").replace("$", "")
    s = s.replace("（", "(").replace("）", ")")
    s = s.replace("元", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    s = s.split("（")[0].split("(")[0]
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    neg = neg or s.startswith("负")
    s = s.lstrip("负")
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*%", s)
    if m:
        return float(m.group(1)) / 100
    m = re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s)
    if not m:
        return None
    x = float(s)
    return -x if neg else x


def to_rate(v):
    """费率：25% → 0.25；25 → 0.25；0.09 → 0.09"""
    if v is None:
        return None
    s = str(v)
    x = to_num(v)
    if x is None:
        return None
    if "%" in s:
        return x
    return x / 100 if x > 1 else x


def fee_kind(v):
    """认这一格是不是取费名称：管理费、利润、税金、规费等，返回归类后的名称"""
    s = str(v if v is not None else "").strip()
    if not s:
        return None
    s = re.sub(r"\([^)]*\)", "", s)
    s = re.sub(r"[\s　:：]", "", s)
    s = re.sub(r"[%％]?[\d.,]+[%％]?$", "", s).rstrip("%％")
    for k in FEE_ORDER:
        if s == k or (s.startswith(k) and len(s) <= 8):
            return FEE_CANON.get(k, k)
    return None


def is_total(v):
    s = re.sub(r"[\s　:：]", "", str(v if v is not None else ""))
    return bool(TOTAL_RE.match(s))


def where(it):
    if it.get("loc"):
        return it["loc"]
    s = f"第 {it['row']} 行"
    if it.get("seq"):
        s += f"（序号 {it['seq']}）"
    return s


# ---------- 读表 ----------

def detect_columns(headers):
    """按表头认列：先精确匹配，再按最长别名匹配"""
    hs = [norm_h(h) for h in headers]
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


def find_header(rows):
    best_score, best = -1, (None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        score = len(cols)
        score += 3 if "name" in cols else 0
        score += 3 if "qty" in cols else 0
        score += 2 if "price" in cols else 0
        score += 2 if "amount" in cols else 0
        if score > best_score:
            best_score, best = score, (i, cols)
    return best if best[0] is not None and best[1] else (None, {})


def read_sheets(f):
    """读成 {sheet 名: 二维行}；csv 只有一张 'CSV'"""
    suffix = f.suffix.lower()
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：先用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    if suffix == ".csv":
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return {"CSV": [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]}
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        out = {}
        for name in wb.sheetnames:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            out[name] = rows[:20000]
        return out
    finally:
        wb.close()


def pick_sheet(sheets, prefer=None):
    """挑出最像工程量清单的那张表；返回 (表名, 行, 表头行号, 列)"""
    if prefer:
        if prefer not in sheets:
            raise hk.UserError(f"没有叫「{prefer}」的表；这个文件里有：{'、'.join(sheets)}")
        rows = sheets[prefer]
        hrow, cols = find_header(rows)
        if hrow is None:
            raise hk.UserError(f"「{prefer}」里没找到表头：第一行写列名（序号、项目名称、单位、数量、单价、合价）")
        return prefer, rows, hrow, cols
    best = None
    for name, rows in sheets.items():
        if not rows:
            continue
        hrow, cols = find_header(rows)
        if hrow is None or "name" not in cols:
            continue
        score = len(cols) + 3 * ("qty" in cols) + 2 * ("price" in cols) + 2 * ("amount" in cols)
        if best is None or score > best[0]:
            best = (score, name, rows, hrow, cols)
    if best is None:
        raise hk.UserError("这个文件里没找到能认的报价表：第一行写列名（序号、项目名称、单位、数量、单价、合价），"
                           "多张表时用 --sheet 指定")
    return best[1], best[2], best[3], best[4]


def cell_text(r, i):
    if i is None or i >= len(r) or r[i] is None:
        return ""
    return str(r[i]).strip()


def cell_num(r, i, mult=1.0):
    if i is None or i >= len(r):
        return None
    v = to_num(r[i])
    return None if v is None else v * mult


def parse_items(rows, hrow, cols, units):
    """逐行读成项目；返回 项目、合计行、跳过的行、空行"""
    items, totals, skipped, blanks = [], [], [], []
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx] or []
        if all(c is None or str(c).strip() == "" for c in r):
            blanks.append(idx + 1)
            continue
        name = cell_text(r, cols.get("name"))
        first = cell_text(r, 0)
        if fee_kind(name) or fee_kind(first):
            continue  # 取费行单独认
        if is_total(name) or is_total(first) or is_total(cell_text(r, cols.get("seq"))):
            amt = cell_num(r, cols.get("amount"), units.get("amount", 1))
            if amt is None:
                amt = next((to_num(c) for c in r if to_num(c) is not None), None)
            totals.append({"row": idx + 1, "label": name or first or "合计", "amount": amt})
            continue
        if not name:
            if any(to_num(r[cols[x]]) is not None for x in ("qty", "price", "amount")
                   if x in cols and cols[x] < len(r)):
                skipped.append((idx + 1, first or "（空）"))
            continue
        it = {
            "row": idx + 1,
            "seq": cell_text(r, cols.get("seq")),
            "name": name,
            "unit": cell_text(r, cols.get("unit")),
            "qty": cell_num(r, cols.get("qty")),
            "price": cell_num(r, cols.get("price"), units.get("price", 1)),
            "amount": cell_num(r, cols.get("amount"), units.get("amount", 1)),
            "note": cell_text(r, cols.get("note")),
        }
        if it["qty"] is None and it["price"] is None and it["amount"] is None:
            continue  # 标题行、说明行
        items.append(it)
    return items, totals, skipped, blanks


def find_fees(sheets, item_total):
    """在每张表里找取费行（管理费/利润/税金/规费），返回 [{sheet,row,kind,rate,amount,base}]"""
    fees, seen = [], set()
    for name, rows in sheets.items():
        if not rows:
            continue
        hrow, _ = find_header(rows)
        rate_i = base_i = None
        if hrow is not None:
            for i, h in enumerate(rows[hrow]):
                nh = re.sub(r"[()（）%\s]", "", norm(h))
                if rate_i is None and ("费率" in nh or "比例" in nh):
                    rate_i = i
                if base_i is None and ("计算基础" in nh or "取费基数" in nh or "计算基数" in nh or nh == "基础"):
                    base_i = i
        for idx, r in enumerate(rows):
            if hrow is not None and idx == hrow:
                continue
            hit = None
            for j in range(min(4, len(r))):
                k = fee_kind(r[j])
                if k:
                    hit = (j, k)
                    break
            if not hit:
                continue
            j, kind = hit
            if (name, idx) in seen:
                continue
            seen.add((name, idx))
            rate = to_rate(r[rate_i]) if (rate_i is not None and rate_i < len(r)) else None
            if rate is None:
                for c in r:
                    if isinstance(c, str) and "%" in c or isinstance(c, str) and "％" in c:
                        m = re.search(r"(\d+(?:\.\d+)?)\s*[%％]", c)
                        if m:
                            rate = float(m.group(1)) / 100
                            break
            base = to_num(r[base_i]) if (base_i is not None and base_i < len(r)) else None
            if base is None:
                base = item_total if item_total else None
            amount = None
            for i in range(len(r) - 1, j, -1):
                if i == rate_i or i == base_i:
                    continue
                v = to_num(r[i])
                if v is not None:
                    amount = v
                    break
            if rate is None and amount is not None and base:
                rate = amount / base
            if rate is None and amount is None:
                continue
            fees.append({"sheet": name, "row": idx + 1, "kind": kind, "rate": rate,
                         "amount": amount, "base": base})
    return fees


def load_checklist(f):
    """读对照清单：只要项目名称 + 单位"""
    sheets = read_sheets(f)
    name, rows, hrow, cols = pick_sheet(sheets)
    if "name" not in cols:
        raise hk.UserError("对照清单里没认出项目名称列：表头写「项目名称」「项目」或「名称」")
    out = []
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx] or []
        nm = cell_text(r, cols.get("name"))
        if not nm or is_total(nm) or fee_kind(nm):
            continue
        out.append({"row": idx + 1, "name": nm, "unit": cell_text(r, cols.get("unit"))})
    if not out:
        raise hk.UserError(f"对照清单「{f.name}」里没读到项目行：确认表头下面一行一个项目")
    return out


def same_name(a, b):
    x, y = norm(a), norm(b)
    if not x or not y:
        return False
    if x == y:
        return True
    return (len(x) >= 3 and x in y) or (len(y) >= 3 and y in x)


# ---------- 核对 ----------

def tol(exp):
    return max(TOL_ABS, abs(exp) * TOL_RATE)


def audit(items, totals, fees, item_total, checklist):
    issues = []
    for it in items:
        q, p, a = it["qty"], it["price"], it["amount"]
        if q is not None and q <= 0:
            issues.append({**it, "code": "qty", "level": "✘",
                           "what": f"工程量为 {fmt_qty(q)}（不能是负或 0），合价 {fmt_amt(a)}；"
                                   "要么是填错，要么是按负变更冲减",
                           "amount": a if (a is not None and a > 0) else None,
                           "item_amount": a,
                           "cut": a if (a is not None and a > 0) else 0.0,
                           "advice": FIX["qty"]})
            continue
        if q is not None and p is not None:
            exp = q * p
            if a is None:
                issues.append({**it, "code": "noamt", "level": "⚠",
                               "what": f"合价空着，按 {fmt_qty(q)} × {fmt_price(p)} 应为 {fmt_amt(exp)}",
                               "amount": None, "cut": 0.0, "advice": FIX["noamt"]})
                it["expect"] = exp
                continue
            d = a - exp
            it["expect"] = exp
            if abs(d) > tol(exp):
                over = d > 0
                issues.append({**it, "code": "calc", "level": "✘",
                               "what": (f"合价 {fmt_amt(a)}，按 {fmt_qty(q)} × {fmt_price(p)} = {fmt_amt(exp)}，"
                                        f"{'多计' if over else '少计'} {fmt_amt(abs(d))}"),
                               "amount": abs(d), "diff": d, "item_amount": a, "cut": d if over else 0.0,
                               "advice": FIX["calc"]})
        elif p is None and a is not None:
            issues.append({**it, "code": "noprice", "level": "⚠",
                           "what": f"单价空着，只有合价 {fmt_amt(a)}；反算单价 "
                                   + (fmt_price(a / q) if (q and q > 0) else "—") + "，没法核数量×单价",
                           "amount": a, "cut": 0.0, "advice": FIX["noprice"]})

    # 重复项目
    groups = {}
    for it in items:
        groups.setdefault(norm(it["name"]), []).append(it)
    for _, g in groups.items():
        if len(g) < 2:
            continue
        extra = g[1:]
        amt = sum((x["amount"] or 0) for x in extra)
        rows = "、".join(str(x["row"]) for x in g)
        issues.append({**g[0], "code": "dup", "level": "✘",
                       "what": f"「{g[0]['name']}」出现 {len(g)} 次（第 {rows} 行），"
                               f"除第一项外多出 {fmt_amt(amt)}",
                       "amount": amt if amt else None, "item_amount": g[0]["amount"],
                       "cut": max(amt, 0.0),
                       "advice": FIX["dup"]})

    # 清单漏项
    if checklist:
        for c in checklist:
            if not any(same_name(c["name"], it["name"]) for it in items):
                issues.append({"code": "miss", "level": "✘", "row": c["row"], "seq": "",
                               "loc": f"清单第 {c['row']} 行",
                               "name": c["name"], "unit": c["unit"], "qty": None, "price": None,
                               "amount": None, "note": "对照清单",
                               "what": f"对照清单第 {c['row']} 行的「{c['name']}」在报价里没有对应项",
                               "amount": None, "cut": 0.0, "advice": FIX["miss"]})

    # 取费
    for fe in fees:
        rate, amt = fe["rate"], fe["amount"]
        lo, hi, rng = FEE_RULES.get(fe["kind"], (0.0, 1.0, ""))
        fe["range"] = rng
        if rate is None:
            continue
        if rate < lo * 0.5 or rate > hi * 1.2:
            lv = "✘"
        elif rate < lo or rate > hi:
            lv = "⚠"
        else:
            fe["level"] = "✔"
            continue
        base = fe["base"]
        over = max(0.0, amt - base * hi) if (amt is not None and base) else 0.0
        fe["level"] = lv
        fe["over"] = over
        issues.append({"code": "fee", "level": lv, "row": fe["row"], "seq": "",
                       "loc": f"「{fe['sheet']}」第 {fe['row']} 行",
                       "name": f"{fe['kind']}", "unit": "", "qty": None,
                       "price": None, "amount": amt, "note": "",
                       "what": (f"费率 {fmt_pct(rate)}，合理区间 {fmt_pct(lo, 0)}–{fmt_pct(hi, 0)}"
                                f"（{rng}）；金额 {fmt_amt(amt)}"
                                + (f"，按上限 {fmt_pct(hi, 0)} 应为 {fmt_amt(base * hi)}，多计 {fmt_amt(over)}"
                                   if over else "")),
                       "amount": over if over else amt, "item_amount": amt,
                       "cut": over, "advice": FIX["fee"]})

    # 合计行：合计可能是「分部分项小计」，也可能是「含取费总价」，两种都认
    item_sum = sum((it["amount"] or 0) for it in items)
    fee_sum = sum((f["amount"] or 0) for f in fees)
    bases = [item_sum] + ([item_sum + fee_sum] if fee_sum else [])
    for t in totals:
        if t["amount"] is None:
            continue
        if any(abs(t["amount"] - b) <= tol(b) for b in bases):
            continue
        exp = min(bases, key=lambda b: abs(t["amount"] - b))
        d = t["amount"] - exp
        what = (f"合计写 {fmt_amt(t['amount'])}，分项相加是 {fmt_amt(item_sum)}"
                + (f"（含取费 {fmt_amt(item_sum + fee_sum)}）" if fee_sum else "")
                + f"，{'多' if d > 0 else '少'} {fmt_amt(abs(d))}")
        issues.append({"code": "sum", "level": "✘", "row": t["row"], "seq": "",
                       "name": t["label"], "unit": "", "qty": None, "price": None,
                       "amount": abs(d), "note": "",
                       "what": what, "cut": d if d > 0 else 0.0, "advice": FIX["sum"]})

    issues.sort(key=lambda x: (CAT_ORDER.get(x["code"], 9), x["row"]))
    return issues, item_sum


def summarize(items, issues, fees, totals, item_sum):
    fee_total = sum((f["amount"] or 0) for f in fees)
    total_row = next((t for t in totals if t["amount"] is not None), None)
    if fees:
        bid = item_sum + fee_total
    elif total_row is not None:
        bid = total_row["amount"]
    else:
        bid = item_sum
    cut = sum((i["cut"] or 0) for i in issues)
    add = sum((-(i["amount"] or 0) for i in issues if i["code"] == "calc" and not i["cut"]))
    return {"item_total": item_sum, "fee_total": fee_total, "bid_total": bid,
            "cut": cut, "add": add, "final": bid - cut + add,
            "n_items": len(items), "n_issues": len(issues),
            "n_miss": sum(1 for i in issues if i["code"] == "miss")}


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
        return t

    def save(self, out):
        self.d.save(str(out))


def report_docx(out, ctx):
    d = Doc()
    d.p("造价审核意见", 20, "黑体", True, center=True, after=2)
    d.p(f"{ctx['file']}　｜　工作表：{ctx['sheet']}　｜　分项 {ctx['n_items']} 条", 9.5,
        color=(110, 110, 110), center=True, after=10)

    d.h("一、审核概览")
    for t in ctx["overview"]:
        d.p(t, 11, after=3)

    d.h("二、问题分类")
    if ctx["issues"]:
        d.table(["类别", "条数", "涉及金额"], ctx["cat_rows"], [7.0, 3.0, 6.2])
        d.p("逐条明细：", 11, "黑体", True, before=4)
        d.table(["位置", "项目", "问题和建议", "涉及金额"], ctx["detail_rows"], [2.2, 3.6, 8.0, 2.4])
        d.hint("✘ 是必须改或必须说明的，⚠ 是留意。金额是「涉及多少」，不等于核减额，核减以第三部分为准。")
    else:
        d.p("这次没有查出问题：合价 = 数量 × 单价、没有重复项、没有数量异常，取费比例也在常见区间内。"
            "但单价本身合不合理、现场量对不对，仍要看图纸和签证。")

    d.h("三、核减金额合计")
    d.table(["口径", "金额"], [
        ["分部分项合计（按报价单）", fmt_amt(ctx["s"]["item_total"])],
        ["取费合计", fmt_amt(ctx["s"]["fee_total"]) if ctx["fees"] else "—（没找到取费行）"],
        ["报审金额", fmt_amt(ctx["s"]["bid_total"])],
        ["核减金额", ("−" if ctx["s"]["cut"] else "") + fmt_amt(ctx["s"]["cut"])],
        ["核增金额", ("+" if ctx["s"]["add"] else "") + fmt_amt(ctx["s"]["add"])],
        ["审定金额（本次核对后）", fmt_amt(ctx["s"]["final"])],
    ], [9.0, 7.2])
    if len(ctx["cut_rows"]) > 1:
        d.p("核减明细：", 11, "黑体", True, before=4)
        d.table(["核减项", "依据", "金额"], ctx["cut_rows"], [6.0, 8.0, 2.2])
    else:
        d.p("这次没有可量化的核减项；漏项、缺单价的问题要等对方答复后再定金额。")
    d.hint("核减金额按「多计部分」算：合价多于数量×单价的差额、重复项金额、取费超过上限的部分。"
           "没有小数位约定的，按原表的精度取整。")

    d.h("四、要对方补的材料")
    d.p("按查出的问题逐条要材料；对方书面答复后，再把金额落到核减里。" if ctx["issues"]
        else "这次没查出问题，下面这些仍然建议收齐留底，下一次核对直接用。", 11, color=(90, 90, 90))
    for i, t in enumerate(ctx["docs"], 1):
        d.p(f"{i}. {t}", 11, after=2)

    d.h("五、说明")
    for t in ctx["notes"]:
        d.p("· " + t)
    d.p()
    d.hint(DISCLAIM)
    d.save(out)


# ---------- Excel ----------

def report_xlsx(out, ctx):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()

    # 汇总
    ws = wb.active
    ws.title = "汇总"
    ws["A1"] = "造价审核汇总"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"{ctx['file']}（工作表：{ctx['sheet']}）"
    ws["A2"].font = Font(size=10, color="666666")
    s = ctx["s"]
    rows = [
        ("分项条数", s["n_items"], "0"),
        ("问题条数", s["n_issues"], "0"),
        ("其中清单漏项", s["n_miss"], "0"),
        ("分部分项合计", s["item_total"], "#,##0.00"),
        ("取费合计", s["fee_total"] if ctx["fees"] else None, "#,##0.00"),
        ("报审金额", s["bid_total"], "#,##0.00"),
        ("核减金额", -s["cut"], "#,##0.00"),
        ("核增金额", s["add"], "#,##0.00"),
        ("审定金额", s["final"], "#,##0.00"),
    ]
    for j, h in enumerate(["项目", "数值"], 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, (k, v, fmt) in enumerate(rows, 5):
        ws.cell(i, 1, k)
        c = ws.cell(i, 2, v)
        if fmt:
            c.number_format = fmt
    r = 5 + len(rows) + 1
    ws.cell(r, 1, "按类别").font = Font(bold=True)
    for j, h in enumerate(["类别", "条数", "涉及金额"], 1):
        c = ws.cell(r + 1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    cats = {}
    for it in ctx["issues"]:
        c = cats.setdefault(it["code"], {"n": 0, "amt": 0.0})
        c["n"] += 1
        c["amt"] += it["amount"] or 0
    for i, (k, v) in enumerate(cats.items(), r + 2):
        ws.cell(i, 1, CAT_NAME.get(k, k))
        ws.cell(i, 2, v["n"])
        c = ws.cell(i, 3, v["amt"] or None)
        c.number_format = "#,##0.00"
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 16

    # 问题清单
    ws2 = wb.create_sheet("问题清单")
    head = ["序号", "类别", "位置", "项目名称", "单位", "数量", "单价", "合价",
            "应为合价", "差额", "涉及金额", "问题说明", "建议", "级别"]
    widths = [6, 11, 13, 26, 6, 10, 10, 12, 12, 10, 12, 46, 38, 6]
    for j, h in enumerate(head, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, it in enumerate(ctx["issues"], 2):
        exp = it.get("expect")
        diff = it.get("diff")
        vals = [i - 1, CAT_NAME.get(it["code"], ""), where(it), it["name"], it["unit"],
                it["qty"], it["price"], it.get("item_amount", it["amount"]), exp, diff,
                it["amount"],
                it["what"], it["advice"], it["level"]]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i, j, v)
            if j in (6,):
                c.number_format = "#,##0.###"
            elif j in (7, 8, 9, 10, 11):
                c.number_format = "#,##0.00"
            c.alignment = Alignment(vertical="top", wrap_text=(j in (12, 13)))
    for j, w in enumerate(widths, 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"

    # 分项复核
    ws3 = wb.create_sheet("分项复核")
    head3 = ["行号", "序号", "项目名称", "单位", "数量", "单价", "合价",
             "应合价", "差额", "状态", "备注"]
    for j, h in enumerate(head3, 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    flags = {}
    for it in ctx["issues"]:
        if it["code"] in ("fee", "miss", "sum"):
            continue
        flags.setdefault(it["row"], []).append(it["code"])
    cnt = {}
    for it in ctx["items"]:
        cnt[norm(it["name"])] = cnt.get(norm(it["name"]), 0) + 1
    for it in ctx["items"]:
        if cnt[norm(it["name"])] > 1 and "dup" not in flags.get(it["row"], []):
            flags.setdefault(it["row"], []).append("dup")
    for i, it in enumerate(ctx["items"], 2):
        exp = it["expect"] if it.get("expect") is not None else (
            it["qty"] * it["price"] if (it["qty"] is not None and it["price"] is not None) else None)
        diff = (it["amount"] - exp) if (it["amount"] is not None and exp is not None) else None
        codes = flags.get(it["row"], [])
        if not codes:
            st = "✔ 正常"
        elif "calc" in codes:
            st = "✘ 合价不符"
        elif "dup" in codes:
            st = "✘ 重复"
        elif "qty" in codes:
            st = "✘ 工程量异常"
        elif "noamt" in codes:
            st = "⚠ 缺合价"
        else:
            st = "⚠ 缺单价"
        vals = [it["row"], it["seq"], it["name"], it["unit"], it["qty"], it["price"],
                it["amount"], exp, diff, st, it["note"]]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(i, j, v)
            if j == 5:
                c.number_format = "#,##0.###"
            elif j in (6, 7, 8, 9):
                c.number_format = "#,##0.00"
    for j, w in enumerate([7, 7, 34, 7, 10, 11, 12, 12, 11, 13, 30], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ws3.freeze_panes = "A2"

    wb.save(str(out))


# ---------- 报告内容 ----------

def build_context(f, sheet, items, issues, fees, s, extra_notes):
    overview = []
    overview.append(f"送审文件：{f.name}（工作表：{sheet}），共 {s['n_items']} 个分项。")
    line = f"分部分项合计 {fmt_amt(s['item_total'])}"
    if fees:
        line += f"，取费 {len(fees)} 项合计 {fmt_amt(s['fee_total'])}，报审金额 {fmt_amt(s['bid_total'])}"
    else:
        line += f"，报审金额 {fmt_amt(s['bid_total'])}"
    overview.append(line + "。")
    if issues:
        overview.append(
            f"共查出 {len(issues)} 处问题：核减 {fmt_amt(s['cut'])}"
            + (f"、核增 {fmt_amt(s['add'])}" if s["add"] else "")
            + f"，核对后金额 {fmt_amt(s['final'])}。"
            + (f"另有漏项 {s['n_miss']} 条，要等对方答复后才能定金额。" if s["n_miss"] else ""))
        top = sorted([i for i in issues if i.get("amount")], key=lambda x: -(x["amount"] or 0))[:3]
        if top:
            overview.append("按涉及金额排前几位：" + "；".join(
                f"{CAT_NAME.get(i['code'], '')}「{i['name']}」{fmt_amt(i['amount'])}" for i in top) + "。")
    else:
        overview.append("合价 = 数量 × 单价全部对得上，没有重复项、没有数量异常，取费比例也在常见区间内。")

    cats = {}
    for it in issues:
        c = cats.setdefault(it["code"], {"n": 0, "amt": 0.0})
        c["n"] += 1
        c["amt"] += it["amount"] or 0
    cat_rows = [[CAT_NAME[k], v["n"], fmt_amt(v["amt"]) if v["amt"] else "—"] for k, v in cats.items()]

    detail_rows = []
    for it in issues:
        detail_rows.append([where(it), it["name"], f"{it['what']}。建议：{it['advice']}",
                            it["level"] + (" " + fmt_amt(it["amount"]) if it.get("amount") else "")])

    cut_rows = []
    for it in issues:
        if it["cut"]:
            cut_rows.append([f"{where(it)} {it['name']}", CAT_NAME.get(it["code"], ""), fmt_amt(it["cut"])])
    cut_rows.append(["合计", "核减金额", fmt_amt(s["cut"])])

    docs = []
    seen = set()
    for it in issues:
        for t in NEED_DOCS.get(it["code"], []):
            if t not in seen:
                seen.add(t)
                docs.append(t)
    docs += DOCS_BASE

    notes = list(extra_notes)
    notes.append("合价核对的口径：数量 × 单价，允许 1 元或 0.5% 的误差（取大者）；超过就算不符。")
    if not fees:
        notes.append("没找到取费行（管理费、利润、税金、规费）：报价里可能本来就没单列取费，"
                     "也可能取费在另一个文件里；有的话把取费表并进同一个文件再核。")
    notes.append("本表只核「数对不对、比例离不离谱」，不评价单价本身是否合理；"
                 "要评单价，看综合单价分析表、当地信息价和企业定额。")
    notes.append("漏项按对照清单比；没给清单时只能比同一份报价里的重复项，查不出漏报。")
    return {"file": f.name, "sheet": sheet, "n_items": s["n_items"], "issues": issues,
            "fees": fees, "items": items, "s": s, "overview": overview,
            "cat_rows": cat_rows, "detail_rows": detail_rows, "cut_rows": cut_rows,
            "docs": docs, "notes": notes}


# ---------- 命令 ----------

def cmd_audit(a):
    f = hk.need_file(a.file)
    if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv", ".xls"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；老的 .xls 先用 Excel 另存为 .xlsx")
    sheets = read_sheets(f)
    sheet, rows, hrow, cols = pick_sheet(sheets, a.sheet)
    if "name" not in cols:
        raise hk.UserError("没认出项目名称列：表头写「项目名称」「项目」或「名称」")
    if "qty" not in cols or ("price" not in cols and "amount" not in cols):
        raise hk.UserError("没认出数量/单价列：表头写「工程量」（或「数量」）、「综合单价」（或「单价」）、"
                           "「合价」（或「金额」）")
    headers = rows[hrow]
    units = {r: unit_of(headers[i]) for r, i in cols.items() if r in ("price", "amount")}
    items, totals, skipped, _ = parse_items(rows, hrow, cols, units)
    if not items:
        raise hk.UserError("没读到项目行：表头下面一行一个项目，第一列序号、第二列项目名称，别合并单元格")

    item_total = sum((it["amount"] or 0) for it in items)
    fees = find_fees(sheets, item_total)
    checklist = load_checklist(hk.need_file(a.checklist)) if a.checklist else None
    issues, item_sum = audit(items, totals, fees, item_total, checklist)
    s = summarize(items, issues, fees, totals, item_sum)

    print(f"读到：{f.name}（工作表：{sheet}，表头第 {hrow + 1} 行，分项 {len(items)} 条）")
    print("认出：" + "　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in DISPLAY if r in cols))
    if skipped:
        print(f"跳过 {len(skipped)} 行：有数没名字（第 {skipped[0][0]} 行）")
    if totals:
        print("合计行：" + "、".join(f"{t['label']} {fmt_amt(t['amount'])}" for t in totals[:3]))
    if checklist:
        print(f"对照清单：{Path(a.checklist).name}（{len(checklist)} 项）")
    print()

    if fees:
        print("== 取费 ==")
        print_table(["费用", "费率", "金额", "常见区间", "结论"],
                    [[fe["kind"], fmt_pct(fe["rate"]), fmt_amt(fe["amount"]),
                      fe.get("range") or "—", fe.get("level", "—")] for fe in fees])
        print()

    print(f"== 问题 {len(issues)} 条 ==")
    if issues:
        for it in issues:
            amt = f"，涉及 {fmt_amt(it['amount'])}" if it.get("amount") else ""
            print(f"{it['level']} {where(it)} {it['name']}：{it['what']}{amt}")
            print(f"   建议：{it['advice']}")
    else:
        print("没查出问题：合价 = 数量 × 单价、没有重复项、没有数量异常，取费比例也在常见区间内。")

    print("\n== 汇总 ==")
    print(f"分部分项 {fmt_amt(s['item_total'])}"
          + (f"　取费 {fmt_amt(s['fee_total'])}" if fees else "")
          + f"　报审 {fmt_amt(s['bid_total'])}")
    print(f"核减 {fmt_amt(s['cut'])}　核增 {fmt_amt(s['add'])}　审定 {fmt_amt(s['final'])}")

    extra = []
    if skipped:
        extra.append(f"有 {len(skipped)} 行只有数字没有项目名称（第 {skipped[0][0]} 行），没进核对。")
    if not totals:
        extra.append("没找到「合计」行：报审金额是分项相加出来的，和对方报的总价可能对不上。")
    ctx = build_context(f, sheet, items, issues, fees, s, extra)

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx_out = hk.new_path(outdir / "造价审核表.xlsx")
    docx_out = hk.new_path(outdir / "审核意见.docx")
    report_xlsx(xlsx_out, ctx)
    report_docx(docx_out, ctx)

    print("\n已出：")
    print(f"  {xlsx_out}")
    print(f"  {docx_out}")
    print("\n下一步：先用《造价审核表.xlsx》的「问题清单」按条要说法，"
          "漏项和缺单价要等对方书面答复后才好定金额；")
    print("要汇报材料，把《审核意见.docx》交给 hopkit-report-ppt。")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    f = hk.need_file(a.file)
    if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv", ".xls"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；老的 .xls 先用 Excel 另存为 .xlsx")
    sheets = read_sheets(f)
    sheet, rows, hrow, cols = pick_sheet(sheets, getattr(a, "sheet", None))
    headers = rows[hrow]
    units = {r: unit_of(headers[i]) for r, i in cols.items() if r in ("price", "amount")}
    items, totals, skipped, blanks = parse_items(rows, hrow, cols, units)

    print(f"检查：{f.name}（工作表：{sheet}，表头第 {hrow + 1} 行，分项 {len(items)} 条）")
    print("认出的列：" + ("　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in DISPLAY if r in cols)
                          or "一列都没认出来"))
    print()
    issues = []

    if hrow > 0:
        print(f"· 表头在第 {hrow + 1} 行，前面 {hrow} 行当作标题跳过了；如果是两行表头，合并成一行更稳。\n")

    for role, why, fix in (
            ("name", "没认出项目名称列，核对无从下手",
             "表头写「项目名称」「项目」或「名称」，一行一个分项，别合并单元格。"),
            ("qty", "没认出数量/工程量列，核不了合价 = 数量 × 单价",
             "表头写「工程量」或「数量」，单位单独一列写「m2」「m3」「m」「项」。"),
            ("price", "没认出单价列，只能核合价和数量的关系",
             "表头写「综合单价」或「单价」；有含税/除税两列的，保留要核的那一列。"),
            ("amount", "没认出合价列，核不了金额",
             "表头写「合价」「金额」或「合计」。")):
        if role not in cols:
            issues.append(("✘" if role in ("name", "qty") else "⚠", why, fix))

    if not items:
        issues.append(("✘", "没读到任何项目行",
                       "表头下面一行一个分项；有合并单元格、空行插在中间时，先把表整理成一行一项。"))
    end = max([it["row"] for it in items] + [t["row"] for t in totals] + [0])
    data_rows = [b for b in blanks if b < end]
    if data_rows:
        issues.append(("⚠", f"项目中间有 {len(data_rows)} 个空行（第 "
                             f"{'、'.join(str(x) for x in data_rows[:5])}{' 等' if len(data_rows) > 5 else ''} 行）",
                       "空行会把表切断，筛选、求和都容易漏；删掉空行再核对。"))

    # 数量、单价非数字 / 空
    for role, label in (("qty", "数量"), ("price", "单价"), ("amount", "合价")):
        if role not in cols:
            continue
        i = cols[role]
        bad, blank = [], []
        for it in items:
            raw = rows[it["row"] - 1]
            cell = raw[i] if i < len(raw) else None
            if cell is None or str(cell).strip() == "":
                blank.append(it["row"])
            elif to_num(cell) is None:
                bad.append((it["row"], str(cell)[:12]))
        if blank:
            issues.append(("⚠",
                           f"{label}列有 {len(blank)} 个空格（第 "
                           f"{'、'.join(str(x) for x in blank[:5])}{' 等' if len(blank) > 5 else ''} 行）",
                           {"qty": "工程量不能空：补上数量，或者注明「不单独计量」。",
                            "price": "单价空着只能靠合价反算，先补单价；确实不单独计价的，写 0 并在备注说明。",
                            "amount": "合价空着核不了：补上数量 × 单价 的结果，或者说明这一项为什么不计价。"}[role]))
        if bad:
            issues.append(("⚠", f"{label}列有 {len(bad)} 个不是数字（第 "
                                 f"{'、'.join(str(x[0]) for x in bad[:5])} 行，如「{bad[0][1]}」）",
                           "去掉「元」「m2」「，」「—」这些字符，只留数字；负数用 -1200 或 (1200)。"))

    # 数量为负或 0
    zero = [it for it in items if it["qty"] is not None and it["qty"] <= 0]
    if zero:
        issues.append(("✘", f"有 {len(zero)} 行数量是负或 0（第 "
                             f"{'、'.join(str(it['row']) for it in zero[:5])} 行）",
                       "负数是按负变更冲减时才有；0 一般是填错或这一项没做。确认后在备注写清，"
                       "否则按 0 计的对不上量。"))

    # 重复项目名
    groups = {}
    for it in items:
        groups.setdefault(norm(it["name"]), []).append(it)
    dups = [(g[0]["name"], [it["row"] for it in g]) for g in groups.values() if len(g) > 1]
    if dups:
        issues.append(("✘", f"{len(dups)} 个项目名称重复出现：" + "；".join(
            f"「{n}」第 {'、'.join(str(r) for r in rs)} 行" for n, rs in dups[:4]),
            "同一项目只留一项；确实是两个部位、两次施工的，在名称里写清部位（如「二层卫生间」），"
            "否则会被当成重复计。"))

    # 单位不统一
    mixed = []
    for g in groups.values():
        us = {norm_unit(it["unit"]) for it in g if it["unit"]}
        if len(us) > 1:
            mixed.append((g[0]["name"], "、".join(sorted(us))))
    for n, us in mixed[:5]:
        issues.append(("⚠", f"同一项目名称用了不同单位：「{n}」（{us}）",
                       "同一个项目只能有一个计量单位；单位换了，数量、单价都要跟着换，否则合价对不上。"))

    # 合计行
    if totals:
        for t in totals:
            if t["amount"] is None:
                issues.append(("⚠", f"第 {t['row']} 行的「{t['label']}」没读到金额",
                               "合计行要填数字；空着说明这一行是公式且没算，用 Excel 打开另存一次再跑。"))
    else:
        issues.append(("·", "没有「合计」行",
                       "加一行合计（项目名称写「合计」，合价列求和），核对方报的总价对不对得上。"))

    if skipped:
        issues.append(("⚠", f"有 {len(skipped)} 行有数字没项目名称（第 "
                             f"{'、'.join(str(x[0]) for x in skipped[:5])} 行）",
                       "补上项目名称，或者这一行是说明/标题就删掉。"))

    for lv, title, fix in issues:
        print(f"{lv} {title}")
        print(f"   怎么补：{fix}\n")
    if not issues:
        print("✔ 没查出明显问题，可以直接 audit。")
    else:
        n_bad = sum(1 for x in issues if x[0] == "✘")
        print(f"共 {len(issues)} 条：✘ {n_bad} 条必须先改，其余留意。改完再跑：audit {f.name}")
    return 0


SAMPLE_ITEMS = [
    ("1", "拆除原有地砖", "m2", 120, 25, 3000, "原地面铲除，含外运"),
    ("2", "地面水泥砂浆找平", "m2", 120, 38, 4560, "30mm 厚"),
    ("3", "铺贴地砖 800×800", "m2", 120, 145, 17400, "含辅料，不含主材"),
    ("4", "墙面基层处理", "m2", 260, 32, 8320, "铲除空鼓、批腻子"),
    ("5", "墙面乳胶漆", "m2", 260, 26, 6760, "两底两面"),
    ("6", "卫生间防水", "m2", 18, 95, 1710, "聚氨酯两遍，上翻 300"),
    ("7", "卫生间墙砖", "m2", 42, 130, 5860, "300×600"),          # 应 5460，多 400
    ("8", "卫生间地砖", "m2", 15, 130, 1950, "300×300"),
    ("9", "厨房吊顶", "m2", 12, 120, 1440, "铝扣板"),
    ("10", "电路改造（强电）", "m", 180, 45, 8100, "含开槽布线"),
    ("11", "水路改造", "m", 65, 55, 3575, "PPR 管"),
    ("12", "灯具安装", "项", 1, 800, 800, "吸顶灯 6 套"),
    ("13", "开关插座安装", "个", 45, 18, 810, "含面板"),
    ("14", "垃圾清运", "车", -2, 350, -700, "按负变更冲减"),        # 数量为负
    ("15", "铺贴地砖 800×800", "m2", 30, 145, 4350, "补单"),        # 重复列项
]
SAMPLE_FEES = [("1", "管理费", "分部分项合计", "25%", 16983.75),   # 比例偏高
               ("2", "利润", "分部分项合计", "5%", 3396.75),
               ("3", "规费", "分部分项合计", "2%", 1358.70),
               ("4", "税金", "分部分项合计", "9%", 6114.15)]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "报价示例.xlsx")
    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="DCE6F1")

    ws = wb.active
    ws.title = "报价明细"
    ws["A1"] = "示例办公室装修工程 报价单（数字是编的，只用来试 audit / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["序号", "项目名称", "单位", "工程量", "综合单价（元）", "合价（元）", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE_ITEMS, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 4:
                c.number_format = "#,##0.###"
            elif j in (5, 6):
                c.number_format = "#,##0.00"
    last = 3 + len(SAMPLE_ITEMS)
    ws.cell(last, 2, "合计")
    c = ws.cell(last, 6, sum(r[5] for r in SAMPLE_ITEMS))
    c.number_format = "#,##0.00"
    for j, w in enumerate([6, 26, 7, 11, 15, 13, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("取费表")
    ws2["A1"] = "取费表（示例：管理费比例故意写高）"
    ws2["A1"].font = Font(bold=True, size=12)
    head2 = ["序号", "费用名称", "计算基础", "费率", "金额（元）"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE_FEES, 3):
        for j, v in enumerate(row, 1):
            c = ws2.cell(i, j, v)
            if j == 4:
                c.alignment = Alignment(horizontal="center")
            elif j == 5:
                c.number_format = "#,##0.00"
    end = 3 + len(SAMPLE_FEES)
    ws2.cell(end, 2, "含税合计")
    c = ws2.cell(end, 5, sum(r[4] for r in SAMPLE_FEES))
    c.number_format = "#,##0.00"
    for j, w in enumerate([6, 16, 16, 8, 15], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    print(f"已存：{out}")
    print("这份示例里故意留了 4 处问题，用来试 audit 能不能找出来：")
    print("  · 第 9 行「卫生间墙砖」合价 5,860，按 42 × 130 应为 5,460，多计 400（合价和数量×单价对不上）")
    print("  · 第 17 行「铺贴地砖 800×800」和第 5 行重复列项，多出 4,350（同一项目重复计）")
    print("  · 第 16 行「垃圾清运」工程量 -2，数量为负没写清依据")
    print("  · 取费表「管理费」按 25% 取，常见 3%–10%，多计 6,793.50（取费比例离谱）")
    print("\n接着跑：check 报价示例.xlsx　和　audit 报价示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读报价表、能写审核表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写审核意见")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传报价单，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="zj.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("audit", help="核对报价单：合价、重复项、漏项、取费、数量，出审核表和审核意见")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里哪张表是报价明细（不指定就自动挑）")
    c.add_argument("--checklist", help="对照清单（工程量清单）：查漏项用")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="数据质量检查：缺列、空行、合价空、非数字、重复项目、单位不统一")
    c.add_argument("file")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="造一份带 4 处问题的示例报价")
    c.add_argument("--out")
    return hk.run(p, {"audit": cmd_audit, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
