"""保单分析·保障缺口：读用户录入的保单要点（险种、保额、保费、免赔额、等待期、保障期限、缴费期、
免责），按家庭责任算寿险/重疾/医疗/意外四类缺口，查保额不足、免赔额过高、等待期太长、免责条款、
重复投保（医疗险不能重复报）、保障期和缴费期错配，出《保障缺口表.xlsx》和《保单分析.docx》。
只在本机算，不联网、不调模型、不上传保单。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

DISCLAIM = ("这份分析不是保险建议，也不推荐、不评价任何具体产品。所有保额、免赔额、等待期、免责条款"
            "一律以保险合同原文为准；要不要买、买哪一款、怎么加保，请找有执业资格的代理人或经纪人说清楚，"
            "看清条款和健康告知再签。")

CATS = ["寿险", "重疾", "医疗", "意外"]
CAT_DESC = {
    "寿险": "身故/全残赔一笔钱，用来还债、供孩子读书、替家里顶住收入中断",
    "重疾": "确诊合同约定的重病赔一笔钱，补收入和康复期间的窟窿，不看发票",
    "医疗": "住院、门诊的花费按实际花费报销，看免赔额、报销比例和医院范围",
    "意外": "意外身故/伤残赔一笔钱，意外医疗报门诊住院，杠杆最高",
}
# 顺序就是认类的先后：「意外医疗」要算意外，不能算成医疗
KIND_ORDER = [
    ("意外", ("意外",)),
    ("重疾", ("重疾", "重大疾病", "防癌")),
    ("医疗", ("医疗", "住院", "门诊", "门急诊", "费用补偿")),
    ("储蓄", ("年金", "教育金", "增额", "万能", "分红", "投连", "养老", "理财", "储蓄")),
    ("寿险", ("寿险", "定期寿", "终身寿", "两全", "身故", "生命")),
]

ROLE_NAME = {"kind": "险种", "product": "产品名称", "amount": "保额", "premium": "保费",
             "deductible": "免赔额", "ratio": "报销比例", "waiting": "等待期", "term": "保障期限",
             "payterm": "缴费期", "insured": "被保险人", "note": "备注/免责"}
ROLE_ORDER = ["kind", "amount", "term", "payterm", "premium", "deductible", "waiting",
              "ratio", "insured", "product", "note"]
DISPLAY = ["kind", "product", "amount", "premium", "deductible", "ratio", "waiting",
           "term", "payterm", "insured", "note"]
MONEY_ROLES = ("amount", "premium", "deductible")

ALIASES = {
    "kind": ["险种", "类型", "产品类型", "类别", "保障类型", "保险类型", "险别", "产品种类"],
    "product": ["产品名称", "保险产品", "险种名称", "方案名称", "保单名称", "产品名", "产品"],
    "amount": ["保险金额", "基本保额", "保障额度", "赔付额度", "赔付金额", "身故保额",
               "保额", "金额", "额度"],
    "premium": ["年缴保费", "年交保费", "年保费", "应交保费", "保险费", "保费"],
    "deductible": ["绝对免赔额", "免赔金额", "免赔额", "免赔", "起付线", "起付额"],
    "ratio": ["报销比例", "赔付比例", "给付比例", "报销%", "赔付%"],
    "waiting": ["等待期", "观察期", "免责期"],
    "term": ["保障期限", "保险期间", "保障期间", "保障年限", "保险期限", "保障期",
             "保至", "保到", "保多久"],
    "payterm": ["缴费期", "交费期", "缴费年限", "交费年限", "缴费期间", "交费期间",
                "缴费方式", "交费方式", "缴至", "交至", "缴到", "交到", "缴费", "交费"],
    "insured": ["被保险人", "被保人", "投保对象", "保障对象", "被保险人姓名"],
    "note": ["备注", "免责", "免责条款", "责任免除", "特别约定", "说明", "注意"],
}
EXCLUDE = ("占比", "合计", "总计", "累计", "已缴", "现金价值", "订单", "编号", "单号")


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


def fmt_num(x, nd=0):
    return "—" if x is None else f"{x:,.{nd}f}"


def fmt_wan(x, nd=1):
    return "—" if x is None else f"{x / 1e4:,.{nd}f}"


def fmt_money(x):
    if x is None:
        return "—"
    a = abs(x)
    if a >= 1e8:
        return f"{x / 1e8:,.2f} 亿元"
    if a >= 1e4:
        return f"{x / 1e4:,.1f} 万元"
    return f"{x:,.0f} 元"


def fmt_yuan(x):
    return "—" if x is None else f"{x:,.0f} 元"


def fmt_pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def clamp0(x):
    return max(0.0, x) if x is not None else None


# ---------- 读表 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    s = re.sub(r"[\s ]+", "", s)
    head = re.split(r"[/／]", s, maxsplit=1)[0]  # 「险种/类型」只取前半
    return re.sub(r"[：:]", "", head or s)


def unit_of(h):
    s = str(h or "")
    if "亿元" in s:
        return 1e8
    if "千元" in s:
        return 1e3
    if "万元" in s or "万" in s:
        return 1e4
    return 1


def detect_columns(headers):
    """先精确匹配，再按最长别名匹配，避免「保额」被「保费」抢走"""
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


def find_header(rows):
    best = (0, None, {})
    for i, r in enumerate(rows[:12]):
        cols = detect_columns(r)
        score = len(cols) + (2 if "kind" in cols else 0) + (2 if "amount" in cols else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def read_rows(f, sheet=None):
    """读成二维表；返回 (行, sheet 名)"""
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)], "CSV"
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：先用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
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
        best = None
        for name in names:
            ws = wb[name]
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            if len(rows) > 5000:
                rows = rows[:5000]
            if not rows:
                continue
            hr, cols = find_header(rows)
            score = len(cols) + (3 if "kind" in cols else 0) + (3 if "amount" in cols else 0)
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError("这个 Excel 是空的")
        return best[2], best[1]
    finally:
        wb.close()


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "").replace("$", "")
    s = s.replace("（", "(").replace("）", ")")
    s = s.replace("元", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "不适用"):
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
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*万", s)
    if m:
        return float(m.group(1)) * 1e4
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*[kK千]", s)
    if m:
        return float(m.group(1)) * 1e3
    if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s):
        return None
    x = float(s)
    return -x if neg else x


def days_of(v):
    """等待期换算成天：90天、3个月、半年、无"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return int(round(v))
    s = str(v).strip().replace(" ", "").replace("　", "")
    if not s:
        return None
    if s in ("无", "没有", "无等待期", "—", "-", "/", "0", "0天"):
        return 0
    if "半年" in s:
        return 180
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:个)?月", s)
    if m:
        return int(round(float(m.group(1)) * 30))
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:天|日|d|D)", s)
    if m:
        return int(round(float(m.group(1))))
    x = to_num(s)
    return int(round(x)) if x is not None else None


def term_of(v):
    """保障期限：保至70岁 / 终身 / 30年 / 1年"""
    s = str(v or "").strip()
    r = {"raw": s, "end_age": None, "years": None, "lifelong": False, "ok": False}
    if not s:
        return r
    s2 = s.replace(" ", "").replace("　", "")
    if "终身" in s2 or "长期" in s2:
        r["lifelong"] = True
    m = re.search(r"(?:保至|保到|至|到)?\s*(\d{1,3})\s*(?:周)?岁", s2)
    if m:
        r["end_age"] = int(m.group(1))
    if r["end_age"] is None:
        if re.search(r"(?:^|[^\d])一年(?:期)?", s2) or "1年期" in s2:
            r["years"] = 1
        m = re.search(r"(\d{1,3})\s*年", s2)
        if m:
            r["years"] = int(m.group(1))
    r["ok"] = r["lifelong"] or r["end_age"] is not None or r["years"] is not None
    return r


def pay_of(v):
    """缴费期：20年 / 趸交 / 缴至60岁 / 月缴"""
    s = str(v or "").strip()
    r = {"raw": s, "years": None, "to_age": None, "mode": "", "ok": False}
    if not s:
        return r
    s2 = s.replace(" ", "").replace("　", "")
    if re.search(r"趸交|趸缴|一次性|一次交清|一次缴清|全款", s2):
        r.update(years=0, mode="趸交", ok=True)
        return r
    m = re.search(r"(?:缴|交|缴至|交至|至)\s*(\d{1,3})\s*(?:周)?岁", s2)
    if m:
        r.update(to_age=int(m.group(1)), mode="缴至年龄", ok=True)
        return r
    if re.search(r"月缴|月交", s2):
        r.update(years=1, mode="月缴", ok=True)
        return r
    if re.search(r"季缴|季交", s2):
        r.update(years=1, mode="季缴", ok=True)
        return r
    m = re.search(r"(\d{1,3})\s*年", s2)
    if m:
        r.update(years=int(m.group(1)), ok=True)
    elif "终身" in s2:
        r.update(mode="缴至终身", ok=True)
    return r


def ratio_of(v):
    x = to_num(v)
    if x is None:
        return None
    if x > 1:
        x = x / 100
    return x if 0 < x <= 1.5 else None


def kind_cat(v):
    s = str(v or "").strip()
    if not s:
        return None
    for cat, keys in KIND_ORDER:
        if any(k in s for k in keys):
            return cat
    return None


def build_policy(vals, units, row=0):
    def text(role):
        return str(vals.get(role) or "").strip()

    def money(role):
        x = to_num(vals.get(role))
        return None if x is None else x * units.get(role, 1)

    kind_raw = text("kind")
    return {
        "row": row,
        "kind_raw": kind_raw,
        "cat": kind_cat(kind_raw),
        "product": text("product") or kind_raw,
        "amount": money("amount"),
        "premium": money("premium"),
        "deductible": money("deductible"),
        "ratio": ratio_of(vals.get("ratio")),
        "waiting": days_of(vals.get("waiting")),
        "term": term_of(vals.get("term")),
        "pay": pay_of(vals.get("payterm")),
        "insured": text("insured"),
        "note": text("note"),
    }


def parse_policies(rows, hrow, cols, units):
    pols, bad = [], []
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx] or []
        if all(c is None or str(c).strip() == "" for c in r):
            continue
        rn = idx + 1
        first = str(r[0] if r else "").strip()
        if re.search(r"^(合\s*计|总\s*计|小\s*计)", first):
            continue
        vals = {role: (r[i] if i < len(r) else None) for role, i in cols.items()}
        p = build_policy(vals, units, rn)
        if p["cat"] is None and p["amount"] is None and not p["kind_raw"]:
            bad.append((rn, first))
            continue
        pols.append(p)
    return pols, bad


def load_policies(f, sheet=None):
    rows, sheet_name = read_rows(f, sheet)
    hrow, cols = find_header(rows)
    if hrow is None or not cols:
        raise hk.UserError("没找到表头：第一行写列名（险种、产品名称、保额、保费、免赔额、等待期、"
                           "保障期限、缴费期、被保险人、备注），第二行开始一行一张保单")
    headers = rows[hrow]
    if "kind" not in cols or "amount" not in cols:
        have = "、".join(str(h) for h in headers if str(h or "").strip())[:120]
        raise hk.UserError(f"至少要认出「险种」和「保额」两列。现在的表头是：{have}。"
                           "把这两列的表头分别改成「险种」「保额」再跑")
    units = {r: unit_of(headers[i]) for r, i in cols.items() if r in MONEY_ROLES}
    pols, bad = parse_policies(rows, hrow, cols, units)
    if not pols:
        raise hk.UserError("表头认出来了，但一行保单都没读到：第二行开始一行填一张保单")
    meta = {"source": f"{f.name}（sheet：{sheet_name}，表头第 {hrow + 1} 行）",
            "sheet": sheet_name, "hrow": hrow, "cols": cols, "headers": headers,
            "units": units, "bad": bad, "file": f.name}
    return pols, meta


# ---------- 家庭责任和缺口 ----------

def family_of(a):
    if a.income is None:
        raise hk.UserError("要先给家庭年收入：加 --income 30（单位万元，税后到手更准）")
    for name, v in (("--income", a.income), ("--debt", a.debt), ("--kids", a.kids),
                    ("--assets", a.assets), ("--edu", a.edu)):
        if v is not None and v < 0:
            raise hk.UserError(f"{name} 不能是负数")
    if a.income <= 0:
        raise hk.UserError("--income 要大于 0（单位万元）")
    edu_wan = a.edu if a.edu is not None else a.kids * 50
    fam = {
        "income_wan": a.income, "debt_wan": a.debt or 0, "kids": a.kids or 0,
        "edu_wan": edu_wan, "assets_wan": a.assets or 0, "edu_fixed": a.edu is not None,
        "income": a.income * 1e4, "debt": (a.debt or 0) * 1e4, "edu": edu_wan * 1e4,
        "assets": (a.assets or 0) * 1e4,
    }
    fam["life"] = max(0.0, fam["income"] * 10 + fam["debt"] + fam["edu"] - fam["assets"])
    return fam


def targets_of(fam):
    inc = fam["income"]
    return {
        "寿险": {"lo": fam["life"], "hi": None,
                 "how": "年收入×10 ＋ 负债 ＋ 子女教育 − 可动用资产"},
        "重疾": {"lo": inc * 3, "hi": inc * 5, "how": "年收入×3～5（补收入中断和康复花费）"},
        "医疗": {"lo": 1000000, "hi": None,
                 "how": "至少一份百万医疗：保额 ≥100 万、免赔额 ≤1 万、报销比例 100%"},
        "意外": {"lo": inc * 5, "hi": inc * 10, "how": "年收入×5～10（意外伤残按等级赔，保额要够）"},
    }


def cat_cover(pols):
    """医疗险是费用报销，多份不能叠加，按单份最高算；其余可叠加"""
    out = {}
    for cat in CATS:
        vals = [p["amount"] or 0 for p in pols if p["cat"] == cat]
        if cat == "医疗":
            out[cat] = max(vals) if vals else 0.0
        else:
            out[cat] = sum(vals)
    return out


def gaps_of(pols, tg):
    cover = cat_cover(pols)
    rows = []
    for cat in CATS:
        cur, lo, hi = cover.get(cat, 0.0), tg[cat]["lo"], tg[cat]["hi"]
        gap = clamp0(lo - cur)
        if cur <= 0:
            level, verdict = "✘", "没有覆盖"
        elif cur < lo * 0.5:
            level, verdict = "✘", "明显不足"
        elif cur < lo:
            level, verdict = "⚠", "偏低"
        elif hi and cur >= hi:
            level, verdict = "✔", "够用（已到建议上限）"
        else:
            level, verdict = "✔", "够用"
        rows.append({"cat": cat, "cur": cur, "lo": lo, "hi": hi, "gap": gap,
                     "level": level, "verdict": verdict, "how": tg[cat]["how"],
                     "note": "多份不能叠加，按单份最高算" if cat == "医疗" else "多份可以叠加"})
    return rows


# ---------- 查问题 ----------

def looks_money(v):
    """这一格是不是一笔钱（而不是「20年」「缴至60岁」这种期限）"""
    s = str(v or "").strip()
    if not s or re.search(r"[年月日岁交缴费趸]", s):
        return False
    x = to_num(s)
    return x is not None and x >= 100


def column_issues(pols):
    """列弄混了：保费填到了缴费期列"""
    bad = [p for p in pols if not p["pay"]["ok"] and looks_money(p["pay"]["raw"])]
    if len(bad) >= 2:
        return [{"level": "✘", "where": "整体·列表头",
                 "what": f"缴费期列里有 {len(bad)} 行是金额（如「{bad[0]['pay']['raw']}」），像是保费填到了缴费期这一列",
                 "fix": "把这一列的表头改成「保费」（一年交多少钱，如 1800），另外加一列「缴费期」写 20年、"
                        "趸交、缴至60岁（要交多少年）。两列都空着也不影响算缺口，但保费压力和期限错配就查不出来。",
                 "ask": None}]
    return []


def term_issues(p):
    """保障期限和缴费期对不对得上（期限颠倒、缴费超过保障期）"""
    t, pay = p["term"], p["pay"]
    out = []
    if t["end_age"] and pay["to_age"] and pay["to_age"] > t["end_age"]:
        out.append({
            "level": "✘", "what": f"期限错配：保障只到 {t['end_age']} 岁，缴费却交到 {pay['to_age']} 岁",
            "fix": f"多交的 {pay['to_age'] - t['end_age']} 年，钱交着但已经没有保障了。"
                   "把缴费期按年数写（如 20年），或者改成「缴至 %d 岁」；也可能本来就想保终身、"
                   "是保障期限填错了——拿合同原文对一遍。" % t["end_age"],
            "ask": f"合同上写的是保到 {t['end_age']} 岁还是保终身？缴费要交到几岁？两个数对不上的这几年保费怎么算？"})
    if t["years"] and pay["years"] is not None and pay["years"] > t["years"]:
        out.append({
            "level": "✘", "what": f"期限错配：只保 {t['years']} 年，却要交 {pay['years']} 年保费",
            "fix": "要么保障期限写错了（看看是不是保终身或保到某岁），要么缴费期填错了。"
                   "照合同改，再重算。",
            "ask": f"这份保 {t['years']} 年，为什么要交 {pay['years']} 年？多交的那几年还有没有保障？"})
    if t["years"] == 1 and (pay["years"] or 0) > 1:
        out.append({
            "level": "✘", "what": f"期限颠倒：一年期产品，缴费期却写了 {pay['years']} 年",
            "fix": "一年期产品通常一年一交（有的保证续保 6 年、20 年，但那是续保条件不是缴费期）。"
                   "把缴费期改成 1年；如果确实是长期缴费，保障期限也填错了。",
            "ask": "这份到底是一年一买，还是保证续保几年？保证续保期间保费会不会涨？"})
    if not t["ok"]:
        out.append({"level": "⚠", "what": f"保障期限认不出：「{t['raw'] or '空'}」",
                    "fix": "写成「保至70岁」「保终身」「保30年」「1年」这几种之一，才能查期限和缴费期对不对得上。",
                    "ask": None})
    if not pay["ok"] and not looks_money(pay["raw"]):
        out.append({"level": "⚠", "what": f"缴费期认不出：「{pay['raw'] or '空'}」",
                    "fix": "写成「20年」「趸交」「缴至60岁」之一。", "ask": None})
    return out


def issues_of(pols, gaps, fam):
    issues = []
    n_med = sum(1 for p in pols if p["cat"] == "医疗")

    def tag(p):
        if not p:
            return "整体"
        name = p["product"] or p["kind_raw"] or "保单"
        return f"第 {p['row']} 行 {name}" if p["row"] else name

    for g in gaps:
        if g["gap"] and g["gap"] > 0:
            issues.append({
                "level": g["level"], "where": f"缺口·{g['cat']}",
                "what": (f"{g['cat']}现有 {fmt_money(g['cur'])}，建议至少 {fmt_money(g['lo'])}"
                         + (f"、最好 {fmt_money(g['hi'])}" if g["hi"] else "")
                         + f"，缺口 {fmt_money(g['gap'])}（{g['verdict']}）"),
                "fix": f"{g['cat']}的口径是「{g['how']}」。补多少、买哪种，找代理人按这个数报方案，"
                       "别按他开口的保额走。",
                "ask": (f"{g['cat']}现在" + (f"只有 {fmt_wan(g['cur'])} 万" if g["cur"] else "一张都没有")
                        + f"，按 {fmt_wan(g['lo'])} 万算是缺口 {fmt_wan(g['gap'])} 万——补到 "
                        f"{fmt_wan(g['lo'])} 万，年保费多少？"
                        "我这个年纪、这个身体状况还能不能按标准体承保？")})

    for p in pols:
        if p["cat"] is None and p["kind_raw"]:
            issues.append({"level": "⚠", "where": tag(p),
                           "what": f"险种认不出：「{p['kind_raw']}」",
                           "fix": "险种写成「寿险」「重疾险」「医疗险」「意外险」之一（可带前缀，如「定期寿险」）；"
                                  "年金、增额终身寿这类储蓄型单独写「年金」或「储蓄」，不要算进保障缺口。",
                           "ask": None})
        if p["cat"] == "储蓄":
            issues.append({"level": "·", "where": tag(p),
                           "what": "储蓄型/年金型保单，它的保额不是保障，没算进缺口",
                           "fix": "这类保单的作用是长期存钱、锁定利率，和保障分开看；"
                                  "别把它当成孩子的教育金、自己的养老金已经解决了——中途退保可能亏本金。",
                           "ask": "这份的现金价值表能给我吗？第几年回本？中途急用钱退保能拿回多少？"})
        if p["amount"] is None:
            issues.append({"level": "✘", "where": tag(p), "what": "保额没写或不是数字",
                           "fix": "填合同上的保险金额，单位元（写「50万」也认）。没有保额的（如纯费用补偿医疗）"
                                  "填最高赔付额度。",
                           "ask": None})
        elif p["amount"] <= 0:
            issues.append({"level": "⚠", "where": tag(p), "what": "保额是 0",
                           "fix": "确认是不是填漏了；0 保额在这张表里等于没这份保障。", "ask": None})

        # 医疗险：免赔额、报销比例
        if p["cat"] == "医疗":
            d = p["deductible"]
            if d is None:
                issues.append({"level": "⚠", "where": tag(p), "what": "没写免赔额",
                               "fix": "填「免赔额」，没有就写 0。百万医疗常见 1 万免赔，"
                                      "这一万要自己出（社保报完剩下的自付部分能不能抵，也要问清）。",
                               "ask": "免赔额是每年累计还是每次住院算？社保已经报掉的钱算不算在免赔额里？"})
            elif d >= 20000:
                issues.append({"level": "✘", "where": tag(p),
                               "what": f"免赔额太高：{fmt_money(d)}",
                               "fix": "免赔额以下的住院全自付，小病住院基本用不上。要么配一份 0 免赔的小额住院/门诊险，"
                                      "要么把这份当大病兜底、另外留一笔现金。",
                               "ask": f"免赔额 {fmt_wan(d)} 万，是每次住院都扣一次，还是一年只扣一次？"})
            elif d >= 10000:
                issues.append({"level": "⚠", "where": tag(p),
                               "what": f"免赔额 {fmt_money(d)}：这一万以内的住院费用要自己出",
                               "fix": "百万医疗的常规设计，不是坑，但要知道：小病住院报不到。"
                                      "想要小额也能报，另外配一份 0 免赔的住院险或门诊险。",
                               "ask": "这一万免赔额，社保报完的自付部分能不能抵？能不能用家人的医疗费用抵？"})
            r = p["ratio"]
            if r is None:
                issues.append({"level": "⚠", "where": tag(p), "what": "没写报销比例",
                               "fix": "填「报销比例」，常见 100%（经社保结算）或 60%（未经社保结算）。",
                               "ask": "不经社保直接结算，报销比例会不会降？降到多少？"})
            elif r < 1:
                issues.append({"level": "⚠", "where": tag(p),
                               "what": f"报销比例 {fmt_pct(r, 0)}，剩下 {fmt_pct(1 - r, 0)} 自己出",
                               "fix": "确认这是「经社保结算」还是「未经社保结算」的比例；"
                                      "先走社保再报商业险，比例通常更高。",
                               "ask": f"报销比例 {fmt_pct(r, 0)} 是经社保还是不经过社保？自费药、进口器材报不报？"})

        # 等待期
        w = p["waiting"]
        if w is None and p["cat"] in ("重疾", "医疗", "寿险"):
            issues.append({"level": "⚠", "where": tag(p), "what": "没写等待期",
                           "fix": "填等待期（常见重疾 90～180 天、医疗 30～90 天、寿险 90 天）。"
                                  "等待期内查出病通常不赔。",
                           "ask": "等待期从投保日还是生效日算？等待期内查出问题，是退保费、还是不赔这一项？"})
        elif w is not None:
            limit = {"重疾": 180, "医疗": 90, "寿险": 180}.get(p["cat"], 180)
            if w >= limit and p["cat"] in ("重疾", "医疗", "寿险"):
                issues.append({"level": "⚠", "where": tag(p),
                               "what": f"等待期 {w} 天，到了常见的上限（{p['cat']}通常 {limit} 天以内）",
                               "fix": "等待期越长，刚买就出险的风险全落在自己身上；一年期产品等 90 天，"
                                      "等于头三个月白买。看看同类有没有更短的；已经买了的，"
                                      "记下等待期到哪天，这期间被建议体检、加保都先问清楚会不会影响核保。",
                               "ask": "这张的等待期从哪天算起、到哪天结束？等待期内查出来的病，以后还赔不赔？"})
            elif w > 0 and p["cat"] == "意外":
                issues.append({"level": "·", "where": tag(p),
                               "what": f"意外险写了 {w} 天等待期",
                               "fix": "意外险一般没有等待期（次日零时生效）；有的话确认生效时间，"
                                      "生效前出事不赔。",
                               "ask": None})

        # 免责
        if p["note"]:
            short = p["note"] if len(p["note"]) <= 60 else p["note"][:60] + "…"
            issues.append({"level": "⚠", "where": tag(p),
                           "what": f"免责/备注要逐条看：{short}",
                           "fix": "免责条款写什么就不赔什么，重点看：既往症、未如实告知、等待期内、"
                                  "职业变更、高风险运动、指定医院、社保目录外用药。逐条对着合同问代理人。",
                           "ask": "这条免责在合同第几条？什么情况下会用到它？我这种情况算不算？"})

        # 期限和缴费期
        for t in term_issues(p):
            issues.append({"level": t["level"], "where": tag(p), "what": t["what"],
                           "fix": t["fix"], "ask": t["ask"]})

    # 重复投保
    meds = [p for p in pols if p["cat"] == "医疗"]
    if len(meds) >= 2:
        names = "、".join(f"第 {p['row']} 行 {p['product'] or p['kind_raw']}" for p in meds)
        issues.append({
            "level": "✘", "where": "整体·重复投保",
            "what": f"医疗险有 {len(meds)} 份（{names}）：费用补偿型按实际花费报销，多份不能重复报",
            "fix": "医疗险是「花多少报多少」，两份加起来最多报到实际花费，第二份不会多赔一分。"
                   "合理的组合是互补而不是叠加：社保 ＋ 百万医疗（大病兜底）＋ 小额/门诊（小病），"
                   "免赔额错开。重复的那份到期就不续，把钱挪去补寿险、重疾、意外的缺口。",
            "ask": "这两份医疗险能不能都报？先报哪份、后报哪份？一份报完剩下的，另一份能不能接着报？"})

    # 保费占比
    total = sum(p["premium"] or 0 for p in pols)
    if total and fam["income"]:
        share = total / fam["income"]
        if share > 0.15:
            issues.append({"level": "⚠", "where": "整体·保费压力",
                           "what": f"年保费合计 {fmt_yuan(total)}，占家庭年收入 {fmt_pct(share)}",
                           "fix": "一般建议总保费占年收入 5%～15%。超了就先保大头（寿险、重疾、意外），"
                                  "储蓄型往后放；别为了买保险把现金流压死。",
                           "ask": "这个保费占我收入的比例偏高，能不能拉长缴费期、或者先砍掉储蓄型那部分？"})

    order = {"✘": 0, "⚠": 1, "·": 2}
    return sorted(issues, key=lambda x: order.get(x["level"], 9))


def coverage_note(pols, gaps, fam):
    """开头三行结论"""
    total = sum(p["premium"] or 0 for p in pols)
    bad = [g["cat"] for g in gaps if g["level"] == "✘"]
    out = [f"保单 {len(pols)} 张，" + (f"年保费合计 {fmt_yuan(total)}"
                                       + (f"，占家庭年收入 {fmt_pct(total / fam['income'])}"
                                          if total and fam["income"] else "") + "。"
                                       if total else "表里没认出保费，保费压力没算。")]
    out.append(f"家庭责任合计 {fmt_money(fam['life'])}"
               f"（10 年收入 {fmt_money(fam['income'] * 10)} ＋ 负债 {fmt_money(fam['debt'])}"
               f" ＋ 子女教育 {fmt_money(fam['edu'])} − 可动用资产 {fmt_money(fam['assets'])}），"
               "这是万一顶梁柱不在了、家里要一次拿到的钱。")
    if bad:
        out.append("最该补的是：" + "、".join(bad) + "。先补缺口最大的，别先买储蓄型。")
    else:
        out.append("四类保障都没低于建议下限；接下来看条款细节（免赔额、等待期、免责）和保额够不够松。")
    return out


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
        return t

    def save(self, out):
        self.d.save(str(out))


GOTCHAS = [
    ("既往症", "投保前就有的病、体检异常（结节、息肉、血压血脂偏高），很多产品不赔，也影响核保。"
               "问清「既往症」在合同里怎么界定，健康告知问到的如实答。"),
    ("如实告知", "健康告知问到的必须如实说。漏填、瞒填可能被解除合同，只退现金价值，出险也赔不到。"),
    ("等待期", "等待期内查出合同约定的病，通常不赔（有的退保费、有的只不赔这一项）。记住自己每张保单的等待期到哪天。"),
    ("免赔额", "医疗险的免赔额是每次住院扣一次还是一年累计扣一次、社保报掉的钱算不算，差很多，要问清。"),
    ("医院范围", "多数医疗险只认二级及以上公立医院普通部，特需、国际部、私立医院不报；有的还有指定医院清单。"),
    ("社保身份", "投保时按「有社保」买的，实际没走社保结算，报销比例会被打折（常见 100% 降到 60%）。"),
    ("职业和活动", "换到高危职业、潜水跳伞赛车登山这类高风险运动，可能要告知，没告知出事不赔。"),
    ("续保", "百万医疗看「保证续保几年」；不保证续保的产品停售就买不到了，理赔过也可能不给续。"),
]


def policy_rows(pols):
    rows = []
    for i, p in enumerate(pols, 1):
        cover = " / ".join(x for x in (f"保额 {fmt_wan(p['amount'])} 万" if p["amount"] is not None else "",
                                       f"年保费 {fmt_num(p['premium'])} 元" if p["premium"] is not None else "") if x)
        ded = " / ".join(x for x in (
            f"免赔 {fmt_money(p['deductible'])}" if p["deductible"] is not None else "",
            f"等待 {p['waiting']} 天" if p["waiting"] is not None else "") if x) or "—"
        trm = p["term"]["raw"] or "—"
        pay = p["pay"]["raw"] or "—"
        rows.append([str(i), p["cat"] or (p["kind_raw"] or "其他"), p["product"] or "—",
                     cover or "—", ded, f"{trm} / {pay}", p["insured"] or "—"])
    return rows


def build_context(pols, fam, gaps, issues, meta):
    ov = coverage_note(pols, gaps, fam)
    gap_rows = [[g["cat"], fmt_num(g["cur"]), fmt_num(g["lo"]),
                 fmt_num(g["hi"]) if g["hi"] else "—", fmt_num(g["gap"]),
                 f"{g['level']} {g['verdict']}"] for g in gaps]

    questions = []
    for it in issues:
        if it.get("ask"):
            questions.append(it["ask"])
    questions += [
        "这几张保单的保额、免赔额、等待期、免责，和我表里填的对得上吗？能不能按合同逐条念给我听？",
        "我这个年龄、这个身体状况，按现在的保额加保，体检和健康告知能不能过？会不会加费、除外？",
        "年保费现在占收入多少？如果要补缺口，优先补哪一类、每年多花多少？",
        "家里另一位的保障是什么情况？孩子那份保到几岁、保额多少？",
        "一旦出险，理赔要哪些材料、几天到账、打哪个电话报案？",
        "这几年家里收入、负债有变化（买房、生孩子），保单要不要跟着调？多久看一次？",
    ]
    seen, uniq = set(), []
    for q in questions:
        if q not in seen:
            seen.add(q)
            uniq.append(q)

    notes = [
        "保额、免赔额、等待期一律按你录入的表和合同原文算，这份分析不会替你判断产品好坏。",
        "寿险目标按「年收入×10 ＋ 负债 ＋ 子女教育 − 可动用资产」算；子女教育金按每个孩子 "
        f"50 万估（实际填了 {fmt_wan(fam['edu'])} 万），这一项和年收入倍数都是估算口径，各家算法不同。",
        "重疾按年收入 3～5 倍、意外按 5～10 倍，是行业常用的粗口径；收入越高、负债越多，取值往上限靠。",
        "医疗险保额多份不能叠加，表里按单份最高算；真正要看的是免赔额、报销比例和医院范围。",
        "没算的：社保能报多少、单位团险、公积金和住房、孩子的教育阶段、通胀、保单现金价值和退保损失。",
        "家底薄、负债高的，先补寿险和意外（便宜、杠杆高），再补重疾；储蓄型最后考虑。",
    ]
    if meta.get("bad"):
        notes.append(f"有 {len(meta['bad'])} 行没认出险种也没保额，没算进去（第 "
                     f"{'、'.join(str(x[0]) for x in meta['bad'][:5])} 行）。")
    if len([p for p in pols if p["cat"] == "医疗"]) >= 2:
        notes.append("医疗险不止一份：费用补偿型不能重复报销，多买的那份钱等于白花。")

    return {"overview": ov, "gap_rows": gap_rows, "pol_rows": policy_rows(pols),
            "issues": issues, "questions": uniq[:14], "notes": notes,
            "source": meta["source"], "n": len(pols)}


def report_docx(out, ctx, pols, fam):
    d = Doc()
    total = sum(p["premium"] or 0 for p in pols)
    d.p("保单分析报告", 20, "黑体", True, center=True, after=2)
    d.p(f"{ctx['source']}　｜　{ctx['n']} 张保单　｜　年保费 {fmt_yuan(total)}",
        9.5, color=(110, 110, 110), center=True, after=10)

    d.h("一、家庭责任测算")
    for t in ctx["overview"]:
        d.p(t, 11, after=3)
    d.p("算建议保额用的数（单位：万元）：", 11, "黑体", True, before=4)
    d.table(["项目", "数值", "说明"], [
        ["家庭年收入", fmt_num(fam["income_wan"], 1), "税后到手更准；奖金、副业算不算，一次定死"],
        ["负债合计", fmt_num(fam["debt_wan"], 1), "房贷余额、车贷、经营欠款、信用卡分期"],
        ["子女数 / 教育金", f"{fam['kids']} 个 / {fmt_num(fam['edu_wan'], 1)}",
         "每个孩子按 50 万估（到大学毕业），可用 --edu 改成实际数"],
        ["可动用资产", fmt_num(fam["assets_wan"], 1), "存款、货基、能马上变现的；房子自住不算"],
        ["寿险目标（元）", fmt_num(fam["life"]), "10×年收入 ＋ 负债 ＋ 教育 − 资产"],
    ], [3.6, 4.0, 8.6])

    d.h("二、保障缺口")
    d.table(["保障类别", "现有保额（元）", "建议下限（元）", "建议上限（元）", "缺口（元）", "结论"],
            ctx["gap_rows"], [2.2, 3.0, 3.0, 3.0, 2.8, 2.2])
    d.hint("现有保额：寿险、重疾、意外多份可叠加；医疗险是费用报销，多份不能叠加，按单份最高算。"
           "建议下限是「至少要有的」，上限是「宽裕的」。")
    d.p("每一类的算法：", 11, "黑体", True, before=4)
    for cat in CATS:
        tgt = next(g for g in ctx["gap_rows"] if g[0] == cat)
        d.p(f"· {cat}：{CAT_DESC[cat]}。现在 {tgt[1]} 元，建议 {tgt[2]} 元起"
            + (f"、{tgt[3]} 元封顶" if tgt[3] != "—" else "")
            + (f"，缺口 {tgt[4]} 元。" if tgt[4] != "0" else "，没有缺口。"))

    d.h("三、每张保单要点")
    d.table(["序号", "险种", "产品", "保额 / 年保费", "免赔额 / 等待期", "保障期限 / 缴费期", "被保险人"],
            ctx["pol_rows"], [0.8, 1.7, 3.2, 3.1, 2.9, 2.9, 1.6])
    d.hint("这张表是把你录入的要点摊开看；数字一律以保险合同原文为准，表里写错了，结论就跟着错。")
    d.p("逐张说明：", 11, "黑体", True, before=4)
    for i, p in enumerate(pols, 1):
        head = f"{i}. {p['cat'] or '险种待确认'}｜{p['product'] or '—'}"
        d.p(head, 11, "黑体", True, before=6, after=2)
        bits = []
        if p["amount"] is not None and fam["income"]:
            yrs = p["amount"] / fam["income"]
            bits.append(f"保额 {fmt_wan(p['amount'])} 万，相当于"
                        + ("不到 0.1" if yrs < 0.1 else f"{yrs:,.1f}") + " 年收入")
        elif p["amount"] is not None:
            bits.append(f"保额 {fmt_wan(p['amount'])} 万")
        if p["premium"] is not None:
            bits.append(f"年保费 {fmt_num(p['premium'])} 元"
                        + (f"（占年收入 {fmt_pct(p['premium'] / fam['income'])}）" if fam["income"] else ""))
        if p["deductible"] is not None:
            bits.append(f"免赔额 {fmt_money(p['deductible'])}")
        if p["ratio"] is not None:
            bits.append(f"报销比例 {fmt_pct(p['ratio'], 0)}")
        if p["waiting"] is not None:
            bits.append(f"等待期 {p['waiting']} 天")
        if p["term"]["raw"]:
            bits.append(f"保障期限 {p['term']['raw']}")
        if p["pay"]["raw"]:
            bits.append(f"缴费期 {p['pay']['raw']}")
        if p["insured"]:
            bits.append(f"被保险人 {p['insured']}")
        d.p("；".join(bits) + "。" if bits else "要点没填全，先补再分析。")
        if p["note"]:
            d.p(f"免责/备注：{p['note']}", 10, color=(80, 80, 80))

    d.h("四、查出来的问题")
    if ctx["issues"]:
        rows = [[x["level"], x["where"], x["what"], x["fix"]] for x in ctx["issues"]]
        d.table(["级别", "位置", "问题", "怎么处理"], rows, [1.1, 3.1, 5.0, 7.0], size=8.5)
        d.hint("✘ 建议先处理，⚠ 留意，· 只是提醒。所有的「怎么办」都是方向，具体条款以合同原文为准。")
    else:
        d.p("照这几条规则没查出问题：四类保额都没低于建议下限，免赔额不高、等待期不长、"
            "医疗险没有重复、保障期和缴费期对得上。")

    d.h("五、条款里最容易吃亏的几处")
    for name, txt in GOTCHAS:
        d.p(f"· {name}：{txt}", 10.5, after=3)

    d.h("六、要问代理人的问题")
    for i, q in enumerate(ctx["questions"], 1):
        d.p(f"{i}. {q}", 11, after=2)
    d.hint("问的时候让代理人指着合同条款回答，记下条款号；说不清或者只讲「放心、都能赔」的，换人问。")

    d.h("七、口径、假设和没算的")
    for t in ctx["notes"]:
        d.p("· " + t)
    d.p()
    d.hint(DISCLAIM)
    d.save(out)


# ---------- Excel ----------

def report_xlsx(out, pols, fam, gaps, issues, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "保障缺口"
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    total = sum(p["premium"] or 0 for p in pols)

    ws["A1"] = "保障缺口表（按家庭责任测算）"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = (f"{meta['source']}；{len(pols)} 张保单，年保费合计 {fmt_num(total)} 元"
                + (f"（占家庭年收入 {fmt_pct(total / fam['income'])}）" if total and fam["income"] else ""))
    ws["A2"].font = Font(size=9, color="666666")

    ws["A4"] = "一、家庭责任（万元）"
    ws["A4"].font = Font(bold=True, size=11)
    for j, h in enumerate(["项目", "数值（万元）", "怎么用"], 1):
        c = ws.cell(5, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    fam_rows = [
        ("家庭年收入", fam["income_wan"], "税后到手更准；奖金、副业算不算一次定死"),
        ("负债合计", fam["debt_wan"], "房贷余额、车贷、经营欠款、信用卡分期"),
        ("子女数", fam["kids"], "每个孩子按 50 万教育金估，可用 --edu 改"),
        ("子女教育金", fam["edu_wan"], "到大学毕业的估算，按实际情况改"),
        ("可动用资产", fam["assets_wan"], "存款、货基等能马上变现的；自住房不算"),
    ]
    for i, (name, val, note) in enumerate(fam_rows, 6):
        ws.cell(i, 1, name)
        c = ws.cell(i, 2, val)
        c.number_format = "0.0" if isinstance(val, float) else "0"
        ws.cell(i, 3, note)
    ws.cell(11, 1, "寿险目标（元）").font = Font(bold=True)
    c = ws.cell(11, 2, "=MAX(0,B6*10000*10+B7*10000+B9*10000-B10*10000)")
    c.number_format = "#,##0"
    ws.cell(11, 3, "10×年收入 ＋ 负债 ＋ 教育 − 资产")
    ws.cell(12, 1, "说明：改上面任何一个数，下面的建议保额和缺口会自动重算（公式已挂好）。")
    ws.cell(12, 1).font = Font(size=9, color="666666")

    ws["A14"] = "二、建议保额和缺口（元）"
    ws["A14"].font = Font(bold=True, size=11)
    head = ["保障类别", "现有保额（元）", "建议下限（元）", "建议上限（元）", "缺口（元）", "结论", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(15, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    formulas = {"寿险": ("=$B$11", None), "重疾": ("=B6*10000*3", "=B6*10000*5"),
                "医疗": ("=1000000", None), "意外": ("=B6*10000*5", "=B6*10000*10")}
    for i, g in enumerate(gaps, 16):
        lo_f, hi_f = formulas[g["cat"]]
        ws.cell(i, 1, g["cat"])
        c = ws.cell(i, 2, round(g["cur"]) if g["cur"] is not None else 0)
        c.number_format = "#,##0"
        c = ws.cell(i, 3, lo_f)
        c.number_format = "#,##0"
        c = ws.cell(i, 4, hi_f if hi_f else None)
        c.number_format = "#,##0"
        c = ws.cell(i, 5, f"=MAX(0,C{i}-B{i})")
        c.number_format = "#,##0"
        ws.cell(i, 6, f"{g['level']} {g['verdict']}")
        ws.cell(i, 7, g["note"])
    ws.cell(21, 1, "算法：寿险 = 年收入×10 ＋ 负债 ＋ 子女教育 − 可动用资产；重疾 = 年收入×3～5；"
                   "医疗 = 至少一份百万医疗（≥100 万、免赔 ≤1 万、报销 100%）；意外 = 年收入×5～10。")
    ws.cell(21, 1).font = Font(size=9, color="666666")
    ws.cell(22, 1, "医疗险多份不能叠加，现有保额按单份最高算；其余三类多份可以叠加。")
    ws.cell(22, 1).font = Font(size=9, color="666666")
    for col, w in (("A", 18), ("B", 16), ("C", 16), ("D", 16), ("E", 16), ("F", 22), ("G", 30)):
        ws.column_dimensions[col].width = w

    # 保单清单
    ws2 = wb.create_sheet("保单清单")
    ws2["A1"] = "保单清单（按你录入的要点，数字以合同原文为准）"
    ws2["A1"].font = Font(bold=True, size=12)
    head2 = ["序号", "险种", "产品名称", "保额（元）", "年保费（元）", "免赔额（元）", "报销比例",
             "等待期（天）", "保障期限", "缴费期", "被保险人", "备注/免责"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for n, p in enumerate(pols, 1):
        i = n + 3
        vals = [n, p["cat"] or p["kind_raw"] or "其他", p["product"], p["amount"], p["premium"],
                p["deductible"], p["ratio"], p["waiting"], p["term"]["raw"], p["pay"]["raw"],
                p["insured"], p["note"]]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i, j, v)
            if j in (4, 5, 6):
                c.number_format = "#,##0"
            elif j == 7:
                c.number_format = "0%"
            elif j == 8:
                c.number_format = "0"
    ws2.freeze_panes = "A4"
    for col, w in (("A", 6), ("B", 10), ("C", 22), ("D", 13), ("E", 12), ("F", 11), ("G", 9),
                   ("H", 10), ("I", 13), ("J", 11), ("K", 10), ("L", 34)):
        ws2.column_dimensions[col].width = w

    # 问题清单
    ws3 = wb.create_sheet("问题清单")
    ws3["A1"] = "问题清单（✘ 先处理，⚠ 留意，· 只是提醒）"
    ws3["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["级别", "位置", "问题", "怎么处理", "要问代理人的"], 1):
        c = ws3.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, x in enumerate(issues, 4):
        for j, v in enumerate([x["level"], x["where"], x["what"], x["fix"], x.get("ask") or ""], 1):
            c = ws3.cell(i, j, v)
            c.alignment = Alignment(wrap_text=j >= 3, vertical="top")
    ws3.freeze_panes = "A4"
    for col, w in (("A", 6), ("B", 20), ("C", 52), ("D", 58), ("E", 52)):
        ws3.column_dimensions[col].width = w

    # 说明
    ws4 = wb.create_sheet("说明")
    ws4["A1"] = "口径和假设"
    ws4["A1"].font = Font(bold=True, size=12)
    lines = [
        "寿险目标 = 年收入×10 ＋ 负债 ＋ 子女教育 − 可动用资产；子女教育按每个孩子 50 万估。",
        "重疾 = 年收入×3～5；意外 = 年收入×5～10；医疗至少一份百万医疗（≥100 万、免赔 ≤1 万、报销 100%）。",
        "医疗险是费用补偿型，多份不能重复报销；寿险、重疾、意外是定额给付，多份可以叠加。",
        "没算的：社保能报多少、单位团险、公积金、通胀、保单现金价值和退保损失。",
        "建议先补寿险和意外（便宜、杠杆高），再补重疾；储蓄型最后考虑。",
        f"来源：{meta['source']}",
        DISCLAIM,
    ]
    for i, t in enumerate(lines, 3):
        c = ws4.cell(i, 1, "· " + t)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    ws4.column_dimensions["A"].width = 100
    wb.save(str(out))


# ---------- 命令 ----------

def cmd_analyze(a):
    if not a.file and not a.policy:
        raise hk.UserError("要给保单表：analyze 保单.xlsx --income 30 --debt 100 --kids 1；"
                           "没有表格就一张一张写：--policy \"险种=重疾险;保额=50万;等待期=180天\"")
    fam = family_of(a)
    pols, meta = [], {"source": "（命令行录入）", "bad": [], "file": ""}
    if a.file:
        f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
        pols, meta = load_policies(f, a.sheet)
    cli_pols = []
    for i, s in enumerate(a.policy or [], 1):
        vals = cli_to_vals(s)
        cli_pols.append(build_policy(vals, {}, row=0))
    if cli_pols:
        pols = pols + cli_pols
        if a.file:
            meta = dict(meta, source=meta["source"] + f" ＋ 命令行 {len(cli_pols)} 张")
    if not pols:
        raise hk.UserError("一张保单都没读到：表格第二行开始一行填一张，或者用 --policy 写")

    tg = targets_of(fam)
    gaps = gaps_of(pols, tg)
    issues = column_issues(pols) + issues_of(pols, gaps, fam)

    print(f"读到：{meta['source']}，{len(pols)} 张保单")
    if meta.get("cols"):
        print("认出：" + "　".join(f"{ROLE_NAME[r]}={meta['headers'][meta['cols'][r]]}"
                                  for r in DISPLAY if r in meta["cols"]))
    if meta.get("bad"):
        print(f"跳过 {len(meta['bad'])} 行：险种和保额都没写（第 "
              f"{'、'.join(str(x[0]) for x in meta['bad'][:5])} 行）")
    total = sum(p["premium"] or 0 for p in pols)
    print(f"家庭责任：年收入 {fam['income_wan']:g} 万、负债 {fam['debt_wan']:g} 万、"
          f"子女教育 {fam['edu_wan']:g} 万、可动用资产 {fam['assets_wan']:g} 万"
          f" → 寿险目标 {fmt_wan(fam['life'])} 万")
    if total:
        print(f"年保费合计 {fmt_yuan(total)}，占年收入 {fmt_pct(total / fam['income'])}\n")
    else:
        print("年保费：表里没认出保费列，保费占收入算不了\n")

    print("== 缺口（元） ==")
    print_table(["类别", "现有", "建议下限", "建议上限", "缺口", "结论"],
                [[g["cat"], fmt_num(g["cur"]), fmt_num(g["lo"]), fmt_num(g["hi"]) if g["hi"] else "—",
                  fmt_num(g["gap"]), f"{g['level']} {g['verdict']}"] for g in gaps])

    print(f"\n== 问题 {len(issues)} 条 ==")
    for x in issues:
        print(f"{x['level']} {x['where']}：{x['what']}")
        print(f"   怎么处理：{x['fix']}")
        if x.get("ask"):
            print(f"   问代理人：{x['ask']}")

    ctx = build_context(pols, fam, gaps, issues, meta)
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx_out = hk.new_path(outdir / "保障缺口表.xlsx")
    docx_out = hk.new_path(outdir / "保单分析.docx")
    report_xlsx(xlsx_out, pols, fam, gaps, issues, meta)
    report_docx(docx_out, ctx, pols, fam)

    print("\n== 要问代理人的问题 ==")
    for i, q in enumerate(ctx["questions"], 1):
        print(f"{i}. {q}")
    print("\n已出：")
    print(f"  {xlsx_out}")
    print(f"  {docx_out}")
    print("\n下一步：拿报告第六部分的问题去问代理人，让他指着合同条款回答；条款本身要逐条读，"
          "交给 hopkit-contract-check。")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    rows, sheet_name = read_rows(f, a.sheet)
    hrow, cols = find_header(rows)
    if hrow is None:
        raise hk.UserError("没找到表头：第一行写列名（险种、保额、保障期限…），第二行开始一行一张保单")
    headers = rows[hrow]
    units = {r: unit_of(headers[i]) for r, i in cols.items() if r in MONEY_ROLES}
    pols, bad = parse_policies(rows, hrow, cols, units)
    print(f"检查：{f.name}（sheet：{sheet_name}，表头第 {hrow + 1} 行，读到 {len(pols)} 张保单）")
    print("认出的列：" + ("　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in DISPLAY if r in cols)
                          or "一列都没认出来"))
    print()
    issues = []

    if hrow > 0:
        print(f"· 表头在第 {hrow + 1} 行，前面 {hrow} 行当标题跳过了；两行表头合成一行更稳。\n")

    for role, level, why, fix in (
            ("kind", "✘", "没认出险种列", "加一列「险种」，写寿险、重疾险、医疗险、意外险；"
                                        "认不出险种就没法算缺口。"),
            ("amount", "✘", "没认出保额列", "加一列「保额」（或「保险金额」），填合同上的保险金额，单位元。"),
            ("term", "⚠", "没认出保障期限列", "加一列「保障期限」，写「保至70岁」「保终身」「保30年」「1年」。"),
            ("payterm", "⚠", "没认出缴费期列", "加一列「缴费期」，写「20年」「趸交」「缴至60岁」。"),
            ("premium", "⚠", "没认出保费列", "加一列「保费」，填年缴保费；不填算不出保费压力。"),
            ("insured", "·", "没认出被保险人列", "加一列「被保险人」，写本人、配偶、孩子，一家人分清楚。")):
        if role not in cols:
            issues.append((level, why, fix))

    data_rows = [i for i in range(hrow + 1, len(rows))
                 if rows[i] and any(c is not None and str(c).strip() != "" for c in rows[i])]

    # 空值 / 非数字
    for role in ("kind", "amount", "premium", "term", "payterm", "waiting", "deductible"):
        if role not in cols:
            continue
        i = cols[role]
        blank, nonnum = [], []
        for rn in data_rows:
            r = rows[rn]
            cell = r[i] if i < len(r) else None
            if cell is None or str(cell).strip() == "":
                blank.append(rn + 1)
            elif role in MONEY_ROLES and to_num(cell) is None:
                nonnum.append((rn + 1, str(cell)[:12]))
        if blank and role in ("kind", "amount", "term", "payterm"):
            fix = {
                "kind": "补上险种；这一格空着，这张保单算不进缺口。",
                "amount": "补上保额；纯费用补偿的医疗险填最高赔付额度，不知道的先填 0 并在备注写明。",
                "term": "补上「保至70岁」「保终身」「保30年」「1年」之一；空着就没法查期限和缴费期对不对得上。",
                "payterm": "补上「20年」「趸交」「缴至60岁」之一；空着就看不出缴费期有没有超过保障期。",
            }[role]
            issues.append(("⚠", f"{ROLE_NAME[role]}列有 {len(blank)} 个空格子（第 "
                                 f"{'、'.join(str(x) for x in blank[:5])}{' 等' if len(blank) > 5 else ''} 行）", fix))
        elif blank and role == "deductible":
            msg = [rn + 1 for rn in data_rows if (rows[rn][i] if i < len(rows[rn]) else None) in (None, "")]
            med_blank = [p["row"] for p in pols if p["cat"] == "医疗" and p["deductible"] is None]
            if med_blank:
                issues.append(("⚠", f"医疗险的免赔额空着（第 {'、'.join(str(x) for x in med_blank[:5])} 行）",
                               "填免赔额，没有写 0。免赔额 1 万意味着这一万要自己出，是医疗险最容易被忽略的一条。"))
        elif blank and role == "waiting":
            no_w = [p["row"] for p in pols if p["cat"] in ("医疗", "重疾") and p["waiting"] is None]
            if no_w:
                issues.append(("⚠", f"等待期空着（第 {'、'.join(str(x) for x in no_w[:5])} 行）",
                               "填「90天」「3个月」「无」；等待期内出险通常不赔，这个数必须清楚。"))
        if nonnum:
            issues.append(("⚠", f"{ROLE_NAME[role]}列有 {len(nonnum)} 个不是数字（第 "
                                 f"{'、'.join(str(x[0]) for x in nonnum[:5])} 行，如「{nonnum[0][1]}」）",
                           "去掉「元」「，」「—」这些字符，只留数字；写「50万」也认，但数字最稳。"))

    # 险种认不出
    unk = [(p["row"], p["kind_raw"]) for p in pols if p["cat"] is None and p["kind_raw"]]
    if unk:
        issues.append(("✘", f"有 {len(unk)} 行险种认不出（第 {'、'.join(str(x[0]) for x in unk[:5])} 行，"
                             f"如「{unk[0][1]}」）",
                       "改成「寿险」「重疾险」「医疗险」「意外险」之一（可带前缀，如「定期寿险」「百万医疗」）；"
                       "年金、增额终身寿这类写「年金」或「储蓄」，它们不算保障。认不出就没法算缺口。"))
    if bad:
        issues.append(("⚠", f"有 {len(bad)} 行险种和保额都是空的（第 "
                             f"{'、'.join(str(x[0]) for x in bad[:5])} 行，如「{bad[0][1][:12]}」）",
                       "删掉空行，或者补上险种和保额；不补的话这几行不会进分析。"))

    # 保额是 0 或疑似万元
    zero = [p["row"] for p in pols if p["amount"] == 0]
    if zero:
        issues.append(("⚠", f"有 {len(zero)} 行保额是 0（第 {'、'.join(str(x) for x in zero[:5])} 行）",
                       "确认是漏填还是真的 0；0 保额在这张表里等于没有这份保障。"))
    amounts = [p["amount"] for p in pols if p["amount"]]
    if amounts:
        med_amt = sorted(amounts)[len(amounts) // 2]
        has_wan = any(unit_of(headers[cols[r]]) > 1 for r in MONEY_ROLES if r in cols)
        if 0 < med_amt < 2000 and not has_wan:
            issues.append(("⚠", f"保额的中位数只有 {med_amt:,.0f}，像是用「万元」记的",
                           "如果单位是万元，把表头改成「保额（万元）」，技能会自动乘 10000；"
                           "不改的话缺口会虚高 10000 倍。"))

    # 列弄混（保费填到缴费期）
    for it in column_issues(pols):
        issues.append((it["level"], it["what"], it["fix"]))

    # 期限颠倒 / 错配
    for p in pols:
        for t in term_issues(p):
            if t["level"] == "✘":
                issues.append(("✘", f"第 {p['row']} 行 {p['product']}：{t['what']}", t["fix"]))
            elif t["level"] == "⚠":
                issues.append(("⚠", f"第 {p['row']} 行 {p['product']}：{t['what']}", t["fix"]))

    # 报销比例
    bad_ratio = [p["row"] for p in pols if p["cat"] == "医疗" and "ratio" in cols and p["ratio"] is None
                 and str(p["product"]).strip() != ""]
    if bad_ratio and "ratio" in cols:
        issues.append(("·", f"报销比例认不出（第 {'、'.join(str(x) for x in bad_ratio[:5])} 行）",
                       "写「100%」或「100」都行；不经社保结算的常见 60%。"))

    # 重复行
    seen, dups = {}, []
    for rn in data_rows:
        key = tuple(str(c).strip() for c in rows[rn])
        if not any(key):
            continue
        if key in seen:
            dups.append((seen[key] + 1, rn + 1))
        else:
            seen[key] = rn
    if dups:
        issues.append(("✘", f"{len(dups)} 行和前面的行完全一样（第 "
                             f"{'、'.join(f'{a} 和 {b}' for a, b in dups[:4])} 行）",
                       "多半是复制粘贴或导入了两遍：删掉多余的，否则保额会算成两份。"))

    # 重复投保
    meds = [p["row"] for p in pols if p["cat"] == "医疗"]
    if len(meds) >= 2:
        issues.append(("·", f"医疗险有 {len(meds)} 份（第 {'、'.join(str(x) for x in meds)} 行）",
                       "不是错，但要知道：医疗险按实际花费报销，多份不能重复报。analyze 会把这条标成 ✘ "
                       "并给出怎么搭配的建议。"))

    for lv, title, fix in issues:
        print(f"{lv} {title}")
        print(f"   怎么补：{fix}\n")
    if not issues:
        print("✔ 没查出明显问题，可以直接 analyze。")
    else:
        n_bad = sum(1 for x in issues if x[0] == "✘")
        print(f"共 {len(issues)} 条：✘ {n_bad} 条必须先改，其余留意。改完再跑：analyze {f.name} --income 30")
    return 0


def cli_to_vals(s):
    fields = {}
    for role, names in ALIASES.items():
        for n in names:
            fields[n] = role
    vals = {}
    for part in re.split(r"[;；]", s):
        if not part.strip():
            continue
        m = re.match(r"\s*([^=＝:：]+?)\s*[=＝:：]\s*(.*)$", part)
        if not m:
            raise hk.UserError(f"「{part.strip()}」看不懂：写成 险种=重疾险;保额=50万，字段之间用分号隔开")
        k, v = norm(m.group(1)), m.group(2).strip()
        role = fields.get(k) or next((r for n, r in fields.items() if n in k or k in n), None)
        if not role:
            raise hk.UserError(f"不认识的字段「{m.group(1)}」：能用的是 险种、产品名称、保额、保费、免赔额、"
                               "报销比例、等待期、保障期限、缴费期、被保险人、备注")
        vals[role] = v
    if not vals:
        raise hk.UserError("--policy 是空的：至少写 险种和保额，如 --policy \"险种=重疾险;保额=50万\"")
    return vals


SAMPLE = [
    ("定期寿险", "某定期寿险（示例）", 500000, 1800, None, None, "90天", "保至60岁", "缴至65岁",
     "本人", "身故/全残赔保额；酒驾、无证驾驶、故意行为不赔"),
    ("重疾险", "某终身重疾险（示例）", 300000, 7800, None, None, "180天", "保至70岁", "20年",
     "本人", "既往症不赔；未如实告知可解除合同、只退现金价值"),
    ("医疗险", "某百万医疗（示例）", 3000000, 620, 10000, 1.0, "30天", "1年", "1年",
     "本人", "限二级及以上公立医院普通部；既往症、社保目录外自费药不赔"),
    ("医疗险", "某住院保·小额（示例）", 10000, 260, 0, 1.0, "90天", "1年", "1年",
     "配偶", "限社保目录内用药；不含门诊；仅限住院"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "保单示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "保单"
    ws["A1"] = "家庭保单要点（数字是编的，只用来试 check / analyze；按这个表头填自己的保单）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["险种", "产品名称", "保额（元）", "保费（元/年）", "免赔额（元）", "报销比例",
            "等待期", "保障期限", "缴费期", "被保险人", "备注/免责"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(j)].width = [10, 24, 13, 13, 12, 9, 9, 12, 10, 9, 46][j - 1]
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j in (3, 4, 5):
                c.number_format = "#,##0"
            elif j == 6:
                c.number_format = "0%"
            c.alignment = Alignment(wrap_text=j == 11, vertical="top")
    ws.freeze_panes = "A3"
    wb.save(str(out))
    print(f"已存：{out}")
    print("这份示例是 4 张保单，故意留了 6 个问题，用来试分析能不能找出来：")
    print("  · 寿险只有 50 万，按年收入 30 万＋负债 100 万＋教育 50 万算要 450 万，缺口 400 万")
    print("  · 寿险「保至60岁」却「缴至65岁」——缴费期超过保障期，5 年白交")
    print("  · 重疾只有 30 万，建议 90～150 万；等待期 180 天，到了重疾常见的上限")
    print("  · 两份医疗险（百万医疗 300 万＋小额住院 1 万）——费用补偿型不能重复报销")
    print("  · 百万医疗免赔额 1 万：小病住院报不到，这一万要自己出")
    print("  · 意外险一张都没有，意外缺口 150～300 万")
    print("\n接着跑：")
    print("  check 保单示例.xlsx")
    print("  analyze 保单示例.xlsx --income 30 --debt 100 --kids 1")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读保单表、能写缺口表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写保单分析报告")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传保单，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="bx.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("analyze", help="读保单，按家庭责任算缺口，出保障缺口表和 Word 报告")
    c.add_argument("file", nargs="?", help="保单表（.xlsx / .csv）；只用 --policy 时可以不给")
    c.add_argument("--income", type=float, help="家庭年收入，单位万元")
    c.add_argument("--debt", type=float, default=0, help="负债合计，单位万元（默认 0）")
    c.add_argument("--kids", type=int, default=0, help="子女数（默认 0，每个按 50 万教育金估）")
    c.add_argument("--assets", type=float, default=0, help="可动用资产，单位万元（默认 0）")
    c.add_argument("--edu", type=float, help="子女教育金合计，单位万元（覆盖 --kids 的估算）")
    c.add_argument("--policy", action="append",
                   help="不用表格时直接写一张保单：\"险种=重疾险;保额=50万;等待期=180天\"，可重复")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查保单表：缺列、保额非数字、险种认不出、期限颠倒")
    c.add_argument("file")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="造一份 4 张保单的示例表")
    c.add_argument("--out")
    return hk.run(p, {"analyze": cmd_analyze, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
