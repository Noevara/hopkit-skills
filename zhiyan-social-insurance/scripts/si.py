"""社保公积金测算：按内置城市费率表（上海、北京、深圳、杭州、成都、广州）把工资表逐人算缴费基数
（低于下限按下限、高于上限按上限）、个人扣款、单位缴费、单位用工成本，出《社保测算.xlsx》
（逐人明细 + 合计）和《用工成本.docx》（口径、每人成本、和员工到手的关系、要核实的数）。
费率和上下限写死在脚本里，随政策调整，以当地社保/公积金中心当年公布为准。
全部在本机算，不联网、不调模型。
"""
from __future__ import annotations

import argparse
import csv
import io
import re
import statistics
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

DISCLAIM = ("费率和缴费基数上下限随政策调整，以当地社保/公积金中心当年公布为准。本表按脚本里内置的"
            "示例口径算，正式申报、发工资、做预算前，用官方最新数字核对一遍。")

# 险种（工伤、生育只有单位缴）
ITEMS = ["养老", "医疗", "失业", "工伤", "生育"]

# 城市费率表：缴费基数下限 lo、上限 hi（元/月）；rates 里是（个人%，单位%）；fund 是（个人%，单位%）
# 数字是按近年公开口径整理的示例值，各年、各险种细则（大病、地方附加、阶段性降费）会变，用前先核。
CITIES = {
    "上海": {
        "lo": 7384, "hi": 36921,
        "rates": {"养老": (8, 16), "医疗": (2, 9.5), "失业": (0.5, 0.5), "工伤": (0, 0.26), "生育": (0, 1)},
        "fund": (7, 7),
    },
    "北京": {
        "lo": 6821, "hi": 35283,
        "rates": {"养老": (8, 16), "医疗": (2, 9.8), "失业": (0.5, 0.5), "工伤": (0, 0.4), "生育": (0, 0.8)},
        "fund": (12, 12),
    },
    "深圳": {
        "lo": 2360, "hi": 27501,
        "rates": {"养老": (8, 14), "医疗": (2, 5.2), "失业": (0.3, 0.7), "工伤": (0, 0.3), "生育": (0, 0.5)},
        "fund": (5, 5),
    },
    "杭州": {
        "lo": 4812, "hi": 24060,
        "rates": {"养老": (8, 14), "医疗": (2, 9.9), "失业": (0.5, 0.5), "工伤": (0, 0.4), "生育": (0, 1.2)},
        "fund": (12, 12),
    },
    "成都": {
        "lo": 4511, "hi": 22555,
        "rates": {"养老": (8, 16), "医疗": (2, 7.5), "失业": (0.4, 0.6), "工伤": (0, 0.3), "生育": (0, 0.8)},
        "fund": (6, 6),
    },
    "广州": {
        "lo": 5284, "hi": 26421,
        "rates": {"养老": (8, 15), "医疗": (2, 6.85), "失业": (0.2, 0.8), "工伤": (0, 0.2), "生育": (0, 0.85)},
        "fund": (5, 5),
    },
}
CITY_LIST = "、".join(CITIES)
CITY_ALIAS = {
    "sh": "上海", "shanghai": "上海", "沪": "上海",
    "bj": "北京", "beijing": "北京", "京": "北京",
    "sz": "深圳", "shenzhen": "深圳", "深": "深圳",
    "hz": "杭州", "hangzhou": "杭州", "杭": "杭州",
    "cd": "成都", "chengdu": "成都", "蓉": "成都",
    "gz": "广州", "guangzhou": "广州", "穗": "广州",
}

ROLE_NAME = {"name": "姓名", "salary": "应发工资", "social_base": "社保基数", "fund_base": "公积金基数"}

ALIASES = {
    "name": ["员工姓名", "员工名字", "人员姓名", "职工姓名", "员工名称", "姓名", "名字", "员工", "人员",
             "职工", "name"],
    "salary": ["应发工资", "税前工资", "应付工资", "工资总额", "工资合计", "月应发工资", "月工资", "月薪",
               "应发数", "应税工资", "基本工资", "工资", "薪资", "salary"],
    "social_base": ["社保缴费基数", "社会保险基数", "社保申报基数", "社保基数", "缴费基数", "参保基数",
                    "社保"],
    "fund_base": ["住房公积金基数", "公积金缴存基数", "公积金申报基数", "公积金基数", "公积金"],
}
EXCLUDE = {
    "name": ("工资", "薪", "基数", "号码", "工号", "编号", "序号", "身份证", "部门", "岗位", "社保", "公积金",
             "性别", "入职", "备注"),
    "salary": ("基数", "社保", "公积金", "实发", "到手", "个税", "扣款", "扣缴", "备注"),
    "social_base": ("公积金", "比例", "费率", "备注"),
    "fund_base": ("比例", "费率", "备注"),
}


# ---------- 通用小工具 ----------

def dw(s):
    """显示宽度：中文算 2"""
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
        print("  ".join(pad(v, widths[i], right=(i > 0)) for i, v in enumerate(r)))


def r2(x):
    return round(x + 1e-9, 2)


def fmt2(x):
    return "—" if x is None else f"{x:,.2f}"


def fmt_pct(x, nd=1):
    return "—" if x is None else f"{x:.{nd}f}%"


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("元", "").replace(" ", "").replace("　", "")
    s = s.replace("（", "(").replace("）", ")")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    s = s.lstrip("负")
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*万", s)
    if m:
        return float(m.group(1)) * 1e4
    if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s):
        return None
    x = float(s)
    return -x if neg else x


# ---------- 城市和参数 ----------

def city_key(s):
    t = re.sub(r"[\s　]+", "", str(s or ""))
    for suf in ("五险一金", "社会保险", "社保", "公积金", "缴费"):
        t = t.replace(suf, "")
    return t.replace("市", "").lower()


def resolve_city(s):
    if s is None or str(s).strip() == "":
        raise hk.UserError(f"没写城市：加 --city，可选 {CITY_LIST}。各地费率和上下限差得很多，必须选一个")
    k = city_key(s)
    if k in CITIES:
        return k
    if k in CITY_ALIAS:
        return CITY_ALIAS[k]
    raise hk.UserError(f"不支持的城市「{s}」：内置 {CITY_LIST}。别的城市按 CITIES 的格式在脚本里加一条"
                       "（上下限 + 各险种个人/单位比例），或者先拿当地公布的数手工算。")


def parse_base(s):
    """--base：实际 / 下限 / 上限 / 数字"""
    t = re.sub(r"[\s　]+", "", str(s if s is not None else "实际"))
    if t in ("实际", "工资", "按工资", "actual", ""):
        return ("actual",)
    if t in ("下限", "最低", "lo"):
        return ("lo",)
    if t in ("上限", "最高", "hi"):
        return ("hi",)
    v = to_num(t)
    if v is None or v <= 0:
        raise hk.UserError(f"--base 只能写「实际」「下限」「上限」或一个正数（元），收到的是「{s}」")
    return ("num", v)


def fund_pair(fund, city):
    if fund is None:
        return CITIES[city]["fund"]
    v = to_num(str(fund).replace("%", ""))
    if v is None or v < 0 or v > 100:
        raise hk.UserError(f"--fund 要写比例数字（比如 7 表示 7%），收到的是「{fund}」")
    if v < 3 or v > 12:
        raise hk.UserError(f"--fund {v:g}% 超出常见范围：公积金比例一般在 5%–12%（部分城市有补充公积金），"
                           "确认当地政策再写")
    return (v, v)


def base_mode_text(mode, fpair):
    if mode[0] == "actual":
        return "按工资申报，低于下限按下限、高于上限按上限"
    if mode[0] == "lo":
        return "统一按下限申报"
    if mode[0] == "hi":
        return "统一按上限申报"
    return f"统一按指定基数 {mode[1]:,.0f} 元申报"


# ---------- 读表 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in ("name", "salary", "social_base", "fund_base"):
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in ALIASES[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(("name", "salary", "social_base", "fund_base")):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if any(t in h for t in EXCLUDE[role]):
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


def exact_hits(headers, cols):
    """认出来的列有几个是表头原词对上的（不是靠包含关系猜的）。标题行里出现「工资」两个字时，
    靠这个把它和真正的表头行区分开。"""
    hs = [norm(h) for h in headers]
    return sum(1 for role, i in cols.items() if i < len(hs) and hs[i] in ALIASES[role])


def header_score(headers, cols):
    return 4 * len(cols) + (2 if "salary" in cols else 0) + 2 * exact_hits(headers, cols)


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:12]):
        cols = detect_columns(r)
        score = header_score(r, cols)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def read_rows(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix in (".csv", ".txt"):
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)], "CSV"
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：先用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    if suffix not in (".xlsx", ".xlsm"):
        raise hk.UserError("工资表只认 .xlsx、.xlsm、.csv；老的 .xls 先另存为 .xlsx")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        if sheet and sheet not in wb.sheetnames:
            raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(wb.sheetnames)}")
        names = [sheet] if sheet else list(wb.sheetnames)
        best = None
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if not rows:
                continue
            hrow, cols = find_header(rows)
            score = header_score(rows[hrow] or [], cols) if hrow is not None else 0
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError("这个 Excel 是空的")
        return best[2], best[1]
    finally:
        wb.close()


def cell(r, i):
    return r[i] if (i is not None and i < len(r)) else None


def parse_people(rows, hrow, cols):
    """返回（人, 认不出的行）"""
    people, bad = [], []
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx] or []
        if all(c is None or str(c).strip() == "" for c in r):
            continue
        first = next((str(c).strip() for c in r if c is not None and str(c).strip()), "")
        if re.match(r"^(合\s*计|总\s*计|小\s*计|平均|汇总|以上)", first):
            continue
        sal = to_num(cell(r, cols["salary"]))
        if sal is None:
            bad.append((idx + 1, str(cell(r, cols["salary"]) or "").strip()[:12]))
            continue
        nm = str(cell(r, cols.get("name")) or "").strip() if "name" in cols else ""
        people.append({
            "row": idx + 1,
            "name": nm or f"第 {idx + 1} 行",
            "salary": sal,
            "social_base": to_num(cell(r, cols.get("social_base"))) if "social_base" in cols else None,
            "fund_base": to_num(cell(r, cols.get("fund_base"))) if "fund_base" in cols else None,
        })
    return people, bad


# ---------- 算 ----------

def resolve_base(declared, salary, mode, lo, hi):
    """返回（缴费基数, 为什么这么定）"""
    if mode[0] == "lo":
        return r2(lo), "按下限"
    if mode[0] == "hi":
        return r2(hi), "按上限"
    if mode[0] == "num":
        raw = mode[1]
        if raw < lo:
            return r2(lo), f"指定 {raw:,.0f} 低于下限，按下限"
        if raw > hi:
            return r2(hi), f"指定 {raw:,.0f} 高于上限，按上限"
        return r2(raw), "指定基数"
    raw = declared if declared is not None else salary
    if raw < lo:
        return r2(lo), "低于下限，按下限"
    if raw > hi:
        return r2(hi), "高于上限，按上限"
    return r2(raw), ""


def calc_person(p, city, mode, fpair):
    d = CITIES[city]
    lo, hi = d["lo"], d["hi"]
    base, why = resolve_base(p.get("social_base"), p["salary"], mode, lo, hi)
    fbase, fwhy = resolve_base(p.get("fund_base"), p["salary"], mode, lo, hi)
    per, comp = {}, {}
    for item in ITEMS:
        pp, cp = d["rates"][item]
        per[item] = r2(base * pp / 100)
        comp[item] = r2(base * cp / 100)
    per["公积金"] = r2(fbase * fpair[0] / 100)
    comp["公积金"] = r2(fbase * fpair[1] / 100)
    pt, ct = r2(sum(per.values())), r2(sum(comp.values()))
    fnote = ""
    if p.get("fund_base") is not None and abs(fbase - base) > 0.005:
        fnote = f"公积金基数 {fbase:,.0f}"
    return {**p, "base": base, "fbase": fbase, "per": per, "comp": comp,
            "pt": pt, "ct": ct, "cost": r2(p["salary"] + ct), "net": r2(p["salary"] - pt),
            "why": why, "fwhy": fwhy, "fnote": fnote}


def remark_of(x):
    """给一行写备注：基数为什么这么定、公积金基数是不是单独的"""
    parts = []
    if x["why"]:
        parts.append(x["why"])
    if x["fwhy"] and x["fwhy"] not in parts:
        parts.append("公积金" + x["fwhy"])
    if x.get("fnote"):
        parts.append(x["fnote"])
    return "；".join(parts)


def totals_of(res, mode=("actual",)):
    t = {"salary": r2(sum(x["salary"] for x in res)), "pt": r2(sum(x["pt"] for x in res)),
         "ct": r2(sum(x["ct"] for x in res)), "cost": r2(sum(x["cost"] for x in res)),
         "net": r2(sum(x["net"] for x in res)), "n": len(res)}
    # 只有按实际工资申报时，「按下限/按上限」才是被上下限夹出来的，要单独提示
    t["clamp_lo"] = sum(1 for x in res if "下限" in x["why"]) if mode[0] == "actual" else 0
    t["clamp_hi"] = sum(1 for x in res if "上限" in x["why"]) if mode[0] == "actual" else 0
    t["ct_rate"] = (t["ct"] / t["salary"]) if t["salary"] else None
    t["cost_rate"] = (t["cost"] / t["salary"]) if t["salary"] else None
    return t


def totals_of_items(res):
    out = {}
    for item in ITEMS + ["公积金"]:
        out[item] = (r2(sum(x["per"][item] for x in res)), r2(sum(x["comp"][item] for x in res)))
    return out


# ---------- Excel ----------

DETAIL_COLS = [
    ("序号", 6), ("姓名", 12), ("应发工资", 12), ("社保基数", 12), ("公积金基数", 12),
    ("养老(个人)", 11), ("养老(单位)", 11), ("医疗(个人)", 11), ("医疗(单位)", 11),
    ("失业(个人)", 10), ("失业(单位)", 10), ("工伤(单位)", 10), ("生育(单位)", 10),
    ("公积金(个人)", 11), ("公积金(单位)", 11), ("个人扣款合计", 12), ("单位缴费合计", 12),
    ("单位用工成本", 12), ("到手(未扣个税)", 13), ("备注", 22),
]


def write_xlsx(out, res, ctx):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "逐人明细"
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    sub_fill = PatternFill("solid", fgColor="F2F5FA")
    money = "#,##0.00"

    ws["A1"] = f"社保公积金测算·逐人明细（{ctx['city']}，{ctx['mode_text']}）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = ("金额单位：元/月。个人扣款 = 个人养老 + 医疗 + 失业 + 公积金；单位缴费 = 单位养老 + 医疗 + 失业 "
                "+ 工伤 + 生育 + 公积金；单位用工成本 = 应发工资 + 单位缴费；到手 = 应发工资 − 个人扣款（未扣个税）。")
    ws["A2"].font = Font(size=9, color="808080")

    hr = 4
    for j, (h, w) in enumerate(DETAIL_COLS, 1):
        c = ws.cell(hr, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = f"A{hr + 1}"

    for i, x in enumerate(res):
        r = hr + 1 + i
        vals = [i + 1, x["name"], x["salary"], x["base"], x["fbase"],
                x["per"]["养老"], x["comp"]["养老"], x["per"]["医疗"], x["comp"]["医疗"],
                x["per"]["失业"], x["comp"]["失业"], x["comp"]["工伤"], x["comp"]["生育"],
                x["per"]["公积金"], x["comp"]["公积金"],
                f"=F{r}+H{r}+J{r}+N{r}", f"=G{r}+I{r}+K{r}+L{r}+M{r}+O{r}",
                f"=C{r}+Q{r}", f"=C{r}-P{r}", remark_of(x)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (3, 4, 5) or 6 <= j <= 19:
                c.number_format = money
            if j == 1:
                c.alignment = Alignment(horizontal="center")

    tr = hr + 1 + len(res)
    ws.cell(tr, 1, "合计").font = Font(bold=True)
    ws.cell(tr, 1).fill = sub_fill
    ws.cell(tr, 2, f"{len(res)} 人").font = Font(bold=True)
    for j in list(range(3, 6)) + list(range(6, 20)):
        col = get_column_letter(j)
        c = ws.cell(tr, j, f"=SUM({col}{hr + 1}:{col}{tr - 1})")
        c.number_format = money
        c.font = Font(bold=True)
        c.fill = sub_fill
    for j in list(range(1, 21)):
        ws.cell(tr, j).fill = sub_fill

    # 合计页
    ws2 = wb.create_sheet("合计")
    ws2["A1"] = "社保公积金测算·合计与口径"
    ws2["A1"].font = Font(bold=True, size=13)
    ws2["A2"] = f"数据来源：{ctx['source']}；{ctx['n']} 人"
    ws2["A2"].font = Font(size=9, color="808080")
    for col, w in (("A", 18), ("B", 16), ("C", 34), ("D", 46)):
        ws2.column_dimensions[col].width = w

    rows = [
        ("城市", ctx["city"], "", ""),
        ("缴费基数方式", ctx["mode_text"], "", "低于下限按下限、高于上限按上限；表里有「社保基数」列就按它算"),
        ("基数下限 / 上限", f"{ctx['lo']:,.0f} / {ctx['hi']:,.0f}", "元/月",
         "各省市每年公布一次，通常年中调整"),
        ("公积金比例", f"个人 {ctx['fund'][0]:g}% / 单位 {ctx['fund'][1]:g}%", "",
         "公积金比例在当地区间内由单位确定，补充公积金另算"),
        ("人数", ctx["n"], "人", "工资表里能算出工资的行数"),
        ("应发工资合计", ctx["totals"]["salary"], "元/月", "税前、扣个人部分之前"),
        ("个人扣款合计", ctx["totals"]["pt"], "元/月", "养老 + 医疗 + 失业 + 公积金（个人部分）"),
        ("员工到手合计", ctx["totals"]["net"], "元/月", "应发 − 个人扣款，未扣个税和其他扣款"),
        ("单位缴费合计", ctx["totals"]["ct"], "元/月", "五险 + 公积金（单位部分）"),
        ("单位用工成本合计", ctx["totals"]["cost"], "元/月", "应发工资 + 单位缴费"),
        ("单位缴费占工资", ctx["totals"]["ct_rate"], "%", "单位缴费 ÷ 应发工资"),
        ("单位成本占工资", ctx["totals"]["cost_rate"], "%", "用工成本 ÷ 应发工资"),
    ]
    r = 4
    for name, val, unit, note in rows:
        ws2.cell(r, 1, name).font = Font(bold=True)
        c = ws2.cell(r, 2, val)
        if isinstance(val, float) and unit == "%":
            c.number_format = "0.0%"
        elif isinstance(val, (int, float)) and unit == "元/月":
            c.number_format = money
        ws2.cell(r, 3, unit)
        ws2.cell(r, 4, note)
        r += 1

    r += 1
    ws2.cell(r, 1, "说明").font = Font(bold=True)
    r += 1
    for line in ctx["notes"]:
        c = ws2.cell(r, 1, "· " + line)
        c.alignment = Alignment(wrap_text=False)
        r += 1
    r += 1
    ws2.cell(r, 1, DISCLAIM).font = Font(size=9, color="C00000")

    # 费率表
    ws3 = wb.create_sheet("费率表")
    ws3["A1"] = f"{ctx['city']}费率表（按险种拆开，配合「逐人明细」看）"
    ws3["A1"].font = Font(bold=True, size=12)
    heads = ["险种", "缴费基数", "个人比例", "单位比例", "个人金额合计（元）", "单位金额合计（元）"]
    for j, h in enumerate(heads, 1):
        c = ws3.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([10, 12, 10, 10, 18, 18], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    r = 4
    items = totals_of_items(res)
    for item in ITEMS + ["公积金"]:
        if item == "公积金":
            base_txt, pp, cp = "公积金基数", ctx["fund"][0], ctx["fund"][1]
        else:
            base_txt, pp, cp = "社保基数", CITIES[ctx["city"]]["rates"][item][0], CITIES[ctx["city"]]["rates"][item][1]
        ws3.cell(r, 1, item)
        ws3.cell(r, 2, base_txt)
        ws3.cell(r, 3, f"{pp:g}%")
        ws3.cell(r, 4, f"{cp:g}%")
        c = ws3.cell(r, 5, items[item][0])
        c.number_format = money
        c = ws3.cell(r, 6, items[item][1])
        c.number_format = money
        r += 1
    ws3.cell(r, 1, "合计").font = Font(bold=True)
    c = ws3.cell(r, 5, ctx["totals"]["pt"])
    c.number_format = money
    c.font = Font(bold=True)
    c = ws3.cell(r, 6, ctx["totals"]["ct"])
    c.number_format = money
    c.font = Font(bold=True)
    r += 2
    for line in [f"缴费基数下限 {ctx['lo']:,.0f} 元、上限 {ctx['hi']:,.0f} 元（元/月）。",
                 "比例是脚本内置的示例口径，各项细则（大病、地方附加、阶段性降费）会变。",
                 DISCLAIM]:
        ws3.cell(r, 1, line).font = Font(size=9, color="C00000" if line == DISCLAIM else "404040")
        r += 1
    wb.save(str(out))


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
        for i, row in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(row):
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


def write_docx(out, res, ctx):
    t = ctx["totals"]
    d = Doc()
    d.p("用工成本测算", 20, "黑体", True, center=True, after=2)
    d.p(f"{ctx['city']}　｜　{t['n']} 人　｜　{ctx['mode_text']}　｜　数据来源：{ctx['source']}",
        9.5, color=(110, 110, 110), center=True, after=10)

    d.h("一、口径和假设")
    for line in [
        f"城市：{ctx['city']}；缴费基数下限 {ctx['lo']:,.0f} 元、上限 {ctx['hi']:,.0f} 元（元/月）。",
        f"基数方式：{ctx['mode_text']}。" + ("表里有「社保基数」「公积金基数」的，按表里的数（同样夹在上下限之间）。"
                                       if ctx["has_base_col"] else "表里没有基数列，按工资算。"),
        f"公积金：个人 {ctx['fund'][0]:g}%、单位 {ctx['fund'][1]:g}%，基数同社保基数口径。",
        "计算范围：养老、医疗、失业、工伤、生育五项社会保险和个人住房公积金；单位缴的部分不进工资，单独算成本。",
        "没算：个税、补充医疗、企业年金、残保金、工会经费、经济补偿、招聘和培训费用、外包和劳务派遣。",
        "所有金额是元/月，按工资表里的数逐人算，四舍五入到分。",
    ]:
        d.p("· " + line, 10.5, after=2)

    d.h("二、汇总")
    pt_pct = (t["pt"] / t["salary"] * 100) if t["salary"] else None
    ct_pct = (t["ct"] / t["salary"] * 100) if t["salary"] else None
    d.table(["项目", "金额（元/月）", "说明"],
            [["应发工资合计", fmt2(t["salary"]), "税前工资，扣个人部分之前"],
             ["个人扣款合计", fmt2(t["pt"]), f"占工资 {fmt_pct(pt_pct)}"],
             ["员工到手合计", fmt2(t["net"]), "应发 − 个人扣款，未扣个税"],
             ["单位缴费合计", fmt2(t["ct"]), f"占工资 {fmt_pct(ct_pct)}"],
             ["单位用工成本合计", fmt2(t["cost"]), f"是工资的 {fmt_pct(100 + ct_pct if ct_pct is not None else None)}"]],
            [5.0, 4.2, 7.0])
    d.p(f"一共 {t['n']} 人：每人每月单位平均要多掏 {fmt2(t['ct'] / t['n'])} 元的社保公积金，"
        f"人均用工成本 {fmt2(t['cost'] / t['n'])} 元。", 10.5, after=2)

    d.h("三、每个人的成本")
    rows = []
    for x in res:
        rows.append([x["name"], fmt2(x["salary"]), fmt2(x["base"]), fmt2(x["pt"]),
                     fmt2(x["ct"]), fmt2(x["cost"]), fmt2(x["net"]), remark_of(x)])
    rows.append(["合计", fmt2(t["salary"]), "—", fmt2(t["pt"]), fmt2(t["ct"]),
                 fmt2(t["cost"]), fmt2(t["net"]), ""])
    d.table(["姓名", "应发工资", "社保基数", "个人扣款", "单位缴费", "单位成本", "到手", "备注"],
            rows, [1.8, 2.0, 1.9, 2.0, 2.0, 2.0, 1.9, 2.6], size=8.5)
    d.hint("单位成本 = 应发工资 + 单位缴费。到手 = 应发工资 − 个人扣款，还没扣个税。"
           + (f"这次按下限缴 {t['clamp_lo']} 人、按上限缴 {t['clamp_hi']} 人。" if (t["clamp_lo"] or t["clamp_hi"]) else ""))

    d.h("四、和员工到手的关系")
    for line in ctx["net_lines"]:
        d.p("· " + line, 10.5, after=3)

    d.h("五、要核实的数")
    for line in ctx["verify"]:
        d.p("· " + line, 10.5, after=2)

    d.p()
    d.hint(DISCLAIM)
    d.save(out)


# ---------- 命令 ----------

def cmd_calc(a):
    f = hk.need_file(a.file)
    city = resolve_city(a.city)
    mode = parse_base(a.base)
    fpair = fund_pair(a.fund, city)
    rows, sheet = read_rows(f, a.sheet)
    hrow, cols = find_header(rows)
    if hrow is None or not cols:
        raise hk.UserError("没找到表头：第一行写「姓名」「应发工资」，第二行开始写每个人的数")
    if "salary" not in cols:
        names = "、".join(str(h) for h in rows[hrow] if str(h or "").strip())[:120]
        raise hk.UserError(f"没认出工资列。表头是：{names}。把工资那列的表头改成「应发工资」「工资」或「月薪」再跑")
    people, bad = parse_people(rows, hrow, cols)
    if not people:
        raise hk.UserError("工资列没读到数字：如果表里是公式，先用 Excel 或 WPS 打开、另存一次再跑")
    res = [calc_person(p, city, mode, fpair) for p in people]
    t = totals_of(res, mode)
    headers = rows[hrow]

    print(f"读到：{f.name}（sheet：{sheet}，表头第 {hrow + 1} 行）")
    print("认出：" + "　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in
                              ("name", "salary", "social_base", "fund_base") if r in cols)
          + ("" if "name" in cols else "　（没有姓名列，用行号代替）"))
    print(f"城市：{city}　基数：{base_mode_text(mode, fpair)}　"
          f"下限 {CITIES[city]['lo']:,.0f} / 上限 {CITIES[city]['hi']:,.0f}")
    print(f"公积金：个人 {fpair[0]:g}% / 单位 {fpair[1]:g}%　人数：{t['n']}"
          + (f"（跳过 {len(bad)} 行没工资的）" if bad else ""))
    print(f"应发工资合计：{fmt2(t['salary'])} 元/月\n")

    print("== 逐人 ==")
    body = [[x["name"], fmt2(x["salary"]), fmt2(x["base"]), fmt2(x["pt"]), fmt2(x["ct"]),
             fmt2(x["cost"]), fmt2(x["net"])] for x in res]
    body.append(["合计", fmt2(t["salary"]), "—", fmt2(t["pt"]), fmt2(t["ct"]), fmt2(t["cost"]), fmt2(t["net"])])
    print_table(["姓名", "应发工资", "社保基数", "个人扣款", "单位缴费", "单位成本", "到手*"], body)
    print("*到手 = 应发工资 − 个人社保公积金，未扣个税。")

    print("\n== 汇总 ==")
    print(f"· 个人扣款合计 {fmt2(t['pt'])}（占工资 {fmt_pct(t['pt'] / t['salary'] * 100 if t['salary'] else None)}）"
          f"，员工到手合计 {fmt2(t['net'])}。")
    print(f"· 单位缴费合计 {fmt2(t['ct'])}（占工资 {fmt_pct(t['ct_rate'] * 100 if t['ct_rate'] is not None else None)}），"
          f"单位用工成本合计 {fmt2(t['cost'])}（是工资的 {fmt_pct(t['cost_rate'] * 100 if t['cost_rate'] is not None else None)}）。")
    print(f"· 人均：单位缴费 {fmt2(t['ct'] / t['n'])}，用工成本 {fmt2(t['cost'] / t['n'])}。")
    if t["clamp_lo"] or t["clamp_hi"]:
        print(f"· 缴费基数被上下限调整：按下限 {t['clamp_lo']} 人、按上限 {t['clamp_hi']} 人（明细里有备注）。")

    per_pct = sum(CITIES[city]["rates"][i][0] for i in ITEMS) + fpair[0]
    com_pct = sum(CITIES[city]["rates"][i][1] for i in ITEMS) + fpair[1]
    net_lines = [
        "员工到手（税前口径）= 应发工资 − 个人社保 − 个人公积金 − 个税 − 其他扣款（餐费、住宿、借款）。"
        "表里的「到手」只扣了社保和公积金，还没扣个税。",
        f"单位掏的钱 = 应发工资 + 单位社保公积金。在这个城市的费率下，工资每多发 1,000 元"
        f"（基数还没顶到上限时），单位大约多花 {1000 * (1 + com_pct / 100):,.0f} 元，"
        f"员工到手大约多 {1000 * (1 - per_pct / 100):,.0f} 元。",
        f"个人合计比例 {per_pct:g}%、单位合计比例 {com_pct:g}%；比例随险种和基数变，不是固定值。",
        "工资低于下限时，单位和个人都按下限缴，个人扣款占工资的比例会明显偏高（到手看起来少一截）；"
        "高于上限时只按上限缴，超出部分不缴，占比反而被摊薄。",
        "缴费基数每年调整一次（多数城市在年中），同一份工资，基数一换，扣款和单位成本都会变；"
        "做预算要写清用的是哪一年的上下限。",
    ]
    verify = [
        f"费率、上下限：本表按{city}的内置口径算；各地每年公布一次，"
        "以当地社保/公积金中心当年公布的为准（人社会有年度通知，公积金中心另有缴存比例通知）。",
        "工伤保险费率按行业类别浮动（一类到八类，差别很大），本表取了一个基准值，要按单位实际的行业类别核。",
        f"公积金比例在当地区间内由单位定（常见 5%–12%），本表按个人 {fpair[0]:g}% / 单位 {fpair[1]:g}% 算；"
        "有补充公积金的要另加。",
        "医疗是否含地方附加、大病医疗、长期护理；失业、工伤有没有阶段性降费或减免，都要看当年通知。",
        "基数申报口径：新入职按首月工资、老员工按上年月平均工资、还是按当月应发，各地要求不同。",
        "单位有没有社保补贴、稳岗返还、残保金减免；这些不进个人工资，但会改变实际用工成本。",
        "个税没算：到手还要再扣个税（专项附加扣除、年终奖单独计税都会影响）。",
        "人数口径：实习生、退休返聘、非全日制、外包和劳务派遣通常不按这套缴，确认名单里没有这些人。",
    ]

    meta = [f"{f.name}（sheet：{sheet}）", f"{city}，{t['n']} 人",
            f"基数方式：{base_mode_text(mode, fpair)}", "金额单位：元/月"]
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx_out = hk.new_path(outdir / "社保测算.xlsx")
    docx_out = hk.new_path(outdir / "用工成本.docx")
    ctx = {"city": city, "mode_text": base_mode_text(mode, fpair), "lo": CITIES[city]["lo"],
           "hi": CITIES[city]["hi"], "fund": fpair, "totals": t, "n": t["n"], "source": f"{f.name}（sheet：{sheet}）",
           "has_base_col": "social_base" in cols or "fund_base" in cols,
           "per_pct": per_pct, "ct_pct": com_pct, "cost_pct": 100 + com_pct,
           "net_lines": net_lines, "verify": verify, "notes": meta}
    write_xlsx(xlsx_out, res, ctx)
    write_docx(docx_out, res, ctx)

    print("\n已出：")
    print(f"  {xlsx_out}")
    print(f"  {docx_out}")
    print("\n下一步：先按《用工成本.docx》第五部分把费率和上下限核一遍，再拿去报价、做预算；")
    print("要汇报 PPT，把这份测算交给 hopkit-report-ppt。")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    f = hk.need_file(a.file)
    rows, sheet = read_rows(f, a.sheet)
    hrow, cols = find_header(rows)
    if hrow is None or not cols:
        print(f"检查：{f.name}")
        print("\n✘ 没找到表头：第一行写「姓名」「应发工资」，第二行开始写每个人的数。")
        return 0
    headers = rows[hrow]
    people, bad = parse_people(rows, hrow, cols)
    print(f"检查：{f.name}（sheet：{sheet}，表头第 {hrow + 1} 行，能算出工资的 {len(people)} 行）")
    print("认出的列：" + ("　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in
                                ("name", "salary", "social_base", "fund_base") if r in cols) or "一列都没认出来"))
    print()
    issues = []

    if hrow > 0:
        print(f"· 表头在第 {hrow + 1} 行，前面 {hrow} 行当作标题跳过了；两行表头合并成一行更稳。\n")

    if "salary" not in cols:
        issues.append(("✘", "没认出工资列",
                       "加一列工资，表头写「应发工资」「工资」「月薪」「税前工资」之一；写的是实发工资要先换算成应发。"))
    if "name" not in cols:
        issues.append(("⚠", "没认出姓名列",
                       "加一列「姓名」或「员工姓名」；没有也能算，但明细里只能用行号，核对时容易对错人。"))

    # 工资：空、非数字、负数
    data_rows = [i for i in range(hrow + 1, len(rows))
                 if rows[i] and any(c is not None and str(c).strip() != "" for c in rows[i])]
    if "salary" in cols:
        blank, nonnum, neg = [], [], []
        for rn in data_rows:
            r = rows[rn]
            v = cell(r, cols["salary"])
            first = next((str(c).strip() for c in r if c is not None and str(c).strip()), "")
            if re.match(r"^(合\s*计|总\s*计|小\s*计|平均|汇总)", first):
                continue
            if v is None or str(v).strip() == "":
                blank.append(rn + 1)
            elif to_num(v) is None:
                nonnum.append((rn + 1, str(v)[:12]))
            elif to_num(v) <= 0:
                neg.append(rn + 1)
        if blank:
            issues.append(("✘", f"工资列有 {len(blank)} 个空格子（第 "
                                 f"{'、'.join(str(x) for x in blank[:5])}{' 等' if len(blank) > 5 else ''} 行）",
                           "补上应发工资；确实没有工资的（离职、停薪留职）删掉这一行，或者备注里单独列，"
                           "别留空——空着这个人的测算就跳过了。"))
        if nonnum:
            issues.append(("✘", f"工资列有 {len(nonnum)} 个不是数字（第 "
                                 f"{'、'.join(str(x[0]) for x in nonnum[:5])} 行，如「{nonnum[0][1]}」）",
                           "去掉「元」「，」「—」「面议」这些字，只留数字；有「1.2万」这种写法的，"
                           "技能能认，但最好改成 12000。"))
        if neg:
            issues.append(("⚠", f"工资列有 {len(neg)} 个小于等于 0（第 {'、'.join(str(x) for x in neg[:5])} 行）",
                           "确认是 0 元工资（停薪）还是写错了；0 元也会按下限产生单位缴费。"))
    if not people:
        issues.append(("✘", "一行工资都没算出来", "先按上面的提示把工资列改好，再跑 check。"))

    # 城市、费率、上下限
    if a.city is None:
        issues.append(("·", "没指定城市，跳过费率和上下限检查",
                       f"加 --city 检查一次，比如 --city 上海；可选 {CITY_LIST}。"))
    else:
        k = city_key(a.city)
        city = k if k in CITIES else CITY_ALIAS.get(k)
        if city is None:
            issues.append(("✘", f"城市「{a.city}」不支持",
                           f"内置城市：{CITY_LIST}。要别的城市，在脚本 CITIES 里照格式加一条"
                           "（上下限 + 各险种个人/单位比例），或者手工按当地公布数算。"))
        else:
            d = CITIES[city]
            print(f"城市：{city}　基数下限 {d['lo']:,.0f} / 上限 {d['hi']:,.0f}　"
                  f"个人合计 {sum(d['rates'][i][0] for i in ITEMS) + d['fund'][0]:g}%　"
                  f"单位合计 {sum(d['rates'][i][1] for i in ITEMS) + d['fund'][1]:g}%\n")
            for role, label in (("social_base", "社保基数"), ("fund_base", "公积金基数")):
                if role not in cols:
                    continue
                out = [(p["row"], p[role]) for p in people
                       if p.get(role) is not None and (p[role] < d["lo"] or p[role] > d["hi"])]
                if out:
                    issues.append(("⚠", f"{label}有 {len(out)} 个超出上下限（第 "
                                         f"{'、'.join(str(x[0]) for x in out[:5])} 行，"
                                         f"如 {out[0][1]:,.0f} 元）",
                                   f"{city}的上下限是 {d['lo']:,.0f}–{d['hi']:,.0f}：低于下限的会按下限缴，"
                                   "高于上限的按上限缴。如果这些数本来就想这么报，可以不改；"
                                   "如果是填错了，改回正确基数，否则扣款和成本都会算偏。"))
            low = [p for p in people if p["salary"] < d["lo"]]
            high = [p for p in people if p["salary"] > d["hi"]]
            if low:
                issues.append(("·", f"{len(low)} 人工资低于下限 {d['lo']:,.0f}（"
                                     f"{'、'.join(x['name'] for x in low[:5])}）",
                               "这些人会按下限缴，个人扣款占工资的比例偏高；如果其中有实习生、退休返聘、"
                               "非全日制，确认他们是不是本来就不按这套缴。"))
            if high:
                issues.append(("·", f"{len(high)} 人工资高于上限 {d['hi']:,.0f}（"
                                     f"{'、'.join(x['name'] for x in high[:5])}）",
                               "超出部分不缴，按上限缴。做用工成本预算时别按工资乘比例，会算高。"))

    if a.fund is not None:
        v = to_num(str(a.fund).replace("%", ""))
        if v is None or v < 0 or v > 100:
            issues.append(("✘", f"--fund「{a.fund}」不是比例数字", "写 7 表示 7%，不要写「7%」以外的字。"))
        elif v < 3 or v > 12:
            issues.append(("⚠", f"公积金比例 {v:g}% 超出常见范围 5%–12%",
                           "确认当地政策：多数城市单位可在 5%–12% 之间选，超过要单独申请或属于补充公积金。"))

    # 重名
    names = [p["name"] for p in people if not p["name"].startswith("第 ")]
    dup = sorted({n for n in names if names.count(n) > 1})
    if dup:
        issues.append(("⚠", f"有重名：{'、'.join(dup[:5])}",
                       "重名的加个工号或部门区分（比如「张伟(销售)」），否则明细里分不清谁是谁。"))

    # 单位像不像元
    if people:
        med = statistics.median([p["salary"] for p in people])
        if 0 < med < 500:
            issues.append(("⚠", f"工资中位数只有 {med:,.0f}，像是按「千元」或「万元」记的",
                           "工资列统一改成元（比如 1.2 万写成 12000），否则基数判断和成本全错。"))

    if "social_base" not in cols and "fund_base" not in cols:
        issues.append(("·", "没有基数列，按工资算缴费基数",
                       "如果公司按固定基数申报（不按实际工资），加一列「社保基数」写上申报数，测算才和实际一致。"))

    for lv, title, fix in issues:
        print(f"{lv} {title}")
        print(f"   怎么补：{fix}\n")
    if not issues:
        print("✔ 没查出明显问题，可以直接 calc。")
    else:
        n_bad = sum(1 for x in issues if x[0] == "✘")
        print(f"共 {len(issues)} 条：✘ {n_bad} 条必须先改，其余留意。"
              f"改完再跑：calc {f.name} --city {a.city or '上海'}")
    return 0


SAMPLE = [
    ("张伟", 12000, None, None, "按工资缴"),
    ("李娜", 8500, None, None, "刚入职，按工资缴"),
    ("王强", 32000, None, 20000, "公积金按 20000 缴"),
    ("陈静", 45000, None, None, "高于上限，按上限缴"),
    ("刘洋", 6000, None, None, "低于下限，按下限缴"),
    ("赵敏", 15000, 15000, None, "社保基数单独申报"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "工资示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "工资表"
    ws["A1"] = "示例公司 2025 年 12 月工资表（数字是编的，只用来试 calc / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["姓名", "应发工资（元）", "社保基数（元）", "公积金基数（元）", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if 2 <= j <= 4:
                c.number_format = "#,##0"
    for j, w in enumerate([10, 14, 14, 16, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(out))
    print(f"已存：{out}")
    print("6 个人，按上海口径试跑；里面故意放了两种要按上下限处理的情况：")
    print("  · 刘洋 6,000 低于上海下限 7,384 → 按下限缴")
    print("  · 陈静 45,000 高于上海上限 36,921 → 按上限缴")
    print("  另外王强填了公积金基数、赵敏填了社保基数，用来看这两列怎么认。")
    print("\n接着跑：check 工资示例.xlsx --city 上海　和　calc 工资示例.xlsx --city 上海")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读工资表、能写测算 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写《用工成本.docx》")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print(f"内置城市 {len(CITIES)} 个：{CITY_LIST}")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("费率和上下限随政策调整，以当地社保/公积金中心当年公布为准。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="si.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("calc", help="按城市费率逐人算，出《社保测算.xlsx》和《用工成本.docx》")
    c.add_argument("file")
    c.add_argument("--city", help="城市：上海、北京、深圳、杭州、成都、广州")
    c.add_argument("--base", help="缴费基数：实际（默认）/ 下限 / 上限 / 一个数字（元）")
    c.add_argument("--fund", help="公积金比例%（个人和单位同比例），不写用城市默认值")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="工资表检查：缺列、工资非数字、城市不支持、基数越界")
    c.add_argument("file")
    c.add_argument("--city", help="按这个城市查上下限（不写就跳过）")
    c.add_argument("--fund", help="按这个公积金比例检查")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="造一份 6 人的示例工资表")
    c.add_argument("--out")
    return hk.run(p, {"calc": cmd_calc, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
