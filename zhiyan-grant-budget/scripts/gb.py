"""科研项目预算助手：读预算表（科目、明细、金额、测算依据）和支出/决算表（科目、金额、日期），
按可改的校验规则（设备费占直接费比例、间接费用比例、劳务费、专家咨询费标准等）核比例，
算各科目的执行率、余额和预计超支，出《科研项目预算表.xlsx》（预算、校验清单、执行率、月度趋势、
决算对比）和《预算说明.md》。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("比例规则来自工作簿里的「校验规则」表，没有就按内置默认规则；规则上限、专家咨询费标准"
            "以项目批复书和本单位科研经费管理办法为准。预算和支出只按表里的数算，不改用户的数。")

HEAD_FILL = "DCE6F1"
WARN_FILL = "FFF2CC"
BAD_FILL = "F8CBAD"
OK_FILL = "E2EFDA"

EXCLUDE = ("合计", "小计", "总计", "汇总", "总预算")
SUBTOTAL_NAMES = ("直接费", "直接费用", "直接成本", "直接费用合计", "直接经费")

FW = str.maketrans("０１２３４５６７８９．，／－：％　", "0123456789.,/-:% ")
EXCEL_EPOCH = datetime(1899, 12, 30)
SERIAL_MIN, SERIAL_MAX = 20000, 80000

FIELD_CN = {"subject": "科目", "detail": "明细", "amount": "金额", "basis": "测算依据",
            "date": "日期", "memo": "摘要"}

BUDGET_ALIASES = {
    "subject": ("科目", "预算科目", "支出科目", "费用科目", "科目名称", "类别", "经费科目"),
    "detail": ("明细", "明细项", "明细内容", "具体内容", "项目内容", "支出内容", "测算明细",
               "内容", "费用明细"),
    "amount": ("金额", "预算金额", "预算数", "经费", "预算（元）", "金额（元）", "合计金额"),
    "basis": ("测算依据", "依据", "测算说明", "计算依据", "依据说明", "测算过程", "测算方法"),
}
BUDGET_ORDER = ["subject", "detail", "amount", "basis"]

EXPENSE_ALIASES = {
    "subject": ("科目", "支出科目", "费用科目", "预算科目", "科目名称", "类别", "经费科目"),
    "amount": ("金额", "已支出", "支出金额", "实际支出", "发生额", "决算金额", "付款金额",
               "支出（元）", "金额（元）"),
    "date": ("日期", "支出日期", "发生日期", "付款日期", "报销日期", "记账日期", "时间"),
    "memo": ("摘要", "说明", "备注", "用途", "事项", "凭证号", "单据号"),
}
EXPENSE_ORDER = ["subject", "amount", "date", "memo"]

RULE_ALIASES = {
    "code": ("规则编号", "编号", "序号", "代码", "代号"),
    "name": ("规则", "规则名称", "校验项", "检查项", "指标"),
    "subject": ("适用科目", "科目", "对象", "适用对象"),
    "base": ("基数", "计算基数", "分母", "对比基数"),
    "limit": ("上限", "标准", "限值", "比例上限", "限额"),
    "unit": ("单位", "计量单位", "类型"),
    "note": ("说明", "依据", "备注", "口径"),
}
RULE_ORDER = ["code", "name", "subject", "base", "limit", "unit", "note"]

INFO_KEYS = {
    "项目名称": "name", "项目名": "name", "课题名称": "name", "项目标题": "name",
    "项目编号": "code", "课题编号": "code", "项目号": "code", "项目编码": "code",
    "起始日期": "start", "开始日期": "start", "项目起始日": "start", "项目开始日期": "start",
    "开始时间": "start",
    "结束日期": "end", "终止日期": "end", "项目结束日期": "end", "项目截止日期": "end",
    "结束时间": "end",
    "总预算": "total", "批复总预算": "total", "批复金额": "total", "预算总额": "total",
    "项目总预算": "total", "批复经费": "total",
    "承担单位": "org", "项目负责人": "owner", "负责人": "owner",
}

CATS = [
    ("专家咨询费", ("专家", "咨询", "评审费")),
    ("劳务费", ("劳务", "人员费", "研究生", "临时人员", "外聘")),
    ("测试化验加工费", ("测试", "化验", "加工", "检测", "试验")),
    ("燃料动力费", ("燃料", "动力", "水电", "能源")),
    ("差旅费", ("差旅", "出差", "交通费", "住宿")),
    ("会议费", ("会议",)),
    ("国际合作与交流费", ("国际合作", "合作交流", "出国", "国际交流")),
    ("出版/文献/信息传播/知识产权事务费", ("出版", "文献", "知识产权", "版面", "信息传播",
                                          "专利", "论文")),
    ("设备费", ("设备", "仪器", "装置", "硬件")),
    ("材料费", ("材料", "耗材", "试剂", "元器件")),
    ("间接费用", ("间接", "管理费", "绩效", "公用经费")),
]
SHORT = {"出版/文献/信息传播/知识产权事务费": "出版/文献/知识产权费",
         "测试化验加工费": "测试化验加工费", "国际合作与交流费": "国际合作与交流费"}

DEFAULT_RULES = [
    {"code": "R1", "name": "设备费占直接费比例上限", "kind": "ratio", "subject": "设备费",
     "base": "直接费", "limit": 0.40, "unit": "%",
     "note": "设备购置类一般不超过直接费的 40%，超过要单独说明必要性"},
    {"code": "R2", "name": "间接费用占直接费比例上限", "kind": "ratio", "subject": "间接费用",
     "base": "直接费", "limit": 0.20, "unit": "%",
     "note": "按直接费用扣除设备购置费后分段计提（500 万元以下 20%、500–1000 万元 15%、"
             "1000 万元以上 13%），这里按 20% 兜底，按本单位办法改"},
    {"code": "R3", "name": "劳务费占总预算比例上限", "kind": "ratio", "subject": "劳务费",
     "base": "总预算", "limit": 0.30, "unit": "%",
     "note": "劳务费只能发给没有工资性收入的人员（研究生、临时聘用人员），比例按本单位办法填"},
    {"code": "R4", "name": "专家咨询费占总预算比例上限", "kind": "ratio", "subject": "专家咨询费",
     "base": "总预算", "limit": 0.05, "unit": "%",
     "note": "咨询费按人次计，不能发给项目组成员"},
    {"code": "R5", "name": "专家咨询费标准", "kind": "rate", "subject": "专家咨询费",
     "base": "", "limit": 1500, "unit": "元/人天",
     "note": "高级职称 1500 元/人天、其他专家 900 元/人天；从测算依据里认「N 人 × M 天」，认不出不核"},
    {"code": "R6", "name": "差旅费占总预算比例上限", "kind": "ratio", "subject": "差旅费",
     "base": "总预算", "limit": 0.10, "unit": "%",
     "note": "按单位差旅费管理办法据实列支"},
    {"code": "R7", "name": "预算合计不超过批复总预算", "kind": "total", "subject": "",
     "base": "", "limit": None, "unit": "元",
     "note": "合计超过批复金额的，评审会被打回；批复金额读「项目信息」表"},
]

KINDS = [
    ("blank_subject", "✘", "科目空着"),
    ("amount", "✘", "金额不是数字或空着"),
    ("negative", "✘", "金额是负数"),
    ("total", "✘", "合计对不上"),
    ("subtotal", "⚠", "直接费小计对不上"),
    ("exp_amount", "✘", "支出金额不是数字或空着"),
    ("exp_date", "✘", "支出日期认不出"),
    ("early", "✘", "支出日期在项目起始日之前"),
    ("late", "⚠", "支出日期在项目结束日之后"),
    ("unknown", "⚠", "支出科目不在预算表里"),
    ("info", "⚠", "项目起止日期没读到"),
]

# ---------- 通用小工具 ----------

def sval(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def norm(s):
    t = str(s or "").replace("\n", "").replace("\r", "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t).lower().replace("*", "").replace("＊", "")


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    k = max(0, n - dw(s))
    return (" " * k + s) if right else (s + " " * k)


def print_table(head, rows, right=()):
    widths = [max([dw(h)] + [dw(r[i]) if i < len(r) else 0 for r in rows])
              for i, h in enumerate(head)]
    print("  ".join(pad(h, w) for h, w in zip(head, widths)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(r[i] if i < len(r) else "", widths[i], i in right)
                        for i in range(len(head))))


def num(x, nd=2):
    if x is None:
        return ""
    v = round(float(x), nd)
    if v == int(v):
        return str(int(v))
    return f"{v:.{nd}f}".rstrip("0").rstrip(".")


def money(x):
    if x is None:
        return ""
    return f"{float(x):,.2f}"


def fmt_pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def clip(s, n):
    s = str(s or "")
    return s if dw(s) <= n else s[:max(1, n - 1)] + "…"


def short(cat):
    return SHORT.get(cat, cat)


def category(subject):
    s = norm(subject)
    if not s:
        return "（未填科目）"
    for name, keys in CATS:
        if any(k in s for k in keys):
            return name
    return str(subject).strip()


def is_direct(cat):
    return cat != "间接费用"


# ---------- 日期和金额 ----------

def parse_date(v):
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        f = float(v)
        if SERIAL_MIN <= f <= SERIAL_MAX:
            return (EXCEL_EPOCH + timedelta(days=f)).date()
        if 19000101 <= int(f) <= 20991231:
            s = str(int(f))
            try:
                return date(int(s[:4]), int(s[4:6]), int(s[6:]))
            except ValueError:
                return None
        return None
    s = str(v).strip().translate(FW).strip()
    if not s:
        return None
    s = s.split("T")[0].split(" ")[0]
    m = re.fullmatch(r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?", s)
    if not m:
        m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})", s)
        if not m:
            return None
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def to_amount(v, wan=False):
    """返回 (金额, 认不认得出)。"""
    if v is None:
        return None, True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        x = float(v)
        return (x * 10000 if wan else x), True
    s = str(v).strip().translate(FW)
    if not s:
        return None, True
    has_wan = wan or ("万" in s)
    s = s.replace(",", "").replace("，", "")
    s = re.sub(r"(人民币|万元|万|元|¥|￥)", "", s).strip()
    try:
        x = float(s)
    except ValueError:
        return None, False
    return (x * 10000 if has_wan else x), True


def to_limit(v, unit=""):
    s = str(v if v is not None else "").strip().translate(FW)
    if not s:
        return None
    u = norm(unit)
    pct = "%" in s or "％" in s or "%" in unit or "比例" in u
    s = s.replace("%", "").replace("％", "").replace(",", "").replace("元", "")
    s = s.replace("人天", "").replace("/", "").strip()
    try:
        x = float(s)
    except ValueError:
        return None
    if pct and x > 1:
        x = x / 100.0
    return x


def month_start(d):
    return date(d.year, d.month, 1)


def month_add(d, n):
    y, m = d.year, d.month - 1 + n
    y += m // 12
    m = m % 12 + 1
    return date(y, m, 1)


def months_between(a, b):
    """含首含尾的月数（a、b 是日期）。"""
    return max(0, (b.year - a.year) * 12 + (b.month - a.month) + 1)


# ---------- 读表 ----------

def read_sheets(f):
    if f.suffix.lower() == ".csv":
        raw = f.read_bytes()
        text = None
        for enc in ("utf-8-sig", "gb18030", "utf-8"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                pass
        if text is None:
            text = raw.decode("utf-8", "replace")
        return [(f.stem, [list(r) for r in csv.reader(io.StringIO(text))])]

    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx、.xlsm、.csv")
    out = [(nm, [list(r) for r in wb[nm].iter_rows(values_only=True)]) for nm in wb.sheetnames]
    wb.close()
    return out


def match_headers(cells, aliases, order):
    found, used = {}, set()
    for j, raw in enumerate(cells):
        h = norm(raw)
        if not h:
            continue
        best, best_score, best_len = None, 0, 0
        for field in order:
            for a in aliases[field]:
                a = norm(a)
                if not a:
                    continue
                if h == a:
                    score = 3
                elif len(a) >= 2 and h.startswith(a):
                    score = 2
                elif len(a) >= 2 and a in h:
                    score = 1
                else:
                    continue
                if (score, len(a)) > (best_score, best_len):
                    best, best_score, best_len = field, score, len(a)
        if best and best not in found and j not in used:
            found[best] = j
            used.add(j)
    return found


def detect_header(rows, aliases, order, required):
    best = None
    for i, r in enumerate(rows[:15]):
        cols = match_headers(r, aliases, order)
        if not all(k in cols for k in required):
            continue
        score = len(cols) * 2
        if best is None or score > best[0]:
            best = (score, i, cols)
    return (best[1], best[2]) if best else None


def wan_units(rows, hrow, cols):
    out = {}
    for k, j in cols.items():
        h = ""
        if hrow < len(rows) and j < len(rows[hrow]):
            h = str(rows[hrow][j] or "")
        out[k] = "万" in h
    return out


def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


def load_info(sheets):
    for nm, rows in sheets:
        info = {}
        for r in rows:
            if not r:
                continue
            k = norm(cell(r, 0))
            if k in INFO_KEYS and len(r) > 1 and sval(cell(r, 1)):
                info[INFO_KEYS[k]] = sval(cell(r, 1))
        if len(info) >= 2:
            return info, nm
    return {}, None


def load_rules(sheets):
    for nm, rows in sheets:
        hit = detect_header(rows, RULE_ALIASES, RULE_ORDER, ("name", "limit"))
        if not hit:
            continue
        hrow, cols = hit
        rules, bad = [], []
        for i in range(hrow + 1, len(rows)):
            r = rows[i]
            if not any(sval(c) for c in r):
                continue
            name = sval(cell(r, cols.get("name")))
            if not name:
                continue
            unit = sval(cell(r, cols.get("unit")))
            lim = to_limit(cell(r, cols.get("limit")), unit)
            if lim is None:
                bad.append(f"第 {i + 1} 行「{name}」的上限读不出：" + sval(cell(r, cols.get("limit"))))
                continue
            u = norm(unit)
            if "人天" in u or "元/人" in u.replace("／", "/"):
                kind = "rate"
            elif "%" in str(unit) or "比例" in u:
                kind = "ratio"
            else:
                kind = "total"
            subj = sval(cell(r, cols.get("subject")))
            rules.append({
                "code": sval(cell(r, cols.get("code"))) or f"R{len(rules) + 1}",
                "name": name, "kind": kind,
                "subject": category(subj) if subj else "",
                "base": sval(cell(r, cols.get("base"))),
                "limit": lim, "unit": unit,
                "note": sval(cell(r, cols.get("note"))),
            })
        if rules:
            return rules, nm, bad
    return None, None, []


def pick_budget(sheets, skip, explicit=None):
    cands = []
    for nm, rows in sheets:
        if nm in skip:
            continue
        if explicit and nm != explicit:
            continue
        hit = detect_header(rows, BUDGET_ALIASES, BUDGET_ORDER, ("subject", "amount"))
        if not hit:
            continue
        hrow, cols = hit
        score = len(cols) * 2 + (3 if "detail" in cols else 0) + (3 if "basis" in cols else 0)
        if any(k in nm for k in ("预算", "编制", "经费")):
            score += 4
        if any(k in nm for k in ("支出", "决算", "报销", "执行")):
            score -= 4
        cands.append((score, nm, rows, hrow, cols))
    if explicit and not cands:
        raise hk.UserError(f"「{explicit}」这张表里没认出预算表的表头（至少要「科目」「金额」两列）")
    if not cands:
        raise hk.UserError("没认出预算表：第一行至少要写「科目」「金额」，再带上「明细」「测算依据」；"
                           "没有示例数据可以先跑 sample 造一份。")
    best = max(cands, key=lambda x: x[0])
    return best[1:]


def pick_expense(sheets, skip, explicit=None):
    cands = []
    for nm, rows in sheets:
        if nm in skip:
            continue
        if explicit and nm != explicit:
            continue
        hit = detect_header(rows, EXPENSE_ALIASES, EXPENSE_ORDER, ("subject", "amount", "date"))
        if not hit:
            continue
        hrow, cols = hit
        score = len(cols) * 2
        if any(k in nm for k in ("支出", "决算", "报销", "执行", "流水")):
            score += 4
        cands.append((score, nm, rows, hrow, cols))
    if explicit and not cands:
        raise hk.UserError(f"「{explicit}」这张表里没认出支出表的表头（至少要「科目」「金额」「日期」三列）")
    if not cands:
        return None
    best = max(cands, key=lambda x: x[0])
    return best[1:]


# ---------- 记录 ----------

def parse_budget(rows, hrow, cols):
    wan = wan_units(rows, hrow, cols)
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        subject = sval(cell(r, cols.get("subject")))
        detail = sval(cell(r, cols.get("detail")))
        raw = cell(r, cols.get("amount"))
        amount, ok = to_amount(raw, wan.get("amount", False))
        n = norm(subject)
        if any(x in n for x in EXCLUDE) and n:
            kind = "total"
        elif n in SUBTOTAL_NAMES:
            kind = "subtotal"
        else:
            kind = "item"
        out.append({"row": i + 1, "subject": subject, "cat": category(subject),
                    "detail": detail, "amount": amount, "amount_ok": ok,
                    "raw": raw, "basis": sval(cell(r, cols.get("basis"))),
                    "kind": kind})
    return out


def parse_expense(rows, hrow, cols):
    wan = wan_units(rows, hrow, cols)
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        subject = sval(cell(r, cols.get("subject")))
        if any(x in norm(subject) for x in EXCLUDE) and norm(subject):
            continue
        raw = cell(r, cols.get("amount"))
        amount, ok = to_amount(raw, wan.get("amount", False))
        raw_date = cell(r, cols.get("date"))
        d = parse_date(raw_date)
        out.append({"row": i + 1, "subject": subject, "cat": category(subject),
                    "amount": amount, "amount_ok": ok, "raw": raw,
                    "date": d, "raw_date": raw_date, "date_ok": d is not None,
                    "memo": sval(cell(r, cols.get("memo")))})
    return out


def agg_cats(rows):
    d = {}
    for r in rows:
        if r.get("amount") is None:
            continue
        d[r["cat"]] = d.get(r["cat"], 0.0) + r["amount"]
    return d


# ---------- 项目上下文 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = read_sheets(f)
    info, info_sheet = load_info(sheets)
    rules, rule_sheet, rule_bad = load_rules(sheets)
    skip = {x for x in (info_sheet, rule_sheet) if x}
    bname, brows, bhrow, bcols = pick_budget(sheets, skip, getattr(a, "sheet", None))

    if getattr(a, "expense", None):
        ef = hk.need_file(a.expense, ".xlsx", ".xlsm", ".csv")
        esheets = read_sheets(ef)
        einfo, einfo_sheet = load_info(esheets)
        pick = pick_expense(esheets, {einfo_sheet} if einfo_sheet else set(),
                            getattr(a, "expense_sheet", None))
        if pick is None:
            raise hk.UserError(f"{ef.name} 里没认出支出表：至少要「科目」「金额」「日期」三列")
        ename, erows, ehrow, ecols = pick
        esrc = f"{ef.name}（工作表「{ename}」）"
        if not info and einfo:
            info = einfo
    else:
        pick = pick_expense(sheets, skip, getattr(a, "expense_sheet", None))
        if pick is None:
            raise hk.UserError("没找到支出/决算表：在同一个工作簿里加一张「支出」表（科目、金额、日期），"
                               "或者把支出表另存一个文件，作为第二个参数传进来。")
        ename, erows, ehrow, ecols = pick
        esrc = f"{f.name}（工作表「{ename}」）"

    budget = parse_budget(brows, bhrow, bcols)
    expense = parse_expense(erows, ehrow, ecols)

    start = parse_date(getattr(a, "start", None)) if getattr(a, "start", None) else parse_date(info.get("start"))
    end = parse_date(getattr(a, "end", None)) if getattr(a, "end", None) else parse_date(info.get("end"))
    total_cap = None
    if getattr(a, "total", None) not in (None, ""):
        total_cap, _ = to_amount(getattr(a, "total"))
    elif info.get("total"):
        total_cap, _ = to_amount(info["total"])

    as_of = parse_date(getattr(a, "as_of", None)) if getattr(a, "as_of", None) else date.today()
    if end and as_of > end:
        as_of = end

    return {
        "src_b": f"{f.name}（工作表「{bname}」）", "src_e": esrc,
        "bhrow": bhrow, "ehrow": ehrow, "bcols": bcols, "ecols": ecols,
        "budget": budget, "expense": expense, "info": info,
        "rules": rules, "rule_sheet": rule_sheet, "rule_bad": rule_bad,
        "start": start, "end": end, "total_cap": total_cap, "as_of": as_of,
    }


def compute(ctx):
    items = [b for b in ctx["budget"] if b["kind"] == "item"]
    aggb = agg_cats(items)
    agge = agg_cats(ctx["expense"])
    total = sum(aggb.values())
    direct = sum(v for k, v in aggb.items() if is_direct(k))
    cats = list(dict.fromkeys(list(aggb) + list(agge)))
    cats.sort(key=lambda c: (-aggb.get(c, 0), c))
    start, end, as_of = ctx["start"], ctx["end"], ctx["as_of"]
    n_month = months_between(start, end) if (start and end) else 12
    if start:
        el = months_between(start, min(as_of, end) if end else as_of)
        el = max(1, min(el, n_month))
    else:
        el = 1
    progress = el / n_month if n_month else 0.0
    return {"aggb": aggb, "agge": agge, "total": total, "direct": direct,
            "cats": cats, "n_month": n_month, "elapsed": el, "progress": progress,
            "items": items}


# ---------- 规则校验 ----------

def person_days(text):
    s = str(text or "").translate(FW)
    m = re.search(r"(\d+)\s*(?:名|位|人)[^\d]{0,10}?(\d+(?:\.\d+)?)\s*天", s)
    if m:
        return int(m.group(1)) * float(m.group(2))
    m = re.search(r"(\d+(?:\.\d+)?)\s*天[^\d]{0,10}?(\d+)\s*(?:名|位|人)", s)
    if m:
        return float(m.group(1)) * int(m.group(2))
    return None


def eval_rules(ctx, cpt):
    rules = list(ctx["rules"] or DEFAULT_RULES)
    if ctx.get("total_cap") and not any(r.get("kind") == "total" for r in rules):
        rules.append(dict(DEFAULT_RULES[-1]))
        ctx["auto_total"] = True
    out = []
    for r in rules:
        kind, subj, limit = r["kind"], r.get("subject") or "", r["limit"]
        if kind == "total":
            cap = ctx.get("total_cap") if ctx.get("total_cap") is not None else r["limit"]
            if cap is None:
                continue
            actual = cpt["total"]
            out.append({**r, "base_name": "批复总预算", "base_amt": cap, "actual": actual,
                        "ok": actual <= cap + 1e-6,
                        "text": f"预算合计 {money(actual)} 元，批复 {money(cap)} 元，"
                                f"{'超出' if actual > cap else '在额度内'} {money(abs(actual - cap))} 元"})
            continue
        if kind == "rate":
            rows = [b for b in cpt["items"] if b["cat"] == subj and b["amount"]]
            rates, hits, npd = [], [], 0
            for b in rows:
                pd = person_days(b["basis"] + " " + b["detail"])
                if not pd:
                    continue
                npd += 1
                rate = b["amount"] / pd
                rates.append(rate)
                if rate > limit + 1e-6:
                    hits.append(f"第 {b['row']} 行「{clip(b['detail'] or b['subject'], 16)}」"
                                f"折 {num(rate)} 元/人天")
            if not npd:
                out.append({**r, "base_name": "", "base_amt": None, "actual": None, "ok": None,
                            "text": "测算依据里没写「N 人 × M 天」，没法核单价，人工核一遍"})
            else:
                worst = max(rates)
                out.append({**r, "base_name": "测算依据里的人天", "base_amt": None,
                            "actual": worst, "ok": not hits,
                            "text": f"{npd} 个明细折算单价最高 {num(worst)} 元/人天，上限 "
                                    f"{num(limit)}；" + ("、".join(hits) if hits else "都在标准内")})
            continue
        # ratio
        base_name = r.get("base") or "总预算"
        if "扣除设备" in norm(base_name):
            base_amt = cpt["direct"] - cpt["aggb"].get("设备费", 0)
            base_name = "直接费扣除设备费"
        elif "直接" in norm(base_name):
            base_amt = cpt["direct"]
            base_name = "直接费"
        else:
            base_amt = cpt["total"]
            base_name = "总预算"
        amt = cpt["aggb"].get(subj, 0.0)
        if not amt:
            out.append({**r, "base_name": base_name, "base_amt": base_amt, "actual": None,
                        "ok": None, "text": f"预算里没有「{subj}」，不适用"})
            continue
        actual = amt / base_amt if base_amt else None
        ok = actual is not None and actual <= limit + 1e-9
        out.append({**r, "base_name": base_name, "base_amt": base_amt, "actual": actual, "ok": ok,
                    "text": f"{subj} {money(amt)} 元，占{base_name} {money(base_amt)} 元的 "
                            f"{fmt_pct(actual)}，上限 {fmt_pct(limit)}"})
    return out


# ---------- 执行率 ----------

def execution(ctx, cpt):
    out = []
    for c in cpt["cats"]:
        b = cpt["aggb"].get(c, 0.0)
        e = cpt["agge"].get(c, 0.0)
        rate = (e / b) if b else None
        monthly = e / cpt["elapsed"] if e else 0.0
        projected = monthly * cpt["n_month"]
        over = (projected - b) if b else None
        if not b:
            risk = "预算外支出"
        elif over is not None and over > 0.005:
            risk = "高" if over / b >= 0.10 else "中"
        elif rate is not None and rate > cpt["progress"] + 0.20:
            risk = "中"
        else:
            risk = "低"
        out.append({"cat": c, "budget": b, "spent": e, "rate": rate, "balance": b - e,
                    "monthly": monthly, "projected": projected, "over": over, "risk": risk})
    b = cpt["total"]
    e = sum(cpt["agge"].values())
    rate = (e / b) if b else None
    monthly = e / cpt["elapsed"] if e else 0.0
    projected = monthly * cpt["n_month"]
    over = (projected - b) if b else None
    if over is not None and over > 0.005:
        risk = "高" if over / b >= 0.10 else "中"
    elif rate is not None and rate > cpt["progress"] + 0.20:
        risk = "中"
    else:
        risk = "低"
    total_row = {"cat": "合计", "budget": b, "spent": e, "rate": rate, "balance": b - e,
                 "monthly": monthly, "projected": projected, "over": over, "risk": risk}
    return out, total_row


# ---------- 检查 ----------

def audit(ctx, cpt):
    issues = []

    def add(kind, row, where, text, fix):
        issues.append({"kind": kind, "row": row, "where": where, "text": text, "fix": fix})

    for b in ctx["budget"]:
        if not b["subject"]:
            add("blank_subject", b["row"], "", "科目空着",
                "填上预算科目（设备费、材料费、测试化验加工费、差旅费、会议费、劳务费、"
                "专家咨询费、出版/文献费、间接费用），空着的这一行不会进任何科目")
        if not b["amount_ok"]:
            add("amount", b["row"], b["subject"],
                f"金额写的是「{clip(sval(b['raw']), 14)}」，不是数字",
                "改成数字（元），不要写「见附件」「待定」；单位是万元的在表头写「金额（万元）」")
        elif b["amount"] is None and b["kind"] == "item":
            add("amount", b["row"], b["subject"], "金额空着",
                "填上这一项的预算金额；还没定的先写 0，别留空")
        elif b["amount"] is not None and b["amount"] < 0:
            add("negative", b["row"], b["subject"], f"金额是 {money(b['amount'])} 元（负数）",
                "预算不能是负数；冲减项改成正数并在明细里写「冲减」，或者删掉这一行")

    items = [b for b in ctx["budget"] if b["kind"] == "item"]
    computed = sum(b["amount"] or 0 for b in items)
    for b in ctx["budget"]:
        if b["kind"] == "total" and b["amount"] is not None:
            if abs(b["amount"] - computed) > 0.01:
                diff = b["amount"] - computed
                add("total", b["row"], b["subject"],
                    f"表里「{b['subject']}」写的是 {money(b['amount'])} 元，"
                    f"下面各科目加起来是 {money(computed)} 元，"
                    f"表里{'多' if diff > 0 else '少'}算了 {money(abs(diff))} 元",
                    "改合计行或者补漏掉的科目明细，两边对上再出表")
        if b["kind"] == "subtotal" and b["amount"] is not None:
            d = sum(v for k, v in cpt["aggb"].items() if is_direct(k))
            if abs(b["amount"] - d) > 0.01:
                add("subtotal", b["row"], b["subject"],
                    f"「{b['subject']}」写的是 {money(b['amount'])} 元，各直接费科目加起来是 "
                    f"{money(d)} 元，差 {money(b['amount'] - d)} 元",
                    "直接费小计要等于下面各直接费科目之和，改小计或者补明细")

    start, end = ctx["start"], ctx["end"]
    if start is None or end is None:
        add("info", None, "", "「项目信息」表里没读到起始日期或结束日期",
            "在「项目信息」表里加两行：起始日期 2026-01-01、结束日期 2026-12-31；"
            "或者用 --start / --end 传进来，否则判断不了支出日期是不是在项目期外")
    for e in ctx["expense"]:
        if not e["amount_ok"]:
            add("exp_amount", e["row"], e["subject"],
                f"支出金额写的是「{clip(sval(e['raw']), 14)}」，不是数字",
                "改成数字（元）；一张凭证一行，金额不要带「元」「¥」以外的字")
        elif e["amount"] is not None and e["amount"] < 0:
            add("exp_amount", e["row"], e["subject"], f"支出金额是 {money(e['amount'])} 元（负数）",
                "支出不写负数；退款单独一行写正数并在摘要注明「冲减退款」")
        if not e["date_ok"]:
            add("exp_date", e["row"], e["subject"],
                "支出日期空着" if not sval(e["raw_date"]) else
                f"支出日期写的是「{clip(sval(e['raw_date']), 14)}」，认不出",
                "改成 2026-03-15 这样的年月日，或者用 Excel 日期格式；只写「3月15日」认不出")
        elif start and e["date"] < start:
            add("early", e["row"], e["subject"],
                f"支出日期 {e['date']:%Y-%m-%d} 早于项目起始日 {start:%Y-%m-%d}",
                "要么日期填错了（改成实际支付日），要么这笔不属于本项目（挪到别的项目）")
        elif end and e["date"] > end:
            add("late", e["row"], e["subject"],
                f"支出日期 {e['date']:%Y-%m-%d} 晚于项目结束日 {end:%Y-%m-%d}",
                "确认是不是结题后的收尾支出；跨年度的项目要把结束日期改成实际结题日")
        if e["cat"] not in cpt["aggb"]:
            add("unknown", e["row"], e["subject"],
                f"支出科目「{e['subject']}」在预算表里没有",
                "改成预算表里的科目名；确实要新增科目的，先走预算调整再记支出")
    return issues


def rule_src(ctx, rules):
    if ctx["rule_sheet"]:
        tail = "；合计校验用内置的一条" if ctx.get("auto_total") else ""
        return f"规则来源：{ctx['rule_sheet']}（{len(ctx['rules'])} 条）{tail}"
    return f"规则来源：内置默认规则（{len(rules)} 条）；在「校验规则」表里改上限即可覆盖"


def issue_count(issues):
    return (sum(1 for i in issues if kind_level(i["kind"]) == "✘"),
            sum(1 for i in issues if kind_level(i["kind"]) == "⚠"))


def kind_level(kind):
    return dict((k, lv) for k, lv, _ in KINDS).get(kind, "✘")


def kind_label(kind):
    return dict((k, s) for k, _, s in KINDS).get(kind, kind)


def print_issues(issues, limit=8):
    for key, lv, label in KINDS:
        items = [i for i in issues if i["kind"] == key]
        if not items:
            continue
        print(f"\n{lv} {label}（{len(items)} 条）")
        for it in items[:limit]:
            where = f"第 {it['row']} 行｜" if it["row"] else ""
            who = f"{it['where']}：" if it["where"] else ""
            print(f"  · {where}{who}{it['text']}")
            print(f"      → {it['fix']}")
        if len(items) > limit:
            print(f"  …另有 {len(items) - limit} 条，改完重跑 check 再看")


# ---------- Excel ----------

def sheet_head(ws, head, widths, row=1):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[row].height = 30


def title(ws, text, span=8, size=14):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=size)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.row_dimensions[1].height = 26


def write_xlsx(out, ctx, cpt, rules, exe, total_exe, audits):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    start, end, as_of = ctx["start"], ctx["end"], ctx["as_of"]
    wb = Workbook()

    # --- 预算 ---
    ws = wb.active
    ws.title = "预算"
    title(ws, "科研项目预算表", 5)
    ws["A2"] = (f"项目：{ctx['info'].get('name', '（未填）')}　编号：{ctx['info'].get('code', '—')}　"
                f"期间：{start:%Y-%m-%d} ~ {end:%Y-%m-%d}" if start and end else
                f"项目：{ctx['info'].get('name', '（未填）')}　编号：{ctx['info'].get('code', '—')}")
    ws["A2"].font = Font(size=10, color="555555")
    head = ["科目", "明细", "金额（元）", "占预算", "测算依据"]
    sheet_head(ws, head, [22, 34, 15, 10, 40], row=4)
    r = 5
    for b in cpt["items"]:
        vals = [short(b["cat"]), b["detail"], b["amount"],
                fmt_pct((b["amount"] or 0) / cpt["total"] if cpt["total"] else None),
                b["basis"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j == 3:
                c.number_format = "#,##0.00"
        r += 1
    # 科目小计
    r += 1
    ws.cell(r, 1, "按科目小计").font = Font(bold=True, size=12)
    r += 1
    head = ["科目", "预算（元）", "占合计", "占直接费", "已支出（元）", "执行率", "余额（元）"]
    sheet_head(ws, head, [22, 15, 10, 10, 14, 10, 14], row=r)
    r += 1
    for c in cpt["cats"]:
        b = cpt["aggb"].get(c, 0.0)
        e = cpt["agge"].get(c, 0.0)
        vals = [short(c), b, fmt_pct(b / cpt["total"] if cpt["total"] else None),
                fmt_pct(b / cpt["direct"] if cpt["direct"] and is_direct(c) else None),
                e, fmt_pct(e / b if b else None), b - e]
        for j, v in enumerate(vals, 1):
            cc = ws.cell(r, j, v)
            cc.border = border
            if j in (2, 5, 7):
                cc.number_format = "#,##0.00"
        r += 1
    for j, v in enumerate(["合计", cpt["total"], "100%", fmt_pct(cpt["direct"] / cpt["total"] if cpt["total"] else None),
                           sum(cpt["agge"].values()),
                           fmt_pct(sum(cpt["agge"].values()) / cpt["total"] if cpt["total"] else None),
                           cpt["total"] - sum(cpt["agge"].values())], 1):
        cc = ws.cell(r, j, v)
        cc.font = Font(bold=True)
        cc.border = border
        if j in (2, 5, 7):
            cc.number_format = "#,##0.00"
    r += 2
    ws.cell(r, 1, "判断口径：直接费 = 除间接费用以外的全部科目；设备费占比、间接费用比例都按直接费算，"
                  "劳务费、专家咨询费、差旅费按总预算算。").font = Font(size=9, color="777777")
    ws.freeze_panes = "A5"

    # --- 校验清单 ---
    ws = wb.create_sheet("校验清单")
    title(ws, "预算校验清单（比例规则可改）", 8)
    ws["A2"] = rule_src(ctx, rules)
    ws["A2"].font = Font(size=10, color="555555")
    head = ["编号", "规则", "科目", "基数/口径", "上限", "实际", "结论", "说明"]
    sheet_head(ws, head, [8, 26, 18, 16, 12, 12, 10, 46], row=4)
    r = 5
    for it in rules:
        if it["kind"] == "ratio" or it["kind"] == "total":
            cap = it.get("base_amt") if it["kind"] == "total" else it["limit"]
            lim = fmt_pct(it["limit"]) if it["kind"] == "ratio" else money(cap)
            act = fmt_pct(it["actual"]) if it["kind"] == "ratio" else money(it["actual"])
        else:
            lim = num(it["limit"]) + " 元/人天"
            act = (num(it["actual"]) + " 元/人天") if it["actual"] is not None else "—"
        verdict = "超标" if it["ok"] is False else ("合规" if it["ok"] else "不适用")
        vals = [it["code"], it["name"], it.get("subject") or "—", it.get("base_name") or "—",
                lim, act, verdict, it["text"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            c.alignment = Alignment(wrap_text=(j == 8), vertical="center")
        if it["ok"] is False:
            ws.cell(r, 7).fill = PatternFill("solid", fgColor=BAD_FILL)
            ws.cell(r, 7).font = Font(bold=True, color="9C0006")
        elif it["ok"] is True:
            ws.cell(r, 7).fill = PatternFill("solid", fgColor=OK_FILL)
        r += 1
    r += 1
    ws.cell(r, 1, "规则怎么改：在「校验规则」工作表里改「上限」或增加一行（规则、适用科目、基数、上限、单位），"
                  "比例写 40% 或 0.4 都行。").font = Font(size=9, color="777777")
    ws.freeze_panes = "A5"

    # --- 执行率 ---
    ws = wb.create_sheet("执行率")
    title(ws, "预算执行率与预计超支", 11)
    ws["A2"] = (f"基准日 {as_of:%Y-%m-%d}　项目已过 {cpt['elapsed']}/{cpt['n_month']} 个月"
                f"（时间进度 {fmt_pct(cpt['progress'])}）　预计 = 当前月均 × 项目总月数")
    ws["A2"].font = Font(size=10, color="555555")
    head = ["科目", "预算（元）", "已支出（元）", "执行率", "余额（元）", "月均支出（元）",
            "预计总支出（元）", "预计超支（元，负=结余）", "风险", "时间进度", "说明"]
    sheet_head(ws, head, [22, 14, 14, 9, 14, 13, 15, 13, 9, 10, 30], row=4)
    r = 5
    for e in exe:
        note = ("预算外支出，先走预算调整" if e["cat"] != "合计" and not e["budget"] else
                (f"按当前速度预计超 {money(e['over'])} 元" if e["over"] and e["over"] > 0.005 else
                 "余额够用到项目结束" if e["budget"] else ""))
        vals = [short(e["cat"]), e["budget"], e["spent"], fmt_pct(e["rate"]), e["balance"],
                round(e["monthly"], 2), round(e["projected"], 2),
                round(e["over"], 2) if e["over"] is not None else None,
                e["risk"], fmt_pct(cpt["progress"]), note]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j in (2, 3, 5, 6, 7, 8):
                c.number_format = "#,##0.00"
        fill = {"高": BAD_FILL, "中": WARN_FILL}.get(e["risk"])
        if fill:
            ws.cell(r, 9).fill = PatternFill("solid", fgColor=fill)
        r += 1
    vals = ["合计", total_exe["budget"], total_exe["spent"], fmt_pct(total_exe["rate"]),
            total_exe["balance"], round(total_exe["monthly"], 2), round(total_exe["projected"], 2),
            round(total_exe["over"], 2) if total_exe["over"] is not None else None,
            total_exe["risk"], fmt_pct(cpt["progress"]), ""]
    for j, v in enumerate(vals, 1):
        c = ws.cell(r, j, v)
        c.font = Font(bold=True)
        c.border = border
        if j in (2, 3, 5, 6, 7, 8):
            c.number_format = "#,##0.00"
    ws.freeze_panes = "A5"

    # --- 月度趋势 ---
    ws = wb.create_sheet("月度趋势")
    title(ws, "月度支出趋势（元）", 12)
    months = month_range(ctx, cpt)
    head = ["月份"] + [short(c) for c in cpt["cats"]] + ["当月合计", "累计", "时间进度"]
    sheet_head(ws, head, [10] + [14] * len(cpt["cats"]) + [13, 14, 10], row=4)
    trend = month_trend(ctx, cpt, months)
    r = 5
    for i, (m, row) in enumerate(zip(months, trend)):
        vals = [f"{m:%Y-%m}"] + [round(row["by"].get(c, 0), 2) for c in cpt["cats"]] + \
               [round(row["total"], 2), round(row["cum"], 2),
                fmt_pct((i + 1) / max(1, len(months)))]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if 2 <= j <= len(cpt["cats"]) + 2:
                c.number_format = "#,##0.00"
        r += 1
    ws.freeze_panes = "B5"

    # --- 决算对比 ---
    ws = wb.create_sheet("决算对比")
    title(ws, "结算对比：预算 vs 已支出 vs 差异", 8)
    ws["A2"] = f"数据来源：预算 {ctx['src_b']}；支出 {ctx['src_e']}　（截至 {as_of:%Y-%m-%d}）"
    ws["A2"].font = Font(size=10, color="555555")
    head = ["科目", "预算（元）", "已支出（元）", "差异（预算−支出）", "差异率", "执行率", "结论", "备注"]
    sheet_head(ws, head, [26, 15, 15, 17, 10, 10, 12, 26], row=4)
    r = 5
    for e in exe:
        if e["cat"] == "合计":
            continue
        if not e["budget"]:
            verdict, note = "预算外", "预算里没有这个科目"
        elif e["balance"] < -0.005:
            verdict, note = "超支", "已支出超过预算，需要调整或追加"
        elif e["rate"] is not None and e["rate"] >= 0.9:
            verdict, note = "基本用完", "余额不到 10%，注意控制后续支出"
        else:
            verdict, note = "结余", "还有余额可用"
        vals = [short(e["cat"]), e["budget"], e["spent"], e["balance"],
                fmt_pct(e["balance"] / e["budget"] if e["budget"] else None),
                fmt_pct(e["rate"]), verdict, note]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j in (2, 3, 4):
                c.number_format = "#,##0.00"
        if verdict == "超支":
            ws.cell(r, 7).fill = PatternFill("solid", fgColor=BAD_FILL)
        r += 1
    vals = ["合计", total_exe["budget"], total_exe["spent"], total_exe["balance"],
            fmt_pct(total_exe["balance"] / total_exe["budget"] if total_exe["budget"] else None),
            fmt_pct(total_exe["rate"]), "", ""]
    for j, v in enumerate(vals, 1):
        c = ws.cell(r, j, v)
        c.font = Font(bold=True)
        c.border = border
        if j in (2, 3, 4):
            c.number_format = "#,##0.00"
    ws.freeze_panes = "A5"
    wb.save(str(out))


def month_range(ctx, cpt):
    start, end = ctx["start"], ctx["end"]
    dates = [e["date"] for e in ctx["expense"] if e["date"]]
    if start is None:
        start = month_start(min(dates)) if dates else date(ctx["as_of"].year, 1, 1)
    if end is None:
        end = date(start.year, 12, 1)
    if dates:
        start = min(start, month_start(min(dates)))
        end = max(end, month_start(max(dates)))
    out, m = [], month_start(start)
    while m <= month_start(end):
        out.append(m)
        m = month_add(m, 1)
    return out


def month_trend(ctx, cpt, months):
    idx = {m: i for i, m in enumerate(months)}
    rows = [{"by": {}, "total": 0.0, "cum": 0.0} for _ in months]
    for e in ctx["expense"]:
        if not e["date"] or e["amount"] is None:
            continue
        i = idx.get(month_start(e["date"]))
        if i is None:
            continue
        rows[i]["by"][e["cat"]] = rows[i]["by"].get(e["cat"], 0.0) + e["amount"]
        rows[i]["total"] += e["amount"]
    cum = 0.0
    for r in rows:
        cum += r["total"]
        r["cum"] = cum
    return rows


# ---------- 说明 Markdown ----------

def build_md(ctx, cpt, rules, exe, total_exe, audits):
    start, end, as_of = ctx["start"], ctx["end"], ctx["as_of"]
    info = ctx["info"]
    L = [f"# 科研项目预算说明（{info.get('name', '未命名项目')}）", ""]
    L.append(f"- 项目编号：{info.get('code', '—')}　承担单位：{info.get('org', '—')}")
    if start and end:
        L.append(f"- 项目期间：{start:%Y-%m-%d} 至 {end:%Y-%m-%d}（{cpt['n_month']} 个月，"
                 f"基准日 {as_of:%Y-%m-%d}，已过 {cpt['elapsed']} 个月）")
    else:
        L.append(f"- 项目期间：未读到（基准日 {as_of:%Y-%m-%d}）")
    cap = ctx.get("total_cap")
    L.append(f"- 批复总预算：{money(cap)} 元" if cap else "- 批复总预算：未填")
    L.append(f"- 预算合计：{money(cpt['total'])} 元（其中直接费 {money(cpt['direct'])} 元，"
             f"间接费用 {money(cpt['aggb'].get('间接费用', 0))} 元）")
    L.append("")

    L += ["## 一、预算结构", "", "| 科目 | 预算（元） | 占合计 | 占直接费 |", "|---|---:|---:|---:|"]
    for c in cpt["cats"]:
        b = cpt["aggb"].get(c, 0.0)
        L.append(f"| {short(c)} | {money(b)} | {fmt_pct(b / cpt['total'] if cpt['total'] else None)} | "
                 f"{fmt_pct(b / cpt['direct'] if cpt['direct'] and is_direct(c) else None)} |")
    L.append(f"| **合计** | **{money(cpt['total'])}** | 100% | — |")
    L.append("")

    L += ["## 二、规则校验", ""]
    over = [r for r in rules if r["ok"] is False]
    na = [r for r in rules if r["ok"] is None]
    L.append(f"共 {len(rules)} 条规则，超标 {len(over)} 条。{rule_src(ctx, rules)}")
    L.append("")
    L += ["| 编号 | 规则 | 上限 | 实际 | 结论 |", "|---|---|---:|---:|---|"]
    for r in rules:
        lim = fmt_pct(r["limit"]) if r["kind"] == "ratio" else (
            money(r.get("base_amt")) if r["kind"] == "total" else num(r["limit"]) + " 元/人天")
        act = "—" if r["actual"] is None else (
            fmt_pct(r["actual"]) if r["kind"] == "ratio" else
            (money(r["actual"]) if r["kind"] == "total" else num(r["actual"]) + " 元/人天"))
        L.append(f"| {r['code']} | {r['name']} | {lim} | {act} | "
                 f"{'超标' if r['ok'] is False else ('合规' if r['ok'] else '不适用')} |")
    L.append("")
    for r in over:
        L.append(f"- **{r['name']}超标**：{r['text']}。处理：要么压到上限内，要么在预算说明里写清必要性，"
                 f"报科研管理部门审批。")
    if na:
        L.append("- 不适用/没法核的：" + "、".join(r["name"] for r in na) + "。")
    L.append("")

    L += ["## 三、执行情况", "", "| 科目 | 预算（元） | 已支出（元） | 执行率 | 余额（元） |",
          "|---|---:|---:|---:|---:|"]
    for e in exe + [total_exe]:
        name = "**合计**" if e["cat"] == "合计" else short(e["cat"])
        L.append(f"| {name} | {money(e['budget'])} | {money(e['spent'])} | {fmt_pct(e['rate'])} | "
                 f"{money(e['balance'])} |")
    L.append("")
    L.append(f"时间进度 {fmt_pct(cpt['progress'])}（已过 {cpt['elapsed']}/{cpt['n_month']} 个月），"
             f"整体执行率 {fmt_pct(total_exe['rate'])}。")
    L.append("")

    L += ["## 四、预计超支风险", ""]
    risky = [e for e in exe if e["risk"] in ("高", "中", "预算外支出")]
    if risky:
        L += ["按当前月均支出乘项目总月数估算，以下科目有风险：", "",
              "| 科目 | 当前月均 | 预计总支出 | 预算 | 预计超支（负=结余） | 风险 |", "|---|---:|---:|---:|---:|---|"]
        for e in risky:
            L.append(f"| {short(e['cat'])} | {money(e['monthly'])} | {money(e['projected'])} | "
                     f"{money(e['budget'])} | {money(e['over'])} | {e['risk']} |")
    else:
        L.append("按当前支出速度，到项目结束各科目都在预算内。")
    if total_exe["over"] is not None and total_exe["over"] > 0.005:
        L.append(f"\n整体预计超支 **{money(total_exe['over'])} 元**，要提前做预算调整或压支出。")
    L.append("")

    L += ["## 五、月度支出", "", "| 月份 | 当月支出 | 累计 |", "|---|---:|---:|"]
    months = month_range(ctx, cpt)
    for m, row in zip(months, month_trend(ctx, cpt, months)):
        L.append(f"| {m:%Y-%m} | {money(row['total'])} | {money(row['cum'])} |")
    L.append("")

    nbad, nwarn = issue_count(audits)
    L += ["## 六、数据质量", ""]
    if nbad or nwarn:
        L.append(f"check 查出 ✘ {nbad} 条、⚠ {nwarn} 条，主要有：")
        for it in audits[:10]:
            L.append(f"- {kind_label(it['kind'])}：{it['text']} → {it['fix']}")
        if len(audits) > 10:
            L.append(f"- …另有 {len(audits) - 10} 条，跑 check 看全部")
    else:
        L.append("科目、金额、日期、合计都没问题。")
    L.append("")

    L += ["## 七、口径和没算的", "",
          "- 直接费 = 除间接费用以外的全部科目；设备费占比、间接费用比例按直接费算，"
          "劳务费、专家咨询费、差旅费按总预算算。",
          "- 执行率 = 已支出 ÷ 预算；预计总支出 = 当前月均 × 项目总月数，只做趋势参考，"
          "不是财务决算数。",
          "- 不算：预算调整审批、结余资金留用、间接费用分段计提的精确档位、税金、"
          "各单位自己的科研经费管理办法细则。",
          "- 支出只按表里的科目和金额归集，跨科目调剂、预借未报销的款项都不在表里。",
          "",
          "> 预算是管理参考，最终以项目批复书、任务书和本单位科研经费管理办法为准。"]
    return "\n".join(L) + "\n"


# ---------- 命令 ----------

def print_read(ctx):
    print(f"读预算：{ctx['src_b']}（表头第 {ctx['bhrow'] + 1} 行，{len(ctx['budget'])} 行）")
    print(f"读支出：{ctx['src_e']}（表头第 {ctx['ehrow'] + 1} 行，{len(ctx['expense'])} 行）")
    info = ctx["info"]
    if info.get("name"):
        print(f"项目：{info['name']}" + (f"　编号 {info['code']}" if info.get("code") else ""))
    if ctx["start"] and ctx["end"]:
        print(f"期间：{ctx['start']:%Y-%m-%d} 至 {ctx['end']:%Y-%m-%d}"
              f"　基准日 {ctx['as_of']:%Y-%m-%d}")
    else:
        print("期间：没读到项目起止日期（用 --start / --end，或在「项目信息」表里写）")


def cmd_check(a):
    ctx = load(a)
    print_read(ctx)
    cpt = compute(ctx)
    audits = audit(ctx, cpt)
    print()
    rows = []
    for c in cpt["cats"]:
        b = cpt["aggb"].get(c, 0.0)
        e = cpt["agge"].get(c, 0.0)
        rows.append([short(c), money(b), money(e), fmt_pct(e / b if b else None)])
    rows.append(["合计", money(cpt["total"]), money(sum(cpt["agge"].values())),
                 fmt_pct(sum(cpt["agge"].values()) / cpt["total"] if cpt["total"] else None)])
    print_table(["科目", "预算（元）", "已支出（元）", "执行率"], rows, right=(1, 2, 3))

    if not audits:
        print("\n没发现问题：科目、金额、合计、日期都对得上，可以直接 budget 出表。")
    else:
        print_issues(audits)
    nbad, nwarn = issue_count(audits)
    print(f"\n汇总：{len(cpt['items'])} 条预算明细、{len(ctx['expense'])} 笔支出；"
          f"预算合计 {money(cpt['total'])} 元，已支出 {money(sum(cpt['agge'].values()))} 元；"
          f"✘ {nbad} 条，⚠ {nwarn} 条")
    if nbad:
        print("先改 ✘ 的，再跑一遍 check；改完再 budget，比例和执行率才准。")
    return 0


def cmd_budget(a):
    ctx = load(a)
    print_read(ctx)
    cpt = compute(ctx)
    rules = eval_rules(ctx, cpt)
    exe, total_exe = execution(ctx, cpt)
    audits = audit(ctx, cpt)

    print("\n按科目：")
    rows = []
    for c in cpt["cats"]:
        b = cpt["aggb"].get(c, 0.0)
        e = cpt["agge"].get(c, 0.0)
        rows.append([short(c), money(b), fmt_pct(b / cpt["total"] if cpt["total"] else None),
                     money(e), fmt_pct(e / b if b else None), money(b - e)])
    rows.append(["合计", money(cpt["total"]), "100%", money(sum(cpt["agge"].values())),
                 fmt_pct(sum(cpt["agge"].values()) / cpt["total"] if cpt["total"] else None),
                 money(cpt["total"] - sum(cpt["agge"].values()))])
    print_table(["科目", "预算", "占比", "已支出", "执行率", "余额"], rows, right=(1, 2, 3, 4, 5))

    over = [r for r in rules if r["ok"] is False]
    print(f"\n规则校验：{len(rules)} 条，超标 {len(over)} 条（{rule_src(ctx, rules)}）")
    for r in over:
        print(f"  ✘ {r['code']} {r['name']}：{r['text']}")
    if not over:
        print("  全部在规则上限内。")

    risky = [e for e in exe if e["risk"] in ("高", "中", "预算外支出")]
    print(f"\n执行：时间进度 {fmt_pct(cpt['progress'])}（{cpt['elapsed']}/{cpt['n_month']} 个月），"
          f"整体执行率 {fmt_pct(total_exe['rate'])}，预计总支出 {money(total_exe['projected'])} 元")
    if risky:
        for e in risky[:6]:
            print(f"  {e['risk']} {short(e['cat'])}：月均 {money(e['monthly'])}，"
                  f"预计 {money(e['projected'])}，预算 {money(e['budget'])}，"
                  f"预计超支 {money(e['over'])}")
    else:
        print("  按当前速度，各科目都能在预算内用完。")

    nbad, nwarn = issue_count(audits)
    if nbad or nwarn:
        print(f"\n数据问题：✘ {nbad} 条、⚠ {nwarn} 条（跑 check 看怎么改）")

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(outdir / "科研项目预算表.xlsx")
    md = hk.new_path(outdir / "预算说明.md")
    write_xlsx(xlsx, ctx, cpt, rules, exe, total_exe, audits)
    md.write_text(build_md(ctx, cpt, rules, exe, total_exe, audits), encoding="utf-8")
    print("\n已生成：")
    print(f"  {xlsx}")
    print("    5 张表：预算（科目明细 + 科目小计）、校验清单（比例规则和结论）、"
          "执行率（余额和预计超支）、月度趋势、决算对比")
    print(f"  {md}（项目概况、预算结构、校验结论、执行情况、超支风险、口径）")
    print("\n下一步：校验清单里标红的先处理，预计超支的提前做预算调整；口径和批复书对一遍再报。")
    print("\n" + DISCLAIM)
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    wb = Workbook()

    ws = wb.active
    ws.title = "项目信息"
    info = [
        ("项目名称", "城市轨道交通智能运维关键技术研究"),
        ("项目编号", "2026-KJ-018"),
        ("承担单位", "示例轨道交通研究院"),
        ("项目负责人", "李明"),
        ("起始日期", date(2026, 1, 1)),
        ("结束日期", date(2026, 12, 31)),
        ("批复总预算", 1200000),
    ]
    for i, (k, v) in enumerate(info, 1):
        ws.cell(i, 1, k).font = Font(bold=True)
        c = ws.cell(i, 2, v)
        if isinstance(v, date):
            c.number_format = "yyyy-mm-dd"
        elif isinstance(v, (int, float)):
            c.number_format = "#,##0.00"
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 38

    ws = wb.create_sheet("预算")
    head = ["科目", "明细", "金额（元）", "测算依据"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    budget = [
        ("设备费", "高精度振动采集仪 2 台", 240000, "市场询价 12 万元/台 × 2 台"),
        ("设备费", "轨道检测小车 1 台", 180000, "厂家报价，含标定"),
        ("设备费", "数据服务器及存储", 30000, "询价，2 台服务器 + 4 块硬盘"),
        ("材料费", "传感器及采集耗材", 60000, "按 3 个试验段用量估算"),
        ("材料费", "线缆、接插件及辅材", 40000, "按同类项目单耗估算"),
        ("测试化验加工费", "第三方检测（振动、疲劳）", 80000, "检测机构报价单"),
        ("测试化验加工费", "样件加工", 40000, "加工厂报价"),
        ("差旅费", "现场调研差旅", 30000, "10 人次 × 3000 元"),
        ("差旅费", "学术会议差旅", 20000, "4 人次 × 5000 元"),
        ("会议费", "项目启动会、中期评审会", 20000, "2 次 × 1 万元"),
        ("劳务费", "研究生劳务", 120000, "10 人 × 12 月 × 1000 元"),
        ("劳务费", "外聘测试人员", 81000, "3 人 × 9 月 × 3000 元"),
        ("专家咨询费", "开题论证专家咨询", 9000, "高级职称专家 3 人 × 2 天 × 1500 元/人天"),
        ("专家咨询费", "中期检查专家咨询", 15000, "5 人 × 2 天 × 1500 元/人天"),
        ("专家咨询费", "结题验收专家咨询", 12800, "4 人 × 2 天 × 1600 元/人天"),
        ("专家咨询费", "技术方案评审", 2200, "2 人 × 1 天 × 1100 元/人天"),
        ("出版/文献/信息传播/知识产权事务费", "论文版面费", 12000, "2 篇 × 6000 元"),
        ("出版/文献/信息传播/知识产权事务费", "文献检索与专利查新", 8000, "查新 2 次 + 文献库"),
        ("间接费用", "管理费", 120000, "按直接费计提"),
        ("间接费用", "绩效支出", 80000, "按本单位办法"),
        ("合计", "", 1200000, "等于批复总预算"),
    ]
    for i, row in enumerate(budget, 2):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 3:
                c.number_format = "#,##0.00"
    for j, w in enumerate([30, 32, 14, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("支出")
    head = ["日期", "科目", "金额（元）", "摘要"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    exp = [
        (date(2026, 2, 10), "设备费", 240000, "振动采集仪首付"),
        (date(2026, 3, 15), "设备费", 180000, "轨道检测小车到货"),
        (date(2026, 4, 2), "设备费", 10000, "服务器配件"),
        (date(2026, 3, 20), "材料费", 45000, "传感器耗材第一批"),
        (date(2026, 6, 18), "材料费", 40000, "线缆辅材"),
        (date(2026, 5, 12), "测试化验加工费", 60000, "第三方振动检测"),
        (date(2026, 9, 8), "测试化验加工费", 45000, "样件加工及检测"),
        (date(2026, 2, 28), "差旅费", 8000, "现场调研"),
        (date(2026, 4, 25), "差旅费", 9000, "试验段调研"),
        (date(2026, 6, 30), "差旅费", 12000, "中期检查差旅"),
        (date(2026, 8, 20), "差旅费", 10000, "学术会议"),
        (date(2026, 10, 15), "差旅费", 9000, "现场联调"),
        (date(2026, 3, 5), "会议费", 12000, "项目启动会"),
        (date(2026, 9, 18), "会议费", 6000, "中期评审会"),
        (date(2026, 3, 31), "劳务费", 15000, "研究生劳务 3 月"),
        (date(2026, 4, 30), "劳务费", 15000, "研究生劳务 4 月"),
        (date(2026, 5, 31), "劳务费", 15000, "研究生劳务 5 月"),
        (date(2026, 6, 30), "劳务费", 15000, "研究生劳务 6 月"),
        (date(2026, 7, 31), "劳务费", 15000, "研究生劳务 7 月"),
        (date(2026, 8, 31), "劳务费", 15000, "研究生劳务 8 月"),
        (date(2026, 9, 30), "劳务费", 15000, "研究生劳务 9 月"),
        (date(2026, 10, 31), "劳务费", 15000, "研究生劳务 10 月"),
        (date(2026, 4, 10), "专家咨询费", 9000, "开题论证"),
        (date(2026, 7, 5), "专家咨询费", 15000, "中期检查"),
        (date(2026, 10, 20), "出版/文献/信息传播/知识产权事务费", 7000, "论文版面费"),
        (date(2026, 6, 30), "间接费用", 60000, "上半年管理费"),
        (date(2026, 10, 31), "间接费用", 40000, "下半年管理费"),
    ]
    for i, row in enumerate(exp, 2):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            if j == 3:
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 30, 14, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("校验规则")
    head = ["规则编号", "规则", "适用科目", "基数", "上限", "单位", "说明"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    rules = [
        ("R1", "设备费占直接费比例上限", "设备费", "直接费", "40%", "%",
         "设备购置类一般不超过直接费的 40%，超过要单独说明必要性"),
        ("R2", "间接费用占直接费比例上限", "间接费用", "直接费", "20%", "%",
         "按直接费扣除设备购置费后分段计提，500 万元以下 20%、500–1000 万元 15%、"
         "1000 万元以上 13%；这里按 20% 兜底，可按本单位办法改"),
        ("R3", "劳务费占总预算比例上限", "劳务费", "总预算", "30%", "%",
         "劳务费只能发给没有工资性收入的人员"),
        ("R4", "专家咨询费占总预算比例上限", "专家咨询费", "总预算", "5%", "%",
         "咨询费按人次计，不能发给项目组成员"),
        ("R5", "专家咨询费标准", "专家咨询费", "测算依据里的人天", 1500, "元/人天",
         "高级职称 1500 元/人天、其他专家 900 元/人天；从测算依据里认「N 人 × M 天」"),
        ("R6", "差旅费占总预算比例上限", "差旅费", "总预算", "10%", "%",
         "按单位差旅费管理办法据实列支"),
        ("R7", "预算合计不超过批复总预算", "", "批复总预算", 1200000, "元",
         "合计超过批复金额的会被打回；批复金额读「项目信息」表"),
    ]
    for i, row in enumerate(rules, 2):
        for j, v in enumerate(row, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([10, 26, 16, 20, 10, 10, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    xlsx = hk.new_path(outdir / "项目预算.xlsx")
    wb.save(str(xlsx))
    print(f"已存：{xlsx}")
    print("四张表：项目信息（项目起止、批复总预算）、预算（20 条明细 + 合计）、"
          "支出（27 笔，2026-02 到 2026-10）、校验规则（6 条，可改）")
    print("这份示例故意留了两处超标，用来看校验清单：")
    print("  · 设备费 45 万，占直接费 45%，超过 40% 的上限（R1）")
    print("  · 结题验收专家咨询 4 人 × 2 天 × 1600 元/人天，超过 1500 元/人天的标准（R5）")
    print("\n接着跑：check 项目预算.xlsx　→　budget 项目预算.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读预算表和支出表、能写预算 Excel"
        except Exception:  # noqa: BLE001
            can = "能 import，但写不了文件"
            ok = False
        print(f"openpyxl {openpyxl.__version__}：{can}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import importlib
        m = importlib.import_module("hk_route")
        mod = Path(getattr(m, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(m, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
        print(f"工程目录识别：{mod.parent.parent.name}（find / list 靠它找同目录的技能）")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="gb.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("check", help="数据检查：科目、金额、合计、支出日期")
    c.add_argument("file")
    c.add_argument("expense", nargs="?", help="支出/决算表（不写就在同一个工作簿里找）")
    c.add_argument("--sheet", help="预算表在第几张工作表")
    c.add_argument("--expense-sheet", help="支出表在第几张工作表")
    c.add_argument("--start", help="项目起始日期，如 2026-01-01")
    c.add_argument("--end", help="项目结束日期，如 2026-12-31")
    c.add_argument("--total", help="批复总预算（元）")
    c.add_argument("--as-of", help="基准日，默认今天")

    c = s.add_parser("budget", help="出预算表 Excel 和预算说明 Markdown")
    c.add_argument("file")
    c.add_argument("expense", nargs="?")
    c.add_argument("--sheet")
    c.add_argument("--expense-sheet")
    c.add_argument("--start")
    c.add_argument("--end")
    c.add_argument("--total")
    c.add_argument("--as-of")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造一份示例预算表（故意留两处超标）")
    c.add_argument("--out-dir")

    return hk.run(p, {"check": cmd_check, "budget": cmd_budget, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
