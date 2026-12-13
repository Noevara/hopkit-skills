"""薪酬带宽与套档：读职级薪酬表（职级、职级名称、中位值或样本薪酬、带宽%、级差%）和在册人员表
（姓名、部门、职级、月薪、入职日期、绩效等级），算每级带宽（中位值、下限、上限、级差、相邻级重叠度），
把每个人套进档位（低于下限 / 带宽内位置 / 高于上限 / 跨级），按目标位置和绩效系数算调薪金额和总成本；
出套档 Excel（每级一页、总表、偏离清单、调薪测算）和调薪说明 Markdown。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import statistics
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DEFAULT_BAND = 0.20      # 带宽没写时：中位值上下各 20%
DEFAULT_TARGET = 50      # 目标位置（带宽内的百分位），默认 50 = 中位值
PAY_MONTHS = 12

GRADE_ALIASES = {
    "grade": ("职级", "级别", "职等", "职级代码", "薪级", "等级", "职位等级", "岗位等级"),
    "gname": ("职级名称", "级别名称", "职级名", "薪级名称", "名称", "职级说明"),
    "mid": ("中位值", "中位数", "中点值", "中位工资", "薪级中位值", "中位薪资", "中位", "目标值"),
    "samples": ("样本薪酬", "样本工资", "样本", "薪酬样本", "调研薪酬", "市场薪酬", "样本薪资", "市场数据"),
    "band": ("带宽%", "带宽", "幅宽", "幅度", "带宽比例", "幅宽比例"),
    "step": ("级差%", "级差", "级差比例", "增幅", "涨幅", "级差率"),
    "lo": ("下限", "最低值", "最低工资", "带宽下限", "最小值", "起薪"),
    "hi": ("上限", "最高值", "最高工资", "带宽上限", "最大值", "封顶"),
}
GRADE_ORDER = ["grade", "gname", "mid", "samples", "band", "step", "lo", "hi"]
GRADE_NAME = {"grade": "职级", "gname": "职级名称", "mid": "中位值", "samples": "样本薪酬",
              "band": "带宽%", "step": "级差%", "lo": "下限", "hi": "上限"}

EMP_ALIASES = {
    "name": ("姓名", "员工姓名", "人员", "员工", "名字"),
    "dept": ("部门", "所属部门", "部门名称", "所在部门", "一级部门", "中心"),
    "grade": ("职级", "级别", "职等", "薪级", "等级", "职位等级", "岗位等级"),
    "salary": ("月薪", "月工资", "工资", "基本工资", "月收入", "月薪标准", "薪资", "月度工资"),
    "hire": ("入职日期", "入职时间", "入职日", "到岗日期", "报到日期", "入职"),
    "perf": ("绩效等级", "绩效", "考核等级", "绩效评级", "绩效结果", "绩效系数", "考评等级"),
}
EMP_ORDER = ["name", "dept", "grade", "salary", "hire", "perf"]
EMP_NAME = {"name": "姓名", "dept": "部门", "grade": "职级", "salary": "月薪",
            "hire": "入职日期", "perf": "绩效等级"}

EXCLUDE = ("合计", "小计", "总计", "备注", "说明", "序号", "编号")

DEFAULT_PERF = {"S": 1.2, "A": 1.1, "B": 1.0, "C": 0.9, "D": 0.8,
                "优秀": 1.1, "良好": 1.05, "合格": 1.0, "待改进": 0.95, "不合格": 0.9}

DISCLAIM = ("带宽和调薪测算是管理参考：中位值、带宽、级差按表里和约定口径算，不替代薪酬调研和薪酬委员会"
            "的决定；调薪还要结合预算、个人合同、当地最低工资和个税社保单独核。")


# ---------- 基础 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def clean(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).replace("　", " ").strip()


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = clean(v).replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace(" ", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    s = s.replace("元", "").replace("整", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1))
    x *= {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def to_pct(v):
    """百分数：20 / 20% / ±20% 都认成 0.2；空返回 None"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v) / 100
    s = clean(v).replace("％", "%").replace("±", "").replace(" ", "")
    if not s or s in ("-", "—", "/"):
        return None
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*%?", s)
    if not m:
        return None
    return float(m.group(1)) / 100


DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


def parse_date(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        x = int(v)
        if 19000101 <= x <= 21001231:
            try:
                return date(x // 10000, x // 100 % 100, x % 100)
            except ValueError:
                return None
        if 20000 <= x <= 80000:
            return EXCEL_EPOCH + timedelta(days=x)
        return None
    m = DATE_RE.search(clean(v))
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        if m.group("y8"):
            return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None
    return None


def add_months(d, n):
    y, m = divmod(d.month - 1 + n, 12)
    y += d.year
    m += 1
    for day in (d.day, 30, 29, 28):
        try:
            return date(y, m, day)
        except ValueError:
            continue
    return date(y, m, 1)


def months_between(a, b):
    if a is None or b is None:
        return None
    sign = 1
    if b < a:
        a, b, sign = b, a, -1
    n = (b.year - a.year) * 12 + (b.month - a.month)
    if add_months(a, n) > b:
        n -= 1
    return sign * n


def fmt_tenure(m):
    if m is None:
        return "—"
    m = max(m, 0)
    y, mo = divmod(m, 12)
    if y and mo:
        return f"{y} 年 {mo} 个月"
    if y:
        return f"{y} 年"
    return f"{mo} 个月"


def read_all(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return {"CSV": [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]}
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        names = list(wb.sheetnames)
        if sheet:
            if sheet not in names:
                raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(names)}")
            names = [sheet]
        out = {}
        for n in names:
            out[n] = [list(r) for r in wb[n].iter_rows(values_only=True)][:20000]
        return out
    finally:
        wb.close()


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
            if i in used or not h or any(t in h for t in EXCLUDE):
                continue
            hit = [a for a in aliases[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def probe(rows):
    """给职级表和人员表分别打分，返回 {kind: (score, hrow, cols)}"""
    best = {"grade": (-1, None, {}), "emp": (-1, None, {})}
    for i, row in enumerate(rows[:15]):
        gc = detect_columns(row, GRADE_ALIASES, GRADE_ORDER)
        gs = ((3 if "grade" in gc else 0) + (2 if ("mid" in gc or "samples" in gc) else 0)
              + (1 if "step" in gc else 0) + (1 if "band" in gc else 0)
              + (1 if ("lo" in gc or "hi" in gc) else 0) + (0.5 if "gname" in gc else 0))
        ec = detect_columns(row, EMP_ALIASES, EMP_ORDER)
        es = ((3 if "name" in ec else 0) + (2 if "salary" in ec else 0)
              + (1 if "grade" in ec else 0) + (0.5 if "dept" in ec else 0)
              + (0.5 if "hire" in ec else 0))
        if gs > best["grade"][0]:
            best["grade"] = (gs, i, gc)
        if es > best["emp"][0]:
            best["emp"] = (es, i, ec)
    return best


def pick(books, kind, sheet=None, need=(), exclude=None):
    best = None
    for n, rows in books.items():
        if sheet and n != sheet:
            continue
        if exclude and n == exclude:
            continue
        s, hrow, cols = probe(rows)[kind]
        if hrow is None or not all(k in cols for k in need):
            continue
        if best is None or s > best[0]:
            best = (s, n, hrow, cols, rows)
    if best is None:
        raise hk.UserError("没认出" + ("职级薪酬表" if kind == "grade" else "在册人员表")
                           + "：表头要有" + ("「职级、中位值（或样本薪酬）」" if kind == "grade"
                                            else "「姓名、职级、月薪」")
                           + "，表头放在前 15 行内，别合并单元格")
    return best[1], best[2], best[3], best[4]


# ---------- 读表 ----------

def parse_grades(rows, hrow, cols):
    out, errs = [], []

    def add(lv, who, rn, what, fix):
        errs.append((lv, who, rn, what, fix))

    def g(row, r):
        j = cols.get(r)
        return row[j] if j is not None and j < len(row) else None

    seen = {}
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(clean(v) for v in row):
            continue
        rn = i + 1
        code = clean(g(row, "grade"))
        if code in ("合计", "小计", "总计"):
            continue
        if not code:
            if clean(g(row, "mid")) or clean(g(row, "samples")):
                add("✘", "（没写职级）", rn, "这一行没填职级", "每一行都要有职级代码，如 P1、M2；没有职级的行会跳过")
            continue
        if code in seen:
            add("✘", code, rn, f"职级重复（第 {seen[code]} 行已有「{code}」）",
                "一个职级只留一行；不同序列（P/M）用不同代码，别重名")
            continue
        rec = {"code": code, "row": rn, "order": len(out),
               "gname": clean(g(row, "gname")), "mid": None, "lo": None, "hi": None,
               "band": None, "step": None, "bad": []}
        mid_raw, smp_raw = g(row, "mid"), g(row, "samples")
        mid = to_num(mid_raw)
        if clean(mid_raw) and mid is None:
            add("✘", code, rn, f"中位值不是数字：{clean(mid_raw)}", "只填数字，如 12000；不要写「1.2 万左右」")
            rec["bad"].append("mid")
        if mid is None and clean(smp_raw):
            nums = []
            for part in re.split(r"[、/;；\s]+", clean(smp_raw)):
                x = to_num(part)
                if x is not None:
                    nums.append(x)
            if nums:
                mid = statistics.median(nums)
                rec["sample_n"] = len(nums)
            else:
                add("✘", code, rn, f"样本薪酬里一个数都没读到：{clean(smp_raw)}",
                    "样本薪酬写成数字，多个用 / 或 、 隔开，如 12000/13500/15000")
        rec["mid"] = mid
        rec["band"] = to_pct(g(row, "band"))
        rec["step"] = to_pct(g(row, "step"))
        step_raw = g(row, "step")
        if rec["step"] is not None and rec["step"] < 0:
            add("✘", code, rn, f"级差是负的：{clean(step_raw)}",
                "级差是这一级比上一级高多少，应该是正数（如 15 表示高 15%）；负数多半是填反了")
        rec["lo"] = to_num(g(row, "lo"))
        rec["hi"] = to_num(g(row, "hi"))
        rec["explicit_bounds"] = rec["lo"] is not None and rec["hi"] is not None
        for k, lab in (("lo", "下限"), ("hi", "上限")):
            raw = g(row, k)
            if clean(raw) and rec[k] is None:
                add("✘", code, rn, f"{lab}不是数字：{clean(raw)}", "只填数字；没有就留空，脚本按中位值和带宽算")
        seen[code] = rn
        out.append(rec)
    # 排序：按职级里的数字（P1 → 1），没有数字的按出现顺序
    def key(r):
        m = re.search(r"\d+", r["code"])
        return (0, int(m.group()), r["order"]) if m else (1, 0, r["order"])
    out.sort(key=key)
    return out, errs


def build_bands(grades, errs):
    """算中位值、上下限、级差和重叠度；缺中位值的按上一级 + 级差补"""
    def add(lv, who, rn, what, fix):
        errs.append((lv, who, rn, what, fix))

    prev = None
    for g in grades:
        mid = g["mid"]
        if mid is None and prev is not None and g["step"] is not None and prev["mid"]:
            mid = prev["mid"] * (1 + g["step"])
            g["derived"] = True
        g["mid"] = mid
        band = g["band"] if g["band"] is not None else DEFAULT_BAND
        if mid is not None:
            lo, hi = g["lo"], g["hi"]
            if lo is None and hi is None:
                lo, hi = mid * (1 - band), mid * (1 + band)
            elif lo is None:
                lo = 2 * mid - hi
            elif hi is None:
                hi = 2 * mid - lo
            g["lo"], g["hi"] = lo, hi
            g["band_used"] = (hi - lo) / (2 * mid) if g.get("explicit_bounds") else band
        if g["mid"] is None:
            add("✘", g["code"], g["row"], "中位值算不出来：既没填中位值，也没有样本薪酬和上一级级差",
                "补一列中位值，或者填样本薪酬（多个用 / 隔开），或者给这一级填级差%（按上一级推）")
        prev = g
    # 级差、重叠度
    for i, g in enumerate(grades):
        if i == 0:
            g["step_actual"] = None
            g["overlap"] = None
        else:
            p = grades[i - 1]
            if g["mid"] and p["mid"]:
                g["step_actual"] = g["mid"] / p["mid"] - 1
            else:
                g["step_actual"] = None
            if p["hi"] is not None and g["lo"] is not None and p["hi"] > p["lo"]:
                width = p["hi"] - p["lo"]
                g["overlap"] = (p["hi"] - g["lo"]) / width if width > 0 else None
            else:
                g["overlap"] = None
    return grades


def parse_emp(rows, hrow, cols, grade_map, grades):
    out, errs = [], []

    def add(lv, who, rn, what, fix):
        errs.append((lv, who, rn, what, fix))

    def g(row, r):
        j = cols.get(r)
        return row[j] if j is not None and j < len(row) else None

    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(clean(v) for v in row):
            continue
        rn = i + 1
        name = clean(g(row, "name"))
        if name in ("合计", "小计", "总计") or name.startswith("合计"):
            continue
        if not name:
            add("✘", "（没写姓名）", rn, "这一行没有姓名", "每行都要有姓名；没有姓名的行会跳过")
            continue
        rec = {"name": name, "row": rn, "dept": clean(g(row, "dept")),
               "grade_raw": clean(g(row, "grade")), "grade": None, "salary": None,
               "hire": None, "perf": clean(g(row, "perf")), "bad": []}
        raw = g(row, "salary")
        rec["salary"] = to_num(raw)
        if clean(raw) and rec["salary"] is None:
            add("✘", name, rn, f"月薪不是数字：{clean(raw)}",
                "只填数字（如 12000），不要写「1.2 万」「面议」「/月」；有月薪区间的不适用这个技能")
            rec["bad"].append("salary")
        elif rec["salary"] is not None and rec["salary"] <= 0:
            add("✘", name, rn, f"月薪是 {rec['salary']:g}",
                "月薪要填正数；0 或负数多半是漏填或写错，核对工资表后再跑")
            rec["bad"].append("salary")
        if not rec["grade_raw"]:
            add("✘", name, rn, "没填职级", "补上职级（如 P4）；没有职级就没法套档")
            rec["bad"].append("grade")
            out.append(rec)
            continue
        code = grade_map.get(norm(rec["grade_raw"]))
        if code is None:
            add("✘", name, rn, f"职级「{rec['grade_raw']}」在职级薪酬表里没有",
                "核对职级写法（P4 和 「P4-主管」会被当成两个）；确实新增了职级，先在薪酬表里加一行")
            rec["bad"].append("grade")
        rec["grade"] = code
        raw = g(row, "hire")
        rec["hire"] = parse_date(raw)
        if clean(raw) and rec["hire"] is None:
            add("⚠", name, rn, f"入职日期认不出：{clean(raw)}",
                "改成 2024-05-06 这样（或 Excel 日期、20240506）；只影响司龄显示，不影响套档")
        out.append(rec)
    return out, errs


# ---------- 套档 ----------

def place(people, grades, target_pct, perf_map, today):
    by_code = {g["code"]: g for g in grades}
    for p in people:
        p["band"] = by_code.get(p["grade"]) if p["grade"] else None
        p["pos"] = p["target"] = p["raise"] = p["new_salary"] = p["new_pos"] = None
        p["coeff"] = 1.0
        p["verdict"] = ""
        p["note"] = []
        p["tenure"] = fmt_tenure(months_between(p["hire"], today)) if p["hire"] else "—"
        p["compa"] = None
        g = p["band"]
        if not g or not g.get("mid"):
            if not p["grade"]:
                p["verdict"] = "职级对不上" if p["grade_raw"] else "没职级"
            else:
                p["verdict"] = "带宽算不出"
            continue
        lo, hi, mid = g["lo"], g["hi"], g["mid"]
        s = p["salary"]
        if s is None or s <= 0:
            p["verdict"] = "月薪缺失"
            continue
        p["compa"] = s / mid if mid else None
        broken = lo is None or hi is None or hi <= lo
        if broken:
            p["verdict"] = "上下限倒挂"
            p["note"].append("这一级的上下限倒挂，先改数据")
            continue
        p["pos"] = (s - lo) / (hi - lo) * 100
        if s < lo:
            p["verdict"] = "低于下限"
        elif s > hi:
            p["verdict"] = "高于上限"
        else:
            p["verdict"] = f"带宽内 {p['pos']:.0f}%"
        if p["pos"] < 0 or p["pos"] > 100:
            others = []
            for o in grades:
                if o is g or o["lo"] is None or o["hi"] is None or o["hi"] <= o["lo"]:
                    continue
                if o["lo"] <= s <= o["hi"]:
                    others.append(o["code"])
            if others:
                p["note"].append("跨级：这一档更像 " + "、".join(others) + " 的带宽")
        coeff = perf_map.get(p["perf"].upper() if p["perf"] else "", None)
        if coeff is None and p["perf"]:
            coeff = perf_map.get(p["perf"])
        p["coeff"] = coeff if coeff is not None else 1.0
        p["target"] = lo + target_pct / 100 * (hi - lo)
        if s > hi:
            p["raise"] = 0
            p["note"].append("已超上限：本次不降薪，建议冻结或单独审批")
        else:
            p["raise"] = round(max(0.0, p["target"] - s) * p["coeff"], 0)
        p["new_salary"] = s + p["raise"]
        p["new_pos"] = (p["new_salary"] - lo) / (hi - lo) * 100
        if p["raise"] > 0 and p["new_salary"] > hi + 1e-6:
            p["note"].append("调后超出上限，建议压到上限内或转一次性奖励")
    return people


def validate(grades, people, grade_map):
    out = []

    def add(lv, who, rn, what, fix):
        out.append((lv, who, rn, what, fix))

    for g in grades:
        if g.get("mid") is not None and g["mid"] <= 0:
            add("✘", g["code"], g["row"], f"中位值是 {g['mid']:g}", "中位值要填正数")
        if g["lo"] is not None and g["hi"] is not None and g["lo"] > g["hi"]:
            add("✘", g["code"], g["row"],
                f"上下限倒挂：下限 {g['lo']:,.0f} 高于上限 {g['hi']:,.0f}",
                "下限应低于上限。多半是上下限列填反了，或者带宽写了负数；改过来再套档")
        if g.get("step") is not None and g["step"] < 0:
            pass  # parse_grades 已经报过
    names = {}
    for p in people:
        names.setdefault(p["name"], []).append(p)
    for p in people:
        if len(names[p["name"]]) > 1:
            others = "、".join(str(q["row"]) for q in names[p["name"]] if q is not p)
            add("✘", p["name"], p["row"], f"重名：同名还出现在第 {others} 行",
                "同名同姓的两个人加部门或工号区分（如「张伟-技术部」）；同一个人只留一行")
        if not p["dept"]:
            add("⚠", p["name"], p["row"], "没填部门", "补上部门：部门汇总和调薪方案要按部门过")
        if p["perf"] and p["perf"].upper() not in DEFAULT_PERF and p["perf"] not in DEFAULT_PERF:
            add("⚠", p["name"], p["row"], f"绩效等级「{p['perf']}」认不出，调薪系数按 1.0 算",
                "绩效等级写成 S/A/B/C/D 或 优秀/良好/合格/待改进/不合格；"
                "公司自己的等级用 --perf 传系数，如 --perf 卓越=1.2,优秀=1.1")
    order_map = {"✘": 0, "⚠": 1, "·": 2}
    out.sort(key=lambda x: (order_map.get(x[0], 9), x[2] if isinstance(x[2], int) else 10 ** 9))
    return out


# ---------- 打印 ----------

def dw(s):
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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+%?", str(v)) is not None))
                        for i, v in enumerate(r)))


def money(x):
    return "—" if x is None else f"{x:,.0f}"


def pct(x, n=1):
    return "—" if x is None else f"{x * 100:.{n}f}%"


# ---------- Excel ----------

def sheet_name(code, used):
    s = re.sub(r"[\[\]:*?/\\]", "-", str(code))[:31] or "职级"
    base, i = s, 2
    while s in used:
        s = f"{base[:28]}-{i}"
        i += 1
    used.add(s)
    return s


def write_xlsx(out, ctx):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="C6EFCE")
    grey = PatternFill("solid", fgColor="EDEDED")
    wb = Workbook()
    grades = ctx["grades"]
    ps = ctx["people"]
    today = ctx["today"]
    target_pct = ctx["target"]
    by_grade = {}
    for p in ps:
        by_grade.setdefault(p["grade"], []).append(p)

    def head_row(ws, head, widths, hr=1, freeze="A2"):
        for j, h in enumerate(head, 1):
            c = ws.cell(hr, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        if freeze:
            ws.freeze_panes = ws.cell(hr + 1, 3) if freeze == "C" else ws.cell(hr + 1, 1)

    # 一、总览
    ws = wb.active
    ws.title = "总览"
    ws["A1"] = "薪酬带宽与套档"
    ws["A1"].font = Font(bold=True, size=14)
    placed = [p for p in ps if p["pos"] is not None]
    low = [p for p in placed if p["pos"] < 0]
    high = [p for p in placed if p["pos"] > 100]
    inside = [p for p in placed if 0 <= p["pos"] <= 100]
    cross = [p for p in placed if (p["pos"] < 0 or p["pos"] > 100) and any("跨级" in n for n in p["note"])]
    raises = [p for p in ps if p["raise"] is not None]
    raise_people = [p for p in raises if p["raise"] > 0]
    monthly = sum(p["raise"] for p in raises)
    base_sum = sum(p["salary"] for p in raises if p["salary"])
    bad = sum(1 for e in ctx["errors"] if e[0] == "✘")
    warn = sum(1 for e in ctx["errors"] if e[0] == "⚠")
    lines = [
        f"基准日 {today.isoformat()}；职级 {len(grades)} 级、在册 {len(ps)} 人"
        f"（能套档 {len(placed)} 人）",
        f"套档：带宽内 {len(inside)} 人、低于下限 {len(low)} 人、高于上限 {len(high)} 人、"
        f"其中跨级 {len(cross)} 人（明细见「偏离清单」）",
        f"调薪测算：目标位置 {target_pct:g} 分位，{len(raise_people)} 人需要调薪，"
        f"月合计 {money(monthly)} 元，年化 {money(monthly * PAY_MONTHS)} 元，"
        f"占这些人在册月薪的 {pct(monthly / base_sum if base_sum else None, 2)}",
        f"数据检查：✘ {bad} 条、⚠ {warn} 条（明细见 check 输出和调薪说明）",
        "口径：下限 = 中位值 × (1 − 带宽%)，上限 = 中位值 × (1 + 带宽%)；带宽写 20 就是上下各 20%；"
        "没写带宽按 20%。级差 = 本级中位值 ÷ 上一级中位值 − 1。"
        "重叠度 = （下级上限 − 上级下限）÷ 下级带宽，负数表示两级之间有断层。",
        "调薪金额 = max(0, 目标值 − 现月薪) × 绩效系数；目标值 = 下限 + 目标分位 ×（上限 − 下限）；"
        "已超上限的不降薪，标注后单独审批。测算不含社保、公积金、个税和一次性奖金。",
    ]
    for i, t in enumerate(lines, 3):
        ws.cell(i, 1, t)
    ws.column_dimensions["A"].width = 130

    # 二、带宽
    ws = wb.create_sheet("带宽")
    head = ["职级", "职级名称", "中位值", "下限", "上限", "带宽", "级差（表里）",
            "实际级差", "与下级重叠度", "人数", "平均月薪", "低于下限", "高于上限"]
    head_row(ws, head, [8, 14, 11, 11, 11, 8, 10, 9, 12, 7, 10, 9, 9])
    for i, g in enumerate(grades, 2):
        group = [p for p in by_grade.get(g["code"], []) if p["salary"] is not None and p["salary"] > 0]
        avg = sum(p["salary"] for p in group) / len(group) if group else None
        vals = [g["code"], g["gname"], g["mid"], g["lo"], g["hi"],
                pct(g.get("band_used"), 0) if g.get("band_used") is not None else "—",
                pct(g["step"], 0) if g["step"] is not None else "—",
                pct(g["step_actual"]) if g["step_actual"] is not None else "—",
                pct(g["overlap"]) if g["overlap"] is not None else "—",
                len(group), avg,
                sum(1 for p in group if p["pos"] is not None and p["pos"] < 0),
                sum(1 for p in group if p["pos"] is not None and p["pos"] > 100)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (3, 4, 5, 11):
                c.number_format = "#,##0"
            if j in (1, 6, 7, 8, 9, 10, 12, 13):
                c.alignment = Alignment(horizontal="center")
        if g["lo"] is not None and g["hi"] is not None and g["lo"] > g["hi"]:
            for j in (4, 5):
                ws.cell(i, j).fill = red
        if g["step"] is not None and g["step"] < 0:
            ws.cell(i, 7).fill = red
    last = 1 + len(grades)
    ws.cell(last + 2, 1, "说明：带宽、级差都按百分数填（20 = 20%）；重叠度为负说明两级之间有断层，"
                         "为 0 表示刚好接上，100% 表示上级下限压到下级下限。").font = Font(color="808080", size=9)

    # 三、每级一页
    used = {"总览", "带宽", "总表", "偏离清单", "调薪测算"}
    for g in grades:
        ws = wb.create_sheet(sheet_name(g["code"], used))
        ws["A1"] = (f"{g['code']} {g['gname']}：中位值 {money(g['mid'])}，"
                    f"带宽 {money(g['lo'])}–{money(g['hi'])}")
        ws["A1"].font = Font(bold=True, size=12)
        head = ["姓名", "部门", "入职日期", "司龄", "绩效等级", "月薪", "带宽位置%",
                "套档结论", "目标值", "绩效系数", "建议调薪", "新薪资", "新位置%", "提示"]
        head_row(ws, head, [10, 12, 11, 10, 9, 10, 10, 14, 10, 8, 10, 10, 9, 34], hr=3, freeze=None)
        rows = by_grade.get(g["code"], [])
        for i, p in enumerate(rows, 4):
            vals = [p["name"], p["dept"], p["hire"], p["tenure"], p["perf"], p["salary"],
                    round(p["pos"], 1) if p["pos"] is not None else None, p["verdict"],
                    round(p["target"], 0) if p["target"] is not None else None,
                    p["coeff"] if p["pos"] is not None else None, p["raise"], p["new_salary"],
                    round(p["new_pos"], 1) if p["new_pos"] is not None else None,
                    "；".join(p["note"])]
            for j, v in enumerate(vals, 1):
                c = ws.cell(i, j, v)
                if j == 3:
                    c.number_format = "yyyy-mm-dd"
                elif j in (6, 9, 11, 12):
                    c.number_format = "#,##0"
                elif j in (7, 13):
                    c.number_format = "0.0"
                elif j == 10:
                    c.number_format = "0.00"
                if j in (5, 7, 8, 10, 13):
                    c.alignment = Alignment(horizontal="center")
                if j == 14:
                    c.alignment = Alignment(wrap_text=True, vertical="top")
            if p["pos"] is not None and p["pos"] < 0:
                ws.cell(i, 8).fill = red
            elif p["pos"] is not None and p["pos"] > 100:
                ws.cell(i, 8).fill = red
            elif p["pos"] is not None and (p["pos"] < 10 or p["pos"] > 90):
                ws.cell(i, 8).fill = yellow

    # 四、总表
    ws = wb.create_sheet("总表")
    head = ["序号", "姓名", "部门", "职级", "职级名称", "入职日期", "司龄", "绩效等级", "月薪",
            "中位值", "下限", "上限", "带宽位置%", "套档结论", "偏离额", "目标值", "绩效系数",
            "建议调薪", "新薪资", "新位置%", "提示"]
    head_row(ws, head, [5, 10, 12, 7, 13, 11, 10, 9, 10, 10, 10, 10, 10, 14, 9, 10, 8, 9, 10, 9, 40])
    for i, p in enumerate(ps, 2):
        g = p["band"] or {}
        dev = (p["salary"] - (g.get("lo") or 0)) if p["salary"] is not None and g.get("lo") is not None else None
        vals = [i - 1, p["name"], p["dept"], p["grade"] or p["grade_raw"], g.get("gname", ""),
                p["hire"], p["tenure"], p["perf"], p["salary"], g.get("mid"), g.get("lo"), g.get("hi"),
                round(p["pos"], 1) if p["pos"] is not None else None, p["verdict"],
                round(dev, 0) if dev is not None else None,
                round(p["target"], 0) if p["target"] is not None else None,
                p["coeff"] if p["pos"] is not None else None, p["raise"], p["new_salary"],
                round(p["new_pos"], 1) if p["new_pos"] is not None else None,
                "；".join(p["note"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 6:
                c.number_format = "yyyy-mm-dd"
            elif j in (9, 10, 11, 12, 15, 16, 18, 19):
                c.number_format = "#,##0"
            elif j in (13, 20):
                c.number_format = "0.0"
            elif j == 17:
                c.number_format = "0.00"
            if j in (1, 4, 8, 13, 14, 17, 20):
                c.alignment = Alignment(horizontal="center")
            if j == 21:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        if p["pos"] is not None and (p["pos"] < 0 or p["pos"] > 100):
            for j in (9, 13, 14):
                ws.cell(i, j).fill = red
        elif p["pos"] is None and p["salary"] is not None:
            ws.cell(i, 14).fill = grey

    # 五、偏离清单
    ws = wb.create_sheet("偏离清单")
    head = ["类型", "姓名", "部门", "职级", "月薪", "下限", "上限", "偏离额", "偏离%", "说明"]
    head_row(ws, head, [10, 10, 12, 7, 10, 10, 10, 10, 9, 46])
    rows = []
    for p in ps:
        g = p["band"] or {}
        if p["pos"] is None or g.get("lo") is None:
            continue
        if p["pos"] < 0:
            rows.append((0, "低于下限", p, p["salary"] - g["lo"], p["pos"]))
        elif p["pos"] > 100:
            rows.append((1, "高于上限", p, p["salary"] - g["hi"], p["pos"] - 100))
    rows.sort(key=lambda x: (x[0], -abs(x[3])))
    for i, (_, kind, p, dev, pctdev) in enumerate(rows, 2):
        g = p["band"]
        hint = ("月薪低于本级下限：确认是定级偏高、还是薪资偏低；调薪时优先补到带宽内"
                if kind == "低于下限" else
                "月薪高于本级上限：不降薪，建议冻结调薪、转一次性奖励，或按实际职责重新定级")
        if any("跨级" in n for n in p["note"]):
            hint += "。" + "；".join(n for n in p["note"] if "跨级" in n)
        vals = [kind, p["name"], p["dept"], p["grade"], p["salary"], g["lo"], g["hi"],
                round(dev, 0), round(pctdev, 1), hint]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (5, 6, 7, 8):
                c.number_format = "#,##0"
            elif j == 9:
                c.number_format = "0.0"
            if j in (1, 4, 9):
                c.alignment = Alignment(horizontal="center")
            if j == 10:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        if kind == "低于下限":
            for j in (1, 9):
                ws.cell(i, j).fill = yellow
        else:
            for j in (1, 9):
                ws.cell(i, j).fill = red
    if not rows:
        ws.cell(2, 1, "·")
        ws.cell(2, 2, "没有超带宽的人")

    # 六、调薪测算
    ws = wb.create_sheet("调薪测算")
    ws["A1"] = (f"调薪测算（目标位置 {target_pct:g} 分位；金额 = max(0, 目标值 − 现月薪) × 绩效系数；"
                "已超上限的不降薪）")
    ws["A1"].font = Font(bold=True, size=12)
    head = ["序号", "姓名", "部门", "职级", "月薪", "目标值", "绩效系数", "建议调薪",
            "新薪资", "涨幅%", "新位置%", "备注"]
    head_row(ws, head, [5, 10, 12, 7, 10, 10, 8, 10, 10, 8, 9, 38], hr=3)
    rs = [p for p in ps if p["raise"] is not None]
    rs.sort(key=lambda p: (-p["raise"], p["name"]))
    for i, p in enumerate(rs, 4):
        rate = p["raise"] / p["salary"] if p["salary"] else None
        vals = [i - 3, p["name"], p["dept"], p["grade"], p["salary"], p["target"], p["coeff"],
                p["raise"], p["new_salary"], rate, p["new_pos"], "；".join(p["note"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (5, 6, 8, 9):
                c.number_format = "#,##0"
            elif j in (7,):
                c.number_format = "0.00"
            elif j in (10, 11):
                c.number_format = "0.00%"
            if j in (1, 4, 7, 10, 11):
                c.alignment = Alignment(horizontal="center")
            if j == 12:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        if p["raise"] > 0:
            ws.cell(i, 8).fill = green
    r = 4 + len(rs)
    ws.cell(r, 1, "合计").font = Font(bold=True)
    ws.cell(r, 4, f"{len(raise_people)} 人调薪")
    ws.cell(r, 5, sum(p["salary"] for p in rs))
    ws.cell(r, 8, monthly).font = Font(bold=True)
    ws.cell(r, 5).number_format = "#,##0"
    ws.cell(r, 8).number_format = "#,##0"
    ws.cell(r + 1, 1, "年化").font = Font(bold=True)
    ws.cell(r + 1, 8, monthly * PAY_MONTHS).number_format = "#,##0"
    ws.cell(r + 1, 9, f"约 {money(monthly * PAY_MONTHS)} 元/年").font = Font(color="808080")

    wb.save(str(out))


# ---------- Markdown ----------

def write_md(out, ctx):
    grades, ps = ctx["grades"], ctx["people"]
    today, target_pct, perf_map = ctx["today"], ctx["target"], ctx["perf_map"]
    placed = [p for p in ps if p["pos"] is not None]
    low = sorted([p for p in placed if p["pos"] < 0], key=lambda p: p["pos"])
    high = sorted([p for p in placed if p["pos"] > 100], key=lambda p: -p["pos"])
    raises = [p for p in ps if p["raise"] is not None]
    raise_people = sorted([p for p in raises if p["raise"] > 0], key=lambda p: -p["raise"])
    monthly = sum(p["raise"] for p in raises)
    base_sum = sum(p["salary"] for p in raises if p["salary"])
    bad = [e for e in ctx["errors"] if e[0] == "✘"]
    warn = [e for e in ctx["errors"] if e[0] == "⚠"]

    def who(p):
        tail = "·".join(x for x in (p["dept"], p["grade"]) if x)
        return f"{p['name']}（{tail}）" if tail else p["name"]

    L = []
    L.append("# 薪酬带宽与套档说明\n")
    L.append(f"基准日 {today.isoformat()}　｜　职级 {len(grades)} 级、在册 {len(ps)} 人　｜　"
             f"数据来源：{ctx['src']}\n")
    L.append("## 一、带宽口径\n")
    L += [
        "- 中位值：表里填了就用表里的；只有样本薪酬的取中位数（多个样本用 / 或 、 隔开）；"
        "都没有的按上一级中位值 ×（1 + 本级级差%）推出来。",
        "- 下限 = 中位值 ×（1 − 带宽%），上限 = 中位值 ×（1 + 带宽%）。带宽写 20 表示上下各 20%；"
        f"没写带宽按 {DEFAULT_BAND * 100:g}%。表里直接给了下限和上限的，以表里的为准。",
        "- 级差（表里）= 这一级中位值比上一级高多少；实际级差 = 本级中位值 ÷ 上一级中位值 − 1，"
        "两者不一致的，以实际级差为准核对。",
        "- 重叠度 = （下级上限 − 上级下限）÷ 下级带宽。100% 表示上级下限压在下级下限，"
        "0% 表示刚好接上，负数表示两级之间有断层（中间有一段没有档）。",
        f"- 带宽位置 =（月薪 − 下限）÷（上限 − 下限）× 100%。目标位置默认 {target_pct:g} 分位"
        f"（50 = 中位值），可用 --target 改。",
    ]
    L.append("\n## 二、各级带宽\n")
    L.append("| 职级 | 名称 | 中位值 | 下限 | 上限 | 带宽 | 级差（表里） | 实际级差 | 与下级重叠度 | 人数 |")
    L.append("|---|---|---:|---:|---:|---:|---:|---:|---:|---:|")
    by_grade = {}
    for p in ps:
        by_grade.setdefault(p["grade"], []).append(p)
    for g in grades:
        L.append(f"| {g['code']} | {g['gname']} | {money(g['mid'])} | {money(g['lo'])} | {money(g['hi'])} | "
                 f"{pct(g.get('band_used'), 0) if g.get('band_used') is not None else '—'} | "
                 f"{pct(g['step'], 0) if g['step'] is not None else '—'} | "
                 f"{pct(g['step_actual']) if g['step_actual'] is not None else '—'} | "
                 f"{pct(g['overlap']) if g['overlap'] is not None else '—'} | "
                 f"{len(by_grade.get(g['code'], []))} |")
    L.append(f"\n> 套档结果：带宽内 {len(placed) - len(low) - len(high)} 人，低于下限 {len(low)} 人，"
             f"高于上限 {len(high)} 人；能套档 {len(placed)} 人，其余是职级或月薪缺失。\n")

    L.append("## 三、偏离清单\n")
    if low:
        L.append("### 低于下限\n")
        L.append("| 姓名 | 部门 | 职级 | 月薪 | 下限 | 差多少 | 说明 |")
        L.append("|---|---|---|---:|---:|---:|---|")
        for p in low:
            g = p["band"]
            L.append(f"| {p['name']} | {p['dept'] or '—'} | {p['grade']} | {money(p['salary'])} | "
                     f"{money(g['lo'])} | {money(p['salary'] - g['lo'])} | "
                     f"{'；'.join(['确认定级是否偏高（月薪低于本级下限）'] + p['note'])} |")
        L.append("")
    if high:
        L.append("### 高于上限\n")
        L.append("| 姓名 | 部门 | 职级 | 月薪 | 上限 | 高多少 | 说明 |")
        L.append("|---|---|---|---:|---:|---:|---|")
        for p in high:
            g = p["band"]
            L.append(f"| {p['name']} | {p['dept'] or '—'} | {p['grade']} | {money(p['salary'])} | "
                     f"{money(g['hi'])} | {money(p['salary'] - g['hi'])} | "
                     f"{'；'.join(['不降薪，建议冻结调薪或重新定级'] + p['note'])} |")
        L.append("")
    if not low and not high:
        L.append("没有超带宽的人。\n")

    L.append("## 四、调薪测算\n")
    L.append(f"目标位置 {target_pct:g} 分位，绩效系数：" +
             "、".join(f"{k} {v:g}" for k, v in perf_map.items()) + "（没有绩效等级或认不出的按 1.0）。\n")
    L.append(f"- 需要调薪 {len(raise_people)} 人，月合计 **{money(monthly)} 元**，"
             f"年化约 **{money(monthly * PAY_MONTHS)} 元**，"
             f"占这些人在册月薪的 {pct(monthly / base_sum if base_sum else None, 2)}。")
    L.append(f"- 调薪后仍在带宽内 {sum(1 for p in raise_people if p['new_pos'] is not None and p['new_pos'] <= 100)} 人；"
             f"调后超上限 {sum(1 for p in raise_people if p['new_pos'] is not None and p['new_pos'] > 100)} 人。\n")
    if raise_people:
        L.append("### 调薪金额前 15 人\n")
        L.append("| 姓名 | 部门 | 职级 | 月薪 | 目标值 | 系数 | 建议调薪 | 新薪资 | 涨幅 | 新位置 |")
        L.append("|---|---|---|---:|---:|---:|---:|---:|---:|---:|")
        for p in raise_people[:15]:
            rate = p["raise"] / p["salary"] if p["salary"] else 0
            L.append(f"| {p['name']} | {p['dept'] or '—'} | {p['grade']} | {money(p['salary'])} | "
                     f"{money(p['target'])} | {p['coeff']:g} | {money(p['raise'])} | "
                     f"{money(p['new_salary'])} | {rate * 100:.2f}% | {p['new_pos']:.0f}% |")
        L.append("")
    L.append("### 按职级汇总\n")
    L.append("| 职级 | 人数 | 需调薪人数 | 月调薪合计 | 年化 |")
    L.append("|---|---:|---:|---:|---:|")
    for g in grades:
        group = [p for p in by_grade.get(g["code"], []) if p["raise"]]
        sub = sum(p["raise"] for p in group)
        L.append(f"| {g['code']} | {len(by_grade.get(g['code'], []))} | "
                 f"{sum(1 for p in group if p['raise'] > 0)} | {money(sub)} | {money(sub * PAY_MONTHS)} |")
    L.append("")

    L.append("## 五、数据问题\n")
    if bad or warn:
        for tag, items, title in (("✘", bad, "必须改"), ("⚠", warn, "留意")):
            if not items:
                continue
            L.append(f"**{tag} {title}（{len(items)} 条）**\n")
            L.append("| 级别 | 对象 | 问题 | 怎么改 |")
            L.append("|---|---|---|---|")
            for lv, who_, rn, what, fix in items:
                loc = f"（第 {rn} 行）" if isinstance(rn, int) else ""
                L.append(f"| {lv} | {who_}{loc} | {what} | {fix} |")
            L.append("")
    else:
        L.append("没有查出数据问题。\n")

    L.append("## 六、没算的和要注意的\n")
    for t in [
        "不含社保、公积金、个税、一次性奖金和股权；调薪后的到手工资要按工资表另算。",
        "已超上限的人本次不降薪，调薪金额记 0；要不要处理由公司单独定。",
        "目标值是「带宽内位置」的参考值，不是绩效加薪的全部依据；预算不够时按优先级打折。",
        f"调薪金额四舍五入到元；月薪按 {PAY_MONTHS} 个月年化，有十三薪、年终奖的不含在内。",
        "试用期、入职不满 3 个月的，提示里没有单独排除，是否本次调薪由公司定。",
        "职级和带宽是管理工具，最低工资、同工同酬、劳动合同约定的工资标准不能突破。",
    ]:
        L.append("- " + t)
    L.append("")
    L.append("> " + DISCLAIM)
    out.write_text("\n".join(L) + "\n", encoding="utf-8")


# ---------- 读入 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    if getattr(a, "emp", None):
        ef = hk.need_file(a.emp, ".xlsx", ".xlsm", ".csv", ".xls")
        gbook = read_all(f, getattr(a, "sheet_grade", None))
        ebook = read_all(ef, getattr(a, "sheet_emp", None))
        gn, gh, gc, grows = pick(gbook, "grade", need=("grade",))
        en, eh, ec, erows = pick(ebook, "emp", need=("name",))
        src = f"{f.name}（职级表·{gn}） + {ef.name}（人员表·{en}）"
    else:
        book = read_all(f)
        gn, gh, gc, grows = pick(book, "grade", getattr(a, "sheet_grade", None), need=("grade",))
        en, eh, ec, erows = pick(book, "emp", getattr(a, "sheet_emp", None),
                                 need=("name",), exclude=gn)
        src = f"{f.name}（职级表·{gn}、人员表·{en}）"
    if getattr(a, "emp", None) is None and gn == en and f.suffix.lower() != ".csv":
        raise hk.UserError("职级表和人员表认成了同一张表：分别传两个文件，或者用 "
                           "--sheet-grade / --sheet-emp 指定表名")

    grades, errs = parse_grades(grows, gh, gc)
    if not grades:
        raise hk.UserError("职级薪酬表里一行数据都没读到：表头下面要有 职级、中位值（或样本薪酬）")
    grades = build_bands(grades, errs)
    grade_map = {}
    for g in grades:
        grade_map.setdefault(norm(g["code"]), g["code"])
        if g["gname"]:
            grade_map.setdefault(norm(g["gname"]), g["code"])
    ps, emp_errs = parse_emp(erows, eh, ec, grade_map, grades)
    errs += emp_errs
    if not ps:
        raise hk.UserError("在册人员表里一个人都没读到：检查表头下面是不是从第一行就开始空着")

    target = getattr(a, "target", DEFAULT_TARGET)
    if target is None:
        target = DEFAULT_TARGET
    if not 0 <= target <= 100:
        raise hk.UserError("--target 是带宽内的百分位，只能 0–100（默认 50 = 中位值）")
    perf_map = dict(DEFAULT_PERF)
    for part in (getattr(a, "perf", None) or "").replace("，", ",").split(","):
        part = part.strip()
        if not part:
            continue
        if "=" not in part:
            raise hk.UserError(f"--perf 写成 等级=系数，用逗号隔开，如 S=1.2,A=1.1；这里多了「{part}」")
        k, v = part.split("=", 1)
        x = to_num(v)
        if x is None or x <= 0:
            raise hk.UserError(f"--perf 里「{k}」的系数不是正数：{v}")
        perf_map[k.strip()] = x
    today = parse_date(getattr(a, "today", None)) if getattr(a, "today", None) else date.today()
    if today is None:
        raise hk.UserError("--today 要写成 2026-06-30 这样")

    ps = place(ps, grades, target, perf_map, today)
    errs = errs + validate(grades, ps, grade_map)
    order_map = {"✘": 0, "⚠": 1, "·": 2}
    errs.sort(key=lambda x: (order_map.get(x[0], 9), x[2] if isinstance(x[2], int) else 10 ** 9))
    return {"grades": grades, "people": ps, "errors": errs, "src": src, "today": today,
            "target": target, "perf_map": perf_map, "file": f, "sheets": (gn, en)}


# ---------- 命令 ----------

def cmd_band(a):
    ctx = load(a)
    grades, ps = ctx["grades"], ctx["people"]
    placed = [p for p in ps if p["pos"] is not None]
    low = [p for p in placed if p["pos"] < 0]
    high = [p for p in placed if p["pos"] > 100]
    raises = [p for p in ps if p["raise"] is not None]
    raise_people = [p for p in raises if p["raise"] > 0]
    monthly = sum(p["raise"] for p in raises)
    base_sum = sum(p["salary"] for p in raises if p["salary"])
    bad = [e for e in ctx["errors"] if e[0] == "✘"]

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "薪酬套档结果.xlsx")
    md = hk.new_path(out_dir / "调薪说明.md")
    write_xlsx(xls, ctx)
    write_md(md, ctx)

    gn, en = ctx["sheets"]
    print(f"读表：{ctx['file'].name}　职级表「{gn}」、人员表「{en}」")
    print(f"职级 {len(grades)} 级、在册 {len(ps)} 人　基准日 {ctx['today'].isoformat()}　"
          f"目标位置 {ctx['target']:g} 分位")

    print(f"\n一、带宽（{len(grades)} 级）")
    rows = []
    for g in grades:
        rows.append([g["code"], g["gname"], money(g["mid"]), money(g["lo"]), money(g["hi"]),
                     pct(g.get("band_used"), 0) if g.get("band_used") is not None else "—",
                     pct(g["step_actual"]) if g["step_actual"] is not None else "—",
                     pct(g["overlap"]) if g["overlap"] is not None else "—"])
    print_table(["职级", "名称", "中位值", "下限", "上限", "带宽", "实际级差", "重叠度"], rows[:12])
    if len(rows) > 12:
        print(f"  （还有 {len(rows) - 12} 级，见「带宽」页）")

    print(f"\n二、套档：带宽内 {len(placed) - len(low) - len(high)} 人，低于下限 {len(low)} 人，"
          f"高于上限 {len(high)} 人")
    out = []
    for p in low[:6]:
        out.append([p["name"], p["dept"] or "—", p["grade"], money(p["salary"]),
                    money(p["band"]["lo"]), "低于下限"])
    for p in high[:6]:
        out.append([p["name"], p["dept"] or "—", p["grade"], money(p["salary"]),
                    money(p["band"]["hi"]), "高于上限"])
    if out:
        print_table(["姓名", "部门", "职级", "月薪", "边界", "结论"], out)

    print(f"\n三、调薪：{len(raise_people)} 人，月合计 {money(monthly)} 元，"
          f"年化 {money(monthly * PAY_MONTHS)} 元（占在册月薪 {pct(monthly / base_sum if base_sum else None, 2)}）")
    top = sorted(raise_people, key=lambda p: -p["raise"])[:8]
    if top:
        print_table(["姓名", "部门", "职级", "月薪", "目标值", "系数", "调薪", "新薪资"],
                    [[p["name"], p["dept"] or "—", p["grade"], money(p["salary"]),
                      money(p["target"]), f"{p['coeff']:g}", money(p["raise"]),
                      money(p["new_salary"])] for p in top])

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {sum(1 for e in ctx['errors'] if e[0] == '⚠')} 条"
          + ("（先跑 check，看每条怎么改）" if bad else ""))

    print("\n已生成：")
    print(f"  {xls}")
    print(f"    总览、带宽、{len(grades)} 个职级各一页、总表、偏离清单、调薪测算")
    print(f"  {md}")
    print("    口径、各级带宽、偏离清单、调薪测算、数据问题、没算的")
    print("口径：下限/上限 = 中位值 ×（1 ∓ 带宽%）；重叠度 =（下级上限 − 上级下限）÷ 下级带宽；"
          "调薪只补到目标位置，已超上限的不降薪。")
    return 0


def cmd_check(a):
    ctx = load(a)
    errs = ctx["errors"]
    bad = [e for e in errs if e[0] == "✘"]
    warn = [e for e in errs if e[0] == "⚠"]
    info = [e for e in errs if e[0] == "·"]
    gn, en = ctx["sheets"]
    print(f"薪酬数据检查：{ctx['file'].name}　职级表「{gn}」、人员表「{en}」")
    print(f"职级 {len(ctx['grades'])} 级、在册 {len(ctx['people'])} 人")
    print()

    def dump(items, tag, head):
        if not items:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items)}）")
        for i, (lv, who, row, what, fix) in enumerate(items, 1):
            loc = f"（第 {row} 行）" if isinstance(row, int) else ""
            print(f"  {i}. {who}{loc}　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：职级缺失、薪资非数字或为 0、级差为负、上下限倒挂")
    print()
    dump(warn, "⚠", "留意：重名、缺部门、日期和绩效等级认不出")
    print()
    dump(info, "·", "看情况：提醒一下，不算错")
    print(f"\n合计：{len(ctx['people'])} 人，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉再跑 band：级差为负、上下限倒挂会让整级人的套档位置都算错。")
    else:
        print("✘ 没有；可以跑 band 出套档结果和调薪说明。")
    return 0


def sample_path(base, name):
    p = Path(base).expanduser()
    if p.suffix.lower() in (".xlsx", ".xls", ".csv"):
        p = p.parent
    return hk.new_path(p / name)


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    base = a.out or Path.cwd()
    g_out = sample_path(base, "职级薪酬表.xlsx")
    e_out = sample_path(base, "在册人员.xlsx")

    grades = [
        ("P1", "助理专员", 5000, 25, None, None, None),
        ("P2", "专员", 6500, 25, 30, None, None),
        ("P3", "高级专员", 8500, 20, -5, None, None),
        ("P4", "主管", 11000, 20, 29.4, None, None),
        ("P5", "高级主管", 14000, 20, 27.3, None, None),
        ("P6", "经理", 18000, 20, 28.6, None, None),
        ("P7", "高级经理", 23000, 20, 27.8, None, None),
        ("P8", "总监", 30000, 25, 30.4, 33000, 27000),
    ]
    people = [
        ("张伟", "技术部", "P5", 14000, "2021-03-01", "A"),
        ("王芳", "财务部", "P4", 10500, "2019-07-15", "B"),
        ("李娜", "销售部", "P6", 20500, "2018-05-20", "A"),
        ("刘洋", "生产部", "P3", 6500, "2022-09-01", "B"),
        ("陈静", "质量部", "P2", 8300, "2020-11-03", "A"),
        ("杨帆", "技术部", "P4", 14000, "2017-04-10", "S"),
        ("赵磊", "生产部", "P7", 18000, "2015-06-01", "B"),
        ("孙悦", "行政部", "P1", 4000, "2024-08-12", "C"),
        ("周强", "生产部", "P5", 17000, "2019-02-18", "A"),
        ("吴敏", "销售部", "P3", 9500, "2021-10-25", "B"),
        ("郑凯", "技术部", "P4", 8800, "2023-03-06", "C"),
        ("冯雪", "行政部", "P2", 0, "2024-02-19", "B"),
        ("何军", "生产部", "P6", "面议", "2016-08-01", "A"),
        ("许倩", "财务部", "", 9800, "2020-05-11", "B"),
        ("曹阳", "销售部", "P9", 12000, "2022-01-17", "B"),
        ("邓超", "技术部", "P1", 7000, "2025-01-06", "A"),
        ("袁媛", "财务部", "P7", 25000, "2014-09-22", "A"),
        ("付强", "生产部", "P6", 16000, "2020-07-13", "B"),
        ("彭丽", "行政部", "P8", 30000, "2013-12-02", "A"),
        ("王小雨", "技术部", "P3", 7800, "2023-06-19", "B"),
        ("张伟", "技术部", "P5", 14000, "2021-03-01", "A"),
        ("马丽", "", "P3", 10000, "2019-10-08", "C"),
        ("高翔", "销售部", "P6", 22000, "2018-01-29", "S"),
        ("唐悦", "行政部", "P2", 6000, "2024-05-06", "E"),
        ("林娜", "质量部", "P1", 5000, "去年", "B"),
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "职级薪酬"
    ws["A1"] = "示例职级薪酬表（中位值、带宽%、级差% 都是编的；P8 的上下限故意填反，P3 的级差故意写成负数）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["职级", "职级名称", "中位值", "带宽%", "级差%", "下限", "上限"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(grades, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j in (3, 6, 7):
                c.number_format = "#,##0"
            if j >= 4:
                c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([9, 14, 11, 9, 9, 11, 11], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(g_out))

    wb = Workbook()
    ws = wb.active
    ws.title = "在册人员"
    ws["A1"] = "示例在册人员表（姓名、部门、职级、月薪、入职日期、绩效等级；故意留了 10 处问题）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["姓名", "部门", "职级", "月薪", "入职日期", "绩效等级"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(people, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 4:
                c.number_format = "#,##0"
            if j in (3, 6):
                c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([10, 12, 8, 11, 12, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(e_out))

    print(f"已存：{g_out}")
    print(f"已存：{e_out}")
    print(f"职级 {len(grades)} 级；在册 {len(people)} 人。故意留了 10 处问题，用来试 check 能不能找出来：")
    print("  1. P8 下限 33000 高于上限 27000（上下限倒挂）")
    print("  2. P3 级差写成 -5（级差为负）")
    print("  3. 冯雪 月薪 0")
    print("  4. 何军 月薪写「面议」（非数字）")
    print("  5. 许倩 没填职级")
    print("  6. 曹阳 职级 P9 在职级表里没有")
    print("  7. 张伟 出现两次（重名）")
    print("  8. 马丽 没填部门")
    print("  9. 唐悦 绩效等级 E 认不出（系数按 1.0）")
    print(" 10. 林娜 入职日期写「去年」（认不出）")
    print("\n其他是正常数据：工资有在带宽内的（张伟、王芳）、低于下限的（刘洋、赵磊）、"
          "高于上限的（陈静、杨帆、周强、邓超、高翔），超带宽的会给出跨级提示。")
    print("\n接着跑：check 职级薪酬表.xlsx 在册人员.xlsx")
    print("        band 职级薪酬表.xlsx 在册人员.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读职级表和人员表、能写套档 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("调薪说明 Markdown 是手写的，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="sb.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    for name, helptxt in (("band", "出套档 Excel（每级一页、总表、偏离清单、调薪测算）和调薪说明 Markdown"),
                          ("check", "查数据：职级缺失、薪资非数字或为 0、级差为负、上下限倒挂")):
        c = s.add_parser(name, help=helptxt)
        c.add_argument("file", help="职级薪酬表；两张表在同一个 Excel 里时只传这一个")
        c.add_argument("emp", nargs="?", help="在册人员表（单独一个文件时）")
        c.add_argument("--sheet-grade", help="职级表叫什么（不指定就自动找）")
        c.add_argument("--sheet-emp", help="人员表叫什么（不指定就自动找）")
        c.add_argument("--today", help="按哪天算司龄（默认今天）")
        if name == "band":
            c.add_argument("--target", type=float, default=DEFAULT_TARGET,
                           help="目标位置，带宽内的百分位（默认 50 = 中位值）")
            c.add_argument("--perf", help="绩效系数，如 S=1.2,A=1.1,B=1.0,C=0.9,D=0.8")
            c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("sample", help="造示例：职级薪酬表.xlsx 和 在册人员.xlsx，故意留 10 处问题")
    c.add_argument("--out", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"band": cmd_band, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
