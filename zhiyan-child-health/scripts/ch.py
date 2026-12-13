"""儿科健康档案：把散在各处的疫苗本、体检单、身高体重记录汇成一份能查、能提醒、能带去医院的档案。
按国家免疫规划（0–6 岁）排疫苗接种计划，对照已种记录算「已种 / 逾期 / 待种」；体检记录算 BMI、
按内置 0–6 岁身高体重参考表估百分位区间、标出生长趋势的异常；出 Excel 档案、.ics 日历提醒
和 Word 说明。全部本机算，不联网、不调模型、不上传孩子的信息。"""
from __future__ import annotations

import argparse
import calendar
import csv
import datetime as dt
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

# ---------------------------------------------------------------- 疫苗计划

# 国家免疫规划疫苗儿童免疫程序（0–6 岁，国家卫健委 2021 年版口径的精简版）：
# (归一名, 显示名, 剂次, 应种月龄, 备注)
NIP = [
    ("乙肝", "乙肝疫苗", 1, 0, "出生后 24 小时内"),
    ("乙肝", "乙肝疫苗", 2, 1, ""),
    ("乙肝", "乙肝疫苗", 3, 6, ""),
    ("卡介苗", "卡介苗", 1, 0, "出生后尽早，皮内注射"),
    ("脊灰", "脊灰疫苗", 1, 2, "灭活 IPV"),
    ("脊灰", "脊灰疫苗", 2, 3, "灭活 IPV"),
    ("脊灰", "脊灰疫苗", 3, 4, "减毒 bOPV"),
    ("脊灰", "脊灰疫苗", 4, 48, "4 岁，减毒 bOPV"),
    ("百白破", "百白破疫苗", 1, 3, ""),
    ("百白破", "百白破疫苗", 2, 4, ""),
    ("百白破", "百白破疫苗", 3, 5, ""),
    ("百白破", "百白破疫苗", 4, 18, ""),
    ("白破", "白破疫苗", 1, 72, "6 岁"),
    ("麻腮风", "麻腮风疫苗", 1, 8, "8 月龄"),
    ("麻腮风", "麻腮风疫苗", 2, 18, "18 月龄"),
    ("乙脑", "乙脑减毒活疫苗", 1, 8, ""),
    ("乙脑", "乙脑减毒活疫苗", 2, 24, ""),
    ("A群流脑", "A 群流脑多糖疫苗", 1, 6, ""),
    ("A群流脑", "A 群流脑多糖疫苗", 2, 9, ""),
    ("A+C群流脑", "A+C 群流脑多糖疫苗", 1, 36, ""),
    ("A+C群流脑", "A+C 群流脑多糖疫苗", 2, 72, "6 岁"),
    ("甲肝", "甲肝减毒活疫苗", 1, 18, "灭活疫苗为 18、24 月龄两剂"),
]

# 常见的计划外（自费）疫苗：认得出，但不排计划，只按记录列出
EXTRA_TOKENS = ("水痘", "流感", "肺炎", "轮状", "手足口", "EV71", "HIB", "五联", "四联",
                "三联", "狂犬", "腮腺炎")

# 疫苗本上常见写法 → 归一名的别名；按「越具体越靠前」排，先命中先算
VTOK = [
    ("A+C群流脑", ("A+C", "AC流脑", "流脑AC", "A加C")),
    ("A群流脑", ("A群流脑", "流脑A", "A群")),
    ("百白破", ("百白破", "DTP", "DTAP")),
    ("白破", ("白破", "DT")),
    ("麻腮风", ("麻腮风", "麻风腮", "麻腮", "麻疹", "MMR")),
    ("乙肝", ("乙肝", "乙型肝炎", "HEPB", "HBSAG")),
    ("卡介苗", ("卡介苗", "卡介", "BCG")),
    ("脊灰", ("脊灰", "脊髓灰质炎", "糖丸", "IPV", "BOPV", "OPV")),
    ("乙脑", ("乙脑", "乙型脑炎", "JEV")),
    ("甲肝", ("甲肝", "甲型肝炎", "HEPA")),
]

# ---------------------------------------------------------------- 生长参考
# 0–6 岁，每 3 个月一档：月龄 → (身高中位数 cm, 身高 SD, 体重中位数 kg, 体重 SD)
# 口径：按 WHO 儿童生长标准（0–5 岁）+ WHO 2007 生长参考（5–6 岁）的中位数和标准差整理的
# 精简近似值；0–24 月龄按卧位身长、24 月龄以上按立位身高。只用来估区间、看趋势。
REF = {
    "男": {
        0: (49.9, 1.9, 3.3, 0.45), 3: (61.4, 2.2, 6.4, 0.75), 6: (67.6, 2.4, 7.9, 0.85),
        9: (72.0, 2.6, 8.9, 0.95), 12: (75.7, 2.9, 9.6, 1.00), 15: (79.1, 3.0, 10.3, 1.05),
        18: (82.3, 3.1, 10.9, 1.10), 21: (85.1, 3.2, 11.5, 1.15), 24: (87.1, 3.3, 12.2, 1.20),
        27: (89.2, 3.4, 12.7, 1.25), 30: (91.2, 3.5, 13.3, 1.30), 33: (93.3, 3.6, 13.8, 1.35),
        36: (96.1, 3.7, 14.3, 1.40), 39: (98.0, 3.8, 14.8, 1.45), 42: (99.9, 3.9, 15.3, 1.50),
        45: (101.6, 4.0, 15.8, 1.55), 48: (103.3, 4.1, 16.3, 1.60), 51: (105.0, 4.2, 16.8, 1.65),
        54: (106.7, 4.3, 17.3, 1.70), 57: (108.3, 4.4, 17.8, 1.75), 60: (110.0, 4.5, 18.3, 1.80),
        63: (111.5, 4.6, 18.8, 1.85), 66: (113.0, 4.7, 19.3, 1.90), 69: (114.5, 4.8, 19.9, 1.95),
        72: (116.0, 4.9, 20.5, 2.00),
    },
    "女": {
        0: (49.1, 1.8, 3.2, 0.40), 3: (59.8, 2.1, 5.8, 0.70), 6: (65.7, 2.3, 7.3, 0.80),
        9: (70.1, 2.5, 8.2, 0.90), 12: (74.0, 2.8, 8.9, 0.95), 15: (77.5, 2.9, 9.6, 1.00),
        18: (80.7, 3.0, 10.2, 1.10), 21: (83.7, 3.1, 10.9, 1.20), 24: (85.7, 3.2, 11.5, 1.30),
        27: (87.8, 3.3, 12.1, 1.35), 30: (90.0, 3.4, 12.7, 1.40), 33: (92.2, 3.5, 13.3, 1.45),
        36: (95.1, 3.6, 13.9, 1.50), 39: (97.0, 3.7, 14.5, 1.55), 42: (99.0, 3.8, 15.0, 1.60),
        45: (100.8, 3.9, 15.6, 1.65), 48: (102.7, 4.0, 16.1, 1.70), 51: (104.4, 4.1, 16.6, 1.75),
        54: (106.2, 4.2, 17.2, 1.80), 57: (107.8, 4.3, 17.7, 1.85), 60: (109.4, 4.4, 18.2, 1.90),
        63: (110.9, 4.5, 18.7, 1.95), 66: (112.2, 4.6, 19.2, 2.00), 69: (113.6, 4.7, 19.7, 2.05),
        72: (115.0, 4.8, 20.2, 2.10),
    },
}
BANDS = ("低于 P3", "P3–P15", "P15–P85", "P85–P97", "高于 P97")
REF_MAX = 72          # 参考表到 6 岁
GRACE = 30            # 超过应种日期 30 天还没种，记「逾期」

DISCLAIM = ("百分位按内置的 0–6 岁身高体重参考表估（参考 WHO 儿童生长标准整理的精简近似值，"
            "每 3 个月一档、按线性插值取月龄），仅作趋势参考，不替代儿保医生判断。")

CHECK_DOCTOR = "儿保门诊 / 接种门诊"

# ---------------------------------------------------------------- 日期、月龄


def parse_date(v):
    """认 2023-06-04 / 2023/6/4 / 2023.6.4 / 2023年6月4日 / 20230604 / Excel 日期。认不出返回 None。"""
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v if v is not None else "").strip()
    if not s:
        return None
    s = (s.replace("年", "-").replace("月", "-").replace("日", "")
          .replace("/", "-").replace(".", "-").replace("．", "-"))
    s = re.sub(r"\s+", "", s).rstrip("-")
    m = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        try:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})", s)
    if m:
        try:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def add_months(d, n):
    """日期加 n 个月，月底对齐（1 月 31 日 + 1 个月 = 2 月 28/29 日）。"""
    y, mo = divmod(d.month - 1 + int(n), 12)
    y += d.year
    mo += 1
    return dt.date(y, mo, min(d.day, calendar.monthrange(y, mo)[1]))


def months_between(birth, d):
    """整月龄：不满一个月不算。"""
    m = (d.year - birth.year) * 12 + (d.month - birth.month)
    if d.day < birth.day:
        m -= 1
    return m


def fmt_age(m):
    if m is None:
        return "—"
    if m < 0:
        return f"出生前 {-m} 个月"
    y, mo = divmod(m, 12)
    if y and mo:
        return f"{y} 岁 {mo} 个月"
    if y:
        return f"{y} 岁"
    return f"{mo} 个月"


def today_of(s):
    if not s:
        return dt.date.today()
    d = parse_date(s)
    if d is None:
        raise hk.UserError(f"--today「{s}」不是日期，写 2025-12-01 这样")
    return d


# ---------------------------------------------------------------- 读表

COL = {
    "name": ("孩子姓名", "宝宝姓名", "儿童姓名", "小朋友姓名", "姓名", "名字"),
    "birth": ("出生日期", "出生年月日", "生日", "出生年月", "出生"),
    "sex": ("性别",),
    "measure": ("测量日期", "体检日期", "检查日期", "测量时间", "日期"),
    "age_m": ("月龄", "月龄数"),
    "age_y": ("年龄", "年龄岁"),
    "height": ("身高", "身长"),
    "weight": ("体重",),
    "head": ("头围",),
    "vaccine": ("疫苗名称", "接种疫苗", "疫苗种类", "疫苗"),
    "dose": ("剂次", "针次", "第几剂", "第几针"),
    "vdate": ("接种日期", "接种时间", "打针日期"),
    "note": ("备注", "说明"),
}
FLAT = sorted(((a, k) for k, v in COL.items() for a in v), key=lambda x: -len(x[0]))


def nh(s):
    t = str(s if s is not None else "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t)


def find_cols(cells):
    cols = {}
    for ci, c in enumerate(cells):
        t = nh(c)
        if not t:
            continue
        for alias, key in FLAT:
            if t == alias or t.startswith(alias):
                cols.setdefault(key, ci)
                break
    return cols


def kind_of(cols):
    if "birth" in cols:
        return "profile"
    if "vaccine" in cols or "vdate" in cols:
        return "vaccine"
    if "height" in cols or "weight" in cols or "measure" in cols:
        return "growth"
    return None


def sheets_of(f):
    """逐工作表给 (名字, 二维单元格)。.csv 当一张表。"""
    if f.suffix.lower() == ".csv":
        raw = f.read_bytes()
        text = None
        for enc in ("utf-8-sig", "gb18030"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            text = raw.decode("utf-8", "replace")
        yield f.stem, [row for row in csv.reader(text.splitlines())]
        return
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx 和 .csv") from None
    try:
        for ws in wb.worksheets:
            yield ws.title, [list(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()


def load(f):
    """返回 (类型, 列位置, [(行号, 单元格)], 工作表名)。"""
    for sheet, cells in sheets_of(f):
        hrow = cols = None
        for i, row in enumerate(cells[:12]):
            c = find_cols(row)
            if kind_of(c):
                hrow, cols = i, c
                break
        if hrow is None:
            continue
        recs = [(ri, row) for ri, row in enumerate(cells[hrow + 1:], start=hrow + 2)
                if any(v not in (None, "") for v in row)]
        return kind_of(cols), cols, recs, sheet
    raise hk.UserError(
        f"{f.name} 里没认出表头：孩子档案要有「孩子姓名 / 出生日期 / 性别」，"
        f"体检记录要有「测量日期 / 身高 / 体重」，疫苗记录要有「疫苗名称 / 剂次 / 接种日期」")


def cell(row, cols, key):
    j = cols.get(key)
    return row[j] if j is not None and j < len(row) else None


def num(v):
    if v is None or v == "" or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    for unit in ("厘米", "公分", "公斤", "千克", "cm", "CM", "Cm", "kg", "KG", "Kg", "ml", "ML"):
        s = s.replace(unit, "")
    if s in ("", "-", "—", "–", "/"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def sex_of(v):
    s = nh(v)
    if s in ("男", "男孩", "男童", "儿子", "男性", "M", "m", "male", "Male"):
        return "男"
    if s in ("女", "女孩", "女童", "女儿", "女性", "F", "f", "female", "Female"):
        return "女"
    return None


def vkey(s):
    t = re.sub(r"[（(][^）)]*[）)]", "", str(s if s is not None else ""))
    t = re.sub(r"[\s　·、,，]", "", t)
    for w in ("疫苗", "菌苗", "免费", "自费", "进口", "国产", "第", "剂", "针"):
        t = t.replace(w, "")
    return t.upper()


def vcanon(s):
    t = vkey(s)
    if not t:
        return None
    for canon, toks in VTOK:
        if any(vkey(x) and vkey(x) in t for x in toks):
            return canon
    return None


def read_profile(f, today):
    kind, cols, recs, sheet = load(f)
    if kind != "profile":
        raise hk.UserError(f"{f.name} 不是孩子档案：表头要有「孩子姓名」「出生日期」「性别」")
    if not recs:
        raise hk.UserError(f"{f.name} 里只有表头、没有数据行")
    ri, row = recs[0]
    raw = cell(row, cols, "birth")
    birth = parse_date(raw)
    if birth is None:
        raise hk.UserError(
            f"出生日期「{raw if raw is not None else '（空）'}」读不出来（第 {ri} 行）：写 2023-06-04、"
            f"2023/6/4 或 2023年6月4日 都行")
    if birth > today:
        raise hk.UserError(f"出生日期 {birth} 在今天（{today}）之后，先把日期改对")
    if birth.year < 2000:
        raise hk.UserError(f"出生日期 {birth} 看着不对（这个技能给 0–6 岁的孩子用）")
    sex = sex_of(cell(row, cols, "sex"))
    if sex is None:
        raise hk.UserError(f"性别写「男」或「女」（第 {ri} 行现在是"
                           f"「{cell(row, cols, 'sex') or '空'}」）：身高体重要按性别查参考表")
    name = str(cell(row, cols, "name") or "").strip() or "宝宝"
    return {"name": name, "birth": birth, "sex": sex, "row": ri, "sheet": sheet,
            "extra": len(recs) - 1}


def read_growth(f):
    """返回 (记录, 问题)。记录按测量日期排序。"""
    kind, cols, recs, sheet = load(f)
    if kind != "growth":
        raise hk.UserError(f"{f.name} 不是体检记录：表头要有「测量日期」「身高」「体重」")
    rows, bad = [], []
    for ri, row in recs:
        raw = cell(row, cols, "measure")
        d = parse_date(raw)
        h = num(cell(row, cols, "height"))
        w = num(cell(row, cols, "weight"))
        head = num(cell(row, cols, "head"))
        age_given = num(cell(row, cols, "age_m"))
        if age_given is None and num(cell(row, cols, "age_y")) is not None:
            age_given = num(cell(row, cols, "age_y")) * 12
        if d is None:
            bad.append((ri, f"测量日期「{raw if raw is not None else '（空）'}」读不出来"))
            continue
        if h is None and w is None:
            bad.append((ri, "身高、体重都空着，这行没内容"))
            continue
        rows.append({"row": ri, "date": d, "h": h, "w": w, "head": head,
                     "age_given": age_given})
    rows.sort(key=lambda x: (x["date"], x["row"]))
    return rows, bad


def read_vaccine(f):
    """返回 (记录, 问题)。记录里带归一名和原始剂次。"""
    kind, cols, recs, sheet = load(f)
    if kind != "vaccine":
        raise hk.UserError(f"{f.name} 不是疫苗记录：表头要有「疫苗名称」「剂次」「接种日期」")
    rows, bad = [], []
    for ri, row in recs:
        name = cell(row, cols, "vaccine")
        raw_date = cell(row, cols, "vdate")
        d = parse_date(raw_date)
        canon = vcanon(name)
        if not nh(name):
            bad.append((ri, "疫苗名称空着"))
            continue
        if canon is None:
            if any(vkey(t) in vkey(name) for t in EXTRA_TOKENS):
                canon = "X:" + vkey(name)
            else:
                bad.append((ri, f"「{name}」不在内置的国家免疫规划名单里，也认不出是哪种自费疫苗，"
                                f"先看疫苗本上的全名"))
                continue
        if d is None:
            bad.append((ri, f"接种日期「{raw_date if raw_date is not None else '（空）'}」读不出来"))
            continue
        dose = num(cell(row, cols, "dose"))
        if dose is not None:
            if dose != int(dose) or not 1 <= int(dose) <= 9:
                bad.append((ri, f"剂次「{cell(row, cols, 'dose')}」不对，写 1、2、3"))
                dose = None
            else:
                dose = int(dose)
        rows.append({"row": ri, "name": str(name).strip(), "canon": canon,
                     "dose": dose, "date": d})
    rows.sort(key=lambda x: (x["date"], x["row"]))
    return rows, bad


# ---------------------------------------------------------------- 疫苗计划


def plan_count(canon):
    return max(d for c, _, d, _, _ in NIP if c == canon)


PLANNED = {c for c, _, _, _, _ in NIP}


def planned_for(canon):
    return canon in PLANNED


def index_vaccines(rows):
    """{(归一名, 剂次): 记录}；没写剂次的按同名记录的时间顺序补号。"""
    idx, groups = {}, {}
    for r in rows:
        groups.setdefault(r["canon"], []).append(r)
    for canon, lst in groups.items():
        used = set()
        for r in lst:
            if r["dose"] and r["dose"] not in used:
                used.add(r["dose"])
                idx[(canon, r["dose"])] = r
        n = 1
        for r in lst:
            if r["dose"] is None:
                while n in used:
                    n += 1
                r["dose"] = n
                used.add(n)
                idx[(canon, n)] = r
                n += 1
    return idx


def build_plan(birth, vacc, today):
    idx = index_vaccines(vacc)
    out = []
    for canon, disp, dose, months, note in NIP:
        due = add_months(birth, months)
        rec = idx.get((canon, dose))
        if rec:
            status, got = "已种", rec["date"]
            say = f"接种于 {got}"
        else:
            got = None
            lag = (today - due).days
            if lag > GRACE:
                status = "逾期"
                say = f"应种 {due}，已过 {lag} 天"
            elif lag >= 0:
                status = "待种"
                say = "已到应种日期，尽快接种"
            else:
                status = "待种"
                say = f"还有 {-lag} 天到期"
        out.append({"canon": canon, "name": disp, "dose": dose, "months": months,
                    "due": due, "status": status, "date": got, "say": say, "note": note})
    planned = {c for c, _, _, _, _ in NIP}
    extra = [r for r in vacc if r["canon"] not in planned]
    return out, extra


# ---------------------------------------------------------------- 生长分析


def ref_at(sex, m):
    tbl = REF[sex]
    m = max(0, min(REF_MAX, m))
    if m in tbl:
        return tbl[m]
    lo = (m // 3) * 3
    hi = min(REF_MAX, lo + 3)
    if hi == lo:
        return tbl[lo]
    r = (m - lo) / 3.0
    return tuple(a + (b - a) * r for a, b in zip(tbl[lo], tbl[hi]))


def band_of(z):
    if z < -2:
        return 0
    if z < -1:
        return 1
    if z <= 1:
        return 2
    if z <= 2:
        return 3
    return 4


def growth_rows(recs, child):
    out = []
    for r in recs:
        m = months_between(child["birth"], r["date"])
        hm, hs, wm, ws = ref_at(child["sex"], m)
        row = dict(r, months=m, h_ref=hm, w_ref=wm, h_z=None, w_z=None,
                   h_idx=None, w_idx=None, h_band="—", w_band="—", bmi=None, notes=[])
        if r["h"] is not None:
            row["h_z"] = (r["h"] - hm) / hs
            row["h_idx"] = band_of(row["h_z"])
            row["h_band"] = BANDS[row["h_idx"]]
            row["h_delta"] = r["h"] - hm
        if r["w"] is not None:
            row["w_z"] = (r["w"] - wm) / ws
            row["w_idx"] = band_of(row["w_z"])
            row["w_band"] = BANDS[row["w_idx"]]
            row["w_delta"] = r["w"] - wm
        if r["h"] and r["w"] and r["h"] > 0:
            row["bmi"] = r["w"] / (r["h"] / 100) ** 2
        if m > REF_MAX:
            row["notes"].append("超过 6 岁，参考表之外，只作记录")
        if row["h_idx"] in (0, 4):
            row["notes"].append("身高在 " + BANDS[row["h_idx"]] + " 区间，建议儿保科评估")
        if row["w_idx"] in (0, 4):
            row["notes"].append("体重在 " + BANDS[row["w_idx"]] + " 区间，建议儿保科评估")
        out.append(row)
    return out


def trend_flags(rows):
    """连续两期下降、一次跨两条主百分位线。"""
    out = []
    for i in range(2, len(rows)):
        for key, label in (("h", "身高"), ("w", "体重")):
            a, b, c = rows[i - 2][key], rows[i - 1][key], rows[i][key]
            if None in (a, b, c) or not c < b < a:
                continue
            out.append(f"{label}连续两期下降：{a:g} → {b:g} → {c:g}"
                       f"（{fmt_age(rows[i - 2]['months'])} → {fmt_age(rows[i]['months'])}），"
                       f"先确认是不是量错了；没量错就看儿保")
    for i in range(1, len(rows)):
        for key, label, bkey in (("h", "身高", "h_idx"), ("w", "体重", "w_idx")):
            a, b = rows[i - 1][bkey], rows[i][bkey]
            if a is None or b is None or abs(b - a) < 2:
                continue
            out.append(f"{label}两期之间跨了两条主百分位线：{BANDS[a]} → {BANDS[b]}"
                       f"（{rows[i - 1]['date']} → {rows[i]['date']}），P3 / P15 / P50 / P85 / P97 是主参考线")
    return out


# ---------------------------------------------------------------- 小工具


def fmt(x, nd=1):
    try:
        return f"{float(x):,.{nd}f}"
    except (TypeError, ValueError):
        return str(x)


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    gap = max(0, n - dw(s))
    return (" " * gap + s) if right else (s + " " * gap)


def esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def fold(line):
    """RFC 5545 折行：每行不超过 75 字节，续行以空格开头，不切坏多字节字符。"""
    raw = line.encode("utf-8")
    if len(raw) <= 75:
        return [line]
    out, cur, limit = [], b"", 75
    for ch in line:
        b = ch.encode("utf-8")
        if len(cur) + len(b) > limit:
            out.append((" " if out else "") + cur.decode("utf-8"))
            cur, limit = b"", 74
        cur += b
    out.append((" " if out else "") + cur.decode("utf-8"))
    return out


# ---------------------------------------------------------------- Excel


def style_head(ws, row, head, fill="DCE6F1"):
    from openpyxl.styles import Alignment, Font, PatternFill
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(horizontal="center", wrap_text=True, vertical="center")


def widths(ws, cols):
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def write_xlsx(out, child, today, plan, extra, rows, flags):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font

    wb = Workbook()
    ws = wb.active
    ws.title = "基本信息"
    ws["A1"] = f"儿科健康档案：{child['name']}"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = ("本机生成，不联网、不上传；" + DISCLAIM)
    ws["A2"].font = Font(size=9, color="787878")
    style_head(ws, 4, ["项目", "内容"])
    stats = {k: sum(1 for p in plan if p["status"] == k) for k in ("已种", "逾期", "待种")}
    info = [
        ("孩子姓名", child["name"]),
        ("出生日期", f"{child['birth']}"),
        ("性别", child["sex"]),
        ("档案生成日", f"{today}"),
        ("月龄", months_between(child["birth"], today)),
        ("年龄", fmt_age(months_between(child["birth"], today))),
        ("疫苗", f"应种 {len(plan)} 剂：已种 {stats['已种']}、逾期 {stats['逾期']}、待种 {stats['待种']}"
                 + (f"；计划外记录 {len(extra)} 条" if extra else "")),
        ("体检", f"{len(rows)} 次记录" + (f"（{rows[0]['date']} ~ {rows[-1]['date']}）" if rows else "")),
        ("疫苗表口径", "国家免疫规划疫苗儿童免疫程序（0–6 岁，国家卫健委 2021 年版口径的精简版）"),
        ("百分位口径", "内置 0–6 岁参考表，每 3 个月一档、线性插值；参考 WHO 儿童生长标准整理"),
        ("一句话", "这不是诊断书，异常提示只是提醒去看儿保，不替代医生的判断"),
    ]
    for i, (k, v) in enumerate(info, 5):
        ws.cell(i, 1, k).font = Font(bold=True)
        c = ws.cell(i, 2, v)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    widths(ws, [16, 86])

    ws2 = wb.create_sheet("疫苗计划")
    ws2["A1"] = f"{child['name']}的疫苗接种计划（按出生日期 {child['birth']} 推算，今天 {today}）"
    ws2["A1"].font = Font(bold=True, size=12)
    head = ["疫苗名称", "剂次", "应种月龄", "应种日期", "状态", "接种日期", "说明"]
    style_head(ws2, 3, head, "FCE4D6")
    r = 4
    for p in plan:
        vals = [p["name"], f"第 {p['dose']} 剂", p["months"], p["due"], p["status"],
                p["date"] if p["date"] else "", p["say"] + ("；" + p["note"] if p["note"] else "")]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(r, j, v)
            if j == 4 and isinstance(v, dt.date):
                c.number_format = "yyyy-mm-dd"
            if j == 6 and isinstance(v, dt.date):
                c.number_format = "yyyy-mm-dd"
        color = {"已种": "548235", "逾期": "C00000", "待种": "BF8F00"}[p["status"]]
        ws2.cell(r, 5).font = Font(color=color, bold=p["status"] != "已种")
        r += 1
    if extra:
        r += 1
        ws2.cell(r, 1, "计划外 / 自费疫苗（不在国家免疫规划里，按接种记录列出）").font = Font(bold=True)
        r += 1
        for j, h in enumerate(["疫苗名称", "剂次", "应种月龄", "应种日期", "状态", "接种日期", "备注"], 1):
            ws2.cell(r, j, h).font = Font(bold=True)
        r += 1
        for e in extra:
            for j, v in enumerate([e["name"], f"第 {e['dose']} 剂" if e["dose"] else "",
                                   "—", "", "已种", e["date"], "计划外"], 1):
                c = ws2.cell(r, j, v)
                if j == 6:
                    c.number_format = "yyyy-mm-dd"
            r += 1
    widths(ws2, [22, 9, 10, 13, 8, 13, 46])
    ws2.freeze_panes = "A4"

    ws3 = wb.create_sheet("体检记录")
    ws3["A1"] = f"{child['name']}的体检记录（{len(rows)} 次）"
    ws3["A1"].font = Font(bold=True, size=12)
    ws3["A2"] = DISCLAIM
    ws3["A2"].font = Font(size=9, color="787878")
    head = ["测量日期", "月龄", "年龄", "身高（cm）", "体重（kg）", "头围（cm）", "BMI",
            "身高百分位区间", "体重百分位区间", "提示"]
    style_head(ws3, 4, head, "E2EFDA")
    for i, x in enumerate(rows, 5):
        vals = [x["date"], x["months"], fmt_age(x["months"]),
                x["h"] if x["h"] is not None else "", x["w"] if x["w"] is not None else "",
                x["head"] if x["head"] is not None else "",
                round(x["bmi"], 1) if x["bmi"] else "",
                x["h_band"], x["w_band"], "；".join(x["notes"])]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            if j in (4, 5, 6):
                c.number_format = "0.0"
        if x["notes"]:
            ws3.cell(i, 10).font = Font(color="C00000")
    widths(ws3, [13, 7, 13, 11, 10, 9, 8, 15, 15, 40])
    ws3.freeze_panes = "A5"

    ws4 = wb.create_sheet("生长趋势")
    ws4["A1"] = f"{child['name']}的生长趋势（对照内置 0–6 岁参考表，{child['sex']}）"
    ws4["A1"].font = Font(bold=True, size=12)
    head = ["测量日期", "月龄", "身高（cm）", "参考 P50", "差值", "身高 Z", "体重（kg）",
            "参考 P50", "差值", "体重 Z", "身高区间", "体重区间", "提示"]
    style_head(ws4, 3, head, "DDEBF7")
    for i, x in enumerate(rows, 4):
        vals = [x["date"], x["months"],
                x["h"] if x["h"] is not None else "", round(x["h_ref"], 1),
                round(x.get("h_delta"), 1) if x.get("h_delta") is not None else "",
                round(x["h_z"], 2) if x["h_z"] is not None else "",
                x["w"] if x["w"] is not None else "", round(x["w_ref"], 1),
                round(x.get("w_delta"), 1) if x.get("w_delta") is not None else "",
                round(x["w_z"], 2) if x["w_z"] is not None else "",
                x["h_band"], x["w_band"]]
        for j, v in enumerate(vals, 1):
            c = ws4.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            if j in (3, 4, 5, 7, 8, 9):
                c.number_format = "0.0"
        ws4.cell(i, 13, "；".join(x["notes"]))
    r = 4 + len(rows) + 1
    ws4.cell(r, 1, "趋势提示").font = Font(bold=True)
    if flags:
        for k, f in enumerate(flags, 1):
            ws4.cell(r + k, 1, f)
        r += len(flags)
    else:
        ws4.cell(r + 1, 1, "没有连续下降，也没有跨两条主百分位线的情况。")
        r += 1
    ws4.cell(r + 2, 1, "口径").font = Font(bold=True)
    ws4.cell(r + 2, 2, DISCLAIM + " Z 值 =（测量值 − 同月龄同性别中位数）÷ 标准差；"
                                  "区间按 Z 值分：低于 −2 为 <P3，−2 ~ −1 为 P3–P15，−1 ~ 1 为 P15–P85，"
                                  "1 ~ 2 为 P85–P97，高于 2 为 >P97。")
    widths(ws4, [13, 7, 11, 10, 8, 8, 11, 10, 8, 8, 15, 15, 40])
    ws4.freeze_panes = "A4"
    wb.save(str(out))


# ---------------------------------------------------------------- ICS


def write_ics(out, child, plan, today):
    name = child["name"]
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0",
             "PRODID:-//Hopkit//zhiyan-child-health 1.0//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH",
             f"X-WR-CALNAME:{esc(name)}的健康提醒",
             "X-WR-TIMEZONE:Asia/Shanghai"]
    stamp = f"{today:%Y%m%d}T000000Z"
    n, n_v, n_c = 0, 0, 0

    def event(day, summary, desc):
        nonlocal n
        n += 1
        return ["BEGIN:VEVENT",
                f"UID:child-health-{n}-{day:%Y%m%d}@hopkit.local",
                f"DTSTAMP:{stamp}",
                f"DTSTART:{day:%Y%m%d}T090000",
                f"DTEND:{day:%Y%m%d}T093000",
                f"SUMMARY:{esc(summary)}",
                f"DESCRIPTION:{esc(desc)}",
                "TRANSP:TRANSPARENT",
                "BEGIN:VALARM", "TRIGGER:PT0M", "ACTION:DISPLAY",
                f"DESCRIPTION:{esc(summary)}", "END:VALARM",
                "END:VEVENT"]

    for p in plan:
        if p["status"] == "已种":
            continue
        if p["status"] == "逾期":
            day = today + dt.timedelta(days=1)
            summary = f"逾期补种：{p['name']} 第 {p['dose']} 剂"
            desc = (f"{name}的{p['name']}第 {p['dose']} 剂应在 {p['due']} 接种，"
                    f"已逾期 {(today - p['due']).days} 天。带上疫苗本去接种门诊补种。")
        else:
            day = p["due"] - dt.timedelta(days=7)
            if day < today:
                day = today
            summary = f"疫苗提醒：{p['name']} 第 {p['dose']} 剂（{p['due']}）"
            desc = (f"{name}的{p['name']}第 {p['dose']} 剂应在 {p['due']} 接种（"
                    f"{fmt_age(p['months'])}）。提前 7 天提醒：查疫苗本、预约接种门诊。")
        lines += event(day, summary, desc)
        n_v += 1

    for months in (3, 6, 9, 12, 18, 24, 30, 36, 48, 60, 72):
        day = add_months(child["birth"], months)
        if day <= today:
            continue
        summary = f"体检：{fmt_age(months)}儿保（{months} 月龄）"
        desc = (f"{name} 的常规儿保：量身高、体重、头围，看生长曲线、发育里程碑、视力和牙齿。"
                f"参考每 3 / 6 / 12 个月一次（按年龄段）。")
        lines += event(day, summary, desc)
        n_c += 1

    lines.append("END:VCALENDAR")
    folded = []
    for line in lines:
        folded += fold(line)
    out.write_bytes(("\r\n".join(folded) + "\r\n").encode("utf-8"))
    return n_v, n_c


# ---------------------------------------------------------------- Word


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

    def table(self, head, rows, w, size=9.5):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(w))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(w[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, x in enumerate(w):
            t.columns[j].width = Cm(x)
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


def write_docx(out, child, today, plan, extra, rows, flags):
    stats = {k: sum(1 for p in plan if p["status"] == k) for k in ("已种", "逾期", "待种")}
    age_m = months_between(child["birth"], today)
    d = Doc()
    seq = {"n": 0}

    def h(title):
        seq["n"] += 1
        return d.h("一二三四五六七八九十"[seq["n"] - 1] + "、" + title)
    d.p("儿科健康档案说明", 20, "黑体", True, center=True, after=2)
    d.p(f"{child['name']}　｜　{child['sex']}　｜　{child['birth']} 出生（{fmt_age(age_m)}）"
        f"　｜　{len(rows)} 次体检", 9.5, color=(110, 110, 110), center=True, after=10)

    h("这份档案里有什么")
    d.table(["文件", "里面是什么", "怎么用"], [
        ["健康档案.xlsx", "基本信息、疫苗计划、体检记录、生长趋势四页",
         "自己留着看；打印出来夹在疫苗本里"],
        ["疫苗提醒.ics", "每种疫苗到期前 7 天的提醒、下一次儿保的提醒",
         "双击导入手机日历（苹果 / 安卓 / 微信里的日历都能导）"],
        ["档案说明.docx", "就是这一页：口径、怎么读、就诊时带什么", "给家里人看，或者就诊前翻一遍"],
    ], [4.0, 7.2, 5.2])
    d.hint("三份都在本机生成，不上传、不联网；改完 Excel 里的记录，重新跑一次 archive 就是新的档案。")

    h("疫苗计划怎么排")
    d.p(f"按国家免疫规划疫苗儿童免疫程序（0–6 岁，国家卫健委 2021 年版口径的精简版），"
        f"以出生日期 {child['birth']} 推算每一剂的应种日期。共 {len(plan)} 剂："
        f"已种 {stats['已种']}、逾期 {stats['逾期']}、待种 {stats['待种']}。", after=3)
    d.hint("逾期 = 过了应种日期 30 天还没有接种记录；待种 = 还没到日期，或刚到日期不满 30 天。"
           "接种门诊有联合疫苗、补种程序，实际安排以接种医生为准。")
    overdue = [p for p in plan if p["status"] == "逾期"]
    if overdue:
        d.p(f"⚠ 现在有 {len(overdue)} 剂逾期，优先处理：", 11, bold=True, color=(176, 32, 32))
        d.table(["疫苗", "剂次", "应种日期", "逾期"], [
            [p["name"], f"第 {p['dose']} 剂", f"{p['due']}", f"{(today - p['due']).days} 天"]
            for p in overdue], [5.0, 2.6, 3.4, 3.0])
        d.p("补种不用从头来：带疫苗本去接种门诊，医生会按补种原则排后面的剂次。", after=3)
    else:
        d.p("目前没有逾期项。")
    nxt = [p for p in plan if p["status"] == "待种" and p["due"] >= today][:4]
    if nxt:
        d.p("接下来要打的：", 10.5, bold=True)
        d.table(["疫苗", "剂次", "应种日期", "还有几天"],
                [[p["name"], f"第 {p['dose']} 剂", f"{p['due']}", f"{(p['due'] - today).days} 天"]
                 for p in nxt], [5.0, 2.6, 3.4, 3.0])
    if extra:
        d.p("计划外（自费）疫苗按你给的记录列出，没有排计划："
            + "、".join(f"{e['name']}（{e['date']}）" for e in extra[:8])
            + ("…" if len(extra) > 8 else ""))

    h("身高体重百分位怎么估")
    d.p("百分位不是分数，是「和同年龄同性别的一百个孩子排队，排在第几位」。P50 是中间那个，"
        "P3 以下或 P97 以上属于少数，需要医生看一眼；P15–P85 是最常见的一段。", after=3)
    d.p("算法：按测量日期算整月龄 → 在内置参考表里按 3 个月一档线性插值，取同月龄同性别的中位数和标准差 → "
        "Z =（测量值 − 中位数）÷ 标准差 → 按 Z 值落到区间：低于 −2 为 <P3，−2 ~ −1 为 P3–P15，"
        "−1 ~ 1 为 P15–P85，1 ~ 2 为 P85–P97，高于 2 为 >P97。", after=3)
    d.p("口径和来源性质：内置表是按 WHO 儿童生长标准（0–5 岁）和 WHO 2007 生长参考（5–6 岁）的"
        "中位数、标准差整理的精简近似值，每 3 个月一档，0–24 月龄按卧位身长、24 月龄以上按立位身高。"
        "它是简化过的，不能和儿保门诊的生长曲线仪、WHO 的 LMS 精确算法等价。", after=3)
    d.p("⚠ 参考 WHO 儿童生长标准整理的精简表，仅作趋势参考，不替代儿保医生判断。"
        "一次测量也不说明问题，看的是同一条曲线上的走向。", 11, bold=True, color=(176, 32, 32))

    if rows:
        h("这几次测量的结果")
        show = rows[-8:]
        d.table(["测量日期", "月龄", "身高", "身高区间", "体重", "体重区间", "BMI"],
                [[f"{x['date']}", fmt_age(x["months"]),
                  fmt(x["h"]) if x["h"] is not None else "—", x["h_band"],
                  fmt(x["w"]) if x["w"] is not None else "—", x["w_band"],
                  fmt(x["bmi"]) if x["bmi"] else "—"] for x in show],
                [2.4, 2.2, 1.9, 2.6, 1.9, 2.6, 1.6], 8.5)
        if len(rows) > 8:
            d.hint(f"只列最近 8 次，全部 {len(rows)} 次在 Excel 的「体检记录」和「生长趋势」页。")
        if flags:
            d.p("趋势上要留意的：", 11, bold=True)
            for f in flags:
                d.p("· " + f, 10.5, after=2)
        else:
            d.p("趋势上没有连续下降，也没有跨两条主百分位线的情况。")
        d.hint("BMI 只作记录：孩子胖瘦要看年龄性别的 BMI 曲线（BMI-for-age），这里没有内置那张表，"
               "别拿成人的 BMI 标准套。")

    h("就诊时带什么")
    d.p("1. 疫苗本（预防接种证）——接种门诊和儿科医生都要看，缺哪一剂上面的计划表能对上。", after=2)
    d.p("2. 这份档案打印件：基本信息、疫苗计划、最近的体检记录三页。", after=2)
    d.p("3. 最近的化验单、检查报告、出院小结；在别的医院看过的，带上那边的病历或影像。", after=2)
    d.p("4. 正在吃的药（药盒或照片）、有没有过敏（药物、食物），写在一张纸上。", after=2)
    d.p("5. 这次要问的问题，提前写 3 条：从什么时候开始、什么情况下重、试过什么。", after=2)
    d.p("6. 体温、吃喝拉撒、睡眠的变化，记最近三天的就够，医生问起来能说清。", after=2)
    d.hint("发热、精神差、呼吸急、抽搐、皮疹压不褪色、持续呕吐、尿量明显减少——这些直接去医院，不要等提醒。")

    h("规矩")
    d.p("1. 这不是诊断书。所有「逾期」「低于 P3」「连续下降」都只是提醒，解释权和判断在儿保医生。", after=2)
    d.p("2. 不编数据：档案里的每个数都来自你给的表；读不出来的行会单独报错，不会猜一个填上。", after=2)
    d.p("3. 不联网、不上传：孩子的姓名、生日、疫苗和体检记录只在这台电脑上处理。", after=2)
    d.p("4. 改完记录重新跑一次 archive，会生成新的档案，旧文件不覆盖。", after=2)
    d.hint(DISCLAIM)
    d.save(out)


# ---------------------------------------------------------------- 文件

def candidates(names):
    """默认文件名：.xlsx 找不到就试同名的 .csv。"""
    for n in names:
        yield n
        if n.endswith(".xlsx"):
            yield n[:-5] + ".csv"


def pick_file(given, defaults, what, optional=False):
    if given:
        return hk.need_file(given, ".xlsx", ".csv")
    for name in candidates(defaults):
        p = Path.cwd() / name
        if p.is_file():
            return p
    if optional:
        return None
    raise hk.UserError(f"没找到{what}：用 --profile 指定文件，或者把文件放在当前目录、命名成 "
                       f"{' 或 '.join(defaults)}")


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = today_of(a.today)
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    birth = add_months(today, -30)

    def save(wb, fn):
        p = hk.new_path(out / fn)
        wb.save(str(p))
        print(f"已存：{p}")
        return p

    wb = Workbook()
    ws = wb.active
    ws.title = "孩子档案"
    ws["A1"] = "示例：孩子的基本信息（名字和日期是编的，只用来试 check / archive）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["孩子姓名", "出生日期", "性别", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for j, v in enumerate(["小明", birth, "男", "示例数据，按今天往前 30 个月出生构造"], 1):
        c = ws.cell(3, j, v)
        if j == 2:
            c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([12, 14, 8, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws2 = wb.create_sheet("填表说明")
    for i, t in enumerate([
        "孩子姓名：随便写，只用来做文件名和标题。",
        "出生日期：2023-06-04、2023/6/4、2023年6月4日 都认；写成 Excel 日期也行。",
        "性别：男 / 女（身高体重百分位要按性别查表，必须填）。",
        "一个档案一个孩子；表里有多行时只取第一行。",
    ], 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 70
    save(wb, "孩子档案示例.xlsx")

    # 体检：30 个月以内 9 次，最后两次体重故意低下去，用来看「连续两期下降」的提示
    visits = [
        (0, 50.2, 3.35, 34.5), (1, 55.1, 4.60, 37.5), (3, 62.0, 6.60, 40.5),
        (6, 68.5, 8.20, 43.5), (9, 72.8, 9.20, 45.5), (12, 76.3, 9.90, 46.5),
        (18, 83.0, 11.20, 47.8), (24, 88.5, 12.90, 48.5), (27, 89.8, 12.40, 48.8),
        (30, 91.5, 12.20, 49.0),
    ]
    wb = Workbook()
    ws = wb.active
    ws.title = "体检记录"
    ws["A1"] = "示例：10 次体检记录（最后两次体重低下去，用来看趋势提示）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["测量日期", "月龄", "身高（cm）", "体重（kg）", "头围（cm）", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E2EFDA")
        c.alignment = Alignment(horizontal="center")
    for i, (m, h, w, hd) in enumerate(visits, 3):
        d = min(add_months(birth, m) + dt.timedelta(days=2), today)
        for j, v in enumerate([d, m, h, w, hd, "儿保常规" if m % 6 else "社区体检"], 1):
            c = ws.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            if j in (3, 4, 5):
                c.number_format = "0.0"
    for j, w in enumerate([13, 8, 11, 11, 10, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    save(wb, "体检记录示例.xlsx")

    # 疫苗：24 月龄以内的都打了（麻腮风第 2 剂、甲肝故意漏掉 → 逾期），36 月龄以后的还没到
    wb = Workbook()
    ws = wb.active
    ws.title = "疫苗记录"
    ws["A1"] = "示例：接种记录（学疫苗本抄；故意漏了麻腮风第 2 剂和甲肝，用来看「逾期」）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["疫苗名称", "剂次", "接种日期", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FCE4D6")
        c.alignment = Alignment(horizontal="center")
    skip = {("麻腮风", 2), ("甲肝", 1)}
    r = 3
    for canon, disp, dose, months, note in NIP:
        if months > 24 or (canon, dose) in skip:
            continue
        d = add_months(birth, months) + dt.timedelta(days=3)
        for j, v in enumerate([disp, dose, d, note], 1):
            c = ws.cell(r, j, v)
            if j == 3:
                c.number_format = "yyyy-mm-dd"
        r += 1
    for j, v in enumerate(["水痘疫苗", 1, add_months(birth, 15), "自费，计划外"], 1):
        c = ws.cell(r, j, v)
        if j == 3:
            c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([22, 8, 13, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    save(wb, "疫苗记录示例.xlsx")

    print(f"\n示例孩子：小明，{birth} 出生（男），今天按 {today} 算，{fmt_age(months_between(birth, today))}。")
    print("接着跑：check　→　archive　→　doctor")
    return 0


# ---------------------------------------------------------------- check


def cmd_check(a):
    files = [hk.need_file(p, ".xlsx", ".csv") for p in a.files]
    if not files:
        for name in candidates(("孩子档案.xlsx", "体检记录.xlsx", "疫苗记录.xlsx",
                                "孩子档案示例.xlsx", "体检记录示例.xlsx", "疫苗记录示例.xlsx")):
            p = Path.cwd() / name
            if p.is_file():
                files.append(p)
        if not files:
            raise hk.UserError("没给文件，当前目录也没找到 孩子档案 / 体检记录 / 疫苗记录 的 xlsx。"
                               "用法：check 孩子档案.xlsx 体检记录.xlsx 疫苗记录.xlsx")
    today = today_of(a.today)
    print(f"检查 {len(files)} 个文件（今天按 {today} 算）\n")

    bad = 0
    child = None
    profiles, growth, vacc = [], [], []
    for p in files:
        try:
            kind, cols, recs, sheet = load(p)
        except hk.UserError as e:
            print(f"✘ {p.name}：{e}")
            bad += 1
            continue
        if kind == "profile":
            profiles.append(p)
        elif kind == "growth":
            growth.append((p, cols, recs))
        else:
            vacc.append((p, cols, recs))

    if not profiles and not growth and not vacc:
        print("结论：一个能认出来的表都没有，先看看表头。")
        return 2

    for p in profiles:
        try:
            c = read_profile(p, today)
            child = c
            extra = f"，表里还有 {c['extra']} 行没用到（一个档案一个孩子）" if c["extra"] else ""
            print(f"✔ 孩子档案 {p.name}：{c['name']}，{c['sex']}，{c['birth']} 出生"
                  f"（{fmt_age(months_between(c['birth'], today))}）{extra}")
            if c["birth"] < add_months(today, -REF_MAX):
                print("  ⚠ 孩子已经超过 6 岁：疫苗计划和参考表都按 0–6 岁做的，超出的部分只作记录")
        except hk.UserError as e:
            print(f"✘ 孩子档案 {p.name}：{e}")
            bad += 1

    for p, cols, recs in growth:
        rows, issues = read_growth(p)
        n_bad = len(issues)
        print(f"\n体检记录 {p.name}（{len(recs)} 行）")
        for ri, msg in issues:
            print(f"  ✘ 第 {ri} 行：{msg}")
            bad += 1
        for x in rows:
            probs = []
            if child:
                if x["date"] < child["birth"]:
                    probs.append(f"测量日期 {x['date']} 早于出生日期 {child['birth']}")
                else:
                    m = months_between(child["birth"], x["date"])
                    if x["age_given"] is not None and abs(x["age_given"] - m) > 1:
                        probs.append(f"月龄写的是 {x['age_given']:g}，按日期推是 {m}"
                                     f"（{fmt_age(m)}），对不上")
            if x["h"] is not None and x["h"] <= 0:
                probs.append(f"身高 {x['h']:g} cm 是 0 或负数")
            if x["w"] is not None and x["w"] <= 0:
                probs.append(f"体重 {x['w']:g} kg 是 0 或负数")
            if x["h"] is not None and x["h"] > 160:
                probs.append(f"身高 {x['h']:g} cm 超过 6 岁上限，像是把单位写成 mm 了")
            if x["w"] is not None and x["w"] > 60:
                probs.append(f"体重 {x['w']:g} kg 明显超出 0–6 岁范围")
            if probs:
                print(f"  ⚠ 第 {x['row']} 行（{x['date']}）：" + "；".join(probs))
                bad += 1
                n_bad += 1
        if not n_bad:
            print(f"  ✔ {len(rows)} 行日期、身高、体重都读得出来"
                  + ("，月龄和日期对得上" if child else ""))
        if len(rows) == 1:
            print("  ⚠ 只有 1 次记录：能算百分位区间，但看不出趋势（趋势至少两次）")

    planned = {(c, d) for c, _, d, _, _ in NIP}
    for p, cols, recs in vacc:
        rows, issues = read_vaccine(p)
        n_bad = len(issues)
        print(f"\n疫苗记录 {p.name}（{len(recs)} 行）")
        for ri, msg in issues:
            print(f"  ✘ 第 {ri} 行：{msg}")
            bad += 1
        seen = {}
        for x in rows:
            if x["dose"] is None:
                continue
            seen.setdefault((x["canon"], x["dose"]), []).append(x)
        for (canon, dose), lst in seen.items():
            if len(lst) > 1:
                dates = "、".join(str(r["date"]) for r in lst)
                print(f"  ⚠ 重复接种：{lst[0]['name']} 第 {dose} 剂记了 {len(lst)} 次（{dates}）")
                bad += 1
                n_bad += 1
        by_vac = {}
        for x in rows:
            if x["dose"] is not None:
                by_vac.setdefault(x["canon"], []).append(x)
        for canon, lst in by_vac.items():
            lst.sort(key=lambda r: (r["dose"], r["date"]))
            for prev, cur in zip(lst, lst[1:]):
                if cur["dose"] > prev["dose"] and cur["date"] < prev["date"]:
                    print(f"  ⚠ 剂次和日期矛盾：{cur['name']} 第 {cur['dose']} 剂的接种日期 {cur['date']} "
                          f"早于第 {prev['dose']} 剂的 {prev['date']}")
                    bad += 1
                    n_bad += 1
        for x in rows:
            if x["dose"] is None:
                continue
            if child and x["date"] < child["birth"]:
                print(f"  ⚠ 第 {x['row']} 行：接种日期 {x['date']} 早于出生日期 {child['birth']}")
                bad += 1
                n_bad += 1
                continue
            if not planned_for(x["canon"]):
                continue          # 计划外（自费）疫苗：不排计划，也不比应种月龄
            if (x["canon"], x["dose"]) not in planned:
                nmax = plan_count(x["canon"])
                print(f"  ⚠ 第 {x['row']} 行：{x['name']} 在国家免疫规划里只有 {nmax} 剂，"
                      f"这里写的是第 {x['dose']} 剂")
                bad += 1
                n_bad += 1
                continue
            if child:
                months = [m for c, _, d, m, _ in NIP if c == x["canon"] and d == x["dose"]][0]
                due = add_months(child["birth"], months)
                got = months_between(child["birth"], x["date"])
                if x["date"] < add_months(due, -1):
                    print(f"  ⚠ 月龄和接种日期矛盾：{x['name']} 第 {x['dose']} 剂应在 {months} 月龄"
                          f"（{due}），这天只有 {got} 月龄（{x['date']}）——提前接种")
                    bad += 1
                    n_bad += 1
        if not n_bad:
            n_ex = sum(1 for x in rows if not planned_for(x["canon"]))
            print(f"  ✔ {len(rows)} 行疫苗名称和日期都认得出" + (f"（其中计划外/自费 {n_ex} 条）" if n_ex else ""))

    print()
    if bad:
        print(f"结论：{bad} 处要改，改完再 archive。")
        return 2
    print("结论：全部能读、能算，可以 archive。")
    if child:
        print(f"（{DISCLAIM}）")
    return 0


# ---------------------------------------------------------------- archive


def cmd_archive(a):
    today = today_of(a.today)
    pf = pick_file(a.profile, ("孩子档案.xlsx", "孩子档案示例.xlsx"), "孩子档案")
    gf = pick_file(a.growth, ("体检记录.xlsx", "体检记录示例.xlsx"), "体检记录", optional=True)
    vf = pick_file(a.vaccine, ("疫苗记录.xlsx", "疫苗记录示例.xlsx"), "疫苗记录", optional=True)

    child = read_profile(pf, today)
    grow_recs, grow_bad = read_growth(gf) if gf else ([], [])
    vacc_recs, vacc_bad = read_vaccine(vf) if vf else ([], [])
    for ri, msg in grow_bad:
        print(f"⚠ {gf.name} 第 {ri} 行没用上：{msg}")
    for ri, msg in vacc_bad:
        print(f"⚠ {vf.name} 第 {ri} 行没用上：{msg}")
    keep = []
    for x in grow_recs:
        if x["date"] < child["birth"]:
            print(f"⚠ {gf.name} 第 {x['row']} 行：测量日期 {x['date']} 早于出生日期 {child['birth']}，没算进档案")
            continue
        if (x["h"] is not None and x["h"] <= 0) or (x["w"] is not None and x["w"] <= 0):
            print(f"⚠ {gf.name} 第 {x['row']} 行：身高或体重是 0 或负数，没算进档案")
            continue
        keep.append(x)
    grow_recs = keep
    keep = []
    for x in vacc_recs:
        if x["date"] < child["birth"]:
            print(f"⚠ {vf.name} 第 {x['row']} 行：接种日期 {x['date']} 早于出生日期 {child['birth']}，没算进档案")
            continue
        keep.append(x)
    vacc_recs = keep

    plan, extra = build_plan(child["birth"], vacc_recs, today)
    rows = growth_rows(grow_recs, child)
    flags = trend_flags(rows)
    stats = {k: sum(1 for p in plan if p["status"] == k) for k in ("已种", "逾期", "待种")}
    age_m = months_between(child["birth"], today)

    print(f"【档案】{child['name']}，{child['sex']}，{child['birth']} 出生"
          f"（{fmt_age(age_m)}），今天按 {today} 算")

    print(f"\n【疫苗】应种 {len(plan)} 剂：已种 {stats['已种']}、逾期 {stats['逾期']}、"
          f"待种 {stats['待种']}" + (f"；计划外记录 {len(extra)} 条" if extra else "")
          + ("" if vf else "（没给疫苗记录，全按未种算）"))
    for p in plan:
        if p["status"] == "逾期":
            print(f"  ⚠ 逾期 {p['name']} 第 {p['dose']} 剂：应种 {p['due']}，"
                  f"已过 {(today - p['due']).days} 天")
    soon = [p for p in plan if p["status"] == "待种" and 0 <= (p["due"] - today).days <= 30]
    for p in soon:
        print(f"  · 30 天内 {p['name']} 第 {p['dose']} 剂：{p['due']}")

    if rows:
        last = rows[-1]
        print(f"\n【体检】{len(rows)} 次记录，最近一次 {last['date']}（{fmt_age(last['months'])}）："
              f"身高 {fmt(last['h']) if last['h'] is not None else '—'} cm（{last['h_band']}）、"
              f"体重 {fmt(last['w']) if last['w'] is not None else '—'} kg（{last['w_band']}）"
              + (f"、BMI {fmt(last['bmi'])}" if last["bmi"] else ""))
        for i, x in enumerate(rows, 1):
            for n in x["notes"]:
                print(f"  ⚠ {x['date']}（{fmt_age(x['months'])}）：{n}")
        for f in flags:
            print(f"  ⚠ {f}")
        if not flags and not any(x["notes"] for x in rows):
            print("  趋势：区间都在 P15–P85 附近，没有连续下降")
    else:
        print("\n【体检】没有体检记录，只出疫苗部分")

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    ox = hk.new_path(out_dir / "健康档案.xlsx")
    oi = hk.new_path(out_dir / "疫苗提醒.ics")
    od = hk.new_path(out_dir / "档案说明.docx")
    write_xlsx(ox, child, today, plan, extra, rows, flags)
    n_v, n_c = write_ics(oi, child, plan, today)
    write_docx(od, child, today, plan, extra, rows, flags)

    print(f"\n【提醒】疫苗 {n_v} 条、儿保 {n_c} 条，都是 09:00 的日程，导入手机日历就生效")
    print(f"\n已存：{ox}")
    print(f"已存：{oi}")
    print(f"已存：{od}")
    print(f"\n（{DISCLAIM}）")
    print("要把档案做成一页给医生看的说明 → hopkit-report-ppt（免费）；"
          "体检单、疫苗本拍照识别 → hopkit-table-scan（要 Key）。")
    return 0


# ---------------------------------------------------------------- doctor


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读疫苗本/体检记录、能写档案 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写档案说明 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")

    n_nip = len(NIP)
    ok_ref = all(len(REF[s]) == 25 for s in ("男", "女"))
    edge = add_months(dt.date(2024, 1, 31), 1) == dt.date(2024, 2, 29)
    print(f"疫苗计划：{n_nip} 剂、{len({c for c, _, _, _, _ in NIP})} 种，覆盖 0–6 岁")
    print(f"生长参考表：{'男、女各 25 档（0–6 岁每 3 个月）' if ok_ref else '档位数不对，先别用'}")
    print(f"月龄换日期：月底对齐{'正常' if edge else '算错了'}；日期认 2023-06-04 / 2023/6/4 / 2023年6月4日")
    print("这个技能在本机运行：不联网、不用 Key、不上传孩子的姓名和记录，也不调模型。")
    good = ok and ok_ref and edge
    print("结论：" + ("可以用。" if good else "缺依赖或内置表有问题，先按上面的命令处理。"))
    return 0 if good else 2


# ---------------------------------------------------------------- main


def main(argv=None):
    p = argparse.ArgumentParser(prog="ch.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("sample", help="造三份示例表：孩子档案、体检记录、疫苗记录")
    c.add_argument("--out", help="输出到哪个目录（默认当前目录，同名不覆盖）")
    c.add_argument("--today", help="按哪一天算出生日期（默认今天）")

    c = s.add_parser("check", help="查日期、月龄、身高体重、重复接种、剂次和日期矛盾")
    c.add_argument("files", nargs="*", help="孩子档案、体检记录、疫苗记录（.xlsx/.csv，可以只给一个）")
    c.add_argument("--today", help="按哪一天算（默认今天）")

    c = s.add_parser("archive", help="出健康档案.xlsx、疫苗提醒.ics、档案说明.docx")
    c.add_argument("--profile", help="孩子档案（默认找当前目录的孩子档案.xlsx）")
    c.add_argument("--growth", help="体检记录（默认找当前目录的体检记录.xlsx）")
    c.add_argument("--vaccine", help="疫苗记录（默认找当前目录的疫苗记录.xlsx）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")
    c.add_argument("--today", help="按哪一天算（默认今天）")

    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "archive": cmd_archive}, argv)


if __name__ == "__main__":
    sys.exit(main())
