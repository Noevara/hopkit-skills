"""企业碳排放核算：读能源和活动消耗表（期间、部门/厂区、类别、数量、单位）和可选的产值/产量表，
按内置排放因子（可用 --factors 覆盖）做单位换算、算范围一/二/三排放量，按范围、部门、月份汇总，
算碳强度（tCO2e/万元产值、kgCO2e/件），有两年数据时自动做同比；出核算 Excel 和核算说明 Word。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from collections import OrderedDict
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("本核算按表里的活动数据和排放因子算，属企业内部管理口径的估算；内置因子是默认值，"
            "以当地主管部门最新公布为准。对外披露、配额清缴、第三方核查请按主管部门的核算指南和最新因子复核。")
DEFAULT_NOTE = "默认值，以当地主管部门最新公布为准"

SCOPE_NAME = {1: "范围一", 2: "范围二", 3: "范围三"}
SCOPE_DESC = {1: "范围一（直接排放：燃料直接燃烧）", 2: "范围二（能源间接排放：外购电力、热力、蒸汽）",
              3: "范围三（其他间接排放：差旅、物流）"}

# ---------- 单位：维度 + 换算到该维度基准单位的倍数 ----------
# 维度基准：elec=kWh、vol=L、mass=kg、heat=GJ、pkm=人公里、tkm=吨公里
UNITS = {
    "kwh": ("elec", 1), "度": ("elec", 1), "千瓦时": ("elec", 1), "千瓦·时": ("elec", 1), "千瓦小时": ("elec", 1),
    "mwh": ("elec", 1e3), "兆瓦时": ("elec", 1e3), "千度": ("elec", 1e3), "gwh": ("elec", 1e6),
    "万度": ("elec", 1e4), "万kwh": ("elec", 1e4), "万千瓦时": ("elec", 1e4),
    "l": ("vol", 1), "升": ("vol", 1), "公升": ("vol", 1), "ml": ("vol", 1e-3), "毫升": ("vol", 1e-3),
    "m3": ("vol", 1e3), "m³": ("vol", 1e3), "立方米": ("vol", 1e3), "立方": ("vol", 1e3), "方": ("vol", 1e3),
    "nm3": ("vol", 1e3), "标方": ("vol", 1e3), "标立方米": ("vol", 1e3),
    "万方": ("vol", 1e7), "万立方米": ("vol", 1e7), "万m3": ("vol", 1e7), "万m³": ("vol", 1e7), "万nm3": ("vol", 1e7),
    "千升": ("vol", 1e3), "kl": ("vol", 1e3),
    "kg": ("mass", 1), "千克": ("mass", 1), "公斤": ("mass", 1), "g": ("mass", 1e-3), "克": ("mass", 1e-3),
    "t": ("mass", 1e3), "吨": ("mass", 1e3), "公吨": ("mass", 1e3), "万吨": ("mass", 1e7),
    "gj": ("heat", 1), "吉焦": ("heat", 1), "mj": ("heat", 1e-3), "兆焦": ("heat", 1e-3),
    "tj": ("heat", 1e3), "百万千焦": ("heat", 1), "kj": ("heat", 1e-6), "千焦": ("heat", 1e-6),
    "人公里": ("pkm", 1), "人·公里": ("pkm", 1), "人km": ("pkm", 1), "人·km": ("pkm", 1), "pkm": ("pkm", 1),
    "人次公里": ("pkm", 1), "人千米": ("pkm", 1),
    "吨公里": ("tkm", 1), "吨·公里": ("tkm", 1), "tkm": ("tkm", 1), "t·km": ("tkm", 1), "吨km": ("tkm", 1),
    "吨千米": ("tkm", 1),
}
DIM_NAME = {"elec": "电量", "vol": "体积", "mass": "质量", "heat": "热量", "pkm": "人公里", "tkm": "吨公里"}

# ---------- 内置因子 ----------
# key: 显示名, 基准单位, 因子(kgCO2e/基准单位), 范围, 来源说明, 别名, 额外换算
BUILTIN = OrderedDict([
    ("电力", dict(unit="kWh", f=0.5703, scope=2, gas="kgCO2/kWh",
                src="全国电网平均排放因子，生态环境部 2022 年度数据（2024 年公布）",
                alias=("电", "电力", "用电", "外购电", "外购电力", "电量", "用电量", "网电", "市电", "电能", "电费电量"))),
    ("天然气", dict(unit="m³", f=2.162, scope=1, gas="kgCO2/m³",
                 src="按天然气低位发热量和单位热值含碳量折算的常用缺省值（约值）",
                 alias=("天然气", "燃气", "管道天然气", "管道燃气", "ng", "cng", "lng气态", "煤气天然气"))),
    ("柴油", dict(unit="L", f=3.096, scope=1, gas="kgCO2/L", density=0.84,
                src="按柴油低位发热量和单位热值含碳量折算的常用缺省值（约值），密度 0.84 kg/L",
                alias=("柴油", "0号柴油", "0#柴油", "车用柴油", "轻柴油", "diesel"))),
    ("汽油", dict(unit="L", f=2.361, scope=1, gas="kgCO2/L", density=0.73,
                src="按汽油低位发热量和单位热值含碳量折算的常用缺省值（约值），密度 0.73 kg/L",
                alias=("汽油", "92号汽油", "95号汽油", "92#汽油", "95#汽油", "车用汽油", "gasoline"))),
    ("液化石油气", dict(unit="kg", f=3.101, scope=1, gas="kgCO2/kg",
                   src="按液化石油气低位发热量和单位热值含碳量折算的常用缺省值（约值）",
                   alias=("液化石油气", "lpg", "液化气", "石油液化气"))),
    ("外购热力", dict(unit="GJ", f=110.0, scope=2, gas="kgCO2/GJ（=0.11 tCO2/GJ）",
                  src="外购热力排放因子常用缺省值 0.11 tCO2/GJ",
                  alias=("外购热力", "热力", "供暖", "暖气", "采暖", "集中供热", "热水", "外购热水"))),
    ("外购蒸汽", dict(unit="t", f=110.0 * 2.8, scope=2, gas="kgCO2/t 蒸汽", gj_per_t=2.8,
                  src="按热量折算：1 t 蒸汽 ≈ 2.8 GJ（可用 --steam-gj 覆盖）× 0.11 tCO2/GJ",
                  alias=("外购蒸汽", "蒸汽", "工业蒸汽", "饱和蒸汽", "过热蒸汽"))),
    ("差旅-飞机", dict(unit="人公里", f=0.15, scope=3, gas="kgCO2e/人公里",
                   src="民航客运人公里排放常用估算值（约值，未计辐射强迫）",
                   alias=("飞机", "航班", "机票", "民航", "航空", "差旅飞机", "差旅-飞机", "差旅航空", "差旅-航空", "差旅(飞机)"))),
    ("差旅-高铁", dict(unit="人公里", f=0.04, scope=3, gas="kgCO2e/人公里",
                   src="高铁/动车人公里排放常用估算值（约值）",
                   alias=("高铁", "动车", "火车", "铁路", "差旅高铁", "差旅-高铁", "差旅火车", "差旅-火车", "差旅(高铁)"))),
    ("差旅-汽车", dict(unit="人公里", f=0.17, scope=3, gas="kgCO2e/人公里",
                   src="燃油小汽车人公里排放常用估算值（约值）",
                   alias=("汽车", "自驾", "打车", "出租车", "网约车", "差旅汽车", "差旅-汽车", "差旅自驾", "差旅(汽车)", "大巴"))),
    ("物流-公路货运", dict(unit="吨公里", f=0.10, scope=3, gas="kgCO2e/吨公里",
                     src="公路货运吨公里排放常用估算值（约值）",
                     alias=("公路货运", "物流", "货运", "公路物流", "物流-公路", "物流公路", "快递物流", "运输", "陆运", "公路运输", "物流-公路货运"))),
])

CONS_ALIASES = {
    "period": ("期间", "月份", "所属期间", "日期", "年月", "统计期间", "核算期间", "时间", "月"),
    "dept": ("部门", "厂区", "部门/厂区", "车间", "工厂", "单位", "分公司", "基地", "园区", "厂", "组织"),
    "cat": ("类别", "能源类别", "能源或活动类别", "活动类别", "能源", "能源品种", "品种", "项目", "活动", "消耗类别", "类型", "名称"),
    "qty": ("数量", "消耗量", "用量", "活动数据", "消耗数量", "使用量", "耗量"),
    "unit": ("单位", "计量单位", "数量单位"),
    "note": ("备注", "说明"),
}
CONS_ORDER = ["period", "dept", "cat", "qty", "unit", "note"]
OUTP_ALIASES = {
    "period": ("期间", "月份", "所属期间", "日期", "年月", "统计期间"),
    "dept": ("部门", "厂区", "车间", "工厂", "分公司"),
    "value": ("产值", "产值万元", "工业总产值", "营业收入", "营收", "产值（万元）", "收入"),
    "output": ("产量", "产量件", "产品产量", "件数", "产量（件）", "数量"),
}
OUTP_ORDER = ["period", "dept", "value", "output"]
FAC_ALIASES = {
    "cat": ("类别", "能源类别", "名称", "品种", "活动类别", "能源"),
    "unit": ("单位", "因子单位", "计量单位"),
    "f": ("因子", "排放因子", "因子kgco2e/单位", "kgco2e/单位", "kgco2e", "系数", "排放系数"),
    "scope": ("范围", "排放范围", "scope"),
}
FAC_ORDER = ["cat", "unit", "f", "scope"]
COL_NAME = {"period": "期间", "dept": "部门/厂区", "cat": "类别", "qty": "数量", "unit": "单位", "note": "备注"}


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    return s.replace("：", "").replace(":", "")


def norm_head(h):
    return re.sub(r"[（(][^）)]*[）)]", "", norm(h))


def detect_columns(headers, aliases, order):
    raw = [norm(h) for h in headers]
    hs = [norm_head(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for i in range(len(hs)):
            if i in used or not hs[i]:
                continue
            if hs[i] in aliases[role] or raw[i] in aliases[role]:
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
    "cons": (CONS_ALIASES, CONS_ORDER,
             lambda c: 10 + len(c) if {"cat", "qty", "unit"} <= set(c) else -1),
    "outp": (OUTP_ALIASES, OUTP_ORDER,
             lambda c: 5 + len(c) if "period" in c and ({"value", "output"} & set(c)) and "unit" not in c else -1),
    "fac": (FAC_ALIASES, FAC_ORDER,
            lambda c: 10 + len(c) if {"cat", "f"} <= set(c) else -1),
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


def open_book(f):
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
        out = []
        for name in wb.sheetnames:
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


# ---------- 值 ----------

def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "NA", "--"):
        return None
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)", s)
    return float(m.group(1)) if m else None


EXCEL_EPOCH = date(1899, 12, 30)
Q_RE = re.compile(r"(\d{4})\s*年?\s*(?:q|第)\s*([1-4一二三四])\s*季?度?", re.I)
YM_RE = re.compile(r"(\d{4})\s*[-/.年]\s*(\d{1,2})(?!\d)")
Y_RE = re.compile(r"^(\d{4})\s*年?(?:度|全年)?$")


def parse_period(v):
    """认成 YYYY-MM、YYYY-Qn 或 YYYY；认不出返回 None"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (datetime, date)):
        return f"{v.year}-{v.month:02d}"
    if isinstance(v, (int, float)):
        x = int(v)
        if 190001 <= x <= 210012 and 1 <= x % 100 <= 12:
            return f"{x // 100}-{x % 100:02d}"
        if 19000101 <= x <= 21001231:
            return f"{x // 10000}-{x // 100 % 100:02d}"
        if 1900 <= x <= 2100:
            return str(x)
        if 20000 <= x <= 80000:
            d = EXCEL_EPOCH + timedelta(days=x)
            return f"{d.year}-{d.month:02d}"
        return None
    s = str(v).strip()
    m = Q_RE.search(s)
    if m:
        q = "一二三四".find(m[2]) + 1 if m[2] in "一二三四" else int(m[2])
        return f"{m[1]}-Q{q}"
    m = YM_RE.search(s)
    if m and 1 <= int(m[2]) <= 12:
        return f"{m[1]}-{int(m[2]):02d}"
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})?", s)
    if m and 1 <= int(m[2]) <= 12:
        return f"{m[1]}-{m[2]}"
    m = Y_RE.match(s)
    if m:
        return m[1]
    return None


def norm_cat(s):
    t = norm(s).replace("（", "(").replace("）", ")").replace("—", "-").replace("_", "-")
    return t


def norm_unit(s):
    t = norm(s).replace("（", "").replace("）", "").replace("(", "").replace(")", "")
    t = t.replace("^3", "3").replace("³", "3").replace("⋅", "·").replace("*", "·").replace("x", "·")
    t = t.replace("·", "·")
    return t


def unit_info(u):
    t = norm_unit(u)
    if t in UNITS:
        return UNITS[t]
    t2 = t.replace("·", "")
    for k, v in UNITS.items():
        if norm_unit(k).replace("·", "") == t2:
            return v
    return None


def parse_scope(v):
    s = norm(v)
    if not s:
        return None
    if any(k in s for k in ("一", "1", "直接")):
        return 1
    if any(k in s for k in ("二", "2", "能源间接")):
        return 2
    if any(k in s for k in ("三", "3", "其他间接")):
        return 3
    return "?"


# ---------- 因子 ----------

def build_factors(steam_gj, custom_rows=None):
    """返回 OrderedDict 名称 -> 因子条目，和 别名 -> 名称 的映射"""
    fac = OrderedDict()
    for k, v in BUILTIN.items():
        e = dict(v)
        e["name"] = k
        e["udim"], e["umul"] = unit_info(e["unit"])
        e["note"] = DEFAULT_NOTE
        e["custom"] = False
        fac[k] = e
    st = fac["外购蒸汽"]
    st["gj_per_t"] = steam_gj
    st["f"] = fac["外购热力"]["f"] * steam_gj
    st["src"] = (f"按热量折算：1 t 蒸汽 ≈ {steam_gj:g} GJ" + ("（默认）" if steam_gj == 2.8 else "（--steam-gj 指定）")
                 + f" × 外购热力因子 {fac['外购热力']['f'] / 1000:g} tCO2/GJ")
    amap = {}
    for k, e in fac.items():
        for a in e["alias"] + (k,):
            amap[norm_cat(a)] = k
    probs = []
    for c in custom_rows or []:
        name = c["cat"]
        where = f"因子表第 {c['row']} 行"
        if not name:
            continue
        if c["f"] is None:
            probs.append(("✘", where, f"「{name}」因子「{c['f_raw']}」不是数字", "只写数字，单位是 kgCO2e/单位"))
            continue
        if c["f"] < 0:
            probs.append(("✘", where, f"「{name}」因子是负数", "排放因子不能为负"))
            continue
        ui = unit_info(c["unit"]) if c["unit"] else None
        if c["unit"] and ui is None:
            probs.append(("✘", where, f"「{name}」单位「{c['unit']}」认不出",
                          "写成 kWh、m³、L、kg、t、GJ、人公里、吨公里"))
            continue
        key = amap.get(norm_cat(name))
        if key:
            e = fac[key]
            if ui is None:
                ui, unit = (e["udim"], e["umul"]), e["unit"]
            else:
                unit = c["unit"]
            if c["scope"] == "?":
                probs.append(("✘", where, f"「{name}」范围认不出", "写 范围一 / 范围二 / 范围三"))
            e.update(unit=unit, udim=ui[0], umul=ui[1], f=c["f"], custom=True,
                     scope=c["scope"] if isinstance(c["scope"], int) else e["scope"],
                     gas=f"kgCO2e/{unit}", src=f"用户因子表（第 {c['row']} 行）", note="用户提供")
        else:
            if ui is None:
                probs.append(("✘", where, f"新类别「{name}」没写单位", "新增类别要写单位"))
                continue
            if not isinstance(c["scope"], int):
                probs.append(("✘", where, f"新类别「{name}」没写范围或范围认不出", "写 范围一 / 范围二 / 范围三"))
                continue
            fac[name] = dict(name=name, unit=c["unit"], udim=ui[0], umul=ui[1], f=c["f"], scope=c["scope"],
                             gas=f"kgCO2e/{c['unit']}", src=f"用户因子表（第 {c['row']} 行）", note="用户提供",
                             alias=(name,), custom=True)
            amap[norm_cat(name)] = name
    ht, st = fac["外购热力"], fac["外购蒸汽"]
    if ht["custom"] and not st["custom"] and ht["udim"] == "heat":
        st["f"] = ht["f"] / ht["umul"] * steam_gj
        st["src"] = f"按热量折算：1 t 蒸汽 ≈ {steam_gj:g} GJ × 用户给的外购热力因子"
    return fac, amap, probs


def match_cat(raw, amap):
    t = norm_cat(raw)
    if not t:
        return None
    if t in amap:
        return amap[t]
    t2 = re.sub(r"[-()（）]", "", t)
    for a, k in amap.items():
        if re.sub(r"[-()（）]", "", a) == t2:
            return k
    # 包含匹配：取最长的别名
    hits = [(len(a), k) for a, k in amap.items() if len(a) >= 2 and a in t]
    if hits:
        return max(hits)[1]
    return None


def convert(qty, unit_raw, e):
    """把数量换到因子的基准单位；返回 (折算数量, 说明) 或 (None, 原因)"""
    ui = unit_info(unit_raw)
    if ui is None:
        return None, "unit"
    dim, mul = ui
    base = qty * mul  # 维度基准单位下的数
    if dim == e["udim"]:
        return base / e["umul"], ""
    if dim == "mass" and e["udim"] == "vol" and e.get("density"):
        litres = base / e["density"]
        return litres / e["umul"], f"按密度 {e['density']} kg/L 折算"
    if dim == "vol" and e["udim"] == "mass" and e.get("density"):
        kg = base * e["density"]
        return kg / e["umul"], f"按密度 {e['density']} kg/L 折算"
    if dim == "heat" and e["udim"] == "mass" and e.get("gj_per_t"):
        t = base / e["gj_per_t"]
        return t * 1000 / e["umul"], f"按 1 t 蒸汽 ≈ {e['gj_per_t']:g} GJ 折算"
    if dim == "mass" and e["udim"] == "heat" and e.get("gj_per_t"):
        return base / 1000 * e["gj_per_t"] / e["umul"], f"按 1 t 蒸汽 ≈ {e['gj_per_t']:g} GJ 折算"
    return None, "dim"


# ---------- 解析 ----------

def cell(row, cols, role):
    j = cols.get(role)
    return row[j] if j is not None and j < len(row) else None


def sval(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def parse_cons(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(sval(v) for v in row):
            continue
        if re.search(r"合计|小计|总计", " ".join(sval(v) for v in row[:3])):
            continue
        pv = cell(row, cols, "period")
        q = cell(row, cols, "qty")
        out.append({"row": i + 1, "period_raw": sval(pv), "period": parse_period(pv),
                    "dept": sval(cell(row, cols, "dept")), "cat_raw": sval(cell(row, cols, "cat")),
                    "qty_raw": sval(q), "qty": to_num(q), "unit": sval(cell(row, cols, "unit")),
                    "note": sval(cell(row, cols, "note"))})
    return out


def parse_outp(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(sval(v) for v in row):
            continue
        pv = cell(row, cols, "period")
        if re.search(r"合计|小计|总计", sval(pv)):
            continue
        out.append({"row": i + 1, "period_raw": sval(pv), "period": parse_period(pv),
                    "dept": sval(cell(row, cols, "dept")),
                    "value": to_num(cell(row, cols, "value")), "value_raw": sval(cell(row, cols, "value")),
                    "output": to_num(cell(row, cols, "output")), "output_raw": sval(cell(row, cols, "output"))})
    return out


def parse_fac(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        name = sval(cell(row, cols, "cat"))
        if not name:
            continue
        fr = cell(row, cols, "f")
        out.append({"row": i + 1, "cat": name, "unit": sval(cell(row, cols, "unit")),
                    "f": to_num(fr), "f_raw": sval(fr), "scope": parse_scope(cell(row, cols, "scope"))})
    return out


# ---------- 计算 + 检查 ----------

def compute(cons, fac, amap):
    P = []

    def add(lv, r, what, fix):
        P.append((lv, f"消耗第 {r['row']} 行" + (f"（{r['dept']} {r['cat_raw']}）" if r["dept"] or r["cat_raw"] else ""),
                  what, fix))

    ok, seen = [], {}
    for r in cons:
        r["ok"] = False
        r["kg"] = 0.0
        key = match_cat(r["cat_raw"], amap)
        r["key"] = key
        if r["period"] is None:
            add("✘", r, f"期间「{r['period_raw'] or '空'}」认不出", "写成 2026-03、2026年3月、202603，整年写 2026，按季写 2026Q1")
        if not r["cat_raw"]:
            add("✘", r, "类别为空", "写能源或活动类别，如 电力、天然气、柴油、差旅-飞机")
            continue
        if key is None:
            add("✘", r, f"类别「{r['cat_raw']}」认不出，没有内置因子",
                "改成内置类别名（电力、天然气、柴油、汽油、液化石油气、外购热力、外购蒸汽、差旅-飞机/高铁/汽车、物流-公路货运），"
                "或用 --factors 给它配因子")
            continue
        e = fac[key]
        if r["qty"] is None:
            add("✘", r, f"数量「{r['qty_raw'] or '空'}」不是数字", "只写数字，单位写在单位列")
            continue
        if r["qty"] < 0:
            add("✘", r, f"数量是负数 {r['qty']:g}", "消耗量不能为负；冲减上月多报的请直接改上月的数")
            continue
        if not r["unit"]:
            add("✘", r, "单位为空", f"{key} 写 {e['unit']} 或可换算的单位")
            continue
        q, how = convert(r["qty"], r["unit"], e)
        if q is None:
            if how == "unit":
                add("✘", r, f"单位「{r['unit']}」认不出",
                    "认的单位：kWh/度/MWh/万度、m³/万方、L/升、kg/吨、GJ/MJ、人公里、吨公里")
            else:
                add("✘", r, f"单位「{r['unit']}」是{DIM_NAME[unit_info(r['unit'])[0]]}，{key} 的因子按 {e['unit']} 算，换不过去",
                    f"{key} 请写成{DIM_NAME[e['udim']]}单位（如 {e['unit']}）")
            continue
        r.update(conv=q, how=how, f=e["f"], kg=q * e["f"], scope=e["scope"], ok=True)
        if r["qty"] == 0:
            add("·", r, "数量是 0", "没有消耗可以删掉这一行")
        if not r["dept"]:
            add("⚠", r, "部门/厂区为空", "补上部门，按部门汇总时会归到「（未填部门）」")
        if r["period"]:
            k2 = (r["period"], r["dept"], key)
            if k2 in seen:
                add("⚠", r, f"和第 {seen[k2]} 行同期间、同部门、同类别（{r['period']} {r['dept'] or '未填部门'} {key}），疑似重复",
                    "确认不是同一张票据录了两次；是两块电表、两个气表就在备注写清楚")
            else:
                seen[k2] = r["row"]
        ok.append(r)
    return ok, P


def check_outp(outp, ok_rows):
    P = []
    pers = {r["period"] for r in ok_rows if r["period"]}
    for o in outp:
        w = f"产值表第 {o['row']} 行（{o['period_raw'] or '空'}）"
        if o["period"] is None:
            P.append(("✘", w, f"期间「{o['period_raw'] or '空'}」认不出", "写成 2026-03 这类格式"))
        if o["value"] is not None and o["value"] == 0:
            P.append(("✘", w, "产值为 0，这一期 tCO2e/万元 算不出来", "停产月份留空即可；有产值就补上实际数"))
        if o["value"] is not None and o["value"] < 0:
            P.append(("✘", w, "产值是负数", "核对产值"))
        if o["value"] is None and o["value_raw"]:
            P.append(("✘", w, f"产值「{o['value_raw']}」不是数字", "只写数字，单位万元"))
        if o["output"] is not None and o["output"] == 0:
            P.append(("⚠", w, "产量为 0，这一期 kgCO2e/件 算不出来", "停产月份留空即可"))
        if o["period"] and pers and o["period"] not in pers:
            P.append(("·", w, f"消耗表里没有 {o['period']} 的数据", "期间写法要和消耗表一致"))
    return P


def year_of(p):
    return p[:4] if p and re.match(r"\d{4}", p) else None


def summarize(ok_rows, outp, fac):
    tot = sum(r["kg"] for r in ok_rows) / 1000
    by_scope = OrderedDict((s, 0.0) for s in (1, 2, 3))
    by_cat = OrderedDict()
    by_dept = OrderedDict()
    by_per = OrderedDict()
    for r in sorted(ok_rows, key=lambda x: (x["period"] or "", x["dept"])):
        t = r["kg"] / 1000
        by_scope[r["scope"]] += t
        c = by_cat.setdefault(r["key"], {"scope": r["scope"], "conv": 0.0, "unit": fac[r["key"]]["unit"], "t": 0.0})
        c["conv"] += r["conv"]
        c["t"] += t
        d = by_dept.setdefault(r["dept"] or "（未填部门）", {1: 0.0, 2: 0.0, 3: 0.0})
        d[r["scope"]] += t
        p = by_per.setdefault(r["period"] or r["period_raw"] or "期间不明", {1: 0.0, 2: 0.0, 3: 0.0})
        p[r["scope"]] += t
    by_per = OrderedDict(sorted(by_per.items()))
    # 强度
    pv = OrderedDict()
    for o in outp:
        if not o["period"]:
            continue
        x = pv.setdefault(o["period"], {"value": None, "output": None})
        if o["value"] is not None:
            x["value"] = (x["value"] or 0) + o["value"]
        if o["output"] is not None:
            x["output"] = (x["output"] or 0) + o["output"]
    inten = []
    for p, sc in by_per.items():
        t = sum(sc.values())
        x = pv.get(p, {"value": None, "output": None})
        v, n = x["value"], x["output"]
        inten.append([p, t, v, (t / v) if v else None, n, (t * 1000 / n) if n else None])
    tv = sum(x["value"] for p, x in pv.items() if x["value"] and p in by_per) or None
    tn = sum(x["output"] for p, x in pv.items() if x["output"] and p in by_per) or None
    t_v = sum(sum(by_per[p].values()) for p, x in pv.items() if x["value"] and p in by_per)
    t_n = sum(sum(by_per[p].values()) for p, x in pv.items() if x["output"] and p in by_per)
    inten_tot = ["合计（有产值/产量的期间）", tot, tv, (t_v / tv) if tv else None, tn, (t_n * 1000 / tn) if tn else None]
    # 同比
    years = sorted({year_of(r["period"]) for r in ok_rows if year_of(r["period"])})
    yoy = None
    if len(years) >= 2:
        y1, y0 = years[-1], years[-2]
        def ysum(y, f=lambda r: True):
            return sum(r["kg"] for r in ok_rows if year_of(r["period"]) == y and f(r)) / 1000
        months = lambda y: {r["period"][5:] for r in ok_rows if year_of(r["period"]) == y and len(r["period"]) == 7}
        m0, m1 = months(y0), months(y1)
        common = sorted(m0 & m1)
        rows_s = [[SCOPE_NAME[s], ysum(y0, lambda r, s=s: r["scope"] == s), ysum(y1, lambda r, s=s: r["scope"] == s)]
                  for s in (1, 2, 3)]
        rows_c = [[k, ysum(y0, lambda r, k=k: r["key"] == k), ysum(y1, lambda r, k=k: r["key"] == k)] for k in by_cat]
        rows_m = [[f"{m} 月", ysum(y0, lambda r, m=m: r["period"][5:] == m), ysum(y1, lambda r, m=m: r["period"][5:] == m)]
                  for m in common]
        yv = {y: sum(x["value"] or 0 for p, x in pv.items() if year_of(p) == y) for y in (y0, y1)}
        yoy = {"y0": y0, "y1": y1, "tot": [ysum(y0), ysum(y1)], "scope": rows_s, "cat": rows_c, "month": rows_m,
               "same": m0 == m1, "common": common,
               "same_tot": [sum(r[1] for r in rows_m), sum(r[2] for r in rows_m)],
               "inten": [(ysum(y0) / yv[y0]) if yv[y0] else None, (ysum(y1) / yv[y1]) if yv[y1] else None]}
    return {"tot": tot, "scope": by_scope, "cat": by_cat, "dept": by_dept, "per": by_per,
            "inten": inten, "inten_tot": inten_tot, "yoy": yoy, "has_outp": bool(pv)}


def chg(a, b):
    return (b - a) / a if a else None


# ---------- 读入 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f)
    best = pick(sheets, "cons", prefer=getattr(a, "sheet", None))
    if best is None:
        raise hk.UserError("没认出消耗表：表头至少要有 类别、数量、单位 三列（再加 期间、部门/厂区），表头放在前几行")
    if getattr(a, "sheet", None) and best[1] != a.sheet:
        raise hk.UserError(f"「{a.sheet}」这张表没认出消耗表的表头，或者没有这张表")
    _, csheet, crows, chrow, ccols = best
    cons = parse_cons(crows, chrow, ccols)
    if not cons:
        raise hk.UserError("消耗表表头认出来了，但下面没有数据")

    outp, osrc = [], ""
    if getattr(a, "output", None):
        of = hk.need_file(a.output, ".xlsx", ".xlsm", ".csv", ".xls")
        ob = pick(open_book(of), "outp")
        if ob is None:
            raise hk.UserError("--output 这个文件里没认出产值/产量表：要有 期间 和 产值（万元）或 产量（件）")
        osrc = f"{of.name}「{ob[1]}」"
    else:
        ob = pick(sheets, "outp", skip=(csheet,))
        if ob is not None:
            osrc = f"{f.name}「{ob[1]}」"
    if ob is not None:
        outp = parse_outp(ob[2], ob[3], ob[4])

    custom, fsrc = [], ""
    if getattr(a, "factors", None):
        ff = hk.need_file(a.factors, ".xlsx", ".xlsm", ".csv", ".xls")
        fb = pick(open_book(ff), "fac")
        if fb is None:
            raise hk.UserError("--factors 这个文件里没认出因子表：要有 类别、单位、因子（kgCO2e/单位）、范围")
        custom = parse_fac(fb[2], fb[3], fb[4])
        fsrc = f"{ff.name}「{fb[1]}」"
    if a.steam_gj is not None and a.steam_gj <= 0:
        raise hk.UserError("--steam-gj 要大于 0（1 t 蒸汽折多少 GJ，常用 2.8）")
    fac, amap, fprob = build_factors(a.steam_gj or 2.8, custom)
    ok, cprob = compute(cons, fac, amap)
    oprob = check_outp(outp, ok)
    prob = fprob + cprob + oprob
    src = {"file": f.name, "csheet": csheet, "osrc": osrc, "fsrc": fsrc, "steam": a.steam_gj or 2.8}
    return src, ccols, cons, ok, outp, fac, prob


# ---------- Excel ----------

def _style():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="BFBFBF")
    return {"head": PatternFill("solid", fgColor="DCE6F1"), "bold": Font(bold=True), "title": Font(bold=True, size=13),
            "red": PatternFill("solid", fgColor="FFC7CE"), "center": Alignment(horizontal="center", vertical="center"),
            "wrap": Alignment(wrap_text=True, vertical="top"),
            "border": Border(left=thin, right=thin, top=thin, bottom=thin), "grey": Font(color="808080", size=9)}


def write_table(ws, r0, head, rows, widths=None, fmt=None, st=None):
    from openpyxl.utils import get_column_letter
    st = st or _style()
    fmt = fmt or {}
    for j, h in enumerate(head, 1):
        c = ws.cell(r0, j, h)
        c.font, c.fill, c.alignment, c.border = st["bold"], st["head"], st["center"], st["border"]
    for i, row in enumerate(rows, r0 + 1):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.border = st["border"]
            if j in fmt and isinstance(v, (int, float)):
                c.number_format = fmt[j]
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    return r0 + len(rows) + 1


T3 = "#,##0.000"
N2 = "#,##0.00"
PC = "0.0%"


def calc_xlsx(out, S, ok, cons, fac, src, prob):
    from openpyxl import Workbook
    st = _style()
    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    ws["A1"] = f"碳排放核算明细（合计 {S['tot']:,.3f} tCO2e）"
    ws["A1"].font = st["title"]
    ws["A2"] = f"数据来源：{src['file']}「{src['csheet']}」；排放 = 折算后活动数据 × 排放因子；{DEFAULT_NOTE}。"
    ws["A2"].font = st["grey"]
    head = ["原表行", "期间", "部门/厂区", "类别（原文）", "认成", "范围", "数量", "单位", "折算数量", "折算单位",
            "换算说明", "排放因子", "因子单位", "排放 kgCO2e", "排放 tCO2e", "备注"]
    rows = [[r["row"], r["period"] or r["period_raw"], r["dept"], r["cat_raw"], r["key"], SCOPE_NAME[r["scope"]],
             r["qty"], r["unit"], r["conv"], fac[r["key"]]["unit"], r["how"], r["f"], fac[r["key"]]["gas"],
             r["kg"], r["kg"] / 1000, r["note"]] for r in ok]
    bad = [r for r in cons if not r["ok"]]
    rows += [[r["row"], r["period"] or r["period_raw"], r["dept"], r["cat_raw"], r["key"] or "认不出", "未计入",
              r["qty"] if r["qty"] is not None else r["qty_raw"], r["unit"], None, "", "见「数据问题」", None, "",
              None, None, r["note"]] for r in bad]
    end = write_table(ws, 4, head, rows, [7, 9, 12, 14, 13, 8, 12, 8, 13, 9, 18, 9, 18, 14, 12, 14],
                      {7: N2, 9: N2, 12: "0.0000", 14: N2, 15: T3}, st)
    for i in range(end - len(bad), end):
        for j in range(1, 17):
            ws.cell(i, j).fill = st["red"]
    ws.freeze_panes = "C5"

    ws = wb.create_sheet("按范围")
    tot = S["tot"] or 1
    rows = [[SCOPE_DESC[s], t, t / tot if S["tot"] else 0] for s, t in S["scope"].items()]
    rows.append(["合计", S["tot"], 1 if S["tot"] else 0])
    r = write_table(ws, 1, ["范围", "排放 tCO2e", "占比"], rows, [44, 14, 9, 14, 12], {2: T3, 3: PC}, st)
    r = write_table(ws, r + 1, ["类别", "范围", "折算活动数据", "单位", "排放 tCO2e", "占比"],
                    [[k, SCOPE_NAME[c["scope"]], c["conv"], c["unit"], c["t"], c["t"] / tot if S["tot"] else 0]
                     for k, c in sorted(S["cat"].items(), key=lambda x: (x[1]["scope"], -x[1]["t"]))],
                    [44, 14, 16, 10, 14, 9], {3: N2, 5: T3, 6: PC}, st)

    ws = wb.create_sheet("按部门")
    rows = [[d, v[1], v[2], v[3], sum(v.values()), sum(v.values()) / tot if S["tot"] else 0]
            for d, v in sorted(S["dept"].items(), key=lambda x: -sum(x[1].values()))]
    rows.append(["合计"] + [S["scope"][s] for s in (1, 2, 3)] + [S["tot"], 1 if S["tot"] else 0])
    write_table(ws, 1, ["部门/厂区", "范围一 t", "范围二 t", "范围三 t", "合计 tCO2e", "占比"], rows,
                [16, 12, 12, 12, 13, 9], {2: T3, 3: T3, 4: T3, 5: T3, 6: PC}, st)

    ws = wb.create_sheet("按月")
    rows = [[p, v[1], v[2], v[3], sum(v.values())] for p, v in S["per"].items()]
    rows.append(["合计"] + [S["scope"][s] for s in (1, 2, 3)] + [S["tot"]])
    write_table(ws, 1, ["期间", "范围一 t", "范围二 t", "范围三 t", "合计 tCO2e"], rows,
                [12, 12, 12, 12, 13], {2: T3, 3: T3, 4: T3, 5: T3}, st)

    ws = wb.create_sheet("碳强度")
    if S["has_outp"]:
        r = write_table(ws, 1, ["期间", "排放 tCO2e", "产值 万元", "tCO2e/万元产值", "产量 件", "kgCO2e/件"],
                        S["inten"] + [S["inten_tot"]], [24, 13, 12, 15, 12, 12],
                        {2: T3, 3: N2, 4: "0.0000", 5: "#,##0", 6: "0.000"}, st)
        ws.cell(r + 1, 1, "tCO2e/万元产值 = 当期排放 ÷ 当期产值；kgCO2e/件 = 当期排放×1000 ÷ 当期产量；产值或产量为 0、空着的期间不算。").font = st["grey"]
    else:
        ws["A1"] = "没有产值/产量表，碳强度算不出来。在同一个 Excel 里加一张表（期间、产值（万元）、产量（件）），或用 --output 指定。"

    ws = wb.create_sheet("因子说明")
    used = {r["key"] for r in ok}
    rows = [[k, SCOPE_NAME[e["scope"]], e["f"], e["gas"], e["unit"], e["src"], e["note"], "是" if k in used else ""]
            for k, e in fac.items()]
    r = write_table(ws, 1, ["类别", "范围", "因子", "因子单位", "基准单位", "来源与年份", "说明", "本次用到"], rows,
                    [14, 8, 10, 22, 9, 60, 24, 8], {3: "0.0000"}, st)
    notes = ["电力因子 0.5703 kgCO2/kWh 为全国电网平均排放因子（生态环境部 2022 年度数据，2024 年公布）；"
             "各地区、各年度电网因子不同，用当地或最新年度的数据请用 --factors 覆盖。",
             "柴油、汽油按吨填报时用密度换算成升：柴油 0.84 kg/L、汽油 0.73 kg/L。",
             f"外购蒸汽按热量折算：1 t 蒸汽 ≈ {src['steam']:g} GJ，再乘外购热力因子 0.11 tCO2/GJ；蒸汽参数不同可用 --steam-gj 覆盖。",
             "差旅、物流因子为常用估算值（约值），用于范围三的粗略估算。",
             "所有内置因子均为默认值，以当地主管部门最新公布为准。"]
    for i, n in enumerate(notes, r + 1):
        ws.cell(i, 1, n).font = st["grey"]

    if S["yoy"]:
        Y = S["yoy"]
        ws = wb.create_sheet("同比")
        h = ["项目", f"{Y['y0']} tCO2e", f"{Y['y1']} tCO2e", "变化 t", "同比"]
        fm = {2: T3, 3: T3, 4: T3, 5: PC}
        r = write_table(ws, 1, h, [["全年合计（各自全部期间）", Y["tot"][0], Y["tot"][1], Y["tot"][1] - Y["tot"][0],
                                   chg(*Y["tot"])]]
                        + ([[f"可比月份合计（{len(Y['common'])} 个月）", Y["same_tot"][0], Y["same_tot"][1],
                             Y["same_tot"][1] - Y["same_tot"][0], chg(*Y["same_tot"])]] if Y["common"] else []),
                        [28, 14, 14, 12, 9], fm, st)
        r = write_table(ws, r + 1, h, [[a, b, c, c - b, chg(b, c)] for a, b, c in Y["scope"]], None, fm, st)
        r = write_table(ws, r + 1, h, [[a, b, c, c - b, chg(b, c)] for a, b, c in Y["cat"]], None, fm, st)
        if Y["month"]:
            r = write_table(ws, r + 1, h, [[a, b, c, c - b, chg(b, c)] for a, b, c in Y["month"]], None, fm, st)
        if Y["inten"][0] and Y["inten"][1]:
            r = write_table(ws, r + 1, ["碳强度", Y["y0"], Y["y1"], "变化", "同比"],
                            [["tCO2e/万元产值", Y["inten"][0], Y["inten"][1], Y["inten"][1] - Y["inten"][0],
                              chg(*Y["inten"])]], None, {2: "0.0000", 3: "0.0000", 4: "0.0000", 5: PC}, st)
        if not Y["same"]:
            ws.cell(r + 1, 1, "两年覆盖的月份不一样，全年合计不可直接比，看「可比月份合计」和逐月对比。").font = st["grey"]

    if prob:
        ws = wb.create_sheet("数据问题")
        write_table(ws, 1, ["级别", "位置", "问题", "怎么改"], [list(p) for p in prob], [6, 30, 56, 56], None, st)
    wb.save(str(out))


# ---------- Word ----------

def calc_docx(out, S, ok, cons, fac, src, prob):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Pt

    d = Document()
    stl = d.styles["Normal"]
    stl.font.name = "宋体"
    stl.font.size = Pt(10.5)
    stl.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

    def table(head, rows):
        t = d.add_table(rows=1, cols=len(head))
        t.style = "Table Grid"
        for j, h in enumerate(head):
            t.rows[0].cells[j].text = str(h)
            for p in t.rows[0].cells[j].paragraphs:
                for rn in p.runs:
                    rn.bold = True
        for row in rows:
            cs = t.add_row().cells
            for j, v in enumerate(row):
                cs[j].text = v if isinstance(v, str) else (f"{v:,.3f}" if isinstance(v, float) else str(v))
        d.add_paragraph()

    h = d.add_heading("企业碳排放核算说明", 0)
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pers = [p for p in S["per"] if re.match(r"\d{4}", p)]
    span = f"{pers[0]} 至 {pers[-1]}" if pers else "（期间不明）"
    d.add_paragraph(f"数据来源：{src['file']}（工作表「{src['csheet']}」）；核算期间：{span}；生成日期：{date.today().isoformat()}。")

    d.add_heading("一、核算边界", 1)
    depts = list(S["dept"].keys())
    d.add_paragraph(f"组织边界：消耗表中列出的 {len(depts)} 个部门/厂区：" + "、".join(depts[:20])
                    + ("等" if len(depts) > 20 else "") + "。未列入表中的场所、车辆和活动不在本次核算范围内。")
    for s in (1, 2, 3):
        cats = [k for k, c in S["cat"].items() if c["scope"] == s]
        d.add_paragraph(f"{SCOPE_DESC[s]}：" + ("、".join(cats) if cats else "本次没有数据"), style="List Bullet")
    d.add_paragraph("温室气体种类：电力、燃料和热力以 CO2 为主，差旅物流按 CO2 当量（CO2e）估算；"
                    "未核算工业生产过程排放、逸散排放（如制冷剂泄漏）、废弃物处理和采购商品的上游排放。")

    d.add_heading("二、核算方法", 1)
    d.add_paragraph("采用排放因子法：排放量（kgCO2e）= 活动数据（折算到因子单位）× 排放因子（kgCO2e/单位），"
                    "汇总后除以 1000 得到 tCO2e。核算思路参照温室气体核算体系（GHG Protocol）的范围划分和"
                    "国家发布的企业温室气体排放核算方法与报告指南。")
    d.add_paragraph("单位换算：电量 1 MWh = 1000 kWh、1 万度 = 10000 kWh；天然气 1 万方 = 10000 m³；"
                    "柴油按 0.84 kg/L、汽油按 0.73 kg/L 把吨换成升；热量 1 GJ = 1000 MJ；"
                    f"外购蒸汽 1 t ≈ {src['steam']:g} GJ。")
    d.add_paragraph("碳强度：tCO2e/万元产值 = 排放量 ÷ 产值（万元）；kgCO2e/件 = 排放量 × 1000 ÷ 产量（件）。")

    d.add_heading("三、排放因子", 1)
    used = [k for k in fac if k in S["cat"]]
    table(["类别", "范围", "因子", "单位", "来源与年份"],
          [[k, SCOPE_NAME[fac[k]["scope"]], f"{fac[k]['f']:g}", fac[k]["gas"], fac[k]["src"]] for k in used])
    d.add_paragraph(f"以上内置因子均为{DEFAULT_NOTE}。" + (f"本次使用了用户因子表 {src['fsrc']}。" if src["fsrc"] else ""))

    d.add_heading("四、核算结果", 1)
    d.add_paragraph(f"核算期间排放总量 {S['tot']:,.3f} tCO2e。")
    tot = S["tot"] or 1
    table(["范围", "排放 tCO2e", "占比"],
          [[SCOPE_NAME[s], t, f"{t / tot * 100:.1f}%"] for s, t in S["scope"].items()] + [["合计", S["tot"], "100%"]])
    top = sorted(S["dept"].items(), key=lambda x: -sum(x[1].values()))[:10]
    table(["部门/厂区", "排放 tCO2e", "占比"], [[k, sum(v.values()), f"{sum(v.values()) / tot * 100:.1f}%"] for k, v in top])
    topc = sorted(S["cat"].items(), key=lambda x: -x[1]["t"])
    table(["类别", "排放 tCO2e", "占比"], [[k, c["t"], f"{c['t'] / tot * 100:.1f}%"] for k, c in topc])
    it = S["inten_tot"]
    if S["has_outp"]:
        d.add_paragraph("碳强度（有产值/产量的期间合计）："
                        + (f"{it[3]:.4f} tCO2e/万元产值" if it[3] else "产值缺失")
                        + "；" + (f"{it[5]:.3f} kgCO2e/件" if it[5] else "产量缺失") + "。")
    else:
        d.add_paragraph("没有提供产值/产量表，未计算碳强度。")
    Y = S["yoy"]
    if Y:
        c = chg(*Y["tot"])
        d.add_paragraph(f"同比：{Y['y0']} 年 {Y['tot'][0]:,.3f} t，{Y['y1']} 年 {Y['tot'][1]:,.3f} t"
                        + (f"，变化 {c * 100:+.1f}%" if c is not None else "") + "。"
                        + ("" if Y["same"] else
                           f"两年覆盖月份不同，可比的 {len(Y['common'])} 个月合计 {Y['same_tot'][0]:,.3f} t → {Y['same_tot'][1]:,.3f} t"
                           + (f"（{chg(*Y['same_tot']) * 100:+.1f}%）" if chg(*Y['same_tot']) is not None else "") + "。"))

    d.add_heading("五、局限与说明", 1)
    nb = sum(1 for r in cons if not r["ok"])
    for t in [
        f"本次读到 {len(cons)} 行消耗数据，计入 {len(ok)} 行" + (f"，{nb} 行因类别、单位、数量或期间问题未计入（见 Excel「数据问题」）" if nb else "") + "。",
        "内置因子为全国平均或常用缺省值，与本地区、本年度及具体燃料品质会有差异；"
        "对外披露、碳配额清缴或第三方核查时，请按主管部门最新公布的因子和行业核算指南复核。",
        "电力排放按位置法（全国电网平均因子）计算，未考虑绿电交易、绿证等市场法调整。",
        "差旅、物流为范围三的部分类别，因子为估算值，不代表完整的范围三排放。",
        "核算结果依赖活动数据的准确性，建议用能源发票、计量表读数和差旅系统数据交叉核对。",
    ]:
        d.add_paragraph(t, style="List Bullet")
    p = d.add_paragraph(DISCLAIM)
    for rn in p.runs:
        rn.font.size = Pt(9)
    d.save(str(out))


# ---------- 命令 ----------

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
        print("  " + "  ".join(padc(v, widths[i], right=bool(re.fullmatch(r"[-+]?[\d,.%]+", str(v))))
                               for i, v in enumerate(r)))


def cmd_calc(a):
    src, cols, cons, ok, outp, fac, prob = load(a)
    bad = [p for p in prob if p[0] == "✘"]
    if a.strict and bad:
        raise hk.UserError(f"有 {len(bad)} 条必须改的数据问题（--strict 模式不出结果）；先跑 check 看怎么改")
    if not ok:
        raise hk.UserError("一行都没算进去：类别或单位全都认不出，先跑 check")
    S = summarize(ok, outp, fac)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x = hk.new_path(out_dir / "碳排放核算.xlsx")
    w = hk.new_path(out_dir / "核算说明.docx")
    calc_xlsx(x, S, ok, cons, fac, src, prob)
    calc_docx(w, S, ok, cons, fac, src, prob)

    print(f"消耗表：{src['file']}「{src['csheet']}」 {len(cons)} 行，计入 {len(ok)} 行"
          + (f"，{len(cons) - len(ok)} 行没算（见下）" if len(cons) > len(ok) else ""))
    print("认出列：" + "、".join(COL_NAME[k] for k in CONS_ORDER if k in cols))
    print("产值/产量：" + (src["osrc"] or "没有（碳强度不算）") + "　因子：内置" + (f" + {src['fsrc']}" if src["fsrc"] else ""))
    print(f"\n排放总量 {S['tot']:,.3f} tCO2e")
    tot = S["tot"] or 1
    print_table(["范围", "tCO2e", "占比"], [[SCOPE_NAME[s], f"{t:,.3f}", f"{t / tot * 100:.1f}%"] for s, t in S["scope"].items()])
    print()
    print_table(["类别", "范围", "折算活动数据", "单位", "tCO2e"],
                [[k, SCOPE_NAME[c["scope"]], f"{c['conv']:,.2f}", c["unit"], f"{c['t']:,.3f}"]
                 for k, c in sorted(S["cat"].items(), key=lambda x: -x[1]["t"])])
    print("\n按部门：" + "；".join(f"{k} {sum(v.values()):,.2f} t" for k, v in
                                sorted(S["dept"].items(), key=lambda x: -sum(x[1].values()))))
    it = S["inten_tot"]
    if S["has_outp"]:
        print("碳强度：" + (f"{it[3]:.4f} tCO2e/万元产值" if it[3] else "产值缺失") + "，"
              + (f"{it[5]:.3f} kgCO2e/件" if it[5] else "产量缺失"))
    Y = S["yoy"]
    if Y:
        c = chg(*Y["tot"])
        cs = chg(*Y["same_tot"]) if Y["common"] else None
        print(f"同比：{Y['y0']} {Y['tot'][0]:,.2f} t → {Y['y1']} {Y['tot'][1]:,.2f} t"
              + (f"（{c * 100:+.1f}%）" if c is not None else "")
              + ("" if Y["same"] else f"；月份不齐，可比 {len(Y['common'])} 个月 "
                 f"{Y['same_tot'][0]:,.2f} → {Y['same_tot'][1]:,.2f} t" + (f"（{cs * 100:+.1f}%）" if cs is not None else "")))
    skipped = [p for p in prob if p[0] == "✘" and p[1].startswith("消耗")]
    if skipped:
        print(f"\n✘ 消耗表有 {len(skipped)} 条必须改（类别、单位、数量有问题的行没算进去；"
              "期间认不出的行计入了总量，但按月和同比里单独成一期）：")
        for _, wh, what, _ in skipped[:10]:
            print(f"  {wh}　{what}")
        if len(skipped) > 10:
            print(f"  ……共 {len(skipped)} 条，见 Excel「数据问题」")
    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条" + ("（先跑 check 看怎么改）" if bad else ""))
    print("\n已生成：")
    print(f"  {x}\n    明细、按范围、按部门、按月、碳强度、因子说明" + ("、同比" if Y else "") + ("、数据问题" if prob else ""))
    print(f"  {w}\n    边界、方法、因子、结果、局限")
    print(f"\n内置因子是{DEFAULT_NOTE}。")
    return 0


def cmd_check(a):
    src, cols, cons, ok, outp, fac, prob = load(a)
    print(f"碳排放数据检查：{src['file']}「{src['csheet']}」{len(cons)} 行（能算 {len(ok)} 行）；"
          f"产值/产量：{src['osrc'] or '没有'}；因子：内置" + (f" + {src['fsrc']}" if src["fsrc"] else ""))
    print("认出列：" + "、".join(COL_NAME[k] for k in CONS_ORDER if k in cols))
    for k in ("period", "dept"):
        if k not in cols:
            print(f"  ⚠ 缺列：{COL_NAME[k]}（{'按月汇总和同比' if k == 'period' else '按部门汇总'}做不了）")
    if not src["osrc"]:
        print("  ⚠ 没有产值/产量表：碳强度算不出来")
    print()
    for tag, head in (("✘", "必须改：这些行不会计入排放，或强度算不出"), ("⚠", "留意：可能重复或缺信息"), ("·", "看情况")):
        items = [p for p in prob if p[0] == tag]
        print(f"{tag} {head}（{len(items)}）")
        for i, (_, w, what, fix) in enumerate(items, 1):
            print(f"  {i}. {w}　{what}")
            print(f"     怎么改：{fix}")
        print()
    nb = sum(1 for p in prob if p[0] == "✘")
    print(f"合计 ✘ {nb} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条，· {sum(1 for p in prob if p[0] == '·')} 条")
    print("先把 ✘ 改掉再跑 calc，不然排放量会少算。" if nb else "✘ 没有，可以跑 calc。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    st = _style()
    out = Path(a.out).expanduser() if a.out else Path.cwd() / "能源消耗.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "能源消耗.xlsx"
    out = hk.new_path(out)
    rows = []
    # 两年 1–6 月，三个厂区；数量按确定的小波动造，便于复跑一致
    base = {
        ("一厂", "电力", "kWh"): 180000, ("一厂", "天然气", "m³"): 12000, ("一厂", "外购蒸汽", "吨"): 160,
        ("二厂", "电力", "万度"): 9.5, ("二厂", "柴油", "吨"): 2.2, ("二厂", "外购热力", "GJ"): 420,
        ("总部", "电力", "度"): 26000, ("总部", "汽油", "L"): 900, ("总部", "差旅-飞机", "人公里"): 42000,
        ("总部", "差旅-高铁", "人公里"): 65000, ("物流部", "公路货运", "吨公里"): 160000,
        ("物流部", "柴油", "L"): 3800, ("一厂", "液化石油气", "kg"): 300,
    }
    for y, k in ((2025, 1.0), (2026, 0.93)):
        for m in range(1, 7):
            w = 1 + ((m * 7) % 5 - 2) * 0.03
            for (dept, cat, unit), q in base.items():
                v = q * k * w
                v = round(v, 2) if v < 100 else round(v)
                rows.append([f"{y}-{m:02d}", dept, cat, v, unit, ""])
    # 埋问题
    rows.append(["2026-06", "二厂", "生物质颗粒", 18, "吨", "新上的锅炉"])          # 1 类别认不出
    rows.append(["2026-05", "物流部", "柴油", 12, "桶", "临时补油"])                # 2 单位认不出
    rows.append(["2026-04", "总部", "差旅-汽车", -800, "人公里", "冲减"])           # 3 数量为负
    rows.append(["上半年", "总部", "差旅-汽车", 5200, "人公里", "上半年合计"])        # 4 期间认不出
    rows.append(["2026-03", "一厂", "电力", 180000 * 0.93 * w, "kWh", "补录"])      # 5 同期同部门同类重复
    rows[-1][3] = round(rows[-1][3])
    outp = []
    for y, k in ((2025, 1.0), (2026, 1.06)):
        for m in range(1, 7):
            outp.append([f"{y}-{m:02d}", round(1650 * k * (1 + (m % 3) * 0.04), 1), round(52000 * k * (1 + (m % 3) * 0.04))])
    outp[-2][1] = 0                                                               # 6 产值为 0（2026-05）

    wb = Workbook()
    ws = wb.active
    ws.title = "消耗"
    ws["A1"] = "示例能源和活动消耗表（数据是编的，只用来试 check / calc）"
    ws["A1"].font = st["bold"]
    write_table(ws, 2, ["期间", "部门/厂区", "能源或活动类别", "数量", "单位", "备注"], rows,
                [10, 10, 16, 12, 9, 14], {4: "#,##0.##"}, st)
    ws.freeze_panes = "A3"
    ws = wb.create_sheet("产值产量")
    write_table(ws, 1, ["期间", "产值（万元）", "产量（件）"], outp, [10, 13, 12], {2: "#,##0.0", 3: "#,##0"}, st)
    wb.save(str(out))

    print(f"已存：{out}（两张表：消耗 {len(rows)} 行、产值产量 {len(outp)} 行）")
    print("2025 年和 2026 年各 1–6 月，一厂、二厂、总部、物流部，含电、天然气、柴油、汽油、液化石油气、外购热力、"
          "外购蒸汽、差旅、公路货运；有两年数据，calc 会自动出同比。故意留了 6 处问题：")
    n0 = len(rows) - 5 + 3  # 表头在第 2 行，数据从第 3 行起
    print(f"  1. 第 {n0} 行：类别「生物质颗粒」认不出（没有内置因子，可用 --factors 补）")
    print(f"  2. 第 {n0 + 1} 行：柴油单位写成「桶」，认不出")
    print(f"  3. 第 {n0 + 2} 行：差旅-汽车 数量为负")
    print(f"  4. 第 {n0 + 3} 行：期间写成「上半年」，认不出")
    print(f"  5. 第 {n0 + 4} 行：2026-03 一厂 电力 和前面同期同部门同类重复")
    print("  6. 产值产量表 2026-05：产值为 0")
    print("\n接着跑：check 能源消耗.xlsx　和　calc 能源消耗.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    for mod, pkg, use in (("openpyxl", "openpyxl", "读消耗表、写核算 Excel"), ("docx", "python-docx", "写核算说明 Word")):
        try:
            m = __import__(mod)
            print(f"{pkg} {getattr(m, '__version__', '')}：{use}".replace(" ：", "：已装："))
        except ImportError:
            ok = False
            print(f"{pkg} 没装：运行 pip install -r requirements.txt")
    print(f"内置排放因子 {len(BUILTIN)} 类（电力、燃料、热力蒸汽、差旅、物流），{DEFAULT_NOTE}。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cc3.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    for name, hp in (("calc", "算排放：出碳排放核算 Excel 和核算说明 Word"),
                     ("check", "查数据：类别、单位、数量、期间、重复、产值为 0")):
        c = s.add_parser(name, help=hp)
        c.add_argument("file", help="消耗表（产值/产量表可以放在同一个 Excel 的另一张表里）")
        c.add_argument("--sheet", help="消耗数据在哪张表")
        c.add_argument("--output", help="产值/产量表在另一个文件里时指定它")
        c.add_argument("--factors", help="自定义因子表（类别、单位、因子 kgCO2e/单位、范围），覆盖或新增")
        c.add_argument("--steam-gj", type=float, help="1 t 蒸汽折多少 GJ（默认 2.8）")
        if name == "calc":
            c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
            c.add_argument("--strict", action="store_true", help="有必须改的数据问题就不出结果")
    c = s.add_parser("sample", help="造一份两年的示例消耗表和产值产量表，故意留 6 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"calc": cmd_calc, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
