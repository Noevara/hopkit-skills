"""绕车视频·二手车车源：读车况表（品牌车型、年份、里程、变速箱、排量、过户次数、事故/泡水/火烧、
漆面、轮胎、保养、价格），提炼 5 个卖点，写 60–90 秒绕车口播稿（车头→左侧→车尾→右侧→内饰→机舱→
总结），出镜头清单、字幕分段、5 个平台标题，核对车况描述前后矛盾。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import statistics
import sys
import unicodedata
from datetime import date, datetime
from pathlib import Path

import hk_route as hk

# ---------- 字段 ----------
LABEL = {
    "brand": "品牌", "model": "车型", "year": "年份", "mileage": "里程",
    "gearbox": "变速箱", "displacement": "排量", "transfers": "过户次数",
    "condition": "车况", "paint": "漆面", "tires": "轮胎",
    "maintenance": "保养", "price": "价格", "city": "城市", "refprice": "参考价",
}
ORDER = ["brand", "model", "year", "mileage", "gearbox", "displacement", "transfers",
         "condition", "paint", "tires", "maintenance", "price", "city", "refprice"]
# 缺了就得先补的：车名、车龄、里程缺了开头报不了车；价格缺了可以用 --price 补
HARD = ("brand", "model", "year", "mileage")

ALIASES = {
    "brand": ["品牌", "厂牌", "厂商", "汽车品牌", "车辆品牌", "make"],
    "model": ["车型", "车系", "车型名称", "版本", "款型", "型号", "model"],
    "year": ["年份", "年款", "上牌时间", "上牌年份", "上牌日期", "首次上牌", "登记时间", "车龄"],
    "mileage": ["里程", "表显里程", "行驶里程", "公里数", "里程数", "表显", "mileage", "km"],
    "gearbox": ["变速箱", "变速器", "波箱", "挡位类型", "档位类型", "gearbox"],
    "displacement": ["排量", "发动机排量", "排气量", "发动机", "动力"],
    "transfers": ["过户次数", "过户", "转手次数", "几手", "手数", "车主数"],
    "condition": ["车况描述", "车况说明", "车况情况", "车况", "事故描述", "事故情况", "事故", "损伤"],
    "paint": ["漆面描述", "漆面情况", "漆面", "钣金喷漆", "外观", "车漆"],
    "tires": ["轮胎情况", "轮胎磨损", "轮胎", "胎况", "轮胎年限"],
    "maintenance": ["保养记录", "维保记录", "维修记录", "保养情况", "保养"],
    "price": ["价格", "报价", "售价", "车价", "要价", "挂牌价", "报价（万）", "价格（万）"],
    "city": ["所在城市", "看车地", "上牌地", "所在地", "城市", "地区"],
    "refprice": ["参考价", "市场价", "同款均价", "同年份均价", "市场参考价", "指导价", "新车价", "估价"],
}

# 事故 / 漆面 / 泡水火烧的词表
BODY_WORDS = ("钣金", "喷漆", "补漆", "做漆", "换件", "更换", "修复", "变形", "拆装")
SEVERE = ("重大事故", "结构件", "纵梁", "大梁", "切割", "气囊弹出", "A柱", "B柱", "C柱")
ORIG_PAINT = ("原版原漆", "全车原漆", "全车原版", "原厂漆", "原车漆", "无钣金", "无补漆", "无喷漆")
WATER = ("泡水", "水泡", "进水", "涉水", "水淹")
FIRE = ("火烧", "自燃", "过火", "烧过")
CLEAR_WORDS = ("无重大事故", "无事故", "无泡水", "无水泡", "无火烧", "无进水")

RATE = 4.2          # 中文口播每秒大约 4.2 个字
RULES = ("口播稿只用车况表里写的东西，表里没有的一律写「待补」，不替车主编车况；"
         "价格、过户次数、保养记录的最终口径以行驶证、保养单、检测报告为准。")

SLOTS = [  # 七个镜位，按车辆顺序
    ("车头", "站在车头正前 45°，半蹲横拍", "车头灯、格栅、前杠缝隙、前挡风玻璃，从远推到近"),
    ("左侧", "沿车身侧移，手机横拍", "左前轮、腰线、左前门、左后门到左后轮，一镜走完"),
    ("车尾", "车尾正后 3 米，平视", "尾部全貌、尾灯、后杠接缝"),
    ("右侧", "右前 45° 起步，侧移", "右前翼子板、右侧两门、右后轮"),
    ("内饰", "拉开驾驶门，先拍门槛", "门槛、踏板、方向盘、中控、座椅侧翼"),
    ("机舱", "打开引擎盖，俯拍全貌", "机舱整体、纵梁、翼子板内衬、机油尺"),
    ("总结", "退到车头 45°，人站车旁", "人和车同框的全身口播，结尾定格报价和联系方式"),
]

SHOT_TPL = [  # (镜位, 机位, 拍什么, 占本段时长的比例)
    ("车头", "车头正前 45°，半蹲，横拍", "车头灯、格栅、前杠缝隙、前挡风玻璃，从远推到近", 0.62),
    ("车头", "手机贴近 20–30cm", "车标、中网特写，停 2 秒", 0.38),
    ("左侧", "沿车身侧移，脚步放慢", "左前轮、腰线、左前门、左后门到左后轮，一镜走完", 0.60),
    ("左侧", "蹲低，贴近轮胎", "左前轮胎面花纹、轮毂划痕", 0.40),
    ("车尾", "车尾正后 3 米，平视", "尾部全貌、尾灯、后杠接缝", 0.50),
    ("车尾", "后备箱打开，俯拍", "备胎槽、后围板、随车工具", 0.50),
    ("右侧", "右前 45° 起步，侧移", "右前翼子板、右侧两门、右后轮", 0.58),
    ("右侧", "怼近 30cm，侧光", "有喷漆或钣金的位置，拍色差、飞漆、橘皮", 0.42),
    ("内饰", "拉开驾驶门，先拍门槛", "门槛、踏板、方向盘左侧", 0.30),
    ("内饰", "坐进主驾，手持", "方向盘、挡把、中控、座椅侧翼", 0.40),
    ("内饰", "手机正对仪表，特写", "里程表数字，停 3 秒", 0.30),
    ("机舱", "打开引擎盖，俯拍全貌", "机舱整体、纵梁、翼子板内衬", 0.45),
    ("机舱", "手机贴近螺丝和机油尺", "水箱框架螺丝、内衬螺丝、机油尺油色", 0.55),
    ("总结", "车头 45°，人站车旁", "人和车同框的全身口播，结尾定格报价和联系方式", 1.00),
]


# ---------- 小工具 ----------
def dw(s):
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


def short(s, n):
    s = str(s or "").strip()
    return s if len(s) <= n else s[: n - 1] + "…"


def dnum(x, nd=1):
    if x is None:
        return "待补"
    return f"{x:.{nd}f}".rstrip("0").rstrip(".")


def ts(sec):
    s = int(round(sec))
    return f"{s // 60}:{s % 60:02d}"


def say_len(s):
    """口播字数：不算标点"""
    return len(re.sub(r"[，。；、！？：\s「」（）()·—…]", "", s or ""))


def mentions(text, words):
    """词出现了，而且前面不是「无 / 没有 / 未 / 非」——用来分「有泡水」和「无泡水」"""
    text = text or ""
    for w in words:
        for m in re.finditer(re.escape(w), text):
            pre = text[max(0, m.start() - 4):m.start()]
            if not re.search(r"(无|没有|未|非|不含|排除)[^，。；、]{0,3}$", pre):
                return w
    return None


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "").replace("*", "")


# ---------- 读表 ----------
def read_rows(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)], "CSV"
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：先用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    if suffix not in (".xlsx", ".xlsm"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；老的 .xls 请先另存为 .xlsx")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        names = [sheet] if sheet else list(wb.sheetnames)
        if sheet and sheet not in wb.sheetnames:
            raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(wb.sheetnames)}")
        best = None
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            score = max((len(detect_fields(r)) for r in rows[:15]), default=0)
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError("这个 Excel 是空的")
        return best[2], best[1]
    finally:
        wb.close()


def role_of_text(t):
    s = norm(t)
    if not s:
        return None
    for role in ORDER:
        if s in ALIASES[role]:
            return role
    pairs = sorted(((len(a), role, a) for role in ORDER for a in ALIASES[role]), reverse=True)
    for n, role, a in pairs:
        if n >= 2 and a in s:
            return role
    return None


def detect_fields(headers):
    """按表头认列：先精确匹配，再按最长别名匹配"""
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in ORDER:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in ALIASES[role]:
                found[role] = i
                used.add(i)
                break
    pairs = sorted(((len(a), role, a) for role in ORDER for a in ALIASES[role]), reverse=True)
    for i, h in enumerate(hs):
        if i in used or not h or i in found.values():
            continue
        for n, role, a in pairs:
            if n >= 2 and a in h and role not in found:
                found[role] = i
                used.add(i)
                break
    return found


def read_cars(f, sheet=None):
    rows, sname = read_rows(f, sheet)
    best = (0, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_fields(r or [])
        if len(cols) > best[0]:
            best = (len(cols), i, cols)
    score, hrow, cols = best
    if score >= 3 and ("brand" in cols or "model" in cols):
        cars = []
        for idx in range(hrow + 1, len(rows)):
            r = rows[idx] or []
            if not any(c is not None and str(c).strip() for c in r):
                continue
            raw = {role: r[i] for role, i in cols.items() if i < len(r)}
            if not any(str(v or "").strip() for v in raw.values()):
                continue
            cars.append(raw)
        if not cars:
            raise hk.UserError("表头认出来了，但下面没有数据行：第二行开始一台车写一行")
        return cars, sname, f"表头第 {hrow + 1} 行", cols
    # 竖版：字段 | 内容
    kv = {}
    for r in rows:
        r = r or []
        if len(r) < 2:
            continue
        role = role_of_text(r[0])
        v = r[1]
        if role and v is not None and str(v).strip() and role not in kv:
            kv[role] = v
    if len(kv) >= 4:
        return [kv], sname, "竖版（字段｜内容）", {k: None for k in kv}
    shown = rows[hrow] if hrow is not None and hrow < len(rows) else (rows[0] if rows else [])
    names = "、".join(str(h) for h in shown if str(h or "").strip())[:160]
    raise hk.UserError(
        f"认不出车况表（品牌、车型、年份、里程、价格至少要认出 3 列，其中要有品牌或车型）。读到的第一行是：{names}。"
        "把列名改成「品牌」「车型」「年份」「里程」「价格」这样的写法再跑；"
        "竖着写的表就左边一列字段名、右边一列内容")


# ---------- 取值 ----------
def num_of(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    m = re.search(r"\d+(?:\.\d+)?", s)
    return float(m.group()) if m else None


def year_of(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (datetime, date)):
        return v.year
    m = re.search(r"((?:19|20)\d{2})", str(v))
    if not m:
        return None
    y = int(m.group(1))
    return y if 1980 <= y <= date.today().year + 1 else None


CN = {"一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}


def mileage_of(v):
    """一律换成「万公里」"""
    x = num_of(v)
    if x is None:
        return None
    s = str(v)
    if x <= 0:
        return None
    if "万" in s:
        return x
    if x >= 1000:            # 68000 公里
        return x / 1e4
    return x                 # 6.8 已经是万公里


def price_of(v):
    """一律换成「万元」"""
    if v is None or str(v).strip() == "":
        return None
    if isinstance(v, str):
        s = v.replace(",", "").replace("，", "").replace("元", "").strip()
        m = re.fullmatch(r"([\d.]+)\s*[wW]", s)
        if m:
            return float(m.group(1))
    x = num_of(v)
    if x is None or x <= 0:
        return None
    s = str(v)
    if "万" in s:
        return x
    return x if x < 1000 else x / 1e4


def transfers_of(v):
    if v is None or str(v).strip() == "":
        return None
    s = str(v).strip()
    if "手" in s:
        m = re.search(r"([一二两三四五六七八九十\d])", s)
        if m:
            n = CN.get(m.group(1)) or (int(m.group(1)) if m.group(1).isdigit() else None)
            if n is not None:
                return max(n - 1, 0)
    x = num_of(s)
    if x is not None:
        return int(x)
    m = re.search(r"([一二两三四五六七八九十])", s)
    return CN.get(m.group(1)) if m else None


def disp_of(v):
    x = num_of(v)
    if x is None:
        return None
    return x / 1000 if x >= 100 else x


def gb_type(v):
    s = str(v or "").upper()
    if not s:
        return None
    if re.search(r"手动|MT|手波", s):
        return "manual"
    if re.search(r"自动|AT|CVT|DCT|DSG|AMT|双离合|手自一体|无级", s):
        return "auto"
    return None


def parse_car(raw):
    c = {k: (None if v is None or str(v).strip() == "" else str(v).strip()) for k, v in raw.items()}
    c["year_n"] = year_of(c.get("year"))
    c["mileage_n"] = mileage_of(c.get("mileage"))
    c["price_n"] = price_of(c.get("price"))
    c["ref_n"] = price_of(c.get("refprice"))
    c["transfers_n"] = transfers_of(c.get("transfers"))
    c["disp_n"] = disp_of(c.get("displacement"))
    c["gb_type"] = gb_type(c.get("gearbox"))
    c["name"] = "".join(x for x in (c.get("brand"), c.get("model")) if x) or None
    c["age"] = max(date.today().year - c["year_n"], 1) if c.get("year_n") else None
    c["annual"] = round(c["mileage_n"] / c["age"], 2) if (c.get("mileage_n") and c.get("age")) else None
    return c


def speak_name(c):
    b = c.get("brand") or ""
    m = c.get("model") or ""
    if m:
        first = re.split(r"[\s　]+", m)[0]
        first = re.sub(r"\d\.\d\s*[TtLl]$", "", first) or first     # 汉兰达2.0T → 汉兰达
        first = re.sub(r"(19|20)\d{2}款?$", "", first) or first      # 朗逸2018款 → 朗逸
        m2 = short(first, 8)
    else:
        m2 = ""
    if b and m2 and m2.startswith(b):
        return m2
    return (b + m2) or "这台车"


def head_phrase(c):
    """口播里报车名：2018 年的大众朗逸"""
    nm = speak_name(c)
    return f"{c['year_n']} 年的{nm}" if c.get("year_n") else f"{nm}（年份待补）"


def gb_phrase(c):
    """口播里报动力：1.5L 自动"""
    d, g = c.get("displacement"), c.get("gearbox")
    if d and g:
        return f"{d} {g}"
    return g or (f"{d} 排量" if d else "变速箱待补")


def clause(s, n=14):
    """取第一小句，避免引语被截在数字中间"""
    s = str(s or "").strip()
    for part in re.split(r"[，,；;。]", s):
        if part.strip():
            return short(part.strip(), n)
    return short(s, n)


def clear_phrase(cond):
    """把「无重大事故 / 无泡水 / 无火烧」按表里真写了的拼出来，没写的绝不补"""
    cond = cond or ""
    parts = []
    if "无重大事故" in cond:
        parts.append("无重大事故")
    elif "无事故" in cond:
        parts.append("无事故")
    if "无泡水" in cond or "无水泡" in cond:
        parts.append("无泡水")
    if "无火烧" in cond:
        parts.append("无火烧")
    return "、".join(parts)


def headline(c):
    y = f"{c['year_n']} 年" if c.get("year_n") else "年份待补"
    nm = c.get("name") or "车名待补"
    km = f"{dnum(c['mileage_n'])} 万公里" if c.get("mileage_n") is not None else "里程待补"
    gb = c.get("gearbox") or "变速箱待补"
    pr = f"{dnum(c['price_n'])} 万" if c.get("price_n") is not None else "价格待补"
    city = c.get("city") or "城市待补"
    return f"{y} {nm}｜{km}｜{gb}｜{pr}｜{city}"


def right_side_note(c):
    """车况里写到的钣金/喷漆/修复那一句，拍右侧时对着讲"""
    cond = (c.get("condition") or "") + "；" + (c.get("paint") or "")
    for part in re.split(r"[，,；;。]", cond):
        if any(w in part for w in BODY_WORDS):
            return part.strip()
    return None


# ---------- 核对 ----------
def find_issues(c, peers=None):
    out = []

    def add(level, field, title, fix):
        out.append({"level": level, "field": field, "title": title, "fix": fix})

    # 必填
    for role in HARD:
        if not c.get(role):
            fix = {
                "brand": "加一列「品牌」，写车标上的名字：大众、丰田、比亚迪；口播开头要先报车名。",
                "model": "加一列「车型」，写车系名（朗逸、卡罗拉），年款和配置跟在后面：朗逸 2018款 1.5L 自动舒适版。",
                "year": "加一列「年份」或「上牌时间」，写 2018 或 2018-06；没有年份就报不了车龄，也判不了里程合不合理。",
                "mileage": "加一列「里程」，写 6.8万公里 或 68000；里程是二手车第一卖点，缺了稿子少一半。",
            }[role]
            add("✘", role, f"缺「{LABEL[role]}」", fix)
    if not c.get("price"):
        add("⚠", "price", "缺「价格」",
            "加一列「价格」（写 8.8 或 8.8万，都按万元算）；不想改表就加 --price 8.8 直接给报价。")
    for role, why in (("gearbox", "自动还是手动，是买家问得最多的一项"),
                      ("condition", "没有车况描述，稿子只能写「车况待补」，买家会觉得不透明"),
                      ("paint", "漆面情况影响「原版原漆」这类说法，没有就别讲"),
                      ("maintenance", "保养记录是加分项，没有就在稿子里写「待补」")):
        if not c.get(role):
            add("⚠", role, f"缺「{LABEL[role]}」", f"补上{LABEL[role]}：{why}。确实没有的，口播里写「待补」，不要猜。")

    # 数字认不出
    for role, fn, hint in (("year", year_of, "写 2018 或 2018-06，别写「18 年」"),
                           ("mileage", mileage_of, "写 6.8万公里 或 68000，别写「六万多」"),
                           ("price", price_of, "写 8.8 或 8.8万，单位万元"),
                           ("transfers", transfers_of, "写 0、1、2 这样的数字"),
                           ("displacement", disp_of, "写 1.5 或 1.5T")):
        if c.get(role) and fn(c.get(role)) is None:
            add("⚠", role, f"{LABEL[role]}「{short(c.get(role), 16)}」认不出数字", hint + "，认不出就只能写成「待补」。")

    cond = c.get("condition") or ""
    paint = c.get("paint") or ""

    # 漆面 ↔ 车况
    claims_orig = any(w in paint for w in ORIG_PAINT)
    body = [w for w in BODY_WORDS if w in cond]
    if claims_orig and body:
        add("✘", "paint",
            f"漆面写「{short(paint, 12)}」，车况里却有「{body[0]}」",
            "两边对不上：要么漆面写错了，要么车况漏了。按实车核一遍，漆面改成「左后门钣金补漆」"
            "这种能和车况对上的写法；没核清楚之前，口播里一句「原版原漆」都不要讲。")
    elif any(w in paint for w in BODY_WORDS) and claims_orig:
        add("✘", "paint", f"漆面那一格自己就矛盾：{short(paint, 20)}",
            "同一格里又写原版原漆又写钣金喷漆，改成具体位置：右前翼子板补漆，其余原漆。")

    # 无事故 ↔ 重大事故
    severe = mentions(cond, SEVERE)
    if severe:
        if any(w in cond for w in ("无重大事故", "无事故")):
            add("✘", "condition", f"车况里同时有「无重大事故」和「{severe}」",
                "这句不能播出：要么删掉「无重大事故」，要么把损伤位置和程度写清楚。买家一听就知道前后不一。")
        else:
            add("✘", "condition", f"车况里提到「{severe}」，这已经不是小刮小碰",
                "口播里必须原样讲出来，不能按「车况干净」卖；价格也要按事故车重新核。"
                "删掉这类描述再卖，属于隐瞒，出问题要担责。")

    # 泡水 / 火烧
    for w, word in ((mentions(cond, WATER), "泡水"), (mentions(cond, FIRE), "火烧")):
        if w:
            add("✘", "condition", f"车况里提到「{w}」",
                f"{word}车不能按正常车况写卖点：口播第一句就要说明，价格单列，别用「精品车」「准新车」。")

    # 年份 ↔ 里程
    if c.get("year_n") and c.get("mileage_n"):
        a = c["annual"]
        if a is not None and a < 0.3:
            add("⚠", "mileage",
                f"{c['year_n']} 年的车、表显 {dnum(c['mileage_n'])} 万公里，平均一年不到 0.3 万公里",
                "先看保养单、年检记录、里程表有没有被动过：确认是真跑得少再当卖点讲，"
                "否则买家第一反应就是调表。稿子里把「一年跑多少」写出来，比只报总里程可信。")
        elif a is not None and a > 3.0:
            add("⚠", "mileage",
                f"平均一年跑 {dnum(a)} 万公里，偏高",
                "查一下是不是营运、网约车、租赁车；是的话口播里主动说清楚用途，价格按高里程重核。")
        if c["mileage_n"] > 30:
            add("⚠", "mileage", f"里程 {dnum(c['mileage_n'])} 万公里，属于高里程",
                "高里程不是不能卖，但要配合价格：先查同年份同款的市场成交价，别按低里程的价报。")

    # 价格 ↔ 参考价 / 同年份均价
    p = c.get("price_n")
    ref = c.get("ref_n")
    if p and ref:
        d = (p - ref) / ref
        if d <= -0.2:
            add("⚠", "price", f"报价 {dnum(p)} 万，比参考价 {dnum(ref)} 万低 {round(-d * 100)}%",
                "先确认便宜的原因：事故、里程不实、手续问题，还是单纯引流价。口播里要说清楚为什么低，"
                "越不解释，买家越往坏处想。")
        elif d >= 0.2:
            add("⚠", "price", f"报价 {dnum(p)} 万，比参考价 {dnum(ref)} 万高 {round(d * 100)}%",
                "高的部分要有说法：一手车、全程 4S 保养、刚换四条胎。没有说法就按市场价重报。")
    peers = [x for x in (peers or []) if x.get("price_n") and x.get("brand") == c.get("brand")
             and x.get("year_n") == c.get("year_n")]
    if p and peers:
        med = statistics.median([x["price_n"] for x in peers])
        if med and abs(p - med) / med >= 0.2:
            add("⚠", "price", f"报价 {dnum(p)} 万，同品牌同年份另外 {len(peers)} 台的中位数是 {dnum(med)} 万",
                "同一个表里的车价差到 20% 以上，先看差在配置、里程还是车况；稿子里不要拿别人的价做对比，"
                "只讲自己这台的事实。")

    if c.get("transfers_n") is not None and c["transfers_n"] >= 3:
        add("⚠", "transfers", f"过户 {c['transfers_n']} 次",
            "过户多买家一定会问原因。稿子里主动写清楚：家用换车、公司户转个人，还是中间商倒手；说不清就别报「一手」。")

    if c.get("year_n") and c["year_n"] > date.today().year:
        add("✘", "year", f"年份 {c['year_n']} 在未来", "核对上牌时间，写成真实的年份。")

    return out


# ---------- 卖点 ----------
def sell_points(c, issues):
    bad = {i["field"] for i in issues if i["level"] == "✘"}
    cand = []

    def add(pri, field, text, ev, say):
        if field in bad:
            return
        cand.append({"pri": pri, "text": text, "ev": ev, "say": say, "pending": False})

    y, km, annual = c.get("year_n"), c.get("mileage_n"), c.get("annual")
    if y and km is not None:
        txt = f"{y} 年的车，表显 {dnum(km)} 万公里"
        if annual is not None and annual < 1.5:
            txt += f"，平均一年 {dnum(annual)} 万公里"
        add(10, "mileage", txt, f"年份={c.get('year')}；里程={c.get('mileage')}", f"表显 {dnum(km)} 万公里")

    tr = c.get("transfers_n")
    if tr == 0:
        add(20, "transfers", "一手车，0 次过户", f"过户次数={c.get('transfers')}", "一手车，没过过户")
    elif tr == 1:
        add(20, "transfers", "只过户 1 次，来源清楚", f"过户次数={c.get('transfers')}", "只过户过 1 次")

    cond = c.get("condition") or ""
    rep = right_side_note(c)
    if cond and not mentions(cond, WATER) and not mentions(cond, FIRE):
        if rep:
            add(30, "condition", f"车况写得细：{short(cond, 30)}（不藏问题）", f"车况={cond}", rep)
        elif clear_phrase(cond):
            add(30, "condition", f"{clear_phrase(cond)}（照表里原话）", f"车况={cond}", clear_phrase(cond))

    p, ref = c.get("price_n"), c.get("ref_n")
    if p is not None:
        if ref and p < ref * 0.95:
            add(32, "price", f"报价 {dnum(p)} 万，比表里参考价 {dnum(ref)} 万低 {round((1 - p / ref) * 100)}%",
                f"价格={c.get('price')}；参考价={c.get('refprice')}", f"报价 {dnum(p)} 万")
        else:
            add(65, "price", f"报价 {dnum(p)} 万", f"价格={c.get('price')}", f"报价 {dnum(p)} 万")

    mt = c.get("maintenance") or ""
    if mt and any(w in mt for w in ("4S", "4s", "齐全", "有记录", "定期", "正常")):
        add(40, "maintenance", f"保养记录：{clause(mt, 16)}", f"保养={mt}", "保养记录齐全")

    if c.get("gb_type") == "auto":
        add(50, "gearbox", "自动挡，市区代步好开", f"变速箱={c.get('gearbox')}", "自动挡")
    elif c.get("gb_type") == "manual":
        add(50, "gearbox", "手动挡，结构简单、保养便宜", f"变速箱={c.get('gearbox')}", "手动挡")

    d = c.get("disp_n")
    if d is not None and d <= 1.6:
        add(55, "displacement", f"{dnum(d, 2)}L 小排量，日常油耗压力小", f"排量={c.get('displacement')}",
            f"{dnum(d, 2)}L")
    elif d is not None and d >= 2.0:
        add(55, "displacement", f"{dnum(d, 2)}L 动力够用", f"排量={c.get('displacement')}", f"{dnum(d, 2)}L")

    tires = c.get("tires") or ""
    if tires and any(w in tires for w in ("新", "换", "更换", "20")):
        add(60, "tires", f"轮胎：{short(tires, 22)}", f"轮胎={tires}", "轮胎")

    paint = c.get("paint") or ""
    if paint and any(w in paint for w in ORIG_PAINT):
        add(45, "paint", f"漆面：{short(paint, 18)}", f"漆面={paint}", "漆面原版原漆")

    if c.get("city"):
        add(70, "city", f"车在 {c['city']}，可以约看车", f"城市={c['city']}", f"车在{c['city']}")

    cand.sort(key=lambda x: x["pri"])
    out = cand[:5]
    if len(out) < 5:
        for role in ("maintenance", "tires", "paint", "transfers", "gearbox", "displacement", "city"):
            if len(out) >= 5:
                break
            if not c.get(role):
                out.append({"pri": 99, "text": f"待补：{LABEL[role]}（表里没填，拍之前问清楚，讲的时候别猜）",
                            "ev": "—", "say": f"{LABEL[role]}待补", "pending": True})
    while len(out) < 5:
        out.append({"pri": 99, "text": "待补：配置和保养细节（表里没写）", "ev": "—",
                    "say": "配置待补", "pending": True})
    return out


# ---------- 口播稿 ----------
def build_segments(c, points):
    hd = head_phrase(c)
    gb = gb_phrase(c)
    km = f"{dnum(c['mileage_n'])} 万公里" if c.get("mileage_n") is not None else "里程待补"
    pr = f"{dnum(c['price_n'])} 万" if c.get("price_n") is not None else "价格待补"
    city = c.get("city") or ""
    cond = c.get("condition") or ""
    paint = c.get("paint") or ""
    tires = c.get("tires") or ""
    mt = c.get("maintenance") or ""
    tr = c.get("transfers_n")
    rep = right_side_note(c)
    wflag = mentions(cond, WATER) or mentions(cond, FIRE)

    seg = []

    def add(key, look, say, opt=""):
        seg.append({"key": key, "look": look, "say": say, "opt": opt})

    add("车头", SLOTS[0][2],
        f"这台 {hd}，{gb}，表显 {km}，报价 {pr}，先跟着镜头从车头看起。",
        "灯、缝、漆面，我一个镜头一个镜头过。")

    s2 = "绕到左侧，腰线直不直、门缝匀不匀，你自己看。"
    if tr == 0:
        s2 += "一手车，没过过户。"
    elif tr is not None:
        s2 += f"只过户过 {tr} 次。" if tr == 1 else f"过户 {tr} 次。"
    else:
        s2 += "过户次数待补。"
    if tires:
        s2 += f"轮胎 {tires}。"
    add("左侧", SLOTS[1][2], s2, "轮胎和刹车盘，看里程真不真就看这儿。")

    add("车尾", SLOTS[2][2],
        "车尾看两样：后备箱里备胎槽有没有钣金痕迹，后杠和尾灯的缝对不对得上。",
        f"车况表里写的是「{clause(cond, 18)}」。" if cond else "车况表里没写这块。")

    if wflag:
        s4 = f"先说清楚：车况表里写的是「{clause(cond, 18)}」。镜头怼近拍清楚，能不能接受你自己判断。"
    elif rep:
        s4 = f"右边这块表里写了：{rep}。镜头怼近，色差你自己判断，问题我先说在前面。"
    elif paint:
        s4 = f"右侧漆面，表里写的是「{clause(paint, 14)}」，色差自己看。"
    else:
        s4 = "右侧这块表里没写，拍的时候重点看色差和门缝。"
    add("右侧", SLOTS[3][2], s4, "左右两边同一个角度拍，比色差最准。")

    s5 = f"坐进来，方向盘、挡把、踏板的磨损，和 {km}对不对得上，里程表给个特写。"
    add("内饰", SLOTS[4][2], s5, "挡位挂一遍，顺不顺自己感受。")

    s6 = "打开机舱，看水箱框架螺丝有没有拧动痕迹。"
    if mt and any(w in mt for w in ("4S", "4s", "齐全", "有记录", "定期")):
        s6 += "这台车保养记录齐全，可以对着保养单核。"
    else:
        s6 += f"保养这块，表里写的是「{clause(mt, 12)}」。" if mt else "保养记录待补，拍之前先问清楚。"
    add("机舱", SLOTS[5][2], s6, "机油尺拔出来看油色，冷车拍最准。")

    s7 = f"总结：{hd}，{gb}，{km}，报价 {pr}，" + (f"看车地点在{city}。" if city else "看车地点待补。")
    if wflag:
        s7 += f"车况表里写明的「{clause(cond, 14)}」我不藏。"
    elif rep:
        s7 += f"表里写明的「{rep}」我不藏，能接受再约看车。"
    elif clear_phrase(cond):
        s7 += f"{clear_phrase(cond)}，能接受再约看车。"
    s7 += "想看的评论区留言，车况以实车为准。"
    add("总结", SLOTS[6][2], s7, "表里没写的配置，我不替你编，评论区问。")
    return seg


def layout(segs):
    """按时长排秒数：先按每秒 4.2 字，落在 60–90 秒之外就换语速再算"""
    for rate in (RATE, 4.4, 4.0, 4.6, 3.8, 4.8, 3.6, 5.0):
        total = sum(max(6, round(say_len(s["say"]) / rate)) for s in segs)
        if 60 <= total <= 90:
            break
    else:
        rate = RATE
    t = 0
    for s in segs:
        s["sec"] = max(6, round(say_len(s["say"]) / rate))
        s["start"] = t
        t += s["sec"]
        s["end"] = t
    return t, rate


def split_say(text, n=16):
    """按标点切成字幕行，短的并到一起，一行不超过 n 个字"""
    parts = [p for p in re.split(r"(?<=[，。；！？])", text) if p.strip()]
    out, buf = [], ""
    for p in parts:
        if buf and say_len(buf) + say_len(p) > n:
            out.append(buf)
            buf = p
        else:
            buf += p
    if buf.strip():
        out.append(buf)
    lines = []
    for p in out:
        while say_len(p) > n + 4:
            cut, acc = 0, 0
            for ch in p:
                acc += 0 if re.match(r"[，。；、！？：\s「」（）()·—…]", ch) else 1
                cut += 1
                if acc >= n:
                    break
            lines.append(p[:cut])
            p = p[cut:]
        if p.strip():
            lines.append(p)
    merged = []
    for ln in lines:
        if merged and say_len(ln) < 6 and say_len(merged[-1]) + say_len(ln) <= n + 6:
            merged[-1] += ln
        else:
            merged.append(ln)
    return merged or [text]


def build_subs(segs):
    subs = []
    for s in segs:
        chunks = split_say(s["say"])
        total = sum(max(say_len(c), 1) for c in chunks)
        t = s["start"]
        for c in chunks:
            dur = s["sec"] * max(say_len(c), 1) / total
            subs.append({"t0": t, "t1": t + dur, "text": c, "seg": s["key"]})
            t += dur
    return subs


def build_shots(segs):
    shots, n = [], 0
    for s in segs:
        tpl = [x for x in SHOT_TPL if x[0] == s["key"]]
        left = s["sec"]
        for i, (_, cam, what, w) in enumerate(tpl):
            n += 1
            sec = max(2, round(s["sec"] * w)) if i < len(tpl) - 1 else max(2, left)
            left -= sec
            shots.append({"n": n, "seg": s["key"], "cam": cam, "what": what,
                          "sec": sec, "cum": 0, "say": s["say"] if i == 0 else ""})
    t = 0
    for sh in shots:
        t += sh["sec"]
        sh["cum"] = t
    return shots


def build_titles(c):
    y = str(c["year_n"]) if c.get("year_n") else ""
    nm = speak_name(c)
    model = short(re.split(r"[\s　]+", c.get("model") or nm)[0], 6) or nm
    gb = "自动" if c.get("gb_type") == "auto" else ("手动" if c.get("gb_type") == "manual" else "")
    km = f"{dnum(c['mileage_n'])}万公里" if c.get("mileage_n") is not None else ""
    pr = f"{dnum(c['price_n'])}万" if c.get("price_n") is not None else ""
    city = c.get("city") or ""
    age = c.get("age")

    def join(parts, sep="｜", limit=30):
        s = sep.join(p for p in parts if p)
        s = re.sub(r"([｜,，])\s*[｜,，]+", r"\1", s)
        s = re.sub(r"\s{2,}", " ", s)
        return short(s.strip(), limit)

    return [
        ("抖音", join([y, nm, km, pr, city]), 30, "年份、车型、里程、价格排在最前面，用户划走前就能看到"),
        ("快手", join([city, y, model + gb, km, pr + "可谈"], "，", 30), 30, "口语化，带城市，同城的人一眼知道是不是本地车"),
        ("小红书", join([f"{age} 年只跑 {km}的{model}" if (age and km) else f"{model} {km} 代步车"], "", 20), 20,
         "不报价格，讲一个记忆点：年份加里程，适合图文笔记标题"),
        ("视频号", join([city, y, nm, gb, "实拍"], "｜", 25), 25, "稳一点，主打本地实拍，转发给熟人看不容易反感"),
        ("闲鱼/懂车帝", join([f"【{city}】" if city else "", f"{y}款" if y else "", nm, gb, km, f"报价{pr}" if pr else ""],
                            " ", 40), 40, "信息给全，方便被搜索到：城市、年款、车型、里程、报价都写进去"),
    ]


# ---------- Word ----------
class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.2)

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


def report_docx(out, c, points, segs, subs, shots, tits, issues, meta):
    d = Doc()
    d.p("绕车口播稿", 20, "黑体", True, center=True, after=2)
    d.p(f"{headline(c)}　｜　口播约 {meta['sec']} 秒（7 段）　｜　车况来源：{meta['src']}", 9.5,
        color=(110, 110, 110), center=True, after=10)

    d.h("一、这台车")
    rows = [[LABEL[k], (c.get(k) or "待补")] for k in ORDER if k != "refprice"]
    rows.insert(ORDER.index("price") + 1, [LABEL["refprice"], c.get("refprice") or "待补"])
    d.table(["项目", "内容"], rows, [3.4, 13.0])
    d.hint("这一页全部照抄车况表，表里空着的写「待补」；口播里也只讲这些。")

    d.h("二、五个卖点")
    d.table(["#", "卖点", "依据（表里哪一格）", "口播里怎么说"],
            [[str(i + 1), p["text"], p["ev"], p["say"]] for i, p in enumerate(points)],
            [1.0, 6.4, 5.4, 3.6])
    d.hint("标「待补」的是表里没有的信息：拍之前问清楚，问不到就别在镜头前讲。")

    d.h("三、口播稿（按拍摄顺序）")
    for s in segs:
        d.p(f"{ts(s['start'])}–{ts(s['end'])}　{s['key']}", 11, "黑体", True, before=6, after=2)
        d.p("看什么：" + s["look"])
        d.p("说什么：" + s["say"])
        d.hint(f"本段约 {s['sec']} 秒（{say_len(s['say'])} 字）")
    d.hint(f"全片 {meta['sec']} 秒，按每秒 {meta['rate']} 字估的；语速快慢自己调，一句话别断在中间。")

    d.h("四、字幕分段")
    d.table(["#", "时间", "字幕", "镜位"],
            [[str(i + 1), f"{ts(x['t0'])}–{ts(x['t1'])}", x["text"], x["seg"]] for i, x in enumerate(subs)],
            [1.0, 2.8, 10.6, 2.0], 9)

    d.h("五、平台标题")
    d.table(["平台", "标题", "字数", "为什么这么写"],
            [[p, t, f"{len(t)}/{n}", why] for p, t, n, why in tits], [2.6, 8.4, 1.6, 3.8], 9)

    d.h("六、拍之前先核实")
    if issues:
        for i in issues:
            d.p(f"{i['level']} {i['title']}", 11, "黑体", True, before=4, after=1)
            d.p("　" + i["fix"], 10)
    else:
        d.p("车况表里没查出前后矛盾：年份和里程、漆面和车况、价格和参考价都对得上。"
            "出门拍之前还是对着实车核一遍里程表和保养单。")

    d.h("七、待补和规矩")
    pend = [p["text"] for p in points if p["pending"]]
    for k in ORDER:
        if not c.get(k) and not any(LABEL[k] in x for x in pend):
            pend.append(f"{LABEL[k]}：待补")
    for x in dict.fromkeys(pend):
        d.p("· " + x)
    if not pend:
        d.p("· 表里的必填项都齐了。")
    d.p()
    d.hint(RULES)
    d.save(out)


# ---------- Excel ----------
def report_xlsx(out, c, points, segs, subs, shots, tits, issues, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="DCE6F1")

    def sheet(ws, head, rows, widths, wrap_from=3):
        for j, h in enumerate(head, 1):
            cell = ws.cell(1, j, h)
            cell.font = Font(bold=True)
            cell.fill = head_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for i, r in enumerate(rows, 2):
            for j, v in enumerate(r, 1):
                cell = ws.cell(i, j, v)
                cell.alignment = Alignment(vertical="top", wrap_text=(j >= wrap_from))
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A2"

    ws = wb.active
    ws.title = "镜头表"
    sheet(ws, ["镜号", "段落", "机位", "拍什么", "时长(秒)", "累计(秒)", "口播要点"],
          [[s["n"], s["seg"], s["cam"], s["what"], s["sec"], s["cum"], s["say"]] for s in shots],
          [6, 8, 26, 40, 9, 9, 46], 3)
    ws.cell(len(shots) + 2, 1, "合计").font = Font(bold=True)
    ws.cell(len(shots) + 2, 5, sum(s["sec"] for s in shots)).font = Font(bold=True)

    ws = wb.create_sheet("字幕分段")
    sheet(ws, ["序号", "起", "止", "字幕", "镜位"],
          [[i + 1, ts(x["t0"]), ts(x["t1"]), x["text"], x["seg"]] for i, x in enumerate(subs)],
          [6, 8, 8, 44, 8], 4)

    ws = wb.create_sheet("卖点与依据")
    sheet(ws, ["#", "卖点", "依据（表里哪一格）", "口播里怎么说", "状态"],
          [[i + 1, p["text"], p["ev"], p["say"], "待补" if p["pending"] else "可用"]
           for i, p in enumerate(points)], [5, 52, 34, 22, 8], 2)

    ws = wb.create_sheet("车况核对")
    rows = [[i["level"], i["title"], i["fix"]] for i in issues]
    if not rows:
        rows = [["✔", "没查出前后矛盾", "年份和里程、漆面和车况、价格和参考价都对得上"]]
    sheet(ws, ["级别", "问题", "怎么改"], rows, [6, 44, 60], 2)

    ws = wb.create_sheet("车况原表")
    sheet(ws, ["字段", "表里写的", "认出来的值"],
          [[LABEL[k], c.get(k) or "待补",
            {"year": f"{c['year_n']}" if c.get("year_n") else "认不出",
             "mileage": f"{dnum(c['mileage_n'])} 万公里" if c.get("mileage_n") is not None else "认不出",
             "price": f"{dnum(c['price_n'])} 万元" if c.get("price_n") is not None else "认不出",
             "refprice": f"{dnum(c['ref_n'])} 万元" if c.get("ref_n") is not None else "认不出",
             "transfers": f"{c['transfers_n']} 次" if c.get("transfers_n") is not None else "认不出",
             "displacement": f"{dnum(c['disp_n'], 2)}L" if c.get("disp_n") is not None else "认不出",
             }.get(k, "—")] for k in ORDER],
          [14, 56, 20], 2)

    ws = wb.create_sheet("平台标题")
    sheet(ws, ["平台", "标题", "字数", "上限", "为什么这么写"],
          [[p, t, len(t), n, why] for p, t, n, why in tits], [14, 52, 8, 8, 50], 2)

    wb.save(str(out))


# ---------- 命令 ----------
def pick_car(a):
    f = hk.need_file(a.file)
    cars, sname, where, _ = read_cars(f, getattr(a, "sheet", None))
    return f, cars, sname, where


def cmd_script(a):
    f, cars, sname, where = pick_car(a)
    if a.row > len(cars):
        raise hk.UserError(f"表里只有 {len(cars)} 台车，没有第 {a.row} 台")
    raw = cars[a.row - 1]
    c = parse_car(raw)
    if not c.get("brand") and not c.get("model"):
        raise hk.UserError("没认出品牌也没认出车型：口播开头要先报车名，把「品牌」「车型」两列补上再跑")
    old = c.get("price_n")
    if a.price is not None:
        p = price_of(a.price)
        if p is None:
            raise hk.UserError(f"--price 认不出：{a.price}；写数字，单位万元，比如 --price 8.8")
        c["price_n"] = p
    peers = [parse_car(x) for i, x in enumerate(cars) if i != a.row - 1]
    issues = find_issues(c, peers)
    points = sell_points(c, issues)
    segs = build_segments(c, points)
    total, rate = layout(segs)
    subs = build_subs(segs)
    shots = build_shots(segs)
    tits = build_titles(c)

    print(f"读到：{f.name}（sheet：{sname}，{where}，{len(cars)} 台车）")
    if len(cars) > 1:
        print(f"这次用第 {a.row} 台：{headline(c)}；换一台加 --row 2")
    print(f"这台车：{headline(c)}")
    if a.price is not None and old is not None and abs(old - c["price_n"]) > 1e-9:
        print(f"报价按命令行改成 {dnum(c['price_n'])} 万（表里写的是 {dnum(old)} 万）")
    print()

    print("== 五个卖点 ==")
    for i, p in enumerate(points, 1):
        print(f"{i}. {p['text']}" + ("" if p["pending"] else f"　〔{p['ev']}〕"))
    print()

    print(f"== 口播稿：约 {total} 秒，按每秒 {rate} 字 ==")
    for s in segs:
        print(f"{ts(s['start'])}–{ts(s['end'])} {s['key']}（{s['sec']} 秒）")
        print(f"   看什么：{s['look']}")
        print(f"   说什么：{s['say']}")
    print()

    print(f"== 镜头 {len(shots)} 个，字幕 {len(subs)} 条 ==")
    print_table(["镜号", "段落", "时长", "机位", "拍什么"],
                [[str(s["n"]), s["seg"], f"{s['sec']}s", s["cam"], s["what"]] for s in shots])
    print()

    print("== 平台标题 ==")
    for plat, t, n, _ in tits:
        print(f"{plat}：{t}（{len(t)}/{n} 字）")
    print()

    bad = [i for i in issues if i["level"] == "✘"]
    print(f"== 拍之前先核实：✘ {len(bad)} 条、⚠ {len(issues) - len(bad)} 条 ==")
    for i in issues:
        print(f"{i['level']} {i['title']}")
    if issues:
        print("   详细怎么改见《绕车口播稿.docx》第六部分；没核实的卖点别在镜头前讲。")
    print()

    meta = {"sec": total, "rate": rate, "src": f"{f.name}（sheet：{sname}）"}
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    docx_out = hk.new_path(outdir / "绕车口播稿.docx")
    xlsx_out = hk.new_path(outdir / "镜头表.xlsx")
    report_docx(docx_out, c, points, segs, subs, shots, tits, issues, meta)
    report_xlsx(xlsx_out, c, points, segs, subs, shots, tits, issues, meta)

    print("已出：")
    print(f"  {docx_out}")
    print(f"  {xlsx_out}")
    print("\n下一步：口播稿照着念，镜头表打印一份带在身上；要成片、配音、车源主图，见 SKILL.md「转到别的技能」。")
    print("\n" + RULES)
    return 0


def cmd_check(a):
    f, cars, sname, where = pick_car(a)
    print(f"检查：{f.name}（sheet：{sname}，{where}，{len(cars)} 台车）")
    allbad = 0
    for idx, raw in enumerate(cars):
        c = parse_car(raw)
        issues = find_issues(c)
        tag = f"第 {idx + 1} 台（{c.get('name') or '车名认不出'}）" if len(cars) > 1 else ""
        if tag:
            print(f"\n— {tag} —")
        else:
            keys = "　".join(f"{LABEL[k]}={c.get(k)}" for k in ("brand", "model", "year", "mileage", "price") if c.get(k))
            print("认出的列：" + (keys or "一列都没认出来"))
            print()
        for i in issues:
            print(f"{i['level']} {i['title']}")
            print(f"   怎么补：{i['fix']}\n")
        allbad += sum(1 for i in issues if i["level"] == "✘")
        if not issues:
            print("✔ 这一台没查出问题，可以出稿。")
    total = sum(len(find_issues(parse_car(x))) for x in cars)
    print(f"共 {total} 条：✘ {allbad} 条必须先改，其余留意。改完再跑：script {f.name}")
    return 0


SAMPLE = ["大众", "朗逸 2018款 1.5L 自动舒适版", 2018, "2.2万公里", "自动", "1.5L", 1,
          "无重大事故、无泡水、无火烧；右前翼子板有钣金修复", "全车原版原漆",
          "2024 年换过四条", "4S 店保养记录齐全，最近一次 2025-03", "5.4万", "7.2万", "杭州",
          "示例数据，数字是编的，只用来试命令"]
SAMPLE_HEAD = ["品牌", "车型", "年份", "里程", "变速箱", "排量", "过户次数", "车况",
               "漆面", "轮胎", "保养", "价格", "参考价", "城市", "备注"]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "车况示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "车源"
    ws["A1"] = "示例车源表（一台车一行；数字是编的，只用来试 check / script）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(SAMPLE_HEAD, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for j, v in enumerate(SAMPLE, 1):
        ws.cell(3, j, v).alignment = Alignment(vertical="top", wrap_text=True)
    for j, w in enumerate([8, 26, 8, 12, 10, 8, 10, 44, 16, 18, 30, 10, 10, 8, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(out))
    print(f"已存：{out}")
    print("这份示例里故意留了 3 个问题，用来试 check 能不能找出来：")
    print("  · 漆面写「全车原版原漆」，车况里却有「右前翼子板钣金修复」（✘ 前后矛盾）")
    print("  · 2018 年的车只跑 2.2 万公里，一年不到 0.3 万公里（⚠ 先排除调表）")
    print("  · 报价 5.4 万比参考价 7.2 万低 25%（⚠ 得说清为什么便宜）")
    print("\n接着跑：check 车况示例.xlsx　和　script 车况示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读车况表、能写镜头表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写口播稿")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传车况表、不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="rc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("script", help="读车况表，出绕车口播稿和镜头表")
    c.add_argument("file")
    c.add_argument("--price", help="表里没写价格时直接给报价，单位万元，如 --price 8.8")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--sheet", help="Excel 里有多张表时指定哪一张")
    c.add_argument("--row", type=int, default=1, help="表里有多台车时出第几台（默认第 1 台）")
    c = s.add_parser("check", help="核对：必填缺项、数字认不出、描述和字段矛盾")
    c.add_argument("file")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="造一份示例车况表 车况示例.xlsx")
    c.add_argument("--out")
    return hk.run(p, {"script": cmd_script, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
