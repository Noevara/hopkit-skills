"""一周饮食计划：按 Mifflin-St Jeor 算基础代谢，乘活动系数、按目标调整，得到每日热量；
把早中晚加餐排满 7 天，出《一周食谱.xlsx》《采购清单.xlsx》《饮食提醒.ics》。
全部本机算，不联网、不调模型、不上传数据，也不读你没指定的目录。"""
from __future__ import annotations

import argparse
import csv
import hashlib
import io
import math
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

import hk_route as hk

# ---------- 口径 ----------

ACT = {"久坐": 1.2, "轻度": 1.375, "中等": 1.55, "高强度": 1.725}
ACT_ALIAS = {
    "久坐": ("久坐", "很少", "基本不动", "不运动", "几乎不", "办公室", "卧床", "低活动", "1.2"),
    "轻度": ("轻度", "轻量", "偶尔", "每周1-3", "每周一两次", "少量", "1.375"),
    "中等": ("中等", "中度", "适量", "每周3-5", "每周三四", "经常运动", "1.55"),
    "高强度": ("高强", "较大", "大量", "每周6", "每天运动", "运动员", "体力劳动", "1.725"),
}
GOAL_ADJ = {"减脂": -400, "保持": 0, "增肌": 300}
GOAL_ALIAS = {
    "减脂": ("减脂", "减重", "减肥", "瘦身", "掉秤", "控制体重", "降脂"),
    "保持": ("保持", "维持", "不变", "维稳", "保持体重"),
    "增肌": ("增肌", "增重", "长肌肉", "加肌", "变壮", "练肌肉"),
}
AVOID_TAGS = {
    "素食": {"肉", "禽", "鱼", "虾", "贝"},
    "不吃牛": {"牛"},
    "不吃海鲜": {"鱼", "虾", "贝", "海鲜"},
    "乳糖不耐": {"乳"},
    "坚果过敏": {"坚果"},
}
AVOID_ALIAS = {
    "素食": ("素食", "吃素", "全素", "蛋奶素", "素"),
    "不吃牛": ("不吃牛", "牛肉不吃", "忌牛", "牛"),
    "不吃海鲜": ("海鲜", "不吃鱼", "不吃虾", "不吃蟹", "鱼虾", "蟹", "贝类", "蚝", "蛤"),
    "乳糖不耐": ("乳糖", "牛奶不耐", "奶不耐", "不喝奶", "乳制品不耐"),
    "坚果过敏": ("坚果", "花生过敏", "过敏坚果"),
}
AVOID_HINT = "素食、不吃牛、不吃海鲜、乳糖不耐、坚果过敏"

PROT_RANGE = (1.6, 2.0)
PROT_DEFAULT = 1.8
FAT_PCT = 0.25
SLOTS = ["早餐", "午餐", "晚餐", "加餐"]
KSHARE = {"早餐": 0.25, "午餐": 0.35, "晚餐": 0.30, "加餐": 0.10}
PSHARE = {"早餐": 0.25, "午餐": 0.35, "晚餐": 0.30, "加餐": 0.10}
MEAL_TIME = {"早餐": (7, 30), "午餐": (12, 0), "晚餐": (18, 30)}
WEEK = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
TZID = "Asia/Shanghai"
UID_DOMAIN = "hopkit.local"

# 身高体重年龄的合理区间（check 用）
H_LO, H_HI = 100, 250
W_LO, W_HI = 25, 250
A_LO, A_HI = 10, 100

# ---------- 食物库（每 100 g 的数值） ----------
# (名称, 品类, 热量, 蛋白, 脂肪, 碳水, 常见份量 g, 标签, 采购单位, 采购份量 g)

_RAW = [
    ("米饭(熟)", "主食", 116, 2.6, 0.3, 25.9, 150, "", "g", 50),
    ("糙米饭(熟)", "主食", 112, 2.6, 0.9, 23.0, 150, "", "g", 50),
    ("馒头", "主食", 223, 7.0, 1.1, 47.0, 100, "", "g", 50),
    ("全麦面包", "主食", 246, 9.0, 3.5, 44.0, 35, "", "g", 35),
    ("燕麦片(干)", "主食", 367, 13.0, 7.0, 61.0, 40, "", "g", 50),
    ("玉米(鲜)", "主食", 112, 4.0, 1.2, 22.8, 150, "", "根", 150),
    ("红薯", "主食", 90, 1.1, 0.2, 20.7, 150, "", "g", 100),
    ("土豆", "主食", 77, 2.0, 0.1, 17.2, 150, "", "g", 100),
    ("荞麦面(熟)", "主食", 102, 4.0, 0.5, 20.0, 200, "", "g", 50),
    ("小米粥", "主食", 46, 1.4, 0.7, 8.4, 250, "", "g", 50),
    ("意大利面(熟)", "主食", 131, 5.0, 1.0, 25.0, 180, "", "g", 50),
    ("山药", "主食", 57, 1.9, 0.2, 12.4, 100, "", "g", 100),

    ("鸡胸肉", "肉蛋奶", 133, 24.6, 2.5, 0.6, 100, "肉,禽", "g", 50),
    ("鸡腿肉(去皮)", "肉蛋奶", 146, 20.0, 7.2, 0.0, 100, "肉,禽", "g", 50),
    ("猪里脊", "肉蛋奶", 155, 20.2, 7.9, 0.7, 100, "肉,禽", "g", 50),
    ("牛里脊", "肉蛋奶", 107, 22.2, 0.9, 2.4, 100, "肉,牛", "g", 50),
    ("牛肉馅(瘦)", "肉蛋奶", 190, 19.0, 12.0, 0.0, 100, "肉,牛", "g", 50),
    ("鸡蛋", "肉蛋奶", 144, 13.3, 8.8, 2.8, 50, "蛋", "个", 50),
    ("鸭蛋", "肉蛋奶", 180, 12.6, 13.0, 3.1, 60, "蛋", "个", 60),
    ("三文鱼", "肉蛋奶", 208, 20.4, 13.4, 0.0, 100, "鱼,海鲜", "g", 50),
    ("虾仁", "肉蛋奶", 99, 20.6, 1.0, 0.9, 80, "虾,海鲜", "g", 50),
    ("鳕鱼", "肉蛋奶", 88, 20.4, 0.5, 0.0, 100, "鱼,海鲜", "g", 50),
    ("牛奶", "肉蛋奶", 61, 3.0, 3.3, 4.8, 250, "乳", "盒", 250),
    ("无糖酸奶", "肉蛋奶", 72, 3.5, 3.0, 6.0, 150, "乳", "杯", 150),
    ("希腊酸奶", "肉蛋奶", 97, 9.0, 5.0, 3.6, 150, "乳", "杯", 150),
    ("低脂奶酪", "肉蛋奶", 240, 28.0, 12.0, 3.0, 30, "乳", "片", 30),

    ("北豆腐", "豆制品", 116, 12.2, 4.8, 4.2, 150, "大豆", "g", 50),
    ("南豆腐", "豆制品", 87, 6.2, 3.7, 4.8, 150, "大豆", "g", 50),
    ("豆腐干", "豆制品", 140, 16.2, 3.6, 11.5, 80, "大豆", "g", 50),
    ("豆浆(无糖)", "豆制品", 31, 3.0, 1.6, 1.2, 250, "大豆", "杯", 250),
    ("鹰嘴豆(熟)", "豆制品", 164, 8.9, 2.6, 27.4, 80, "豆类", "g", 50),
    ("毛豆(熟)", "豆制品", 131, 13.1, 5.0, 10.5, 100, "大豆", "g", 50),
    ("腐竹(干)", "豆制品", 459, 44.6, 21.7, 22.3, 30, "大豆", "g", 30),

    ("西兰花", "蔬菜", 36, 4.1, 0.6, 4.3, 150, "", "g", 100),
    ("菠菜", "蔬菜", 28, 2.6, 0.3, 4.5, 150, "", "g", 100),
    ("生菜", "蔬菜", 16, 1.3, 0.3, 2.0, 100, "", "g", 100),
    ("油麦菜", "蔬菜", 15, 1.4, 0.4, 2.1, 150, "", "g", 100),
    ("番茄", "蔬菜", 20, 0.9, 0.2, 4.0, 150, "", "g", 100),
    ("黄瓜", "蔬菜", 16, 0.8, 0.2, 2.9, 150, "", "g", 100),
    ("胡萝卜", "蔬菜", 39, 1.0, 0.2, 8.8, 100, "", "g", 100),
    ("青椒", "蔬菜", 22, 1.0, 0.2, 5.4, 100, "", "g", 100),
    ("洋葱", "蔬菜", 40, 1.1, 0.2, 9.0, 80, "", "g", 100),
    ("香菇", "蔬菜", 26, 2.2, 0.3, 5.2, 100, "", "g", 100),
    ("茄子", "蔬菜", 23, 1.1, 0.2, 5.4, 150, "", "g", 100),
    ("大白菜", "蔬菜", 17, 1.5, 0.1, 3.2, 150, "", "g", 100),
    ("芹菜", "蔬菜", 22, 1.2, 0.2, 4.5, 120, "", "g", 100),
    ("南瓜", "蔬菜", 23, 0.7, 0.1, 5.3, 150, "", "g", 100),

    ("苹果", "水果", 53, 0.2, 0.2, 13.5, 200, "", "个", 200),
    ("香蕉", "水果", 93, 1.4, 0.2, 22.0, 120, "", "根", 120),
    ("橙子", "水果", 48, 0.8, 0.2, 11.1, 200, "", "个", 200),
    ("蓝莓", "水果", 57, 0.7, 0.3, 14.5, 100, "", "g", 100),
    ("猕猴桃", "水果", 56, 0.8, 0.6, 14.5, 100, "", "个", 100),
    ("葡萄", "水果", 44, 0.4, 0.3, 10.3, 150, "", "g", 100),
    ("西瓜", "水果", 31, 0.5, 0.2, 7.9, 300, "", "g", 200),
    ("梨", "水果", 51, 0.4, 0.2, 13.1, 200, "", "个", 200),

    ("核桃仁", "坚果", 646, 14.9, 58.8, 19.1, 20, "坚果", "g", 20),
    ("杏仁", "坚果", 578, 21.2, 49.9, 21.6, 20, "坚果", "g", 20),
    ("腰果", "坚果", 559, 17.3, 36.7, 41.6, 20, "坚果", "g", 20),
    ("花生", "坚果", 574, 24.8, 44.3, 21.7, 20, "坚果", "g", 20),
    ("亚麻籽", "坚果", 534, 18.3, 42.2, 28.9, 10, "坚果", "g", 10),
    ("黑芝麻", "坚果", 559, 19.1, 46.1, 24.0, 10, "籽", "g", 10),

    ("橄榄油", "调味", 899, 0.0, 99.9, 0.0, 10, "", "g", 10),
    ("香油", "调味", 898, 0.0, 99.7, 0.0, 5, "", "g", 10),
    ("芝麻酱", "调味", 618, 19.2, 52.7, 22.7, 10, "籽", "g", 10),
    ("蜂蜜", "调味", 321, 0.4, 1.9, 75.6, 10, "", "g", 10),
    ("白糖", "调味", 400, 0.0, 0.0, 99.9, 5, "", "g", 10),
    ("花生酱", "调味", 600, 25.0, 50.0, 20.0, 15, "坚果", "g", 10),
    ("沙拉酱", "调味", 700, 1.0, 75.0, 5.0, 15, "蛋", "g", 10),
]

FOOD = {}
for _n, _cat, _k, _pr, _fa, _cb, _serv, _tg, _bu, _bp in _RAW:
    FOOD[_n] = {"n": _n, "cat": _cat, "unit": "100g", "k": _k, "pr": _pr, "fa": _fa, "cb": _cb,
                "serv": _serv, "tags": set(x for x in _tg.split(",") if x), "bu": _bu, "bp": _bp}

CATS = ["主食", "肉蛋奶", "豆制品", "蔬菜", "水果", "坚果", "调味"]

BFAST_STAPLE = ["燕麦片(干)", "全麦面包", "小米粥", "玉米(鲜)", "红薯", "馒头", "山药"]
MAIN_STAPLE = ["米饭(熟)", "糙米饭(熟)", "荞麦面(熟)", "意大利面(熟)", "红薯", "玉米(鲜)", "土豆", "馒头"]
BFAST_EGG = ["鸡蛋", "鸭蛋"]
BFAST_DAIRY = ["牛奶", "无糖酸奶", "豆浆(无糖)", "希腊酸奶", "豆腐干"]
MAIN_PROT = ["鸡胸肉", "鸡腿肉(去皮)", "猪里脊", "牛里脊", "牛肉馅(瘦)", "三文鱼", "虾仁", "鳕鱼",
             "北豆腐", "豆腐干", "腐竹(干)", "毛豆(熟)", "鹰嘴豆(熟)", "鸡蛋"]
SNACK_PROT = ["无糖酸奶", "希腊酸奶", "豆浆(无糖)", "牛奶", "低脂奶酪", "鸡蛋"]
TOPUP = ["低脂奶酪", "豆腐干", "希腊酸奶", "鸡蛋", "无糖酸奶", "牛奶", "豆浆(无糖)"]
VEG = ["西兰花", "菠菜", "生菜", "油麦菜", "番茄", "黄瓜", "胡萝卜", "青椒",
       "洋葱", "香菇", "茄子", "大白菜", "芹菜", "南瓜"]
FRUIT = ["苹果", "香蕉", "橙子", "蓝莓", "猕猴桃", "葡萄", "西瓜", "梨"]
NUTS = ["核桃仁", "杏仁", "腰果", "花生", "亚麻籽", "黑芝麻"]


# ---------- 小工具 ----------

def clamp(x, lo, hi):
    return max(lo, min(hi, x))


def r5(x, lo=5):
    """四舍五入到 5 g，且不小于 lo。"""
    try:
        x = float(x)
    except (TypeError, ValueError):
        return lo
    if x <= lo:
        return lo
    return int(round(x / 5.0)) * 5


def fmt(x, nd=0):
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


def hifac(f):
    """每种食材最多能给到几倍常见份量。牛奶这类稀的不能靠它撑蛋白。"""
    if "乳" in f["tags"]:
        return 1.2
    if "蛋" in f["tags"]:
        return 3.0
    if f["cat"] == "坚果":
        return 1.5
    if f["cat"] == "调味":
        return 1.0
    return 2.5


def ik(items):
    return sum(i["f"]["k"] * i["g"] / 100 for i in items)


def im(items, key):
    return sum(i["f"][key] * i["g"] / 100 for i in items)


def norm(s):
    return re.sub(r"[\s()（）\[\]【】*:：/、,，.。\-_]", "", str(s or "")).lower()


def num_of(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    m = re.search(r"-?\d+(?:\.\d+)?", str(v or "").replace("，", ","))
    return float(m.group()) if m else None


# ---------- 读表 ----------

FIELDS = [
    ("name", "姓名", ("姓名", "名字", "称呼", "成员", "家庭成员", "谁")),
    ("gender", "性别", ("性别", "男女性别")),
    ("age", "年龄", ("年龄", "岁数", "年纪")),
    ("height", "身高", ("身高", "身长")),
    ("weight", "体重", ("体重", "重量")),
    ("activity", "活动量", ("活动量", "活动水平", "运动量", "活动强度", "运动强度", "日常活动", "运动")),
    ("goal", "目标", ("目标", "饮食目标", "目的", "想达到", "诉求")),
    ("avoid", "忌口", ("忌口", "过敏", "过敏原", "不吃", "禁忌", "饮食禁忌", "忌", "不能吃")),
]
ALIAS = {k: names for k, _, names in FIELDS}
LABEL = {k: label for k, label, _ in FIELDS}
HEAD_HINT = {"name": "写一个人名或称呼，比如「张伟」「妈妈」",
             "gender": "写 男 或 女",
             "age": "写周岁数字，比如 32",
             "height": "写厘米，比如 178；写 1.78 会自动换成 178",
             "weight": "写公斤，比如 72；单位是斤的请除以 2",
             "activity": "写 久坐 / 轻度 / 中等 / 高强度",
             "goal": "写 减脂 / 保持 / 增肌",
             "avoid": "没有就留空；有就写 " + AVOID_HINT}


def read_rows(path: Path):
    if path.suffix.lower() == ".csv":
        return [r for r in csv.reader(io.StringIO(hk.read_text(path)))]
    from openpyxl import load_workbook
    wb = load_workbook(filename=str(path), data_only=True, read_only=True)
    ws = wb[wb.sheetnames[0]]
    rows = []
    for row in ws.iter_rows(values_only=True):
        rows.append(["" if v is None else v for v in row])
    wb.close()
    return rows


def find_header(rows):
    best, best_score = None, 0
    for i, row in enumerate(rows[:12]):
        cols = {}
        for j, cell in enumerate(row):
            t = norm(cell)
            if not t:
                continue
            for key, names in ALIAS.items():
                if key in cols:
                    continue
                if any(t == norm(a) or t.startswith(norm(a)) for a in names):
                    cols[key] = j
                    break
        sc = len(cols) + (3 if "name" in cols else 0) + (2 if "gender" in cols else 0)
        if sc > best_score:
            best, best_score = (i, cols), sc
    if not best or best_score < 3:
        raise hk.UserError("表头认不出来：第一行要写 姓名、性别、年龄、身高、体重、活动量、目标、忌口，"
                           "也可以直接跑 sample 生成一份照着填")
    return best


def parse_avoid(raw):
    t = str(raw or "").strip()
    if not t or norm(t) in ("无", "没有", "none", "na", "0"):
        return [], []
    hit, unknown = [], []
    for part in [x for x in re.split(r"[、,，;；/和及\s]+", t) if x.strip()]:
        np_ = norm(part)
        got = [k for k, names in AVOID_ALIAS.items() if any(norm(a) in np_ for a in names)]
        if got:
            for k in got:
                if k not in hit:
                    hit.append(k)
        else:
            unknown.append(part.strip())
    return hit, unknown


def load_people(path: Path):
    rows = read_rows(path)
    hi, cols = find_header(rows)
    people = []
    for i, row in enumerate(rows[hi + 1:], start=hi + 2):
        def cell(k):
            j = cols.get(k)
            return row[j] if j is not None and j < len(row) else ""

        if not any(str(v).strip() for v in row):
            continue
        name = str(cell("name")).strip()
        if not name and not any(str(cell(k)).strip() for k in ("gender", "age", "height", "weight")):
            continue
        p = {"row": i, "name": name or f"第 {i} 行", "raw": {k: cell(k) for k in LABEL}}
        people.append(p)
    if not people:
        raise hk.UserError("表里没有数据行：第 1 行写表头（姓名、性别、年龄、身高、体重、活动量、目标、忌口），"
                           "从第 2 行开始一人一行")
    return people


# ---------- 解析 + 校验 ----------

def parse_person(p):
    """把一行的原始值变成数字和口径，问题都记在 p['err'] / p['warn'] 里。"""
    raw = p["raw"]
    p["err"], p["warn"] = [], []

    def err(s):
        p["err"].append(s)

    def warn(s):
        p["warn"].append(s)

    # 姓名
    if not str(raw.get("name") or "").strip():
        err("姓名没填：写一个称呼就行，比如「张伟」「妈妈」")

    # 性别
    g = norm(raw.get("gender"))
    if not g:
        err("性别没填：写 男 或 女")
        p["gender"] = None
    elif g in ("男", "男性", "m", "male", "先生", "爸", "爸爸", "老公", "儿子"):
        p["gender"] = "男"
    elif g in ("女", "女性", "f", "female", "女士", "妈", "妈妈", "老婆", "女儿"):
        p["gender"] = "女"
    else:
        err(f"性别「{raw.get('gender')}」认不出：写 男 或 女")
        p["gender"] = None

    # 年龄
    age = num_of(raw.get("age"))
    p["age"] = age
    if age is None:
        err(f"年龄没填：{HEAD_HINT['age']}")
    elif not (A_LO <= age <= A_HI):
        err(f"年龄 {fmt(age)} 不合常理（应在 {A_LO}–{A_HI} 岁之间）："
            f"10 岁以下、100 岁以上的饮食要医生或营养师排，本技能不排")

    # 身高
    h = num_of(raw.get("height"))
    p["height"] = h
    if h is None:
        err(f"身高没填：{HEAD_HINT['height']}")
    else:
        if 1.0 <= h <= 2.5:
            warn(f"身高按 {fmt(h*100)} cm 算（你填的是米）")
            h = h * 100
            p["height"] = h
        if not (H_LO <= h <= H_HI):
            err(f"身高 {fmt(h)} cm 不合常理（应在 {H_LO}–{H_HI} cm 之间）：确认单位是厘米，"
                f"而不是米或英寸（178 英寸就写反了）")

    # 体重
    w = num_of(raw.get("weight"))
    p["weight"] = w
    if w is None:
        err(f"体重没填：{HEAD_HINT['weight']}")
    elif not (W_LO <= w <= W_HI):
        err(f"体重 {fmt(w)} kg 不合常理（应在 {W_LO}–{W_HI} kg 之间）：确认单位是公斤，"
            f"写的是斤要除以 2（140 斤 = 70 kg）")

    # 活动量
    a_raw = str(raw.get("activity") or "").strip()
    p["activity"] = None
    if not a_raw:
        err(f"活动量没填：{HEAD_HINT['activity']}")
    else:
        ta = norm(a_raw)
        for key, names in ACT_ALIAS.items():
            if any(norm(n) in ta for n in names):
                p["activity"] = key
                break
        if not p["activity"]:
            err(f"活动量「{a_raw}」认不出（没有对应系数）：写 久坐 / 轻度 / 中等 / 高强度，"
                f"依次是 x1.2 / x1.375 / x1.55 / x1.725")

    # 目标
    g_raw = str(raw.get("goal") or "").strip()
    p["goal"] = None
    if not g_raw:
        err(f"目标没填：{HEAD_HINT['goal']}")
    else:
        tg = norm(g_raw)
        for key, names in GOAL_ALIAS.items():
            if any(norm(n) in tg for n in names):
                p["goal"] = key
                break
        if not p["goal"]:
            err(f"目标「{g_raw}」认不出：写 减脂 / 保持 / 增肌（减脂 -400 kcal、保持不动、增肌 +300 kcal）")

    # 忌口
    avoid, unknown = parse_avoid(raw.get("avoid"))
    p["avoid"] = avoid
    for u in unknown:
        warn(f"忌口「{u}」没认出来，没做排除：能认的是 {AVOID_HINT}；换成这些词再跑一次")

    # 算
    if (p["gender"] and h and w and age
            and H_LO <= h <= H_HI and W_LO <= w <= W_HI and A_LO <= age <= A_HI):
        bmr = 10 * w + 6.25 * h - 5 * age + (5 if p["gender"] == "男" else -161)
        p["bmr"] = bmr
        if p["activity"]:
            p["tdee"] = bmr * ACT[p["activity"]]
            if p["goal"]:
                t = p["tdee"] + GOAL_ADJ[p["goal"]]
                p["target"] = t
                p["hi"] = max(380, int(t * 0.16))    # 单餐主食上限：热量越高，一份越大
                floor = bmr * 1.1
                if t < floor:
                    err(f"目标热量 {fmt(t)} kcal 低于基础代谢的 1.1 倍（{fmt(floor)} kcal）：这么吃掉的先是肌肉，"
                        f"代谢还会变慢。三个改法：① 活动量改成「中等」或「高强度」，热量自然上去；"
                        f"② 目标改成「保持」，缺口交给运动；③ 减脂缺口从 400 收到 200–300 kcal（活动量先调对）")
                else:
                    p["safe"] = True

    if p.get("bmr") and p.get("target") and p.get("safe"):
        w = p["weight"]
        pr_g = PROT_DEFAULT * w
        lowered = False
        if pr_g * 4 > p["target"] * 0.30:      # 蛋白占比过高时降到 1.6 g/kg
            pr_g = PROT_RANGE[0] * w
            lowered = True
        fat_g = p["target"] * FAT_PCT / 9
        carb_g = max(0.0, (p["target"] - pr_g * 4 - fat_g * 9) / 4)
        p["pr_g"], p["fat_g"], p["carb_g"] = pr_g, fat_g, carb_g
        share = pr_g * 4 / p["target"]
        if share > 0.27 and not lowered:
            warn(f"蛋白目标 {fmt(pr_g)} g 占了总热量的 {share:.0%}，主食会被挤得很少；"
                 f"吃着不习惯就把目标改成「保持」，或按 1.6 g/kg 收到 {fmt(PROT_RANGE[0]*w)} g")
        elif share > 0.30 and lowered:
            warn(f"已经按 1.6 g/kg 的底算，蛋白 {fmt(pr_g)} g 还是占了总热量的 {share:.0%}："
                 f"这个人热量给得少，主食看着会偏少；按表吃没问题，别再额外加主食，"
                 f"要更宽裕就把目标改成「保持」")
        if carb_g <= 0:
            err(f"按蛋白 {fmt(pr_g)} g 和脂肪 25% 算，碳水已经没地方放了：目标热量 {fmt(p['target'])} kcal 太低，"
                f"蛋白降到 1.6 g/kg 也放不下，先把目标热量调上去")
    return p


def allowed_foods(p):
    bad = set()
    for a in p.get("avoid", []):
        bad |= AVOID_TAGS[a]
    out = {}
    for n, f in FOOD.items():
        if f["cat"] == "调味":
            continue
        if f["tags"] & bad:
            continue
        out[n] = f
    return out


def report(people, path_name=""):
    n_err = sum(len(p["err"]) for p in people)
    n_warn = sum(len(p["warn"]) for p in people)
    print(f"检查 {path_name}：{len(people)} 人，{n_err} 个问题、{n_warn} 个提醒\n")
    for p in people:
        head = f"【第 {p['row']} 行】{p['name']}"
        if p.get("gender"):
            head += f" {p['gender']}"
        if p.get("age"):
            head += f" · {fmt(p['age'])} 岁"
        print(head)

        def line(mark, text):
            print(f"  {mark} {text}")

        if p.get("height") and H_LO <= p["height"] <= H_HI:
            line("✔", f"身高 {fmt(p['height'])} cm")
        if p.get("weight") and W_LO <= p["weight"] <= W_HI:
            line("✔", f"体重 {fmt(p['weight'])} kg")
        if p.get("age") and A_LO <= p["age"] <= A_HI:
            line("✔", f"年龄 {fmt(p['age'])} 岁")
        if p.get("activity"):
            line("✔", f"活动量 {p['activity']}（x{ACT[p['activity']]}）")
        if p.get("goal"):
            adj = GOAL_ADJ[p["goal"]]
            sign = "+" if adj > 0 else ("-" if adj < 0 else "±")
            line("✔", f"目标 {p['goal']}（{sign}{abs(adj)} kcal）")
        if p.get("avoid"):
            bad = set()
            for a in p["avoid"]:
                bad |= AVOID_TAGS[a]
            kept = allowed_foods(p)
            out_n = sum(1 for f in FOOD.values() if f["cat"] != "调味" and f["tags"] & bad)
            same = [n for n, f in kept.items() if f["cat"] in ("肉蛋奶", "豆制品")]
            line("✔", f"忌口「{'、'.join(p['avoid'])}」：排除 {out_n} 种食材，"
                      f"同类里还能换 {'、'.join(same[:4])}{' 等' if len(same) > 4 else ''}"
                      f"（共 {len(same)} 种蛋白食材）")
            if len(same) < 3:
                line("⚠", "忌口叠太多，可用的蛋白食材不到 3 种：排出来的餐会很单调，"
                          "建议补一句「可以吃蛋奶豆」，或找营养师单独排")
        elif not str(p["raw"].get("avoid") or "").strip():
            line("✔", "忌口：无")

        if p.get("bmr"):
            line("✔", f"基础代谢 {fmt(p['bmr'])} kcal（Mifflin-St Jeor）")
        if p.get("tdee") and p.get("target") and p.get("safe"):
            line("✔", f"每日消耗 {fmt(p['tdee'])} kcal，目标 {fmt(p['target'])} kcal"
                      f"（不低于 BMR x1.1 = {fmt(p['bmr']*1.1)}）")
        if p.get("pr_g"):
            line("✔", f"三大营养素：蛋白 {fmt(p['pr_g'])} g（{p['pr_g']/p['weight']:.1f} g/kg）、"
                      f"脂肪 {fmt(p['fat_g'])} g（25%）、碳水 {fmt(p['carb_g'])} g")

        for e in p["err"]:
            line("✘", e)
        for w in p["warn"]:
            line("⚠", w)
        tail = "先改上面这些" if p["err"] else "可以直接排"
        print(f"  → {tail}\n")

    if n_err:
        print(f"有 {n_err} 个问题要先改，改完再跑一次。")
    elif n_warn:
        print(f"没有拦下来的问题，{n_warn} 条提醒看一下就行。")
    else:
        print("全部通过。")
    return n_err


def prepared(path):
    f = hk.need_file(path, ".xlsx", ".csv")
    people = [parse_person(p) for p in load_people(f)]
    return f, people


# ---------- 排餐 ----------

def take(pool, allowed, idx, used):
    names = [n for n in pool if n in allowed]
    if not names:
        return None
    for k in range(len(names)):
        n = names[(idx + k) % len(names)]
        if n not in used:
            used.add(n)
            return n
    n = names[idx % len(names)]
    used.add(n)
    return n


def egg_min(f):
    return f["serv"] if "蛋" in f["tags"] else 0


def alloc_protein(foods, p_target):
    """按「蛋白效率」（蛋白 ÷ 热量）把目标蛋白分给这几样食材。"""
    grams, base = {}, {}
    for f in foods:
        base[f["n"]] = max(5, egg_min(f), r5(f["serv"] * 0.6))
        grams[f["n"]] = base[f["n"]]
    cur = sum(grams[f["n"]] * f["pr"] / 100 for f in foods)
    if cur >= p_target and cur > 0:
        sc = p_target / cur
        return {f["n"]: max(5, egg_min(f), r5(grams[f["n"]] * sc)) for f in foods}
    rem = p_target - cur
    for _ in range(12):
        if rem < 0.5:
            break
        act = [f for f in foods if grams[f["n"]] < f["serv"] * hifac(f) - 1]
        if not act:
            break
        w = {f["n"]: (f["pr"] / f["k"] if f["k"] else 0) * (f["serv"] * hifac(f) - grams[f["n"]])
             for f in act}
        tw = sum(w.values())
        if tw <= 0:
            break
        moved = 0.0
        for f in act:
            add = min(rem * w[f["n"]] / tw, f["serv"] * hifac(f) - grams[f["n"]])
            if add <= 0:
                continue
            grams[f["n"]] += add
            moved += add * f["pr"] / 100
        rem -= moved
        if moved <= 0.05:
            break
    return {f["n"]: max(5, r5(grams[f["n"]])) for f in foods}


def build_day(p, day, allowed):
    used = set()
    T, P = p["target"], p["pr_g"]
    hi = p.get("hi") or 380
    meals = {}

    def meal(slot, prots, extras, staple):
        ex = [{"f": FOOD[n], "g": g} for n, g in extras]
        st = FOOD[staple] if staple else None
        p_aim = P * PSHARE[slot]
        items = list(ex)
        if prots:
            foods = [FOOD[n] for n in prots]
            gm = alloc_protein(foods, p_aim)
            for _ in range(3):
                items = [{"f": FOOD[n], "g": g} for n, g in gm.items() if g > 0] + list(ex)
                if not st:
                    break
                rest = T * KSHARE[slot] - ik(items)
                sg = r5(clamp(rest * 100 / st["k"] if rest > 0 else 0, 40, hi), 20)
                gm = alloc_protein(foods, max(0.0, p_aim - st["pr"] * sg / 100))
            items = [{"f": FOOD[n], "g": g} for n, g in gm.items() if g > 0] + list(ex)
        if st:
            rest = T * KSHARE[slot] - ik(items)
            items.append({"f": st, "g": r5(clamp(rest * 100 / st["k"] if rest > 0 else 0, 40, hi), 20)})
        meals[slot] = items

    # 早餐：主食 + 一个蛋 + 一杯奶/豆浆 + 水果
    st = take(BFAST_STAPLE, allowed, day * 3, used)
    p1 = take(BFAST_EGG, allowed, day, used) or take(BFAST_DAIRY, allowed, day, used)
    p2 = take(BFAST_DAIRY, allowed, day, used)
    fr = take(FRUIT, allowed, day * 5 + 1, used)
    meal("早餐", [x for x in (p1, p2) if x], [(fr, FOOD[fr]["serv"])] if fr else [], st)

    # 午餐 / 晚餐：主食 + 1 样蛋白 + 2 样蔬菜
    for off, slot in ((0, "午餐"), (1, "晚餐")):
        st = take(MAIN_STAPLE, allowed, day * 2 + off, used)
        pr = take(MAIN_PROT, allowed, day * 3 + off * 4 + 2, used)
        v1 = take(VEG, allowed, day * 2 + off * 5 + 2, used)
        v2 = take(VEG, allowed, day * 2 + off * 5 + 9, used)
        extras = [(v, FOOD[v]["serv"]) for v in (v1, v2) if v]
        meal(slot, [pr] if pr else [], extras, st)

    # 加餐：1 样蛋白 + 水果，每 3 天加一小把坚果
    pr = take(SNACK_PROT, allowed, day * 2 + 1, used)
    fr = take(FRUIT, allowed, day * 3 + 5, used)
    extras = [(fr, FOOD[fr]["serv"])] if fr else []
    if day % 3 == 0:
        nt = take(NUTS, allowed, day, used)
        if nt:
            extras.append((nt, FOOD[nt]["serv"]))
    meal("加餐", [pr] if pr else [], extras, None)

    return meals


def reconcile(meals, T, lo=30, hi=380):
    """调主食克数，把一天总热量拉回目标。"""
    for _ in range(14):
        total = sum(ik(v) for v in meals.values())
        delta = T - total
        if abs(delta) <= 4:
            break
        staples = [i for v in meals.values() for i in v if i["f"]["cat"] == "主食"]
        if not staples:
            break
        moved = False
        per = delta / len(staples)
        for it in staples:
            dg = per * 100 / it["f"]["k"]
            ng = r5(clamp(it["g"] + dg, lo, hi), lo)
            if ng != it["g"]:
                it["g"] = ng
                moved = True
        if not moved:
            break


def top_up(meals, p, allowed, deficit):
    """蛋白不够就往加餐里补一份：优先蛋奶豆，别把生肉当零食。"""
    cand = [FOOD[n] for n in TOPUP if n in allowed]
    if not cand:
        cand = [FOOD[n] for n in allowed if FOOD[n]["pr"] >= 10]
    if not cand:
        return
    cand.sort(key=lambda f: (-(f["pr"] / f["k"] if f["k"] else 0), f["k"]))
    f = cand[0]
    g = r5(clamp(deficit * 100 / f["pr"], 10, 200), 10)
    for it in meals["加餐"]:
        if it["f"]["n"] == f["n"]:
            it["g"] += g
            return
    meals["加餐"].append({"f": f, "g": g})


def fix_fat(meals, p):
    """脂肪不到 25% 就补烹调油：午晚各一勺，再多就超推荐量了。"""
    cur = sum(im(v, "fa") for v in meals.values())
    short = p["fat_g"] - cur
    if short <= 3:
        return
    g = min(short, 24)
    for slot, share in (("午餐", 0.6), ("晚餐", 0.4)):
        gg = r5(g * share, 5)
        if gg > 0:
            meals[slot].append({"f": FOOD["橄榄油"], "g": gg})
    reconcile(meals, p["target"], hi=p.get("hi") or 380)


def fill_gap(meals, p, allowed):
    """主食已经加到上限、总热量还差一点，就补水果（比硬加米饭像人吃的东西）。"""
    have = {i["f"]["n"] for v in meals.values() for i in v}
    fruit = next((i for i in meals["加餐"] if i["f"]["cat"] == "水果"), None)
    for _ in range(6):
        short = p["target"] - sum(ik(v) for v in meals.values())
        if short <= 12:
            break
        if fruit is None:
            cand = [n for n in FRUIT if n in allowed and n not in have]
            if not cand:
                break
            fruit = {"f": FOOD[cand[0]], "g": 0}
            meals["加餐"].append(fruit)
            have.add(fruit["f"]["n"])
        if fruit["g"] >= 300:
            fruit = None
            continue
        fruit["g"] = min(fruit["g"] + r5(short * 100 / fruit["f"]["k"], 5), 300)


def plan_person(p):
    allowed = allowed_foods(p)
    days = []
    for d in range(7):
        meals = build_day(p, d, allowed)
        hi = p.get("hi") or 380
        reconcile(meals, p["target"], hi=hi)
        fix_fat(meals, p)
        for _ in range(3):
            short = p["pr_g"] - sum(im(v, "pr") for v in meals.values())
            if short <= 0.05:
                break
            top_up(meals, p, allowed, short)
            reconcile(meals, p["target"], hi=hi)
        reconcile(meals, p["target"], hi=hi)
        fill_gap(meals, p, allowed)
        for _ in range(2):      # 补完热量再补一次蛋白，别让主食把蛋白挤到线下
            short = p["pr_g"] - sum(im(v, "pr") for v in meals.values())
            if short <= 0.05:
                break
            top_up(meals, p, allowed, short)
        days.append(meals)
    return days


# ---------- 写文件 ----------

HDR_FILL = "2F6B4F"
SUB_FILL = "E8F1EC"
THIN = "DDE3DF"


def _style(ws, widths, header_row=1, sub_rows=()):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    side = Side(style="thin", color=THIN)
    for j, w in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + j) if j <= 26 else "A" + chr(64 + j - 26)].width = w
    for cell in ws[header_row]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=HDR_FILL)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for r in sub_rows:
        for cell in ws[r]:
            cell.font = Font(bold=True, color="1F4633")
            cell.fill = PatternFill("solid", fgColor=SUB_FILL)
    for row in ws.iter_rows(min_row=header_row):
        for cell in row:
            cell.border = Border(bottom=side)


def write_recipe(out, people, plans):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    wb = Workbook()

    ws = wb.active
    ws.title = "热量测算"
    head = ["姓名", "性别", "年龄", "身高(cm)", "体重(kg)", "活动量", "目标", "基础代谢",
            "每日消耗", "目标热量", "蛋白(g)", "脂肪(g)", "碳水(g)", "忌口"]
    ws.append(head)
    for p in people:
        ws.append([p["name"], p["gender"], int(p["age"]), int(p["height"]), int(p["weight"]),
                   f"{p['activity']}(x{ACT[p['activity']]})", p["goal"],
                   round(p["bmr"]), round(p["tdee"]), round(p["target"]),
                   round(p["pr_g"]), round(p["fat_g"]), round(p["carb_g"]),
                   "、".join(p["avoid"]) or "无"])
    _style(ws, [12, 8, 8, 10, 10, 16, 8, 12, 12, 12, 11, 11, 11, 22])
    ws.freeze_panes = "A2"
    n = len(people) + 2
    ws.cell(row=n + 1, column=1,
            value="口径：BMR = 10x体重 + 6.25x身高 - 5x年龄 +（男 +5 / 女 -161）；"
                  "每日消耗 = BMR x 活动系数（久坐 1.2 / 轻度 1.375 / 中等 1.55 / 高强度 1.725）；"
                  "目标热量 = 每日消耗 +（减脂 -400 / 保持 0 / 增肌 +300）；"
                  f"蛋白 1.6–2.0 g/kg（本表取 {PROT_DEFAULT} g/kg，超过总热量 30% 时降到 1.6）、"
                  "脂肪 25%、碳水补足。").font = Font(size=9, color="666666")

    ws = wb.create_sheet("一周食谱")
    ws.append(["姓名", "星期", "餐次", "食物", "品类", "份量(g)", "热量(kcal)",
               "蛋白(g)", "脂肪(g)", "碳水(g)"])
    for p, days in zip(people, plans):
        for d, meals in enumerate(days):
            for slot in SLOTS:
                for it in meals[slot]:
                    f = it["f"]
                    ws.append([p["name"], WEEK[d], slot, f["n"], f["cat"], it["g"],
                               round(f["k"] * it["g"] / 100),
                               round(f["pr"] * it["g"] / 100, 1),
                               round(f["fa"] * it["g"] / 100, 1),
                               round(f["cb"] * it["g"] / 100, 1)])
    _style(ws, [10, 7, 7, 16, 9, 9, 11, 9, 9, 9])
    ws.freeze_panes = "A2"
    for row in ws.iter_rows(min_row=2, min_col=6, max_col=6):
        row[0].alignment = Alignment(horizontal="right")

    ws = wb.create_sheet("每日合计")
    ws.append(["姓名", "星期", "热量(kcal)", "目标(kcal)", "差值", "达成率", "蛋白(g)", "蛋白目标",
               "脂肪(g)", "脂肪目标", "碳水(g)", "碳水目标", "结论"])
    for p, days in zip(people, plans):
        for d, meals in enumerate(days):
            items = [i for v in meals.values() for i in v]
            k = ik(items)
            pr, fa, cb = im(items, "pr"), im(items, "fa"), im(items, "cb")
            diff = k - p["target"]
            pct = k / p["target"] if p["target"] else 0
            ok = abs(diff) <= p["target"] * 0.10 and pr >= p["pr_g"] * 0.98
            ws.append([p["name"], WEEK[d], round(k), round(p["target"]), round(diff),
                       f"{pct:.0%}", round(pr, 1), round(p["pr_g"], 1),
                       round(fa, 1), round(p["fat_g"], 1), round(cb, 1), round(p["carb_g"], 1),
                       "达标" if ok else ("热量偏差大" if abs(diff) > p["target"] * 0.10 else "蛋白偏低")])
    _style(ws, [10, 7, 11, 11, 8, 8, 9, 10, 9, 10, 9, 10, 18])
    ws.freeze_panes = "A2"
    wb.save(str(out))


RAW = {  # 熟的折成生重，买菜按生重买
    "米饭(熟)": ("大米", 0.34),
    "糙米饭(熟)": ("糙米", 0.33),
    "荞麦面(熟)": ("荞麦面(干)", 0.30),
    "意大利面(熟)": ("意大利面(干)", 0.37),
    "小米粥": ("小米", 0.13),
}
UNIT_NOTE = {"个": "约 %d 个", "根": "按每根 150 g", "盒": "按 250 g/盒",
             "杯": "按 150–250 g/杯", "片": "按每片 30 g"}


def buy_lines(people, plans):
    """按食物汇总一周用量，再换成能直接照着买的份量。"""
    tot = {}
    for days in plans:
        for meals in days:
            for items in meals.values():
                for it in items:
                    tot[it["f"]["n"]] = tot.get(it["f"]["n"], 0) + it["g"]

    rows = {}
    for name, g in tot.items():
        f = FOOD[name]
        if name in RAW:
            bname, fac = RAW[name]
            add = g * fac
            note = f"折合 {name} {int(round(g))} g"
            step, bu, bp = 100, "g", 100
        else:
            bname, add, note = name, float(g), ""
            step = f["bp"] if f["bp"] >= 50 else 50
            bu, bp = f["bu"], f["bp"]
        r = rows.setdefault(bname, {"cat": f["cat"], "name": bname, "g": 0.0,
                                    "notes": [], "bu": bu, "bp": bp, "step": step})
        r["g"] += add
        if note:
            r["notes"].append(note)

    out = list(rows.values())
    for r in out:
        if r["bu"] in UNIT_NOTE and r["bu"] != "根":
            r["qty"] = max(1, math.ceil(r["g"] / r["bp"]))
            r["unit"] = r["bu"]
            r["note"] = UNIT_NOTE[r["bu"]] % r["qty"] if r["bu"] == "个" else UNIT_NOTE[r["bu"]]
        elif r["bu"] == "根":
            r["qty"] = max(1, math.ceil(r["g"] / r["bp"]))
            r["unit"] = "根"
            r["note"] = UNIT_NOTE["根"]
        else:
            q = max(r["step"], math.ceil(r["g"] / r["step"]) * r["step"])
            if q >= 1000:
                r["qty"], r["unit"] = round(q / 1000, 1), "kg"
            else:
                r["qty"], r["unit"] = int(q), "g"
            r["note"] = ""
        if r["notes"]:
            r["note"] = "；".join([r["note"]] + r["notes"] if r["note"] else r["notes"])
    out.sort(key=lambda r: (CATS.index(r["cat"]), -r["g"]))
    return out


def write_buy(out, people, plans):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    lines = buy_lines(people, plans)
    wb = Workbook()
    ws = wb.active
    ws.title = "采购清单"
    ws.append(["品类", "食物", "一周用量(g)", "采购量", "单位", "备注"])
    sub, cat = [], None
    for r in lines:
        if r["cat"] != cat:
            cat = r["cat"]
            n_cat = sum(1 for x in lines if x["cat"] == cat)
            ws.append([f"{cat}（{n_cat} 种）", "", "", "", "", ""])
            sub.append(ws.max_row)
            ws.merge_cells(start_row=ws.max_row, start_column=1, end_row=ws.max_row, end_column=6)
        ws.append(["", r["name"], int(round(r["g"])), r["qty"], r["unit"], r["note"]])
    _style(ws, [18, 18, 13, 10, 8, 28], sub_rows=sub)
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("说明")
    people_n = len(people)
    cats = len(dict.fromkeys(r["cat"] for r in lines))
    ws2.append(["这一周要买的东西"])
    ws2.append([])
    ws2.append([f"按 {people_n} 人 x 7 天合计：{len(lines)} 种食材、{cats} 个品类。"])
    ws2.append(["用量是能下锅的重量；米饭、面条、粥已经折成生米生面（备注里写了折合多少熟重），肉按净肉算。"])
    ws2.append(["采购量已经往多里取整：鸡蛋、牛奶按个/盒，其余按 50 g 或 100 g，"
                "宁可贵几块钱也别到周四发现少了。"])
    ws2.append(["同一样菜出现在多个人、多天里已经合并，直接照这张表买。"])
    ws2.append([])
    ws2.append(["清单里的油是炒菜用油，按每天 20–25 g 备；盐、生抽、醋、葱姜蒜家里没有的顺手补。"])
    ws2.append(["买菜顺序建议：先买肉蛋奶和豆制品（冷藏），再买蔬菜水果，最后买主食和坚果。"])
    ws2.column_dimensions["A"].width = 100
    for row in ws2.iter_rows():
        row[0].alignment = Alignment(wrap_text=False, vertical="top")
    ws2["A1"].font = Font(bold=True, size=13, color="1F4633")
    wb.save(str(out))


def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n").replace("\r", ""))


def fold_line(line):
    data = line.encode("utf-8")
    parts, first = [], True
    while data:
        limit = 75 if first else 74
        cut = min(len(data), limit)
        while 0 < cut < len(data) and (data[cut] & 0xC0) == 0x80:
            cut -= 1
        parts.append((b"" if first else b" ") + data[:cut])
        data = data[cut:]
        first = False
    return b"\r\n".join(parts or [b""])


def write_ics(out, people, plans, start):
    now = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//hopkit//diet-week//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:一周饮食计划",
             f"X-WR-TIMEZONE:{TZID}",
             "BEGIN:VTIMEZONE", f"TZID:{TZID}", "BEGIN:STANDARD", "DTSTART:19700101T000000",
             "TZOFFSETFROM:+0800", "TZOFFSETTO:+0800", "TZNAME:CST", "END:STANDARD",
             "END:VTIMEZONE"]
    for d in range(7):
        day = start + timedelta(days=d)
        for slot in ("早餐", "午餐", "晚餐"):
            hh, mm = MEAL_TIME[slot]
            st = datetime(day.year, day.month, day.day, hh, mm)
            desc = []
            for p, days in zip(people, plans):
                items = days[d][slot]
                menu = "、".join(f"{i['f']['n']} {i['g']}g" for i in items)
                desc.append(f"{p['name']}（{slot} {round(ik(items))} kcal / 蛋白 {round(im(items,'pr'))} g）：{menu}")
            uid = hashlib.sha1(f"{day}|{slot}|{len(people)}".encode("utf-8")).hexdigest()[:20]
            lines += ["BEGIN:VEVENT",
                      f"UID:{uid}@{UID_DOMAIN}",
                      f"DTSTAMP:{now}",
                      f"DTSTART;TZID={TZID}:{st:%Y%m%dT%H%M%S}",
                      f"DTEND;TZID={TZID}:{(st + timedelta(minutes=20)):%Y%m%dT%H%M%S}",
                      f"SUMMARY:{ics_esc(f'{slot}提醒 · 一周饮食计划（{WEEK[d]}）')}",
                      f"DESCRIPTION:{ics_esc(chr(10).join(desc))}",
                      "LOCATION:", "TRANSP:OPAQUE",
                      "BEGIN:VALARM", "ACTION:DISPLAY", "TRIGGER:-PT10M",
                      f"DESCRIPTION:{ics_esc(f'该吃{slot}了')}", "END:VALARM",
                      "END:VEVENT"]
    lines.append("END:VCALENDAR")
    Path(out).write_bytes(b"\r\n".join(fold_line(x) for x in lines) + b"\r\n")


# ---------- 命令 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    out = hk.new_path(a.out or "个人信息.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "个人信息"
    ws.append(["姓名", "性别", "年龄", "身高(cm)", "体重(kg)", "活动量", "目标", "忌口"])
    ws.append(["张伟", "男", 32, 178, 72, "中等", "减脂", "不吃海鲜"])
    ws.append(["李娜", "女", 29, 163, 58, "轻度", "保持", "乳糖不耐"])
    ws.append(["陈静", "女", 35, 168, 61, "中等", "增肌", "素食、坚果过敏"])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=HDR_FILL)
        c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([10, 8, 8, 10, 10, 10, 8, 18], start=1):
        ws.column_dimensions[chr(64 + j)].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(horizontal="center")

    ws2 = wb.create_sheet("怎么填")
    tips = [
        ("字段", "怎么填"),
        ("姓名", "一个人名或称呼，2–3 人一起排也行"),
        ("性别", "男 / 女（BMR 公式里男女差 166 kcal）"),
        ("年龄", "周岁，10–100 之间"),
        ("身高(cm)", "写厘米；写 1.78 这种米制会自动换成 178"),
        ("体重(kg)", "写公斤；写的是斤请除以 2（140 斤 = 70 kg）"),
        ("活动量", "久坐（基本不动）/ 轻度（每周 1–3 次）/ 中等（每周 3–5 次）/ 高强度（每周 6 次以上或体力活）"),
        ("目标", "减脂（-400 kcal）/ 保持（不调）/ 增肌（+300 kcal）"),
        ("忌口", "没有就留空；可写 素食、不吃牛、不吃海鲜、乳糖不耐、坚果过敏，多个用顿号隔开"),
    ]
    for r in tips:
        ws2.append(list(r))
    for c in ws2[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=HDR_FILL)
    ws2.column_dimensions["A"].width = 12
    ws2.column_dimensions["B"].width = 80
    for row in ws2.iter_rows(min_row=2):
        row[1].alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(str(out))

    print(f"已生成 {out}")
    print("  3 个人：张伟（男 32 岁 · 减脂 · 不吃海鲜）、李娜（女 29 岁 · 保持 · 乳糖不耐）、"
          "陈静（女 35 岁 · 增肌 · 素食 + 坚果过敏）")
    print("  「怎么填」那一页写了每个字段怎么填，可以直接改成你自己的。")
    print(f"下一步：python3 <技能目录>/scripts/dw.py check {out.name}")
    return 0


def cmd_check(a):
    f, people = prepared(a.file)
    n = report(people, f.name)
    return 2 if n else 0


def cmd_plan(a):
    f, people = prepared(a.file)
    n = report(people, f.name)
    if n:
        print("\n上面 ✘ 的先改掉再排餐：带着错的数排出来的热量表是白排的。")
        return 2

    plans = [plan_person(p) for p in people]

    bad = []
    for p, days in zip(people, plans):
        for d, meals in enumerate(days):
            items = [i for v in meals.values() for i in v]
            k = ik(items)
            if abs(k - p["target"]) > p["target"] * 0.10:
                bad.append(f"{p['name']} {WEEK[d]} 热量 {round(k)} kcal，偏离目标 {round(p['target'])} 超过 10%")
            if im(items, "pr") < p["pr_g"] * 0.98:
                bad.append(f"{p['name']} {WEEK[d]} 蛋白 {round(im(items,'pr'))} g，低于目标 {round(p['pr_g'])} g")
    if bad:
        for b in bad:
            print("✘ " + b)
        raise hk.UserError("排出来的表没达到自己的口径，这是脚本的问题，请把 个人信息.xlsx 发回来")

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path(".")
    p_x = hk.new_path(out_dir / "一周食谱.xlsx")
    p_b = hk.new_path(out_dir / "采购清单.xlsx")
    p_i = hk.new_path(out_dir / "饮食提醒.ics")

    start = date.today()
    start = start + timedelta(days=(-start.weekday()) % 7)   # 本周一（今天就是周一则今天）

    write_recipe(p_x, people, plans)
    write_buy(p_b, people, plans)
    write_ics(p_i, people, plans, start)

    print("【一周热量】（目标 ±10% 为达标）")
    for p, days in zip(people, plans):
        ks = [round(ik([i for v in m.values() for i in v])) for m in days]
        prs = [round(im([i for v in m.values() for i in v], "pr")) for m in days]
        print(f"  {pad(p['name'], 8)} {p['goal']} {fmt(p['target'])} kcal｜"
              f"7 天 {min(ks)}–{max(ks)}｜蛋白 {min(prs)}–{max(prs)} g（目标 {round(p['pr_g'])}）")

    lines = buy_lines(people, plans)
    print("\n【已生成】")
    print(f"  {p_x}（{len(people)} 人 x 7 天 x 4 餐，{sum(len(v) for p, d in zip(people, plans) for m in d for v in m.values())} 条明细，"
          f"「每日合计」页逐日对目标）")
    print(f"  {p_b}（{len(lines)} 种食材，按品类汇总，已取整到能直接买的份量）")
    print(f"  {p_i}（{start:%Y-%m-%d} 起 7 天，每天早/午/晚 3 条提醒，共 21 条）")
    print("\n下一步：打开 一周食谱.xlsx 先看「每日合计」页，7 天都在 ±10% 以内才照着吃；"
          "换菜就在「一周食谱」页改，同类换同类。")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读 个人信息.xlsx，能写 一周食谱.xlsx、采购清单.xlsx")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx  # noqa: F401
        print(f"python-docx {getattr(docx, '__version__', '?')}：本技能不写 Word，装不装都能跑")
    except ImportError:
        print("python-docx 没装：本技能不写 Word，不影响使用")
    by_cat = {c: sum(1 for f in FOOD.values() if f["cat"] == c) for c in CATS}
    print(f"食物库 {len(FOOD)} 种（" + " / ".join(f"{c} {n}" for c, n in by_cat.items())
          + "），每种给每 100 g 的热量、蛋白、脂肪、碳水和常见份量")
    print("口径：BMR 用 Mifflin-St Jeor，活动系数 "
          + " / ".join(f"{k} {v}" for k, v in ACT.items())
          + f"，目标 减脂 {GOAL_ADJ['减脂']} / 保持 {GOAL_ADJ['保持']} / 增肌 +{GOAL_ADJ['增肌']} kcal")
    print(f"蛋白 {PROT_RANGE[0]}–{PROT_RANGE[1]} g/kg（默认 {PROT_DEFAULT}），脂肪 25%，碳水补足")
    print("这个技能在本机算：不联网、不用 Key、不上传，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="dw.py", description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("sample", help="造一份 个人信息.xlsx 示例（3 个人）")
    c.add_argument("--out", help="写到哪个文件（默认当前目录的 个人信息.xlsx）")

    c = s.add_parser("check", help="校验 个人信息.xlsx：缺失、离谱值、活动量、目标、安全下限")
    c.add_argument("file")

    c = s.add_parser("plan", help="排一周：出一周食谱.xlsx、采购清单.xlsx、饮食提醒.ics")
    c.add_argument("file")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")

    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "plan": cmd_plan}, argv)


if __name__ == "__main__":
    sys.exit(main())
