"""家庭菜谱与买菜清单的核心：读资料、算每个人一天要吃多少、排一周的菜、算营养、出买菜清单。

数字全部由脚本算：能量、蛋白质、各类食物量来自 assets/targets.json（2023 版 DRIs 和 2022 版膳食指南），
菜的能量和营养按 assets/ingredients.csv 的每 100 克值现算，价格按内置参考价（用户可以导出来改）。
AI 只读这里生成的 .md 和 .json，不自己算数、不改数。

菜库来源：assets/dishes.json，每道菜只存用料名和每 100 克菜的生料克数。
"""
from __future__ import annotations

import csv
import datetime as _dt
import json
import math
import random
import re
import statistics
from dataclasses import dataclass, field
from pathlib import Path
from collections import Counter, defaultdict

HERE = Path(__file__).resolve().parent
ASSETS = HERE.parent / "assets"

NUT_KEYS = ("能量", "蛋白质", "脂肪", "碳水", "钙", "铁", "锌", "叶酸", "DHA", "维C", "B12", "维D", "B2")
GUIDE_ROWS = ("谷薯", "全谷", "蔬菜", "深色蔬菜", "水果", "畜禽肉", "鱼虾", "蛋", "奶", "大豆", "坚果")
MEAT = {"畜肉", "禽肉", "内脏"}
SEA = {"鱼", "虾蟹", "贝类"}
GRAIN = {"谷物", "全谷", "杂豆", "薯类"}
VEG = {"蔬菜", "菌藻"}

GROUP_WEIGHT = {"能量": 12.0, "蛋白质": 2.0, "脂肪": 0.8, "碳水": 1.2, "谷薯": 2.0, "全谷": 0.6,
                "蔬菜": 1.0, "深色蔬菜": 0.3, "水果": 0.6, "畜禽肉": 1.0, "鱼虾": 1.0, "蛋": 0.5,
                "奶": 0.6, "大豆": 0.5, "坚果": 0.4}
ONE_SIDED = {"脂肪", "碳水"}

# 每份菜的克数范围（按 2000 kcal 的成年人），按体型系数缩放。
# 主食上限 280：220 时五口之家里两千五百千卡的成年人一周谷薯只吃到七成多（一顿一碗半饭不够），
# 量过三个种子，「某类没吃够」从 6/2/7 条降到 2/2/4 条，能量仍在 98%～105%。
ROLE_GRAMS = {
    "主食": (40, 280), "主食加餐": (20, 60), "荤": (60, 150), "半荤": (70, 180), "素": (90, 220),
    "汤": (200, 600), "蛋": (35, 160), "奶": (140, 500), "水果": (90, 300), "坚果": (8, 25),
    "饮品": (120, 400), "其他": (40, 200),
}
BOX_ROLES = ("荤", "半荤")
# 按「要人守着的时间」估，不是从下锅到上桌的钟点：炖、卤大部分时间在灶上自己烧，
# 拿去和「工作日做饭分钟」比会一天到晚报超时。发面的 1 小时也是等，不算在手里。
METHOD_MIN = {"炒": 15, "烧": 20, "炖": 15, "蒸": 15, "凉拌": 10, "烤": 20, "炸": 25, "卤": 15,
              "煎": 15, "煮": 15, "其他": 20, "合成": 5}
STAPLE_NAME = re.compile(r"(饭|面|面条|意面|面片|饺子?|包子|包|馒头|花卷|卷饼|春卷|饼|吐司|面包|窝窝头?|米线|米粉|河粉|炒粉|"
                         r"馄饨|抄手|云吞|烧麦|烧卖|年糕|糍粑|发糕|贝果|三明治|披萨|汉堡|粽子?|汤圆|元宵|油条|馍|饸饹|"
                         r"疙瘩|锅贴|生煎|猫耳朵|揪片)$")
RISKY_NAME = re.compile(r"刺身|生腌|醉|溏心|流心|温泉蛋|提拉米苏|捞汁|酒酿|米酒|寿司|生蚝|生鱼|生肉|沙茶生")
SUGAR_WORD = re.compile(r"糖|蜜|沙|果酱|甜")
CUT_WORD = re.compile(r"^(.{1,6}?)(?:丝|片|丁|块|段|末|粒|条|泥|碎|蓉|圈|花|球|丝儿|片儿)$")
PRE_WORD = re.compile(r"^(?:新鲜的?|鲜|冷冻的?|冻|去皮的?|去壳的?|熟的?|煮熟的?|自制的?|现成的?|有机的?|淡|稠|嫩的?|老的?|小|大|中号|中等|普通|进口|特级|纯|原味|即食|速冻|整|半|三色|五色)")
NUM_PRE = re.compile(r"^[\d.一二两三四五六七八九十半]+\s*(?:斤|克|g|个|只|根|片|块|勺|杯|碗|把|条|颗|左右|重)?")
MEAS = re.compile(r"^\s*([\d.一二两三四五六七八九十半]+)\s*(斤|公斤|克|g|kg|两|个|只|根|片|块|把|袋|盒|瓶|包|杯|碗|朵|头|支|罐)")


def num(v, default: float = 0.0) -> float:
    try:
        if v in (None, "", "-"):
            return default
        return float(v)
    except (TypeError, ValueError):
        return default


# ---------------------------------------------------------------- 资料

# 家里做饭基本都有的调料：不算钱，买菜清单上列成「出门前看看家里还有没有」。
BASIC_PANTRY = frozenset({
    "盐", "糖", "冰糖", "红糖", "食用油", "酱油", "生抽", "老抽", "醋", "料酒", "蚝油", "鸡精",
    "胡椒粉", "花椒", "干辣椒", "辣椒", "淀粉", "香油", "葱", "大葱", "姜", "蒜", "香菜",
    "香料", "十三香", "豆瓣酱", "酵母", "白芝麻", "水",
})

@dataclass(slots=True)
class Ing:
    name: str
    aliases: tuple
    kind: str
    group: str
    conv: float
    dark: bool
    leafy: bool
    edible: float
    zone: str
    unit: str
    unit_g: float
    price: float
    pantry: bool
    tags: frozenset
    allergens: frozenset
    nut: dict


class Data:
    def __init__(self) -> None:
        self.ing: dict[str, Ing] = {}
        self.alias: dict[str, str] = {}
        self.targets: dict = json.loads((ASSETS / "targets.json").read_text(encoding="utf-8"))
        self.raw: list[dict] = json.loads((ASSETS / "dishes.json").read_text(encoding="utf-8"))["dishes"]
        with (ASSETS / "ingredients.csv").open(encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f):
                name = (r["名称"] or "").strip()
                if not name:
                    continue
                alias = tuple(a.strip() for a in (r["别名"] or "").split("|") if a.strip())
                ing = Ing(
                    name=name, aliases=alias, kind=r["类"].strip(), group=r["组"].strip(),
                    conv=num(r["折算"], 1) or 1, dark=r["深色"].strip() == "1", leafy=r["绿叶"].strip() == "1",
                    edible=num(r["食部"], 1) or 1, zone=r["买菜区"].strip(), unit=r["单位"].strip(),
                    unit_g=num(r["单位克"]) or 500, price=num(r["价格"]), pantry=r["常备"].strip() == "1",
                    tags=frozenset(t for t in (r["标签"] or "").split("|") if t),
                    allergens=frozenset(t for t in (r["过敏原"] or "").split("|") if t),
                    nut={k: num(r.get(k)) for k in NUT_KEYS},
                )
                if ing.pantry and name not in BASIC_PANTRY:
                    # 食材表里标了「常备」的有六十来样，鱼露、火锅底料、可可粉、黄油都在里面，
                    # 全写进「看看家里还有没有」的话，一个只有油盐酱醋的人要另外买一堆，总价却没算。
                    # 只有家家都有的那几样算常备；其余的跟别的食材一样算钱，用量很少的照样归到「可以不放」。
                    ing.pantry = False
                self.ing[name] = ing
                self.alias[name] = name
        for ing in self.ing.values():
            for a in ing.aliases:
                self.alias.setdefault(a, ing.name)

    def find(self, raw: str) -> str | None:
        """把菜谱里的食材名对上食材表。对不上就逐层削前缀后缀再找。"""
        s = (raw or "").strip()
        s = re.sub(r"[（(].*?[)）]", "", s).strip()
        s = re.sub(r"\s+", "", s)
        if not s:
            return None
        if s in self.alias:
            return self.alias[s]
        t = s
        for _ in range(6):
            t2 = PRE_WORD.sub("", t)
            if t2 and t2 in self.alias:
                return self.alias[t2]
            m = CUT_WORD.match(t2)
            if m and m.group(1) in self.alias:
                return self.alias[m.group(1)]
            t3 = NUM_PRE.sub("", t2)
            if t3 and t3 in self.alias:
                return self.alias[t3]
            if t2 == t:
                break
            t = t2 or t3 or t
        for k in sorted(self.alias, key=len, reverse=True):
            if len(k) >= 2 and k in s:
                return self.alias[k]
        for k in sorted(self.alias, key=len, reverse=True):
            if len(k) >= 2 and s in k:
                return self.alias[k]
        return None


_D: Data | None = None


def data() -> Data:
    global _D
    if _D is None:
        _D = Data()
    return _D


# ---------------------------------------------------------------- 家庭.json

class UserError(Exception):
    pass


FAMILY_KEYS = {"成员", "口味", "菜系", "忌口", "过敏", "素食", "清真", "每人每周预算", "在家吃", "工作日做饭分钟",
               "家里已有", "每周买菜次数", "碘盐", "民间忌口", "自己的菜", "说明"}
MEMBER_KEYS = {"称呼", "性别", "年龄", "身高", "体重", "活动量", "预产期", "孕周", "阶段", "生产日期",
               "妊娠糖尿病", "减脂", "孕前体重", "医生目标", "带饭", "在家吃", "备注"}
STAGES = ("普通", "备孕", "孕早期", "孕中期", "孕晚期", "哺乳期")
MEALS = ("早餐", "上午加餐", "午餐", "下午加餐", "晚餐", "睡前加餐")
MAIN_MEALS = ("早餐", "午餐", "晚餐")


@dataclass
class Member:
    name: str
    sex: str
    age: int
    height: float
    weight: float
    act: str = "轻"
    stage: str = "普通"
    weeks: int = 0
    postpartum: int = 0
    gdm: bool = False
    loss: bool = False
    pre_weight: float = 0.0
    doctor_kcal: float = 0.0
    box: tuple = ()
    home: tuple = ()
    note: str = ""
    # 算出来的
    kcal: float = 0.0
    protein: float = 0.0
    fat_hi: float = 0.0
    carb_lo: float = 0.0
    groups: dict = field(default_factory=dict)
    schedule: tuple = ()
    profile: str = ""
    bound: float = 1.0
    grow: dict = field(default_factory=dict)
    # 排菜时反复要的每餐目标，算一次存这里（目标在 set_targets 之后就不再变）。
    memo: dict = field(default_factory=dict, repr=False, compare=False)


@dataclass
class Family:
    members: list
    tastes: tuple = ()
    cuisines: tuple = ()
    avoid: tuple = ()
    allergens: tuple = ()
    veg: str = ""
    halal: bool = False
    budget: float = 0.0
    home_meals: tuple = ("早餐", "午餐", "晚餐")
    cook_min: int = 40
    stock: tuple = ()
    trips: int = 1
    iodized_salt: bool = True
    folk: bool = False
    own: list = field(default_factory=list)
    notes: list = field(default_factory=list)
    # 每顿份量的缓存：同一顿、同样几道菜、同样的「今天还剩多少」，分出来的克数一定一样。
    # 搜索换菜后整天重分，前面没动的几顿都是重算；存起来以后五口之家省三成时间，结果逐字节不变。
    solve_memo: dict = field(default_factory=dict, repr=False, compare=False)


def _b(v, what: str) -> bool:
    if isinstance(v, bool):
        return v
    s = str(v or "").strip()
    if s in ("是", "true", "True", "1", "有", "要"):
        return True
    if s in ("否", "false", "False", "0", "无", "没有", "不用"):
        return False
    raise UserError(f"「{what}」写成 是 或 否")


def _sex(v) -> str:
    s = str(v or "").strip()
    if s in ("男", "male", "M", "m"):
        return "男"
    if s in ("女", "female", "F", "f"):
        return "女"
    raise UserError(f"性别写成 男 或 女（现在是「{v}」）")


def _act(v) -> str:
    s = str(v or "轻").strip()
    if s in ("轻", "中", "重", "轻体力", "中体力", "重体力"):
        return s[0]
    raise UserError(f"活动量写成 轻、中 或 重（现在是「{v}」）")


def _weeks(v) -> int:
    s = str(v or "").strip()
    m = re.match(r"^(\d+)(?:\s*周)?(?:\s*\+?\s*(\d+)\s*天)?$", s)
    if not m:
        raise UserError(f"孕周写成 24 或 24+3 这样（现在是「{v}」）")
    w = int(m.group(1))
    if not 0 <= w <= 45:
        raise UserError(f"孕周「{v}」不在 0～45 之间")
    return w


# 口味、菜系只是「优先排」，不是硬条件。菜库里标的味道只有咸甜酸辣苦，菜系只有十几个地方菜，
# 用户写的「清淡」「微辣」「软烂」「家常菜」要换成菜库认得的说法，不然一个都对不上，等于没写。
TASTE_WORDS = {
    "清淡": "清淡", "少油": "清淡", "少盐": "清淡", "淡": "清淡",
    "辣": "辣", "微辣": "辣", "香辣": "辣", "麻辣": "辣", "中辣": "辣", "重辣": "辣", "重口": "辣", "吃辣": "辣",
    "酸": "酸", "酸辣": "酸", "酸甜": "甜", "甜": "甜", "偏甜": "甜",
    "咸": "咸", "咸鲜": "咸", "鲜": "咸", "下饭": "下饭",
    "软烂": "软烂", "软": "软烂", "好嚼": "软烂", "易咀嚼": "软烂",
}
CUISINE_WORDS = {
    "家常菜": "", "家常": "", "家常小炒": "",
    "川菜": "川菜", "四川菜": "川菜", "湘菜": "湘菜", "湖南菜": "湘菜", "粤菜": "粤菜", "广东菜": "粤菜",
    "潮汕菜": "潮汕菜", "鲁菜": "鲁菜", "山东菜": "鲁菜", "浙菜": "浙菜", "浙江菜": "浙菜", "杭帮菜": "浙菜",
    "苏菜": "苏菜", "江苏菜": "苏菜", "淮扬菜": "淮扬菜", "徽菜": "徽菜", "安徽菜": "徽菜", "闽菜": "闽菜",
    "福建菜": "闽菜", "东北菜": "东北菜", "西北菜": "西北菜", "新疆菜": "新疆菜", "云南菜": "云南菜",
    "滇菜": "云南菜", "晋菜": "晋菜", "山西菜": "晋菜",
}


def _words(v, what: str, table: dict) -> tuple:
    if isinstance(v, str):
        v = re.split(r"[、,，\s]+", v)
    out = []
    for x in v or []:
        w = str(x).strip()
        if not w:
            continue
        if w not in table:
            names = sorted({k for k in table if len(k) <= 4})
            raise UserError(f"{what}里的「{w}」认不出，能写：{'、'.join(names)}（不讲究就不写）")
        if table[w] and table[w] not in out:
            out.append(table[w])
    return tuple(out)


def _taste_hit(d, want) -> bool:
    for w in want:
        if w == "清淡" and "辣" not in d.tastes and d.method in ("蒸", "煮", "炖", "凉拌"):
            return True
        if w == "软烂" and d.method in ("炖", "蒸", "煮", "烧"):
            return True
        if w == "下饭" and d.method in ("烧", "炒", "卤") and "咸" in d.tastes:
            return True
        if w == "辣" and ("辣" in d.tastes or set(d.cuisines) & {"川菜", "湘菜"}):
            return True
        if w in ("酸", "甜", "咸") and w in d.tastes:
            return True
    return False


def load_family(path, today: _dt.date) -> Family:
    p = Path(path).expanduser()
    if not p.exists():
        raise UserError(f"找不到 {p.name}")
    try:
        doc = json.loads(p.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        raise UserError(f"{p.name} 不是合法的 JSON（第 {e.lineno} 行第 {e.colno} 列附近：{e.msg}）") from None
    return load_doc(doc, today, p.name)


def load_doc(doc, today: _dt.date, label: str = "家庭.json") -> Family:
    """换一道菜时要从 计划.json 里存的家庭信息重建同一份条件，不能重新读用户改过的文件。"""
    p = Path(label)
    if not isinstance(doc, dict):
        raise UserError(f"{p.name} 最外层要是 {{ }}，里面写「成员」这些")
    bad = [k for k in doc if k not in FAMILY_KEYS]
    if bad:
        raise UserError(f"{p.name} 里这些写法看不懂：{'、'.join(bad)}。能用的是：{'、'.join(sorted(FAMILY_KEYS))}")
    if not doc.get("成员"):
        raise UserError(f"{p.name} 里没有「成员」，至少要写一个人")

    fam = Family(members=[])
    fam.tastes = _words(doc.get("口味"), "口味", TASTE_WORDS)
    fam.cuisines = _words(doc.get("菜系"), "菜系", CUISINE_WORDS)
    fam.avoid = tuple(str(x).strip() for x in (doc.get("忌口") or []) if str(x).strip())
    fam.allergens = tuple(str(x).strip() for x in (doc.get("过敏") or []) if str(x).strip())
    veg = str(doc.get("素食") or "").strip()
    fam.veg = "" if veg in ("", "否", "不是", "不吃素") else ("全素" if veg in ("是", "全素", "纯素") else veg)
    if fam.veg not in ("", "全素", "蛋奶素"):
        raise UserError(f"素食写成 蛋奶素 或 全素（现在是「{veg}」）")
    fam.halal = _b(doc.get("清真", False), "清真")
    fam.budget = num(doc.get("每人每周预算"))
    if fam.budget and fam.budget < 50:
        raise UserError(f"每人每周预算 {fam.budget:g} 元太少，按当地实际写（不分预算就写 0）")
    fam.home_meals = _home_meals(doc.get("在家吃"), "在家吃")
    fam.cook_min = int(num(doc.get("工作日做饭分钟"), 40) or 40)
    if fam.cook_min < 10:
        raise UserError("工作日做饭分钟至少写 10")
    stock = doc.get("家里已有") or []
    fam.stock = tuple(str(x).strip() for x in stock if str(x).strip())
    fam.trips = max(1, min(3, int(num(doc.get("每周买菜次数"), 1) or 1)))
    fam.iodized_salt = _b(doc.get("碘盐", True), "碘盐")
    fam.folk = _b(doc.get("民间忌口", False), "民间忌口")

    for i, m in enumerate(doc["成员"], 1):
        if not isinstance(m, dict):
            raise UserError(f"第 {i} 个成员要写成 {{ }}")
        bad = [k for k in m if k not in MEMBER_KEYS]
        if bad:
            raise UserError(f"第 {i} 个成员里这些写法看不懂：{'、'.join(bad)}。能用的是：{'、'.join(sorted(MEMBER_KEYS))}")
        name = str(m.get("称呼") or "").strip()
        if not name:
            raise UserError(f"第 {i} 个成员没写「称呼」（写「妈妈」「老公」这样，别写真名）")
        mem = Member(
            name=name, sex=_sex(m.get("性别")), age=int(num(m.get("年龄"), -1)),
            height=num(m.get("身高")), weight=num(m.get("体重")), act=_act(m.get("活动量")),
            gdm=_b(m.get("妊娠糖尿病", False), f"{name}的妊娠糖尿病"),
            loss=_b(m.get("减脂", False), f"{name}的减脂"),
            pre_weight=num(m.get("孕前体重")), note=str(m.get("备注") or "").strip(),
        )
        if mem.age < 0 or mem.age > 110:
            raise UserError(f"{name}的年龄写成数字，例如 32")
        if mem.age < 3:
            # 不满 3 岁的不排（见 _check_member），身高体重用不上；1 岁孩子 75 厘米、10 公斤，
            # 按大人的范围查会报「身高按厘米写」，让人以为自己写错了。
            pass
        elif not (80 <= mem.height <= 230):
            raise UserError(f"{name}的身高按厘米写，例如 165（现在是「{m.get('身高')}」）")
        elif not (10 <= mem.weight <= 250):
            raise UserError(f"{name}的体重按公斤写，例如 58（现在是「{m.get('体重')}」）")
        mem.schedule, mem.stage, mem.weeks, mem.postpartum = _stage_of(m, mem, today)

        box = m.get("带饭") or []
        if isinstance(box, str):
            box = [box]
        mem.box = tuple(d for x in box if str(x).strip() for d in _weekdays(x, name))
        # 成员自己写了「在家吃」的按他的（孩子中午在学校吃），没写的跟全家。
        mem.home = _home_meals(m["在家吃"], f"{name}的在家吃") if "在家吃" in m else fam.home_meals
        if mem.box and "晚餐" not in mem.home:
            raise UserError(f"{name}要带饭，但「在家吃」里没有晚餐：带饭是前一天晚饭多做一份，"
                            "晚饭不在家吃就排不了。要么在「在家吃」里加上晚餐，要么去掉带饭。")
        if "医生目标" in m:
            mem.doctor_kcal = num(m.get("医生目标"))
            if mem.doctor_kcal and not 1000 <= mem.doctor_kcal <= 4000:
                raise UserError(f"{name}的医生目标「{m.get('医生目标')}」按千卡写一天的数，例如 1800")
        fam.members.append(mem)

    if not fam.members:
        raise UserError("没有能排的成员")
    for mem in fam.members:
        _check_member(mem, fam)

    own = doc.get("自己的菜") or []
    for i, d in enumerate(own, 1):
        if not isinstance(d, dict) or not str(d.get("名") or "").strip():
            raise UserError(f"自己的菜第 {i} 道要写成 {{ \"名\": \"…\", \"料\": {{…}} }}")
    fam.own = own
    set_targets(fam)
    return fam


def _home_meals(v, what: str) -> tuple:
    """工作日在家吃哪几顿正餐。周末三顿都排。「早饭」「午饭」「中饭」「晚饭」也认。"""
    if v in (None, "", []):
        return MAIN_MEALS
    if isinstance(v, str):
        v = re.split(r"[、,，\s]+", v)
    alias = {"早饭": "早餐", "午饭": "午餐", "中饭": "午餐", "中餐": "午餐", "晚饭": "晚餐"}
    out = set()
    for x in v:
        x = str(x).strip()
        if not x:
            continue
        x = alias.get(x, x)
        if x not in MAIN_MEALS:
            raise UserError(f"{what}写早餐、午餐、晚餐里的几顿（现在有「{x}」）；加餐不用写，照常排")
        out.add(x)
    if not out:
        raise UserError(f"{what}至少写一顿；一顿都不在家吃就不用排菜谱")
    return tuple(m for m in MAIN_MEALS if m in out)


WEEKDAY = {"一": 0, "二": 1, "三": 2, "四": 3, "五": 4, "六": 5, "日": 6, "天": 6}


def _weekdays(v, who: str) -> tuple:
    """「周一」「周三、周五」「工作日」都认，返回 0～6 的元组。"""
    s = str(v).strip().replace("周", "").replace("星期", "").replace("礼拜", "")
    s = s.replace("每天", "一二三四五六日").replace("天天", "一二三四五六日")
    s = s.replace("工作日", "一二三四五").replace("平时", "一二三四五")
    s = s.replace("周末", "六日")
    out = []
    for ch in re.sub(r"[\s、,，和和及/]+", "", s):
        if ch not in WEEKDAY:
            raise UserError(f"{who}的带饭写成「周一」「周三、周五」这样（现在是「{v}」）")
        d = WEEKDAY[ch]
        if d not in out:
            out.append(d)
    if not out:
        raise UserError(f"{who}的带饭写成「周一」这样（现在是「{v}」）")
    return tuple(sorted(out))


def _stage_of(m: dict, mem: Member, today: _dt.date):
    """按今天算阶段、孕周、产后天数；同时给出这个人的加餐安排。"""
    weeks = -1
    if m.get("预产期"):
        due = _date(m["预产期"], f"{mem.name}的预产期")
        weeks = int(round(40 - (due - today).days / 7))
        if (due - today).days < -42:
            raise UserError(f"{mem.name}的预产期 {due} 已经过去 42 天以上，改填「生产日期」")
    elif m.get("孕周"):
        weeks = _weeks(m["孕周"])
    birth = _date(m["生产日期"], f"{mem.name}的生产日期") if m.get("生产日期") else None
    given = str(m.get("阶段") or "").strip()
    if given and given not in STAGES:
        raise UserError(f"阶段写成 {'、'.join(STAGES)} 之一（现在是「{given}」）")

    if birth:
        days = (today - birth).days
        if days < -7:
            raise UserError(f"{mem.name}的生产日期 {birth} 还没到")
        if days <= 42:
            return _sched("哺乳期", mem), "哺乳期", 41, max(0, days)
    if 0 <= weeks < 45:
        stage = "孕早期" if weeks < 14 else ("孕中期" if weeks < 28 else "孕晚期")
        return _sched(stage, mem), stage, weeks, 0
    if given in ("哺乳期", "月子"):
        return _sched("哺乳期", mem), "哺乳期", 40, 0
    stage = given or "普通"
    if stage == "月子":
        stage = "哺乳期"
    return _sched(stage, mem), stage, 0, 0


def _sched(stage: str, mem: Member) -> tuple:
    if mem.gdm:
        return ("早餐", "上午加餐", "午餐", "下午加餐", "晚餐", "睡前加餐")
    if stage in ("孕早期", "孕中期", "孕晚期", "备孕", "哺乳期"):
        return ("早餐", "上午加餐", "午餐", "下午加餐", "晚餐")
    if mem.age < 18:
        return ("早餐", "午餐", "下午加餐", "晚餐")
    return ("早餐", "午餐", "下午加餐", "晚餐")


def _date(v, what: str):
    s = str(v or "").strip()
    m = re.match(r"^(20\d\d)[-/.年](\d{1,2})[-/.月](\d{1,2})", s)
    if not m:
        raise UserError(f"{what}写成 2027-03-05 这样（现在是「{v}」）")
    try:
        return _dt.date(int(m[1]), int(m[2]), int(m[3]))
    except ValueError:
        raise UserError(f"{what}「{v}」不是有效日期") from None


def _check_member(mem: Member, fam: Family) -> None:
    """减脂、妊娠糖尿病这些有一条不符合就整份不排（退出码 1），理由要让用户能看懂。"""
    if mem.age < 3:
        mem.profile = "不在范围"
        fam.notes.append(f"{mem.name}不满 3 岁：这个工具不排 3 岁以下孩子的饭，孩子的辅食请按儿保医生的建议。")
        return
    if mem.gdm:
        if mem.stage not in ("孕中期", "孕晚期") or mem.weeks < 24:
            now = f"孕 {mem.weeks} 周" if mem.stage in ("孕早期", "孕中期") else mem.stage
            raise UserError(f"{mem.name}写了妊娠糖尿病，但现在是{now}：一般 24 周后才做糖耐。"
                            "还没确诊的请不要按控糖餐排，问产检医生；确诊了就写「孕周」或「预产期」。")
        if mem.age < 18:
            raise UserError(f"{mem.name}还没满 18 岁又怀孕：请直接找产科和营养科，这个工具不排。")
    if mem.loss:
        if mem.stage != "普通":
            raise UserError(f"{mem.name}在{mem.stage}，不能按减脂排：孕期、哺乳期和月子不减重。"
                            "体重的事问产检医生或营养科。")
        if mem.age < 18:
            raise UserError(f"{mem.name}还没满 18 岁，正在长身体，不按减脂排；想控制体重请找儿科或营养科。")
        if mem.age >= 65:
            raise UserError(f"{mem.name}已经 {mem.age} 岁，不按减脂排；体重和慢病请找老年科或营养科。")
        bmi = mem.weight / (mem.height / 100) ** 2
        if bmi < 18.5:
            raise UserError(f"{mem.name}的 BMI 是 {bmi:.1f}，低于 18.5，不按减脂排：偏瘦的人减重要找医生。")
        if mem.note and re.search(r"降糖药|二甲双胍|司美格鲁肽|GLP|胰岛素|减肥药", mem.note):
            raise UserError(f"{mem.name}在用降糖药或减肥药（备注里写了），不能自己按减脂餐吃：要改饮食请找医生。")
    # 「妊娠糖尿病」「妊娠期糖尿病」是能排的（上面单独查过），不能被下面的「糖尿病」拦住；
    # 孕前就有的糖尿病（「糖尿病合并妊娠」「1 型糖尿病」）照样拦。
    text = re.sub(r"妊娠期?糖尿病|GDM", "", mem.note + " " + mem.name, flags=re.I)
    for word, why in (("高血压", "高血压"), ("肾病", "肾脏病"), ("痛风", "痛风"), ("糖尿病", "糖尿病"),
                      ("双胎", "双胎"), ("双胞胎", "双胎"), ("三高", "三高")):
        if word in text:
            raise UserError(f"家里有人有{why}：这类情况要按医生或营养科的方案吃，这个工具不排。"
                            "把医生给的每餐主食量告诉营养科调整更稳妥。")


# ---------------------------------------------------------------- 目标

def bmi_of(mem: Member) -> float:
    return mem.weight / (mem.height / 100) ** 2


def eer(sex: str, age: int, act: str) -> float:
    t = data().targets["能量"]
    table = t["儿童"] if age < 18 else t["成人"]
    row = table[-1]
    for r in table:
        if age >= r["起"]:
            row = r
    i = {"轻": 0, "中": 1, "重": 2}[act]
    return float(row[sex][i])


def protein_rni(sex: str, age: int) -> float:
    t = data().targets["蛋白质"]
    if age >= 18:
        return float(t["成人"][sex])
    row = t["儿童"][-1]
    for r in t["儿童"]:
        if age >= r["起"]:
            row = r
    return float(row[sex])


def micro_rni(mem: Member) -> dict:
    t = data().targets["微量营养素"]
    out = dict(t["成人"][mem.sex])
    if mem.sex == "女" and mem.age >= 50:
        out["铁"] = t["50岁以上女"]["铁"]
    if mem.age < 18:
        for r in t["儿童"]:
            if mem.age >= r["起"]:
                d = dict(out)
                for k in ("钙", "铁"):
                    if k in r:
                        d[k] = r[k]
                if "女铁" in r and mem.sex == "女":
                    d["铁"] = r["女铁"]
                out = d
    if mem.stage in t["孕期哺乳"]:
        out.update(t["孕期哺乳"][mem.stage])
    return out


def food_table(kcal: float) -> dict:
    """2022 版膳食指南不同能量水平的食物量，按能量线性插值。"""
    t = data().targets["食物量"]
    lv = t["档"]
    k = max(lv[0], min(lv[-1], kcal))
    hi = next((i for i, v in enumerate(lv) if v >= k), len(lv) - 1)
    lo = max(0, hi - 1)
    if lv[hi] == lv[lo]:
        w = 0.0
    else:
        w = (k - lv[lo]) / (lv[hi] - lv[lo])
    def get(key):
        a, b = t[key][lo], t[key][hi]
        return a + (b - a) * w
    return {k2: get(k2) for k2 in ("谷物", "全谷杂豆", "薯类", "蔬菜", "水果", "畜禽肉", "蛋", "鱼虾",
                                   "奶", "大豆", "坚果", "油", "盐")}


def pregnancy_food(stage: str) -> dict:
    t = data().targets["孕期哺乳食物量"]
    row = t.get(stage)
    if not row:
        return {}
    return {k: (v[0] + v[1]) / 2 for k, v in row.items()}


# 每克食物大概多少千卡，只用来把孕期食物量表折成能量，不用来算菜。
FOOD_KCAL = {"谷物": 3.46, "全谷杂豆": 3.5, "薯类": 0.75, "蔬菜": 0.22, "水果": 0.52,
             "畜禽肉": 1.9, "鱼虾": 1.2, "蛋": 1.44, "奶": 0.6, "大豆": 3.5, "坚果": 6.0, "油": 9.0}
# 这几种不跟着能量缩：指南给的是底线（奶 300～500、蛋 50、大豆、坚果、蔬菜水果），
# 缩下去就变成「控糖低血糖饮食」了。
NO_SCALE = ("蔬菜", "水果", "蛋", "奶", "大豆", "坚果", "盐")


def scale_food(groups: dict, kcal: float) -> dict:
    """孕期食物量表按能量档给的固定值，折合出来比目标高出两三百千卡。

    妈妈的预算是按理想体重、控糖定下来的 1880 千卡，表却是照 2000 千卡上下排的，
    照表排就永远「能量够了但谷薯鱼虾还差两成」，份量求解器怎么调都补不上。
    所以主食用量按比例缩，奶蛋蔬菜水果这些底线不动。
    """
    total = sum(groups.get(k, 0.0) * FOOD_KCAL[k] for k in FOOD_KCAL)
    if total <= 0 or kcal <= 0:
        return dict(groups)
    r = min(1.0, kcal / total)
    out = dict(groups)
    for k in FOOD_KCAL:
        if k not in out or k in NO_SCALE:
            continue
        out[k] = out[k] * r
    return out


def set_targets(fam: Family) -> None:
    for mem in fam.members:
        if mem.profile == "不在范围":
            continue
        mem.bound = _bound_of(mem)
        base = eer(mem.sex, mem.age, mem.act)
        if mem.stage in ("孕中期", "孕晚期", "哺乳期"):
            base += data().targets["能量"]["孕期哺乳增加"][mem.stage]
        kcal = base
        if mem.gdm:
            kcal = _gdm_kcal(mem)
        if mem.loss:
            t = data().targets["减脂"]
            kcal = base * (1 - (t["缺口"][0] + t["缺口"][1]) / 2)
            kcal = max(t["最低能量"][mem.sex], kcal)
        if mem.doctor_kcal:
            kcal = mem.doctor_kcal
        kcal = round(kcal / 10) * 10
        mem.kcal = float(kcal)

        prot = protein_rni(mem.sex, mem.age)
        if mem.stage in ("孕中期", "孕晚期", "哺乳期"):
            prot += data().targets["蛋白质"]["孕期哺乳增加"][mem.stage]
        if mem.loss:
            prot = max(prot, data().targets["减脂"]["蛋白质每公斤最少"] * mem.weight)
        mem.protein = max(prot, kcal * 0.13 / 4)
        mem.fat_hi = kcal * (0.30 if (mem.loss or mem.gdm) else 0.33) / 9

        if mem.gdm:
            g = data().targets["妊娠糖尿病"]
            mem.carb_lo = g["碳水最少克"]
        else:
            mem.carb_lo = 0.0

        groups = food_table(kcal)
        pf = pregnancy_food(mem.stage) if mem.stage in ("孕早期", "孕中期", "孕晚期", "哺乳期") else {}
        if pf:
            groups.update({k: v for k, v in scale_food(pf, kcal).items() if k in groups})
        mem.groups = {
            "谷薯": groups["谷物"] + groups["薯类"],
            "全谷": groups["全谷杂豆"] * 0.6,
            "蔬菜": groups["蔬菜"],
            "深色蔬菜": groups["蔬菜"] * data().targets["食物量"]["深色蔬菜占比"],
            "水果": groups["水果"],
            "畜禽肉": groups["畜禽肉"],
            "鱼虾": groups["鱼虾"],
            "蛋": groups["蛋"],
            "奶": groups["奶"],
            "大豆": groups["大豆"],
            "坚果": groups["坚果"],
        }
        if fam.veg == "全素":
            mem.groups["畜禽肉"] = 0.0
            mem.groups["鱼虾"] = 0.0
            mem.groups["蛋"] = 0.0
            mem.groups["奶"] = 0.0
        elif fam.veg == "蛋奶素":
            mem.groups["畜禽肉"] = 0.0
            mem.groups["鱼虾"] = 0.0
        mem.profile = _profile_name(mem)


def _profile_name(mem: Member) -> str:
    bits = [mem.stage if mem.stage != "普通" else ("成年人" if mem.age >= 18 else f"{mem.age} 岁")]
    if mem.postpartum >= 0 and mem.postpartum <= 42 and mem.stage == "哺乳期":
        bits.append(f"产后 {mem.postpartum} 天" if mem.postpartum else "月子")
    if mem.gdm:
        bits.append("妊娠糖尿病")
    if mem.loss:
        bits.append("减脂")
    return "，".join(bits)


def _bound_of(mem: Member) -> float:
    """体型系数：吃得多的菜量也大。按 2000 kcal 左右为 1。"""
    if mem.profile == "不在范围":
        return 0.4
    if mem.gdm:
        kcal = _gdm_kcal(mem)
    else:
        kcal = eer(mem.sex, mem.age, mem.act)
        if mem.stage in ("孕中期", "孕晚期", "哺乳期"):
            kcal += data().targets["能量"]["孕期哺乳增加"][mem.stage]
        if mem.loss:
            kcal *= 0.85
    return max(0.45, min(1.5, kcal / 2000))


def _gdm_kcal(mem: Member) -> float:
    g = data().targets["妊娠糖尿病"]
    bmi = (mem.pre_weight or mem.weight) / (mem.height / 100) ** 2
    per_kg = next(r["kcal"] for r in g["每公斤理想体重kcal"] if r["BMI下"] <= bmi < r["BMI上"])
    ideal = mem.height - 105
    kcal = ideal * (per_kg[0] + per_kg[1]) / 2
    lo = g["最低能量"]["孕早期"] if mem.stage == "孕早期" else g["最低能量"]["孕中晚期"]
    return float(max(lo, min(g["最高能量"], kcal)))


def meal_frac(mem: Member) -> dict:
    """一天的能量怎么分到各餐。"""
    if mem.gdm:
        return dict(data().targets["妊娠糖尿病"]["分餐"])
    tab = data().targets["分餐"]
    if mem.stage in ("孕早期", "孕中期", "孕晚期", "备孕", "哺乳期"):
        return dict(tab["孕期哺乳"])
    if mem.age < 18:
        return dict(tab["儿童"])
    # 下午加餐要装下一天的水果和一份奶，200 克水果加一杯酸奶就有一百七八十千卡；
    # 只给 6% 的话求解器为了能量把水果压到 60 克的下限，一周水果只有三成。
    return dict(tab["成年人"])


MEAL_ROWS = {
    "早餐": ("谷薯", "全谷", "蔬菜", "深色蔬菜", "水果", "蛋", "奶", "大豆", "坚果"),
    "午餐": GUIDE_ROWS, "晚餐": GUIDE_ROWS,
    "上午加餐": ("水果", "奶", "坚果"),
    "下午加餐": ("水果", "奶", "坚果"),
    "睡前加餐": ("水果", "奶", "坚果"),
}


SNACK_CAP = {"水果": 250.0, "奶": 200.0, "坚果": 12.0, "大豆": 20.0}
# 奶、水果、蛋、坚果按能量比例拆根本拆不出来：一天 400 克奶，早餐按 0.13 只有 52 克，
# 加餐按 0.08 只有 32 克，而一杯奶就是 200～250 克。这几类按实际吃法分，班底固定。
GROUP_SPLIT = {
    "奶": {"早餐": 0.45, "下午加餐": 0.35, "睡前加餐": 0.20},
    "水果": {"早餐": 0.35, "上午加餐": 0.40, "下午加餐": 0.25},
    "蛋": {"早餐": 1.0},
    "坚果": {"早餐": 0.45, "下午加餐": 0.55},
    # 蔬菜按能量比例拆，晚餐只分到 135 克，一道炒青菜就超标，求解器只好把整桌的份量往下压，
    # 结果一顿晚饭只有 400 千卡。蔬菜本来就是中午晚上吃得多，早餐只有一点小菜。
    "蔬菜": {"早餐": 0.10, "午餐": 0.45, "晚餐": 0.45},
    "深色蔬菜": {"早餐": 0.10, "午餐": 0.45, "晚餐": 0.45},
}


# 一格菜能供上哪些行。早餐只有主食、蛋、奶、蔬菜四个格，水果、大豆、坚果分给它就永远吃不到。
ROLE_ROWS = {
    "主食": ("谷薯", "全谷"), "主食加餐": ("谷薯", "全谷"), "蛋": ("蛋", "畜禽肉"),
    "奶": ("奶",), "豆": ("大豆",), "水果": ("水果",),
    "加餐": ("奶", "坚果", "大豆", "水果"),
    "荤": ("畜禽肉", "鱼虾"), "半荤": ("畜禽肉", "鱼虾", "蔬菜", "大豆"),
    "素": ("蔬菜", "大豆"), "汤": ("蔬菜", "畜禽肉", "鱼虾", "蛋", "大豆"),
}


def _carried(row: str, meal: str, mem: Member) -> bool:
    """这一餐真的能供上这一行吗：既要是这一餐该吃的，也要有对应的菜格。

    不筛的话，一天的谷薯只摊到 73%、鱼虾只摊到 60%，分给没有这一格的那几餐就凭空少掉，
    求解器怎么调都欠着，而报告里又按一天的数算百分比——糖妈的能量因此老是差五六个点。
    问一句「这餐有没有这个格」，剩下的餐里归一，各餐目标加起来正好是一天的量。
    """
    if row not in MEAL_ROWS.get(meal, GUIDE_ROWS):
        return False
    roles = _roles_for(meal, 1, "普通")
    if meal == "晚餐" and _milk_role(meal, [mem], [0]):
        roles = list(roles) + ["奶"]
    return any(row in ROLE_ROWS.get(r, ()) for r in roles)


def _split_shares(mem: Member) -> dict:
    """上面那张表按这个人真的吃的餐、真的有这一格的餐重新归一。

    不排上午加餐的，水果就只分给早餐和下午加餐。
    """
    eats = {m: f for m, f in meal_frac(mem).items() if f > 0}
    out = {}
    for k in GUIDE_ROWS:
        part = GROUP_SPLIT.get(k, eats)
        use = {m: v for m, v in part.items() if m in eats and _carried(k, m, mem)}
        tot = sum(use.values())
        out[k] = {m: v / tot for m, v in use.items()} if tot > 0 else {}
    return out
# 这几类一天里会被好几餐分别吃，只看一餐各自达标就一整天累超；所以要跨餐记账，按剩余量封顶。
SCARCE_ROWS = ("水果", "坚果", "蛋", "全谷", "大豆", "奶")
# 一周「鱼虾 2～3 次」里的一次，是指真吃到一份鱼或虾。少于这个克数的只算配菜，不计数。
SEA_ONCE_G = 40.0
VEG_ROWS = ("蔬菜", "深色蔬菜")
# 一次坐下吃得下的量（克）。名额紧的那几类按「今天还剩多少」和它取小的；其余只当单顿上限，
# 不然一锅汤能盛出 600 克，把一天的蔬菜指标一次吃光。
SIT_CAP = {"水果": 250.0, "坚果": 15.0, "蛋": 60.0, "全谷": 150.0, "大豆": 60.0, "奶": 300.0,
           "蔬菜": 350.0, "畜禽肉": 150.0, "鱼虾": 150.0, "谷薯": 300.0}


def meal_targets(mem: Member, meal: str) -> dict:
    """某一餐要吃到多少（按分餐比例拆一天的数）。加餐只盯加餐吃得下的那几类。

    加餐按比例拆出来只有几十克，跟一个苹果的实际份量差一个数量级，会一路把水果和坚果推爆，
    所以加餐的组目标取「比例那份」和「一份的量」里小的那个。
    """
    got = mem.memo.get(meal)
    if got is None:
        got = mem.memo[meal] = _meal_targets(mem, meal)
    return dict(got)


def _meal_targets(mem: Member, meal: str) -> dict:
    f = meal_frac(mem).get(meal, 0.0)
    keep = MEAL_ROWS.get(meal, GUIDE_ROWS)
    snack = meal.endswith("加餐")
    div = _split_shares(mem)
    out = {"能量": mem.kcal * f}
    for k, v in mem.groups.items():
        if k not in keep:
            continue
        want = v * (div[k].get(meal, 0.0) if k in div else f)
        if snack and k in SNACK_CAP:
            want = min(want, SNACK_CAP[k])
        if want > 0:
            out[k] = want
    out["蛋白质"] = mem.protein * f
    out["脂肪"] = mem.fat_hi * f
    if mem.carb_lo:
        out["碳水"] = mem.carb_lo * f
    return out


# ---------------------------------------------------------------- 菜

ROW_OF_GROUP = {
    "谷物": ("谷薯",), "全谷杂豆": ("谷薯", "全谷"), "薯类": ("谷薯",),
    "蔬菜": ("蔬菜",), "水果": ("水果",), "畜禽肉": ("畜禽肉",), "鱼虾": ("鱼虾",),
    "蛋": ("蛋",), "奶": ("奶",), "大豆": ("大豆",), "坚果": ("坚果",),
}
NUT4 = ("能量", "蛋白质", "脂肪", "碳水")
ROW_KEYS = NUT4 + GUIDE_ROWS
SOLID_KINDS = ("蔬菜", "菌藻", "谷物", "全谷", "杂豆", "薯类", "畜肉", "禽肉", "内脏", "鱼", "虾蟹",
               "贝类", "蛋", "奶", "大豆", "坚果", "水果")
LIGHT_CAP = {"主食": 260, "荤": 230, "半荤": 170, "素": 95, "汤": 75, "蛋": 190, "奶": 125,
             "水果": 85, "饮品": 65, "坚果": 720, "其他": 200}
LIGHT_SOY_MIN = 0.1
# 点心：菜库把曲奇、蛋糕、芋泥卷也归在主食或半荤里，不筛的话晚饭主食会是一盘葡萄干曲奇。
DESSERT_NAME = re.compile(r"曲奇|饼干|蛋糕|布丁|慕斯|奶冻|椰奶冻|奶昔|果昔|冰淇淋|雪糕|蛋挞|挞$|司康|甜甜圈|小丸子|"
                          r"麻薯|雪花酥|芋泥|西米|双皮奶|糖水|果冻|马蹄爽|班戟|千层|大福|铜锣烧|马卡龙|"
                          r"泡芙|拿破仑|奶黄|蜜豆|凉糕|绿豆糕|桂花糕|麦芬|派$|麻花|麻叶|油炸糕|水果松|(?<!豆)酥$|爽$|冰$|露$")
# 名字是喝的、糊的，当不了一顿正餐的那碗主食。
DRINK_NAME = re.compile(r"(浆|糊|汁|露|饮|茶|奶|沙拉)$")
HIGH_MERCURY = ("金枪鱼", "吞拿鱼", "鲨鱼", "剑鱼", "旗鱼", "方头鱼")
# 菜库里有些菜的料没写全：「人参公鸡」料里没有人参，「可乐鸡翅」没有可乐，「玉竹乌鸡汤」没有玉竹。
# 只看食材标签拦不住，菜名里带这些字的照样当成含有。
GDM_NAME = re.compile(r"粥|糊|年糕|汤圆|糯米|白面包|吐司|蛋糕|饼干|酥|(?<![无零])糖|蜜|果酱|果汁|甜|"
                      r"可乐|雪碧|奶昔|果昔|话梅")
HERB_NAME = re.compile(r"人参(?!果)|西洋参|花旗参|党参|沙参|太子参|当归|黄芪|玉竹|川芎|红花|鹿茸|阿胶|虫草|"
                       r"天麻|杜仲|益母草|熟地|三七|田七|五指毛桃|土茯苓|龟苓膏|茯苓|罗汉果|决明子|胖大海|金银花|菊花茶")
WINE_NAME = re.compile(r"(?<!料)酒|花雕|绍兴")
MERCURY_NAME = re.compile("|".join(HIGH_MERCURY))


@dataclass(slots=True)
class Dish:
    id: str
    name: str
    method: str
    meals: tuple
    sources: tuple
    cuisines: tuple
    tastes: tuple
    items: tuple
    role: str
    nut: dict          # 每 100 克菜的营养
    col: dict          # 每 1 克菜的营养和食物量（求解用）
    minutes: int
    tags: frozenset
    allergens: frozenset
    risky: tuple       # 孕期要排除的理由，空着就是能排
    box_ok: bool
    light_ok: bool
    gdm_ok: bool
    gdm_staple: bool
    kid_bad: bool
    dessert: bool      # 曲奇、蛋糕、奶冻这类点心：只当加餐，不当正餐里的主食和菜
    meal_staple: bool  # 能当午饭晚饭那碗主食的（米饭、面、包子、杂粮），不是米浆、沙拉、甜点
    price100: float
    liver100: float
    sea100: float
    algae100: float
    soy100: float
    leafy100: float
    kinds: frozenset


def _build_dish(rid: str, name: str, items, method: str, sources=(), cuisines=(), tastes=(),
                meals=()) -> Dish:
    it = tuple((str(n), float(g)) for n, g in items if float(g) > 0)
    nut = {k: 0.0 for k in NUT_KEYS}
    grp = defaultdict(float)
    kind = defaultdict(float)
    tags, alg = set(), set()
    price = leafy = liver = sea = algae = 0.0
    for n, g in it:
        ing = data().ing[n]
        for k in NUT_KEYS:
            nut[k] += ing.nut[k] * g / 100.0
        for row in ROW_OF_GROUP.get(ing.group, ()):
            grp[row] += g * ing.conv
        if ing.dark:
            grp["深色蔬菜"] += g * ing.conv
        tags |= ing.tags
        alg |= ing.allergens
        kind[ing.kind] += g
        if ing.leafy:
            leafy += g
        if ing.tags & {"肝", "血"}:
            liver += g
        if ing.group == "鱼虾":
            sea += g
        if "海藻" in ing.tags:
            algae += g
        if not ing.pantry and ing.unit_g > 0:
            price += g / ing.unit_g * ing.price

    solid = sum(kind[k] for k in SOLID_KINDS) or 1.0

    def sh(*ks) -> float:
        return sum(kind[k] for k in ks) / solid

    meat = sh("畜肉", "禽肉", "内脏", "鱼", "虾蟹", "贝类")
    rich = meat + sh("蛋")
    veg = sh("蔬菜", "菌藻")
    # 按重量算的奶量（每 100 克生料）：一杯奶 200 克，所以 60 克以上的按奶菜算。
    # 只看「奶占固体一半」的话，面包里那 15 克牛奶永远够不上，一天 400 克奶的指标就没菜可排。
    dairy = kind["奶"]
    grain_sh = sum(grp.get(r, 0.0) for r in ("谷薯",)) / 100.0
    staple_name = bool(STAPLE_NAME.search(name))
    if staple_name and not name.endswith("饼") and grain_sh < 0.15:
        # 菜名是「卤肉饭」「鲜虾饺」，用料里却没写米、面皮：能量和主食量都算不准，不排。
        tags.add("用料不全")
    if staple_name and grain_sh >= 0.15:
        # 牛肉面、肉包子、咸粽子按配料比例会被算成荤菜，一顿就排成「米饭 + 牛肉面」。
        # 名字是饭面饺包、主料里又真有米面的，一律当主食。
        role = "主食"
    elif ("汤" in sources and not re.search(r"[粥糊]$", name)) or name.endswith(("汤", "羹", "煲")):
        # 菜库把奶香紫薯糊、黑芝麻山药糊也标成了汤，午饭的汤就成了一碗甜糊糊。
        role = "汤"
    elif ("饮品" in sources or "豆浆" in sources) and sh("坚果") >= 0.15:
        # 核桃豆浆这类每 100 克里有 20 多克坚果，能量是普通豆浆的五倍，
        # 当饮品排的话一份 90 克就抵得上两顿加餐。
        role = "坚果"
    elif dairy >= 60 or sh("奶") >= 0.5:
        # 排到饮品前面：奶昔、香蕉牛奶这些在菜库里标的是饮品，可它们就是加餐该喝的那杯奶。
        role = "奶"
    elif "饮品" in sources or "豆浆" in sources or name.endswith(("粥", "糊")):
        # 粥和糊菜库里大多标的饮品；南瓜牛奶粥这种南瓜多的会被算成素菜，排进午饭当一盘菜。
        role = "饮品"
    elif sh("水果") >= 0.6 or (sh("水果") + sh("奶") >= 0.5 and meat < 0.05):
        # 水果酸奶沙拉、火龙果酸奶杯：以前落到最后当半荤，午饭里一盘「菜」是水果沙拉。
        role = "水果"
    elif sh("坚果") >= 0.5 and nut["能量"] >= 400:
        role = "坚果"
    elif sh("谷物", "全谷", "杂豆", "薯类") >= 0.5 or (sh("谷物", "全谷", "杂豆", "薯类") >= 0.35 and rich < 0.2):
        role = "主食"
    elif sh("蛋") >= 0.35 and meat < 0.2:
        # 水煮蛋、卤鹌鹑蛋这些以前全归荤，结果「蛋」这个角色是空的，早餐就没蛋可排。
        role = "蛋"
    elif rich >= 0.5 or meat >= 0.35:
        role = "荤"
    elif rich >= 0.15:
        role = "半荤"
    elif veg + sh("大豆") >= 0.4:
        role = "素"
    else:
        # 剩下的多是拌花生、凉拌杂菜：一点肉蛋都没有的算素菜，不当半荤。
        role = "素" if rich < 0.05 else "半荤"
    if role in ("素", "半荤", "主食") and re.search(r"(浆|汁)$", name):
        # 菜库没给来源的甜豆浆、芹菜毛豆汁按用料算成了素菜，糙米浆算成了主食：
        # 晚饭一盘「菜」是一杯甜豆浆，第二天还装进带饭盒。名字是浆、汁的都是喝的。
        role = "饮品"
    if role == "主食" and meat >= 0.25 and not STAPLE_NAME.search(name) and not name.endswith("粉"):
        # 粉丝蒸鱿鱼、鸡肉炖土豆：粉丝、土豆算谷薯，按比例归成了主食，晚饭的「主食」是一盘鱿鱼。
        # 名字是饭、面、饼这类的（牛肉饭）还是主食。
        role = "荤" if meat >= 0.35 else "半荤"

    minutes = METHOD_MIN.get(method, 20) + max(0, len(it) - 5) * 3
    if any(n in ("酵母", "泡打粉") for n, _ in it):
        # 发面一小时大半是等它涨起来，人不用守着；只在和面、包、上锅这几步要动手。
        minutes += 20
    if "粥" in sources or method == "凉拌":
        minutes = min(minutes, 15)
    minutes = max(5, minutes)

    why = []
    # 料里没写、菜名里写了的，也记成标签：清真按「酒」筛，孩子按「酒」「药材」筛，都看标签。
    if WINE_NAME.search(name):
        tags.add("酒")
    if HERB_NAME.search(name):
        tags.add("药材")
    if RISKY_NAME.search(name):
        why.append("生的或半熟的")
    if "酒" in tags:
        why.append("含酒")
    if "药材" in tags:
        why.append("含药材")
    if "白果" in tags:
        why.append("含白果")
    if "咖啡因" in tags:
        why.append("含咖啡因")
    if MERCURY_NAME.search(name) or any(any(m in n for m in HIGH_MERCURY) for n, _ in it):
        why.append("含汞高的大型鱼")
    risky = tuple(dict.fromkeys(why))

    # 菜库的调料克数是按比例放大过的（白灼芦笋也写了一成糖），只看糖不准；
    # 没什么菜、肉、蛋又放了一成糖的主食和小吃（糯米凉糕、玉米渣甜饭）才算点心。
    dessert = bool(DESSERT_NAME.search(name)) or (
        kind["糖"] >= 10 and role in ("主食", "半荤") and veg + rich < 0.2)
    meal_staple = (role == "主食" and not dessert and not DRINK_NAME.search(name)
                   and "粥" not in sources and method != "炸"
                   and (bool(STAPLE_NAME.search(name)) or sh("谷物", "全谷", "杂豆") >= 0.4
                        # 薯类当主食只认蒸、煮、烤的整块（蒸红薯、煮玉米）；山药炒木耳是一盘菜。
                        or (sh("薯类") >= 0.6 and method in ("蒸", "煮", "烤"))))

    box_ok = (role in ("荤", "半荤", "素", "主食") and "汤" not in sources and "粥" not in sources
              and method != "炸" and "凉菜" not in sources and leafy / 100.0 <= 0.05
              and method != "凉拌" and "沙拉" not in name and not dessert
              and not risky and "贝类" not in alg and "虾蟹" not in alg
              # 绿叶菜只许点缀（≤ 5%）：说明里写着「绿叶菜不适合隔夜带饭」，原来放到两成，
              # 带饭盒里排进过青椒小白菜，被用户当面指出跟提醒对不上。
              # 鱼也不带：说明里写着「海鲜不适合隔夜带饭」，鱼刺在公司也不好吃。用过一点鱼丸、鱼露的不算。
              and sh("鱼", "虾蟹", "贝类") < 0.05)

    kcal = nut["能量"]
    # 脂肪占能量的比例只看主食和肉菜。素菜、蛋、奶、汤、坚果本身能量低或本来就以脂肪为主：
    # 一盘炒青菜补 5 克油，脂肪就占到六七成，按 35% 卡的话 270 道素菜只剩 22 道，
    # 鸡蛋一道都不剩。这几类只看每 100 克的能量。肉菜补了油以后瘦肉小炒也在四到五成，放到 50%。
    fat_cap = {"主食": 0.35, "荤": 0.50, "半荤": 0.50}.get(role)
    # 豆腐、豆干、千张为主的素菜按半荤的能量上限算：它们是减脂时的蛋白质来源，每 100 克 100～170 千卡，
    # 按素菜的 95 卡的话 38 道含豆制品的素菜只剩 1 道，一个人减脂一周的大豆只到目标的六七成。
    cap = LIGHT_CAP["半荤"] if role == "素" and grp.get("大豆", 0.0) / 100.0 >= LIGHT_SOY_MIN else LIGHT_CAP.get(role, 200)
    light_ok = (kcal <= cap
                and (fat_cap is None or kcal <= 0 or nut["脂肪"] * 9 / kcal <= fat_cap)
                and method not in ("炸", "煎") and "加糖" not in tags and kind["糖"] <= 3)

    gdm_ok = (not GDM_NAME.search(name) and "加糖" not in tags and "黏" not in tags
              and "粥" not in sources and "果汁" not in sources)

    whole = grp["全谷"] / 100.0
    tuber = grp["薯类"] / 100.0 if "薯类" in grp else 0.0
    grain = grp["谷薯"] / 100.0
    gdm_staple = role == "主食" and (whole >= grain * 0.33 or tuber >= 0.5)
    if gdm_staple:
        tags.add("粗粮")

    kid_bad = bool(tags & {"整粒坚果", "多刺", "黏", "白果", "酒"}) or bool(risky)

    col = {r: nut[r] / 100.0 for r in NUT4}
    for r in GUIDE_ROWS:
        col[r] = grp.get(r, 0.0) / 100.0

    return Dish(
        id=rid, name=name, method=method, meals=tuple(meals), sources=tuple(sources),
        cuisines=tuple(cuisines), tastes=tuple(tastes), items=it, role=role, nut=nut, col=col,
        minutes=minutes, tags=frozenset(tags), allergens=frozenset(alg), risky=risky,
        box_ok=box_ok, light_ok=light_ok, gdm_ok=gdm_ok, gdm_staple=gdm_staple, kid_bad=kid_bad,
        dessert=dessert, meal_staple=meal_staple,
        price100=price, liver100=liver, sea100=sea, algae100=algae,
        soy100=kind.get("大豆", 0.0), leafy100=leafy,
        # kind 是 defaultdict，上面 sh() 查过的类别都会留下 0 克的键，只留真用到的：
        # 原来每道菜都「含」肉和鱼，素食一道都排不出来，新鲜度也把每道菜都算成易坏。
        kinds=frozenset(k for k, v in kind.items() if v > 0),
    )


def _synth() -> list:
    """家常的主食、蛋奶、水果这些在菜库里挑不出干净的，用明确的用料补上。"""
    out = []

    def add(name, items, method="合成", src=("合成",), taste=()):
        out.append({"id": f"S{len(out) + 1:03d}", "名": name, "料": items, "法": method,
                    "源": list(src), "系": [], "味": list(taste), "餐": []})

    add("米饭", [["大米", 100]])
    add("杂粮饭", [["大米", 45], ["糙米", 35], ["小米", 20]], src=("合成", "粗粮"))
    add("糙米饭", [["糙米", 100]], src=("合成", "粗粮"))
    add("馒头", [["面粉", 62], ["水", 38]])
    add("全麦馒头", [["全麦面粉", 62], ["水", 38]], src=("合成", "粗粮"))
    add("全麦面包", [["全麦面粉", 62], ["水", 38]], src=("合成", "粗粮"))
    add("面条", [["面粉", 35], ["水", 65]])
    add("蒸红薯", [["红薯", 100]], src=("合成", "粗粮"))
    add("蒸紫薯", [["紫薯", 100]], src=("合成", "粗粮"))
    add("煮玉米", [["玉米", 100]], src=("合成", "粗粮"))
    add("燕麦粥", [["燕麦", 15], ["水", 85]], src=("合成", "粥"))
    add("小米粥", [["小米", 10], ["水", 90]], src=("合成", "粥"))
    add("水煮蛋", [["鸡蛋", 100]])
    add("蒸蛋羹", [["鸡蛋", 85], ["生抽", 2], ["水", 13]])
    add("纯牛奶", [["牛奶", 100]])
    add("无糖酸奶", [["酸奶", 100]])
    add("豆浆", [["豆浆", 100]], src=("合成", "饮品"))
    add("混合坚果", [["核桃", 40], ["腰果", 30], ["杏仁", 30]])
    for f in ("苹果", "橙子", "香蕉", "猕猴桃", "草莓", "梨", "柚子", "蓝莓", "橘子", "葡萄"):
        add(f, [[f, 100]])
    out.append({"id": "S099", "名": "凉拌黄瓜", "料": [["黄瓜", 95], ["蒜", 2], ["醋", 2], ["香油", 1]],
                "法": "凉拌", "源": ["合成", "凉菜"], "系": [], "味": ["咸"], "餐": []})
    out.append({"id": "S100", "名": "清炒时蔬", "料": [["小油菜", 80], ["食用油", 5], ["蒜", 3], ["盐", 1]],
                "法": "炒", "源": ["合成", "热菜"], "系": [], "味": ["咸"], "餐": []})
    for d in out:
        for n, _ in d["料"]:
            if n not in data().ing:
                raise UserError(f"内置菜「{d['名']}」里的「{n}」在食材表里找不到，请检查脚本")
    return out


class Library:
    def __init__(self) -> None:
        self.dishes: list = []
        seen = set()
        for raw in _synth():
            d = _build_dish(raw["id"], raw["名"], raw["料"], raw["法"], raw["源"], raw["系"], raw["味"])
            self.dishes.append(d)
            seen.add(d.name)
        for raw in data().raw:
            if raw["名"] in seen:
                continue
            self.dishes.append(_build_dish(raw["id"], raw["名"], raw["料"], raw["法"],
                                           raw.get("源") or (), raw.get("系") or (), raw.get("味") or ()))
        self.by_name = {d.name: d for d in self.dishes}
        self.by_role: dict = defaultdict(list)
        for d in self.dishes:
            self.by_role[d.role].append(d)
        for v in self.by_role.values():
            v.sort(key=lambda d: d.name)


_L: Library | None = None


def library() -> Library:
    global _L
    if _L is None:
        _L = Library()
    return _L


# ---------------------------------------------------------------- 能不能排

ALLERGEN_WORDS = {
    "牛奶": ("奶",), "奶": ("奶",), "乳": ("奶",), "乳制品": ("奶",),
    "鸡蛋": ("蛋",), "蛋": ("蛋",), "虾": ("虾蟹",), "蟹": ("虾蟹",), "螃蟹": ("虾蟹",),
    "鱼": ("鱼",), "海鲜": ("鱼", "虾蟹", "贝类"), "贝": ("贝类",), "蛤": ("贝类",),
    "花生": ("花生",), "坚果": ("坚果",), "核桃": ("坚果",), "小麦": ("小麦",),
    "面粉": ("小麦",), "麸质": ("小麦",), "大豆": ("大豆",), "芝麻": ("芝麻",),
}


@dataclass
class Filters:
    allergens: frozenset = frozenset()
    avoid: tuple = ()
    halal: bool = False
    veg: str = ""
    pregnant: bool = False
    gdm: bool = False
    small_kid: bool = False
    minor: bool = False
    folk: bool = False
    avoid_dishes: frozenset = frozenset()


def make_filters(fam: Family, avoid=()) -> Filters:
    tags = set()
    for w in fam.allergens:
        hit = ALLERGEN_WORDS.get(w.strip())
        if not hit:
            raise UserError(f"过敏写成这几种之一：{'、'.join(sorted(ALLERGEN_WORDS))}（现在是「{w}」）")
        tags |= set(hit)
    alive = [m for m in fam.members if m.profile != "不在范围"]
    return Filters(
        allergens=frozenset(tags),
        avoid=tuple(str(x).strip() for x in fam.avoid if str(x).strip()),
        halal=fam.halal, veg=fam.veg,
        # 备孕和哺乳期（含月子）也按孕期安全排：酒、汞高的大鱼、药材这几类对她们同样要避开，
        # 生的半熟的少排几道也不碍事。全家吃同一锅，有一个人要避就全家都不排。
        pregnant=any(m.stage in ("备孕", "孕早期", "孕中期", "孕晚期", "哺乳期") for m in alive),
        gdm=any(m.gdm for m in alive),
        small_kid=any(m.age < 6 for m in alive),
        minor=any(m.age < 18 for m in alive),
        folk=fam.folk,
        avoid_dishes=frozenset(str(x).strip() for x in avoid if str(x).strip()),
    )


def _avoid_hit(dish: Dish, words) -> str:
    for w in words:
        if w in dish.name:
            return w
        for n, _ in dish.items:
            if w in n:
                return w
    return ""


def why(dish: Dish, f: Filters) -> str:
    """这道菜为什么不能排；空字符串就是能排。"""
    if dish.name in f.avoid_dishes:
        return "你说了不要这道"
    if "用料不全" in dish.tags:
        return "菜库里这道的用料没写米或面皮，能量和份量算不准"
    hit = _avoid_hit(dish, f.avoid)
    if hit:
        return f"忌口里有「{hit}」"
    bad = dish.allergens & f.allergens
    if bad:
        return f"过敏：含{'、'.join(sorted(bad))}"
    if f.halal and dish.tags & {"猪", "血", "酒", "料酒"}:
        return "清真：含猪肉或酒"
    if f.veg == "全素":
        if dish.kinds & (MEAT | SEA | {"蛋", "奶"}) or "动物调料" in dish.tags:
            return "全素：含动物性食材"
    elif f.veg == "蛋奶素":
        if dish.kinds & (MEAT | SEA) or "动物调料" in dish.tags:
            return "蛋奶素：含肉或水产"
    if f.pregnant and dish.risky:
        return "备孕、孕期和哺乳期不排" + dish.risky[0]
    if f.gdm and not dish.gdm_ok:
        return "妊娠糖尿病不排这种"
    if f.minor and dish.tags & {"药材", "酒"}:
        # 人参、当归这类药材和带酒的菜，膳食指南不建议给孩子吃；全家一锅，有孩子就都不排。
        return "家里有孩子，不排" + ("含药材的菜" if "药材" in dish.tags else "带酒的菜")
    if f.small_kid and dish.kid_bad:
        if dish.risky:
            return "孩子太小"
        if "多刺" in dish.tags:
            return "孩子太小：鱼刺多"
        if "整粒坚果" in dish.tags:
            return "孩子太小：整粒坚果容易呛"
        return "孩子太小"
    if f.folk and "民间" in dish.tags:
        return "民间忌口里有"
    return ""


# ---------------------------------------------------------------- 份量

def _range(role: str, bound: float) -> tuple:
    """这道菜给一个人的克数范围。上下限都按体型系数缩，上限留得宽一点：
    卡得太紧时全家每顿都贴着下限走，一天下来能量只有目标的七成。"""
    lo, hi = ROLE_GRAMS.get(role, (50, 200))
    return max(8.0, lo * max(0.4, bound * 0.8)), hi * max(0.7, bound) * 1.15


_STEPS = (0.0, 0.15, 0.3, 0.5, 0.7, 0.85, 1.0)


def _descend(cost, lim, x) -> list:
    """从这个起点做坐标下降：每个坐标在范围内试几个位置，留下成本最低的。

    成本带单边和封顶（见 _row_err），所以方向导数不可靠，直接按真实成本试。
    cost 是 _Cost：每行的和随一个坐标线性变，试一个位置只重算含这道菜的几行。
    """
    n = len(lim)
    rows, short = cost.rows, cost.short
    for _ in range(5):
        moved = False
        sums, es = cost.sums(x)
        parts = cost.parts(sums)
        best = sum(parts) + cost.short(es)
        for k in range(n):
            lo, hi = lim[k]
            if hi - lo <= 1:
                continue
            xk = x[k]
            hit = cost.hit[k]
            rest = best - cost.short(es) - sum(parts[i] for i, _c in hit)
            base = [(i, c, sums[i] - c * xk) for i, c in hit]
            fast = [(rows[i][0], rows[i][1], cc, b) for i, cc, b in base]
            eck = cost.ec[k]
            ebase = es - eck * xk
            keep, cur = xk, best
            for f in _STEPS:
                v = lo + (hi - lo) * f
                c = rest + short(ebase + eck * v)
                for w, fn, cc, b in fast:
                    c += w * fn(b + cc * v) ** 2
                if c < cur - 1e-12:
                    cur, keep = c, v
            if keep != xk:
                x[k] = keep
                for i, cc, b in base:
                    sums[i] = b + cc * keep
                    parts[i] = cost.part(i, sums[i])
                es = ebase + eck * keep
                best, moved = sum(parts) + cost.short(es), True
        if not moved:
            break
    return x


class _Cost:
    """一个人一顿的成本：各行相对偏差的平方和，加上能量没吃够的罚。
    hit[k] 是第 k 道菜含有的行 [(行号, 每克系数)]，坐标下降时只重算这几行。"""

    def __init__(self, cols, ec, need, mem):
        self.rows = [(w, _err_fn(r, t, mem)) for r, t, w, _cv in cols]
        self.cvs = [cv for _r, _t, _w, cv in cols]
        self.ec, self.need, self.mem = ec, need, mem
        self.hit = [[(i, cv[k]) for i, cv in enumerate(self.cvs) if cv[k] != 0.0] for k in range(len(ec))]

    def part(self, i, got):
        w, f = self.rows[i]
        return w * f(got) ** 2

    def short(self, got):
        need = self.need
        return 8.0 * min(1.0, (need - got) / need) ** 2 if got < need else 0.0

    def sums(self, x):
        sums = []
        for cv in self.cvs:
            got = 0.0
            for c, g in zip(cv, x):
                got += c * g
            sums.append(got)
        es = 0.0
        for c, g in zip(self.ec, x):
            es += c * g
        return sums, es

    def parts(self, sums):
        return [self.part(i, s) for i, s in enumerate(sums)]

    def __call__(self, x):
        sums, es = self.sums(x)
        return sum(self.parts(sums)) + self.short(es)


# 这几类一天里会被好几餐分别吃，只看一餐各自达标就一整天累超；奶和蛋一天也最多就是一两份。


PREG_STAGES = ("备孕", "孕早期", "孕中期", "孕晚期")
LIVER_ONCE_MAX = 50.0


def _solve(dishes, members, remain=None) -> dict:
    """每道菜给每个人分多少克：坐标下降，让食物量和能量尽量贴目标。返回 {成员下标: [克数]}。

    members 是 [(下标, 成员, 这一餐的目标, 这一餐至少要吃到的能量)]。remain 是
    {成员下标: {食物组: 这一餐最多还能吃多少克}}，SCARCE_ROWS 里的几行按它封顶。

    两个方向都得管：只按组封顶，大家会一起往份量下限退，一天下来能量只剩七成；
    所以每顿再加一条能量下限，菜量在范围内往下让的时候先掉够这一顿的饭。
    """
    n = len(dishes)
    out = {}
    for mi, mem, tgt, need in members:
        # 这一桌的菜里根本没有的食物组不算分：一顿午饭追不上水果的指标，否则会被一路往下拉。
        cover = {r for r in GUIDE_ROWS if any(d.col[r] > 0.0005 for d in dishes)}
        cap = {r: float(v) for r, v in (remain or {}).get(mi, {}).items() if r in SCARCE_ROWS}
        tg = dict(tgt)
        for r, v in cap.items():
            if r in tg:
                tg[r] = min(tg[r], max(0.0, v))
        rows = [(r, float(tg[r]), GROUP_WEIGHT.get(r, 1.0)) for r in ROW_KEYS
                if tg.get(r, 0) > 0 and (r not in GUIDE_ROWS or r in cover)]
        if not rows:
            out[mi] = [0.0] * n
            continue
        lim = [_range(d.role, mem.bound) for d in dishes]
        tops = {}
        # 孕期动物血、肝脏一次 20～50 克（膳食指南），一顿里有两道肝菜的平分这 50 克。
        # 不在孕期的也封这个顶：一个人减脂换菜换上五香猪肝，原来一顿分到 125 克。
        livers = [k for k, d in enumerate(dishes) if d.liver100 > 0]
        for k in livers:
            top = LIVER_ONCE_MAX / len(livers) / (dishes[k].liver100 / 100.0)
            lim[k] = (min(lim[k][0], top), min(lim[k][1], top))
            tops[k] = top
        for k, d in enumerate(dishes):
            for r, v in cap.items():
                if d.col[r] > 0.0005:
                    # 封顶只压上限，不把下限顶到上限：这类已经吃满时上限会比下限还低，
                    # 一夹死这道菜就分到 0 克，一整餐跟着空掉。超出的一点交给成本里的 _row_err 罚。
                    lim[k] = (lim[k][0], max(lim[k][0], min(lim[k][1], max(0.0, v) / d.col[r])))

        # 每行的每克系数先取成一列，成本函数里只做乘法累加：这里一天要跑几十万次，取属性很贵。
        cols = [(r, t, w, [d.col[r] for d in dishes]) for r, t, w in rows]
        ec = [d.col["能量"] for d in dishes]
        e_t = float(tg.get("能量", 0.0))
        e_lo = sum(c * lo for c, (lo, _hi) in zip(ec, lim))
        if e_t > 0 and e_lo > e_t * 0.9:
            # 每道菜都盛到最少，这一顿的能量就已经超了（孕妇的加餐一百三十来千卡，配了一碗红枣粥
            # 和一个水果，下限加起来就两百），求解器再怎么调也只能超。把这一顿的下限按比例往下放。
            k = e_t * 0.9 / e_lo
            lim = [(max(5.0, lo * k), hi) for lo, hi in lim]

        cost = _Cost(cols, ec, need, mem)

        # 从几个起点各下降一次，取最好的：单起点容易卡在「把菜量都压到底」的局部最小值。
        starts = [[(lo + hi) / 2 for lo, hi in lim]]
        for frac in (0.2, 0.8):
            starts.append([lo + (hi - lo) * frac for lo, hi in lim])
        best_x, best_c = None, float("inf")
        for x0 in starts:
            x = _descend(cost, lim, list(x0))
            c = cost(x)
            if c < best_c - 1e-12:
                best_x, best_c = x, c
        x = best_x
        got = [max(0.0, round(v / 5.0) * 5.0) for v in x]
        for k, top in tops.items():
            # 按 5 克取整时肝菜往下取：往上取会把 50 克的上限顶到 51、52 克。
            if got[k] > top + 1e-9:
                got[k] = max(0.0, math.floor(top / 5.0) * 5.0)
        out[mi] = got
    return out

# ---------------------------------------------------------------- 菜池

# 和菜库转换时一样：每 100 克菜按做法补多少克油（凉拌放了香油的不补）。
OWN_OIL = {"凉拌": 2, "蒸": 1.5, "炖": 1.5, "煮": 1.5, "卤": 1, "烧": 4, "炒": 5, "烤": 3, "煎": 8, "炸": 12}


def own_dishes(fam: Family) -> tuple:
    """用户自己写的菜。「料」写一锅用多少克，或者每 100 克菜用多少克，都行：
    加起来不在 80～150 克的按比例换算成每 100 克菜。
    返回（能用的菜，写错或没过的 [(菜名, 原因)]）。"""
    good, bad = [], []
    for i, c in enumerate(fam.own, 1):
        if not isinstance(c, dict):
            bad.append((f"第 {i} 道", "每道菜写成 {\"名\": …, \"料\": {…}, \"法\": …}"))
            continue
        name = str(c.get("名") or "").strip()
        if not name:
            bad.append((f"第 {i} 道", "没写「名」"))
            continue
        raw = c.get("料")
        if isinstance(raw, dict):
            raw = list(raw.items())
        if not isinstance(raw, list) or not raw:
            bad.append((name, "「料」要写成 { \"番茄\": 300, \"鸡蛋\": 200 } 这样，写一锅用多少克"))
            continue
        pairs, miss, wrong = [], [], []
        for it in raw:
            if not isinstance(it, (list, tuple)) or len(it) != 2:
                wrong.append(str(it))
                continue
            real = data().find(str(it[0]))
            g = num(it[1], -1)
            if not real:
                miss.append(str(it[0]))
            elif g <= 0:
                wrong.append(f"{it[0]} 的克数「{it[1]}」")
            else:
                pairs.append((real, g))
        if miss:
            bad.append((name, f"这些食材在食材表里找不到：{'、'.join(miss[:6])}"
                              + ("等" if len(miss) > 6 else "") + "，换个常见的写法（例如「西红柿」写成「番茄」）"))
            continue
        if wrong:
            bad.append((name, f"这些克数看不懂：{'、'.join(wrong[:4])}，按克写正数"))
            continue
        total = sum(g for _, g in pairs)
        if not 80 <= total <= 150:
            # 写的是一锅的用量（猪肉 150、青椒 200）：按比例换算成每 100 克菜，不让 AI 自己去除。
            # 实测 AI 自己算，第一次漏了料酒生抽，算出来的比例又改了一遍。
            pairs = [(n, round(g * 100.0 / total, 2)) for n, g in pairs]
            total = sum(g for _, g in pairs)
        method0 = str(c.get("法") or "炒").strip()
        if method0 in OWN_OIL and not any(data().ing[n].kind == "油" for n, _ in pairs):
            # 菜库里没写油的菜按做法补了油，自己的菜也一样补，不然炒菜的能量少算一截。
            pairs.append(("食用油", round(OWN_OIL[method0] * total / 100, 1)))
        method = str(c.get("法") or "炒").strip()
        if method not in METHOD_MIN or method == "合成":
            bad.append((name, f"「法」写成这几种之一：{'、'.join(k for k in METHOD_MIN if k != '合成')}"))
            continue
        src = tuple(str(x).strip() for x in (c.get("源") or []) if str(x).strip())
        tastes = tuple(str(x).strip() for x in (c.get("味") or []) if str(x).strip())
        good.append(_build_dish(f"U{i:02d}", name, pairs, method, src, (), tastes))
    return good, bad


class Pool:
    """按家里的条件先把不能排的筛掉，留下能排的按角色分组。"""

    def __init__(self, fam: Family, f: Filters) -> None:
        self.f = f
        self.by_role = defaultdict(list)
        self.reasons = {}
        mine, self.own_bad = own_dishes(fam)
        # 自己的菜跟菜库重名（小炒肉）时用自己的：用户做的是他那份配方，两道同名的换菜时也分不清。
        own_names = {str(c.get("名") or "").strip() for c in fam.own if isinstance(c, dict)}
        for d in [d for d in library().dishes if d.name not in own_names] + mine:
            bad = why(d, f)
            if bad:
                self.reasons[d.name] = bad
                if d.id.startswith("U"):
                    self.own_bad.append((d.name, bad))
            else:
                self.by_role[d.role].append(d)
        for v in self.by_role.values():
            v.sort(key=lambda d: d.name)

    def get(self, role: str, meal: str = "") -> list:
        ds = self.by_role.get(role, [])
        if not meal:
            return ds
        return [d for d in ds if not d.meals or meal in d.meals]

    def has(self, role: str, meal: str = "") -> bool:
        return bool(self.get(role, meal))


NEED = {
    "主食": ("主食",), "蛋奶": ("蛋", "奶", "饮品"), "蔬果": ("素", "水果"), "蔬菜": ("素",),
    "加餐": ("奶", "坚果", "饮品", "主食加餐"), "水果": ("水果",), "荤": ("荤", "蛋"), "素": ("素",),
    "半荤": ("半荤",), "汤": ("汤",), "豆": ("素",),
}


def _roles_for(meal: str, n: int, veg: str) -> list:
    """一餐排几个菜、什么角色。n 是这一餐吃的人数。"""
    if meal == "早餐":
        return ["主食", "蛋", "奶", "蔬菜"]
    if meal in ("上午加餐", "下午加餐", "睡前加餐"):
        # 加餐只排一道菜的话，一个苹果 70 千卡、一杯豆浆 30 千卡，怎么分都够不到加餐的能量目标，
        # 一天下来就欠两三成。所以加餐一律两道：水果配奶/坚果，睡前再加一小份主食，控糖的睡前不能只有一杯奶。
        if meal == "上午加餐":
            return ["水果", "加餐"]
        if meal == "睡前加餐":
            return ["加餐", "主食加餐"]
        # 坚果单独一格（一小把，8～15 克）：和奶挤在同一格里，挑了奶就没坚果，一周只轮上三四天。
        return ["加餐", "水果", "坚果"]
    out = ["主食", "豆" if veg == "全素" else "荤", "素"]
    if n >= 4:
        out.append("半荤")
    if n >= 6:
        out.append("素")
    if n >= 3:
        out.append("汤")
    return out


def _milk_role(meal: str, members, eaters) -> bool:
    """早餐一份奶不够一天的量（孕妇、孩子要 300～425 克），晚饭再补一个奶或带奶的汤。"""
    if meal != "晚餐":
        return False
    return any(members[mi].groups.get("奶", 0.0) >= 300 for mi in eaters)


def _bonus(d: Dish, fam: Family) -> int:
    b = 0
    if fam.tastes and _taste_hit(d, fam.tastes):
        b -= 2
    if fam.cuisines and (set(d.cuisines) & set(fam.cuisines)):
        b -= 1
    if d.name in {str(c.get("名", "")) for c in fam.own}:
        b -= 5
    return b


def _pick(cands, fam: Family, rng, blocked=(), prefer=None, then=None, last=None):
    """在偏好分最好的那一档里按种子挑一个：既随机又稳定（同一个种子每次一样）。
    then 是第二层偏好：先按 prefer 筛，筛完还有剩的再按 then 筛，哪一层筛空了就不用那一层。
    last 是第三层（少买几样，见 _reuse_pref）。"""
    ok = [d for d in cands if d.name not in blocked]
    for p in (prefer, then, last):
        if p is None:
            continue
        better = [d for d in ok if p(d)]
        if better:
            ok = better
    if not ok:
        return None
    # 不能按（偏好分, 菜名）排好再取前 k 名：没写口味菜系时偏好分全是 0，前 k 名就是菜名
    # 字码最小的几道（「三鲜」「上汤」「丝瓜」），整个菜库只用到开头一小撮，鱼虾、豆制品
    # 能不能排上全看名字。所以在偏好分最好的那一档里按种子随机挑；先按菜名排一遍，
    # 是为了让 Mac 和 Windows 上同一个种子挑出同一道。
    ok.sort(key=lambda d: d.name)
    best = min(_bonus(d, fam) for d in ok)
    tier = [d for d in ok if _bonus(d, fam) == best]
    return tier[rng.randrange(len(tier))]


# ---------------------------------------------------------------- 一天的菜

SOLVE_MEMO_MAX = 60000


class Sitting:
    __slots__ = ("meal", "dishes", "eaters", "grams", "boxed")

    def __init__(self, meal: str, dishes, eaters, boxed: bool = False) -> None:
        self.meal = meal
        self.dishes = tuple(dishes)
        self.eaters = tuple(eaters)
        self.boxed = boxed
        self.grams = {}

    def solve(self, members, remain=None, memo=None) -> None:
        key = None
        if memo is not None:
            key = (self.meal, tuple(d.name for d in self.dishes), self.eaters,
                   tuple((mi, tuple(sorted(remain[mi].items()))) for mi in self.eaters) if remain else None)
            hit = memo.get(key)
            # 菜名一样还要是同一个 Dish 对象（自己的菜可能和菜库重名），对不上就重算。
            if hit is not None and all(a is b for a, b in zip(hit[0], self.dishes)):
                self.grams = {k: dict(v) for k, v in hit[1].items()}
                return
        self._solve(members, remain)
        if key is not None:
            if len(memo) > SOLVE_MEMO_MAX:
                memo.clear()
            memo[key] = (self.dishes, {k: dict(v) for k, v in self.grams.items()})

    def _solve(self, members, remain=None) -> None:
        tg = {}
        for mi in self.eaters:
            m = members[mi]
            t = meal_targets(m, self.meal)
            if remain:
                for k in LIFT_ROWS:
                    # 这一顿有豆腐、有鱼、有水果，就照「今天还差多少」盛一份，不是只盛按比例摊到
                    # 这一顿的那一小口；后面几顿再有，就只剩余下的量（_resit 一路扣着）。
                    if k in t and k in remain[mi]:
                        t[k] = max(t[k], float(remain[mi][k]))
            for k in GUIDE_ROWS:
                if k in t:
                    t[k] = min(t[k], SIT_CAP.get(k, t[k]))
            tg[mi] = t
        # 名额紧的这几类按「今天还剩多少」封顶，早饭水果吃多了，加餐就不会再堆一份。
        # 只封在 _solve 的份量范围上，不动目标：目标一起压下去的话，封顶和压目标叠成两层。
        caps = {mi: {k: v for k, v in remain[mi].items() if k in SCARCE_ROWS}
                for mi in self.eaters} if remain else None
        # 每餐至少要吃到这一餐的能量目标，不留 9 折的余地：留了以后每顿少一点，七天下来的
        # 实测能量就系统性压在九成上下（孩子尤其明显），而报告里的百分比是拿全天目标比的。
        rows = [(mi, members[mi], tg[mi], float(tg[mi].get("能量", 0.0))) for mi in self.eaters]
        got = _solve(list(self.dishes), rows, caps)
        self.grams = {}
        for n, d in enumerate(self.dishes):
            self.grams[d.name] = {mi: got.get(mi, [0.0] * len(self.dishes))[n] for mi in self.eaters}


class Day:
    __slots__ = ("date", "index", "sits", "score")

    def __init__(self, date, index: int) -> None:
        self.date = date
        self.index = index
        self.sits = []
        self.score = 0.0

    def menu(self) -> dict:
        out = {}
        for s in self.sits:
            out.setdefault(s.meal, [])
            for d in s.dishes:
                if d.name not in out[s.meal]:
                    out[s.meal].append(d.name)
        return out

    def cloned(self) -> "Day":
        c = Day(self.date, self.index)
        c.score = self.score
        for s in self.sits:
            n = Sitting(s.meal, s.dishes, s.eaters, s.boxed)
            n.grams = {k: dict(v) for k, v in s.grams.items()}
            c.sits.append(n)
        return c


def _eats(fam: Family, mi: int, meal: str, weekday: int) -> bool:
    """这个人这天这一顿要不要排。工作日的三顿正餐里不在家吃的不排，只有带饭的人中午吃前一天晚饭
    多做的那份；周末三顿都排；加餐照排（水果、牛奶带着走就行）。"""
    m = fam.members[mi]
    if m.profile == "不在范围" or meal_frac(m).get(meal, 0.0) <= 0:
        return False
    if weekday < 5 and meal in MAIN_MEALS and meal not in (m.home or MAIN_MEALS):
        return meal == "午餐" and weekday in m.box
    return True


def _share(fam: Family, mi: int, days) -> float:
    """这几天里排到的几顿占全天能量的份额，按天累加。全在家吃时就是天数；
    有一顿在外面吃，目标也只算排到的这几顿，不然报告里永远「能量只有六成」。"""
    fr = meal_frac(fam.members[mi])
    return sum(v for d in days for meal, v in fr.items() if _eats(fam, mi, meal, d.date.weekday()))


def _eaters(fam: Family, meal: str, weekday: int) -> list:
    return [mi for mi in range(len(fam.members)) if _eats(fam, mi, meal, weekday)]


# 带饭盒里放一个主食、一个荤（或半荤）、一个素菜，都从前一天晚饭里挑适合带饭的。
BOX_PARTS = (("主食",), ("荤", "半荤"), ("素",))


def _box_pick(dinner) -> tuple:
    out = []
    for roles in BOX_PARTS:
        for d in dinner.dishes:
            if d.box_ok and d.role in roles and d not in out:
                out.append(d)
                break
    return tuple(out)


def _box_missing(day) -> int:
    """带饭盒里主食、荤、素缺了几样。"""
    bs = [s for s in day.sits if s.boxed]
    if not bs:
        return len(BOX_PARTS)
    return sum(1 for roles in BOX_PARTS if not any(d.role in roles for d in bs[0].dishes))


def _box_of(fam: Family, weekday: int) -> list:
    return [mi for mi, m in enumerate(fam.members)
            if m.profile != "不在范围" and weekday in m.box and meal_frac(m).get("午餐", 0) > 0]


def _fill_day(fam, pool, f, rng, date, index, weekday, prev, blocked, boxers,
              want=frozenset(), seen=None) -> Day:
    """blocked 只放午餐晚餐吃过的菜：计划里「7 天不重样」管的是这两顿。

    早饭和加餐天天吃同样的牛奶、鸡蛋、苹果才算正常，而且菜库里奶只有十几样，
    把早饭加餐也锁进一周不重复，奶必然在第三天就吃完，只能把份量压到最低。
    """
    day = Day(date, index)
    # 同一天里也不重样：早饭的「蔬菜」和晚饭的素菜都从素菜里挑，不挡的话早晚各一盘炒香干。
    today = set()
    for meal in MEALS:
        eat = _eaters(fam, meal, weekday)
        if not eat:
            continue
        # 早饭和加餐允许一周内重复，但同一天里不重复，所以这里给一个每顿新建的集合，
        # 而不是共享那个整周累积的。午饭晚饭用整周的 blocked，再挡上今天已经排过的。
        lock = blocked if meal in ("午餐", "晚餐") else set()
        n0 = len(day.sits)
        if meal == "午餐" and prev is not None:
            din = [s for s in prev.sits if s.meal == "晚餐"]
            box_src = list(_box_pick(din[0])) if din else []
            if boxers and box_src:
                day.sits.append(Sitting("午餐", box_src, boxers, True))
            home = [mi for mi in eat if mi not in boxers]
            if home:
                blocked |= {d.name for d in box_src}
                excl = blocked | today
                day.sits.append(_fill_one(fam, pool, f, rng, "午餐", home, excl,
                                          want_box=False, weekday=weekday, want=want, index=index,
                                          seen=seen))
        elif meal in ("午餐", "晚餐"):
            # 晚饭多做的那份是第二天中午带的，看的是明天谁带饭，不是今天。
            nxt = bool(_box_of(fam, (weekday + 1) % 7)) if meal == "晚餐" else False
            # 第一天没有前一晚多做的，带饭的人这顿只能早上现做带走：一样挑适合带饭的菜。
            if meal == "午餐" and prev is None and boxers:
                nxt = True
            day.sits.append(_fill_one(fam, pool, f, rng, meal, eat, lock | today,
                                      want_box=nxt, weekday=weekday, want=want, index=index,
                                      seen=seen))
        else:
            day.sits.append(_fill_one(fam, pool, f, rng, meal, eat, lock | today,
                                      want_box=False, weekday=weekday, want=want, index=index,
                                      seen=seen))
        got = {d.name for s in day.sits[n0:] for d in s.dishes}
        today |= got
        if meal in ("午餐", "晚餐"):
            blocked |= got
        # 同一种主料今天已经两道了，后面几顿（多半是加餐）就不再挑它：搜索不换加餐，只能在这里挡。
        mains = Counter(_main_of(d) for s in day.sits for d in s.dishes if d.role not in MAIN_FREE_ROLES)
        for m, n in mains.items():
            if m and n >= DAY_MAIN_MAX:
                today |= _main_index().get(m, set())
    day.sits = [s for s in day.sits if s.dishes]
    _resit(day, fam)
    return day


def _resit(day: Day, fam) -> None:
    """按时间顺序给每顿分份量，每组食物扣着「今天还剩多少」走：早饭水果吃多了，加餐就不会再堆一份。"""
    left = {mi: dict(fam.members[mi].groups) for mi in range(len(fam.members))}
    if any(m.gdm for m in fam.members):
        # 家里有人妊娠糖尿病时全家主食都是杂粮，全谷再按一天的目标封顶，第二顿以后的杂粮饭
        # 全被压到下限，能量只剩八成多（孩子的全谷目标是 0，一顿都盛不满）。膳食指南给成人的
        # 全谷物和杂豆是一天 50～150 克，吃到上限也没问题，所以这种家里全谷不封顶。
        for v in left.values():
            v.pop("全谷", None)
    for s in day.sits:
        s.solve(fam.members, left, fam.solve_memo)
        for d in s.dishes:
            for mi, g in s.grams.get(d.name, {}).items():
                if g <= 0:
                    continue
                for k in GUIDE_ROWS:
                    if k in left[mi]:
                        left[mi][k] -= d.col[k] * g


def _dark_pref(d: Dish) -> bool:
    return d.col["深色蔬菜"] > 0.05


def _and(a, b):
    if a is None:
        return b
    return lambda d: a(d) and b(d)


EGG_BRK_MIN = 0.6


def _pref_for(fam, f, role, meal, want_box, weekday, want, index, need_milk, loss,
              preg_eat=False):
    """这一格挑菜时偏向什么。选菜和局部搜索换菜共用，不然搜索那一步只会让份量更贴，菜一直不换。"""
    prefer = None
    if role == "主食":
        if f.gdm:
            prefer = lambda d: d.gdm_staple
        # 主食这一格平常就把杂粮往前提。挂到 want 上不行：want 是排到当天才算的，
        # 而主食一天只排两三顿，等它算出来已经没几格可填，七天下来的全谷只能靠搜索碰运气。
        if meal in ("早餐", "午餐", "晚餐"):
            prefer = _and(prefer, lambda d: d.col["全谷"] > 0.05)
    elif role == "加餐" and need_milk:
        # 加餐这一格把奶、坚果、饮品混在一起挑。顿顿都挑奶的话牛奶够了，坚果却一口没有；
        # 所以上午那顿留给坚果，下午和睡前补奶——奶的目标本来就主要落在后两顿。
        if "坚果" in want and (meal == "上午加餐" or index % 2 == 0):
            prefer = lambda d: d.col["坚果"] > 0.05
        elif meal == "上午加餐":
            prefer = lambda d: d.col["坚果"] > 0.2 or d.col["大豆"] > 0.2
        else:
            prefer = lambda d: d.col["奶"] > 0.5
    elif role == "奶":
        # 早饭这一格挑到奶昔（含奶三成）、甜酸奶，同样一份分到 240 克只有七十来克奶，
        # 孩子一天要 425 克就一直差着一整杯。有人奶吃得少时只挑真奶，够了再放开。
        if "奶" in want:
            prefer = lambda d: d.col["奶"] > 0.85
    elif role == "蛋" and meal == "早餐":
        # 早饭这一格是「一个鸡蛋」。蛋菜里鸡蛋只占三四成的（青椒炒鸡蛋、桂花蒸糕）也归在蛋里，
        # 一份分到四十来克只有十几克蛋，孕妇一周的蛋只到六七成。
        prefer = lambda d: d.col["蛋"] >= EGG_BRK_MIN
    elif role in ("汤", "素") and "海藻" in want and preg_eat and meal in ("午餐", "晚餐"):
        prefer = lambda d: d.algae100 > 0
    elif role in ("荤", "半荤") and "肝血" in want and preg_eat:
        # 肝血一周一次就够，排在孕妇不吃的那顿等于没排，所以只在这顿有孕妇吃时才偏向肝菜。
        prefer = lambda d: d.liver100 > 0
    elif role == "水果":
        # 水果这一格先挑整个的水果。拔丝香蕉、菠萝派、鲜橙蒸蛋也归在水果里，
        # 早饭配一个「苹果面点」不是想要的那份水果，还多出油和糖。
        prefer = lambda d: d.col["水果"] > 0.85
    elif role == "荤" and "鱼虾" in want:
        # 鱼虾全落在荤这一格。一周要吃两三次，一次要真有一份（见 SEA_ONCE_G），
        # 光让份量求解器去凑，会排出汤里飘几片虾仁的样子。
        prefer = lambda d: d.sea100 > 5
    elif role == "荤" and "畜禽肉" in want:
        # 荤菜这一格蛋菜也能放，预算紧时鸡蛋便宜，一路排下来全是蒸蛋，肉一周只有一两百克。
        prefer = lambda d: d.col["畜禽肉"] > 0.2
    elif role in ("素", "蔬菜") and (meal in ("早餐", "午餐") or (meal == "晚餐" and want_box)) and (
            "大豆" in want or (meal == "早餐") == (index % 2 == 0)):
        # 只等 want 报「落下了」再补太晚：第一天 want 是空的，素菜里含豆制品的又只有一成，
        # 头两天一口豆腐没有，后面怎么补都差着。所以每天轮一格（单日早饭、双日午饭）先排豆制品。
        # 大豆一天要一两份。素菜这一格挑豆制品，晚餐那格留给深色叶菜。
        # 早餐那格叫「蔬菜」（取的也是素菜），漏掉它的话早饭从来不排豆腐、豆干。
        prefer = lambda d: d.col["大豆"] > 0.05
    elif role == "素" and meal in ("午餐", "晚餐"):
        prefer = _dark_pref
    elif f.gdm and role in ("主食", "素", "半荤"):
        prefer = lambda d: d.gdm_ok
    elif loss:
        prefer = lambda d: d.light_ok
    return prefer


def _fill_one(fam, pool, f, rng, meal, eaters, blocked: set, want_box: bool, weekday: int = 0,
              want=frozenset(), index: int = 0, seen=None) -> Sitting:
    if not eaters:
        # 这顿没人吃（比如中午全带饭了），别排菜：排出来的菜没人分份量，菜单上会多一行空午餐。
        return Sitting(meal, (), eaters)
    ds = []
    roles = _roles_for(meal, len(eaters), fam.veg)
    if _milk_role(meal, fam.members, eaters):
        roles = roles + ["奶"]
    if meal == "早餐" and any("上午加餐" not in meal_frac(fam.members[mi]) for mi in eaters):
        # 没有上午加餐的人（孩子、普通成年人），水果只能靠下午那一顿，一份最多两百来克，
        # 一天 250～300 克的水果就总差一截。早饭配一个水果，跟膳食指南「早餐有蔬果」也对得上。
        roles = roles + ["水果"]
    for role in roles:
        cands = []
        for real in NEED.get(role, (role,)):
            cands.extend(pool.get(real, meal))
        if not cands and role == "主食加餐":
            # 加餐吃的主食就是普通的包子、馒头、面包，菜库里没有专给加餐的，就按主食的菜给一小份。
            cands = list(pool.by_role.get("主食", ()))
        if not cands:
            continue
        cands = _slot_ok(cands, meal, role)
        if f.gdm and role in ("主食", "主食加餐"):
            # 加餐那份主食也是主食：不筛的话睡前加餐会排到一碗白面条。
            cands = [d for d in cands if d.gdm_staple] or cands
        if want_box and role in ("主食", "荤", "半荤", "素"):
            # 第二天要带饭的晚饭，主食、荤、素都得能带。只当偏好的话会被鱼虾、深色蔬菜那几条
            # 偏好盖掉，带饭盒里只剩一个奶黄包。
            cands = [d for d in cands if d.box_ok] or cands
        if weekday < 5 and meal in ("早餐", "晚餐") and fam.cook_min:
            # 工作日的早晚两顿卡在「最费时那道菜」上，超过限时的菜先筛掉，筛空了才放开
            # （真排不出来时宁可给一道慢的，也不能空着）。原来是跟鱼虾、豆制品这些偏好「且」在一起，
            # 两条凑不出一道菜时整条偏好作废，限时也跟着没了，五口之家排出过 62 分钟的肉龙。
            limit = fam.cook_min
            cands = [d for d in cands if d.minutes <= limit] or cands
        if meal == "早餐" and seen is not None and role not in BRK_FREE:
            # 早饭的菜一周可以重复，但不能天天同一盘：「少买几样」那层偏好会一直挑不用多买的那道，
            # 一个人减脂实测七天早饭都是金汤鲜虾豆腐。
            cands = [d for d in cands if seen["brk"][d.name] < BRK_SIDE_MAX] or cands
        cands, then = _loss_cut(fam, eaters, cands)
        prefer = _pref_for(fam, f, role, meal, want_box, weekday, want, index,
                           any(fam.members[mi].groups.get("奶", 0.0) >= 300 for mi in eaters),
                           any(m.loss for m in fam.members),
                           any(fam.members[mi].stage in ("备孕", "孕早期", "孕中期", "孕晚期")
                               for mi in eaters))
        last = _reuse_pref(role, seen) if seen is not None else None
        d = _pick(cands, fam, rng, blocked, prefer, then, last)
        if d is not None:
            ds.append(d)
            blocked.add(d.name)
            if d.role not in MAIN_FREE_ROLES:
                # 一顿里不上两样同一种主料的：下午加餐一盘盐焗花生米、一盘炒花生。
                blocked |= _main_index().get(_main_of(d), set())
            if seen is not None:
                seen["items"] |= buy_items(d)
                seen["roles"].setdefault(d.role, set()).add(d.name)
    return Sitting(meal, ds, eaters)


# 少买几样：实测三口之家一周排出 103 样、16 种水果、13 种米面，单子太长，零头也多。
# 水果、奶、坚果这几格一周排够这么多种以后，只从已经买了的里挑（同一天里照样不重样）；
# 其他格挑菜时，偏向「最多只多买一样」的菜。都只是最后一层偏好，筛空了就不用。
REUSE_K = {"水果": 5, "奶": 3, "坚果": 2}
NEW_ITEMS_MAX = 1
# 主食不管：杂粮饭、杂粮馒头本来就要轮着换，管了以后挑来挑去是那几道配菜多的主食，
# 五个样例 × 三个种子里「谷薯少」从 0 条涨到 13 条；不管主食时 ⚠ 条数跟不加这条差不多，样数少两成。
REUSE_SKIP = {"主食", "主食加餐"}
_BUY_CACHE = {}


def buy_items(d) -> frozenset:
    """这道菜要去买的食材（不算常备调料）。"""
    got = _BUY_CACHE.get(d.name)
    if got is None or got[0] is not d:
        ing = data().ing
        got = (d, frozenset(RAW_OF.get(n, n) for n, _p in d.items if n in ing and not ing[n].pantry))
        _BUY_CACHE[d.name] = got
    return got[1]


def _seen_of(days) -> dict:
    seen = {"items": set(), "roles": {}, "brk": _brk_count(days)}
    for d in days:
        for s in d.sits:
            for dish in s.dishes:
                seen["items"] |= buy_items(dish)
                seen["roles"].setdefault(dish.role, set()).add(dish.name)
    return seen


# 早饭的主食、奶、水果天天一样也正常；炒的、蒸的、拌的那几盘一周最多排几次。
BRK_FREE = {"主食", "奶", "饮品", "水果", "加餐", "主食加餐", "坚果"}
BRK_SIDE_MAX = 3
BRK_REPEAT_PEN = 30.0


# 同一种主料一天里最多两道：实测一天排出水煮花生、盐焗花生米、炒花生、鲜花生四样，
# 或者早饭煮鸡蛋、午饭蒸蛋、晚饭鸡蛋卷，午饭晚饭的「荤菜」都是一小块蛋，一天没一口肉。
# 主食和奶天天顿顿有，不算。午饭晚饭顶荤菜位置的蛋菜一天也只算一道。
DAY_MAIN_MAX = 2
DAY_MAIN_PEN = 25.0
MAIN_FREE_ROLES = {"主食", "主食加餐", "奶", "饮品"}


_MAIN_OF: dict = {}


def _main_of(dish):
    k = (dish.id, dish.name, dish.items)
    m = _MAIN_OF.get(k)
    if m is None:
        m = _MAIN_OF[k] = max(dish.items, key=lambda it: (it[1], it[0]))[0] if dish.items else ""
    return m


_MAIN_IDX = None


def _main_index() -> dict:
    global _MAIN_IDX
    if _MAIN_IDX is None:
        _MAIN_IDX = defaultdict(set)
        for d in library().dishes:
            if d.role not in MAIN_FREE_ROLES:
                _MAIN_IDX[_main_of(d)].add(d.name)
    return _MAIN_IDX


def _day_repeat_pen(d) -> float:
    c, egg_mains = Counter(), 0
    for s in d.sits:
        for dish in s.dishes:
            if dish.role in MAIN_FREE_ROLES:
                continue
            m = _main_of(dish)
            if m:
                c[m] += 1
            if s.meal in ("午餐", "晚餐") and dish.role == "蛋":
                egg_mains += 1
    pen = sum(DAY_MAIN_PEN * (n - DAY_MAIN_MAX) for n in c.values() if n > DAY_MAIN_MAX)
    return pen + DAY_MAIN_PEN * max(0, egg_mains - 1)


def _brk_count(days) -> Counter:
    c = Counter()
    for d in days:
        for s in d.sits:
            if s.meal == "早餐":
                for dish in s.dishes:
                    if dish.role not in BRK_FREE:
                        c[dish.name] += 1
    return c


def _reuse_pref(role, seen):
    if role in REUSE_SKIP:
        return None
    items = seen["items"]
    k = REUSE_K.get(role)
    if k is not None and len(seen["roles"].get(role, ())) >= k:
        return lambda d: not (buy_items(d) - items)
    return lambda d: len(buy_items(d) - items) <= NEW_ITEMS_MAX


def _loss_cut(fam: Family, eaters, cands) -> tuple:
    """这一顿吃的人全在减脂（一个人过、两口子都减），只排清淡的菜，筛空了才放开；
    只有一部分人减脂，清淡的菜当第二层偏好（先满足鱼虾、豆制品这些），份量再按人分。
    排菜和搜索换菜都过这一道：只在排菜时偏向的话，搜索会把清淡菜换回自制辣条。"""
    loss = [fam.members[mi].loss for mi in eaters]
    # 用户自己写进来的菜是点名要吃的，不按清淡筛掉，份量照样按减脂的目标分。
    light = lambda d: d.light_ok or d.id.startswith("U")
    if loss and all(loss):
        return [d for d in cands if light(d)] or cands, None
    if any(loss):
        return cands, light
    return cands, None


def _slot_ok(cands, meal: str, role: str) -> list:
    """正餐里不排点心（早饭的主食除外：豆沙包、奶黄包配牛奶本来就是早饭）；
    午饭晚饭那碗主食得是真主食。筛空了就不筛。"""
    if meal in ("早餐", "午餐", "晚餐") and role not in ("奶", "饮品", "水果") and not (
            meal == "早餐" and role == "主食"):
        cands = [d for d in cands if not d.dessert] or cands
    if meal in ("午餐", "晚餐") and role == "奶":
        # 晚饭补的那杯奶：纯牛奶、酸奶，不是奶冻、西米露。
        cands = [d for d in cands if not d.dessert and "加糖" not in d.tags] or cands
    if meal in ("午餐", "晚餐") and role == "主食":
        cands = [d for d in cands if d.meal_staple] or cands
    if meal in ("午餐", "晚餐") and role in ("荤", "蛋"):
        # 红枣核桃糕、枣糕一多半是鸡蛋，归成了蛋；早饭配牛奶可以，晚饭那盘「荤菜」是一块枣糕不行。
        cands = [d for d in cands if not (d.role == "蛋" and d.name.endswith("糕"))] or cands
    if meal == "早餐" and role == "主食":
        # 早饭的主食可以是粥、包子、点心，但得是一碗主食：菜库把魔芋丝、鸡肉炖土豆也归在主食里
        # （魔芋、土豆算薯类），不筛的话早饭的「主食」是一盘凉拌魔芋丝。
        cands = [d for d in cands if d.col["谷薯"] >= 0.3 and (
            d.meal_staple or "粥" in d.sources or "早餐主食" in d.sources or d.dessert)] or cands
    return cands


# ---------------------------------------------------------------- 评分

LUMP_ROWS = {"鱼虾": 2.5, "大豆": 1.0, "坚果": 1.0, "水果": 1.0, "全谷": 1.0, "畜禽肉": 1.0}
# 一顿里有这一类就按「今天还差多少」给目标。全谷、肉顿顿都有，不抬，抬了午饭一顿就吃掉一天的量。
LIFT_ROWS = ("鱼虾", "大豆", "坚果", "水果")


def _row_err(got: float, t: float, r: str, mem: Member) -> float:
    """这一行差了多少。误差封顶在 ±1，小目标（比如一早只该吃 3 克大豆）不会被放大成灾难。"""
    if t <= 0:
        return 0.0
    e = (got - t) / t
    if r == "脂肪" and e < 0:
        return 0.0
    if r == "碳水" and mem.carb_lo:
        e = min(0.0, e)
    if r == "蛋白质" and mem.loss:
        # 减脂的蛋白质每公斤至少 1 克是下限：多了不罚，少了加重罚。按两头一样罚时，
        # 能量一卡紧，求解器就把肉和豆腐一起往下压，一周平均只有目标的九成出头。
        return max(-1.0, min(0.0, e)) * 2.2
    if r == "能量":
        # 能量超了不能和缺了一样封顶：加餐一顿吃出三倍，算下来只跟吃两倍同价，就会往外堆。
        # 妊娠糖尿病的能量是医生按体重算的，超了比缺了要紧：孕期食物量表里奶、蛋、蔬菜那些底线
        # 一路往上推，按两头一样罚时一周平均超出 6%，所以超的那边加重。
        if mem.gdm and e > 0:
            return min(3.0, e * 1.8)
        if e > 0 and mem.stage in ("孕中期", "孕晚期", "哺乳期"):
            # 孕中晚期和哺乳期的奶、蔬菜、鱼禽蛋肉都比平常多一截，食物量全照表吃满，能量就比
            # 目标高八到十个百分点（一天多两百千卡，一个孕期多长好几斤）。超的那边同样加重。
            return min(3.0, e * 1.5)
        return max(-1.0, min(3.0, e))
    if r in LUMP_ROWS and e > 0:
        # 鱼虾、豆制品、水果、坚果、杂粮是「一顿吃一份」的东西，不是顿顿匀着吃一点。
        # 拿这一顿分到的那一小份（午饭的大豆才 5 克多）去比，一份豆腐就算超标，求解器和
        # 搜索都宁可在汤里飘几片虾仁、或者整周不排；没排的那顿又不记账（_covered），
        # 结果一周下来鱼虾、大豆、水果都只有目标的五六成。所以这几类在一顿里吃到一天的量
        # （鱼虾一周两三次，按两天半）都不算超，一天的总量由 _resit 的「今天还剩多少」管着。
        day_t = float(mem.groups.get(r, 0.0)) * LUMP_ROWS[r]
        if got <= max(t, day_t):
            return 0.0
        return min(1.0, (got - max(t, day_t)) / max(t, day_t))
    if r in VEG_ROWS and e > 0:
        # 蔬菜多吃一点不是问题，少吃才是。按别的行那样封到 1.0 的话，求解器宁可把一顿晚饭
        # 压到 400 千卡也不肯让蔬菜超 30%，能量就一直补不上。过量只罚到 0.5 为止。
        return min(0.5, e)
    return max(-1.0, min(1.0, e))


def _err_fn(r: str, t: float, mem: Member):
    """和 _row_err(got, t, r, mem) 一样，只是行和人的分支先判好：份量求解里一顿要算上万次。"""
    if t <= 0:
        return lambda got: 0.0
    if r == "脂肪":
        return lambda got: 0.0 if got < t else min(1.0, (got - t) / t)
    if r == "碳水" and mem.carb_lo:
        return lambda got: max(-1.0, min(0.0, (got - t) / t))
    if r == "蛋白质" and mem.loss:
        return lambda got: max(-1.0, min(0.0, (got - t) / t)) * 2.2
    if r == "能量":
        if mem.gdm:
            up = 1.8
        elif mem.stage in ("孕中期", "孕晚期", "哺乳期"):
            up = 1.5
        else:
            return lambda got: max(-1.0, min(3.0, (got - t) / t))

        def f(got):
            e = (got - t) / t
            return min(3.0, e * up) if e > 0 else max(-1.0, e)
        return f
    if r in LUMP_ROWS:
        top = max(t, float(mem.groups.get(r, 0.0)) * LUMP_ROWS[r])

        def f(got):
            if got > t:
                return 0.0 if got <= top else min(1.0, (got - top) / top)
            return max(-1.0, (got - t) / t)
        return f
    if r in VEG_ROWS:
        return lambda got: min(0.5, (got - t) / t) if got > t else max(-1.0, (got - t) / t)
    return lambda got: max(-1.0, min(1.0, (got - t) / t))


def _covered(s: Sitting) -> set:
    """这一餐的菜里真的含有哪些行。没有的行不算分，否则一顿午饭永远追不上水果的指标。"""
    out = set()
    for d in s.dishes:
        for r in GUIDE_ROWS:
            if d.col[r] > 0.0005:
                out.add(r)
    return out


def _sit_fit(fam: Family, s: Sitting) -> float:
    tot = 0.0
    cover = _covered(s)
    for mi in s.eaters:
        mem = fam.members[mi]
        tgt = meal_targets(mem, s.meal)
        for r in ROW_KEYS:
            t = float(tgt.get(r, 0.0))
            if t <= 0:
                continue
            if r in GUIDE_ROWS and r not in cover:
                continue
            got = 0.0
            for d in s.dishes:
                got += d.col[r] * s.grams.get(d.name, {}).get(mi, 0.0)
            e = _row_err(got, t, r, mem)
            tot += GROUP_WEIGHT.get(r, 1.0) * e * e
    return tot


def meals_of_day(day: Day) -> list:
    return [s for s in day.sits]


def budget_total(fam: Family) -> float:
    """「每人每周预算」是每个人的，买菜清单是全家一周的量，要乘上吃饭的人数才对得上。"""
    if not fam.budget:
        return 0.0
    n = sum(1 for m in fam.members if m.profile != "不在范围")
    return fam.budget * max(1, n)


# 绿叶菜、鲜鱼、贝类买回来两天内吃最好；虾仁多是冻的，耐放，不算。
FRESH_DAYS = 2


def trip_age(fam: Family, index: int, ndays: int) -> int:
    """第 index 天离它那一趟买菜过了几天。分趟和买菜清单的「趟」用同一个算法。"""
    t = max(1, int(fam.trips))
    j = index * t // max(1, ndays)
    return index - (j * ndays + t - 1) // t


def perishable(dish: Dish) -> bool:
    return dish.leafy100 > 2 or bool(dish.kinds & {"鱼", "贝类"})


ITEMS_BASE, ITEMS_PER, ITEMS_PEN = 30, 12, 0.6
FRUIT_KINDS_MAX, FRUIT_KIND_PEN = 8, 6.0
# 孕期一周一次的肝血、海带紫菜，一次没排上罚多少。原来 60：深色蔬菜、畜禽肉进了周评分以后，
# 搜索拿这两条去换肉和菜，四个有孕妇的样例 × 种子 1～5 里有 6 次没排上；150 时 2 次，300 一样。
PREG_MISS_PEN = 150.0
PREG_SOY_DAY_PEN = 40.0


def _week_score(fam: Family, days, shopping) -> tuple:
    fit = 0.0
    for d in days:
        for s in d.sits:
            fit += _sit_fit(fam, s)

    pen = 0.0
    preg = [mi for mi, m in enumerate(fam.members)
            if m.profile != "不在范围" and m.stage in ("备孕", "孕早期", "孕中期", "孕晚期")]
    if preg:
        pr = data().targets["孕期周规则"]
        # 按人记，不按顿记。妈妈工作日中午带饭，五香猪肝要是排在爸爸和孩子的午饭里，
        # 她一口没吃到；按顿记的话分数认为「这周吃过肝了」，搜索就再也不会去换。
        names = {mi: Counter() for mi in preg}
        liver_g = {mi: [] for mi in preg}
        algae = {mi: 0 for mi in preg}
        soy_days = {mi: set() for mi in preg}
        for d in days:
            for s in d.sits:
                for mi in preg:
                    sea_g = 0.0
                    liver = alg = False
                    for dish in s.dishes:
                        g = s.grams.get(dish.name, {}).get(mi, 0.0)
                        if g <= 0:
                            continue
                        if dish.sea100 > 0:
                            sea_g += dish.sea100 / 100.0 * g
                        if dish.algae100 > 0:
                            alg = True
                        if dish.liver100 > 0:
                            liver = True
                            liver_g[mi].append(dish.liver100 / 100.0 * g)
                        if dish.soy100 > 0:
                            soy_days[mi].add(d.index)
                    # 和 _week_checks 用同一个门槛，否则打分和报告说的不是一回事。
                    names[mi]["鱼虾"] += 1 if sea_g >= SEA_ONCE_G else 0
                    names[mi]["肝血"] += 1 if liver else 0
                    algae[mi] += 1 if alg else 0
        for mi in preg:
            mem = fam.members[mi]
            # 罚分跟份量残差（乘 60）同一个量级。原来是 8、10，搜索根本不理，孕妇一周排到三次肝。
            lo = pr["鱼虾最少"]
            n_sea = names[mi]["鱼虾"]
            if n_sea < lo:
                pen += 60.0 * (lo - n_sea)
            llo, lhi = pr["肝血次数"]
            lmax = liver_max(mem)
            n_liv = names[mi]["肝血"]
            if n_liv < llo:
                pen += PREG_MISS_PEN * (llo - n_liv)
            if n_liv > lmax:
                pen += 600.0 * (n_liv - lmax)
            for g in liver_g[mi]:
                if g > pr["肝血每次克"][1]:
                    pen += 8.0
                elif g < pr["肝血每次克"][0]:
                    pen += 2.0
            # 原来是 6：超预算的罚分一压，收尾省钱时把一周唯一的紫菜汤换掉了。跟鱼虾同一个量级。
            if algae[mi] < pr["海藻最少"]:
                pen += PREG_MISS_PEN * (pr["海藻最少"] - algae[mi])
            if len(soy_days[mi]) < pr["大豆最少天数"]:
                pen += PREG_SOY_DAY_PEN * (pr["大豆最少天数"] - len(soy_days[mi]))
    for mi, m in enumerate(fam.members):
        # 不在孕期的人肝血只管不超次数，不要求吃到。
        if m.profile == "不在范围" or mi in preg:
            continue
        over = len(_liver_times(fam, days, mi)) - OTHER_LIVER_MAX
        if over > 0:
            pen += 600.0 * over

    week = set()
    for d in days:
        foods, methods = set(), set()
        for s in d.sits:
            for dish in s.dishes:
                week.add(dish.name)
                methods.add(dish.method)
                for n, _g in dish.items:
                    foods.add(n)
        if len(foods) < 12:
            pen += 2.0 * (12 - len(foods))
        if len(methods) < 3:
            pen += 3.0 * (3 - len(methods))
    if len(week) < 25:
        pen += 1.0 * (25 - len(week))
    for d in days:
        pen += _day_repeat_pen(d)
    for n in _brk_count(days).values():
        if n > BRK_SIDE_MAX:
            pen += BRK_REPEAT_PEN * (n - BRK_SIDE_MAX)
    # 用户自己的菜是点名要吃的：搜索换菜不带偏好，不在分数里记一笔的话，排进去也会被换走。
    # 写错没过检查的那几道一直算缺，每个方案都一样，不影响比较。
    for c in fam.own:
        if isinstance(c, dict) and str(c.get("名") or "").strip() not in week:
            pen += OWN_MISSING_PEN

    # 全谷、大豆、坚果一周下来差多少。单餐评分里这几行没菜就不记账，七天全给白米饭也不扣分，
    # 所以另按整周记一笔，让局部搜索知道换成杂粮饭、豆腐、坚果是往好的方向走。
    # 比的是整周的量：got 是七天累加的克数，拿一天的指标去比，永远是「够了」。
    for mi, mem in enumerate(fam.members):
        if mem.profile == "不在范围":
            continue
        got = _guide_sum(fam, days, mi)
        week_n = _share(fam, mi, days)
        for k in GUIDE_ROWS:
            g, t = _row_have(got, mem, k, week_n)
            if t <= 0:
                continue
            if k in BEHIND_ROWS and g < t * 0.85:
                pen += WEEK_ROW_PEN * min(1.0, (t * 0.85 - g) / t)
            if g < t * WARN_FRAC:
                pen += WEEK_WARN_PEN

    # 带饭盒里缺主食、荤或素：第二天中午那个人就只有一个馒头。
    for i in range(1, len(days)):
        if _box_of(fam, days[i].date.weekday()):
            pen += 60.0 * _box_missing(days[i])

    cap = budget_total(fam)
    if cap:
        spent = shopping["总计"]
        if spent > cap:
            # 超一点点也要罚够：只按平方罚，超 0.5% 才罚 0.00006 分，搜索不会为它换菜，
            # 结果差几毛钱就退出码 2。先给一笔固定的，能压回预算内就压回去。
            over = (spent - cap) / cap
            pen += 30.0 + 300.0 * over + 2500.0 * over ** 2
        left = cap - spent
        pen += 0.15 * (left / cap) * 10.0 if left > 0 else 0.0

    # 买的样数太多也罚：一个人一周排出 86 样，单子长、零头多，实测时被说「过于零碎」。
    # 每天 12 种、每周 25 种的多样要求另有罚分，这里只压「同样的营养，少买几样」。
    eat = sum(1 for m in fam.members if m.profile != "不在范围")
    many = len(shopping["项"]) - (ITEMS_BASE + ITEMS_PER * eat)
    if many > 0:
        pen += ITEMS_PEN * many
    # 水果另记一笔：周评分按「⚠ 那条线」罚以后，水果那一行会多换几种来凑，五口之家一周买到 13 种。
    kinds = sum(1 for r in shopping["项"] if r["区"] == "水果")
    if kinds > FRUIT_KINDS_MAX:
        pen += FRUIT_KIND_PEN * (kinds - FRUIT_KINDS_MAX)

    for d in days:
        # 工作日做不完的菜：一顿里最费时那道超过限时就罚，周末不罚。
        # 按「最费时那道」而不是「加起来」：几道菜能同时上灶，卡住的是最长的那道。
        if d.date.weekday() < 5:
            worst = max((dish.minutes for s in d.sits if s.meal in ("早餐", "晚餐")
                         for dish in s.dishes), default=0)
            if worst > fam.cook_min:
                pen += 1.2 * ((worst - fam.cook_min) / 15.0)
        if trip_age(fam, d.index, len(days)) <= FRESH_DAYS:
            continue
        for s in d.sits:
            if s.meal not in ("午餐", "晚餐"):
                continue
            for dish in s.dishes:
                if perishable(dish):
                    pen += 1.5
    return fit * 60.0 + pen, fit


# ---------------------------------------------------------------- 搜索

def _make_days(fam, pool, f, rng, start, ndays, want_box) -> list:
    days = []
    blocked = set()
    for i in range(ndays):
        date = start + _dt.timedelta(days=i)
        wd = date.weekday()
        prev = days[-1] if days else None
        # 每排一天算一次「到昨天为止谁还差什么」，让后面几天偏向补这个。
        # 只在单餐里算分是补不上的：单餐里没有这一行，_covered 就不给它记账，全谷、大豆永远是零。
        want = _behind(fam, days, ndays)
        days.append(_fill_day(fam, pool, f, rng, date, i, wd, prev, blocked, _box_of(fam, wd),
                              want=want, seen=_seen_of(days)))
    return days


# 这几行靠「挑什么菜」补，光靠份量求解补不上：主食挑白米饭、素菜挑青菜就永远没有。
BEHIND_ROWS = ("全谷", "大豆", "坚果", "奶", "鱼虾", "水果", "深色蔬菜", "畜禽肉")
# 深色蔬菜、畜禽肉是后加的：原来只记前六行，搜得越久，这两行越被拿去换别的分（量过：
# 搜索从 12 轮加到 48 轮，25 次运行里「深色蔬菜少」从 3 次涨到 10 次、「畜禽肉少」从 10 次涨到 15 次）。
# 周评分里份量残差要乘 60，这笔罚分得跟它同一个量级才管用。原来是 12：一整周大豆只吃到一成，
# 也只抵得上一道菜份量差一点，搜索宁可把豆腐换回炒菜花，单身那份大豆一周 8 克。
# 量过 12 / 60 / 120 / 240 / 480：到 480 时四个样例的「某类没吃够」从每份 3～9 条降到 1～6 条，
# 份量残差只多一两成，能量照样在九成五到一成零五。
WEEK_ROW_PEN = 480.0
WARN_FRAC = 0.8
WEEK_WARN_PEN = 60.0


def _row_have(got, mem, k, week_n) -> tuple:
    """这一行一周吃到多少、该吃多少。畜禽肉和鱼虾合起来算，跟报告（meal_tool._short）一个口径：
    鱼虾排得多、肉少一点不算没吃够，不然孕妇一周三次鱼也会被拉回去多排肉。"""
    if k == "畜禽肉":
        return (got["畜禽肉"] + got["鱼虾"],
                (mem.groups.get("畜禽肉", 0.0) + mem.groups.get("鱼虾", 0.0)) * week_n)
    return got[k], mem.groups.get(k, 0.0) * week_n


def _behind(fam, days, ndays) -> frozenset:
    """已经排的这几天里，谁哪一样落下得比时间进度多，后面就补它。"""
    if not days:
        return frozenset()
    frac = len(days) / float(ndays)
    out = set()
    for mi, mem in enumerate(fam.members):
        if mem.profile == "不在范围":
            continue
        got = _guide_sum(fam, days, mi)
        share = _share(fam, mi, days)
        for k in BEHIND_ROWS:
            # got 是这几天加起来的量，要跟这几天该吃的量比（只算在家吃和带饭的那几顿）。
            g, need = _row_have(got, mem, k, share)
            if need > 0 and g < need * 0.85:
                out.add(k)
    # 肝血是一周几次，不是克数。过了四成日子还一次没轮上，就在剩下的日子里给个方向。
    if frac >= 0.4:
        for mi, mem in enumerate(fam.members):
            if mem.profile == "不在范围" or mem.stage not in ("备孕", "孕早期", "孕中期", "孕晚期"):
                continue
            if not any(s.grams.get(d.name, {}).get(mi, 0.0) > 0
                       for d in days for s in d.sits for d in s.dishes if d.liver100 > 0):
                out.add("肝血")
                break
        # 海带紫菜一周一次，同理。只靠周评分去罚的话，少买几样那层偏好一压（紫菜、海带都是新的一样），
        # 五口之家三个种子都排成了 0 次。
        for mi, mem in enumerate(fam.members):
            if mem.profile == "不在范围" or mem.stage not in ("备孕", "孕早期", "孕中期", "孕晚期"):
                continue
            if not any(s.grams.get(d.name, {}).get(mi, 0.0) > 0
                       for d in days for s in d.sits for d in s.dishes if d.algae100 > 0):
                out.add("海藻")
                break
    return frozenset(out)


# 一周下来差得最多的几类，靠「定向换菜」补：随机换菜很难碰上——素菜 284 道里含豆制品的
# 只有 34 道，加餐那几顿随机换菜根本不碰。每一类写清楚哪几格能供上、多少算「含这一类」。
FILL_ROWS = {
    "鱼虾": (("荤", "半荤", "汤"), 0.2),
    # 豆腐折成大豆只有三成多，一道家常豆腐按大豆算不到一成，门槛放在 0.05；汤里的豆腐也算。
    "大豆": (("素", "半荤", "豆", "汤"), 0.05),
    "全谷": (("主食", "主食加餐"), 0.15),
    "水果": (("水果",), 0.5),
    "坚果": (("坚果", "加餐"), 0.3),
    "奶": (("奶", "加餐"), 0.5),
    "深色蔬菜": (("素", "半荤", "汤"), 0.3),
    "畜禽肉": (("荤", "半荤"), 0.2),
}


def _short_rows(fam, days) -> list:
    """整周看，谁哪一类不到目标的 85%。按 FILL_ROWS 的顺序返回，保证同一个种子结果一样。"""
    out = []
    for r in FILL_ROWS:
        for mi, mem in enumerate(fam.members):
            if mem.profile == "不在范围":
                continue
            g, t = _row_have(_guide_sum(fam, days, mi), mem, r, _share(fam, mi, days))
            if t > 0 and g < t * 0.85:
                out.append(r)
                break
    return out


def _swap_in(fam, trial, i, s, k, new) -> bool:
    """把第 i 天这一顿的第 k 道换成 new，重分份量。换不了（带饭对不上、分不出份量）返回 False。

    换的是第二天要带饭的那顿晚饭时，带饭盒按换完的晚饭重新挑（_box_pick）；
    不然带饭那顿还写着一道前一天晚上根本没做的菜。盒里缺主食、荤、素的由周评分去罚。
    """
    s.dishes = s.dishes[:k] + (new,) + s.dishes[k + 1:]
    touched = [i]
    if s.meal == "晚餐" and i + 1 < len(trial):
        nxt = [ss for ss in trial[i + 1].sits if ss.boxed]
        if nxt:
            box = _box_pick(s)
            if not box:
                return False
            if tuple(d.name for d in box) != tuple(d.name for d in nxt[0].dishes):
                trial[i + 1] = trial[i + 1].cloned()
                bs = [ss for ss in trial[i + 1].sits if ss.boxed][0]
                bs.dishes = box
                touched.append(i + 1)
    for j in touched:
        try:
            _resit(trial[j], fam)
        except ZeroDivisionError:
            return False
        trial[j].sits = [ss for ss in trial[j].sits if ss.dishes]
        if not any(ss.grams for ss in trial[j].sits):
            return False
    return True


# 量过 12 / 24 / 48 / 96 / 192 轮（五个样例 × 种子 1～5）：到 192 轮分数还在往下走，12 轮只走了一半，
# 换种子分数差两三成。48 轮比 12 轮好 20%～44%，但 Windows 上五口之家要 30 秒；24 轮好 9%～32%，
# 加上份量缓存，Windows 上在 20 秒内。同样的计算量下遗传算法（整天交叉 + 修补）4 个样例不如爬山。
SEARCH_ROUNDS = 24


def _search(fam, pool, f, rng, start, ndays, prices) -> list:
    days = _make_days(fam, pool, f, rng, start, ndays, True)
    shop = shopping(fam, days, prices)
    best, fit = _week_score(fam, days, shop)
    cap = budget_total(fam)
    spent = shop["总计"]
    for rnd in range(SEARCH_ROUNDS):
        short = _short_rows(fam, days)
        for step in range(ndays * 4):
            # 每四步里有一步是定向换菜：哪一类差得多，就挑一格能供上它的，换成含这一类的菜。
            row = short[step // 4 % len(short)] if short and step % 4 == 3 else None
            # 超预算时另有一步是定向省钱：随机换菜碰上便宜菜的机会太小，
            # 一个人减脂一周会卡在超预算一成上下下不来。挑这一天花钱最多的几道之一，换成便宜两成以上的。
            cheap = bool(cap) and spent > cap and step % 4 == 1
            i = rng.randrange(ndays)
            trial = [d.cloned() if k == i else d for k, d in enumerate(days)]
            day = trial[i]
            if row:
                roles, thr = FILL_ROWS[row]
                slots = [(s, k) for s in day.sits if not s.boxed for k, d in enumerate(s.dishes)
                         if d.role in roles and d.col[row] <= thr]
            elif cheap:
                slots = sorted(((s, k) for s in day.sits if not s.boxed for k, d in enumerate(s.dishes)
                                if d.price100 > 0),
                               key=lambda sk: (-sk[0].dishes[sk[1]].price100
                                               * sum(sk[0].grams.get(sk[0].dishes[sk[1]].name, {}).values()),
                                               sk[0].dishes[sk[1]].name))[:3]
            else:
                slots = [(s, k) for s in day.sits if s.meal in ("午餐", "晚餐", "早餐") and not s.boxed
                         for k in range(len(s.dishes))]
            if not slots:
                continue
            s, k = slots[rng.randrange(len(slots))]
            old = s.dishes[k]
            # 跟排菜一样：午饭晚饭一周不重样，早饭加餐只管同一天不重样。原来挡的是整周所有的菜，
            # 加餐的水果换一次就多一种，一个人一周排出 15 种水果、每种 100 克。
            names = {d.name for ss in day.sits for d in ss.dishes}
            if s.meal in ("午餐", "晚餐"):
                names |= {d.name for dd in trial for ss in dd.sits if ss.meal in ("午餐", "晚餐")
                          for d in ss.dishes}
            cands = _swap_cands(fam, pool, f, trial, i, s, old)
            if row:
                cands = [d for d in cands if d.col[row] > thr]
            elif cheap:
                cands = [d for d in cands if d.price100 < old.price100 * 0.8]
            if not cands:
                continue
            # 换菜不带偏好：带上偏好以后 fit 从 106 涨到 156，谷薯、海藻全退。
            # 偏好只在排菜时用，搜索这一步只管让份量更贴、把重样的菜换掉。
            # 例外是工作日早晚两顿的做饭限时：不带它的话，排菜时往后退的慢菜会被搜索原样换回来，
            # 罚分调到四十倍也没用（量过）。限时是用户写死的条件，不是口味上的偏好。
            lim = fam.cook_min if (day.date.weekday() < 5 and s.meal in ("早餐", "晚餐")) else 0
            # 少买几样也带上：不带的话排菜时省下的样数，搜索一换又全回来了（60 样换到 100 样）。
            new = _pick(cands, fam, rng, names,
                        (lambda d: d.minutes <= lim) if lim else None, None,
                        _reuse_pref(old.role, _seen_of(trial)))
            if new is None or not _swap_in(fam, trial, i, s, k, new):
                continue
            shop2 = shopping(fam, trial, prices)
            sc, _f = _week_score(fam, trial, shop2)
            if sc < best - 1e-9:
                best, fit, days, spent = sc, _f, trial, shop2["总计"]
    days = _own_fix(fam, pool, f, days, prices)
    days = _budget_fix(fam, pool, f, days, prices)
    days = _liver_fix(fam, pool, f, days)
    days = _liver_add(fam, pool, f, days, prices)
    return days, _week_score(fam, days, shopping(fam, days, prices))[1]


def _swap_cands(fam, pool, f, trial, i, s, old) -> list:
    """第 i 天这一顿的 old 能换成哪些菜：跟排菜时同样的硬条件。"""
    # 午饭晚饭的「荤菜」格子荤菜、蛋菜都能放（见 NEED），换的时候两边都给。只在本角色里换的话，
    # 排菜时落进去的蛋菜只能换成另一道蛋菜，一天两顿的荤菜都是一小块蒸蛋。
    roles = ("荤", "蛋") if (s.meal in ("午餐", "晚餐") and old.role in ("荤", "蛋")) else (old.role,)
    cands = [d for r in roles for d in _slot_ok(pool.get(r, s.meal), s.meal, r)]
    if f.gdm and old.role in ("主食", "主食加餐"):
        # 和做饭限时一样是硬条件：家里有人妊娠糖尿病时全家主食都是杂粮，
        # 不在这里筛，排菜时选好的杂粮饭会被搜索换回白面条。
        cands = [d for d in cands if d.gdm_staple] or cands
    if old.role == "水果":
        # 和排菜时一样先挑整个的水果，不然搜索会把苹果换成拔丝香蕉。
        cands = [d for d in cands if d.col["水果"] > 0.85] or cands
    if s.meal == "早餐" and old.role == "蛋":
        # 早饭的蛋也一样：不筛的话搜索把水煮荷包蛋换成青椒炒鸡蛋，蛋又少回去。
        cands = [d for d in cands if d.col["蛋"] >= EGG_BRK_MIN] or cands
    if old.role in ("主食", "荤", "半荤", "素") and (
            (s.meal == "晚餐" and i + 1 < len(trial) and any(ss.boxed for ss in trial[i + 1].sits))
            or (s.meal == "午餐" and i == 0 and _box_of(fam, trial[0].date.weekday()))):
        cands = [d for d in cands if d.box_ok] or cands
    if s.meal == "早餐" and old.role not in BRK_FREE:
        # 跟排菜时一样，早饭的菜一周最多排 BRK_SIDE_MAX 次。只靠罚分挡不住：缺大豆的那笔罚分大得多，
        # 定向补大豆那一步会把七天早饭都换成同一道金汤鲜虾豆腐。
        cnt = _brk_count(trial)
        cands = [d for d in cands if cnt[d.name] < BRK_SIDE_MAX] or cands
    # 一顿里不上两样同一种主料的（排菜时也是这么挡的）：省钱那一步会把加餐的腰果换成第二盘花生。
    others = {_main_of(d) for d in s.dishes if d.name != old.name and d.role not in MAIN_FREE_ROLES}
    if others:
        cands = [d for d in cands if d.role in MAIN_FREE_ROLES or _main_of(d) not in others] or cands
    if cands:
        cands = _loss_cut(fam, s.eaters, cands)[0]
    return cands


def _need_map(days):
    need, share = defaultdict(float), defaultdict(float)
    for d in days:
        for s in d.sits:
            for dish in s.dishes:
                g = sum(s.grams.get(dish.name, {}).values())
                if g <= 0:
                    continue
                for n, per in dish.items:
                    need[n] += per / 100.0 * g
                    share[n] = max(share[n], per / 100.0)
    return need, share


def _buy_cost(n, g, px, stock, share=0.0) -> float:
    """买够 g 克 n 要花多少钱，取整规则和 shopping 一样（不四舍五入）。"""
    ing = data().ing.get(n)
    if ing is None or ing.pantry or n in stock or g <= 1e-9 or not ing.unit_g:
        return 0.0
    raw = g / (ing.edible or 1.0)
    if _is_trace(ing, raw, px.get(n, ing.price), share):
        return 0.0
    weigh = ing.unit in WEIGH_UNITS
    buy = _round_up(raw, WEIGH_STEP if weigh else ing.unit_g)
    if weigh:
        buy = max(buy, WEIGH_MIN)
    return buy / ing.unit_g * px.get(n, ing.price)


# 原来 8 道 × 3 个候选：三口之家超 1.3% 时这几格换不下来，放到 16 × 5 才压回预算内。
BUDGET_SLOTS, BUDGET_CANDS = 16, 5


def _budget_fix(fam, pool, f, days, prices) -> list:
    """搜索完还超预算的，从「去掉它能省最多钱」的几道起，换成花钱少两成以上、这一顿最贴的那道。

    随机搜索在只差一两成时很难再往下压（量过：一个人减脂一周停在超 1%～4%），
    超预算又是退出码 2，所以收尾时按确定的顺序再压一遍。分数不变好就不换。
    省多少按整包算：一把开心果只用 10 克，买的却是一整袋 25 元；换成已经买了的那袋杏仁，几乎不花钱。
    """
    cap = budget_total(fam)
    if not cap:
        return days
    px = dict(prices or {})
    stock = _stock_map(fam)
    shop = shopping(fam, days, prices)
    best = _week_score(fam, days, shop)[0]

    def use(dish, g):
        return [(n, per / 100.0 * g, per / 100.0) for n, per in dish.items]

    def saves(need, dish, g):
        return sum(_buy_cost(n, need[n], px, stock, share[n]) - _buy_cost(n, need[n] - u, px, stock, share[n])
                   for n, u, _r in use(dish, g))

    def adds(need, dish, g):
        return sum(_buy_cost(n, need[n] + u, px, stock, max(share[n], r))
                   - _buy_cost(n, need[n], px, stock, share[n])
                   for n, u, r in use(dish, g))

    for _ in range(40):
        if shop["总计"] <= cap:
            break
        need, share = _need_map(days)
        slots = []
        for i, d in enumerate(days):
            for s in d.sits:
                if s.boxed:
                    continue
                for k, dish in enumerate(s.dishes):
                    g = sum(s.grams.get(dish.name, {}).values())
                    if g > 0:
                        slots.append((-saves(need, dish, g), i, s.meal, dish.name, s, k, g))
        slots.sort(key=lambda t: t[:4])
        lunch = {d.name for dd in days for ss in dd.sits if ss.meal in ("午餐", "晚餐") for d in ss.dishes}
        moved = False
        for neg, i, _m, _n, s, k, g in slots[:BUDGET_SLOTS]:
            old = s.dishes[k]
            # 跟排菜一样：午饭晚饭一周不重样，早饭加餐只管同一天不重样（天天一杯牛奶是正常的）。
            used = {d.name for ss in days[i].sits for d in ss.dishes}
            if s.meal in ("午餐", "晚餐"):
                used |= lunch
            left = defaultdict(float, need)
            for n, u, _r in use(old, g):
                left[n] -= u
            cands = [d for d in _swap_cands(fam, pool, f, days, i, s, old)
                     if d.name not in used and adds(left, d, g) < -neg * 0.8 - 0.5]
            lim = fam.cook_min if (days[i].date.weekday() < 5 and s.meal in ("早餐", "晚餐")) else 0
            if lim:
                cands = [d for d in cands if d.minutes <= lim] or cands
            rest = [x for x in s.dishes if x is not old]
            cands = sorted(cands, key=lambda d: (_sit_fit(fam, Sitting(s.meal, [d] + rest, s.eaters, s.boxed)),
                                                 d.name))[:BUDGET_CANDS]
            for new in cands:
                trial = [d.cloned() if j == i else d for j, d in enumerate(days)]
                ts = [x for x in trial[i].sits if x.meal == s.meal and x.boxed == s.boxed
                      and x.eaters == s.eaters][0]
                if not _swap_in(fam, trial, i, ts, k, new):
                    continue
                shop2 = shopping(fam, trial, prices)
                sc = _week_score(fam, trial, shop2)[0]
                if sc < best - 1e-9:
                    days, shop, best, moved = trial, shop2, sc, True
                    break
            if moved:
                break
        if not moved:
            break
    return days


OTHER_LIVER_MAX = 1   # 不在孕期的人（含哺乳期、孩子）动物肝脏或血一周最多几次，本技能定的，见标准与出处
OWN_MISSING_PEN = 60.0  # 自己的菜一周一次没排上，跟孕期鱼虾少一次同一个量级


def _own_fix(fam, pool, f, days, prices) -> list:
    """自己的菜一周至少排一次：排菜时只是加分，搜到最后常常一次都没有（量过：一个人减脂排了 0 顿）。
    在所有能换的格子里挑换上后一周分数最好的那格；角色、餐次、做饭限时、带饭都不合适的就不排。"""
    mine = sorted({d.name: d for v in pool.by_role.values() for d in v if d.id.startswith("U")}.values(),
                  key=lambda d: d.name)
    for own in mine:
        if any(d.name == own.name for dd in days for ss in dd.sits for d in ss.dishes):
            continue
        best = None
        for i, day in enumerate(days):
            lim = fam.cook_min if day.date.weekday() < 5 else 0
            for s in day.sits:
                if s.boxed or (lim and s.meal in ("早餐", "晚餐") and own.minutes > lim):
                    continue
                for k, old in enumerate(s.dishes):
                    if old.role != own.role or old.id.startswith("U") \
                            or own not in _swap_cands(fam, pool, f, days, i, s, old):
                        continue
                    trial = [d.cloned() if j == i else d for j, d in enumerate(days)]
                    ts = [x for x in trial[i].sits if x.meal == s.meal and x.boxed == s.boxed
                          and x.eaters == s.eaters][0]
                    if not _swap_in(fam, trial, i, ts, k, own):
                        continue
                    sc = _week_score(fam, trial, shopping(fam, trial, prices))[0]
                    if best is None or sc < best[0] - 1e-9:
                        best = (sc, trial)
        if best:
            days = best[1]
    return days


def liver_max(mem) -> int:
    pr = data().targets["孕期周规则"]
    if mem.stage not in PREG_STAGES:
        return OTHER_LIVER_MAX
    return pr["备孕孕早期肝最多"] if mem.stage in ("备孕", "孕早期") else pr["肝血次数"][1]


def _liver_times(fam, days, mi) -> list:
    """这个人吃到肝血的那几顿：[(第几天, 这一顿)]，一顿里几道肝菜算一次。"""
    out = []
    for i, d in enumerate(days):
        for s in d.sits:
            if any(dish.liver100 > 0 and s.grams.get(dish.name, {}).get(mi, 0.0) > 0
                   for dish in s.dishes):
                out.append((i, s))
    return out


def _liver_fix(fam, pool, f, days) -> list:
    """一周的肝血次数是硬条件（孕期按指南，其他人一周最多 1 次）：搜索完还多的，从后往前把多出来的那几顿的肝菜换掉。"""
    for mi, mem in enumerate(fam.members):
        if mem.profile == "不在范围":
            continue
        for _ in range(14):
            times = _liver_times(fam, days, mi)
            if len(times) <= liver_max(mem):
                break
            i, s = times[-1]
            if s.boxed and i > 0:
                # 带饭盒里的肝菜是前一天晚饭多做的，换的得是那顿晚饭（_swap_in 会跟着重挑饭盒）。
                # 直接换饭盒里那道，晚饭还是猪肝，饭盒里却是一道前一晚没做的菜。
                din = [ss for ss in days[i - 1].sits if ss.meal == "晚餐" and not ss.boxed]
                if not din:
                    break
                i, s = i - 1, din[0]
            elif s.boxed:
                break
            used = {d.name for dd in days for ss in dd.sits for d in ss.dishes}
            feeds_box = (s.meal == "晚餐" and i + 1 < len(days)
                         and any(ss.boxed for ss in days[i + 1].sits))
            done = False
            for k, old in enumerate(s.dishes):
                if old.liver100 <= 0:
                    continue
                cands = [d for d in _slot_ok(pool.get(old.role, s.meal), s.meal, old.role)
                         if d.liver100 <= 0 and d.name not in used]
                if f.gdm and old.role in ("主食", "主食加餐"):
                    cands = [d for d in cands if d.gdm_staple] or cands
                if feeds_box:
                    cands = [d for d in cands if d.box_ok] or cands
                rest = [x for x in s.dishes if x is not old]
                for new in sorted(cands, key=lambda d: (_sit_fit(fam, Sitting(s.meal, [d] + rest, s.eaters,
                                                                                s.boxed)), d.name))[:5]:
                    trial = [d.cloned() if j == i else d for j, d in enumerate(days)]
                    ts = [x for x in trial[i].sits if x.meal == s.meal and x.boxed == s.boxed
                          and x.eaters == s.eaters][0]
                    if _swap_in(fam, trial, i, ts, k, new):
                        days, done = trial, True
                        break
                if done:
                    break
            if not done:
                break
    return days


LIVER_ADD_TRY = 3


def _liver_add(fam, pool, f, days, prices) -> list:
    """反过来：孕期的人一周一次肝血都没吃到的，在她吃的午饭晚饭里挑一格换成肝菜，取周评分最好的那个。
    只靠罚分不够：肝菜要顶掉一道荤菜，全家的鱼虾、畜禽肉跟着少，五口之家五个种子里有两三个一次没排上。"""
    lo = data().targets["孕期周规则"]["肝血次数"][0]
    cap = budget_total(fam)
    for mi, mem in enumerate(fam.members):
        if mem.profile == "不在范围" or mem.stage not in PREG_STAGES or liver_max(mem) < 1:
            continue
        if len(_liver_times(fam, days, mi)) >= lo:
            continue
        used = {d.name for dd in days for ss in dd.sits for d in ss.dishes}
        within = not cap or shopping(fam, days, prices)["总计"] <= cap
        best = None
        for i, day in enumerate(days):
            for s in day.sits:
                if s.boxed or s.meal not in ("午餐", "晚餐") or mi not in s.eaters:
                    continue
                for k, old in enumerate(s.dishes):
                    if old.role not in ("荤", "半荤", "汤"):
                        continue
                    cands = [d for d in _swap_cands(fam, pool, f, days, i, s, old)
                             if d.liver100 > 0 and d.name not in used]
                    rest = [x for x in s.dishes if x is not old]
                    cands.sort(key=lambda d: (_sit_fit(fam, Sitting(s.meal, [d] + rest, s.eaters, s.boxed)),
                                              d.name))
                    for new in cands[:LIVER_ADD_TRY]:
                        trial = [d.cloned() if j == i else d for j, d in enumerate(days)]
                        ts = [x for x in trial[i].sits if x.meal == s.meal and not x.boxed][0]
                        if not _swap_in(fam, trial, i, ts, k, new):
                            continue
                        if len(_liver_times(fam, trial, mi)) < lo:
                            continue
                        shop = shopping(fam, trial, prices)
                        if within and cap and shop["总计"] > cap:
                            # 本来在预算内的，不为一次肝菜超预算（超了就是退出码 2）。
                            continue
                        sc = _week_score(fam, trial, shop)[0]
                        if best is None or sc < best[0] - 1e-9:
                            best = (sc, trial)
        if best is not None:
            days = best[1]
    return days


# ---------------------------------------------------------------- 买菜清单

def _round_up(v: float, step: float) -> float:
    if step <= 0:
        return v
    return math.ceil(v / step - 1e-9) * step


WEIGH_UNITS = ("斤", "两", "公斤")
WEIGH_STEP = 50.0
WEIGH_MIN = 100.0
# 整包卖的东西一周只用一点点（厚芋泥牛乳里 3 克奶粉、果盘上点缀的几颗蓝莓），
# 为它买一整袋太亏：量过一家三口一周光这几样就 60 多元。这类单列「家里没有可以不放」，不算进总价。
TRACE_G = 30.0
TRACE_FRAC = 0.15
TRACE_MIN_COST = 5.0


TRACE_SHARE = 0.10


def _is_trace(ing, raw: float, price: float, share: float = 0.0) -> bool:
    """share 是它在用到它的菜里最多占几成：占一成以上的是这道菜的主料，不能「可以不放」。
    坚果是膳食宝塔里单列的一类，紫菜海带是孕期每周要吃的，这两类不算。"""
    if ing.pantry or ing.unit in WEIGH_UNITS or not ing.unit_g or ing.kind in ("坚果", "菌藻"):
        return False
    return (raw <= TRACE_G and raw <= ing.unit_g * TRACE_FRAC and price >= TRACE_MIN_COST
            and share <= TRACE_SHARE)


# 食材表里「其他鱼」这类是把少见的品种并在一起的，买菜清单上换成能照着买的说法。
BUY_NAMES = {"其他鱼": "鱼（鲈鱼、鲫鱼、草鱼这类常见的鱼都行）", "其他水果": "当季水果", "其他菌菇": "鲜菇（哪种都行）"}
# 菜库里写成熟食的、在家自己做的：买菜时折成生料。
RAW_OF = {"米饭": "大米"}


def buy_text(r: dict) -> str:
    """买菜清单上的一样：论斤称的写克数，整包卖的写几袋几盒。"""
    if r["单位"] in WEIGH_UNITS or not r.get("单位克"):
        return f"{r['名']} {r['克']:g} 克"
    n = round(r["克"] / r["单位克"])
    return f"{r['名']} {n:g} {r['单位']}（{r['克']:g} 克）"


def _stock_map(fam: Family) -> set:
    """「家里已有」写的东西，对上食材表的名字（写「西红柿」也认得出是番茄）。家里有的整样不买。"""
    out = set()
    for x in fam.stock:
        raw = str(x).strip()
        if raw:
            n = data().find(raw) or raw
            out.add(n)
            out |= STOCK_COVERS.get(n, set())
    return out


# 「家里有酱油」也就有了生抽、老抽能用的那瓶；不然用户写了油盐酱醋，单子上还让他看看有没有生抽。
STOCK_COVERS = {"酱油": {"生抽", "老抽"}, "生抽": {"酱油"}, "葱": {"大葱"}, "大葱": {"葱"}}


def pantry_text(sh: dict) -> str:
    """买菜清单上「常备调料」那一句；没有就是空串。md、Word、网页用同一句。"""
    if not sh.get("常备"):
        return ""
    cost = sh.get("常备钱") or 0
    head = "常备调料（没算进总价"
    if cost > 0:
        head += f"；家里一样都没有的话，各买一份约 {cost:g} 元，一份能用好几周"
    return head + "），出门前看看家里还有没有：" + "、".join(r["名"] for r in sh["常备"])


def shopping(fam: Family, days, prices=None) -> dict:
    """按用料克数算该买多少：除食部、按单位向上取、去掉家里已有的。"""
    need = defaultdict(float)
    share = defaultdict(float)
    first = {}
    for d in days:
        for s in d.sits:
            for dish in s.dishes:
                g = sum(s.grams.get(dish.name, {}).values())
                if g <= 0:
                    continue
                for n, per in dish.items:
                    w = per / 100.0 * g
                    raw_n = RAW_OF.get(n)
                    if raw_n and raw_n in data().ing and n in data().ing:
                        # 米饭是自己煮的：买的是米，按熟重折成生米（家里有米就不用买）。
                        w *= data().ing[n].conv / (data().ing[raw_n].conv or 1.0)
                        n = raw_n
                    need[n] += w
                    share[n] = max(share[n], per / 100.0)
                    first.setdefault(n, d.index)
    px = dict(prices or {})
    stock = _stock_map(fam)
    items, pantry, have, trace = [], [], [], []
    total = 0.0
    for n in sorted(need, key=lambda x: (first.get(x, 0), x)):
        ing = data().ing.get(n)
        if ing is None:
            continue
        raw = need[n] / (ing.edible or 1.0)
        # 论斤称的（菜、肉、鱼、水果、散装米面）要多少称多少，按 50 克取整、最少 100 克；
        # 按 500 克取整的话一个人一周光「各买一斤」就多出两三百块，买回来也吃不完。
        # 袋、盒、瓶、块这些整包卖的才按包取整。
        step = WEIGH_STEP if ing.unit in WEIGH_UNITS else ing.unit_g
        buy = _round_up(raw, step)
        if ing.unit in WEIGH_UNITS:
            buy = max(buy, WEIGH_MIN)
        if n in stock and ing.pantry:
            # 用户写了家里有的油盐酱醋，不再列进「看看家里还有没有」。
            continue
        if n in stock and not ing.pantry:
            # 不知道家里还剩多少，只报这周要用多少，让用户自己看够不够。
            have.append({"名": n, "克": round(_round_up(raw, 50.0), 0)})
            continue
        if buy <= 0 and not ing.pantry:
            continue
        price = px.get(n, ing.price)
        if _is_trace(ing, raw, price, share[n]):
            trace.append({"名": n, "克": max(1.0, round(raw, 0))})
            continue
        cost = round(buy / ing.unit_g * price, 2) if buy > 0 and ing.unit_g else 0.0
        row = {"名": n, "克": round(buy, 0), "单位": ing.unit, "单位克": ing.unit_g,
               "区": ing.zone, "单价": round(price, 2), "钱": cost, "趟": 0,
               "常备": ing.pantry}
        if ing.pantry:
            if n != "水":
                pantry.append(row)
            continue
        items.append(row)
        total += cost
    trips = max(1, int(fam.trips))
    for r in items:
        r["趟"] = min(trips, max(1, int(first.get(r["名"], 0)) * trips // max(1, len(days)) + 1))
    for r in items + have + trace:
        r["名"] = BUY_NAMES.get(r["名"], r["名"])
    # 常备调料一份能用好几周，不算进这周的总价；但家里真的一样没有时得知道要多花多少，
    # 实测 AI 因为这一项「没算」就说「不能保证不超预算」。
    pantry_cost = round(sum(r["钱"] for r in pantry), 2)
    return {"项": items, "常备": pantry, "已有": have, "少量": trace,
            "总计": round(total, 2), "趟数": trips, "常备钱": pantry_cost}


def trace_text(sh: dict) -> str:
    """买菜清单上「用量很少」那一句；没有就是空串。md、Word、网页、表格用同一句。"""
    if not sh.get("少量"):
        return ""
    return ("用量很少、没算进总价的（一周只用这么点，单买一整包不划算，家里没有可以不放）："
            + "、".join(f"{r['名']} {r['克']:g} 克" for r in sh["少量"]))
# ---------------------------------------------------------------- 汇总

def _nut_sum(fam, days, mi) -> dict:
    tot = {k: 0.0 for k in NUT_KEYS}
    for d in days:
        for s in d.sits:
            for dish in s.dishes:
                g = s.grams.get(dish.name, {}).get(mi, 0.0)
                if g <= 0:
                    continue
                for k in NUT_KEYS:
                    tot[k] += dish.nut[k] * g / 100.0
    return tot


def _guide_sum(fam, days, mi) -> dict:
    tot = {k: 0.0 for k in GUIDE_ROWS}
    for d in days:
        for s in d.sits:
            for dish in s.dishes:
                g = s.grams.get(dish.name, {}).get(mi, 0.0)
                if g <= 0:
                    continue
                for k in GUIDE_ROWS:
                    tot[k] += dish.col[k] * g
    return tot


def _week_checks(fam, days, mi) -> list:
    """一周该做到的事，返回 [[项目, 做到了, 说明]]。

    鱼虾、肝血的「次」是每餐一次，不是每道菜一次：一顿晚饭三鲜汤加虾仁加起来只算吃了一次鱼虾。
    """
    mem = fam.members[mi]
    got = {"鱼虾": 0, "肝血": 0, "海藻": 0, "大豆天": set(), "蛋": 0, "奶": 0}
    liver_once = []
    for d in days:
        for s in d.sits:
            sea_g = liver_g = 0.0
            algae = soy = False
            for dish in s.dishes:
                g = s.grams.get(dish.name, {}).get(mi, 0.0)
                if g <= 0:
                    continue
                if dish.sea100 > 0:
                    sea_g += dish.sea100 / 100.0 * g
                if dish.liver100 > 0:
                    liver_g += dish.liver100 / 100.0 * g
                    liver_once.append(round(dish.liver100 / 100.0 * g))
                if dish.algae100 > 0:
                    algae = True
                if dish.soy100 > 0:
                    soy = True
            # 一餐鱼虾要真吃到一份才算「一次」：汤里飘几片虾仁、配菜里带一点鱼不算，
            # 不设这个门槛会排出「一周 9 次」却只有 230 克、一次 25 克的样子。
            got["鱼虾"] += 1 if sea_g >= SEA_ONCE_G else 0
            got["肝血"] += 1 if liver_g > 0 else 0
            got["海藻"] += 1 if algae else 0
            if soy:
                got["大豆天"].add(d.index)
    out = []
    if mem.stage in ("备孕", "孕早期", "孕中期", "孕晚期"):
        pr = data().targets["孕期周规则"]
        out.append([f"鱼虾每周至少 {pr['鱼虾最少']} 次", got["鱼虾"] >= pr["鱼虾最少"], f"这一周 {got['鱼虾']} 次"])
        llo, lhi = pr["肝血次数"]
        cap = liver_max(mem)
        out.append([f"动物血或肝脏每周 {llo}～{cap} 次" if cap > llo else f"动物血或肝脏每周 {llo} 次",
                    llo <= got["肝血"] <= cap,
                    f"这一周 {got['肝血']} 次" + (f"，每次 {min(liver_once)}～{max(liver_once)} 克" if liver_once else "")])
        out.append(["海带紫菜每周至少 1 次", got["海藻"] >= pr["海藻最少"], f"这一周 {got['海藻']} 次"])
        out.append(["大豆每周至少 4 天", len(got["大豆天"]) >= pr["大豆最少天数"], f"这一周 {len(got['大豆天'])} 天"])
    return out


def _fresh_tips(fam: Family, days) -> list:
    late = [d.date for d in days if trip_age(fam, d.index, len(days)) > FRESH_DAYS
            and any(perishable(dish) for s in d.sits if s.meal in ("午餐", "晚餐") for dish in s.dishes)]
    if not late:
        return []
    when = "、".join(f"{x.month} 月 {x.day} 日" for x in late)
    more = "，或者把每周买菜次数加一趟" if fam.trips < 3 else ""
    return [f"{when}的绿叶菜或鲜鱼离买菜那天超过 {FRESH_DAYS} 天，买回来先冷藏，鱼可以先冻上；"
            f"不放心的话这几天换成耐放的（冬瓜、土豆、洋葱、圆白菜）{more}。"]


def plan(fam: Family, days, prices=None, seed: int = 1, fit: float = 0.0) -> dict:
    shop = shopping(fam, days, prices)
    members = []
    for mi, m in enumerate(fam.members):
        nut = _nut_sum(fam, days, mi)
        gd = _guide_sum(fam, days, mi)
        # 有一顿在外面吃时，目标按排到的几顿折算（报告里写明），不拿全天的目标去比。
        cover = _share(fam, mi, days) / max(1, len(days)) if m.profile != "不在范围" else 1.0
        if cover > 0.995:
            cover = 1.0
        micro = micro_rni(m)
        members.append({
            "称呼": m.name, "情况": m.profile + ("" if cover == 1.0 else "，只算在家吃和带饭的几顿"),
            "能量目标": round(m.kcal * cover), "能量": round(nut["能量"]),
            "一周平均": round(nut["能量"] / max(1, len(days))),
            "蛋白质目标": round(m.protein * cover, 1), "蛋白质": round(nut["蛋白质"], 1),
            "微量": {k: [round(nut[k], 1), micro[k] if cover == 1.0 else round(micro[k] * cover, 2)] for k in micro},
            "食物量": {k: [round(gd[k]), round(m.groups.get(k, 0) * cover)] for k in GUIDE_ROWS},
            "周检查": _week_checks(fam, days, mi),
        })
        # 控糖的人要能逐天核对「碳水不少于 N 克」，只给周合计读的人对不上（Mac 端到端里问过）。
        if m.carb_lo and cover == 1.0:
            members[-1]["每日碳水"] = [round(_nut_sum(fam, [d], mi)["碳水"]) for d in days]
            members[-1]["碳水最少"] = round(m.carb_lo)
    daily = []
    for d in days:
        menu = d.menu()
        rows = []
        for s in d.sits:
            for dish in s.dishes:
                per = {fam.members[mi].name: round(g, 0) for mi, g in sorted(s.grams.get(dish.name, {}).items())}
                rows.append({"餐": s.meal, "菜": dish.name, "带饭": s.boxed,
                             "每人克数": per,
                             "能量": round(sum(dish.nut["能量"] * g / 100.0 for g in s.grams.get(dish.name, {}).values())),
                             "分钟": dish.minutes, "法": dish.method})
        daily.append({"日期": d.date.isoformat(), "周几": "周" + "一二三四五六日"[d.date.weekday()],
                      "菜单": {k: v for k, v in menu.items()}, "明细": rows})
    return {
        "版本": 1, "种子": seed, "开始": days[0].date.isoformat(), "天数": len(days),
        "成员": members, "每日": daily, "买菜": shop,
        "提醒": _fresh_tips(fam, days) + _safety(fam, days),
        # 只算工作日的早餐和晚餐：用户填的是「工作日做饭分钟」，周末和加餐不算在内，
        # 否则周六大费周章炖的一锅、或者一道十分钟的加餐，都会被报成「超过你的限时」。
        "做饭分钟": max((r["分钟"] for d in daily if d["周几"] not in ("周六", "周日")
                         for r in d["明细"] if r["餐"] in ("早餐", "晚餐")), default=0),
    }


def _safety(fam: Family, days) -> list:
    tips = []
    preg = [m for m in fam.members if m.stage in ("备孕", "孕早期", "孕中期", "孕晚期")]
    if preg:
        if not fam.iodized_salt:
            tips.append("家里不用碘盐时，碘从食物里不容易够，请和产检医生说一下要不要补。")
        tips.append("叶酸、铁、DHA、维生素 D、碘这些靠吃饭不一定够；要不要吃补充剂、吃多少，请问产检医生或营养科。")
    if any(m.box for m in fam.members):
        tips.append(data().targets["带饭"]["提醒"])
        d0 = days[0].date if days else None
        who = [fam.members[mi].name for mi in _box_of(fam, d0.weekday())] if d0 else []
        if who:
            tips.append(f"{d0.month} 月 {d0.day} 日是第一天，前一晚没有多做的饭菜，{'、'.join(who)}这天中午的饭"
                        "按适合带饭的菜排了：早上做好带走，或者这天中午在外面吃。")
    if any(m.gdm for m in fam.members):
        tips.append("妊娠糖尿病的餐次和主食量按医生给的目标排；测血糖、增减药物听产检医生的，别自己调。")
    if any(m.age < 18 for m in fam.members):
        tips.append("菜里有辣的先盛出孩子那份再放辣。")
    wine = sorted({d.name for day in days for x in day.sits for d in x.dishes if "料酒" in d.tags})
    if wine:
        who = "家里有孕妇、哺乳期的或孩子，" if (any(m.age < 18 for m in fam.members) or any(
            m.stage in ("备孕", "孕早期", "孕中期", "孕晚期", "哺乳期") for m in fam.members)) else ""
        tips.append(f"{'、'.join(wine[:6])}{'等' if len(wine) > 6 else ''}这几道用料酒去腥，"
                    f"{who}可以不放料酒，多放几片姜、葱一样去腥。")
    return tips


def _fmt_pair(got, want) -> str:
    if not want:
        return f"{got:g}"
    r = got / want
    mark = "" if 0.8 <= r <= 1.2 else (" ↑" if r > 1.2 else " ↓")
    return f"{got:g} / {want:g}{mark}"


def _md_day(iso: str) -> str:
    d = _dt.date.fromisoformat(iso)
    return f"{d.month} 月 {d.day} 日"


def plan_md(fam: Family, p: dict) -> str:
    L = []
    L.append(f"# 一周菜谱（{p['开始']} 起 {p['天数']} 天）\n")
    if p["每日"]:
        a, z = p["每日"][0], p["每日"][-1]
        L.append(f"从 {_md_day(a['日期'])}（{a['周几']}）排到 {_md_day(z['日期'])}（{z['周几']}）。\n")
    L.append("这份菜谱和份量是按你填的信息和公开的膳食指南估算的，不是医疗或营养治疗方案；孕期、妊娠糖尿病、慢性病和过敏以医生或营养科的建议为准；出现阴道出血、腹痛、胎动减少等情况立即就医。价格是参考价，以当地实际为准。\n")
    L.append("## 家里的人\n")
    L.append("| 称呼 | 情况 | 能量目标 | 一周平均 |")
    L.append("|---|---|---|---|")
    for m in p["成员"]:
        L.append(f"| {m['称呼']} | {m['情况']} | {m['能量目标']} 千卡 | {m['一周平均']} 千卡 |")
    L.append("")
    L.append("## 每天吃什么\n")
    for d in p["每日"]:
        L.append(f"### {d['日期']}（{d['周几']}）\n")
        for meal, dishes in d["菜单"].items():
            L.append(f"- **{meal}**：{'、'.join(dishes)}")
        L.append("")
        boxed = [r for r in d["明细"] if r["带饭"]]
        if boxed:
            L.append("带饭：" + "、".join(r["菜"] for r in boxed) + "（" +
                     "、".join(sorted({k for r in boxed for k in r["每人克数"]})) + "）\n")
    if any(d["周几"] not in ("周六", "周日") for d in p["每日"]) and p.get("做饭分钟"):
        # 原来写「限时是按一道菜算的，不是几道加起来」，读的人当成了「整顿饭没保证在限时内」，
        # 跟用户说这份菜谱还不能用。改成先说做到了什么，再说怎么算的、想更快怎么办。
        if fam.cook_min and p["做饭分钟"] <= fam.cook_min:
            # 第二版还是被读成「只查了每道菜、没保证整顿饭」（Mac、Windows 各一次），直接按一顿说。
            L.append(f"做饭时间：工作日的早饭、晚饭一顿大约 {p['做饭分钟']} 分钟能做好，在你写的 {fam.cook_min} 分钟以内"
                     "（几道菜同时做：电饭煲煮饭、蒸锅蒸菜的时候炒另一道，所以一顿的时间看最费时的那道）。"
                     "想再快些，把「工作日做饭分钟」改小再排。\n")
        else:
            L.append(f"做饭时间：工作日早饭、晚饭最费时的一道要 {p['做饭分钟']} 分钟（你写的是 {fam.cook_min} 分钟）。"
                     "一顿里的几道可以同时做（电饭煲煮饭、蒸锅蒸菜的时候炒另一道），所以按最费时的一道算。\n")
    L.append("## 吃得够不够\n")
    L.append("写成「实际 / 目标」，差两成以上标 ↑ 或 ↓。\n")
    for m in p["成员"]:
        L.append(f"### {m['称呼']}（{m['情况']}）\n")
        L.append(f"- 能量：{m['能量']} / {m['能量目标'] * p['天数']} 千卡（{p['天数']} 天合计）")
        L.append(f"- 蛋白质：{m['蛋白质']} / {m['蛋白质目标'] * p['天数']} 克")
        if m.get("每日碳水"):
            low = [i for i, v in enumerate(m["每日碳水"]) if v < m["碳水最少"]]
            L.append(f"- 碳水（每天至少 {m['碳水最少']} 克）：" + "、".join(
                f"{_md_day(p['每日'][i]['日期'])} {v} 克" for i, v in enumerate(m["每日碳水"]))
                + ("，每天都够" if not low else "，" + "、".join(_md_day(p['每日'][i]['日期']) for i in low)
                   + " 不够，主食按明细里的克数吃足，或加一份加餐"))
        L.append("")
        L.append("| 食物 | 一周合计 / 目标（克） |")
        L.append("|---|---|")
        for k in GUIDE_ROWS:
            got, want = m["食物量"][k]
            L.append(f"| {k} | {_fmt_pair(got, want * p['天数'])} |")
        L.append("")
        if m["周检查"]:
            L.append("| 一周该做到 | 情况 |")
            L.append("|---|---|")
            for name, ok, desc in m["周检查"]:
                L.append(f"| {name} | {'✓ ' if ok else '⚠ '}{desc} |")
            L.append("")
        micro = m["微量"]
        if micro:
            L.append("微量营养素（实际 / 推荐，单位见括号）：" + "、".join(
                f"{k} {_fmt_pair(v[0], v[1] * p['天数'])}" for k, v in micro.items()) + "\n")
    L.append("## 买菜\n")
    sh = p["买菜"]
    L.append(f"一共 {len(sh['项'])} 样，合计约 {sh['总计']:g} 元（参考价，以当地实际为准），分 {sh['趟数']} 趟。"
             "论斤称的按要用的量写，袋装、盒装的按整包写。\n")
    for t in range(1, sh["趟数"] + 1):
        rows = [r for r in sh["项"] if r["趟"] == t]
        if not rows:
            continue
        L.append(f"### 第 {t} 趟\n")
        for zone in sorted({r["区"] for r in rows}):
            zs = [r for r in rows if r["区"] == zone]
            L.append(f"- **{zone}**：" + "、".join(buy_text(r) for r in zs))
        L.append("")
    if sh["常备"]:
        L.append(pantry_text(sh) + "\n")
    if sh.get("已有"):
        L.append("家里已有、没算进去的（这周大约要用这么多，看看够不够）："
                 + "、".join(f"{r['名']} {r['克']:g} 克" for r in sh["已有"]) + "\n")
    if trace_text(sh):
        L.append(trace_text(sh) + "\n")
    if p["提醒"]:
        L.append("## 要留意的\n")
        for t in p["提醒"]:
            L.append(f"- {t}")
        L.append("")
    return "\n".join(L)


def prices_csv(path) -> None:
    lines = ["名称,单价,单位,备注"]
    for name in sorted(data().ing):
        ing = data().ing[name]
        if ing.pantry or ing.price <= 0:
            continue
        lines.append(f"{name},{ing.price:g},{ing.unit},每{ing.unit_g:g}克")
    Path(path).write_text("\n".join(lines) + "\n", encoding="utf-8-sig")


def read_prices(path) -> dict:
    p = Path(path).expanduser()
    if not p.exists():
        raise UserError(f"找不到 {p.name}")
    out = {}
    with p.open(encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            name = (r.get("名称") or "").strip()
            if not name:
                continue
            v = num(r.get("单价"))
            if v <= 0:
                raise UserError(f"{p.name} 里「{name}」的单价要大于 0")
            if name not in data().ing:
                raise UserError(f"{p.name} 里「{name}」不在食材表里，改成表里的名字")
            out[name] = v
    return out
