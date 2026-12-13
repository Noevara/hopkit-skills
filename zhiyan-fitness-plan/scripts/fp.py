"""健身训练计划：按训练目标、每周次数、每次分钟、器械条件和禁忌部位，排 4–12 周周期化训练
（基础适应 → 主训 → 减载），配动作、组数、次数、组间休息，算每周各部位容量和渐进幅度，
出训练计划.xlsx（周计划、动作明细、容量统计、打卡表）和训练提醒.ics。

全部在本机算：不联网、不调模型、不上传数据。"""
from __future__ import annotations

import argparse
import hashlib
import re
import sys
from datetime import date, datetime, timedelta, timezone, time as dtime
from pathlib import Path

import hk_route as hk

DISCLAIM = ("训练计划只是按常见训练原则排的参考，不是医疗建议。有伤、有慢病、术后恢复期、孕期，"
            "先问医生和康复师再练；训练中疼、麻、头晕立刻停，别硬撑。")

GOALS = ["增肌", "减脂", "力量", "体能"]
LEVELS = ["新手", "进阶", "熟练"]
EQUIPS = ["杠铃", "哑铃", "器械", "自重", "弹力带"]
PARTS = ["胸", "背", "腿", "肩", "臂", "核心", "全身"]
JOINTS = ["腰", "膝", "肩", "腕", "肘", "颈", "踝", "髋"]
WEEKDAYS = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]

# 目标 → 组数、次数、组间、负荷提示
GOAL_SPEC = {
    "增肌": dict(sets=3, reps=10, rest=90, note="RPE 7–8，每组留 1–2 次余力，动作下放 2 秒"),
    "力量": dict(sets=4, reps=5, rest=150, note="RPE 7–9，只在动作稳的前提下加重，宁慢不晃"),
    "减脂": dict(sets=3, reps=15, rest=45, note="RPE 6–7，组间少歇，练完接 20–30 分钟快走"),
    "体能": dict(sets=3, reps=15, rest=45, note="RPE 6–7，动作之间少歇，按循环做"),
}

TIER_CAP = {"新手": 2, "进阶": 3, "熟练": 3}
EQUIP_RANK = {"杠铃": 0, "哑铃": 1, "器械": 2, "自重": 3, "弹力带": 4}


def _ex(name, part, equip, kind, pat, sl, sh, rl, rh, rest, tier, tags=""):
    return dict(name=name, part=part, equip=equip, kind=kind, pat=pat,
                sets_lo=sl, sets_hi=sh, reps_lo=rl, reps_hi=rh, rest=rest,
                tier=tier, tags=tuple(t for t in tags.split(",") if t))


# 动作库（72 个）：名称、部位、器械、类型、动作模式、组数范围、次数范围、组间秒、难度、关节负担
EXERCISES = [
    # 胸
    _ex("杠铃平板卧推", "胸", "杠铃", "复合", "水平推", 3, 5, 5, 10, 120, 2, "肩"),
    _ex("哑铃平板卧推", "胸", "哑铃", "复合", "水平推", 3, 4, 8, 12, 90, 1),
    _ex("上斜哑铃卧推", "胸", "哑铃", "复合", "上斜推", 3, 4, 8, 12, 90, 1),
    _ex("上斜杠铃卧推", "胸", "杠铃", "复合", "上斜推", 3, 4, 6, 10, 120, 2, "肩"),
    _ex("器械推胸", "胸", "器械", "复合", "水平推", 3, 4, 10, 15, 75, 1),
    _ex("俯卧撑", "胸", "自重", "复合", "水平推", 3, 4, 10, 20, 60, 1, "腕"),
    _ex("跪姿俯卧撑", "胸", "自重", "复合", "水平推", 3, 4, 10, 20, 60, 1),
    _ex("双杠臂屈伸", "胸", "自重", "复合", "水平推", 3, 4, 6, 12, 90, 2, "肩,肘"),
    _ex("哑铃飞鸟", "胸", "哑铃", "孤立", "夹胸", 3, 3, 12, 15, 60, 1, "肩"),
    _ex("蝴蝶机夹胸", "胸", "器械", "孤立", "夹胸", 3, 3, 12, 15, 60, 1),
    _ex("弹力带推胸", "胸", "弹力带", "复合", "水平推", 3, 3, 12, 20, 60, 1),
    # 背
    _ex("引体向上", "背", "自重", "复合", "垂直拉", 3, 5, 4, 10, 120, 3, "肩,肘"),
    _ex("高位下拉", "背", "器械", "复合", "垂直拉", 3, 4, 8, 12, 90, 1),
    _ex("杠铃划船", "背", "杠铃", "复合", "水平拉", 3, 4, 6, 10, 120, 2, "腰"),
    _ex("哑铃单臂划船", "背", "哑铃", "复合", "水平拉", 3, 4, 8, 12, 75, 1),
    _ex("坐姿绳索划船", "背", "器械", "复合", "水平拉", 3, 4, 10, 15, 75, 1),
    _ex("器械划船", "背", "器械", "复合", "水平拉", 3, 4, 10, 15, 75, 1),
    _ex("直臂下压", "背", "器械", "孤立", "肩伸", 3, 3, 12, 15, 60, 1),
    _ex("弹力带划船", "背", "弹力带", "复合", "水平拉", 3, 4, 12, 20, 60, 1),
    _ex("自重划船", "背", "自重", "复合", "水平拉", 3, 4, 8, 15, 75, 2),
    _ex("俯卧挺身", "背", "自重", "孤立", "竖脊", 3, 3, 10, 15, 60, 2, "腰"),
    # 腿
    _ex("杠铃深蹲", "腿", "杠铃", "复合", "蹲", 3, 5, 5, 10, 150, 2, "膝,腰"),
    _ex("哑铃高脚杯深蹲", "腿", "哑铃", "复合", "蹲", 3, 4, 10, 15, 90, 1, "膝"),
    _ex("腿举", "腿", "器械", "复合", "蹲", 3, 4, 10, 15, 90, 1, "膝"),
    _ex("保加利亚分腿蹲", "腿", "哑铃", "复合", "单腿蹲", 3, 4, 8, 12, 90, 2, "膝"),
    _ex("箭步蹲", "腿", "自重", "复合", "单腿蹲", 3, 4, 10, 15, 75, 1, "膝"),
    _ex("罗马尼亚硬拉", "腿", "杠铃", "复合", "铰链", 3, 4, 8, 12, 120, 2, "腰"),
    _ex("哑铃罗马尼亚硬拉", "腿", "哑铃", "复合", "铰链", 3, 4, 10, 15, 90, 1, "腰"),
    _ex("杠铃臀推", "腿", "杠铃", "复合", "髋伸", 3, 4, 8, 12, 90, 2),
    _ex("臀桥", "腿", "自重", "复合", "髋伸", 3, 4, 12, 20, 60, 1),
    _ex("腿弯举", "腿", "器械", "孤立", "腿后侧", 3, 4, 10, 15, 60, 1),
    _ex("腿屈伸", "腿", "器械", "孤立", "腿前侧", 3, 4, 12, 15, 60, 1, "膝"),
    _ex("哑铃提踵", "腿", "哑铃", "孤立", "小腿", 3, 4, 15, 20, 45, 1),
    _ex("站姿提踵", "腿", "自重", "孤立", "小腿", 3, 4, 15, 25, 45, 1),
    _ex("弹力带侧步走", "腿", "弹力带", "孤立", "髋外展", 3, 3, 15, 20, 45, 1),
    # 肩
    _ex("杠铃站姿推举", "肩", "杠铃", "复合", "垂直推", 3, 5, 5, 8, 120, 2, "肩,腰"),
    _ex("哑铃坐姿肩推", "肩", "哑铃", "复合", "垂直推", 3, 4, 8, 12, 90, 1, "肩"),
    _ex("器械肩推", "肩", "器械", "复合", "垂直推", 3, 4, 10, 15, 75, 1, "肩"),
    _ex("靠墙倒立撑", "肩", "自重", "复合", "垂直推", 3, 3, 6, 12, 90, 3, "肩,腕"),
    _ex("哑铃侧平举", "肩", "哑铃", "孤立", "肩孤立", 3, 4, 12, 15, 45, 1, "肩"),
    _ex("弹力带侧平举", "肩", "弹力带", "孤立", "肩孤立", 3, 3, 15, 20, 45, 1),
    _ex("哑铃前平举", "肩", "哑铃", "孤立", "肩孤立", 3, 3, 12, 15, 45, 1, "肩"),
    _ex("哑铃俯身飞鸟", "肩", "哑铃", "孤立", "后束", 3, 3, 12, 15, 45, 1, "腰"),
    _ex("弹力带面拉", "肩", "弹力带", "孤立", "后束", 3, 3, 15, 20, 45, 1),
    _ex("器械反向飞鸟", "肩", "器械", "孤立", "后束", 3, 3, 12, 15, 45, 1),
    # 臂
    _ex("杠铃弯举", "臂", "杠铃", "孤立", "二头", 3, 4, 8, 12, 60, 1, "腕"),
    _ex("哑铃交替弯举", "臂", "哑铃", "孤立", "二头", 3, 4, 10, 12, 60, 1),
    _ex("锤式弯举", "臂", "哑铃", "孤立", "二头", 3, 3, 10, 15, 60, 1),
    _ex("弹力带弯举", "臂", "弹力带", "孤立", "二头", 3, 3, 15, 20, 45, 1),
    _ex("器械弯举", "臂", "器械", "孤立", "二头", 3, 3, 10, 15, 60, 1),
    _ex("窄距卧推", "臂", "杠铃", "复合", "三头", 3, 4, 6, 10, 120, 2, "肩,腕"),
    _ex("绳索下压", "臂", "器械", "孤立", "三头", 3, 4, 10, 15, 60, 1),
    _ex("哑铃颈后臂屈伸", "臂", "哑铃", "孤立", "三头", 3, 3, 10, 15, 60, 1, "肩,肘"),
    _ex("凳上反屈伸", "臂", "自重", "孤立", "三头", 3, 3, 10, 15, 60, 1, "肩,肘"),
    _ex("弹力带下压", "臂", "弹力带", "孤立", "三头", 3, 3, 15, 20, 45, 1),
    # 核心
    _ex("卷腹", "核心", "自重", "孤立", "核心", 3, 3, 15, 20, 45, 1, "颈"),
    _ex("仰卧抬腿", "核心", "自重", "孤立", "核心", 3, 3, 12, 15, 45, 1, "腰"),
    _ex("死虫", "核心", "自重", "孤立", "核心", 3, 3, 10, 15, 45, 1),
    _ex("俄罗斯转体", "核心", "自重", "孤立", "核心", 3, 3, 15, 20, 45, 1, "腰"),
    _ex("侧平板支撑", "核心", "自重", "孤立", "核心", 3, 3, 20, 40, 45, 1, "肩"),
    _ex("平板支撑", "核心", "自重", "孤立", "核心", 3, 3, 30, 45, 45, 1, "肩"),
    _ex("鸟狗", "核心", "自重", "孤立", "核心", 3, 3, 10, 12, 45, 1),
    _ex("悬垂举腿", "核心", "自重", "孤立", "核心", 3, 3, 8, 12, 60, 3, "肩"),
    _ex("健腹轮", "核心", "自重", "孤立", "核心", 3, 3, 8, 12, 60, 3, "腰"),
    _ex("弹力带抗旋", "核心", "弹力带", "孤立", "核心", 3, 3, 10, 15, 45, 1),
    _ex("登山跑", "核心", "自重", "复合", "核心", 3, 3, 20, 30, 45, 1, "腕,膝"),
    # 全身
    _ex("波比跳", "全身", "自重", "复合", "全身", 3, 3, 8, 12, 60, 2, "膝,腕"),
    _ex("深蹲推举", "全身", "哑铃", "复合", "全身", 3, 3, 10, 15, 60, 1, "肩,膝"),
    _ex("哑铃农夫行走", "全身", "哑铃", "复合", "全身", 3, 3, 20, 30, 60, 1, "腰"),
    _ex("高抬腿", "全身", "自重", "复合", "全身", 3, 3, 20, 40, 45, 1, "膝"),
    _ex("开合跳", "全身", "自重", "复合", "全身", 3, 3, 20, 30, 45, 1, "膝,踝"),
    _ex("弹力带抗旋推", "全身", "弹力带", "复合", "全身", 3, 3, 10, 15, 45, 1),
]

# 训练日模板：(部位, 动作模式, 想要的类型)，按优先级排，时间不够先砍后面的
TEMPLATES = {
    "全身A": [("腿", "蹲", "复合"), ("胸", "水平推", "复合"), ("背", "水平拉", "复合"),
              ("肩", "垂直推", "复合"), ("核心", "核心", "孤立")],
    "全身B": [("腿", "铰链", "复合"), ("背", "垂直拉", "复合"), ("胸", "上斜推", "复合"),
              ("腿", "腿后侧", "孤立"), ("臂", "二头", "孤立"), ("核心", "核心", "孤立")],
    "全身C": [("腿", "单腿蹲", "复合"), ("背", "水平拉", "复合"), ("肩", "肩孤立", "孤立"),
              ("臂", "三头", "孤立"), ("核心", "核心", "孤立")],
    "上肢A": [("胸", "水平推", "复合"), ("背", "水平拉", "复合"), ("肩", "垂直推", "复合"),
              ("背", "垂直拉", "复合"), ("臂", "二头", "孤立"), ("臂", "三头", "孤立")],
    "上肢B": [("胸", "上斜推", "复合"), ("背", "垂直拉", "复合"), ("肩", "肩孤立", "孤立"),
              ("胸", "夹胸", "孤立"), ("臂", "三头", "孤立"), ("核心", "核心", "孤立")],
    "下肢A": [("腿", "蹲", "复合"), ("腿", "铰链", "复合"), ("腿", "腿前侧", "孤立"),
              ("腿", "小腿", "孤立"), ("核心", "核心", "孤立")],
    "下肢B": [("腿", "单腿蹲", "复合"), ("腿", "腿后侧", "孤立"), ("腿", "髋外展", "孤立"),
              ("腿", "小腿", "孤立"), ("核心", "核心", "孤立")],
    "推": [("胸", "水平推", "复合"), ("肩", "垂直推", "复合"), ("胸", "夹胸", "孤立"),
           ("肩", "肩孤立", "孤立"), ("臂", "三头", "孤立")],
    "推B": [("肩", "垂直推", "复合"), ("胸", "上斜推", "复合"), ("胸", "夹胸", "孤立"),
            ("臂", "三头", "孤立"), ("肩", "肩孤立", "孤立")],
    "拉": [("背", "垂直拉", "复合"), ("背", "水平拉", "复合"), ("肩", "后束", "孤立"),
           ("臂", "二头", "孤立"), ("核心", "核心", "孤立")],
    "拉B": [("背", "水平拉", "复合"), ("背", "肩伸", "孤立"), ("肩", "后束", "孤立"),
            ("臂", "二头", "孤立"), ("核心", "核心", "孤立")],
    "腿": [("腿", "蹲", "复合"), ("腿", "铰链", "复合"), ("腿", "腿前侧", "孤立"),
           ("腿", "小腿", "孤立"), ("核心", "核心", "孤立")],
    "腿B": [("腿", "单腿蹲", "复合"), ("腿", "腿后侧", "孤立"), ("腿", "髋外展", "孤立"),
            ("腿", "小腿", "孤立"), ("核心", "核心", "孤立")],
    "核心日": [("核心", "核心", "孤立"), ("核心", "核心", "孤立"), ("全身", "全身", "复合"),
               ("全身", "全身", "复合")],
}

SPLIT_NAME = {"推": "推（胸肩三头）", "推B": "推（肩胸三头）", "拉": "拉（背二头）", "拉B": "拉（背二头）",
              "腿": "腿", "腿B": "腿（单腿为主）", "上肢A": "上肢", "上肢B": "上肢",
              "下肢A": "下肢", "下肢B": "下肢", "全身A": "全身", "全身B": "全身",
              "全身C": "全身", "核心日": "核心 + 有氧"}

SPLITS = {
    1: ["全身A"],
    2: ["全身A", "全身B"],
    3: ["全身A", "全身B", "全身C"],
    4: ["上肢A", "下肢A", "上肢B", "下肢B"],
    5: ["推", "拉", "腿", "上肢A", "下肢A"],
    6: ["推", "拉", "腿", "推B", "拉B", "腿B"],
    7: ["推", "拉", "腿", "推B", "拉B", "腿B", "核心日"],
}

DAY_SLOTS = {
    1: [2],
    2: [1, 4],
    3: [0, 2, 4],
    4: [0, 1, 3, 4],
    5: [0, 1, 3, 4, 5],
    6: [0, 1, 2, 3, 4, 5],
    7: [0, 1, 2, 3, 4, 5, 6],
}

# 器械条件的各种写法
EQUIP_ALIAS = [
    ("杠铃", "杠铃"), ("哑铃", "哑铃"), ("固定器械", "器械"), ("器械", "器械"),
    ("自重", "自重"), ("徒手", "自重"), ("弹力带", "弹力带"), ("阻力带", "弹力带"),
]
FULL_EQUIP_HINT = ("齐全", "都有", "全套", "健身房", "器械全")
# 禁忌写法
JOINT_ALIAS = [("腰椎", "腰"), ("腰", "腰"), ("膝盖", "膝"), ("膝关节", "膝"), ("膝", "膝"),
               ("肩", "肩"), ("手腕", "腕"), ("腕", "腕"), ("手肘", "肘"), ("肘", "肘"),
               ("颈椎", "颈"), ("颈", "颈"), ("脚踝", "踝"), ("踝", "踝"), ("髋", "髋")]
# 禁忌「腰」时必须排除的动作（按名字再兜一层）
BLOCK_BY_NAME = {"腰": ("硬拉", "深蹲", "早安", "体前屈", "挺身", "杠铃划船", "农夫行走")}

GOAL_ALIAS = {
    "增肌": ["增肌", "增重", "长肌肉", "肌肉量", "围度", "增肌塑形"],
    "减脂": ["减脂", "减重", "减肥", "瘦身", "掉秤", "减脂塑形"],
    "力量": ["力量", "力量举", "力量训练", "提升力量", "三大项"],
    "体能": ["体能", "耐力", "心肺", "综合体能", "身体素质"],
}
LEVEL_ALIAS = {"新手": ["新手", "初级", "入门", "零基础", "小白", "刚开始"],
               "进阶": ["进阶", "中级", "有基础", "练了一年", "一年以上"],
               "熟练": ["熟练", "高级", "老手", "高手", "多年"]}

HEAD_ALIAS = {
    "name": ["姓名", "名字", "昵称", "训练者", "用户", "会员"],
    "goal": ["训练目标", "目标", "目的", "想练什么"],
    "days": ["每周次数", "每周训练次数", "一周几次", "每周练几次", "频次", "每周频次", "次数"],
    "minutes": ["每次分钟", "每次时长", "单次分钟", "单次时长", "每次多少分钟", "时长", "分钟"],
    "equip": ["器械条件", "可用器械", "器材", "器械", "条件"],
    "conflict": ["禁忌部位", "禁忌", "伤病", "受伤部位", "限制部位", "不能练"],
    "level": ["水平", "训练水平", "经验", "基础", "级别"],
    "memo": ["备注", "说明", "其他"],
}


# ---------- 读表 / 认值 ----------


def norm(s):
    if s is None:
        return ""
    t = str(s).replace("\u3000", " ").strip()
    t = t.replace("（", "(").replace("）", ")").replace("，", ",").replace("、", ",")
    return re.sub(r"\s+", "", t)


def to_int(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return int(v)
    m = re.search(r"-?\d+", str(v or ""))
    return int(m.group()) if m else None


def match_alias(text, table):
    t = norm(text)
    for key, names in table.items():
        for n in names:
            if n in t:
                return key
    return None


def match_goal(text):
    v = norm(text)
    if v in GOALS:
        return v
    for g, names in GOAL_ALIAS.items():
        if any(n in v for n in names):
            return g
    return None


def match_level(text):
    v = norm(text)
    if v in LEVELS:
        return v
    for lv, names in LEVEL_ALIAS.items():
        if any(n in v for n in names):
            return lv
    return None


def parse_equip(text):
    s = norm(text)
    if not s:
        return set(), "空着"
    if any(k in s for k in FULL_EQUIP_HINT) and "只有" not in s:
        return set(EQUIPS), ""
    found = set()
    bad = []
    chunks = [c for c in re.split(r"[,+/和及]", s) if c]
    for c in chunks:
        hit = None
        for k, v in EQUIP_ALIAS:
            if k in c:
                hit = v
                break
        if hit:
            found.add(hit)
        elif c not in ("只有", "仅", "只有有", "有"):
            bad.append(c)
    if not found:
        return set(), "，".join(bad) if bad else "认不出"
    found.add("自重")  # 自重动作总能做
    return found, ""


def parse_conflict(text):
    s = norm(text)
    if not s or s in ("无", "没有", "暂无", "0", "-", "/"):
        return set()
    found = set()
    for k, v in JOINT_ALIAS:
        if k in s:
            found.add(v)
    return found


def find_sheet(wb):
    for ws in wb.worksheets:
        for r in range(1, min(7, ws.max_row + 1)):
            vals = [norm(c.value) for c in ws[r]]
            if any(any(a in v for a in HEAD_ALIAS["name"]) for v in vals):
                return ws, r
    ws = wb.worksheets[0]
    return ws, 1


def load_people(f):
    """读训练目标表，返回 (people, issues, meta)"""
    from openpyxl import load_workbook
    wb = load_workbook(str(f), data_only=True)
    ws, hrow = find_sheet(wb)
    heads = {}
    for j, c in enumerate(ws[hrow], 1):
        h = norm(c.value)
        for key, names in HEAD_ALIAS.items():
            if key in heads:
                continue
            if any(n in h for n in names):
                heads[key] = j
                break
    people, issues = [], []
    for k in ("name", "goal", "days", "minutes"):
        if k not in heads:
            cn = {"name": "姓名", "goal": "训练目标", "days": "每周次数", "minutes": "每次分钟"}[k]
            issues.append(f"表头没有「{cn}」这一列：在第 {hrow} 行加一列表头写「{cn}」。")
    if issues:
        return [], issues, {"sheet": ws.title, "header": hrow}
    for r in range(hrow + 1, ws.max_row + 1):
        row = [ws.cell(r, j).value for j in range(1, ws.max_column + 1)]
        if not any(norm(v) for v in row):
            continue
        p = {"row": r}
        p["name"] = norm(row[heads["name"] - 1]) or f"第{r}行"
        raw_goal = row[heads["goal"] - 1]
        p["goal"] = match_goal(raw_goal)
        p["goal_raw"] = raw_goal
        p["days"] = to_int(row[heads["days"] - 1])
        p["days_raw"] = row[heads["days"] - 1]
        p["minutes"] = to_int(row[heads["minutes"] - 1])
        p["minutes_raw"] = row[heads["minutes"] - 1]
        eq_raw = row[heads["equip"] - 1] if "equip" in heads else ""
        p["equip_raw"] = eq_raw
        p["equip"], eq_bad = parse_equip(eq_raw)
        p["conflict_raw"] = row[heads["conflict"] - 1] if "conflict" in heads else ""
        p["conflict"] = parse_conflict(p["conflict_raw"])
        lv_raw = row[heads["level"] - 1] if "level" in heads else "新手"
        p["level"] = match_level(lv_raw) or "新手"
        p["level_raw"] = lv_raw
        p["memo"] = norm(row[heads["memo"] - 1]) if "memo" in heads else ""

        if p["goal"] is None:
            issues.append(f"第 {r} 行〔{p['name']}〕训练目标「{norm(raw_goal)}」认不出：改成 "
                          f"{' / '.join(GOALS)} 之一。")
        d = p["days"]
        if d is None:
            issues.append(f"第 {r} 行〔{p['name']}〕每周次数「{norm(p['days_raw'])}」不是数字："
                          f"改成 1–7 的整数，比如 4。")
        elif d <= 0 or d > 7:
            issues.append(f"第 {r} 行〔{p['name']}〕每周次数是 {d}：改成 1–7 的整数。"
                          f"一周练 0 天不用排计划；想天天练最多写 7，其中一个训练日排核心 + 有氧。")
        m = p["minutes"]
        if m is None:
            issues.append(f"第 {r} 行〔{p['name']}〕每次分钟「{norm(p['minutes_raw'])}」不是数字："
                          f"改成 15–180 的整数，比如 60。")
        elif m < 15:
            issues.append(f"第 {r} 行〔{p['name']}〕每次分钟是 {m}：改成 20–120。"
                          f"少于 15 分钟热身一做完就该收工了，排不出有效训练，建议至少 30。")
        elif m > 180:
            issues.append(f"第 {r} 行〔{p['name']}〕每次分钟是 {m}：改成 20–120。"
                          f"单次超过 3 小时多半是排错了，拆成早晚两次更合适。")
        if "equip" not in heads:
            issues.append(f"表头没有「器械条件」这一列：第 {hrow} 行加上，写 齐全 或 只有哑铃 / 只有自重。")
        elif not p["equip"]:
            issues.append(f"第 {r} 行〔{p['name']}〕器械条件「{norm(eq_raw)}」认不出：写 杠铃、哑铃、"
                          f"器械、自重、弹力带 里的一个或几个，用顿号隔开；只有一种就写「只有哑铃」。")
        if "conflict" not in heads:
            p["conflict"] = set()
        people.append(p)
    names = [p["name"] for p in people]
    for n in dict.fromkeys(names):
        if names.count(n) > 1:
            issues.append(f"姓名「{n}」出现了 {names.count(n)} 次：改成不一样的，不然输出的表分不清是谁。")
    if not people:
        issues.append("表里一个人也没读到：从表头下一行开始，一行写一个人。")
    return people, issues, {"sheet": ws.title, "header": hrow}


# ---------- 选动作 ----------


def blocked_by_name(ex, conflicts):
    for j in conflicts:
        for w in BLOCK_BY_NAME.get(j, ()):
            if w in ex["name"]:
                return True
    return False


def pick_exercise(part, pat, kind, equip, conflicts, level, used, week_used, rank=None):
    rank = rank or EQUIP_RANK
    cap = TIER_CAP[level]

    def ok(e):
        return (e["part"] == part and e["equip"] in equip
                and not (set(e["tags"]) & conflicts)
                and not blocked_by_name(e, conflicts)
                and e["tier"] <= cap and e["name"] not in used)

    cands = [e for e in EXERCISES if ok(e) and e["pat"] == pat]
    if not cands:
        cands = [e for e in EXERCISES if ok(e)]
    if not cands:
        return None
    cands.sort(key=lambda e: (e["kind"] != kind, week_used.get(e["name"], 0),
                              rank.get(e["equip"], 9), e["tier"]))
    return cands[0]


def prescribe(ex, goal, level):
    g = GOAL_SPEC[goal]
    reps = min(max(g["reps"], ex["reps_lo"]), ex["reps_hi"])
    sets = min(max(g["sets"], ex["sets_lo"]), ex["sets_hi"])
    if level == "新手":
        sets = max(2, min(sets, 3))
    rest = ex["rest"]
    if goal == "力量":
        rest = min(180, int(round(rest * 1.2 / 15.0)) * 15)
    elif goal in ("减脂", "体能"):
        rest = max(30, min(rest, 60))
    return sets, reps, rest


def build_items(p):
    """按人排训练日，返回 (sessions, items)"""
    equip, conflicts, goal, level = p["equip"], p["conflict"], p["goal"], p["level"]
    split = SPLITS[p["days"]]
    slots = DAY_SLOTS[p["days"]]
    budget = max(10, p["minutes"] - 10) * 60
    order = [e for e in EQUIPS if e in equip]
    rank = {e: i for i, e in enumerate(order)}
    sessions, items, week_used = [], [], {}
    for si, (key, wd) in enumerate(zip(split, slots)):
        used = set()
        chosen, spent = [], 0
        for part, pat, kind in TEMPLATES[key]:
            ex = pick_exercise(part, pat, kind, equip, conflicts, level, used, week_used, rank)
            if ex is None:
                continue
            sets, reps, rest = prescribe(ex, goal, level)
            est = sets * (reps * 3 + rest)
            if chosen and spent + est > budget and len(chosen) >= 3:
                continue
            if not chosen and est > budget and p["minutes"] <= 20:
                continue
            spent += est
            used.add(ex["name"])
            week_used[ex["name"]] = week_used.get(ex["name"], 0) + 1
            it = dict(ex=ex, sets=sets, reps=reps, rest=rest, si=si,
                      note=GOAL_SPEC[goal]["note"])
            chosen.append(it)
            items.append(it)
        if chosen:
            sessions.append(dict(key=key, weekday=wd, items=chosen))
    return sessions, items


# ---------- 周期 / 容量 ----------


def week_types(weeks, goal):
    label = {"增肌": "增肌期", "力量": "力量期", "减脂": "减脂期", "体能": "体能期"}[goal]
    if weeks <= 9:
        seq = ["base"] * 2 + ["main"] * (weeks - 3) + ["deload"]
    else:
        m1 = min(6, max(4, weeks - 6))
        m2 = weeks - 4 - m1
        seq = ["base"] * 2 + ["main"] * m1 + ["deload"] + ["main"] * m2 + ["deload"]
    out = []
    for i, k in enumerate(seq, 1):
        out.append(dict(no=i, kind=k,
                        phase={"base": "基础适应", "main": label, "deload": "减载"}[k],
                        main=k == "main", deload=k == "deload"))
    return out


def totals(items):
    by_part = {p: 0 for p in PARTS}
    for it in items:
        by_part[it["ex"]["part"]] += it["sets"] * it["reps"]
    return by_part, sum(by_part.values())


def progress(items, prev_part, prev_total, cursor, limit_sec):
    """主训期每周加量：给一部分动作加 1 组（到顶后加 1 次）；
    任一部份、总量涨幅不超过 10%，单次时长不超过用户填的分钟数"""
    target = max(1, round(len(items) * 0.3))
    done = tried = 0
    cur_part, cur_total = dict(prev_part), prev_total
    n = len(items)

    def sess_sec(si):
        return 600 + sum(i["sets"] * (i["reps"] * 3 + i["rest"]) for i in items if i["si"] == si)

    while done < target and tried < n:
        it = items[(cursor + tried) % n]
        tried += 1
        ex, part, si = it["ex"], it["ex"]["part"], it["si"]
        cap_part = prev_part.get(part, 0) * 1.10 + 0.01
        cap_total = prev_total * 1.10 + 0.01
        if it["sets"] < ex["sets_hi"]:
            add = it["reps"]
            if cur_part[part] + add <= cap_part and cur_total + add <= cap_total:
                it["sets"] += 1
                if sess_sec(si) <= limit_sec:
                    cur_part[part] += add
                    cur_total += add
                    done += 1
                    continue
                it["sets"] -= 1
        if it["reps"] < ex["reps_hi"]:
            add = it["sets"]
            if cur_part[part] + add <= cap_part and cur_total + add <= cap_total:
                it["reps"] += 1
                if sess_sec(si) <= limit_sec:
                    cur_part[part] += add
                    cur_total += add
                    done += 1
                    continue
                it["reps"] -= 1
    return (cursor + tried) % n


def deload_snapshot(items, prev_total):
    """减载：从峰值一组一组往下砍（先砍量最大的动作），压到上一周的 60% 左右"""
    snap = [dict(it) for it in items]

    def vol():
        return sum(i["sets"] * i["reps"] for i in snap)

    if not prev_total:
        for it in snap:
            it["sets"] = max(2, round(it["sets"] * 0.6))
        return snap
    target = prev_total * 0.605
    guard = 0
    while vol() > target and guard < 400:
        cands = [it for it in snap if it["sets"] > 2]
        if not cands:
            cands = [it for it in snap if it["reps"] > it["ex"]["reps_lo"]]
            if not cands:
                break
            max(cands, key=lambda x: x["sets"] * x["reps"])["reps"] -= 1
        else:
            max(cands, key=lambda x: x["sets"] * x["reps"])["sets"] -= 1
        guard += 1
    return snap


def make_plan(p, weeks):
    sessions, items = build_items(p)
    types = week_types(weeks, p["goal"])
    plan_weeks = []
    prev_train_part = prev_train_total = None
    prev_week_total = None
    cursor = 0
    for t in types:
        if t["deload"]:
            snap = deload_snapshot(items, prev_week_total or 1)
        else:
            if t["main"] and prev_train_total:
                cursor = progress(items, prev_train_part, prev_train_total, cursor,
                                  p["minutes"] * 60)
            snap = [dict(it) for it in items]
        by_part, total = totals(snap)
        if t["deload"]:
            inc = (total - prev_week_total) / prev_week_total if prev_week_total else None
        elif prev_train_total:
            inc = (total - prev_train_total) / prev_train_total
        else:
            inc = None
        note = ""
        if t["main"] and inc is not None and inc < 0.01:
            note = "本周不增量：同样组数下加重 2.5–5 kg，或最后一组多做到力竭前 1 次"
        if t["deload"]:
            note = "减载周：组数降到 6 成，重量降 10%，睡好吃好"
        plan_weeks.append(dict(no=t["no"], phase=t["phase"], kind=t["kind"],
                               deload=t["deload"], items=snap, by_part=by_part,
                               total=total, inc=inc, note=note))
        prev_week_total = total
        if not t["deload"]:
            prev_train_part, prev_train_total = by_part, total
    return dict(person=p, sessions=sessions, items=items, weeks=plan_weeks)


def week_sessions(plan, wk):
    out = []
    for si, sess in enumerate(plan["sessions"]):
        its = [i for i in wk["items"] if i["si"] == si]
        if its:
            out.append(dict(key=sess["key"], weekday=sess["weekday"], items=its))
    return out


def day_minutes(items):
    return int(round(10 + sum(i["sets"] * (i["reps"] * 3 + i["rest"]) for i in items) / 60.0))


# ---------- 出 Excel ----------


def _head(ws, row, cols, widths=None):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(cols, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center")
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = f"A{row + 1}"


def _title(ws, text, span):
    from openpyxl.styles import Alignment, Font
    ws.cell(1, 1, text).font = Font(bold=True, size=12)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.cell(1, 1).alignment = Alignment(horizontal="left")


def write_xlsx(out, plans, weeks, start):
    from openpyxl import Workbook
    wb = Workbook()

    # 1 周计划
    ws = wb.active
    ws.title = "周计划"
    _title(ws, "健身训练计划·周计划（周容量 = 本周全部动作 组数×次数 的和）", 10)
    cols = ["姓名", "周次", "阶段", "星期", "安排", "部位", "动作数", "组数", "容量(组×次)", "预计分钟"]
    _head(ws, 2, cols, [10, 7, 10, 7, 18, 16, 8, 7, 12, 10])
    r = 3
    for plan in plans:
        name = plan["person"]["name"]
        for wk in plan["weeks"]:
            sess = {s["weekday"]: s for s in week_sessions(plan, wk)}
            for d in range(7):
                s = sess.get(d)
                if s:
                    parts = "、".join(dict.fromkeys(i["ex"]["part"] for i in s["items"]))
                    sets = sum(i["sets"] for i in s["items"])
                    vol = sum(i["sets"] * i["reps"] for i in s["items"])
                    ws.append([name, wk["no"], wk["phase"], WEEKDAYS[d],
                               f"练：{SPLIT_NAME[s['key']]}", parts, len(s["items"]),
                               sets, vol, day_minutes(s["items"])])
                else:
                    ws.append([name, wk["no"], wk["phase"], WEEKDAYS[d], "休息 / 散步 20 分钟",
                               "—", 0, 0, 0, 0])
                r += 1
    # 备注列：按周写在本周第一行，放在 K 列
    from openpyxl.styles import Font, PatternFill
    for c in (ws.cell(2, 11, "备注"),):
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    from openpyxl.utils import get_column_letter
    ws.column_dimensions[get_column_letter(11)].width = 46
    rr = 3
    for plan in plans:
        for wk in plan["weeks"]:
            if wk["note"]:
                ws.cell(rr, 11, wk["note"])
            rr += 7

    # 2 动作明细
    ws = wb.create_sheet("动作明细")
    _title(ws, "健身训练计划·动作明细（按周排，减载周组数自动降；备注里是负荷提示）", 13)
    cols = ["姓名", "周次", "阶段", "训练日", "顺序", "动作", "部位", "器械", "类型",
            "组数", "次数", "组间休息(秒)", "备注"]
    _head(ws, 2, cols, [10, 7, 10, 16, 6, 16, 7, 8, 7, 6, 6, 12, 42])
    for plan in plans:
        name = plan["person"]["name"]
        for wk in plan["weeks"]:
            for s in week_sessions(plan, wk):
                for k, it in enumerate(s["items"], 1):
                    ws.append([name, wk["no"], wk["phase"],
                               f"{WEEKDAYS[s['weekday']]}·{s['key']}", k, it["ex"]["name"],
                               it["ex"]["part"], it["ex"]["equip"], it["ex"]["kind"],
                               it["sets"], it["reps"], it["rest"], it["note"]])

    # 3 容量统计
    ws = wb.create_sheet("容量统计")
    _title(ws, "健身训练计划·容量统计（容量 = 组数×次数；比上个训练周 = 跳过减载周比较，主训期每周涨幅 ≤10%）", 9)
    cols = ["姓名", "周次", "阶段", "部位", "组数", "容量(组×次)", "比上个训练周", "相对起始周", "说明"]
    _head(ws, 2, cols, [10, 7, 10, 8, 8, 13, 14, 12, 40])
    for plan in plans:
        name = plan["person"]["name"]
        base = plan["weeks"][0]["total"]
        base_part = plan["weeks"][0]["by_part"]
        for wk in plan["weeks"]:
            for part in PARTS:
                v = wk["by_part"].get(part, 0)
                if not v:
                    continue
                sets = sum(i["sets"] for i in wk["items"] if i["ex"]["part"] == part)
                pct = f"{wk['inc'] * 100:+.0f}%" if wk["inc"] is not None else "起始"
                bp = base_part.get(part, 0)
                rel = f"{v / bp * 100 - 100:+.0f}%" if bp else "起始"
                ws.append([name, wk["no"], wk["phase"], part, sets, v, pct, rel, wk["note"]])
            sets = sum(i["sets"] for i in wk["items"])
            pct = f"{wk['inc'] * 100:+.0f}%" if wk["inc"] is not None else "起始"
            rel = f"{wk['total'] / base * 100 - 100:+.0f}%" if base else "起始"
            ws.append([name, wk["no"], wk["phase"], "合计", sets, wk["total"], pct, rel, wk["note"]])
            ws.cell(ws.max_row, 4).font = Font(bold=True)
    # 小结
    r = ws.max_row + 2
    from openpyxl.styles import Font, PatternFill
    ws.cell(r, 1, "小结").font = Font(bold=True, size=12)
    r += 1
    for j, h in enumerate(["姓名", "起始周容量", "峰值周容量", "减载周容量", "峰值比起始"], 1):
        c = ws.cell(r, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    r += 1
    for plan in plans:
        base = plan["weeks"][0]["total"]
        peak = max(w["total"] for w in plan["weeks"] if not w["deload"])
        dl = [w["total"] for w in plan["weeks"] if w["deload"]]
        ws.cell(r, 1, plan["person"]["name"])
        ws.cell(r, 2, base)
        ws.cell(r, 3, peak)
        ws.cell(r, 4, dl[-1] if dl else "—")
        ws.cell(r, 5, f"{peak / base * 100 - 100:+.0f}%" if base else "—")
        r += 1

    # 4 打卡表
    ws = wb.create_sheet("打卡表")
    _title(ws, "健身训练计划·打卡表（打印或用手机表格填；完成组数 / 重量 / 实际次数 / RPE 自己填）", 14)
    cols = ["姓名", "日期", "星期", "训练日", "顺序", "动作", "部位", "计划组数", "计划次数",
            "完成组数", "重量(kg)", "实际次数", "RPE", "备注"]
    _head(ws, 2, cols, [10, 11, 7, 16, 6, 16, 7, 10, 10, 10, 10, 10, 7, 26])
    for plan in plans:
        name = plan["person"]["name"]
        for wk in plan["weeks"]:
            for s in week_sessions(plan, wk):
                d = start + timedelta(weeks=wk["no"] - 1, days=s["weekday"])
                for k, it in enumerate(s["items"], 1):
                    ws.append([name, d.strftime("%Y-%m-%d"), WEEKDAYS[s["weekday"]],
                               f"{wk['no']}周·{s['key']}", k, it["ex"]["name"],
                               it["ex"]["part"], it["sets"], it["reps"], None, None, None, None,
                               ""])

    wb.save(str(out))
    return out


# ---------- 出 ics ----------


def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def ics_fold(line):
    out, cur = [], b""
    for ch in line:
        b = ch.encode("utf-8")
        limit = 75 if not out else 74
        if len(cur) + len(b) > limit:
            out.append(cur)
            cur = b""
        cur += b
    out.append(cur)
    return b"\r\n ".join(out) + b"\r\n"


def write_ics(out, plans, start):
    now = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//hopkit-fitness-plan//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:训练提醒"]
    n = 0
    for plan in plans:
        p = plan["person"]
        for wk in plan["weeks"]:
            for s in week_sessions(plan, wk):
                d = start + timedelta(weeks=wk["no"] - 1, days=s["weekday"])
                st = datetime.combine(d, dtime(18, 30))
                en = st + timedelta(minutes=p["minutes"])
                names = "、".join(i["ex"]["name"] for i in s["items"])
                desc = (f"{p['name']}｜{p['goal']}｜第 {wk['no']} 周（{wk['phase']}）\n"
                        f"动作：{names}\n共 {len(s['items'])} 个动作，约 {day_minutes(s['items'])} 分钟")
                if wk["note"]:
                    desc += "\n" + wk["note"]
                uid = hashlib.md5(f"{p['name']}|{wk['no']}|{s['weekday']}".encode("utf-8")).hexdigest()
                lines += ["BEGIN:VEVENT",
                          f"UID:{uid}@hopkit-fitness-plan",
                          f"DTSTAMP:{now}",
                          f"DTSTART:{st:%Y%m%dT%H%M%S}",
                          f"DTEND:{en:%Y%m%dT%H%M%S}",
                          "SUMMARY:" + ics_esc(f"健身·{p['name']}·{SPLIT_NAME[s['key']]}"),
                          "DESCRIPTION:" + ics_esc(desc),
                          "CATEGORIES:健身",
                          "TRANSP:OPAQUE",
                          "END:VEVENT"]
                n += 1
    lines.append("END:VCALENDAR")
    Path(out).write_bytes(b"".join(ics_fold(x) for x in lines))
    return n


# ---------- 命令 ----------


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "训练目标.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "训练目标"
    ws["A1"] = "训练目标（一行一个人；数字照自己的情况改，改完跑 check，再跑 plan）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["姓名", "训练目标", "每周次数", "每次分钟", "器械条件", "禁忌部位", "水平", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    rows = [
        ["李颖", "增肌", 4, 60, "杠铃、哑铃、器械", "无", "进阶", "想要线条更明显，练了两年"],
        ["王浩", "减脂", 5, 45, "只有哑铃", "膝", "新手", "家里一对哑铃，膝盖跑步有点响"],
        ["陈静", "力量", 3, 75, "杠铃、器械", "腰", "熟练", "备赛，腰做过理疗"],
    ]
    for i, row in enumerate(rows, 3):
        for j, v in enumerate(row, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([10, 10, 10, 10, 22, 10, 8, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(out))
    print(f"已存：{out}")
    print("三个人分别覆盖：器械齐全 / 只有哑铃 + 膝伤 / 只有杠铃器械 + 腰伤。")
    print("接着跑：check 训练目标.xlsx　然后　plan 训练目标.xlsx --weeks 8")
    return 0


def cmd_check(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm")
    people, issues, meta = load_people(f)
    print(f"读到 {len(people)} 人（「{meta['sheet']}」页，第 {meta['header']} 行是表头）")
    if people:
        for p in people:
            print(f"  · {p['name']}：{p['goal'] or '目标?'}，每周 {p['days']} 次，每次 {p['minutes']} 分钟，"
                  f"器械 {p['equip_raw'] or '?'}，禁忌 {'、'.join(sorted(p['conflict'])) or '无'}，"
                  f"水平 {p['level']}")
    if issues:
        print(f"\n发现 {len(issues)} 处问题，逐条改完再跑 plan：")
        for s in issues:
            print("  ✘ " + s)
        return 0
    print("\n✔ 没发现问题，可以直接跑：plan 训练目标.xlsx --weeks 8")
    return 0


def cmd_plan(a):
    if not (4 <= a.weeks <= 12):
        raise hk.UserError(f"「--weeks」写的是 {a.weeks}：改成 4–12，比如 --weeks 8。"
                           f"少于 4 周做不出「基础适应 → 主训 → 减载」；超过 12 周请分成两轮排，"
                           f"中间安排 1 周减载。")
    f = hk.need_file(a.file, ".xlsx", ".xlsm")
    people, issues, meta = load_people(f)
    if issues:
        print(f"表里有 {len(issues)} 处问题：")
        for s in issues:
            print("  ✘ " + s)
        raise hk.UserError("先按上面的提示改「训练目标」表，再跑 plan。")
    if not people:
        raise hk.UserError("表里一个人也没读到：从表头下一行开始，一行写一个人。")

    if a.start:
        try:
            start = datetime.strptime(a.start, "%Y-%m-%d").date()
        except ValueError:
            raise hk.UserError(f"「--start」写的是 {a.start}：改成 2026-12-07 这样的日期。")
    else:
        today = date.today()
        start = today + timedelta(days=(7 - today.weekday()) % 7 or 7)

    plans = [make_plan(p, a.weeks) for p in people]
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(out_dir / "训练计划.xlsx")
    write_xlsx(xlsx, plans, a.weeks, start)
    ics = hk.new_path(out_dir / "训练提醒.ics")
    n = write_ics(ics, plans, start)

    print(f"已存：{xlsx}")
    print(f"已存：{ics}（{n} 条训练提醒，从 {start:%Y-%m-%d} 那周开始，默认每次 18:30）")
    for plan in plans:
        p = plan["person"]
        weeks = plan["weeks"]
        base = weeks[0]["total"]
        peak = max(w["total"] for w in weeks if not w["deload"])
        dl = [w for w in weeks if w["deload"]]
        kinds = []
        for w in weeks:
            if kinds and kinds[-1][0] == w["phase"]:
                kinds[-1][2] = w["no"]
            else:
                kinds.append([w["phase"], w["no"], w["no"]])
        span = "；".join(f"{k[0]} 第 {k[1]}–{k[2]} 周" if k[1] != k[2] else f"{k[0]} 第 {k[1]} 周"
                        for k in kinds)
        print(f"\n{p['name']}（{p['goal']}，每周 {p['days']} 次，每次 {p['minutes']} 分钟，"
              f"器械：{p['equip_raw']}）")
        print(f"  分化：{' / '.join(SPLIT_NAME[s['key']] for s in plan['sessions'])}")
        print(f"  周期：{span}")
        print(f"  周容量：起始 {base} → 峰值 {peak}（{peak / base * 100 - 100:+.0f}%）"
              f"，减载周 {dl[-1]['total'] if dl else '—'}")
        if p["conflict"]:
            print(f"  已避开：{('、'.join(sorted(p['conflict'])))} 相关动作（含高负荷的复合动作）")
        if "自重" in p["equip"] and len(p["equip"]) <= 2:
            print(f"  器械有限：只用 {'、'.join(sorted(p['equip']))} 能做的动作")
    print("\n输出四个 sheet：周计划 / 动作明细 / 容量统计 / 打卡表（完成、重量、次数、RPE 留空自己填）。")
    print("提醒：" + DISCLAIM)
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读训练目标表、能写计划 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx  # noqa: F401
        print(f"python-docx {getattr(docx, '__version__', '?')}：装好了（本技能只出 Excel 和 ics，留着转 Word 用）")
    except ImportError:
        print("python-docx 没装：不影响本技能，需要出 Word 时再装。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="fp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="造一份训练目标表（3 个人，覆盖不同器械和禁忌）")
    c.add_argument("--out")
    c = s.add_parser("check", help="校验训练目标表：目标、次数、分钟、器械、禁忌、水平")
    c.add_argument("file")
    c = s.add_parser("plan", help="排计划，出训练计划.xlsx 和训练提醒.ics")
    c.add_argument("file")
    c.add_argument("--weeks", type=int, default=8, help="排几周，4–12，默认 8")
    c.add_argument("--start", help="从哪个周一开始，写 2026-12-07；不写就从下一个周一开始")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "plan": cmd_plan}, argv)


if __name__ == "__main__":
    sys.exit(main())
