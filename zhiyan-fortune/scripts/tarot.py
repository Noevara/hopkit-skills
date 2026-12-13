#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""塔罗抽牌：本地确定性抽牌 + 牌义查表，不调外部 API，不用 key。
78 张 = 22 大阿卡那 + 56 小阿卡那（4 花色 x 14）。
小阿卡那关键词按花色主题 + 牌面等级组合给出，不冒充逐张逐字的
RWS 原文；大阿卡那给出常用关键词。解读时只引用这里的关键词，
不要凭空发明牌义。
用法：
  python3 tarot.py --spread single --question "..." --seed 42
  python3 tarot.py --spread three --question "..." --seed 42 --reversed
  python3 tarot.py --spread celtic --question "..." --seed 42
--seed 不给时用系统随机；给了 seed 则同一 seed 同一牌阵结果可复现。
"""
import argparse, json, random, sys

MAJOR = [
    ("愚者", "新的开始、自由、冒险"), ("魔术师", "创造、意志、资源"),
    ("女祭司", "直觉、内在、潜意识"), ("女皇", "丰盛、滋养、创造力"),
    ("皇帝", "秩序、结构、权威"), ("教皇", "传统、学习、指引"),
    ("恋人", "选择、关系、价值"), ("战车", "意志、前进、掌控"),
    ("力量", "耐心、内在力量、温和坚持"), ("隐者", "独处、反思、寻找"),
    ("命运之轮", "周期、变化、转折"), ("正义", "公平、因果、抉择"),
    ("倒吊人", "停顿、换角度、牺牲"), ("死神", "结束、转变、放下"),
    ("节制", "平衡、调和、耐心"), ("恶魔", "执念、束缚、欲望"),
    ("高塔", "突变、崩塌、真相"), ("星星", "希望、疗愈、方向"),
    ("月亮", "不安、潜意识、迷雾"), ("太阳", "明朗、活力、成功"),
    ("审判", "觉醒、复盘、召唤"), ("世界", "完成、整合、圆满"),
]
SUITS = {
    "权杖": "行动、热情、事业",
    "圣杯": "情感、关系、直觉",
    "宝剑": "思维、沟通、冲突",
    "星币": "物质、金钱、现实",
}
RANKS = [
    ("王牌", "开始、潜力"), ("二", "平衡、选择"), ("三", "合作、成长"),
    ("四", "稳定、停顿"), ("五", "冲突、失落"), ("六", "和谐、回顾"),
    ("七", "挑战、坚持"), ("八", "行动、进展"), ("九", "接近完成、负担"),
    ("十", "完成、负担到顶"), ("侍者", "消息、学习、起步"),
    ("骑士", "行动、推进、冲动"), ("皇后", "成熟、滋养、内在掌握"),
    ("国王", "掌控、权威、外在掌握"),
]
SPREADS = {
    "single": ["主题"],
    "three": ["过去", "现在", "未来"],
    "celtic": ["现状", "阻碍", "潜意识", "过去", "目标", "近期未来",
               "自我", "环境", "希望与恐惧", "结果"],
}

def build_deck():
    deck = []
    for name, kw in MAJOR:
        deck.append({"card": name, "arcana": "大阿卡那", "suit": "", "keywords": kw})
    for suit, suit_kw in SUITS.items():
        for rank, rank_kw in RANKS:
            deck.append({"card": f"{suit}{rank}", "arcana": "小阿卡那",
                         "suit": suit, "keywords": f"{suit_kw}；{rank_kw}"})
    return deck

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--spread", choices=list(SPREADS), default="three")
    ap.add_argument("--question", default="")
    ap.add_argument("--seed", type=int, default=None)
    ap.add_argument("--reversed", action="store_true",
                    help="启用逆位；每张 50%% 逆位，seed 可复现")
    args = ap.parse_args()
    rng = random.Random(args.seed) if args.seed is not None else random.Random()
    deck = build_deck()
    assert len(deck) == 78, len(deck)
    rng.shuffle(deck)
    positions = SPREADS[args.spread]
    cards = []
    for pos, c in zip(positions, deck):
        rev = bool(args.reversed and rng.random() < 0.5)
        cards.append({**c, "position": pos, "reversed": rev,
                      "orientation": "逆位" if rev else "正位"})
    out = {
        "method": "tarot", "spread": args.spread, "question": args.question,
        "seed": args.seed, "reversed_enabled": args.reversed,
        "deck": "78 张（22 大阿卡那 + 56 小阿卡那）",
        "note": "抽牌是随机过程，牌义只作自我反思参考，不预测具体事件、时间与人物。",
        "cards": cards,
    }
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0

if __name__ == "__main__":
    sys.exit(main())
