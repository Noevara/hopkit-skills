"""漫画排版用到的规则：版式尺寸、脚本里的关键字、字体、卡通形象。"""
from __future__ import annotations

import re

# 版式：页宽、每页几格、每行几格、格子宽高比（高 / 宽，条漫按图片自己的比例）
FORMATS = {
    "四格": {"page_w": 1200, "per_page": 4, "cols": 1, "ratio": 0.66, "margin": 50, "gap": 28, "title": 150},
    "宫格": {"page_w": 1440, "per_page": 4, "cols": 2, "ratio": 1.25, "margin": 50, "gap": 36, "title": 150},
    "条漫": {"page_w": 1080, "per_page": 0, "cols": 1, "ratio": 0.75, "margin": 0, "gap": 120, "title": 260},
}
FORMAT_ALIAS = {"4格": "四格", "四格漫画": "四格", "四宫格": "宫格", "田字格": "宫格", "2x2": "宫格", "长条": "条漫",
                "竖条": "条漫", "长图": "条漫", "条漫画": "条漫"}

META = {"标题": "title", "书名": "title", "题目": "title", "作者": "author", "画": "author", "格式": "format",
        "版式": "format", "角色": "cast", "人物": "cast"}
PANEL_KEYS = {"图": "img", "图片": "img", "画": "img", "画面": "desc", "描述": "desc", "旁白": "narr", "字幕": "narr",
              "音效": "sfx", "拟声": "sfx"}
KINDS = {"说": "say", "想": "think", "心想": "think", "喊": "shout", "叫": "shout", "大喊": "shout", "吼": "shout",
         "小声": "whisper", "悄悄": "whisper"}
SIDES = {"左": 0.24, "中": 0.5, "右": 0.76}
PLACES = {"上": "top", "下": "bottom"}

# 一格里的字：超过就提醒
MAX_BUBBLE = 26
MAX_PANEL = {"四格": 45, "宫格": 45, "条漫": 70}
MAX_BUBBLES = 3

NO_LINE_START = set("，。！？、；：”’）》」』…～—,.!?;:)]}")

FONTS = [r"AlibabaPuHuiTi.*-(85-Bold|75-SemiBold)", r"(SourceHanSans|NotoSansCJK|NotoSansSC).*(Bold|Heavy)",
         r"HarmonyOS_Sans_SC_(Bold|Medium)", r"MiSans-(Bold|Semibold)", r"wqy-(zenhei|microhei)",
         r"STHeiti Medium", r"Hiragino Sans GB", r"msyhbd", r"msyh\.", r"simhei", r"PingFang"]

# 画风：给 AI 画图的提示词
ART = {
    "Q版": "Q 版卡通，大头小身子，圆润线条，干净的平涂上色，表情夸张",
    "日漫": "日式漫画风格，清晰的黑色线稿，网点阴影，人物比例正常",
    "美漫": "美式漫画风格，粗犷线条，强烈明暗，饱和的颜色",
    "简笔画": "简笔画风格，黑色细线条，留白多，少量淡彩",
    "水彩": "水彩绘本风格，柔和的颜色，纸张纹理",
    "国风": "中国风插画，工笔线条，淡雅设色",
    "黑白": "黑白漫画，纯黑线稿和网点，没有颜色",
}
# 格式对应 AI 出图的比例
RATIO = {"四格": "3:2（横）", "宫格": "4:5（竖）", "条漫": "3:4（竖）"}

CHARACTERS = re.compile(
    r"小猪佩奇|佩奇|汪汪队|超级飞侠|奥特曼|喜羊羊|灰太狼|熊大|熊二|光头强|哆啦A梦|机器猫|皮卡丘|宝可梦|米老鼠|米奇|"
    r"唐老鸭|艾莎|小黄人|海绵宝宝|派大星|蜡笔小新|史努比|凯蒂猫|hello\s*kitty|玲娜贝儿|星黛露|猫和老鼠|"
    r"柯南|路飞|鸣人|悟空|孙悟空|蜘蛛侠|钢铁侠|蝙蝠侠|超人|皮卡丘|peppa|pikachu|spongebob|doraemon|naruto|one\s*piece",
    re.I)
