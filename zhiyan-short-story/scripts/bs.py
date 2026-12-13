"""睡前故事：按设定卡（主角、地点、小麻烦、帮手、主题：刷牙、不怕黑、自己睡、分享、交朋友、勇敢、认错、上幼儿园、
等待、想妈妈）和孩子年龄出故事骨架（三次尝试、帮手、解决、安静收尾，每段给示范句和字数）；检查故事：按年龄查总字数、
句子长度、可怕的词（怪物、鬼、死、吃掉）、吓唬孩子的话（不睡觉就被抓走）、贴标签（坏孩子、笨）、结尾太兴奋、
没有安静收尾、生词和成语太多；出能打印的故事 Word（大字、按年龄定字号、画一画的空框、读完问孩子的三个问题）。不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

TEXT_EXT = (".md", ".txt", ".docx")

# 年龄段：(字数下限, 上限, 句子建议最长字数, 字号, 说明)
AGES = {
    "2-3": (150, 400, 12, 22, "两三岁：短句、多重复、拟声词，一两个角色"),
    "3-4": (300, 700, 15, 20, "三四岁：一个小麻烦，三次尝试，重复的句子孩子能跟着说"),
    "5-6": (600, 1200, 20, 17, "五六岁：可以有一点悬念和对话，结尾安静"),
    "7-8": (900, 1800, 26, 15, "七八岁：情节可以复杂一点，但睡前别太刺激"),
}

# 主题：(小麻烦, 三次尝试, 帮手, 解决, 想让孩子记住的话, 读完问的问题)
THEMES = {
    "刷牙": ("{n}不想刷牙，觉得牙刷扎嘴", ["用手指抹一抹，牙上的饭粒还在", "漱漱口，咕噜咕噜，还是有小黑点", "想明天再刷，牙齿说「我有点痒」"],
            "河马阿姨（嘴巴最大，牙齿最白）", "河马阿姨教{n}上下刷、里外刷，数到二十，牙齿亮晶晶", "刷完牙，牙齿也能安心睡觉",
            ["{n}一开始为什么不想刷牙？", "河马阿姨是怎么刷牙的？", "你今天刷牙数到几了？"]),
    "不怕黑": ("关了灯，{n}觉得屋子里黑乎乎的，有点害怕", ["把被子拉到头顶，还是睡不着", "数羊，数到五就忘了", "喊了一声，原来窗帘动了一下是风"],
             "萤火虫小亮", "小亮带{n}看：黑里有月亮、有星星、有自己的小床，什么都没变", "黑夜就是白天关上了灯，东西都还在原地",
             ["{n}害怕的时候做了什么？", "黑夜里能看到什么？", "你害怕的时候想让谁陪你？"]),
    "自己睡": ("{n}第一次在自己的小床上睡", ["抱着小熊，还是想去找妈妈", "听见妈妈在隔壁说话，放心了一点", "妈妈说门开一条缝，灯留一盏"],
             "小熊布布", "布布说「我陪你，妈妈就在隔壁」，{n}慢慢闭上了眼睛", "自己睡也不孤单，妈妈一直在旁边的屋子里",
             ["{n}的小床上有谁陪着？", "妈妈在哪里？", "你的小床上想放什么？"]),
    "分享": ("{n}有一筐红红的苹果，不想分给别人", ["小松鼠来问，{n}把筐抱得紧紧的", "小兔子来问，{n}转过身去", "一个人吃了三个，肚子撑了，也不好玩"],
           "老树爷爷", "{n}把苹果分给大家，大家一起吃，还一起做了游戏", "分出去的是苹果，换回来的是朋友",
           ["{n}一开始为什么不想分？", "分给大家以后发生了什么？", "你今天和谁分享了东西？"]),
    "交朋友": ("{n}刚搬到新森林，一个朋友也没有", ["站在远处看大家玩，不敢过去", "想说话，声音小得像蚊子", "捡到小鸭子掉的帽子，送了过去"],
            "小鸭子嘎嘎", "嘎嘎说「谢谢你，一起玩吧」，{n}有了第一个朋友", "先说一句「你好」，朋友就近了一步",
            ["{n}是怎么交到朋友的？", "要是你想和别人玩，可以怎么说？", "你在幼儿园最好的朋友是谁？"]),
    "勇敢": ("{n}要第一次自己过小木桥", ["往桥上看一眼，腿就软了", "走了一步，又退回来", "深吸一口气，看着前面，不看下面"],
           "小乌龟慢慢", "慢慢说「一步一步来，不着急」，{n}走过了小桥", "害怕也没关系，一小步一小步就能走过去",
           ["{n}害怕的时候是怎么做的？", "小乌龟说了什么？", "你做过什么勇敢的事？"]),
    "认错": ("{n}不小心弄坏了好朋友的积木城堡", ["想躲起来，假装不知道", "想说是风吹倒的", "看见朋友难过，心里也不舒服"],
           "猫头鹰奶奶", "{n}说「对不起，是我弄坏的，我们一起搭」，两人搭了一个更大的城堡", "做错了说「对不起」，再一起想办法",
           ["{n}弄坏了什么？", "{n}最后是怎么做的？", "说「对不起」的时候是什么感觉？"]),
    "上幼儿园": ("明天{n}要去幼儿园了，有点紧张", ["想到见不到妈妈，眼圈红了", "妈妈说下午第一个来接", "在书包里放了一张全家的照片"],
             "幼儿园门口的大公鸡", "大公鸡说「幼儿园里有滑梯、有故事、有新朋友」，{n}想去看看了", "妈妈会来接，幼儿园里也有好玩的",
             ["{n}书包里放了什么？", "幼儿园里有什么好玩的？", "你明天想在幼儿园玩什么？"]),
    "等待": ("{n}种了一颗种子，想让它马上长大", ["第一天{n}去看，土里什么也没有", "第二天浇了好多水，还是没有", "第三天想挖出来看看，被小蚯蚓拦住了"],
           "小蚯蚓", "小蚯蚓说「它在土里喝水呢，要等一等」，过了好多天，长出了小芽", "好东西要慢慢等",
           ["种子为什么没有马上长大？", "{n}等了多久？", "你等过什么东西？"]),
    "想妈妈": ("妈妈出差了，{n}晚上很想妈妈", ["抱着妈妈的枕头，有妈妈的味道", "看着月亮，想妈妈是不是也在看", "爸爸说可以给妈妈画一幅画"],
            "月亮婆婆", "月亮婆婆说「妈妈那边也有我」，{n}把画放在枕头边睡着了", "妈妈不在身边，也一直想着你",
            ["{n}想妈妈的时候做了什么？", "月亮婆婆说了什么？", "你想给妈妈画什么？"]),
}
THEME_ALIAS = {"牙": "刷牙", "怕黑": "不怕黑", "黑": "不怕黑", "分床": "自己睡", "独睡": "自己睡", "一个人睡": "自己睡",
               "朋友": "交朋友", "胆小": "勇敢", "害怕": "勇敢", "道歉": "认错", "对不起": "认错", "入园": "上幼儿园",
               "幼儿园": "上幼儿园", "开学": "上幼儿园", "耐心": "等待", "着急": "等待", "出差": "想妈妈", "想爸爸": "想妈妈", "想家": "想妈妈"}
TITLES = {"刷牙": "{n}学刷牙", "不怕黑": "{n}不怕黑", "自己睡": "{n}自己睡", "分享": "{n}的苹果", "交朋友": "{n}交朋友",
          "勇敢": "{n}过小桥", "认错": "{n}说对不起", "上幼儿园": "{n}上幼儿园", "等待": "{n}的种子", "想妈妈": "{n}想妈妈"}
PLACES = {"刷牙": "河边的小屋", "不怕黑": "森林边的小房子", "自己睡": "暖和的小屋", "分享": "苹果树下", "交朋友": "新森林",
          "勇敢": "小河边", "认错": "草地上", "上幼儿园": "家里", "等待": "小花园", "想妈妈": "家里"}

# 检查规则：(级别, 正则, 名称, 说明, 只查几岁以下（None 表示都查）)
RULES = [
    ("⚠", r"怪物|妖怪|魔鬼|恶魔|(?<![小厌气皮])鬼(?!脸|主意)|僵尸|骷髅|巫婆|女巫|吸血|幽灵|大灰狼来了", "可怕的角色",
     "睡前不放吓人的角色；要有反派就换成会改的、可笑的", None),
    ("⚠", r"(?<!不)死(?:了|掉|去)|杀|血|吃掉|咬死|尸|淹死|摔死|被抓走|被偷走|再也见不到|永远回不来|掉进(?:深渊|黑洞)", "可怕的情节",
     "死亡、流血、被吃掉、被抓走睡前不讲，孩子容易做噩梦", None),
    ("⚠", r"不睡觉(?:的孩子)?(?:就|会)|(?:不听话|不乖)(?:的孩子)?(?:就|会)|(?:警察|大灰狼|老虎|老妖婆|怪物).{0,4}(?:来)?抓(?:你|走)|"
          r"妈妈不要你|不要你了|把你(?:送走|扔掉|卖掉)|(?:就|会|要)(?:给你)?打针", "吓唬孩子",
     "用后果吓唬孩子（不睡觉就会被抓走）只会让孩子更怕黑、更不敢睡；换成主角自己慢慢做到", None),
    ("⚠", r"坏孩子|坏小孩|笨(?:蛋|孩子|死了)|真笨|太笨|傻(?:瓜|子)|胆小鬼|丢人|羞羞|不要脸|没出息|讨厌鬼", "贴标签",
     "给角色贴「坏孩子」「笨」「胆小鬼」，孩子会对号入座；说做了什么，不说是什么人", None),
    ("·", r"尖叫|哇哇大哭|号啕|狂奔|爆炸|轰隆|打架|追杀|战斗|大战|冲啊", "太刺激",
     "这类情节让孩子兴奋，放在故事中间可以，结尾前要安静下来", None),
    ("·", r"手机|平板|电视|游戏机|动画片", "电子产品",
     "睡前故事里少出现手机、电视，孩子听了会想看", 7),
]
NEG = re.compile(r"(?:不|没|别|不会|不用|没有)$")
CALM = re.compile(r"(?<!不)睡(?:着|觉|了|吧|啦|熟|得)|晚安|梦|闭上(?:了)?眼|打(?:了个)?哈欠|安静|轻轻|被窝|小床|月亮|星星")
PLACEHOLDER = re.compile(r"【[^】]*】")
IDIOM = re.compile(r"(?:风和日丽|五颜六色|欢天喜地|兴高采烈|垂头丧气|恍然大悟|争先恐后|手舞足蹈|迫不及待|小心翼翼|一模一样|津津有味|"
                   r"目不转睛|心花怒放|眉开眼笑|喜出望外|不知所措|无精打采|自言自语|大吃一惊|面面相觑|若有所思|千辛万苦|无忧无虑|"
                   r"依依不舍|情不自禁|聚精会神|全神贯注|闷闷不乐|理所当然|不由自主|络绎不绝|郁郁葱葱|波光粼粼|姹紫嫣红|悄无声息)")


def count(s):
    return len(re.findall(r"[一-鿿]", s)) + len(re.findall(r"[A-Za-z0-9]+", s))


def sentences(text):
    return [s for s in re.split(r"(?<=[。！？!?…])|\n", text) if count(s)]


def paras(text):
    return [p.strip() for p in re.split(r"\n\s*\n|\n", text.replace("\r", "")) if p.strip()]


def pick_age(s):
    if not s:
        return "3-4"
    s = str(s).strip().replace("岁", "").replace("～", "-").replace("~", "-").replace("到", "-")
    if s in AGES:
        return s
    m = re.match(r"(\d+)", s)
    if not m:
        raise hk.UserError(f"年龄写数字（如 4）或：{'、'.join(AGES)}")
    n = int(m.group(1))
    if n <= 2:
        return "2-3"
    if n <= 4:
        return "3-4"
    if n <= 6:
        return "5-6"
    return "7-8"


def pick_theme(s):
    if not s:
        return None
    s = s.strip()
    if s in THEMES:
        return s
    for k, v in THEME_ALIAS.items():
        if k in s:
            return v
    for k in THEMES:
        if k in s or s in k:
            return k
    raise hk.UserError(f"主题写：{'、'.join(THEMES)}")


# ---------- 骨架 ----------

def story_parts(theme, age, hero, name, child, place):
    trouble, tries, helper, solve, moral, _ = THEMES[theme]
    f = lambda x: x.replace("{n}", name)
    lo, hi, _, _, _ = AGES[age]
    small = age in ("2-3", "3-4")
    refrain = f"怎么办呢？{name}想。" if small else ""
    helper_name = re.sub(r"（.*?）", "", helper)
    parts = [("开头", 0.12, "谁、在哪、想做什么；第一句就把主角带出来",
              (f"在{place}，有一个{hero}，叫{name}。" if re.search(r"孩|宝宝|弟弟|妹妹|哥哥|姐姐", hero) else f"在{place}，住着一只{hero}，叫{name}。") + f"{f(trouble)}。"),]
    for i, t in enumerate(tries, 1):
        parts.append((f"第{'一二三'[i - 1]}次", 0.14, "三次尝试，一次比一次接近；小年龄每次用同一句话收尾，孩子能跟着说" if i == 1 else "",
                      f"{f(t)}。{refrain}" if "{n}" in t or re.match(r"(?:妈妈|爸爸|奶奶|爷爷|第[一二三]天)", t) else f"{name}{f(t)}。{refrain}"))
    parts += [("帮手", 0.14, "帮手不替主角做，只给一个办法或一句话",
               f"这时候，{helper_name}来了。「{name}，别着急。」"),
              ("解决", 0.16, "主角自己做到；说清做了什么，不说「终于变乖了」",
               f"{f(solve)}。"),
              ("安静收尾", 0.16, "节奏放慢：天黑了、打哈欠、躺下、晚安；最后一句对孩子说",
               f"月亮出来了。{name}打了个哈欠，钻进被窝。{moral}。{name}闭上眼睛，睡着了。晚安，{name}。晚安，{child or '宝贝'}。")]
    out = []
    for h, ratio, tip, demo in parts:
        out.append((h, (int(lo * ratio), int(hi * ratio)), tip, demo))
    return out


def outline_md(theme, age, hero, name, child, place, title):
    lo, hi, maxs, _, desc = AGES[age]
    parts = story_parts(theme, age, hero, name, child, place)
    trouble, tries, helper, solve, moral, qs = THEMES[theme]
    out = [f"# {title}", "", f"> {desc}。全文 {lo}～{hi} 字，一句话不超过 {maxs} 字。", "",
           "## 设定卡", "", "| 项 | 内容 |", "|---|---|",
           f"| 主角 | {name}（{hero}） |", f"| 地点 | {place} |", f"| 小麻烦 | {trouble.replace('{n}', name)} |",
           f"| 帮手 | {helper} |", f"| 想让孩子记住 | {moral} |", f"| 听故事的孩子 | {child or '【孩子的小名，可不写】'} |", "",
           "## 骨架", ""]
    for i, (h, (a, b), tip, demo) in enumerate(parts, 1):
        out += [f"### {i}. {h}（约 {a}～{b} 字）", ""]
        if tip:
            out += [f"<!-- {tip} -->"]
        out += [f"示范：{demo}", ""]
    out += ["## 短版（把示范句连起来，可以直接读，也可以往每段里加细节）", ""]
    out += [demo for _, _, _, demo in parts]
    out += ["", "## 读完问孩子", ""] + [f"- {q.replace('{n}', name)}" for q in qs]
    out += ["", "---", "", "写完跑 check 按年龄查字数、句子长度和吓人的词；再跑 word 出能打印的大字版。"]
    return "\n".join(out)


def story_from_md(text):
    """从骨架文件里取「短版」，或者整篇就是故事。"""
    m = re.search(r"## 短版[^\n]*\n(.*?)(?:\n## |\Z)", text, re.S)
    body = m.group(1) if m else text
    body = re.sub(r"<!--.*?-->", "", body, flags=re.S)
    lines = [l for l in body.split("\n") if l.strip() and not re.match(r"^\s*(?:#|>|\||-{3,}|示范：)", l)]
    if not m and len(lines) > 1 and is_title(lines[0]) and not re.search(r"^#", text, re.M):
        lines = lines[1:]
    return "\n".join(l.strip() for l in lines)


def get_title(text, fallback):
    m = re.search(r"^#\s+(.+)$", text, re.M)
    if m:
        return m.group(1).strip().strip("《》")
    first = paras(text)[0] if paras(text) else ""
    return (first if is_title(first) else fallback).strip("《》")


def is_title(line):
    return 0 < count(line) <= 14 and not re.search(r"[。，！？!?,：:]", line)


# ---------- 检查 ----------

def check_story(text, age):
    lo, hi, maxs, _, _ = AGES[age]
    low_age = int(age.split("-")[0])
    res = []
    body = story_from_md(text)
    flat = re.sub(r"\s+", "", body)
    n = count(body)
    if PLACEHOLDER.search(body):
        res.append(("✘", f"有没填的【】：{'、'.join(list(dict.fromkeys(PLACEHOLDER.findall(body)))[:4])}"))
    if n < lo * 0.7:
        res.append(("⚠", f"{n} 字，{age} 岁的睡前故事一般 {lo}～{hi} 字，太短讲不完一个小麻烦；三次尝试各加一两句"))
    elif n > hi * 1.2:
        res.append(("⚠", f"{n} 字，{age} 岁一般 {lo}～{hi} 字，太长孩子听不完就走神；删枝节，或者分两晚讲"))
    sents = sentences(body)
    longs = [s.strip() for s in sents
             if count(s) > maxs * 2 or any(count(c) > maxs for c in re.split(r"[，,、；;：:「」“”]", s))]
    if sents:
        avg = sum(count(s) for s in sents) / len(sents)
        if len(longs) > max(1, len(sents) // 8) or any(count(x) > maxs * 3 for x in longs):
            res.append(("⚠", f"{len(longs)} 句太长（一口气超过 {maxs} 字，或整句超过 {maxs * 2} 字；平均每句 {avg:.0f} 字），{age} 岁听长句会跟不上；拆成两句，如「{longs[0][:24]}…」"))
        elif longs:
            res.append(("·", f"{len(longs)} 句偏长：「{longs[0][:24]}…」，读的时候可以拆开"))
    for lv, pat, name, msg, only in RULES:
        if only and low_age >= only:
            continue
        hits = []
        for m in re.finditer(pat, flat):
            if NEG.search(flat[max(0, m.start() - 3):m.start()]):
                continue
            hits.append(m.group(0))
        hits = list(dict.fromkeys(hits))
        if hits:
            res.append((lv, f"{name}：「{'」「'.join(hits[:4])}」；{msg}"))
    ps = paras(body)
    tail = "".join(ps[-2:]) if len(ps) >= 2 else flat[-120:]
    tail = tail[-150:]
    if not CALM.search(tail):
        res.append(("⚠", "结尾没有安静下来：睡前故事最后一段放慢，写天黑、打哈欠、躺下、说晚安"))
    if tail.count("！") + tail.count("!") >= 3:
        res.append(("·", "结尾感叹号太多，读起来太兴奋；换成句号，声音放轻"))
    for lv, pat, name, msg, only in RULES[4:5]:
        late = [m.group(0) for m in re.finditer(pat, ps[-1] if ps else tail)]
        if late:
            res.append(("⚠", f"结尾还有「{'」「'.join(dict.fromkeys(late))}」：刺激的情节放在中间，最后一段只留安静的"))
    idioms = list(dict.fromkeys(IDIOM.findall(flat)))
    if low_age <= 4 and len(idioms) >= 2:
        res.append(("·", f"成语 {len(idioms)} 个（「{'」「'.join(idioms[:4])}」）：{age} 岁听不懂，换成大白话，如「高兴得跳起来」"))
    if low_age <= 4 and not re.search(r"(.{4,12})[。！？][^。！？]*\1", flat):
        res.append(("·", "没有重复的句子：两到四岁喜欢每次尝试后用同一句话收尾（「怎么办呢？小兔想。」），孩子能跟着说"))
    order = {"✘": 0, "⚠": 1}
    return sorted(res, key=lambda x: order.get(x[0], 2)), n


# ---------- Word ----------

GENERIC_Q = ["故事里谁遇到了麻烦？", "最后是怎么解决的？", "要是你是主角，你会怎么做？"]


def write_word(out, title, story, age, qs, child=None):
    from docx import Document
    from docx.enum.table import WD_ROW_HEIGHT_RULE
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    size = AGES[age][3]
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.6)
    sec.top_margin = sec.bottom_margin = Cm(2.4)
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "楷体")
    st.font.size = Pt(size)
    st.paragraph_format.line_spacing = 1.75
    st.paragraph_format.space_after = Pt(size * 0.4)

    def para(text, size=None, bold=False, align=None, color=None, indent=False, font=None):
        p = doc.add_paragraph()
        if align:
            p.alignment = align
        if indent:
            p.paragraph_format.first_line_indent = Pt((size or AGES[age][3]) * 2)
        r = p.add_run(text)
        r.bold = bold
        if size:
            r.font.size = Pt(size)
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
        if font:
            r.font.name = font
            r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        return p

    para(title, size=size + 10, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, font="黑体")
    if child:
        para(f"讲给{child}听", size=max(11, size - 6), align=WD_ALIGN_PARAGRAPH.CENTER, color="888888")
    para("", size=8)
    for line in paras(story):
        para(line, indent=True)
    para("", size=8)
    para("画一画：故事里你最喜欢的样子", size=max(12, size - 4), bold=True, font="黑体")
    t = doc.add_table(rows=1, cols=1)
    t.style = "Table Grid"
    row = t.rows[0]
    row.height = Cm(8)
    row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    para("", size=8)
    para("读完问一问", size=max(12, size - 4), bold=True, font="黑体")
    for i, q in enumerate(qs, 1):
        para(f"{i}. {q}", size=max(12, size - 4))
    doc.save(str(out))


# ---------- 命令 ----------

SAMPLE = """# 小兔不睡觉

从前有一只小兔子，它每天晚上都不肯睡觉，妈妈怎么说都不听，总是跑来跑去，一直玩到很晚很晚，第二天早上起不来床，上幼儿园也迟到了。

妈妈生气地说：“你这个坏孩子，不睡觉就会被大灰狼抓走！”

小兔子不信，半夜偷偷跑到森林里玩。森林里黑乎乎的，突然出现了一个大怪物，张开大嘴要把小兔子吃掉！小兔子吓得尖叫起来，拼命狂奔！

小兔子心花怒放地跑回家，再也不敢不睡觉了！真是太刺激了！！
"""


def read_doc(a):
    if getattr(a, "text", None):
        return a.text.replace("\\n", "\n"), None
    if not getattr(a, "file", None):
        raise hk.UserError("给故事文件（txt / md / Word），或者用 --text 直接贴")
    f = hk.need_file(a.file, *TEXT_EXT)
    return hk.read_text(f), f


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s《》]+', "", s or "")[:16] or "睡前故事"


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "示例睡前故事.md")
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"已存：{out}\n故意写了长句、贴标签、吓唬孩子、怪物和吃掉、结尾太兴奋、没有安静收尾；")
    print(f"跑 check {out.name} --age 4 看看")
    return 0


def cmd_themes(a):
    for k, v in THEMES.items():
        print(f"{k}：{v[0].replace('{n}', '主角')}；帮手 {re.sub(r'（.*?）', '', v[2])}")
    print("\n年龄：" + "；".join(f"{k} 岁 {v[0]}～{v[1]} 字、一句不超过 {v[2]} 字" for k, v in AGES.items()))
    return 0


def cmd_outline(a):
    theme = pick_theme(a.theme)
    if not theme:
        raise hk.UserError(f"用 --theme 选主题：{'、'.join(THEMES)}")
    age = pick_age(a.age)
    hero = (a.hero or "小兔子").strip()
    base = hero.lstrip("小").rstrip("子") or hero
    name = (a.name or ("安安" if re.search(r"孩|宝宝|弟弟|妹妹|哥哥|姐姐", hero) else base[-1] * 2)).strip()
    place = (a.place or PLACES[theme]).strip()
    title = a.title or TITLES[theme].format(n=name)
    md = outline_md(theme, age, hero, name, a.child, place, title)
    if theme == "想妈妈" and "爸" in a.theme:
        swap = lambda x: x.replace("妈妈", "\0").replace("爸爸", "妈妈").replace("\0", "爸爸")
        md, title = swap(md), swap(title)
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"故事骨架_{safe(title)}.md")
    out.write_text(md + "\n", encoding="utf-8")
    print(md)
    print(f"\n已存：{out}（往「短版」每段里加细节；跑 check {out.name} --age {a.age or age.split('-')[0]} 查一遍，再跑 word 出打印版）")
    return 0


def cmd_check(a):
    text, f = read_doc(a)
    if not text.strip():
        raise hk.UserError("内容是空的")
    age = pick_age(a.age)
    res, n = check_story(text, age)
    print(f"检查：{f.name if f else '贴的故事'}（{n} 字，按 {age} 岁查）\n")
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")
    if not a.age:
        print("\n没给 --age，按 3-4 岁查；孩子几岁就写几。")
    return 0


def cmd_word(a):
    text, f = read_doc(a)
    story = story_from_md(text)
    if not story.strip():
        raise hk.UserError("没找到故事正文")
    if PLACEHOLDER.search(story):
        raise hk.UserError(f"还有没填的【】：{'、'.join(list(dict.fromkeys(PLACEHOLDER.findall(story)))[:4])}")
    age = pick_age(a.age)
    title = a.title or get_title(text, f.stem if f else "睡前故事")
    qs = [re.sub(r"^\s*[-*]\s*", "", l) for l in re.findall(r"^\s*[-*]\s*.+[？?]\s*$", text, re.M)][:3]
    theme = pick_theme(a.theme) if a.theme else None
    if not qs and theme:
        qs = [q.replace("{n}", "主角") for q in THEMES[theme][5]]
    qs = qs or GENERIC_Q
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"{safe(title)}.docx")
    write_word(out, title, story, age, qs, a.child)
    res, n = check_story(text, age)
    bad = [m for lv, m in res if lv == "⚠"]
    print(f"已存：{out}（{n} 字，{AGES[age][3]} 号字，按 {age} 岁排；后面有画一画的空框和三个问题）")
    if bad:
        print(f"提醒：check 有 {len(bad)} 条要改的，先跑 check 看看。")
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="bs.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="出一篇写得有问题的示例故事")
    c.add_argument("--out")
    s.add_parser("themes", help="列出主题和年龄段")
    c = s.add_parser("outline", help="按设定卡出故事骨架")
    c.add_argument("--theme", help=f"主题：{'、'.join(THEMES)}")
    c.add_argument("--age", help="孩子几岁，如 4")
    c.add_argument("--hero", help="主角是什么，如 小兔子、小熊、小女孩")
    c.add_argument("--name", help="主角名字，如 朵朵")
    c.add_argument("--place", help="地点")
    c.add_argument("--child", help="听故事的孩子的小名，写进最后一句晚安")
    c.add_argument("--title")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查故事")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--age", help="孩子几岁")
    c = s.add_parser("word", help="出能打印的故事 Word")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--age", help="孩子几岁，决定字号")
    c.add_argument("--title")
    c.add_argument("--theme", help="主题，用来出读完问的问题")
    c.add_argument("--child", help="孩子小名，标题下写「讲给……听」")
    c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "themes": cmd_themes, "outline": cmd_outline, "check": cmd_check, "word": cmd_word}, argv)


if __name__ == "__main__":
    sys.exit(main())
