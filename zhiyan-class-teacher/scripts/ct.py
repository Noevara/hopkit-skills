"""班主任·家长会：出家长会全套 Word（通知和回执、流程安排、班主任发言提纲、签到表）、主题班会方案（安全、防溺水、防欺凌、
诚信、感恩、心理健康、网络安全、时间管理、劳动、毕业）、家长群通知（放假、开学、家长会、活动、安全提醒）；检查发言稿和家长群消息：
公开排名和分数、点名批评和贴标签、收费和统一订教辅、体罚和变相体罚（罚站罚抄）、布置家长作业、有偿补课、在群里露学生隐私、
通知缺时间地点回执、发言超时、没填的【】。不联网。"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from pathlib import Path

import hk_route as hk

TEXT_EXT = (".md", ".txt", ".docx")
WEEK = "一二三四五六日"
SPEED = 200  # 家长会上说话大约每分钟 200 字

# ---------- 检查规则 ----------

RULES = [
    ("⚠", r"排名|名次|第\s*[一二三1-3]\s*名|倒数第?|最后\s*[一1]\s*名|(?:年级|班级|全班|全年级)(?:前|后)\s*[\d一二三四五六七八九十]+|(?:前|后)\s*[\d一二三四五六七八九十]+\s*名|红榜|黑榜|光荣榜|"
          r"成绩单.{0,4}(?:发|晒|贴)|按分数|分数从高到低|状元",
     "公开排名或名次：考试成绩不排名、不公开，按等级或整体情况说；每个孩子的分数单独告诉家长"),
    ("⚠", r"(?:[一-鿿]{2,3}|某某)同学.{0,8}(?:不交|没交|不写|没写|拖后腿|最差|又没|总是不|上课睡觉|捣乱|打架)|拖(?:了)?(?:班级|全班)?后腿|"
          r"害群之马|差生|后进生|笨蛋|笨孩子|太笨|真笨|蠢|没救|朽木|废物|丢人|不要脸|点名批评",
     "点名批评或贴标签：家长会和家长群里不点名说某个孩子的问题，不用「差生」这类说法；个别情况私下沟通"),
    ("⚠", r"收费|交钱|缴费|班费|资料费|材料费|(?:统一)?(?:购买|订购|征订|订阅|代购).{0,6}(?:资料|教辅|练习册|试卷|报纸|杂志|校服)|"
          r"统一购买|统一订购|赞助|红包|礼物|礼品卡|购物卡|微信转账|转账给我|AA",
     "涉及收钱：教辅资料自愿、不能统一要求购买；班费要家委会管、账目公开；老师不收家长的礼物红包"),
    ("⚠", r"罚站|罚跑|罚抄|罚写|抄写?\s*\d+\s*遍|抄\s*[十百]\s*遍|体罚|打手心|打手板|不许吃饭|不准吃饭|赶出教室|轰出去|停课反省|不让上课|罚款|"
          r"不许上厕所|不准上厕所|站一节课|蹲起\s*\d+",
     "体罚或变相体罚：长时间罚站、反复抄写、不让吃饭上厕所、罚款都不允许；按学校的教育惩戒规定处理"),
    ("⚠", r"家长(?:要|需要|负责|帮忙|帮孩子|们)?.{0,4}(?:批改|改作业|检查.{0,6}(?:对错|正误)|出题|打卡上传|拍照上传.{0,4}作业)|家长作业|"
          r"家长.{0,6}签字.{0,6}(?:对错|改正)",
     "布置给家长的作业：不能要求家长批改作业、给孩子出题，「双减」后明确不允许"),
    ("⚠", r"补课|课外班|辅导班|培训班|一对一辅导|有偿辅导|报个班|托管班",
     "补课和课外班：老师不能组织、推荐有偿补课，也不在家长会上推荐培训机构"),
    ("⚠", r"(?<!\d)1[3-9]\d{9}(?!\d)|(?<!\d)\d{17}[\dXx](?!\d)|离异|单亲|低保|贫困生|困难家庭|是留守|父母离婚|(?:有|患|得了|确诊).{0,3}(?:抑郁|多动症|心理问题)",
     "学生和家庭的隐私：手机号、身份证号、家庭情况、病情不在家长会和家长群里公开说"),
    ("·", r"保证|一定能考上|包(?:过|上|升学)|肯定考上|清北|重点率|升学率",
     "升学承诺和升学率：不承诺结果，少说升学率，多说孩子自己能做的事"),
    ("·", r"晒.{0,4}(?:成绩|分数|奖状|作业)|打卡.{0,6}(?:朋友圈|群里)|每天.{0,4}在群里.{0,4}(?:发|晒|打卡)",
     "让家长在群里晒成绩、打卡：容易攀比，也会让家长有负担"),
]
NEG = re.compile(r"(?:不|别|勿|禁止|严禁|不得|不能|不要|杜绝|拒绝)(?:公开|搞|做|进行|组织|推荐|要求|再|用|给)?$")
PLACEHOLDER = re.compile(r"【[^】]*】|×{2,}|[xX]{3,}|XX(?![a-zA-Z])|某某(?!同学)|TODO|待补|待定")
TIME_RE = re.compile(r"\d{1,2}\s*月\s*\d{1,2}\s*[日号]|\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|周[一二三四五六日]|星期[一二三四五六日天]|明天|后天|今天|本周")
CLOCK_RE = re.compile(r"\d{1,2}\s*[:：]\s*\d{2}|\d{1,2}\s*点|上午|下午|晚上|早上")
PLACE_RE = re.compile(r"到校|进校|教室|会议室|报告厅|礼堂|操场|学校|校门|地点|线上|腾讯会议|钉钉|视频会议|班级")
REPLY_RE = re.compile(r"回执|接龙|回复|收到请|请回|报名|联系我|私信|电话")


def count(s):
    s = re.sub(r"\s+", "", s)
    ascii_n = sum(1 for c in s if ord(c) < 128)
    return len(s) - ascii_n + (ascii_n + 1) // 2


def guess_kind(text):
    head = text[:200]
    if re.search(r"大家好|[早晚]上好|[上下]午好|我是.{0,12}班主任", head) and count(text) > 150:
        return "发言"
    if re.search(r"班会|教学目标|活动目标|活动过程", head):
        return "班会"
    if re.search(r"通知|请各位家长|请家长|回执|接龙|特此", text) and count(text) < 700:
        return "通知"
    return "发言"


def check_text(text, kind, minutes=None):
    res = []
    flat = re.sub(r"\s+", "", text)
    hp = list(dict.fromkeys(PLACEHOLDER.findall(text)))
    if hp:
        res.append(("✘", f"有没填的地方：{'、'.join(hp[:8])}"))
    for lv, pat, msg in RULES:
        found = list(dict.fromkeys(m.group(0) for m in re.finditer(pat, flat)
                                   if not NEG.search(flat[max(0, m.start() - 4):m.start()]) and not re.search(r"不用|不需要|无需|不必", m.group(0))))
        if found:
            shown = [f[:3] + "****" + f[-4:] if re.fullmatch(r"\d{11,18}[\dXx]?", f) else f for f in found[:5]]
            res.append((lv, f"「{'」「'.join(shown)}」：{msg}"))
    n = count(text)
    if kind == "通知" and not hp:
        miss = []
        if re.search(r"家长会|活动|开会|集合|报到|返校|开学|放假|截止|交回", flat) and not TIME_RE.search(flat):
            miss.append("日期")
        if re.search(r"家长会|活动|开会|集合|报到|开学", flat):
            if not CLOCK_RE.search(flat):
                miss.append("几点")
            if not PLACE_RE.search(flat):
                miss.append("地点")
        if not REPLY_RE.search(flat):
            miss.append("怎么回复（回执、接龙或者私信）")
        if miss:
            res.append(("⚠", f"通知没写清：{'、'.join(miss)}"))
        if n > 400:
            res.append(("·", f"{n} 字，家长群里太长没人看完；重点放前三行，细节做成图片或文档"))
        if flat.count("@所有人") > 1:
            res.append(("·", "@所有人用了好几次，一条通知 @ 一次就够"))
        if re.search(r"(?:2[2-3]|0[0-6])\s*[:：]\s*\d{2}发", flat):
            res.append(("·", "深夜或清早发通知会打扰家长，定时到白天发"))
    elif kind == "发言":
        sec = round(n / SPEED * 60)
        tip = f"{n} 字，正常语速大约 {sec // 60} 分钟"
        if minutes and sec > minutes * 60 * 1.1:
            res.append(("⚠", f"{tip}，超过安排的 {minutes} 分钟，挑最要紧的三件事说"))
        else:
            res.append(("·", tip + (f"，在 {minutes} 分钟以内" if minutes else "")))
        if not re.search(r"配合|一起|在家|家里|建议", flat):
            res.append(("·", "没说家长回家能做什么，家长会最好给两三条具体的做法"))
        if len(re.findall(r"要求|必须|一定要|不准|不许", flat)) >= 6:
            res.append(("·", "「必须」「一定要」「不许」用得多，像在训家长；换成「建议」「我们一起」"))
    else:
        if not re.search(r"目标", flat):
            res.append(("·", "班会方案没写活动目标"))
        if not re.search(r"\d+\s*分钟", flat):
            res.append(("·", "流程没写每个环节几分钟"))
    order = {"✘": 0, "⚠": 1}
    return sorted(res, key=lambda x: order.get(x[0], 2))


# ---------- 家长会 ----------

TOPICS = {
    "作业": ["作业时间：一二年级不布置书面家庭作业，三到六年级每天不超过 60 分钟，初中不超过 90 分钟；到点还没写完就先停，第二天告诉我",
             "作业由老师批改，家长不用改对错，看孩子有没有按时写完、坐不坐得住就行"],
    "睡眠": ["小学生每天睡够 10 小时，初中生 9 小时，高中生 8 小时；小学生晚上 9:20 前、初中生 10 点前睡",
             "睡前半小时不看手机和平板"],
    "手机": ["手机原则上不带进校园；确实要带的，进校后交给班主任统一保管",
             "在家和孩子约好每天用多久、用来做什么，大人也少当着孩子刷手机"],
    "阅读": ["每天留 20 分钟读书，可以让孩子讲讲今天读了什么", "【这学期推荐的书】"],
    "习惯": ["这段时间想一起抓的习惯：【如课前准备、错题整理、按时交作业】", "在家固定写作业的时间和地方，桌上只放要用的东西"],
    "心理": ["多听孩子说学校里的事，少只问分数", "孩子连着几天情绪低落、不想上学、睡不好，及时和我联系，我们一起想办法"],
    "运动": ["保证校内、校外各 1 小时体育活动；周末带孩子出去跑跑跳跳", "【本学期体育测试的项目和时间】"],
    "沟通": ["班级群只发通知，不聊天，也不在群里讨论某个孩子", "孩子的情况请私信我或打电话，【方便联系的时间】"],
    "学习": ["【这一阶段各科学了什么、常见的问题】，各科老师会具体讲", "回家问孩子「今天学了什么、哪里没听懂」，比问「考了多少分」更有用"],
    "假期": ["假期作息：【几点起床、几点睡】，和上学时差不多", "假期作业：【总量、什么时候交】；多出去走走，做点家务"],
    "升学": ["【升学的时间点：报名、考试、填志愿】", "不和别人家孩子比，按孩子的实际情况定目标"],
}
ALIAS = {"寒假": "假期", "暑假": "假期", "放假": "假期", "成绩": "学习", "考试": "学习", "复习": "学习",
         "情绪": "心理", "读书": "阅读", "体育": "运动", "锻炼": "运动", "游戏": "手机", "网络": "手机",
         "中考": "升学", "高考": "升学", "小升初": "升学", "作息": "睡眠", "安全": ""}
PERIOD = {"开学": ["沟通", "作业", "睡眠"], "期中": ["学习", "习惯", "心理"], "期末": ["假期", "阅读", "心理"], "毕业": ["升学", "心理", "睡眠"]}
FLOW = [("开场", 5, "班主任", "欢迎家长，说今天的安排和大约多长时间"),
        ("班级整体情况", 10, "班主任", "出勤、纪律、卫生、活动和集体荣誉；成绩只说整体和进步，每个孩子的具体分数会后单独沟通"),
        ("学科老师", 15, "各科老师", "每科 3～5 分钟：学了什么、常见问题、家里怎么配合"),
        ("家校配合", 15, "班主任", "{topics}"),
        ("安全提醒", 5, "班主任", "{safety}"),
        ("答疑和个别交流", 10, "班主任、各科老师", "共性问题当场答；某个孩子的情况会后单独聊")]


def safety_for(d):
    m = d.month
    if m in (5, 6, 7, 8, 9):
        return ["防溺水：不私自下水游泳，不去没有大人看护的河边、水塘", "交通安全：过马路走斑马线，不骑电动车、不坐超载车", "防中暑：午后少在外面暴晒"]
    if m in (12, 1, 2):
        return ["防火和防一氧化碳中毒：取暖设备不过夜、门窗留缝", "燃放烟花爆竹要大人看着", "假期出行和走亲戚注意交通安全"]
    return ["上下学交通安全：过马路走斑马线，不骑电动车", "校园安全：课间不追跑打闹", "防欺凌：被欺负了要告诉老师和家长，看到了也要说"]


def parse_date(s):
    if not s:
        return None
    m = re.fullmatch(r"\s*(?:(\d{4})[-/.年])?\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*[日号]?\s*", s)
    if not m:
        raise hk.UserError(f"日期写成 2026-12-18 或 12月18日：「{s}」")
    today = dt.date.today()
    y = int(m[1]) if m[1] else today.year
    try:
        d = dt.date(y, int(m[2]), int(m[3]))
    except ValueError:
        raise hk.UserError(f"日期不存在：「{s}」")
    if not m[1] and d < today - dt.timedelta(days=60):
        d = d.replace(year=y + 1)
    return d


def parse_clock(s):
    m = re.fullmatch(r"\s*(\d{1,2})\s*[:：点]\s*(\d{2})?\s*分?\s*", s or "")
    if not m:
        raise hk.UserError(f"时间写成 19:00：「{s}」")
    return dt.datetime(2000, 1, 1, int(m[1]), int(m[2] or 0))


def dstr(d):
    return f"{d.month}月{d.day}日（周{WEEK[d.weekday()]}）" if d else "【几月几日（周几）】"


def meeting_parts(a):
    d = parse_date(a.date)
    raw = [t.strip() for t in re.split(r"[，,、\s]+", a.topics or "") if t.strip()]
    topics = []
    for t in raw:
        t = ALIAS.get(t, t)
        if t and t not in topics:
            topics.append(t)
    topics = topics or PERIOD[a.period]
    bad = [t for t in topics if t not in TOPICS]
    if bad:
        raise hk.UserError(f"--topics 只能从这些里选：{'、'.join(TOPICS)}（不认识：{'、'.join(bad)}；安全提醒每次都有，不用写）")
    safety = safety_for(d or dt.date.today())
    cls = f"{a.grade or '【年级】'}{a.cls or '【几班】'}"
    teacher = a.teacher or "【班主任】"
    total = sum(w for _, w, _, _ in FLOW)
    t0 = parse_clock(a.time) if a.time else None
    flow, cur = [], t0
    for name, w, who, what in FLOW:
        mins = max(3, round(w * a.minutes / total))
        what = what.format(topics="、".join(topics), safety="；".join(x.split("：")[0] for x in safety))
        span = f"{cur:%H:%M}–{(cur + dt.timedelta(minutes=mins)):%H:%M}" if cur else f"{mins} 分钟"
        flow.append((span, name, who, what, mins))
        if cur:
            cur += dt.timedelta(minutes=mins)
    real = sum(f[4] for f in flow)
    when = f"{dstr(d)}{a.time or '【几点】'}"
    notice = [
        "各位家长：",
        f"您好！定于{when}在{a.place or '【地点】'}召开{cls}{a.period}家长会，大约 {real} 分钟，主要说：{'、'.join(['班级情况', '各科学习'] + topics)}。",
        "请家长：",
        "1. 准时参加，到了在签到表上签字；",
        "2. 不能来的提前告诉我，我们另约时间电话或当面沟通；",
        f"3. {a.bring or '【要不要带孩子、带什么，进校和停车怎么走】'}。",
        "请在下面的回执里写上是否参加和想沟通的问题，交给孩子带回，或者在班级群里接龙。",
        f"{teacher}",
        f"{dt.date.today().month}月{dt.date.today().day}日",
    ]
    hi = "下午" if t0 and 12 <= t0.hour < 18 else "晚上" if t0 and t0.hour >= 18 else "上午" if t0 else ""
    speech = [("开场", [f"各位家长{hi}好，我是{cls}的班主任{teacher}。谢谢大家抽时间来。",
                        f"今天大约 {real} 分钟，分几部分：班级情况、各科老师讲学习、{'、'.join(topics)}，最后留时间答疑。"]),
              ("班级整体情况", ["【全班几人，这段时间的出勤、纪律、卫生】",
                            "【参加了哪些活动，拿了什么集体荣誉，哪件事让你觉得孩子们长大了】",
                            "【这次考试的整体情况：大部分同学的水平、进步的地方、普遍的问题】",
                            "每个孩子的具体分数和情况，会后我单独和您说，不在这里讲。"]),
              ("学科老师", ["请各科老师讲：这段时间学了什么、孩子们常见的问题、家里怎么配合。每科大约 3～5 分钟。"])]
    for t in topics:
        speech.append((f"家校配合：{t}", TOPICS[t]))
    speech.append(("安全提醒", safety))
    speech.append(("结尾", ["共性的问题现在可以提；想单独聊自己孩子情况的，会后留一下，或者私信约时间。",
                          "孩子的进步需要学校和家里一起使劲，谢谢各位家长的支持。"]))
    return d, cls, teacher, notice, flow, speech, real


def _doc():
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    d = Document()
    s = d.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = Cm(2.4)
    s.top_margin, s.bottom_margin = Cm(2.4), Cm(2.2)
    for name, font, size in (("Normal", "宋体", 12), ("Heading 1", "黑体", 16), ("Heading 2", "黑体", 13)):
        st = d.styles[name]
        st.font.name, st.font.size = "Times New Roman", Pt(size)
        st.font.color.rgb = None
        st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
    d.styles["Normal"].paragraph_format.line_spacing = 1.4
    return d


def par(d, text, indent=False, align=None, size=None, bold=False, style=None):
    from docx.enum.text import WD_COLOR_INDEX
    from docx.shared import Pt
    q = d.add_paragraph(style=style)
    if indent:
        q.paragraph_format.first_line_indent = Pt(24)
    q.paragraph_format.space_after = Pt(2)
    if align is not None:
        q.alignment = align
    for part in re.split(r"(【[^】]*】)", text):
        if part:
            r = q.add_run(part)
            r.bold = bold
            if part.startswith("【"):
                r.font.highlight_color = WD_COLOR_INDEX.YELLOW
            if size:
                r.font.size = Pt(size)
    return q


def table(d, head, rows, widths, size=10.5):
    from docx.shared import Cm, Pt
    t = d.add_table(rows=1, cols=len(head))
    t.style = "Table Grid"
    t.autofit = False
    for c, h in zip(t.rows[0].cells, head):
        c.text = h
        c.paragraphs[0].runs[0].font.bold = True
    for r in rows:
        cells = t.add_row().cells
        for c, v in zip(cells, r):
            c.text = str(v)
    for i, w in enumerate(widths):
        t.columns[i].width = Cm(w)
    for row in t.rows:
        for c, w in zip(row.cells, widths):
            c.width = Cm(w)
            for p in c.paragraphs:
                p.paragraph_format.line_spacing = 1.15
                for r in p.runs:
                    r.font.size = Pt(size)
    return t


def page_break(d):
    from docx.enum.text import WD_BREAK
    d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def write_meeting(out, a, parts):
    from docx.shared import Cm
    d, cls, teacher, notice, flow, speech, real = parts
    doc = _doc()
    doc.add_heading(f"{cls}{a.period}家长会通知", level=1).alignment = 1
    par(doc, notice[0])
    for p in notice[1:-2]:
        par(doc, p, indent=True)
    par(doc, notice[-2], align=2)
    par(doc, notice[-1], align=2)
    par(doc, "- - - - - - - - - - - - - - - - - - - 沿此线剪下 - - - - - - - - - - - - - - - - - - -", align=1, size=9)
    par(doc, "家长会回执", align=1, bold=True)
    t = table(doc, ["学生姓名", "家长姓名", "是否参加", "想沟通的问题"], [["", "", "□ 参加\n□ 不能参加", ""]], [3, 3, 3, 7.2])
    t.rows[1].height = Cm(2.2)
    page_break(doc)
    doc.add_heading("家长会流程安排", level=1).alignment = 1
    par(doc, f"{dstr(d)}　{a.time or '【几点】'}　{a.place or '【地点】'}　共 {real} 分钟", align=1, size=10.5)
    table(doc, ["时间", "环节", "谁讲", "要点"], [f[:4] for f in flow], [2.6, 3, 2.6, 8])
    par(doc, "")
    par(doc, "会前准备", bold=True)
    for x in ("提前 15 分钟开门，门口放签到表和笔", "桌上贴孩子的名字，家长坐孩子的座位", "黑板写欢迎语和今天的流程",
              "【要发给家长的材料：作息表、假期安排、安全告知书】", "和各科老师确认讲几分钟、讲什么"):
        par(doc, "□ " + x)
    page_break(doc)
    doc.add_heading("班主任发言提纲", level=1).alignment = 1
    par(doc, "照着说，别照着念；黄色的地方换成班里的真实情况。", align=1, size=10.5)
    for title, pts in speech:
        doc.add_heading(title, level=2)
        for p in pts:
            par(doc, "· " + p)
    page_break(doc)
    doc.add_heading(f"{cls}{a.period}家长会签到表", level=1).alignment = 1
    par(doc, f"{dstr(d)}　{a.place or ''}", align=1, size=10.5)
    table(doc, ["序号", "学生姓名", "家长签名", "与学生关系", "备注"], [[i, "", "", "", ""] for i in range(1, a.students + 1)], [1.4, 3.4, 4.2, 3, 4.2])
    doc.save(str(out))


# ---------- 班会 ----------

THEMES = {
    "安全": (["知道上下学、课间、在家最常见的危险", "遇到危险知道找谁、打什么电话（110、119、120）", "能说出自己上下学路上的一个危险点"],
           [("找危险", "出几张校园和路口的照片，分组找出哪里危险、该怎么做"), ("情景演练", "模拟「陌生人说来接你」，练习怎么拒绝、找谁")],
           ["你上学路上哪里最危险？", "课间哪些游戏容易受伤？", "一个人在家有人敲门怎么办？"]),
    "防溺水": (["记住「六不」：不私自下水游泳、不擅自与他人结伴游泳、不在无家长或教师带领的情况下游泳、不到无安全设施无救援人员的水域游泳、"
              "不到不熟悉的水域游泳、不熟悉水性的学生不擅自下水施救", "知道同伴落水时正确的做法：大声呼救、找大人、拨打 110 或 120", "能在家长的告知书上签字"],
             [("对错判断", "出几种情况（同学叫你去河边玩、看到有人落水），举牌判断对错"), ("学会求救", "练习大声呼救、说清楚地点")],
             ["你家附近哪里有水塘、河边？", "同学落水了，能不能直接跳下去救？为什么？", "暑假想游泳，怎么做才安全？"]),
    "防欺凌": (["知道哪些行为算欺凌：打人、起外号、孤立、在网上骂人", "被欺负了敢说、会说，知道告诉谁", "看到别人被欺负时能帮忙"],
             [("情景剧", "分组演「起外号」「不让他一起玩」，演完说说被欺负的人是什么感受"), ("求助卡", "每人写一张卡：被欺负了我会告诉谁")],
             ["开玩笑和欺负人的区别在哪？", "看到别人被欺负，你可以做什么？", "如果是你被欺负，你最希望别人怎么做？"]),
    "诚信": (["知道诚信就是说到做到、不说谎、不抄作业", "能说出身边一个讲诚信的例子", "定一个这学期要做到的承诺"],
           [("故事分享", "讲一个诚信的小故事（如「曾子杀猪」），大家说说为什么要守信"), ("承诺卡", "写下一件这学期说到做到的事，贴在后墙")],
           ["你有没有答应了别人却没做到的时候？", "抄作业为什么不算诚信？", "别人对你不守信，你是什么感受？"]),
    "感恩": (["想一想父母、老师、同学为自己做过的事", "学会说谢谢、表达感谢", "做一件感谢别人的小事"],
           [("一天的账", "算一算爸爸妈妈一天为你做了哪些事"), ("写卡片", "给想感谢的人写一张卡片，回家送出去")],
           ["最近谁帮过你？你谢过他吗？", "怎么感谢别人，不花钱也可以？", "这周你打算为家里做一件什么事？"]),
    "心理健康": (["认识常见的情绪：开心、难过、生气、害怕", "学两三个让自己平静下来的办法", "知道心里难受时可以找谁"],
             [("情绪温度计", "每人在纸上画出今天的心情温度，说说为什么"), ("平静三招", "一起练深呼吸、数到十、找人说")],
             ["你最近一次生气是因为什么？后来怎么好的？", "朋友不开心时，你可以怎么做？", "有烦恼的时候你愿意找谁说？"]),
    "网络安全": (["知道上网不随便加陌生人、不发自己和家里的信息", "认识常见的骗局：免费领皮肤、刷单、冒充老师收费", "知道每天上网多久合适"],
             [("骗局识别", "展示几条聊天截图，分组判断哪条是骗局"), ("上网约定", "全班一起定一份上网约定，带回家和家长签")],
             ["有人说转钱就送游戏皮肤，你会怎么做？", "哪些信息不能发到网上？", "一天玩多久手机合适？"]),
    "时间管理": (["知道自己的时间都花在了哪里", "学会把要做的事排个先后", "做一张放学后的时间表"],
             [("时间饼图", "画出自己昨天放学后的时间都做了什么"), ("排排序", "给一串事情排先后：作业、看电视、练琴、收拾书包")],
             ["你放学后最浪费时间的是什么？", "作业和玩，先做哪个？为什么？", "怎么让自己不拖拉？"]),
    "劳动": (["知道家务和班级劳动是每个人的事", "学会一两件自己能做的家务", "定好这学期自己在家负责的一件家务"],
           [("劳动小能手", "比赛叠衣服、系鞋带、整理书包"), ("家务清单", "每人认领一件每天在家做的家务")],
           ["你在家会做哪些家务？", "班级卫生怎么分工最公平？", "爸爸妈妈每天要做多少家务？"]),
    "毕业": (["回顾这几年在班里一起经历的事", "谢谢老师和同学", "说说对下一个阶段的打算"],
           [("时光回顾", "放几张这几年的班级照片，请同学讲照片背后的事"), ("给未来的信", "给三年后的自己写一封信，老师替大家保存")],
           ["这几年你最难忘的一件事是什么？", "最想谢谢谁？", "到了新学校，你想成为什么样的人？"]),
}
BH_FLOW = [("导入", 5, "用一个问题、一段短视频或一张照片引出主题"), ("活动一", 12, ""), ("活动二", 12, ""), ("讨论", 8, ""),
           ("总结", 3, "班主任总结，请两三个同学说说今天记住了什么")]


def write_banhui(out, a):
    goals, acts, qs = THEMES[a.theme]
    cls = f"{a.grade or '【年级】'}{a.cls or '【几班】'}"
    d = parse_date(a.date)
    total = sum(w for _, w, _ in BH_FLOW)
    rows = []
    for name, w, what in BH_FLOW:
        mins = max(2, round(w * a.minutes / total))
        if name == "活动一":
            name, what = f"活动：{acts[0][0]}", acts[0][1]
        elif name == "活动二":
            name, what = f"活动：{acts[1][0]}", acts[1][1]
        elif name == "讨论":
            what = "分组讨论，每组派一个人说：" + "；".join(qs)
        rows.append((f"{mins} 分钟", name, what))
    doc = _doc()
    doc.add_heading(f"{cls}「{a.theme}」主题班会方案", level=1).alignment = 1
    par(doc, f"{dstr(d) if d else '【日期】'}　{a.minutes} 分钟　主持：{a.teacher or '【班主任】'}", align=1, size=10.5)
    doc.add_heading("活动目标", level=2)
    for i, g in enumerate(goals, 1):
        par(doc, f"{i}. {g}")
    doc.add_heading("课前准备", level=2)
    for x in ("【照片、视频、卡片纸、彩笔】", "提前分好小组，每组 4～6 人，选一个记录员", "【请几位同学准备分享或情景剧】"):
        par(doc, "□ " + x)
    doc.add_heading("活动过程", level=2)
    table(doc, ["时间", "环节", "怎么做"], rows, [2.2, 3.6, 10.4])
    doc.add_heading("讨论题", level=2)
    for q in qs:
        par(doc, "· " + q)
    doc.add_heading("课后延伸", level=2)
    par(doc, "· 回家和家长说说今天班会的内容；【需要家长签字的告知书或约定】")
    par(doc, "· 【一周后回看：承诺卡、约定做得怎么样】")
    doc.add_heading("活动反思（班会后填）", level=2)
    par(doc, "效果：　　　　　　　　　　　　　　　　下次改进：")
    doc.save(str(out))
    return rows


# ---------- 家长群通知 ----------

NOTICE = {
    "放假": "放假通知\n各位家长好！{cls}{date}起放假，【几月几日（周几）】返校，返校当天【几点】到校。\n"
            "1. 假期作业：【各科作业和交的时间】，作业量按规定控制，老师来批改；\n2. 安全：{safety}；\n"
            "3. 作息：和上学时差不多，每天读书 20 分钟、运动 1 小时。\n收到请接龙回复「孩子姓名＋收到」。\n{teacher}",
    "开学": "开学通知\n各位家长好！{cls}{date}开学，当天【几点】到校，地点：{place}。\n请带：【假期作业、文具、水杯……】\n"
            "开学前一周把作息调回来，晚上早点睡。\n有问题私信我。收到请接龙回复「孩子姓名＋收到」。\n{teacher}",
    "家长会": "家长会通知\n各位家长好！定于{date}{time}在{place}开{cls}家长会，大约 【几】 分钟。\n"
             "主要说：【班级情况、各科学习、家校配合、安全】。\n不能来的提前私信我，另约时间沟通。\n请接龙回复「孩子姓名＋参加 / 不能参加」。\n{teacher}",
    "活动": "活动通知\n各位家长好！{date}{time}班里有【活动名称】，地点：{place}。\n孩子要准备：【服装、物品】\n"
            "【需要家长做什么：接送时间、签字】\n是否参加自愿，请接龙回复「孩子姓名＋参加 / 不参加」。\n{teacher}",
    "安全": "安全提醒\n各位家长好！{season}请和孩子一起再说一遍：\n{safety_lines}\n孩子遇到危险，记得打 110、119、120。\n"
            "请家长和孩子说完后，接龙回复「孩子姓名＋已提醒」。\n{teacher}",
}


def make_notice(a):
    d = parse_date(a.date)
    sf = safety_for(d or dt.date.today())
    v = {"cls": f"{a.grade or '【年级】'}{a.cls or '【几班】'}", "date": dstr(d) if d else "【几月几日（周几）】",
         "time": a.time or "【几点】", "place": a.place or "【地点】", "teacher": a.teacher or "【班主任】",
         "safety": "；".join(x.split("：")[0] for x in sf),
         "safety_lines": "\n".join(f"{i}. {x}" for i, x in enumerate(sf, 1)),
         "season": "天热了，" if (d or dt.date.today()).month in (5, 6, 7, 8, 9) else "天冷了，" if (d or dt.date.today()).month in (11, 12, 1, 2) else ""}
    return NOTICE[a.kind].format(**v)


# ---------- 命令 ----------

SAMPLE = """各位家长晚上好，我是三年级二班的班主任王老师。
这次期中考试，我们班在年级排名第五，比上次退步了。下面我念一下班级前十名的名单，也说一下倒数几名的同学。
张小明同学这学期作业总是不交，拖了全班后腿，希望家长回去好好管管。有几个差生上课总是讲话，我已经让他们罚站了，再讲话就抄写 50 遍课文。
从下周起，请家长每天批改孩子的数学作业并签字，错题拍照上传到群里打卡。
另外班里统一购买一套练习册，每人 68 元，下周一前微信转账给我。班费每人 200 元。
有需要的家长可以给孩子报个班，我认识一个很不错的辅导班老师。
李华同学家里情况特殊，父母离婚了，大家多照顾一下。
谢谢大家。
"""


def read_doc(a):
    if a.text:
        return a.text.replace("\\n", "\n"), None
    if not a.file:
        raise hk.UserError("给一个文件（txt / md / Word），或者用 --text 直接贴")
    f = hk.need_file(a.file, *TEXT_EXT)
    return hk.read_text(f), f


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "示例家长会发言.txt")
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"已存：{out}\n故意写了公开排名、点名批评、贴标签、罚站罚抄、让家长批改作业、统一买练习册、推荐补课、说学生家庭情况这些问题；")
    print(f"跑 check {out.name} 看看")
    return 0


def safe_name(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:20]


def cmd_meeting(a):
    if not 10 <= a.minutes <= 180:
        raise hk.UserError("--minutes 写 10～180")
    if not 1 <= a.students <= 80:
        raise hk.UserError("--students 写 1～80")
    parts = meeting_parts(a)
    name = safe_name(f"{a.grade or ''}{a.cls or ''}")
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"家长会_{name + '_' if name else ''}{a.period}.docx")
    write_meeting(out, a, parts)
    d, cls, teacher, notice, flow, speech, real = parts
    print(f"{cls}{a.period}家长会，{dstr(d)}{a.time or ''}，共 {real} 分钟")
    for span, nm, who, what, _ in flow:
        print(f"  {span}　{nm}（{who}）：{what}")
    blanks = list(dict.fromkeys(re.findall(r"【([^】]+)】", "\n".join(notice + [p for _, ps in speech for p in ps]))))
    if blanks:
        print(f"黄色的地方要换成班里的真实情况：{'、'.join(blanks[:8])}")
    print(f"已存：{out}（第 1 页通知和回执、第 2 页流程和会前准备、第 3 页发言提纲、最后是签到表 {a.students} 行）")
    return 0


def cmd_banhui(a):
    if not 15 <= a.minutes <= 90:
        raise hk.UserError("--minutes 写 15～90")
    name = safe_name(f"{a.grade or ''}{a.cls or ''}")
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"班会_{name + '_' if name else ''}{a.theme}.docx")
    rows = write_banhui(out, a)
    print(f"「{a.theme}」主题班会，{a.minutes} 分钟：")
    for t, n, w in rows:
        print(f"  {t}　{n}：{w}")
    print(f"已存：{out}（目标、准备、过程、讨论题、延伸、反思）")
    return 0


def cmd_notice(a):
    text = make_notice(a)
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"家长群通知_{a.kind}.txt")
    out.write_text(text + "\n", encoding="utf-8")
    print(text)
    blanks = list(dict.fromkeys(re.findall(r"【([^】]+)】", text)))
    if blanks:
        print(f"\n【】里的换成真实情况：{'、'.join(blanks)}")
    print(f"已存：{out}")
    return 0


def cmd_check(a):
    text, f = read_doc(a)
    kind = a.kind or guess_kind(text)
    res = check_text(text, kind, a.minutes)
    print(f"检查：{f.name if f else '贴的文字'}（按「{kind}」查，{count(text)} 字）\n")
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")
    print("\n只查常见的说法问题；具体以教育部门和学校的规定为准。")
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="ct.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c):
        c.add_argument("--grade", help="年级，如 三年级")
        c.add_argument("--cls", "--class", dest="cls", help="班级，如 2班")
        c.add_argument("--teacher", help="班主任称呼，如 王老师")
        c.add_argument("--date", help="日期，如 12月18日")
        c.add_argument("--out")

    c = s.add_parser("sample", help="出一份写得有问题的示例家长会发言")
    c.add_argument("--out")
    c = s.add_parser("meeting", help="出家长会全套 Word")
    common(c)
    c.add_argument("--time", help="几点开始，如 19:00")
    c.add_argument("--place", help="地点")
    c.add_argument("--period", choices=tuple(PERIOD), default="期中")
    c.add_argument("--topics", help=f"家校配合说什么（逗号隔开）：{'、'.join(TOPICS)}")
    c.add_argument("--minutes", type=int, default=60)
    c.add_argument("--students", type=int, default=45, help="签到表几行")
    c.add_argument("--bring", help="通知里第 3 条：要不要带孩子、带什么")
    c = s.add_parser("banhui", help="出主题班会方案 Word")
    common(c)
    c.add_argument("--theme", choices=tuple(THEMES), default="安全")
    c.add_argument("--minutes", type=int, default=40)
    c = s.add_parser("notice", help="出家长群通知")
    common(c)
    c.add_argument("--kind", choices=tuple(NOTICE), default="家长会")
    c.add_argument("--time")
    c.add_argument("--place")
    c = s.add_parser("check", help="检查家长会发言、家长群通知、班会方案")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--kind", choices=("发言", "通知", "班会"))
    c.add_argument("--minutes", type=int, help="发言安排几分钟")
    return hk.run(p, {"sample": cmd_sample, "meeting": cmd_meeting, "banhui": cmd_banhui, "notice": cmd_notice, "check": cmd_check}, argv)


if __name__ == "__main__":
    sys.exit(main())
