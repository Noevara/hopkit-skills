"""通讯稿·新闻稿：按场合（活动、会议、获奖、开业、签约）把要素整理成稿件骨架（标题备选、导语、分段提纲、落款）出 Word；
检查标题太长、导语缺时间地点人物事件、写「近日」「昨天」不写具体日期、日期和星期对不上、同一个人职务写法不一样、
人数前后不一致、套话、广告极限词、段落太长、没有引语、没写落款；把写好的稿子排成 Word。不联网。"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

import hk_route as hk

TEXT_EXT = (".md", ".txt", ".docx")
KINDS = ("活动", "会议", "获奖", "开业", "签约")
FIELDS = ("类型", "名称", "时间", "地点", "主办", "人物", "人数", "内容", "意义", "引语", "获奖者", "奖项", "合作方", "供稿", "撰稿", "摄影", "审核")

LEAD = {
    "活动": "{时间}，{主办}{名称}在{地点}举行。{人物}{人数}参加了活动。",
    "会议": "{时间}，{主办}在{地点}召开{名称}。{人物}出席会议{人数}。",
    "获奖": "{时间}，{名称}结果揭晓，{获奖者}获得{奖项}。",
    "开业": "{时间}，{名称}在{地点}正式开业。{人物}出席开业仪式。",
    "签约": "{时间}，{主办}与{合作方}在{地点}签署{名称}。{人物}出席签约仪式。",
}
TITLES = {
    "活动": ["{主办}举办{名称}", "{名称}举行　{人数}参加", "{名称}：{意义短}"],
    "会议": ["{主办}召开{名称}", "{名称}召开　{人物短}出席", "{主办}部署{意义短}"],
    "获奖": ["{获奖者}获{奖项}", "{获奖者}在{名称}中获{奖项}", "喜报：{获奖者}获{奖项}"],
    "开业": ["{名称}正式开业", "{名称}在{地点}开业", "{名称}开业　{意义短}"],
    "签约": ["{主办}与{合作方}签署{名称}", "{主办}{合作方}达成合作", "{主办}与{合作方}签约　{意义短}"],
}
OUTLINE = {
    "活动": [("导语", "时间、地点、谁办的、什么活动、多少人参加，一段说完"), ("活动内容", "按环节写：开幕、主要环节、亮点，挑一两个具体的场面或细节"),
           ("现场声音", "引一两句参加者或领导的原话，写清是谁说的"), ("意义和下一步", "这次活动带来了什么（用数字和事实），以后还会怎么做")],
    "会议": [("导语", "时间、地点、什么会、谁主持、谁出席"), ("会议内容", "按议程写：听取了什么报告、审议了什么、通报了什么"),
           ("讲话要点", "主要领导讲话的几点要求，一点一句，不照抄全文"), ("参会人员", "哪些部门、单位参加")],
    "获奖": [("导语", "什么时候、在什么比赛或评选里、谁获得了什么奖"), ("奖项介绍", "这个奖由谁主办、多少参赛、含金量"),
           ("获奖项目", "获奖的是什么作品、项目、成果，好在哪里"), ("过程和团队", "怎么准备的，团队有谁"), ("感言和下一步", "获奖者的一句话，以后的打算")],
    "开业": [("导语", "什么时候、什么店或项目、在哪开业"), ("开业现场", "剪彩、嘉宾、到场人数、现场活动"),
           ("店铺或项目介绍", "面积、经营什么、有什么特色（不用最、第一这类词）"), ("致辞", "负责人或嘉宾的一句原话"), ("营业信息", "地址、营业时间、开业优惠和期限")],
    "签约": [("导语", "什么时候、谁和谁、在哪签了什么协议"), ("合作内容", "合作哪几方面、期限、金额或目标（能公开的）"),
           ("双方介绍", "各一两句"), ("致辞", "双方代表的原话"), ("展望", "合作以后要做成什么")],
}

CLICHE = ["圆满成功", "取得圆满成功", "圆满落幕", "圆满结束", "隆重举行", "隆重召开", "高度重视", "精心组织", "精心策划", "周密部署", "热烈的掌声",
          "雷鸣般的掌声", "掌声雷动", "拉开帷幕", "拉开序幕", "落下帷幕", "意义重大", "意义深远", "反响热烈", "一致好评", "广泛好评", "座无虚席", "济济一堂",
          "金秋十月", "丹桂飘香", "春意盎然", "春暖花开", "硕果累累", "奠定了坚实基础", "奠定了坚实的基础", "取得了良好的效果", "取得良好效果",
          "进一步提升", "有力推动", "积极作用", "受益匪浅", "收获满满", "气氛热烈", "热情洋溢", "掀起了热潮", "高潮迭起", "精彩纷呈",
          "亮点纷呈", "画上了圆满的句号", "画上圆满句号", "开启新篇章", "谱写新篇章", "新的征程"]
WEATHER_OPEN = re.compile(r"^(?:金秋|初冬|寒冬|仲夏|盛夏|阳春|初春|春风|秋风|冬日|夏日|岁末|时值|值此|在这|伴随着|为了|为进一步|为深入|为切实|为认真|为全面|为更好)")
EXTREME = re.compile(r"最[好佳优大强高低新先美]|第一(?![次届期批轮名天位个项季节章条])|唯一|顶级|国家级|世界级|全国首[家个创]|首家|独家|极致|领先|顶尖|绝无仅有|史无前例|万能|100%")
VAGUE_DATE = re.compile(r"近日|日前|近期|前不久|不久前|最近|昨天|昨日|今天|今日|明天|本周|上周|下周|上个?月|本月|这几天|前几天")
DATE = re.compile(r"(?:(\d{4})\s*年\s*)?(\d{1,2})\s*月\s*(\d{1,2})\s*[日号](?:\s*[（(]?\s*(?:星期|周|礼拜)([一二三四五六日天])\s*[)）]?)?")
PLACE = re.compile(r"在[^，。；]{2,25}?(?:举行|举办|召开|开幕|开业|揭晓|签署|签约|进行|开展|落幕|闭幕)|地点[:：]|(?:礼堂|会议室|报告厅|酒店|中心|广场|体育馆|大厅|馆|厅|室|园|校区|基地)")
WHO = re.compile(r"(?:局|委|办|院|校|学院|大学|中学|小学|公司|集团|协会|学会|中心|部|处|科|馆|医院|银行|政府|街道|社区|村|镇|团队|俱乐部)")
QUOTE = re.compile(r"[“「][^”」]{6,}[”」]")
SIGN = re.compile(r"^\s*[（(]?\s*(?:供稿|撰稿|撰文|文字|文|图|摄影|图文|编辑|审核|审稿|初审|复审|终审|责任编辑|通讯员|记者)\s*[:：／/|丨]", re.M)
PLACEHOLDER = re.compile(r"×{2,}|[xX]{3,}|XX(?![a-zA-Z])|某某|TODO|待补|待定|【[^】]{0,12}】|（\s*）|\(\s*\)")
TITLE_WORDS = r"副?(?:书记|局长|处长|科长|部长|厅长|主任|院长|校长|所长|馆长|站长|行长|会长|理事长|秘书长|主席|总经理|经理|董事长|总裁|总监|镇长|县长|市长|区长|村长|主委|教授|研究员)"
WEEK = "一二三四五六日"

SAMPLE = """喜迎新年  共享书香——我校第三届读书节隆重举行并取得圆满成功，三百多名师生参加，现场气氛热烈

金秋十月，丹桂飘香。为进一步营造书香校园氛围，近日，我校第三届读书节在图书馆报告厅隆重举行。

副校长王明出席开幕式并致辞。他指出，读书是最好的学习。图书馆馆长李华介绍了本届读书节的活动安排。随后，来自各学院的12位同学进行了好书推荐，现场掌声雷动，气氛热烈。本次活动共有500余名师生参加。

活动在2026年12月2日（星期二）结束。王明校长为获奖同学颁发了证书。本次读书节取得了良好的效果，受到了师生的一致好评，为建设书香校园奠定了坚实基础。
"""


# ---------- 要素 → 骨架 ----------

def parse_facts(text):
    f = {}
    for line in text.splitlines():
        m = re.match(r"^\s*[-*]?\s*([一-鿿]{2,4})\s*[:：]\s*(.+)$", line)
        if m and m[1] in FIELDS:
            f[m[1]] = m[2].strip()
    return f


def fill(tpl, f):
    def rep(m):
        k = m[1]
        if k.endswith("短"):
            v = f.get(k[:-1], "")
            return re.split(r"[，,、；;。]", v)[0][:12] if v else f"【{k[:-1]}】"
        v = f.get(k, "")
        if k == "人数" and v:
            return f"，{v}" if tpl.startswith("{时间}，{主办}在") else v
        if k == "人物" and v:
            return v + ("、" if "{人数}" in tpl and f.get("人数") else "")
        if k in ("主办",) and v and "{名称}" in tpl and tpl.index("{主办}") + 4 == tpl.index("{名称}"):
            return v + "主办的"
        return v or ("" if k in ("人数", "人物") else f"【{k}】")
    out = re.sub(r"\{([一-鿿]+)\}", rep, tpl)
    return re.sub(r"[、，]+(?=参加|出席|。)", "", out).replace("。。", "。")


def make_titles(f, kind):
    out = []
    for t in TITLES[kind]:
        s = fill(t, f)
        if s not in out:
            out.append(s)
    return out


def write_draft(out, f, kind, titles, lead):
    d = _doc()
    from docx.enum.text import WD_COLOR_INDEX
    p = d.add_paragraph()
    r = p.add_run("标题备选（挑一个，删掉其余的）")
    r.bold = True
    for t in titles:
        q = d.add_paragraph(t, style="Title")
        q.alignment = 1
    q = d.add_paragraph()
    q.add_run("导语：").bold = True
    for part in re.split(r"(【[^】]+】)", lead):
        if part:
            rr = q.add_run(part)
            if part.startswith("【"):
                rr.font.highlight_color = WD_COLOR_INDEX.YELLOW
    for name, tip in OUTLINE[kind][1:]:
        h = d.add_paragraph()
        h.add_run(name).bold = True
        rr = d.add_paragraph().add_run(f"【{tip}】")
        rr.font.highlight_color = WD_COLOR_INDEX.YELLOW
    if f.get("内容"):
        d.add_paragraph("用户给的内容要点：" + f["内容"])
    if f.get("引语"):
        d.add_paragraph("可以引用的原话：" + f["引语"])
    sign = "　".join(f"{k}：{f.get(k, '【' + k + '】')}" for k in ("供稿", "撰稿", "摄影", "审核"))
    s = d.add_paragraph(sign)
    s.alignment = 2
    d.save(str(out))


# ---------- 读稿件 ----------

def split_doc(text):
    lines = [x.strip() for x in text.splitlines()]
    paras = [x for x in lines if x]
    if not paras:
        raise hk.UserError("稿子是空的")
    title = paras[0]
    body = paras[1:]
    sub = None
    if body and (re.match(r"^[—─-]{1,2}", body[0]) or (len(body[0]) <= 30 and not re.search(r"[。！？]$", body[0]))):
        sub = body.pop(0)
    signs = [p for p in body if SIGN.match(p)]
    body = [p for p in body if p not in signs]
    return title, sub, body, signs


def count(s):
    return len(re.sub(r"\s", "", s))


def guess_kind(text):
    score = {"会议": len(re.findall(r"会议|召开|部署|审议|传达", text)), "获奖": len(re.findall(r"获奖|荣获|获得.{0,8}奖|揭晓|颁奖", text)),
             "开业": len(re.findall(r"开业|开张|揭牌|营业", text)), "签约": len(re.findall(r"签约|签署|协议|战略合作", text)),
             "活动": len(re.findall(r"活动|举办|举行|开幕", text))}
    return max(score, key=score.get)


def check_dates(text, today):
    res = []
    years = [int(m[1]) for m in DATE.finditer(text) if m[1]]
    for m in DATE.finditer(text):
        y = int(m[1]) if m[1] else (years[0] if years else None)
        try:
            d = dt.date(y or today.year, int(m[2]), int(m[3]))
        except ValueError:
            res.append(("✘", f"日期不存在：「{m[0]}」"))
            continue
        if m[4] and y:
            want = WEEK[d.weekday()]
            got = "日" if m[4] == "天" else m[4]
            if got != want:
                res.append(("✘", f"「{m[0]}」星期写错了，{d.year}年{d.month}月{d.day}日是星期{want}"))
        if y and d > today and re.search(r"举行了|召开了|圆满|顺利|落下帷幕|落幕|结束", text):
            res.append(("·", f"「{m[0]}」还没到，稿子却写成已经办完；预先写的稿子，发之前按实际情况再核对一遍"))
    vague = Counter(VAGUE_DATE.findall(text))
    if vague:
        res.append(("⚠", f"写了{'、'.join('「' + w + '」' for w in vague)}：新闻稿转发、存档后读者不知道是哪天，写具体日期（12 月 2 日）"))
    return res


def check_people(text):
    """同一个人的职务写法不一样"""
    res = []
    seen = defaultdict(set)
    for m in re.finditer(rf"({TITLE_WORDS})\s*([一-鿿]{{2,3}}?)(?=同志|[，、。；：:\s出主致讲宣介表发参为在对和与带作率颁指强希要说]|$)", text):
        seen[m[2]].add(m[1])
    for m in re.finditer(rf"([一-鿿]{{2,3}}?)({TITLE_WORDS})(?=[，、。；：:\s出主致讲宣介表发参为在对和与带作率颁指强希要说]|$)", text):
        if not re.search(r"[的了在和与及为是由向对]", m[1]):
            seen[m[1]].add(m[2])
    for name, ts in seen.items():
        base = {t.lstrip("副") for t in ts}
        if len(ts) > 1 and len(base) == 1:
            res.append(("✘", f"「{name}」的职务一会儿写{'、一会儿写'.join(sorted(ts))}，核对一下"))
        elif len(base) > 1 and not any(t in ("教授", "研究员") for t in ts):
            res.append(("⚠", f"「{name}」出现了几个职务：{'、'.join(sorted(ts))}，确认是同一个人、写法统一"))
    return res


def check_numbers(text):
    res = []
    att = []
    for m in re.finditer(r"(\d+|[一二三四五六七八九十百千两]+)\s*(余|多|近|逾)?\s*(?:名|位|人)(?:[^，。；]{0,6}?)(?:参加|参与|出席|到场|参会|观看|报名)", text):
        att.append(m[0])
    for m in re.finditer(r"(?:参加|参与|出席|到场|参会)(?:的)?(?:人数|人员)?(?:达|共|约|超过|近)?\s*(\d+|[一二三四五六七八九十百千两]+)\s*(?:余|多)?\s*(?:名|位|人)", text):
        att.append(m[0])
    nums = {re.search(r"\d+|[一二三四五六七八九十百千两]+", a)[0] for a in att}
    if len(nums) > 1:
        res.append(("✘", "参加人数前后不一样：" + "；".join(dict.fromkeys(att))))
    return res


def check_release(text, kind, today):
    res = []
    title, sub, body, signs = split_doc(text)
    full = "\n".join(body)
    tl = count(title)
    if tl > 30:
        res.append(("⚠", f"标题 {tl} 字，太长了（一般 25 字以内，手机上一行半）；把次要的挪到副标题或导语里"))
    if re.search(r"圆满成功|隆重|胜利召开|取得圆满", title):
        res.append(("⚠", f"标题里有「{re.search(r'圆满成功|隆重|胜利召开|取得圆满', title)[0]}」这类评价，标题写事实：谁做了什么"))
    if not re.search(r"举[行办]|召开|开幕|开业|签[署约]|获|启动|发布|开展|走进|揭牌|上线|落地|成立|揭晓|完成|开通|亮相", title + (sub or "")):
        res.append(("·", "标题里没有「举行」「召开」「获」这类动词，读者看不出发生了什么事"))
    if not body:
        return res + [("✘", "只有标题，没有正文")]
    lead = body[0]
    lw = count(lead)
    if WEATHER_OPEN.match(lead):
        res.append(("⚠", f"导语用「{WEATHER_OPEN.match(lead)[0]}……」开头，新闻稿第一句直接写什么时候、谁、做了什么"))
    miss = []
    if not (DATE.search(lead) or VAGUE_DATE.search(lead)):
        miss.append("时间")
    if not PLACE.search(lead):
        miss.append("地点")
    if not WHO.search(lead) and not re.search(TITLE_WORDS, lead) and not re.search(r"我[校院司局区县市部所]", lead):
        miss.append("谁（单位或人）")
    if not re.search(r"举[行办]|召开|开幕|开业|签[署约]|获|启动|发布|开展|成立|揭晓|完成|参加|出席", lead):
        miss.append("做了什么")
    if miss:
        res.append(("⚠", f"导语（第一段）缺{'、'.join(miss)}：读者只看第一段也要知道何时、何地、谁、做了什么"))
    if lw > 200:
        res.append(("⚠", f"导语 {lw} 字，太长（一般 100～150 字），细节挪到后面"))
    res += check_dates(text, today)
    res += check_people(text)
    res += check_numbers(text)
    # 套话
    hits = [(w, full.count(w) + title.count(w)) for w in CLICHE if (w in full or w in title)]
    hits = [(w, n) for w, n in hits if not any(w != o and w in o and (o in full or o in title) for o, _ in hits)]
    if hits:
        lv = "⚠" if len(hits) >= 3 else "·"
        res.append((lv, f"套话 {len(hits)} 处：" + "、".join(f"{w}" + (f"×{n}" if n > 1 else "") for w, n in hits[:10])
                    + "。换成具体的事实和数字（来了多少人、做了什么、带来什么变化）"))
    if kind in ("开业", "签约") or re.search(r"开业|产品|门店|促销|优惠", full):
        ex = Counter(EXTREME.findall(title + full))
        if ex:
            res.append(("⚠", f"有「{'」「'.join(ex)}」这类说法：对外发的稿子涉及经营宣传，按广告法不能用绝对化用语，或者给出处"))
    elif EXTREME.search(full):
        ex = Counter(EXTREME.findall(full))
        res.append(("·", f"有「{'」「'.join(ex)}」：确认有依据，没有就换成具体事实"))
    ph = PLACEHOLDER.findall(text)
    if ph:
        res.append(("✘", f"有没填的地方：{'、'.join(dict.fromkeys(ph[:5]))}"))
    long_p = [i + 1 for i, p in enumerate(body) if count(p) > 250]
    if long_p:
        res.append(("·", f"第 {'、'.join(map(str, long_p))} 段超过 250 字，拆开读起来轻松"))
    total = count(title + full)
    if total < 300:
        res.append(("·", f"全文 {total} 字，偏短；通讯稿一般 500～1500 字，补上具体的环节、细节和原话"))
    elif total > 2500:
        res.append(("·", f"全文 {total} 字，偏长；挑最重要的写，讲话照抄的部分压缩成要点"))
    if kind in ("活动", "获奖", "开业", "签约") and not QUOTE.search(full):
        res.append(("·", "没有引用任何人的原话；加一两句参加者、获奖者或负责人说的话，稿子更有现场感"))
    if not signs:
        res.append(("·", "最后没有落款（供稿、撰稿、摄影、审核）；单位内部投稿一般要写"))
    order = {"✘": 0, "⚠": 1}
    return title, sub, body, signs, sorted(res, key=lambda x: order.get(x[0], 2))


# ---------- Word ----------

def _doc():
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    d = Document()
    s = d.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = Cm(2.6)
    s.top_margin, s.bottom_margin = Cm(3), Cm(2.5)
    st = d.styles["Normal"]
    st.font.name, st.font.size = "Times New Roman", Pt(12)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
    st.paragraph_format.line_spacing = 1.5
    t = d.styles["Title"]
    t.font.name, t.font.size, t.font.bold = "Times New Roman", Pt(20), True
    t.font.color.rgb = None
    t.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "黑体")
    pPr = t.element.get_or_add_pPr()
    for b in pPr.findall(qn("w:pBdr")):
        pPr.remove(b)
    return d


def write_release(out, title, sub, body, signs):
    from docx.shared import Pt
    d = _doc()
    q = d.add_paragraph(title, style="Title")
    q.alignment = 1
    if sub:
        q = d.add_paragraph(sub)
        q.alignment = 1
        for r in q.runs:
            r.font.size = Pt(14)
    for p in body:
        q = d.add_paragraph(p)
        q.paragraph_format.first_line_indent = Pt(24)
        q.paragraph_format.space_after = Pt(0)
    if signs:
        d.add_paragraph()
        for s in signs:
            q = d.add_paragraph(s)
            q.alignment = 2
    d.save(str(out))


# ---------- 命令 ----------

def read_doc(a):
    if getattr(a, "text", None):
        return a.text.replace("\\n", "\n"), Path.cwd() / "新闻稿.txt"
    if not a.file:
        raise hk.UserError("给一个稿件文件（txt / md / Word），或者用 --text 直接贴")
    f = hk.need_file(a.file, *TEXT_EXT)
    return hk.read_text(f), f


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "示例新闻稿.txt")
    out.write_text(SAMPLE, encoding="utf-8")
    facts = hk.new_path(out.with_name("新闻稿要素.txt"))
    facts.write_text("类型：活动\n名称：第三届读书节\n时间：2026年12月2日\n地点：图书馆报告厅\n主办：星河大学图书馆\n"
                     "人物：副校长王明、图书馆馆长李华\n人数：300余名师生\n内容：开幕式、好书推荐、读书分享会、颁奖\n"
                     "意义：营造书香校园\n引语：王明：希望同学们每个月至少读完一本书。\n供稿：图书馆\n撰稿：张晓\n", encoding="utf-8")
    print(f"示例稿件：{out}（故意写了套话、天气开头、近日、人数和星期对不上、标题太长）")
    print(f"示例要素：{facts}（给 draft 用）")
    print(f"接着跑：check {out.name}　或　draft {facts.name}")
    return 0


def cmd_draft(a):
    f = {}
    if a.file:
        f = parse_facts(hk.read_text(hk.need_file(a.file, *TEXT_EXT)))
    for k in FIELDS:
        v = getattr(a, {"类型": "kind"}.get(k, k), None)
        if v:
            f[k] = v
    kind = f.get("类型") or "活动"
    if kind not in KINDS:
        raise hk.UserError(f"类型只能是：{'、'.join(KINDS)}")
    if not f.get("名称"):
        raise hk.UserError("至少要有「名称」（活动、会议、奖项、店名或协议名）；要素文件一行一个：名称：第三届读书节")
    titles = make_titles(f, kind)
    lead = fill(LEAD[kind], f)
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"新闻稿_{re.sub(r'[\\/:*?<>|\s]+', '', f['名称'])[:20]}.docx")
    write_draft(out, f, kind, titles, lead)
    print(f"类型：{kind}")
    print("标题备选：")
    for t in titles:
        print(f"  {t}")
    print(f"导语：{lead}")
    print("结构：" + " → ".join(n for n, _ in OUTLINE[kind]))
    for n, tip in OUTLINE[kind][1:]:
        print(f"  {n}：{tip}")
    missing = [k for k in re.findall(r"【([^】]+)】", lead + "".join(titles))]
    if missing:
        print(f"还缺：{'、'.join(dict.fromkeys(missing))}（Word 里黄色的地方）")
    print(f"稿件骨架 Word：{out}")
    return 0


def cmd_check(a):
    text, f = read_doc(a)
    kind = a.kind or guess_kind(text)
    title, sub, body, signs, res = check_release(text, kind, dt.date.today())
    print(f"检查：{f.name}（按「{kind}」稿查；标题 {count(title)} 字，正文 {len(body)} 段、{sum(count(p) for p in body)} 字）")
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")
    print("\n只查写法和前后一致；人名、职务、数字是否属实，要和主办方核对。单位有自己的投稿规范的，以单位的为准。")
    return 0


def cmd_docx(a):
    text, f = read_doc(a)
    title, sub, body, signs = split_doc(text)
    out = hk.new_path(Path(a.out).expanduser() if a.out else f.with_name(f.stem + "_排版.docx"))
    write_release(out, title, sub, body, signs)
    print(f"排好了：{out}（标题黑体居中、正文宋体小四、首行空两格、1.5 倍行距、落款靠右）")
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="pr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="出示例稿件和要素文件")
    c.add_argument("--out")
    c = s.add_parser("draft", help="按要素出稿件骨架 Word：标题备选、导语、分段提纲")
    c.add_argument("file", nargs="?", help="要素文件，一行一个：名称：…")
    c.add_argument("--kind", choices=KINDS)
    for k in FIELDS[1:]:
        c.add_argument(f"--{k}", dest=k)
    c.add_argument("--out")
    for name, hp in (("check", "检查稿件"), ("docx", "把写好的稿子排成 Word")):
        c = s.add_parser(name, help=hp)
        c.add_argument("file", nargs="?")
        c.add_argument("--text")
        c.add_argument("--out")
    s.choices["check"].add_argument("--kind", choices=KINDS)
    return hk.run(p, {"sample": cmd_sample, "draft": cmd_draft, "check": cmd_check, "docx": cmd_docx}, argv)


if __name__ == "__main__":
    sys.exit(main())
