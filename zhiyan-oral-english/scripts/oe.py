"""英语口语：日常场景（点餐、问路、看病、面试……）和雅思口语 Part 1 / 2 / 3 的话题卡：问题、答题框架、好用的表达、
可以讲的点；检查自己写的英文回答：中式英语（open the light、very like、although…but）、三单、过去的事没用过去时、
同一个词用太多、太短或太长（按语速估秒数）、没有连接词、混了中文；出能打印的口语练习卡 Word。不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from collections import Counter
from pathlib import Path

import hk_route as hk
from oe_data import ALIAS_KIND, FRAMES, TOPICS

TEXT_EXT = (".md", ".txt", ".docx")
WPS = 2.2  # 每秒说几个词（每分钟 130 词左右）
KINDS = ["日常", "雅思P1", "雅思P2", "雅思P3"]
# 每段回答的词数：(下限, 上限, 说明)
LEN = {"日常": (6, 80, "日常对话一次说一两句"), "雅思P1": (25, 90, "Part 1 每题 2～4 句、15～40 秒"),
       "雅思P2": (150, 300, "Part 2 要说满 1～2 分钟"), "雅思P3": (45, 150, "Part 3 每题 30～60 秒，观点＋原因＋例子")}

# 中式英语：(正则, 改成, 说明)
CHINGLISH = [
    (r"\bopen the (?:light|lights|tv|computer|air[- ]?conditioner)\b", "turn on the …", "开灯开电视用 turn on"),
    (r"\bclose the (?:light|lights|tv|computer)\b", "turn off the …", "关灯关电视用 turn off"),
    (r"\bplay (?:the )?(?:computer|phone|mobile phone)\b", "play games on the computer / use my phone", "「玩电脑」不能直译"),
    (r"\blearn (?:the )?knowledge\b", "gain knowledge / learn a lot", "knowledge 不和 learn 连用"),
    (r"\b(?:i|we|they|you) very (?:like|love|enjoy|want|hate)\b", "I really like …", "very 不能直接修饰动词"),
    (r"\bvery much like\b|\blike [a-z ]{1,20} very much very\b", "really like", "very much 放句末：I like it very much"),
    (r"\balthough\b[^.!?]{0,80}?,\s*but\b", "although … , …（去掉 but）", "although 和 but 只能用一个"),
    (r"\bbecause\b[^.!?]{0,80}?,\s*so\b", "because … , …（去掉 so）", "because 和 so 只能用一个"),
    (r"\bpeople mountain people sea\b", "really crowded / packed", "人山人海直译外国人听不懂"),
    (r"\b(?:make|makes|made) (?:a |some )?photos?\b", "take a photo", "拍照用 take"),
    (r"\b(?:see|saw|seeing) (?:a |the )?(?:tv|movie|movies|film|films)\b", "watch TV / see a film", "看电视用 watch"),
    (r"\beat(?:s|ing)? (?:the )?medicine\b|\bate (?:the )?medicine\b", "take medicine", "吃药用 take"),
    (r"\bdiscuss(?:ed|ing)? about\b", "discuss …", "discuss 后面不加 about"),
    (r"\breturn(?:ed)? back\b", "return / go back", "return 本身就是回来"),
    (r"\bthe reason is because\b", "the reason is that …", "reason 和 because 重复"),
    (r"\baccording to me\b", "in my view / personally", "说自己的看法不用 according to"),
    (r"\bi am agree\b|\bi'm agree\b", "I agree", "agree 是动词，不加 am"),
    (r"\bit is depend(?:s)?\b|\bit's depend(?:s)?\b", "it depends", "depend 是动词"),
    (r"\bgo(?:es|ing)? to (?:shopping|swimming|fishing|hiking|home)\b|\bwent to (?:shopping|swimming|fishing|home)\b",
     "go shopping / go home", "go shopping、go home 不加 to"),
    (r"\bmarried with\b", "married to", "嫁给／娶用 married to"),
    (r"\bexplain me\b", "explain to me", "explain 后面要 to"),
    (r"\bborrow me\b", "lend me", "借给我用 lend"),
    (r"\b(?:homeworks|informations|advices|furnitures|equipments|knowledges|luggages|feedbacks)\b", "去掉 s",
     "这几个词不可数"),
    (r"\brelax (?:myself|ourselves|yourself)\b", "relax / unwind", "relax 不带 myself"),
    (r"\bmore (?:better|easier|happier|bigger|cheaper|faster)\b|\bmost (?:happiest|biggest|best|easiest)\b",
     "better / the happiest", "比较级、最高级重复了"),
    (r"\bon (?:the )?(?:morning|afternoon|evening)\b(?! of)", "in the morning", "上午下午用 in"),
    (r"\bat (?:monday|tuesday|wednesday|thursday|friday|saturday|sunday)\b", "on Monday", "星期几用 on"),
    (r"\bin the internet\b", "on the internet / online", "网上用 on"),
    (r"\bfor example like\b|\bsuch as\b[^.!?]{0,60}\betc\b", "for example … / such as …（去掉 like、etc）", "意思重复"),
    (r"\bthere (?:have|has)\b", "there is / there are", "「有」用 there is"),
    (r"\bin my opinion,? i think\b", "in my opinion, … / I think …", "两个只用一个"),
    (r"\bi with my (?:friends?|family|parents|classmates)\b", "my friends and I", "别人在前、I 在后"),
    (r"\badd oil\b", "keep going / you've got this", "加油直译外国人听不懂"),
    (r"\bhow to say\b", "what's the word … / how do you say …", "想不起词时这样说"),
    (r"\b(?:i am|i'm) (?:very )?boring\b", "I'm bored", "boring 是「让人无聊」，自己无聊用 bored"),
    (r"\bmy english is (?:very )?poor\b", "I'm still working on my English", "考试里别自我贬低"),
]
OVERUSED = {"very": "really / pretty / incredibly", "good": "great / rewarding / decent / beneficial",
            "think": "I'd say / I reckon / in my view", "like": "be into / be keen on / enjoy",
            "interesting": "fascinating / engaging", "important": "crucial / essential",
            "many": "plenty of / a wide range of", "nice": "lovely / pleasant", "thing": "aspect / factor / point",
            "things": "aspects / factors", "also": "as well / on top of that", "so": "that's why / as a result",
            "because": "since / as / the main reason is", "happy": "glad / delighted / over the moon",
            "beautiful": "stunning / gorgeous / picturesque", "big": "huge / massive", "bad": "awful / terrible / not ideal",
            "a lot": "loads / a great deal", "and then": "after that / later on", "maybe": "perhaps / probably"}
LINKERS = re.compile(r"\b(?:first(?:ly)?|first of all|besides|moreover|however|on the other hand|for (?:example|instance)|"
                     r"that's why|as a result|to be honest|actually|personally|in my view|what's more|apart from that|"
                     r"also|although|whereas|then|after that|finally|overall|that said|because|since)\b", re.I)
PAST_MARK = re.compile(r"\b(?:yesterday|last (?:week|month|year|summer|winter|weekend|night|time|semester)|"
                       r"(?:\w+ )?(?:days?|weeks?|months?|years?) ago|when i was (?:a|young|little|\d+|in)|in (?:19|20)\d\d|once upon)\b", re.I)
PAST_VERB = re.compile(r"\b(?:\w+ed|was|were|had|did|went|saw|took|made|got|came|bought|felt|thought|told|said|met|left|ate|"
                       r"drank|began|knew|gave|found|became|spent|taught|brought|caught|ran|sat|wrote|won|lost|kept|"
                       r"paid|sent|heard|understood|chose|forgot|grew|drove|flew|swam|wore|fell|stood|used to|could|would)\b", re.I)
PRES_VERB = re.compile(r"\b(?:is|are|am|go|goes|have|has|do|does|take|takes|see|sees|eat|eats|buy|buys|feel|feels|"
                       r"think|thinks|meet|meets|get|gets|come|comes|make|makes|visit|visits|play|plays|tell|tells|say|says|"
                       r"give|gives|find|finds|want|wants|like|likes|teach|teaches|help|helps|start|starts)\b", re.I)
THIRD = re.compile(r"\b(he|she|it|my (?:mother|father|mom|mum|dad|friend|brother|sister|teacher|boss|grandma|grandpa))\s+"
                   r"(go|like|want|have|do|make|think|live|work|say|need|take|come|look|feel|know|eat|play|watch|teach|help|love|enjoy|give|tell)\b",
                   re.I)
AUX_BEFORE = re.compile(r"\b(?:does|did|do|can|could|will|would|should|might|must|may|let|make|makes|made|help|helps|helped|"
                        r"see|saw|watch|watched|hear|heard|to|and|or)\s+$", re.I)
FILLER = re.compile(r"\b(?:um+|uh+|er+|emm+|erm|you know)\b", re.I)


def words(s):
    return re.findall(r"[A-Za-z]+(?:'[a-z]+)?", s)


def sents(s):
    return [x.strip() for x in re.split(r"(?<=[.!?])\s+|\n+", s) if words(x)]


def pick_kind(s):
    if not s:
        return None
    k = re.sub(r"[\s_-]+", "", str(s)).lower().replace("part", "p").replace("雅思", "雅思")
    for a, v in ALIAS_KIND.items():
        if k == re.sub(r"[\s_-]+", "", a).lower():
            return v
    for v in KINDS:
        if k == v.lower():
            return v
    if re.fullmatch(r"p?([123])", k):
        return "雅思P" + re.fullmatch(r"p?([123])", k).group(1)
    raise hk.UserError(f"--kind 写：日常、雅思P1、雅思P2、雅思P3（也认 p1、part2）")


def pick_topic(s, kind=None):
    s = s.strip()
    pool = [t for t in TOPICS if not kind or t["kind"] == kind or (kind == "雅思P3" and t["kind"] == "雅思P2")]
    low = s.lower()
    for t in pool:
        if s == t["name"] or low == t["en"].lower():
            return t
    for t in pool:
        if s in t["alias"] or any(a and (a in s or (len(a) > 3 and a in low)) for a in t["alias"]):
            return t
    for t in pool:
        if s in t["name"] or t["name"] in s or (len(low) > 3 and low in t["en"].lower()):
            return t
    names = "、".join(t["name"] for t in pool)
    raise hk.UserError(f"没有「{s}」这个话题；可以选：{names}。别的话题也能练：用 check 直接查你的回答")


# ---------- 话题卡 ----------

def card_md(t, part3=False):
    kind = "雅思P3" if part3 and t.get("p3") else t["kind"]
    lo, hi, tip = LEN[kind]
    out = [f"# 口语卡：{t['name']}（{t['en']}）", "",
           f"> {kind if kind != '日常' else '日常场景'}；{tip}，大约 {lo}～{hi} 个词（每秒约 {WPS:g} 个词，"
           f"{lo / WPS:.0f}～{hi / WPS:.0f} 秒）。", ""]
    out += ["## 问题" if kind != "日常" else "## 对方可能会说", ""]
    if kind == "雅思P2":
        out += [f"**{t['qs'][0]}**", ""] + [f"- {q}" for q in t["qs"][1:]]
        out += ["", "准备 1 分钟：在纸上写 4～5 个关键词，不写整句。"]
    elif kind == "雅思P3":
        out += [f"- {q}" for q in t["p3"]]
    else:
        out += [f"- {q}" for q in t["qs"]]
    out += ["", "## 答题框架", "", "| 步 | 说什么 | 可以这样开口 |", "|---|---|---|"]
    for i, (a, b, c) in enumerate(FRAMES[kind], 1):
        out.append(f"| {i}. {a} | {b} | {c} |")
    out += ["", "## 好用的表达", ""] + [f"- {en}　{zh}" for en, zh in t["ph"]]
    out += ["", "## 可以讲的点", ""] + [f"- {x}" for x in t["ideas"]]
    if kind == "雅思P2" and t.get("p3"):
        out += ["", "## Part 3 可能追问", ""] + [f"- {q}" for q in t["p3"]]
    out += ["", "## 我的回答（写英文，写完跑 check）", ""]
    if kind == "雅思P2":
        out += ["【开头一句：I'd like to talk about …】", "【按提示讲，每点两三句】", "【一个具体的场景，过去的事用过去时】",
                "【为什么／感受】"]
    else:
        out += ["【第一句直接回答】", "【原因】", "【一个具体的例子：时间、地点、人】"]
    out += ["", "---", "", "说的时候别背稿：记关键词，用自己的话说；录下来听一遍，比写出来更有用。"]
    return "\n".join(out)


# ---------- 检查 ----------

def clean(text):
    text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
    m = re.search(r"## 我的回答[^\n]*\n(.*?)(?:\n---|\Z)", text, re.S)
    if m:
        text = m.group(1)
    lines = [l for l in text.split("\n") if not re.match(r"^\s*(?:#|>|\||-{3,})", l)]
    return "\n".join(lines).strip()


def guess_kind(n):
    if n >= 140:
        return "雅思P2"
    if n >= 20:
        return "雅思P1"
    return "日常"


def check_answer(text, kind=None):
    res = []
    body = clean(text)
    ph = re.findall(r"【[^】]*】", body)
    if ph:
        res.append(("✘", f"还有 {len(ph)} 处没填的【】：{'、'.join(list(dict.fromkeys(ph))[:3])}"))
        body = re.sub(r"【[^】]*】", " ", body)
    ws = words(body)
    n = len(ws)
    if not n:
        raise hk.UserError("「我的回答」下面还是【】，先把英文回答写上再查" if ph else "没读到英文")
    kind = kind or guess_kind(n)
    lo, hi, tip = LEN[kind]
    flat = re.sub(r"\s+", " ", body)
    low = flat.lower()
    zh = re.findall(r"[一-鿿]+", body)
    if zh:
        res.append(("⚠", f"混了中文：「{'」「'.join(list(dict.fromkeys(zh))[:4])}」；想不起的词用英文绕着说：a kind of … / the thing you use to …"))
    if n < lo:
        res.append(("⚠", f"{n} 个词，说出来约 {n / WPS:.0f} 秒，太短；{tip}（{lo}～{hi} 词）。加一个原因或一个具体的例子"))
    elif n > hi * 1.15:
        res.append(("·", f"{n} 个词，约 {n / WPS:.0f} 秒，偏长；{tip}" + ("，考官会打断" if kind == "雅思P1" else "")))
    for pat, fix, why in CHINGLISH:
        hits = list(dict.fromkeys(m.group(0) for m in re.finditer(pat, flat, re.I)))
        if hits:
            res.append(("⚠", f"中式英语「{'」「'.join(hits[:3])}」→ {fix}（{why}）"))
    thirds = []
    for m in THIRD.finditer(flat):
        if AUX_BEFORE.search(flat[max(0, m.start() - 12):m.start()]):
            continue
        thirds.append(m.group(0))
    if thirds:
        res.append(("⚠", f"三单：「{'」「'.join(list(dict.fromkeys(thirds))[:3])}」，he / she / it 后面的动词加 s（he goes、she likes）"))
    tense = []
    for s in sents(flat):
        if PAST_MARK.search(s) and not PAST_VERB.search(s) and PRES_VERB.search(s):
            tense.append(s)
    if tense:
        res.append(("⚠", f"{len(tense)} 句说的是过去（{PAST_MARK.search(tense[0]).group(0)}），动词还是现在时：「{tense[0][:60]}」；改成过去时（go → went，is → was）"))
    cnt = Counter(w.lower() for w in ws)
    joined = " ".join(w.lower() for w in ws)
    over = []
    for w, alt in OVERUSED.items():
        c = len(re.findall(rf"\b{w}\b", joined)) if " " in w else cnt.get(w, 0)
        if c >= (3 if n < 120 else 4):
            over.append((c, w, alt))
    if over:
        over.sort(reverse=True)
        res.append(("⚠" if over[0][0] >= 5 else "·", "用得太多：" + "；".join(f"{w} ×{c}（可换 {alt}）" for c, w, alt in over[:4])))
    ithink = len(re.findall(r"\bi think\b", low))
    if ithink >= 3:
        res.append(("·", f"I think 说了 {ithink} 次：换着用 I'd say、Personally、To be honest、I guess"))
    links = LINKERS.findall(flat)
    if kind in ("雅思P2", "雅思P3") and len(set(x.lower() for x in links)) < 2:
        res.append(("·", "几乎没有连接词：加 For example、What's more、That said、That's why，听起来更连贯"))
    if kind == "雅思P2" and not PAST_VERB.search(flat):
        res.append(("·", "通篇没有过去时：Part 2 最好讲一件具体发生过的事（I still remember the day when …）"))
    if kind in ("雅思P1", "雅思P3") and n >= 15 and not re.search(r"\bfor (?:example|instance)\b|\blike when\b|\blast (?:week|year|month|weekend)\b|\bonce\b|\bwhen i\b", low):
        res.append(("·", "没有具体的例子：加一句 For example, last weekend I …，回答马上不空"))
    fill = FILLER.findall(flat)
    if len(fill) >= 3:
        res.append(("·", f"um / you know 这类口头禅 {len(fill)} 个：停顿可以说 Well, let me think …"))
    longs = [s for s in sents(flat) if len(words(s)) > 30]
    if longs:
        res.append(("·", f"{len(longs)} 句超过 30 个词，说的时候容易乱：「{longs[0][:50]}…」拆成两句"))
    first = sents(flat)[0] if sents(flat) else ""
    if kind == "雅思P1" and re.match(r"(?i)(?:well,? )?(?:this is a (?:good|great|difficult) question|that's a (?:good|great) question)", first):
        res.append(("·", "开头先夸问题浪费时间：Part 1 第一句直接回答"))
    order = {"✘": 0, "⚠": 1}
    return sorted(res, key=lambda x: order.get(x[0], 2)), n, kind


# ---------- Word ----------

def write_word(out, cards):
    from docx import Document
    from docx.enum.table import WD_ROW_HEIGHT_RULE
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2)
    sec.top_margin = sec.bottom_margin = Cm(1.8)
    st = doc.styles["Normal"]
    st.font.name = "Calibri"
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    st.font.size = Pt(11)
    st.paragraph_format.space_after = Pt(3)
    st.paragraph_format.line_spacing = 1.2

    def run(p, text, size=None, bold=False, color=None, font=None):
        r = p.add_run(text)
        r.bold = bold
        if size:
            r.font.size = Pt(size)
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
        if font:
            r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        return r

    def head(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(8)
        run(p, text, 12, True, "2E6B4F", "黑体")

    def shade(cell, color):
        tc = cell._element.get_or_add_tcPr()
        sh = OxmlElement("w:shd")
        sh.set(qn("w:val"), "clear")
        sh.set(qn("w:fill"), color)
        tc.append(sh)

    def table(rows, widths, header=True):
        t = doc.add_table(rows=len(rows), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for g, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), widths):
            g.set(qn("w:w"), str(int(w * 567)))
        for i, r in enumerate(rows):
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.text = ""
                run(c.paragraphs[0], v, 10, header and i == 0, None, "黑体" if header and i == 0 else None)
                if header and i == 0:
                    shade(c, "E2EFDA")
        return t

    for k, (t, kind) in enumerate(cards):
        lo, hi, tip = LEN[kind]
        p = doc.add_paragraph()
        p.paragraph_format.page_break_before = bool(k)
        run(p, f"{kind if kind != '日常' else '日常场景'}　", 10, True, "888888", "黑体")
        run(p, f"{t['name']}  ", 18, True, None, "黑体")
        run(p, t["en"], 13, False, "2E6B4F")
        p = doc.add_paragraph()
        run(p, f"{tip}；约 {lo}～{hi} 个词（{lo / WPS:.0f}～{hi / WPS:.0f} 秒）", 9, False, "888888")
        head("问题" if kind != "日常" else "对方可能会说")
        qs = t["p3"] if kind == "雅思P3" else t["qs"]
        if kind == "雅思P2":
            p = doc.add_paragraph()
            run(p, qs[0], 12, True)
            for q in qs[1:]:
                doc.add_paragraph(q, style="List Bullet")
        else:
            for q in qs:
                doc.add_paragraph(q, style="List Bullet")
        head("答题框架")
        table([["步", "说什么", "可以这样开口"]] + [[f"{i}. {a}", b, c] for i, (a, b, c) in enumerate(FRAMES[kind], 1)],
              [2.8, 5.8, 8.4])
        head("好用的表达")
        table([[en, zh] for en, zh in t["ph"]], [10.5, 6.5], header=False)
        head("可以讲的点")
        doc.add_paragraph("　·　".join(t["ideas"]))
        if kind == "雅思P2" and t.get("p3"):
            head("Part 3 可能追问")
            for q in t["p3"]:
                doc.add_paragraph(q, style="List Bullet")
        head("我的关键词（不写整句）" if kind == "雅思P2" else "我的回答要点")
        box = doc.add_table(rows=1, cols=1)
        box.style = "Table Grid"
        box.rows[0].height = Cm(3.6 if kind == "雅思P2" else 3.2)
        box.rows[0].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        p = box.cell(0, 0).paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        run(p, "练了 □ □ □ 遍　录音 □　计时 ____ 秒", 9, False, "888888")
    doc.save(str(out))


# ---------- 命令 ----------

SAMPLE = """Well, this is a good question. I think my hometown is a very beautiful city, I very like it.
Although it is not very big, but there have many good restaurants and many good parks.
Last year my friend come to visit me and we go to shopping together, it is very good.
In my opinion, I think the people there is very friendly, because they are very kind, so I am very happy.
My father like to take me to eat 小笼包 on the weekend, it is very very good.
"""


def read_doc(a):
    if getattr(a, "text", None):
        return a.text.replace("\\n", "\n"), None
    if not getattr(a, "file", None):
        raise hk.UserError("给回答文件（txt、md、Word），或者用 --text 直接贴英文")
    f = hk.need_file(a.file, *TEXT_EXT)
    return hk.read_text(f), f


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:20] or "口语卡"


def cmd_sample(a):
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    out = hk.new_path(out / "示例口语回答.txt" if out.is_dir() else out)
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"已存：{out}\n雅思 Part 1「家乡」的回答，故意写了中式英语、三单、过去时、very 太多、混中文；")
    print(f"跑 check {out.name} --kind p1 看看")
    return 0


def cmd_topics(a):
    kind = pick_kind(a.kind)
    for k in KINDS[:3]:
        if kind and kind != k and not (kind == "雅思P3" and k == "雅思P2"):
            continue
        ts = [t for t in TOPICS if t["kind"] == k]
        print(f"【{k}】" + "、".join(t["name"] for t in ts))
    print("\n雅思P3 的追问跟着 Part 2 话题走（card --topic 一个对你有影响的人 --part3）。")
    print("这里是常考的话题类型，不是当季题库；当季题目以考试官方和机构发布的为准。")
    return 0


def cmd_card(a):
    kind = pick_kind(a.kind)
    if not a.topic:
        raise hk.UserError("用 --topic 选话题，跑 topics 看有哪些")
    t = pick_topic(a.topic, kind)
    part3 = a.part3 or kind == "雅思P3"
    if part3 and not t.get("p3"):
        raise hk.UserError("Part 3 追问只有 Part 2 话题有，跑 topics --kind p2 看看")
    md = card_md(t, part3)
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"口语卡_{safe(t['name'])}{'_P3' if part3 else ''}.md")
    out.write_text(md + "\n", encoding="utf-8")
    print(md)
    print(f"\n已存：{out}（在「我的回答」下面写英文，写完跑 check {out.name}）")
    return 0


def cmd_check(a):
    text, f = read_doc(a)
    kind = pick_kind(a.kind)
    res, n, kind2 = check_answer(text, kind)
    print(f"检查：{f.name if f else '贴的回答'}（{n} 个词，说出来约 {n / WPS:.0f} 秒，按{kind2}查）\n")
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")
    if not kind:
        print("\n没给 --kind，按字数猜的；可以写 --kind 日常 / p1 / p2 / p3。")
    print("只查常见的问题，不是打分；语法拿不准的地方请老师或母语者再看一遍。")
    return 0


def cmd_word(a):
    kind = pick_kind(a.kind)
    if a.topics:
        names = [x for x in re.split(r"[,，、;；\s]+", a.topics) if x]
        ts = [pick_topic(x, kind) for x in names]
    elif kind:
        ts = [t for t in TOPICS if t["kind"] == (kind if kind != "雅思P3" else "雅思P2")]
    else:
        raise hk.UserError("用 --topics 给几个话题（逗号隔开），或者 --kind 出一整类")
    cards = []
    for t in ts:
        cards.append((t, "雅思P3" if kind == "雅思P3" else t["kind"]))
        if a.part3 and t.get("p3") and kind != "雅思P3":
            cards.append((t, "雅思P3"))
    name = ts[0]["name"] if len(ts) == 1 else (f"{kind}" if not a.topics else f"{ts[0]['name']}等{len(ts)}个")
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"口语练习卡_{safe(name)}.docx")
    write_word(out, cards)
    print(f"已存：{out}（{len(cards)} 张卡，一张一页：问题、答题框架、好用的表达、写关键词的空框）")
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="oe.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="出一段有问题的英文回答")
    c.add_argument("--out")
    c = s.add_parser("topics", help="列出话题")
    c.add_argument("--kind", help="日常、雅思P1、雅思P2、雅思P3")
    c = s.add_parser("card", help="出一张话题卡")
    c.add_argument("--topic")
    c.add_argument("--kind")
    c.add_argument("--part3", action="store_true", help="出 Part 2 话题的 Part 3 追问卡")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查英文回答")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--kind")
    c = s.add_parser("word", help="出能打印的口语练习卡 Word")
    c.add_argument("--topics", help="几个话题，逗号隔开")
    c.add_argument("--kind")
    c.add_argument("--part3", action="store_true", help="Part 2 话题后面跟一张 Part 3 卡")
    c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "topics": cmd_topics, "card": cmd_card, "check": cmd_check, "word": cmd_word}, argv)


if __name__ == "__main__":
    sys.exit(main())
