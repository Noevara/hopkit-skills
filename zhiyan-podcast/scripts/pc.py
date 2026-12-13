"""AI 播客·双人对谈稿：把文章（txt、md、Word）拆成双人对谈骨架（开场钩子、几个话题一问一答、收尾），按语速估时长；
检查对谈稿：每人说了多少、占比、一口气说太久、同一人连着说、书面语（因此、然而、综上所述、进行了……）、长句没停顿、
念不出来的符号（网址、表格、箭头）、没有提问和接话、没开场钩子、没收尾、没填的【】；出带时间点的稿子 Word，
和去掉舞台提示、给配音工具用的纯文本。不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

TEXT_EXT = (".md", ".txt", ".docx")
SPEED = 4.0  # 每秒几个字（一分钟 240 字左右）
LONG = 150  # 一次说超过这么多字（约 40 秒）就算长

FORMATS = [
    ("访谈", "一个问一个答：主持人提问、追问、总结，嘉宾讲经历和观点", "开场钩子 → 介绍嘉宾 → 3～5 个问题，每个问题追问一次 → 嘉宾给一句建议 → 收尾"),
    ("讲书／讲文章", "一个人读过，另一个人替听众发问", "一句最意外的结论 → 这本书／文章讲什么 → 3 个要点，每个点举例 → 有什么不同意的 → 能马上做的一件事"),
    ("新闻解读", "一个讲发生了什么，一个问「和我有什么关系」", "一句话说事件 → 来龙去脉 → 各方说法 → 对普通人的影响 → 接下来看什么"),
    ("闲聊", "两个人轮流说自己的经历，有来有回", "一个共同话题 → 各说一段经历 → 争一个小分歧 → 各自的结论"),
]
# 书面语 → 口语
WRITTEN = [
    ("综上所述", "说白了／总的来说"), ("值得注意的是", "有意思的是"), ("与此同时", "同时／这时候"), ("由此可见", "所以你看"),
    ("换言之", "换句话说"), ("鉴于", "因为"), ("据悉", "听说"), ("笔者", "我"), ("本文", "今天"), ("如下", "下面这几个"),
    ("予以", "给"), ("尚未", "还没"), ("无法", "没法"), ("然而", "不过／可是"), ("因此", "所以"), ("此外", "还有"),
    ("进行了?", "直接用动词，比如「进行讨论」说成「聊」"), ("该(?=公司|研究|方法|产品|团队|项目|政策)", "这家／这个"),
    ("亦", "也"), ("均", "都"), ("皆", "都"), ("即(?=是|为|可)", "就"), ("之所以", "为什么……是因为"),
    ("其(?=中|他|次|实)", None),
]
WRITTEN_RE = [(re.compile(w), w.split("(")[0].rstrip("?了"), s) for w, s in WRITTEN if s]
SYMBOL = re.compile(r"https?://\S+|www\.\S+|\|[^|\n]*\||→|←|=>|①|②|③|\*\*|#{1,6}\s|[★☆●◆■▲]|\\[a-z]+")
STAGE = re.compile(r"[（(][^）)]{1,10}[）)]|\[[^\]]{1,10}\]")
REACT = re.compile(r"^(?:对|嗯|哈|是|没错|真的|确实|啊|哦|诶|欸|天哪|不是吧|等等|对对|然后呢|所以)|[吗呢吧]？|？")
HOOKISH = re.compile(r"[？?]|\d|你知道|有没有|没想到|居然|竟然|其实|最|第一次|为什么")
ENDING = re.compile(r"再见|下期|拜拜|谢谢(?:大家|收听|你)|感谢收听|今天就聊到|我们下次|总结一下|最后一句")
SPEAKER = re.compile(r"^\s*[*_]{0,2}([^\s：:*_#>【\[（(]{1,8})[*_]{0,2}\s*[：:]\s*(.*)$")


def count(s):
    return len(re.findall(r"[一-鿿]", s)) + len(re.findall(r"[A-Za-z]+|\d+(?:\.\d+)?", s))


def fmt_t(x):
    return f"{int(x // 60)}:{int(x % 60):02d}"


def speech(s):
    """去掉舞台提示（笑）[停顿]，只留要念的字"""
    return STAGE.sub("", s).strip()


# ---------- 读文章 ----------

def sections(text):
    """文章 → [(小标题, [段落])]；没有小标题就按段落数分 3～5 段"""
    text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
    title = None
    secs, cur = [], None
    for raw in text.split("\n"):
        l = raw.strip()
        if not l:
            continue
        m = re.match(r"^(#{1,6})\s+(.+)$", l)
        if m:
            if len(m.group(1)) == 1 and title is None and not secs and cur is None:
                title = m.group(2).strip()
                continue
            cur = (m.group(2).strip(), [])
            secs.append(cur)
            continue
        if re.match(r"^[|>]|^-{3,}$", l):
            continue
        l = re.sub(r"^\s*(?:[-*+]|\d+[.、．)])\s*", "", l)
        if count(l) < 4:
            continue
        if cur is None:
            cur = (None, [])
            secs.append(cur)
        cur[1].append(l)
    secs = [s for s in secs if s[1]]
    if len(secs) == 1 and secs[0][0] is None:
        paras = secs[0][1]
        k = max(1, min(5, round(len(paras) / 2)))
        if len(paras) >= 3:
            k = max(3, k)
        size = -(-len(paras) // k)
        secs = [(None, paras[i:i + size]) for i in range(0, len(paras), size)]
    return title, secs


def first_sent(p, n=40):
    s = re.split(r"(?<=[。！？!?；;])", p)[0].strip()
    return s if count(s) <= n else s[:n] + "…"


def nums_in(ps):
    found = []
    for p in ps:
        for m in re.finditer(r"[^，。；！？,;!?\s]{0,8}\d+(?:\.\d+)?\s*(?:%|％|倍|万|亿|个|人|年|天|小时|分钟|元|块|次|岁|公里|斤)[^，。；！？,;!?\s]{0,6}", p):
            found.append(m.group(0).strip())
    return list(dict.fromkeys(found))[:3]


def topic_name(head, paras, i):
    if head:
        return re.sub(r"^[一二三四五六七八九十\d]+[、.．]\s*", "", head)[:20]
    s = re.split(r"[，。：；！？,:;!?]", paras[0])[0]
    return (s[:14] + "…") if count(s) > 14 else s or f"话题 {i}"


# ---------- 骨架 ----------

def outline_md(title, secs, a, b, speed):
    out = [f"# {title}", "",
           f"> {a} 带话题、提问、追问；{b} 讲内容、举例子。【】里换成你们自己说的话，用大白话，一次别超过 {LONG} 字（约 {LONG / speed:.0f} 秒）。",
           "> 每个话题下面的注释是原文要点，聊的时候别照念原文。写完跑 check 查时长、谁说得太多、书面语。", "",
           "## 开场（约 1 分钟）", ""]
    hook = None
    for _, ps in secs:
        for p in ps:
            for s in re.split(r"(?<=[。！？!?])", p):
                if count(s) >= 8 and re.search(r"\d|没想到|其实|竟然|居然|最|不是|反而", s):
                    hook = s.strip()
                    break
            if hook:
                break
        if hook:
            break
    out += [f"<!-- 钩子可以用原文这句改成大白话：{first_sent(hook, 50)} -->" if hook else "<!-- 钩子：原文里最让人意外的一个结论或数字 -->",
            f"{a}：【一句钩子，先抛结论或问题，比如「你知道……吗？」】",
            f"{b}：【接一句，说说自己的第一反应】",
            f"{a}：欢迎收听，今天我们聊聊「{title}」。【一句话说为什么值得聊、和听众有什么关系】", ""]
    total = 60
    for i, (head, ps) in enumerate(secs, 1):
        chars = sum(count(p) for p in ps)
        mins = max(1.5, min(5, chars * 1.2 / speed / 60))
        total += mins * 60
        name = topic_name(head, ps, i)
        pts = [first_sent(p) for p in ps[:3]]
        ns = nums_in(ps)
        out += [f"## 话题 {i}：{name}（聊 {mins:.0f} 分钟左右）", "",
                "<!-- 原文要点：" + "；".join(pts) + (f"｜数字：{'、'.join(ns)}" if ns else "") + " -->",
                f"{a}：【用一个问题把这段引出来，围绕「{name}」，替听众问】",
                f"{b}：【用大白话讲第一个要点：{first_sent(ps[0], 24)}】",
                f"{a}：【追问一句，或者打个比方：「是不是就像……」】",
                f"{b}：【举一个例子{'或者说这个数字：' + ns[0] if ns else '，最好是身边的事'}】"]
        if len(ps) > 1:
            out += [f"{a}：【接话：「那……呢？」】", f"{b}：【讲第二个要点：{first_sent(ps[1], 24)}】"]
        out += [f"{a}：【一句话小结这一段，顺手引到下一个话题】", ""]
    total += 60
    out += ["## 收尾（约 1 分钟）", "",
            f"{a}：【总结今天聊的，最多三点】",
            f"{b}：【给听众一件马上能做的事，或者留一个问题让大家想】",
            f"{a}：【告别：今天就聊到这里，我们下期见】", "",
            "---", "", f"按每秒 {speed:g} 个字估，聊完大约 {total / 60:.0f} 分钟。"]
    return "\n".join(out)


# ---------- 读对谈稿 ----------

def parse_script(text):
    """→ (标题, [dict(who, text, part)])；没写「名字：」的行接到上一个人后面"""
    text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
    title, part, turns = None, None, []
    for raw in text.split("\n"):
        l = raw.strip()
        if not l or re.match(r"^(?:>|-{3,}$|\|)", l):
            continue
        m = re.match(r"^(#{1,6})\s+(.+)$", l)
        if m:
            if len(m.group(1)) == 1 and title is None and not turns:
                title = m.group(2).strip()
            else:
                part = m.group(2).strip()
            continue
        m = SPEAKER.match(l)
        if m and count(m.group(1)) and not re.search(r"\d{1,2}[:：]\d{2}", l[:8]):
            turns.append(dict(who=m.group(1), text=m.group(2).strip(), part=part))
        elif turns:
            turns[-1]["text"] += l
        else:
            turns.append(dict(who="?", text=l, part=part))
    # 「其实我想说：……」这种句中冒号不算换人：只出现一次、名字超过 4 个字的并回上一段
    freq = {}
    for t in turns:
        freq[t["who"]] = freq.get(t["who"], 0) + 1
    out = []
    for t in turns:
        if out and len(freq) > 2 and freq[t["who"]] == 1 and len(t["who"]) > 4:
            out[-1]["text"] += t["who"] + "：" + t["text"]
        else:
            out.append(t)
    return title, [t for t in out if t["text"]]


def analyze(turns, speed):
    t = 0.0
    for x in turns:
        x["say"] = speech(x["text"])
        x["n"] = count(x["say"])
        x["st"] = t
        x["sec"] = x["n"] / speed + 0.6
        t += x["sec"]
    by = {}
    for x in turns:
        d = by.setdefault(x["who"], dict(n=0, turns=0, q=0))
        d["n"] += x["n"]
        d["turns"] += 1
        d["q"] += len(re.findall(r"[？?]", x["say"]))
    return dict(total=t, chars=sum(x["n"] for x in turns), by=by)


# ---------- 检查 ----------

def check_script(text, turns, st, minutes=None, speed=SPEED):
    res = []
    ph = re.findall(r"【[^】]+】", text)
    if ph:
        res.append(("✘", f"还有 {len(ph)} 处没填的【】：{'、'.join(list(dict.fromkeys(ph))[:3])}"))
    by = st["by"]
    names = [k for k in by if k != "?"]
    if "?" in by:
        res.append(("⚠", f"开头有 {by['?']['n']} 字没写是谁说的：每段前面写「名字：」，配音工具才分得清两个人"))
    if len(names) < 2:
        res.append(("⚠", f"只认出 {len(names)} 个说话人（{'、'.join(names) or '没有'}）：每段开头写「主持：」「嘉宾：」这样的名字加冒号"))
        return sorted(res, key=lambda x: {"✘": 0, "⚠": 1}.get(x[0], 2))
    tot = max(1, st["chars"])
    top = max(names, key=lambda k: by[k]["n"])
    share = by[top]["n"] / tot
    if len(names) == 2 and share > 0.7:
        other = [k for k in names if k != top][0]
        res.append(("⚠", f"{top} 说了 {share:.0%}，{other} 只有 {1 - share:.0%}：像一个人在念稿，另一个人只会「对」「嗯」；"
                         f"把 {top} 的长段拆开，中间让 {other} 提问、举例或者说不同意见"))
    longs = [x for x in turns if x["n"] > LONG]
    if longs:
        res.append(("⚠", f"{len(longs)} 段一口气超过 {LONG} 字（约 {LONG / speed:.0f} 秒）："
                         + "；".join(f"{fmt_t(x['st'])} {x['who']} {x['n']} 字「{x['say'][:14]}…」" for x in longs[:3])
                         + "；听众听不住，拆成两三段，中间插一句接话"))
    same = [x for i, x in enumerate(turns) if i and x["who"] == turns[i - 1]["who"] and x["part"] == turns[i - 1]["part"]]
    if same:
        res.append(("·", f"{len(same)} 处同一个人连着说两段（如 {fmt_t(same[0]['st'])} {same[0]['who']}）：合成一段，或者中间加对方一句"))
    hits = {}
    for x in turns:
        for rx, w, sug in WRITTEN_RE:
            for m in rx.finditer(x["say"]):
                hits.setdefault(w, [sug, 0])[1] += 1
    if hits:
        lv = "⚠" if sum(v[1] for v in hits.values()) >= 4 else "·"
        res.append((lv, "书面语，念出来像读文章：" + "；".join(f"「{w}」{n} 次→{sug}" for w, (sug, n) in
                                                     sorted(hits.items(), key=lambda kv: -kv[1][1])[:6])))
    breath = []
    for x in turns:
        for seg in re.split(r"[，。！？；、,.!?;：:…—\s]+", x["say"]):
            if count(seg) > 30:
                breath.append((x, seg))
    if breath:
        x, seg = breath[0]
        res.append(("·", f"{len(breath)} 处 30 字以上没有停顿：{fmt_t(x['st'])}「{seg[:18]}…」；加逗号，或者拆成两句"))
    sym = [(x, m.group(0)) for x in turns for m in SYMBOL.finditer(x["text"])]
    if sym:
        res.append(("⚠", f"{len(sym)} 处念不出来的符号：" + "、".join(f"「{g[:20]}」" for _, g in sym[:4])
                         + "；网址说成「在简介里」，表格和箭头改成一句话"))
    q = sum(by[k]["q"] for k in names)
    if q < max(2, len(turns) // 8):
        res.append(("⚠", f"全篇只有 {q} 个问句：对谈要有来有回，让一个人替听众发问（「为什么？」「那普通人怎么办？」）"))
    react = sum(1 for x in turns if REACT.search(x["say"][:6]) or "？" in x["say"])
    if len(turns) >= 6 and react < len(turns) * 0.2:
        res.append(("·", "很少接对方的话：每段开头加一句回应（「对，而且……」「等一下，你是说……？」），听起来才像在聊天"))
    head = "".join(x["say"] for x in turns[:3])
    if not HOOKISH.search(head):
        res.append(("·", f"开场前三段「{head[:20]}…」没有问题、数字或意外的结论：先抛一个钩子再说「欢迎收听」"))
    tail = "".join(x["say"] for x in turns[-3:])
    if len(turns) >= 6 and not ENDING.search(tail):
        res.append(("·", "结尾没有收住：加一句总结和告别（「今天就聊到这里，下期见」）"))
    stage = [m.group(0) for x in turns for m in STAGE.finditer(x["text"])]
    if stage:
        res.append(("·", f"{len(stage)} 处括号里的舞台提示（如「{stage[0]}」）：自己录音照做；用配音工具前跑 export 去掉，不然会被念出来"))
    if minutes:
        m = st["total"] / 60
        if m > minutes * 1.15:
            res.append(("⚠", f"约 {m:.0f} 分钟，比目标 {minutes:g} 分钟长：删掉重复的解释，或者拆成上下两期"))
        elif m < minutes * 0.7:
            res.append(("·", f"约 {m:.0f} 分钟，比目标 {minutes:g} 分钟短：每个话题加一个例子或者一次追问"))
    return sorted(res, key=lambda x: {"✘": 0, "⚠": 1}.get(x[0], 2))


# ---------- Word ----------

COLORS = ["2E6B4F", "B5562B", "3A5F9E", "8A4FA3"]


def write_word(out, title, turns, st, speed):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.4)
    sec.top_margin = sec.bottom_margin = Cm(2.2)
    s = doc.styles["Normal"]
    s.font.name = "Times New Roman"
    s.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    s.font.size = Pt(11.5)
    s.paragraph_format.space_after = Pt(5)
    s.paragraph_format.line_spacing = 1.35

    def run(p, text, size=None, bold=False, color=None, italic=False, font=None):
        r = p.add_run(text)
        r.bold, r.italic = bold, italic
        if size:
            r.font.size = Pt(size)
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
        if font:
            r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        return r

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run(p, title, 18, True, font="黑体")
    names = [k for k in st["by"] if k != "?"]
    col = {k: COLORS[i % len(COLORS)] for i, k in enumerate(names)}
    info = "　".join(f"{k} {st['by'][k]['n']} 字（{st['by'][k]['n'] / max(1, st['chars']):.0%}）" for k in names)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run(p, f"约 {st['total'] / 60:.0f} 分钟（每秒 {speed:g} 字）　{info}", 9.5, color="777777")
    part = None
    for x in turns:
        if x["part"] and x["part"] != part:
            part = x["part"]
            h = doc.add_paragraph()
            h.paragraph_format.space_before = Pt(10)
            run(h, part, 13, True, color="333333", font="黑体")
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(2.2)
        p.paragraph_format.first_line_indent = Cm(-2.2)
        run(p, fmt_t(x["st"]) + "  ", 8.5, color="999999")
        run(p, x["who"] + "　", None, True, col.get(x["who"], "555555"), font="黑体")
        last = 0
        for m in STAGE.finditer(x["text"]):
            run(p, x["text"][last:m.start()])
            run(p, m.group(0), 10, color="999999", italic=True)
            last = m.end()
        run(p, x["text"][last:])
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    run(p, "左边是开始的时间点（按语速估）；灰色斜体是舞台提示，录音时照做，不用念。", 9, color="888888")
    doc.save(str(out))


# ---------- 命令 ----------

SAMPLE_ART = """# 午睡到底该睡多久

很多人觉得午睡越久越解乏，其实睡超过 30 分钟，醒来反而更困。

这是因为人入睡大约 30 分钟后会进入深睡眠，这时候被叫醒，大脑还没反应过来，会有一段昏昏沉沉的时间，叫睡眠惯性。

研究建议午睡控制在 10 到 20 分钟，最晚不要超过下午 3 点，不然晚上会睡不着。

有个小办法：午睡前喝一杯咖啡。咖啡因大约 20 分钟后起效，正好在你醒来的时候，醒得更快。

如果中午实在没时间睡，闭眼休息 5 分钟也有用，关键是让眼睛和大脑停下来。

但也不是每个人都需要午睡。晚上睡够 7 小时、下午不犯困的人，不睡也完全没问题。
"""

SAMPLE_SCRIPT = """# 午睡到底该睡多久

主持：大家好，欢迎收听本期节目，今天我们来进行一下关于午睡这个话题的讨论。
嘉宾：嗯。
主持：综上所述，午睡时间并非越长越好，因此我们需要对午睡时长予以控制。值得注意的是，当人入睡约三十分钟后便会进入深度睡眠阶段，此时被唤醒会产生睡眠惯性，然而很多人对此尚未形成正确的认识，此外午睡时间过晚亦会影响夜间睡眠，研究均表明午睡应控制在十到二十分钟之间并且最好在下午三点之前结束，详细数据见下表 | 时长 | 效果 |。
主持：（停顿）还有一个小技巧，就是午睡前可以喝一杯咖啡 → 醒来更清醒。
嘉宾：对。
主持：【这里再补一个例子】
"""


def read_in(a):
    if getattr(a, "text", None):
        return a.text.replace("\\n", "\n"), None
    if not getattr(a, "file", None):
        raise hk.UserError("给文件（txt、md、Word），或者用 --text 直接贴（换行写 \\n）")
    f = hk.need_file(a.file, *TEXT_EXT)
    return hk.read_text(f), f


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:20] or "播客"


def two_names(s):
    xs = [x.strip() for x in re.split(r"[,，、/／]", s or "") if x.strip()]
    if not s:
        return "主持", "嘉宾"
    if len(xs) != 2:
        raise hk.UserError("--names 写两个名字，逗号隔开，比如 --names \"小林,阿杰\"")
    return xs[0], xs[1]


def load_script(a):
    text, f = read_in(a)
    title, turns = parse_script(text)
    if not turns:
        raise hk.UserError("没读到对话：每段开头写「名字：」，比如「主持：今天聊……」")
    st = analyze(turns, a.speed)
    return text, f, title or (f.stem if f else "对谈稿"), turns, st


def cmd_sample(a):
    d = Path(a.out).expanduser() if a.out else Path.cwd()
    f1 = hk.new_path(d / "示例文章.md")
    f1.write_text(SAMPLE_ART, encoding="utf-8")
    f2 = hk.new_path(d / "示例对谈稿.md")
    f2.write_text(SAMPLE_SCRIPT, encoding="utf-8")
    print(f"已存：{f1}（一篇短文章，拿来出对谈骨架）\n已存：{f2}（故意写了一个人说太多、书面语、长段、网址和箭头、没提问、没收尾）")
    print(f"跑 outline {f1.name} 出骨架；跑 check {f2.name} 看看问题")
    return 0


def cmd_formats(a):
    for name, how, flow in FORMATS:
        print(f"【{name}】{how}\n  顺序：{flow}")
    print(f"\n一次说话别超过 {LONG} 字（约 {LONG / SPEED:.0f} 秒）；两个人说的字数最好在四六开以内。")
    return 0


def cmd_outline(a):
    text, f = read_in(a)
    title, secs = sections(text)
    if not secs:
        raise hk.UserError("文章里没读到正文")
    title = a.title or title or (f.stem if f else "今天的话题")
    na, nb = two_names(a.names)
    md = outline_md(title, secs, na, nb, a.speed)
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"对谈骨架_{safe(title)}.md")
    out.write_text(md + "\n", encoding="utf-8")
    print(md)
    print(f"\n已存：{out}（{len(secs)} 个话题；把【】换成你们的话，跑 check {out.name}）")
    return 0


def summary(name, turns, st):
    by = st["by"]
    print(f"【{name}】{len(turns)} 段、{st['chars']} 字，约 {st['total'] / 60:.1f} 分钟")
    for k, d in by.items():
        print(f"  {k}：{d['turns']} 段、{d['n']} 字（{d['n'] / max(1, st['chars']):.0%}），平均每段 {d['n'] / d['turns']:.0f} 字，问句 {d['q']}")


def cmd_check(a):
    text, f, title, turns, st = load_script(a)
    res = check_script(text, turns, st, a.minutes, a.speed)
    summary(f.name if f else "贴的稿子", turns, st)
    print()
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")
    print(f"\n时长按每秒 {a.speed:g} 字估（--speed 改），真录时会因停顿、笑场再长一点。")
    return 0


def cmd_word(a):
    text, f, title, turns, st = load_script(a)
    ph = re.findall(r"【[^】]+】", text)
    if ph:
        raise hk.UserError(f"还有没填的【】：{'、'.join(list(dict.fromkeys(ph))[:3])}")
    title = a.title or title
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"对谈稿_{safe(title)}.docx")
    write_word(out, title, turns, st, a.speed)
    print(f"已存：{out}（{len(turns)} 段，约 {st['total'] / 60:.0f} 分钟，每段前面有时间点）")
    return 0


def cmd_export(a):
    text, f, title, turns, st = load_script(a)
    ph = re.findall(r"【[^】]+】", text)
    if ph:
        raise hk.UserError(f"还有没填的【】：{'、'.join(list(dict.fromkeys(ph))[:3])}")
    ren = {}
    for kv in re.split(r"[,，]", a.rename or ""):
        if "=" in kv:
            k, v = kv.split("=", 1)
            ren[k.strip()] = v.strip()
    lines, dropped = [], 0
    for x in turns:
        say = x["say"]
        dropped += len(STAGE.findall(x["text"]))
        say = re.sub(r"[*_#`]+", "", say)
        say = re.sub(r"\s+", " ", say).strip()
        if say:
            lines.append(f"{ren.get(x['who'], x['who'])}：{say}")
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"配音稿_{safe(title)}.txt")
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"已存：{out}（{len(lines)} 段，去掉了 {dropped} 处舞台提示；一行一段，「名字：」开头）")
    left = [m.group(0) for l in lines for m in SYMBOL.finditer(l)]
    if left:
        print(f"注意：还有念不出来的符号「{'」「'.join(left[:3])}」，配音前改成一句话")
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="pc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="出一篇示例文章和一篇有问题的对谈稿")
    c.add_argument("--out", help="存到哪个文件夹")
    s.add_parser("formats", help="几种双人播客的结构")
    for name, h in (("outline", "把文章拆成双人对谈骨架"), ("check", "检查对谈稿"), ("word", "出带时间点的稿子 Word"),
                    ("export", "出给配音工具用的纯文本")):
        c = s.add_parser(name, help=h)
        c.add_argument("file", nargs="?")
        c.add_argument("--text")
        c.add_argument("--speed", type=float, default=SPEED, help="每秒念几个字，默认 4")
        if name == "outline":
            c.add_argument("--names", help="两个人的名字，逗号隔开，默认 主持,嘉宾")
            c.add_argument("--title")
        if name == "check":
            c.add_argument("--minutes", type=float, help="想做多长，查时长")
        if name == "word":
            c.add_argument("--title")
        if name == "export":
            c.add_argument("--rename", help="换名字，比如 \"主持=男声,嘉宾=女声\"")
        if name != "check":
            c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "formats": cmd_formats, "outline": cmd_outline, "check": cmd_check,
                      "word": cmd_word, "export": cmd_export}, argv)


if __name__ == "__main__":
    sys.exit(main())
