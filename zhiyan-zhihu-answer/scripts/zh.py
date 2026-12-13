"""知乎回答：按问题类型（评价、方法、原因、清单推荐、经历体验、选择、概念）出回答提纲（开头一句话结论、小标题、
每段放什么证据、结尾），存成 Markdown；检查回答：开头绕不绕、有没有先给结论、数据和「研究表明」有没有出处、
加微信、私信领取、评论区扣 1 这类导流、硬广语气和没写利益相关、长度、小标题、大段落、求赞太多、模板腔、
经历题没有自己的经历、绝对化承诺。不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

TEXT_EXT = (".md", ".txt", ".docx")

TYPES = {
    "评价": (r"如何评价|怎么评价|怎么看|如何看待|评价一下", "如何评价／怎么看"),
    "方法": (r"怎么(?:做|办|学|才能|样才能|提高|准备|入门)|如何(?!评价|看待)|有什么(?:办法|技巧|方法)|怎样", "怎么做／如何"),
    "原因": (r"为什么|为何|什么原因|怎么回事|凭什么", "为什么"),
    "清单": (r"有哪些|推荐|有什么好|值得(?:看|读|买|一看)的|必备", "有哪些／推荐"),
    "经历": (r"体验|经历|是(?:一)?种(?:怎样|什么)|感受|后来怎么样|你见过|你遇到过", "是什么体验／经历"),
    "选择": (r"还是|值得吗|值不值|该不该|要不要|是否|能不能|可以吗|划算吗", "A 还是 B／值不值"),
    "概念": (r"是什么|什么是|什么意思|指的是|区别", "是什么"),
}

OUTLINE = {
    "评价": {
        "open": "一句话亮态度：【肯定／否定／分情况】，因为【最关键的一个理由】。",
        "parts": [("先说事实", "这件事到底发生了什么，只写能查到的（时间、谁、做了什么），标出处"),
                  ("好在哪", "两三点，每点配一个具体细节或数据"),
                  ("问题在哪", "两三点，同样要有依据，不扣帽子"),
                  ("意味着什么", "对行业、对普通人有什么影响，你的判断")],
        "end": "回到开头的态度，补一句你最想让读者记住的话。",
        "len": (1000, 3000)},
    "方法": {
        "open": "一句话给最管用的办法：【做什么】，【多久能见效】。下面按步骤说。",
        "parts": [("先判断你属于哪种情况", "不同起点做法不同，给两三种情况"),
                  ("第一步：【】", "具体做什么、用什么工具、花多少时间"),
                  ("第二步：【】", "同上；配截图或例子"),
                  ("第三步：【】", "同上"),
                  ("常见的坑", "你自己或别人踩过的，写清楚怎么避开")],
        "end": "把步骤压成三行清单，方便收藏。",
        "len": (1500, 4000)},
    "原因": {
        "open": "一句话给核心原因：根本原因是【】，其次是【】。",
        "parts": [("原因一：【最主要的】", "讲机制，配数据或例子，标出处"),
                  ("原因二：【】", "同上"),
                  ("原因三：【】", "同上"),
                  ("常见的误解", "大家以为是 X，其实不是，为什么")],
        "end": "一句话总结；如果读者能做点什么，给一条建议。",
        "len": (1000, 3000)},
    "清单": {
        "open": "先给结论：按【用途／预算／水平】分，最推荐【1～3 个】。",
        "parts": [("怎么挑", "挑选标准三四条，读者能自己判断"),
                  ("推荐 1：【名称】", "适合谁、好在哪、缺点、你自己用了多久"),
                  ("推荐 2：【名称】", "同上"),
                  ("推荐 3：【名称】", "同上"),
                  ("不推荐的", "哪些踩过雷，为什么")],
        "end": "一张对比表或三行总结；有利益关系的写明「利益相关」。",
        "len": (1500, 5000)},
    "经历": {
        "open": "一句话说结果或最深的感受，把读者拉进来：【我……之后，……】。",
        "parts": [("背景", "你是谁、当时什么情况（隐去能认出别人的信息）"),
                  ("经过", "按时间写两三个最具体的场景，有对话、有细节"),
                  ("转折", "最难或最意外的那一刻"),
                  ("现在怎么看", "这段经历让你明白了什么，对同样处境的人有什么建议")],
        "end": "一句收尾，不用升华太多。",
        "len": (800, 4000)},
    "选择": {
        "open": "先给答案：【选 A／不值得／分情况】。如果你是【某种情况】选 A，【另一种情况】选 B。",
        "parts": [("先看你的条件", "预算、时间、目标，读者对号入座"),
                  ("A 的好处和代价", "具体到钱、时间、风险"),
                  ("B 的好处和代价", "同上"),
                  ("我的选择和结果", "你或身边人的真实情况")],
        "end": "一张对照表：什么情况选哪个。",
        "len": (800, 3000)},
    "概念": {
        "open": "一句大白话定义：【X】就是【……】。打个比方：【……】。",
        "parts": [("准确地说", "正式定义，标出处（教材、标准、论文）"),
                  ("举个例子", "生活里的例子，最好两个"),
                  ("容易混的", "和相近概念的区别，可以用表格"),
                  ("有什么用", "知道这个概念能帮读者做什么")],
        "end": "一句话再说一遍定义。",
        "len": (600, 2500)},
}

NEG = re.compile(r"(?:不要|别|不能|避免|不用|没有|不|严禁|禁止)[^，。！？]{0,3}$")
PLACEHOLDER = re.compile(r"【[^】]*】")

DETOUR = re.compile(r"^(?:谢邀|泻药|利益相关|先(?:占坑|码住)|这个问题(?:问得好|很有意思|很好)|作为一[个名]|说来话长|在回答(?:这个问题)?之前|"
                    r"很多人(?:都)?(?:问|说|觉得)|随着|近年来|当今社会|首先(?:我们)?(?:要|需要)|我们先|先(?:讲|聊|说)(?:个|一个)?(?:故事|背景)|"
                    r"要回答这个问题|这是一个(?:好|复杂)问题)")
CLAIM = re.compile(r"\d+(?:\.\d+)?\s*%|\d+(?:\.\d+)?\s*(?:万|亿)(?:人|元|美元)?|数据显示|统计(?:显示|数据)|调查(?:显示|发现)|研究(?:表明|发现|显示)|实验证明")
VAGUE_SRC = re.compile(r"(?:有|据|相关|国外|最新|一项)?研究(?:表明|发现|显示)|科学家(?:发现|证明)|专家(?:说|指出|表示)|据说|有数据(?:显示|表明)")
SOURCE = re.compile(r"来源|出自|引自|参考(?:文献|资料)?|据[^，。]{2,15}(?:统计|数据|报告|发布|显示)|《[^》]{2,30}》|\[\d+\]|论文|报告|官网|统计局|年鉴|"
                    r"(?:19|20)\d\d\s*年[^，。]{0,12}(?:发布|发表|研究|调查)|[A-Z][a-z]+ et al|doi|DOI|Nature|Science|Lancet|柳叶刀")
FUNNEL = re.compile(r"加(?:我)?(?:微信|vx|VX|V信|威信|wx|WX|薇信|薇)|私信(?:我)?(?:领取|获取|免费|要|发你)|评论区(?:扣|留言|回复)\s*\d|扣\s*1|"
                    r"关注(?:我)?(?:后)?(?:领取|获取|私信)|主页(?:有|见|置顶)|公众号|二维码|免费领(?:取)?|资料包|网盘|进群|拉你进群|"
                    r"vx[:：]|微信[:：号]|QQ[:：群号]|1[3-9]\d{9}")
HARD_AD = re.compile(r"强烈推荐|闭眼入|无限回购|yyds|绝绝子|宝子们?|家人们|性价比之王|天花板|吊打|秒杀|不买后悔|赶紧(?:下单|入手|冲)|速冲|手慢无|全网最低")
DISCLOSE = re.compile(r"利益相关|广告|合作|赞助|自费|自购|无利益|恰饭")
PROMISE = re.compile(r"包治|根治|治愈率|偏方|保证(?:能|有效|上岸|通过)|100%(?:有效|通过|上岸)|稳赚|躺赚|月入[过上]?[万十百]|零风险|必过|包过")
TEMPLATE = re.compile(r"总而言之|综上所述|值得注意的是|不可否认|在当今社会|随着[^，。]{2,12}的(?:不断)?发展|众所周知|毋庸置疑|让我们一起|希望(?:这篇回答|以上内容)?对你有所帮助")
BEG = re.compile(r"点赞|关注|收藏|三连|赞同|一键三连|求赞|喜欢的话")


def count(s):
    return len(re.findall(r"[一-鿿]", s)) + len(re.findall(r"[A-Za-z0-9]+", s))


def guess_type(q):
    for k, (pat, _) in TYPES.items():
        if re.search(pat, q or ""):
            return k
    return "评价" if q and q.endswith("？") else None


def q_words(q):
    q = re.sub(r"如何评价|怎么评价|如何看待|怎么看|为什么|是什么|有哪些|怎么|如何|是否|值得吗|什么|一个|这个|那个|还是|体验|[？?，,。！!\s]", "|", q or "")
    return [w for w in q.split("|") if len(w) >= 2]


def paras(text):
    return [p.strip() for p in re.split(r"\n\s*\n|\n", text.replace("\r", "")) if p.strip()]


def is_heading(p):
    return bool(re.match(r"^(?:#{1,4}\s|\*\*[^*]{2,30}\*\*$|[一二三四五六七八九十]+、|\d+[.、．]\s*\S{2,25}$|[（(]\d+[)）])", p)) or (len(p) <= 20 and not re.search(r"[。，；！？]", p))


def check_answer(text, q=None, kind=None):
    res = []
    flat = re.sub(r"\s+", "", text)
    n = count(text)
    ps = paras(text)
    body = [p for p in ps if not is_heading(p)]
    kind = kind or guess_type(q)
    if PLACEHOLDER.search(text):
        res.append(("✘", f"有没填的【】：{'、'.join(list(dict.fromkeys(PLACEHOLDER.findall(text)))[:4])}"))
    first = body[0] if body else ""
    if first:
        m = DETOUR.search(first)
        words = q_words(q)
        hit = [w for w in words if w[:2] in first[:120]]
        if m:
            res.append(("⚠", f"开头「{first[:16]}…」在绕：知乎读者看两行不见结论就划走，第一段第一句直接回答问题"))
        elif words and not hit and count(first) > 40:
            res.append(("·", "第一段没提到问题里的关键词，看看是不是先给了结论"))
        if count(first) > 220:
            res.append(("·", f"第一段 {count(first)} 字太长：开头两三行给结论，展开放后面"))
    if re.search(r"^(?:谢邀|泻药)", flat):
        res.append(("·", "「谢邀」现在不用写了，直接开始"))
    claims = list(dict.fromkeys(m.group(0) for m in CLAIM.finditer(flat)))
    if len(claims) >= 2 and not SOURCE.search(flat):
        res.append(("⚠", f"有 {len(claims)} 处数据或结论（「{'」「'.join(claims[:4])}」）没写出处：写明哪个机构、哪年、哪份报告或论文，读者和审核都会看"))
    vague = [m.group(0) for m in VAGUE_SRC.finditer(flat)]
    if vague:
        near = [v for v in dict.fromkeys(vague) if not SOURCE.search(flat[flat.find(v):flat.find(v) + 60])]
        if near:
            res.append(("⚠", f"「{'」「'.join(near[:3])}」没说是谁的研究：写出处（作者、期刊或机构、年份），说不出来就别用"))
    f = []
    for m in FUNNEL.finditer(text):
        if NEG.search(text[max(0, m.start() - 6):m.start()]):
            continue
        f.append(m.group(0))
    if f:
        res.append(("⚠", f"导流：「{'」「'.join(list(dict.fromkeys(f))[:4])}」；知乎社区规范对站外导流、留联系方式会限流、折叠甚至封号，删掉"))
    ad = list(dict.fromkeys(m.group(0) for m in HARD_AD.finditer(flat)))
    if ad:
        res.append(("⚠" if len(ad) >= 2 else "·", f"硬广语气：「{'」「'.join(ad[:4])}」；知乎读者反感，换成你用了多久、好在哪、缺点是什么"))
    if (ad or re.search(r"购买链接|下单|优惠券|折扣码|好物推荐|种草", flat)) and not DISCLOSE.search(flat):
        res.append(("·", "有推荐商品但没写「利益相关」：有合作、返佣就在开头写明，没有就写「自费购买，无利益相关」"))
    pr = list(dict.fromkeys(m.group(0) for m in PROMISE.finditer(flat)))
    if pr:
        res.append(("⚠", f"绝对化承诺：「{'」「'.join(pr[:4])}」；医疗、投资、考试类不能打包票"))
    heads = [p for p in ps if is_heading(p)]
    if n > 1500 and len(heads) < 2:
        res.append(("⚠", f"{n} 字没有小标题：长回答按小标题分几块，手机上才看得下去"))
    longp = [i + 1 for i, p in enumerate(ps) if count(p) > 300]
    if longp:
        res.append(("·", f"第 {'、'.join(map(str, longp[:6]))} 段超过 300 字：手机上一屏看不完，拆成三五行一段"))
    if kind and kind in OUTLINE:
        lo, hi = OUTLINE[kind]["len"]
        if n < lo * 0.5:
            res.append(("·", f"{n} 字，{TYPES[kind][1]}类问题一般 {lo}～{hi} 字，太短不容易被推荐；补例子和细节"))
        elif n > hi * 2:
            res.append(("·", f"{n} 字，比这类问题常见的长度长很多；删重复的，或者拆成文章"))
    if kind == "经历" and len(re.findall(r"我", flat)) < 3:
        res.append(("⚠", "经历类问题没写自己的经历：读者想看真事，写你自己的或亲眼看到的"))
    tp = list(dict.fromkeys(m.group(0) for m in TEMPLATE.finditer(flat)))
    if len(tp) >= 2:
        res.append(("·", f"模板腔：「{'」「'.join(tp[:4])}」；像套话也像机器写的，换成你自己的说法"))
    beg = BEG.findall(flat)
    if len(beg) >= 3:
        res.append(("·", f"求赞求关注 {len(beg)} 处：结尾一句就够"))
    order = {"✘": 0, "⚠": 1}
    return sorted(res, key=lambda x: order.get(x[0], 2)), n, kind


def outline_md(q, kind):
    o = OUTLINE[kind]
    lo, hi = o["len"]
    out = [f"# {q}" if q else "# 【问题】", "", f"> 类型：{TYPES[kind][1]}　建议 {lo}～{hi} 字　开头两三行给结论，每块一个小标题", ""]
    out += ["**开头（第一段，两三行）**", "", o["open"], ""]
    for i, (h, tip) in enumerate(o["parts"], 1):
        out += [f"## {i}. {h}", "", f"<!-- {tip} -->", "【正文】", ""]
    out += ["## 最后", "", f"<!-- {o['end']} -->", "【正文】", ""]
    out += ["---", "", "发之前：数据写出处；不留微信、不写「私信领取」；有推荐商品写明利益相关；跑 check 再查一遍。"]
    return "\n".join(out)


SAMPLE_Q = "普通人如何在一年内提高英语口语？"
SAMPLE = """谢邀。

这个问题问得好。随着全球化的不断发展，英语的重要性越来越明显，在当今社会，会说英语就是一项核心竞争力。研究表明，坚持每天练习口语的人 6 个月后流利度能提升 80%，而且 90% 的人都是因为方法不对才学不会。

我自己用的方法强烈推荐给大家，闭眼入，亲测有效，保证能提高。具体的资料包我整理好了，私信我领取，或者加我 vx：abc123，评论区扣 1 我拉你进群。

总而言之，综上所述，学英语贵在坚持。希望对你有所帮助，觉得有用的话点赞、收藏、关注三连支持一下！
"""


def read_doc(a):
    if a.text:
        return a.text.replace("\\n", "\n"), None
    if not a.file:
        raise hk.UserError("给回答文件（txt / md / Word），或者用 --text 直接贴")
    f = hk.need_file(a.file, *TEXT_EXT)
    return hk.read_text(f), f


def pick_type(s):
    if not s:
        return None
    for k, (pat, label) in TYPES.items():
        if s == k or s in label or re.search(pat, s):
            return k
    raise hk.UserError(f"类型写：{'、'.join(TYPES)}")


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "示例知乎回答.md")
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"问题：{SAMPLE_Q}\n已存：{out}\n故意写了开头绕、数据没出处、「研究表明」、硬广、保证有效、加微信和私信领取、模板腔、求三连；")
    print(f'跑 check {out.name} --q "{SAMPLE_Q}" 看看')
    return 0


def cmd_outline(a):
    kind = pick_type(a.type) or guess_type(a.question)
    if not kind:
        raise hk.UserError(f"没认出问题类型，用 --type 指定：{'、'.join(TYPES)}")
    md = outline_md(a.question, kind)
    print(f"问题类型：{TYPES[kind][1]}{'' if a.type else '（猜的，不对就加 --type）'}\n")
    print(md)
    name = re.sub(r'[\\/:*?"<>|\s？?]+', "", a.question or "")[:16] or "知乎回答"
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"提纲_{name}.md")
    out.write_text(md + "\n", encoding="utf-8")
    print(f"\n已存：{out}（【】换成你的内容，<!-- --> 里是这块写什么，写完删掉）")
    return 0


def cmd_check(a):
    text, f = read_doc(a)
    if not text.strip():
        raise hk.UserError("内容是空的")
    text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
    res, n, kind = check_answer(text, a.q, pick_type(a.type))
    print(f"检查：{f.name if f else '贴的回答'}（{n} 字{'，' + TYPES[kind][1] + '类问题' if kind else ''}）\n")
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")
    if not a.q:
        print("\n加 --q 贴上问题，能查开头有没有回答问题、长度合不合适。")
    print("只查常见问题；知乎的推荐和审核规则以平台最新规定为准。")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="zh.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="出一份写得有问题的示例回答")
    c.add_argument("--out")
    c = s.add_parser("outline", help="按问题出回答提纲")
    c.add_argument("question", nargs="?", help="知乎问题原文")
    c.add_argument("--type", help=f"问题类型：{'、'.join(TYPES)}")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查回答")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--q", help="问题原文")
    c.add_argument("--type", help=f"问题类型：{'、'.join(TYPES)}")
    return hk.run(p, {"sample": cmd_sample, "outline": cmd_outline, "check": cmd_check}, argv)


if __name__ == "__main__":
    sys.exit(main())
