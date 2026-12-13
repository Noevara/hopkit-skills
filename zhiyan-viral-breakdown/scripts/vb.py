"""爆款拆解：把对标的口播稿、视频文案、字幕（txt、md、Word、srt）逐句拆成钩子、痛点、转折、干货证据、情绪、行动号召，
按语速或字幕时间算每句几秒、前 3 秒说了什么、多久没有一个「点」（问句、转折、数字），认出开头用的是哪种钩子；
几篇一起拆出对比表；出拆解表 Excel 和仿写骨架（只留结构，内容换成自己的）；检查自己写的稿子：开头铺垫太长、没钩子、
没转折、没有具体数字例子、没有行动号召、诱导互动、极限词、站外导流、太长，用 --ref 和对标稿比，太像就提醒是洗稿。不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

TEXT_EXT = (".md", ".txt", ".docx", ".srt")
SPEED = 4.0  # 口播每秒字数（一分钟 240 字左右）

# 钩子类型：(名称, 正则, 仿写模板, 说明)
HOOKS = [
    ("提问", r"[？?]|吗$|呢$|为什么|怎么|是不是|有没有|凭什么", "你是不是也【一个常见的困扰】？",
     "一句问到观众身上，让人想知道答案"),
    ("数字清单", r"\d+\s*(?:个|条|招|种|步|件|点|天|分钟|秒)|[一二三四五六七八九十两]\s*(?:个|条|招|种|步|件|点)", "【几】个【方法／坑／习惯】，【第几】个最多人不知道",
     "先说有几条，观众知道要看多久、有盼头"),
    ("反常识", r"其实|没想到|居然|竟然|千万别|千万不要|别再|不要再|大部分人|很多人都|\d+%的人|90%|你以为|根本不是|错了", "很多人以为【常见做法】，其实【相反的结论】",
     "说一个和常识相反的结论，制造「我是不是做错了」的感觉"),
    ("结果先行", r"(?:我|她|他)(?:用了|花了|坚持了|只用)|从.{1,8}到|(?:瘦|涨|赚|省|攒)了|做到了|拿到了|上岸", "我【用了多久】，从【之前】到【之后】，就靠这【一件事】",
     "先亮结果，再讲怎么做到"),
    ("痛点", r"你是不是|是不是也|总是|老是|明明|每次都|焦虑|崩溃|头疼|烦|累|熬夜|月光|没钱|太难", "【某类人】最怕的就是【具体场景】",
     "直接说出观众的难处，让人觉得「说的就是我」"),
    ("悬念", r"看到最后|最后一个|结局|后来|你猜|竟然发生|万万没想到|直到", "【一个反常的场景】，直到【某个时刻】我才明白",
     "先给一个没说完的故事，让人想看下去"),
    ("身份点名", r"^(?:\S{0,6})(?:的|宝妈|上班族|打工人|学生党|大学生|新手|小白|老板|女生|男生|家长)(?:们)?(?:注意|看过来|一定要|必看|听好)", "【某类人】注意：【一个和他们有关的提醒】",
     "点名目标人群，相关的人会停下来"),
]
ROLES = [
    ("行动号召", r"关注|点赞|收藏|评论|转发|私信|下单|点击|链接|左下角|小黄车|橱窗|直播间|试试|记得|赶紧|快去|码住|分享给"),
    ("转折", r"^(?:但是|但|可是|然而|其实|后来|直到|没想到|结果|反而|不过|偏偏|谁知道|可惜)|，(?:但是|可是|结果|没想到|反而)"),
    ("干货证据", r"^(?:第[一二三四五六七八九十\d]|首先|其次|然后|最后|再就是|另外|一是|二是|三是)|^\d+[.、．]|数据|研究|比如|举个例子|例如|我试了|亲测|实测|\d+%|\d+\s*(?:元|块|万|天|个月|年|斤|公斤|分)"),
    ("痛点", r"你是不是|是不是也|总是|老是|明明|每次都|焦虑|崩溃|头疼|烦|难受|担心|怕|不敢|没时间|没钱|搞不定"),
    ("情绪", r"太[^多少]|真的|绝了|哭|笑死|气死|心疼|感动|震惊|离谱|好家伙|天哪|我的天|！{1,}"),
]
PAD = re.compile(r"^(?:大家好|哈喽|hello|嗨|各位|我是|今天(?:给大家|来|跟大家|和大家)|这期|本期|欢迎来到|话不多说)", re.I)
INDUCE = re.compile(r"评论区扣\s*\d|扣\s*1|点赞(?:过|破)\S{0,3}(?:就|更新)|不(?:点赞|转发)就|转发(?:给|到)\S{0,4}(?:群|好友)(?:就|才)|关注(?:后|了)?(?:私信|领取|送)")
EXTREME = re.compile(r"最好的(?:产品|品牌|效果|方法)|效果最好|(?:全国|全网|行业|销量|排名)第一|第一品牌|唯一|顶级|最强|全网最|史上最|100%|绝对|永久|万能|根治|稳赚|包过|零风险")
FUNNEL = re.compile(r"(?:加|\+)(?:我)?(?:微信|vx|VX|v信|威信|wx)|vx[:：]|微信号|qq群|QQ群|私信我领|主页(?:有|加)|二维码")
NEG = re.compile(r"(?:不|别|没|不是|并不|绝不)$")
NUM = re.compile(r"\d+(?:\.\d+)?%?|[一二三四五六七八九十百千万两]+(?:个|条|招|种|步|天|年|月|岁|元|块|斤|次|秒|分钟|小时)")


def count(s):
    return len(re.findall(r"[一-鿿]", s)) + len(re.findall(r"[A-Za-z]+|\d+(?:\.\d+)?", s))


def parse_srt(text):
    """srt 字幕 → [(开始秒, 结束秒, 文字)]"""
    out = []
    for blk in re.split(r"\n\s*\n", text.replace("\r", "").strip()):
        m = re.search(r"(\d+):(\d+):(\d+)[,.](\d+)\s*-->\s*(\d+):(\d+):(\d+)[,.](\d+)", blk)
        if not m:
            continue
        g = [int(x) for x in m.groups()]
        st = g[0] * 3600 + g[1] * 60 + g[2] + g[3] / 1000
        en = g[4] * 3600 + g[5] * 60 + g[6] + g[7] / 1000
        body = " ".join(l.strip() for l in blk[m.end():].split("\n") if l.strip())
        if count(body):
            out.append((st, en, body))
    return out


def split_sents(text):
    text = re.sub(r"^#+\s*.*$", "", text, flags=re.M)
    text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
    parts = re.split(r"(?<=[。！？!?；;…])|\n", text)
    out = []
    for p in parts:
        p = p.strip().strip("-*>").strip()
        if not count(p):
            continue
        # 一句太长（字幕常不加标点）按逗号再拆
        if count(p) > 40:
            sub = re.split(r"(?<=[，,])", p)
            buf = ""
            for s in sub:
                if count(buf) + count(s) > 30 and count(buf):
                    out.append(buf)
                    buf = s
                else:
                    buf += s
            if count(buf):
                out.append(buf)
        else:
            out.append(p)
    return out


def load(text, is_srt, speed):
    """→ [(开始秒, 结束秒, 句子)]"""
    if is_srt:
        rows = parse_srt(text)
        if rows:
            return rows, True
    rows, t = [], 0.0
    for s in split_sents(text):
        d = max(0.8, count(s) / speed)
        rows.append((t, t + d, s))
        t += d
    return rows, False


def hook_type(first):
    hits = []
    for name, pat, _, _ in HOOKS:
        if re.search(pat, first):
            hits.append(name)
    return hits


def role_of(i, n, s, t0):
    if i == 0 and PAD.search(s):
        return "铺垫"
    if i == 0 or (t0 < 3 and i <= 1 and not PAD.search(s)):
        return "钩子"
    for name, pat in ROLES:
        for m in re.finditer(pat, s):
            if name in ("痛点", "情绪") or not NEG.search(s[max(0, m.start() - 2):m.start()]):
                if name == "行动号召" and i < n * 0.6 and not re.search(r"关注|点赞|收藏|评论|下单|链接|小黄车", s):
                    break
                return name
    if PAD.search(s):
        return "铺垫"
    return "叙述"


def fmt_t(x):
    return f"{int(x // 60)}:{x % 60:04.1f}"


def analyze(text, is_srt=False, speed=SPEED):
    rows, real = load(text, is_srt, speed)
    if not rows:
        raise hk.UserError("没读到文字")
    n = len(rows)
    items = []
    for i, (st, en, s) in enumerate(rows):
        items.append(dict(i=i + 1, st=st, en=en, sec=en - st, s=s, n=count(s), role=role_of(i, n, s, st),
                          q=bool(re.search(r"[？?]|吗[。！]?$|呢[。！]?$", s)), num=bool(NUM.search(s)), you=s.count("你")))
    total = rows[-1][1]
    first3 = "".join(it["s"] for it in items if it["st"] < 3)
    head = items[0]["s"]
    hooks = [] if PAD.search(head) else hook_type(first3 or head)
    # 「点」：问句、转折、数字、情绪、干货；找最长一段没有点的
    marks = [it["st"] for it in items if it["q"] or it["num"] or it["role"] in ("转折", "干货证据", "情绪", "钩子", "行动号召")] + [total]
    gaps, last = [], 0.0
    for m in sorted(marks):
        gaps.append((m - last, last, m))
        last = m
    flat_gap = max(gaps) if gaps else (0, 0, 0)
    cta = [it for it in items if it["role"] == "行动号召"]
    roles = {}
    for it in items:
        roles[it["role"]] = roles.get(it["role"], 0) + 1
    stat = dict(chars=sum(it["n"] for it in items), total=total, real=real, sents=n,
                avg=sum(it["n"] for it in items) / n, longest=max(items, key=lambda x: x["n"]),
                q=sum(it["q"] for it in items), num=sum(it["num"] for it in items), you=sum(it["you"] for it in items),
                turn=roles.get("转折", 0), proof=roles.get("干货证据", 0), first3=first3 or head, hooks=hooks,
                cta=[it["s"] for it in cta], flat=flat_gap, roles=roles, pad=bool(PAD.search(head)))
    return items, stat


# ---------- 仿写骨架 ----------

TPL = {
    "铺垫": "（原稿这里在铺垫；自己的稿子可以删掉，直接进正题）",
    "痛点": "【你的观众遇到的具体场景】，【结果有多糟、多烦】",
    "转折": "其实／但是【你发现的关键／和大家想的不一样的地方】",
    "干货证据": "第【几】，【做法】：【具体怎么做，带一个数字或例子】",
    "情绪": "【你当时的真实感受，一句话】",
    "叙述": "【发生了什么，一两句，用你自己的经历】",
    "行动号召": "【想让观众做的一件事：收藏起来／关注看下一期／评论说说你的情况】",
}


def segments(items):
    segs = []
    for it in items:
        if segs and segs[-1]["role"] == it["role"] and it["role"] != "干货证据":
            segs[-1]["items"].append(it)
        else:
            segs.append(dict(role=it["role"], items=[it]))
    return segs


def skeleton_md(name, items, stat):
    hk_name = stat["hooks"][0] if stat["hooks"] else "痛点"
    hk_tpl = next(h for h in HOOKS if h[0] == hk_name)
    out = [f"# 仿写骨架：{name}", "",
           f"> 原稿 {stat['chars']} 字、约 {stat['total']:.0f} 秒、{stat['sents']} 句；开头钩子：{('、'.join(stat['hooks']) or '没认出来')}。",
           "> 只学结构和节奏：【】里换成你自己的经历、数据和例子，不照搬原句。写完跑 check 你的稿子 --ref 对标稿 查一下像不像。", ""]
    k = 0
    if items[0]["role"] != "钩子":
        k += 1
        out += [f"## {k}. 钩子（原稿没有，建议加在最前面，15 字以内）", "", f"<!-- {hk_tpl[3]} -->", hk_tpl[2], ""]
    for g in segments(items):
        k += 1
        its = g["items"]
        sec = sum(x["sec"] for x in its)
        chars = sum(x["n"] for x in its)
        out.append(f"## {k}. {g['role']}（{fmt_t(its[0]['st'])} 起，原稿 {sec:.0f} 秒、{chars} 字）")
        out.append("")
        if g["role"] == "钩子":
            out.append(f"<!-- {hk_tpl[3]} -->")
            out.append(hk_tpl[2])
        else:
            for _ in range(min(len(its), 3) if g["role"] in ("干货证据", "叙述") else 1):
                out.append(TPL.get(g["role"], "【这一段写什么】"))
        out.append("")
    out += ["---", "", "节奏参考：原稿平均每句 %.0f 字；%d 个问句、%d 处数字、%d 处转折。" % (stat["avg"], stat["q"], stat["num"], stat["turn"])]
    return "\n".join(out)


# ---------- 检查 ----------

PLAT = {"抖音": (15, 90), "视频号": (15, 90), "快手": (15, 60), "小红书": (30, 180), "B站": (60, 900)}


def ngrams(s, k=8):
    s = re.sub(r"[^一-鿿A-Za-z0-9]", "", s)
    return {s[i:i + k] for i in range(len(s) - k + 1)}


def common_runs(a, b, k=10):
    a2 = re.sub(r"[^一-鿿A-Za-z0-9]", "", a)
    b2 = re.sub(r"[^一-鿿A-Za-z0-9]", "", b)
    runs, i = [], 0
    while i <= len(a2) - k:
        if a2[i:i + k] in b2:
            j = i + k
            while j < len(a2) and a2[i:j + 1] in b2:
                j += 1
            runs.append(a2[i:j])
            i = j
        else:
            i += 1
    return runs


def check_draft(text, items, stat, platform=None, ref=None):
    res = []
    flat = re.sub(r"\s+", "", text)
    ph = re.findall(r"【[^】]+】", text)
    if ph:
        res.append(("✘", f"还有 {len(ph)} 处没填的【】：{'、'.join(list(dict.fromkeys(ph))[:3])}"))
    if stat["pad"]:
        res.append(("⚠", f"开头在铺垫：「{items[0]['s'][:16]}」；前 3 秒观众决定划不划走，第一句直接说结论、问题或结果"))
    if not stat["hooks"]:
        res.append(("⚠", f"前 3 秒「{stat['first3'][:20]}」没认出钩子：试试提问、先亮结果、反常识、点名人群（跑 hooks 看写法）"))
    if items[0]["n"] > 22:
        res.append(("·", f"第一句 {items[0]['n']} 字，念完要 {items[0]['sec']:.0f} 秒，钩子最好 15 字以内"))
    if stat["sents"] >= 6 and stat["turn"] == 0:
        res.append(("·", "全篇没有转折（但是、其实、没想到、结果）：一路平铺，中间容易划走；加一处和预期不一样的地方"))
    if stat["num"] == 0 and stat["proof"] == 0:
        res.append(("⚠", "没有一个具体数字或例子：观众记不住空道理，加「多少钱、多少天、哪一步」"))
    if not stat["cta"]:
        res.append(("·", "结尾没有让观众做什么：可以说一句收藏、关注下一期或评论说说你的情况（别诱导）"))
    gap, a, b = stat["flat"]
    if gap > 15 and stat["total"] > 30:
        res.append(("⚠", f"{fmt_t(a)}～{fmt_t(b)} 共 {gap:.0f} 秒没有问句、转折、数字或干货，这里最容易被划走；插一个问题或一个数字"))
    for name, pat, msg in (("诱导互动", INDUCE, "「评论区扣 1」「点赞过万更新」这类各平台都算诱导互动，会限流"),
                           ("极限词", EXTREME, "广告法禁用，带货视频会被判违规；换成具体的事实"),
                           ("站外导流", FUNNEL, "留微信、引到站外会限流甚至封号，删掉")):
        hits = []
        for m in pat.finditer(flat):
            if name == "极限词" and NEG.search(flat[max(0, m.start() - 2):m.start()]):
                continue
            hits.append(m.group(0))
        hits = list(dict.fromkeys(hits))
        if hits:
            res.append(("⚠", f"{name}：「{'」「'.join(hits[:4])}」；{msg}"))
    longs = [it for it in items if it["n"] > 30]
    if longs:
        res.append(("·", f"{len(longs)} 句超过 30 字，口播一口气念不完：「{longs[0]['s'][:20]}…」拆成两句"))
    if platform in PLAT:
        lo, hi = PLAT[platform]
        if stat["total"] > hi:
            res.append(("·", f"约 {stat['total']:.0f} 秒，{platform}这类口播一般 {lo}～{hi} 秒；删掉重复的解释，或拆成上下两期"))
        elif stat["total"] < lo:
            res.append(("·", f"约 {stat['total']:.0f} 秒，偏短，内容可能没讲完"))
    if ref:
        A, B = ngrams(text), ngrams(ref)
        ratio = len(A & B) / max(1, len(A))
        runs = sorted(common_runs(text, ref), key=len, reverse=True)
        if ratio > 0.25 or len(runs) >= 3:
            res.append(("⚠", f"和对标稿太像：{ratio:.0%} 的八字片段一样，{len(runs)} 处连续 10 字以上相同（如「{runs[0][:20] if runs else ''}」）；"
                             "平台会按搬运洗稿处理，只学结构，内容换成自己的"))
        elif runs:
            res.append(("·", f"有 {len(runs)} 处和对标稿连续 10 字以上相同：「{runs[0][:20]}」，换成自己的说法"))
    order = {"✘": 0, "⚠": 1}
    return sorted(res, key=lambda x: order.get(x[0], 2))


# ---------- Excel ----------

ROLE_HOW = [
    ("行动号召", "关注、点赞、收藏、评论、私信、下单、链接、小黄车、试试、码住、分享给……（靠后的句子）"),
    ("转折", "句首是但是、可是、其实、后来、直到、没想到、结果、反而、不过，或句中「，但是／结果／没想到」"),
    ("干货证据", "句首是第一、首先、其次、然后、最后、1. 2.，或含数据、研究、比如、举个例子、亲测、百分比、多少钱多少天"),
    ("痛点", "你是不是、是不是也、总是、老是、明明、每次都、焦虑、崩溃、头疼、担心、不敢、没时间、没钱"),
    ("情绪", "太……、真的、绝了、笑死、气死、心疼、感动、震惊、离谱、我的天、感叹号"),
]
FILL = {"钩子": "FCE4D6", "痛点": "FBE3E3", "转折": "E2EFDA", "干货证据": "DDEBF7", "情绪": "FFF2CC", "行动号召": "EAD1F5", "铺垫": "EDEDED"}


def write_xlsx(out, docs):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    wb = Workbook()
    thin = Side(style="thin", color="C8D3CC")

    def style(ws, widths, freeze="A2"):
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[ws.cell(1, i).column_letter].width = w
        for row in ws.iter_rows(min_row=1):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="center")
                c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="2E6B4F")
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.freeze_panes = freeze
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_title_rows = "1:1"

    first = True
    for name, items, stat in docs:
        ws = wb.active if first else wb.create_sheet()
        first = False
        ws.title = ("拆解_" + re.sub(r"[\\/*?:\[\]]", "", name))[:28]
        ws.append(["序号", "时间", "秒", "句子", "字数", "作用", "手法"])
        for it in items:
            tags = [t for t, ok in (("问句", it["q"]), ("数字", it["num"]), (f"「你」×{it['you']}", it["you"]),
                                    ("诱导互动", INDUCE.search(it["s"])), ("极限词", EXTREME.search(it["s"])),
                                    ("站外导流", FUNNEL.search(it["s"]))) if ok]
            ws.append([it["i"], fmt_t(it["st"]), round(it["sec"], 1), it["s"], it["n"], it["role"], "、".join(tags)])
        for row in ws.iter_rows(min_row=2):
            f = FILL.get(row[5].value)
            if f:
                row[5].fill = PatternFill("solid", fgColor=f)
        style(ws, [6, 8, 6, 56, 6, 10, 16], "D2")
    ws = wb.create_sheet("统计对比")
    keys = [("时长（秒）", lambda s: f"{s['total']:.0f}" if s["real"] else f"约 {s['total']:.0f}"), ("字数", lambda s: s["chars"]),
            ("句数", lambda s: s["sents"]), ("平均每句字数", lambda s: round(s["avg"], 1)),
            ("开头钩子", lambda s: "、".join(s["hooks"]) or "没认出"), ("前 3 秒", lambda s: s["first3"][:40]),
            ("问句", lambda s: s["q"]), ("带数字的句子", lambda s: s["num"]), ("转折", lambda s: s["turn"]),
            ("干货证据", lambda s: s["proof"]), ("「你」出现", lambda s: s["you"]),
            ("最长平淡段", lambda s: f"{s['flat'][0]:.0f} 秒（{fmt_t(s['flat'][1])}～{fmt_t(s['flat'][2])}）"),
            ("行动号召", lambda s: "；".join(s["cta"])[:60] or "没有"),
            ("开头铺垫", lambda s: "有" if s["pad"] else "没有")]
    ws.append(["项目"] + [n for n, _, _ in docs])
    for k, f in keys:
        ws.append([k] + [f(s) for _, _, s in docs])
    style(ws, [16] + [36] * len(docs), "B2")
    ws = wb.create_sheet("说明")
    ws.append(["作用", "怎么认的"])
    ws.append(["钩子", "第一句，或前 3 秒内的句子"])
    for k, how in ROLE_HOW:
        ws.append([k, how])
    ws.append(["铺垫", "大家好、我是、今天给大家……"])
    ws.append(["叙述", "其余的句子"])
    ws.append(["时间", "srt 字幕按字幕时间；其余按每秒 %.0f 字估（--speed 改）" % SPEED])
    style(ws, [12, 90])
    wb.save(str(out))


# ---------- 命令 ----------

SAMPLE_REF = """你是不是也每个月工资一到手，没几天就花光了？
其实不是你赚得少，是钱没分清楚。
我用了一年，从月光到存下 3 万块，就靠一个三个账户的办法。
第一个账户，工资到账当天先转走 20%，这笔钱只存不取。
第二个账户，放房租、水电、通勤这些固定开销，我每个月大概 2800。
第三个账户，剩下的才是能花的钱，花完就停。
刚开始我也觉得麻烦，第二个月就想放弃了。
但是坚持到第三个月，我发现自己根本不会再去想要不要买那件衣服。
因为能花多少，账户里写得清清楚楚。
如果你也想试试，先从下个月工资开始，转走 10% 就行。
觉得有用就收藏起来，下期讲怎么用这笔钱做第一笔理财。
"""

SAMPLE_MINE = """大家好，我是小林，今天来给大家分享一下我是怎么存钱的，话不多说我们直接开始吧。
我觉得存钱这件事情其实对于我们普通上班族来说是非常非常重要的一件事情，大家一定要重视起来。
我以前也是每个月都花光，后来我开始记账，慢慢就好了一些。
记账的时候要认真，每一笔都要记下来，这样才能知道钱花到哪里去了。
然后就是要克制自己的消费欲望，不要看到什么就买什么。
这个方法是全网最有效的存钱方法，绝对让你存下钱。
想要我的记账模板的，评论区扣 1，我私信发给你。
"""


def read_in(path):
    f = hk.need_file(path, *TEXT_EXT)
    return hk.read_text(f), f


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:20] or "文案"


def cmd_sample(a):
    d = Path(a.out).expanduser() if a.out else Path.cwd()
    f1 = hk.new_path(d / "示例对标文案.txt")
    f1.write_text(SAMPLE_REF, encoding="utf-8")
    f2 = hk.new_path(d / "示例我的稿子.txt")
    f2.write_text(SAMPLE_MINE, encoding="utf-8")
    print(f"已存：{f1}（一篇结构完整的口播稿，拿来拆）\n已存：{f2}（故意写了开头铺垫、没数字、极限词、诱导互动）")
    print(f"跑 split {f1.name} 拆一下；跑 check {f2.name} --ref {f1.name} 看看自己的稿子")
    return 0


def cmd_hooks(a):
    for name, _, tpl, why in HOOKS:
        print(f"【{name}】{why}\n  模板：{tpl}")
    print("\n开头别用：大家好、我是谁、今天给大家分享——观众在前 3 秒就决定划不划走。")
    return 0


def summary(name, items, stat):
    s = stat
    print(f"【{name}】{s['chars']} 字，{'字幕时长' if s['real'] else '按语速估'} {s['total']:.0f} 秒，{s['sents']} 句，平均每句 {s['avg']:.0f} 字")
    print(f"  前 3 秒：「{s['first3'][:30]}」 钩子：{'、'.join(s['hooks']) or '没认出来'}")
    print(f"  问句 {s['q']}、带数字 {s['num']}、转折 {s['turn']}、干货证据 {s['proof']}、「你」{s['you']} 次")
    g = s["flat"]
    print(f"  最长平淡段：{g[0]:.0f} 秒（{fmt_t(g[1])}～{fmt_t(g[2])}）　行动号召：{'；'.join(x[:20] for x in s['cta']) or '没有'}")
    order = []
    for seg in segments(items):
        order.append(seg["role"] + (f"×{len(seg['items'])}" if len(seg["items"]) > 1 else ""))
    print("  结构：" + " → ".join(order))


def cmd_split(a):
    docs = []
    for p in a.files:
        text, f = read_in(p)
        items, stat = analyze(text, f.suffix.lower() == ".srt", a.speed)
        docs.append((f.stem, items, stat))
        summary(f.stem, items, stat)
        print()
    name = docs[0][0] if len(docs) == 1 else f"{docs[0][0]}等{len(docs)}篇"
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"拆解_{safe(name)}.xlsx")
    write_xlsx(out, docs)
    print(f"已存：{out}（每篇一页逐句拆解，「统计对比」页把几篇并排）")
    if not a.no_md:
        for n, items, stat in docs:
            md = hk.new_path(Path.cwd() / f"仿写骨架_{safe(n)}.md")
            md.write_text(skeleton_md(n, items, stat) + "\n", encoding="utf-8")
            print(f"已存：{md}（只留结构，【】里换成你自己的内容）")
    return 0


def cmd_check(a):
    if a.text:
        text, f = a.text.replace("\\n", "\n"), None
    elif a.file:
        text, f = read_in(a.file)
    else:
        raise hk.UserError("给稿子文件（txt、md、Word、srt），或者用 --text 直接贴")
    items, stat = analyze(text, bool(f and f.suffix.lower() == ".srt"), a.speed)
    ref = read_in(a.ref)[0] if a.ref else None
    res = check_draft(text, items, stat, a.platform, ref)
    summary(f.stem if f else "贴的稿子", items, stat)
    print()
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")
    if not a.ref:
        print("\n仿写的稿子加 --ref 对标稿.txt，查有没有照搬原句。")
    return 0


def doctor():
    import openpyxl
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="vb.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="出一篇对标文案和一篇有问题的稿子")
    c.add_argument("--out", help="存到哪个文件夹")
    s.add_parser("hooks", help="开头钩子的几种写法")
    c = s.add_parser("split", help="拆解对标文案，出拆解表 Excel 和仿写骨架")
    c.add_argument("files", nargs="+", help="txt、md、Word、srt，可以给几篇")
    c.add_argument("--speed", type=float, default=SPEED, help="每秒念几个字，默认 4")
    c.add_argument("--no-md", action="store_true", help="不出仿写骨架")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查自己写的稿子")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--ref", help="对标稿，查是不是太像")
    c.add_argument("--platform", choices=list(PLAT), help="发在哪个平台，查时长")
    c.add_argument("--speed", type=float, default=SPEED)
    return hk.run(p, {"sample": cmd_sample, "hooks": cmd_hooks, "split": cmd_split, "check": cmd_check}, argv)


if __name__ == "__main__":
    sys.exit(main())
