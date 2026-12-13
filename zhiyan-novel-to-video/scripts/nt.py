"""小说推文·电影解说：把小说章节或电影剧情（txt、md、Word）拆成解说稿骨架（开头钩子、交代人物、几个冲突、反转、高潮、结尾悬念或观点），
按语速估时长；检查解说稿：前 3 秒、开头铺垫、书面语、长句、平淡段太长、结尾剧透光、念不出来的符号、站外导流、审核敏感词、时长；
出分镜表 Excel（镜号、时间、画面、解说词、字幕）、字幕 srt，和给配音用的纯文本。不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

TEXT_EXT = (".md", ".txt", ".docx")
SPEED = 4.5  # 解说比聊天快，每秒 4.5 字左右
SUB_MAX = 16  # 一行字幕最多几个字

KINDS = {
    "小说": dict(
        name="小说推文", who="第一人称「我」讲，或者「她／他」讲主角",
        flow=[("开头钩子", 3, "直接甩最狠的一幕或一句台词，别交代背景"),
              ("交代人物", 12, "主角是谁、处境多惨、想要什么，一两句说完"),
              ("冲突", 0, "一件事一段：谁欺负了谁、主角怎么反击，每段结尾留个钩子"),
              ("反转", 15, "真相、身份、打脸，最爽的地方放慢讲"),
              ("结尾悬念", 8, "停在最想知道结果的地方，别把结局讲完")],
        end="小说推文停在最关键的地方，让人想去看原书；不要把结局讲完"),
    "电影": dict(
        name="电影解说", who="第三人称，「这个男人」「女孩」或角色名",
        flow=[("开头钩子", 3, "最震撼的画面或一个问题，比如「如果……你会怎么做？」"),
              ("交代人物", 15, "主角是谁、在什么地方、遇到什么事"),
              ("冲突", 0, "按剧情推进，一个转折一段，删掉支线"),
              ("反转", 15, "关键反转或真相，前面埋的伏笔点出来"),
              ("结局和观点", 15, "结局讲清楚，再说一句自己的看法，不要只复述")],
        end="电影解说讲完结局，最后加一句自己的观点或提问"),
    "短剧": dict(
        name="短剧解说", who="第三人称，节奏比电影更快",
        flow=[("开头钩子", 3, "最爽的打脸一幕"),
              ("交代人物", 8, "主角被谁看不起、真实身份是什么（先不说破）"),
              ("冲突", 0, "一集一个冲突，十几秒一段"),
              ("反转", 10, "身份揭晓、打脸"),
              ("结尾悬念", 6, "停在下一次冲突开始的地方")],
        end="短剧解说每段都要有打脸或反转，结尾停在下一次冲突"),
}
KIND_ALIAS = {"小说推文": "小说", "推文": "小说", "网文": "小说", "电影解说": "电影", "影视": "电影", "电视剧": "电影", "剧": "电影", "动画": "电影", "动漫": "电影", "纪录片": "电影",
              "短剧解说": "短剧", "微短剧": "短剧"}

WRITTEN = [("综上所述", "说白了"), ("值得注意的是", "关键是"), ("与此同时", "这时候"), ("由此可见", "所以"), ("然而", "可是"),
           ("因此", "所以"), ("此外", "而且"), ("尚未", "还没"), ("无法", "没法"), ("进行了?", "直接用动词"), ("予以", "给"),
           ("亦", "也"), ("均", "都"), ("遂", "就"), ("其(?=后|间|时)", "他／她"), ("之后", None)]
WRITTEN_RE = [(re.compile(w), w.split("(")[0].rstrip("?了"), s) for w, s in WRITTEN if s]
TWIST = re.compile(r"竟然|居然|没想到|原来|谁知|谁料|不料|万万|真相|其实|反转|才发现|才知道|却|结果|突然|就在这时|下一秒|殊不知")
HOOK = re.compile(r"[？?！!]|\d|竟然|居然|没想到|死|血|离婚|背叛|跪|打脸|最|第一次|当场|万|亿|真相|秘密|重生|穿越|如果|退婚|高攀|后悔|翻身|逆袭|打脸|跪")
PAD = re.compile(r"^(?:大家好|哈喽|嗨|hello|今天(?:给|跟|和|带)?大家|今天我们|这期|本期|欢迎|我是)", re.I)
FUNNEL = re.compile(r"加(?:我)?(?:微信|vx|VX|威信|薇)|私信我?要|私我|进群|扫码|看我主页|关注(?:我)?领|评论区(?:留|扣)(?:1|一)")
SENSITIVE = re.compile(r"自杀|跳楼|割腕|上吊|吸毒|贩毒|赌博|血腥|碎尸|肢解|强奸|裸|色情|杀人(?:方法|手法)")
SPOIL = re.compile(r"(?:最后|最终|结局|大结局|最后的最后|终于)[^。！？]{0,20}(?:死|在一起|结婚|报仇|真相|揭晓|原来|身份|赢|输)")
SYMBOL = re.compile(r"https?://\S+|www\.\S+|\|[^|\n]*\||→|←|=>|\*\*|#{1,6}\s|[★☆●◆■▲]")
VISUAL = re.compile(r"^\s*(?:[>*\-]\s*)?[\[【（(]?\s*(?:画面|镜头|素材)\s*[：:]\s*(.*?)\s*[\]】）)]?\s*$")
NAME_RX = re.compile(r"(?:叫|名叫|名字是|名为)([一-龥]{2,3})(?=[，。,、的\s])|([一-龥]{2,3})(?=(?:冷笑|冷冷|笑着|看着|说|道|皱眉|一愣|愣住|咬牙|红了眼))")
NOT_NAME = set("我们 你们 他们 她们 这时 突然 然后 所以 但是 可是 只是 一边 那人 男人 女人 老人 孩子 少年 少女 对方 众人 大家 自己 心里 继续 终于 转身 低头 抬头 轻轻 冷冷 笑着 看着".split())


def out_file(o, default):
    """--out：没写用默认名；写的是文件夹就放进去；没写后缀补上默认的后缀；文件夹不在就建；已有的文件不覆盖"""
    default = Path(default)
    if not o:
        return hk.new_path(default)
    p = Path(o).expanduser()
    if p.is_dir() or str(o).endswith(("/", "\\")):
        p = p / default.name
    elif not p.suffix:
        p = p.with_name(p.name + default.suffix)
    p.parent.mkdir(parents=True, exist_ok=True)
    return hk.new_path(p)


def count(s):
    return len(re.findall(r"[一-鿿]", s)) + len(re.findall(r"[A-Za-z]+|\d+(?:\.\d+)?", s))


def fmt_t(x):
    return f"{int(x // 60)}:{int(x % 60):02d}"


def fmt_srt(x):
    ms = int(round(x * 1000))
    return f"{ms // 3600000:02d}:{ms // 60000 % 60:02d}:{ms // 1000 % 60:02d},{ms % 1000:03d}"


def sents(p):
    return [s.strip() for s in re.split(r"(?<=[。！？!?…])(?![”」』\"])", p) if count(s) >= 2]


def get_kind(k):
    k = (k or "小说").strip()
    k = KIND_ALIAS.get(k, k)
    if k not in KINDS:
        raise hk.UserError(f"--kind 写 小说、电影、短剧 其中一个（写的是「{k}」）")
    return k


# ---------- 读原文 ----------

def paragraphs(text):
    text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
    title, ps = None, []
    for raw in text.split("\n"):
        l = raw.strip()
        if not l:
            continue
        m = re.match(r"^(#{1,6})\s+(.+)$", l)
        if m:
            if title is None and not ps:
                title = re.sub(r"^第[一二三四五六七八九十百\d]+[章节回集]\s*", "", m.group(2).strip()) or m.group(2).strip()
            continue
        if re.match(r"^第[一二三四五六七八九十百\d]+[章节回集]", l) and count(l) <= 20:
            continue
        if re.match(r"^[|>]|^-{3,}$", l) or count(l) < 4:
            continue
        ps.append(l)
    return title, ps


SURNAMES = set("王李张刘陈杨黄赵吴周徐孙马朱胡郭何高林罗郑梁谢宋唐许韩冯邓曹彭曾肖田董袁潘于蒋蔡余杜叶程苏魏吕丁任沈姚卢姜崔钟谭陆汪范金石廖贾夏韦付方白邹孟熊秦邱江尹薛闫段雷侯龙史陶黎贺顾毛郝龚邵万钱严覃武戴莫孔向汤温霍陈楚萧慕容上官欧阳司徒南宫")


def names_in(text):
    """人名：「叫某某」「某某冷笑」这类说法，加上常见姓开头、出现三次以上的两三个字"""
    freq, first = {}, {}
    for m in NAME_RX.finditer(text):
        n = m.group(1) or m.group(2)
        if n:
            freq[n] = freq.get(n, 0) + 2
    for i, ch in enumerate(text):
        if ch in SURNAMES:
            for L in (2, 3):
                w = text[i:i + L]
                if len(w) == L and re.fullmatch(r"[一-龥]+", w):
                    freq[w] = freq.get(w, 0) + 1
                    first.setdefault(w, i)
    bad = re.compile(r"[的了着是在不也都就又说道笑看把被和与跟对向从到给家氏府总姐哥爷老先小们一个人里上下中前后时]")
    cand = {}
    for w, n in freq.items():
        if n < 3 or w in NOT_NAME or bad.search(w[1:]):
            continue
        if len(w) == 3 and freq.get(w[:2], 0) > n:
            continue
        cand[w] = n
    for w in list(cand):  # 「林晚」「林晚被」都在时留短的
        if len(w) == 3 and w[:2] in cand and cand[w[:2]] >= cand[w]:
            del cand[w]
    ns = sorted(cand, key=lambda k: (-cand[k], first.get(k, text.find(k))))
    out = []
    for n in ns:
        if not any(o in n or n in o for o in out):
            out.append(n)
    return out[:5]


def score(s):
    return len(TWIST.findall(s)) * 2 + len(HOOK.findall(s)) + (1 if re.search(r"[“「\"]", s) else 0)


def short(s, n=36):
    s = s.strip()
    return s if count(s) <= n else s[:n] + "…"


def outline_md(title, ps, kind, minutes, speed):
    K = KINDS[kind]
    target = minutes * 60
    allss = [(i, s) for i, p in enumerate(ps) for s in sents(p)]
    if not allss:
        raise hk.UserError("原文里没读到完整的句子")
    names = names_in("\n".join(ps))
    # 钩子：后半段里冲突最强的一句（倒叙）
    half = len(allss) // 3
    hook = max(allss[half:] or allss, key=lambda x: score(x[1]))[1]
    twist_c = [x for x in allss[len(allss) // 2:] if TWIST.search(x[1]) and x[1] != hook]
    twist = max(twist_c, key=lambda x: score(x[1]))[1] if twist_c else None
    fixed = sum(sec for _, sec, _ in K["flow"])
    rest = max(20, target - fixed)
    beats = max(2, min(6, round(rest / 30)))
    body = ps[1:] if len(ps) > 2 else ps
    size = max(1, -(-len(body) // beats))
    groups = [body[i:i + size] for i in range(0, len(body), size)][:beats]
    per = rest / max(1, len(groups))
    out = [f"# {title}", "",
           f"> {K['name']}：{K['who']}。按每秒 {speed:g} 字，{minutes:g} 分钟大约 {int(target * speed)} 字。",
           f"> 【】里换成你自己的解说词，一行一句；「画面：」那一行写这句配什么画面（剪辑时找素材用）。{K['end']}。",
           "> 写完跑 check 查前 3 秒、平淡段、时长；再跑 board 出分镜表和字幕。", ""]
    if names:
        out += [f"<!-- 原文里的人物：{'、'.join(names)}（解说时人物别超过三个，其余用「她继母」「男主的兄弟」这样的说法） -->", ""]
    for name, sec, tip in K["flow"]:
        if name == "冲突":
            for gi, g in enumerate(groups, 1):
                ss = [s for p in g for s in sents(p)]
                key = sorted(ss, key=score, reverse=True)[:2]
                out += [f"## 冲突 {gi}（约 {per:.0f} 秒，{int(per * speed)} 字）", "",
                        "<!-- 原文要点：" + "｜".join(short(s, 30) for s in key) + " -->",
                        "画面：【这一段最有冲突的画面】",
                        "【一句话说发生了什么：谁对谁做了什么】",
                        "【主角怎么应对／心里怎么想】",
                        "【结尾留个钩子：「可她不知道的是……」「下一秒……」】", ""]
            continue
        out += [f"## {name}（约 {sec} 秒，{int(sec * speed)} 字）", "", f"<!-- {tip} -->"]
        if name == "开头钩子":
            out += [f"<!-- 可以用原文这句改：{short(hook, 40)} -->", "画面：【最抓人的一幕】",
                    "【一句话，12 个字以内，直接甩冲突，别说「大家好」】"]
        elif name == "交代人物":
            lead = min(names[:2], key=lambda n: "\n".join(ps).find(n)) if names else "主角"
            out += [f"<!-- 原文开头：{short(sents(ps[0])[0] if sents(ps[0]) else ps[0], 40)} -->", "画面：【主角出场】",
                    f"【{lead}是谁、现在什么处境】", "【她／他最想要什么，或者最怕什么】"]
        elif name == "反转":
            out += [f"<!-- 原文里像反转的一句：{short(twist, 40)} -->" if twist else "<!-- 原文里没找到明显的反转，找一个「原来……」的地方 -->",
                    "画面：【真相揭开的一幕】", "【放慢讲：原来……】", "【一句点评，或者点出前面埋的伏笔】"]
        elif name == "结尾悬念":
            out += ["画面：【停在最紧张的一刻】", "【停在最想知道结果的地方：「她会怎么做？」】", "【说去哪里看后续：书名／剧名】"]
        else:
            out += ["画面：【结局画面】", "【结局一两句讲清】", "【你自己的观点，或者问观众一个问题】"]
        out.append("")
    total = fixed + per * len(groups)
    out += ["---", "", f"大约 {total / 60:.1f} 分钟（{len(groups)} 段冲突）。原文只作参考，解说词用自己的话写。"]
    return "\n".join(out)


# ---------- 读解说稿 ----------

def parse_script(text):
    """→ (标题, [dict(part, say, vis, raw)])；每行一句解说，「画面：」行接到下面那句"""
    text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
    title, part, vis, lines = None, None, None, []
    for raw in text.split("\n"):
        l = raw.strip()
        if not l or re.match(r"^(?:>|-{3,}$)", l):
            continue
        m = re.match(r"^(#{1,6})\s+(.+)$", l)
        if m:
            h = m.group(2).strip()
            if len(m.group(1)) == 1 and title is None and not lines:
                title = h
            else:
                part = re.sub(r"[（(].*?[）)]\s*$", "", h).strip()
            continue
        mv = VISUAL.match(l)
        if mv:
            vis = mv.group(1).strip()
            continue
        l = re.sub(r"^\s*(?:[-*+]|\d+[.、．)])\s+", "", l)
        l = re.sub(r"^(?:解说|旁白|口播)\s*[：:]\s*", "", l)
        say = re.sub(r"[（(][^）)]{1,12}[）)]", "", l).strip()
        say = re.sub(r"[*_`#]+", "", say)
        if not count(say):
            continue
        same = vis is None and bool(lines) and lines[-1]["part"] == part and bool(lines[-1]["vis"])
        lines.append(dict(part=part, say=say, vis=vis or (lines[-1]["vis"] if same else None), same=same, raw=l))
        vis = None
    return title, lines


def analyze(lines, speed):
    t = 0.0
    for x in lines:
        x["n"] = count(x["say"])
        x["st"] = t
        x["sec"] = x["n"] / speed + 0.3
        t += x["sec"]
    return dict(total=t, chars=sum(x["n"] for x in lines))


def check_script(text, lines, st, kind, minutes=None, speed=SPEED):
    res = []
    ph = re.findall(r"【[^】]*】", text)
    if ph:
        res.append(("✘", f"还有 {len(ph)} 处没填的【】：{'、'.join(list(dict.fromkeys(ph))[:3])}"))
    first = lines[0]
    fs = re.split(r"(?<=[，。！？!?,])", first["say"])[0]
    if PAD.search(first["say"]):
        res.append(("⚠", f"第一句「{short(first['say'], 16)}」在打招呼：解说开头 3 秒决定划不划走，直接甩冲突或结果"))
    elif count(fs) / speed > 3.2:
        res.append(("⚠", f"第一句到第一个停顿有 {count(fs)} 字，约 {count(fs) / speed:.1f} 秒：前 3 秒说不完，砍到 12 个字以内"))
    if not HOOK.search("".join(x["say"] for x in lines[:2])):
        res.append(("·", f"开头两句没有冲突、数字、问句或意外：「{short(first['say'], 20)}」，换成最狠的一幕"))
    # 平淡段：连续多少秒没有转折
    flat, start, best = 0.0, 0.0, (0.0, 0.0)
    for x in lines:
        if TWIST.search(x["say"]) or "？" in x["say"] or "！" in x["say"]:
            if flat > best[0]:
                best = (flat, start)
            flat, start = 0.0, x["st"] + x["sec"]
        else:
            flat += x["sec"]
    if flat > best[0]:
        best = (flat, start)
    if best[0] > 30:
        res.append(("⚠", f"{fmt_t(best[1])} 起有 {best[0]:.0f} 秒没有转折、问句或感叹：观众容易划走，删掉过程，加一句「可没想到……」"))
    hits = {}
    for x in lines:
        for rx, w, sug in WRITTEN_RE:
            for _ in rx.finditer(x["say"]):
                hits.setdefault(w, [sug, 0])[1] += 1
    if hits:
        lv = "⚠" if sum(v[1] for v in hits.values()) >= 4 else "·"
        res.append((lv, "书面语，念出来像读书：" + "；".join(f"「{w}」{n} 次→{s}" for w, (s, n) in
                                                   sorted(hits.items(), key=lambda kv: -kv[1][1])[:6])))
    longs = [x for x in lines if any(count(seg) > 25 for seg in re.split(r"[，。！？；、,.!?;：:…—\s]+", x["say"]))]
    if longs:
        res.append(("·", f"{len(longs)} 句 25 字以上没有停顿：{fmt_t(longs[0]['st'])}「{short(longs[0]['say'], 16)}」；解说语速快，拆短"))
    big = [x for x in lines if x["n"] > 60]
    if big:
        res.append(("·", f"{len(big)} 行一行超过 60 字（如 {fmt_t(big[0]['st'])}）：一行写一句，分镜表和字幕才好对上画面"))
    sym = [m.group(0) for x in lines for m in SYMBOL.finditer(x["say"])]
    if sym:
        res.append(("⚠", f"{len(sym)} 处念不出来的符号：{'、'.join('「' + g[:16] + '」' for g in sym[:4])}；改成一句话"))
    fun = [x for x in lines if FUNNEL.search(x["say"])]
    if fun:
        res.append(("⚠", f"站外导流「{FUNNEL.search(fun[0]['say']).group(0)}」：平台会限流或删视频，改成「书名在视频左下角」这类平台内的说法"))
    sen = sorted({m.group(0) for x in lines for m in SENSITIVE.finditer(x["say"])})
    if sen:
        res.append(("⚠", f"容易卡审核的词：{'、'.join(sen[:6])}；换成委婉说法（「出了意外」「走上歪路」），画面也别放这类镜头"))
    if kind in ("小说", "短剧"):
        tail = "".join(x["say"] for x in lines[-3:])
        if SPOIL.search(tail) and "？" not in tail:
            res.append(("·", f"结尾「{short(SPOIL.search(tail).group(0), 20)}」像把结局讲完了：{KINDS[kind]['name']}停在最想知道结果的地方，观众才会去看"))
    else:
        tail = "".join(x["say"] for x in lines[-3:])
        if not re.search(r"我(?:觉得|认为|想)|你(?:觉得|会)|？|也许|或许|其实|这部(?:电影|片)", tail):
            res.append(("·", "结尾只复述了剧情：加一句自己的看法或者问观众，平台更认可有观点的解说"))
    novis = sum(1 for x in lines if not x["vis"])
    if lines and novis == len(lines):
        res.append(("·", "没写「画面：」：分镜表的画面一栏会空着，剪辑时不知道配什么素材"))
    if minutes:
        m = st["total"] / 60
        if m > minutes * 1.15:
            res.append(("⚠", f"约 {m:.1f} 分钟，比目标 {minutes:g} 分钟长：删支线和过程，留冲突和反转"))
        elif m < minutes * 0.7:
            res.append(("·", f"约 {m:.1f} 分钟，比目标 {minutes:g} 分钟短：冲突那几段多讲一个细节"))
    if kind == "电影":
        res.append(("·", "用电影原片画面有版权风险：片段剪短、加自己的解说和观点，平台规则和版权方要求以平台为准"))
    return sorted(res, key=lambda x: {"✘": 0, "⚠": 1}.get(x[0], 2))


# ---------- 字幕、分镜 ----------

def sub_chunks(say):
    """一句拆成字幕：按标点断，一条不超过 SUB_MAX 字，去掉句尾标点"""
    segs = [s for s in re.split(r"(?<=[，。！？；、,.!?;：:…—])", say) if count(s)]
    out, cur = [], ""
    for s in segs:
        if cur and count(cur + s) > SUB_MAX:
            out.append(cur)
            cur = ""
        while count(s) > SUB_MAX:
            out.append(s[:SUB_MAX])
            s = s[SUB_MAX:]
        cur += s
    if cur:
        out.append(cur)
    return [re.sub(r"\s*[，、,；;：:]\s*", " ", re.sub(r"[，。；、,.;：:]+$", "", c)).strip() for c in out if count(c)]


def subtitles(lines):
    subs = []
    for x in lines:
        cs = sub_chunks(x["say"])
        tot = sum(count(c) for c in cs) or 1
        t = x["st"]
        for c in cs:
            d = (x["sec"] - 0.3) * count(c) / tot
            subs.append((t, t + d, c))
            t += d
    return subs


def write_srt(out, subs):
    rows = [f"{i}\n{fmt_srt(a)} --> {fmt_srt(b)}\n{c}\n" for i, (a, b, c) in enumerate(subs, 1)]
    out.write_text("\n".join(rows), encoding="utf-8")


def write_xlsx(out, title, lines, st, speed):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    wb = Workbook()
    ws = wb.active
    ws.title = "分镜表"
    thin = Side(style="thin", color="C8D3CC")
    ws.append(["镜号", "开始", "秒", "段落", "画面", "解说词", "字幕", "素材／备注"])
    for i, x in enumerate(lines, 1):
        ws.append([i, fmt_t(x["st"]), round(x["sec"], 1), x["part"] or "", "同上" if x["same"] else (x["vis"] or ""), x["say"], "\n".join(sub_chunks(x["say"])), ""])
    widths = [6, 7, 6, 12, 26, 44, 26, 16]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    fills = ["FFFFFF", "F2F6F3"]
    part, k = None, 0
    for row in ws.iter_rows(min_row=1):
        if row[0].row > 1 and row[3].value != part:
            part, k = row[3].value, k + 1
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="center")
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
            if row[0].row > 1:
                c.fill = PatternFill("solid", fgColor=fills[k % 2])
        if row[0].row > 1 and not row[4].value:
            row[4].fill = PatternFill("solid", fgColor="FFF4D6")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E6B4F")
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:1"
    s2 = wb.create_sheet("段落时长")
    s2.append(["段落", "句数", "字数", "秒", "开始"])
    order = []
    agg = {}
    for x in lines:
        p = x["part"] or "（没分段）"
        if p not in agg:
            order.append(p)
            agg[p] = [0, 0, 0.0, x["st"]]
        agg[p][0] += 1
        agg[p][1] += x["n"]
        agg[p][2] += x["sec"]
    for p in order:
        a = agg[p]
        s2.append([p, a[0], a[1], round(a[2]), fmt_t(a[3])])
    s2.append(["合计", len(lines), st["chars"], round(st["total"]), f"每秒 {speed:g} 字"])
    for i, w in enumerate([18, 8, 8, 8, 12], 1):
        s2.column_dimensions[s2.cell(1, i).column_letter].width = w
    for c in s2[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E6B4F")
    for c in s2[s2.max_row]:
        c.font = Font(bold=True)
    wb.save(str(out))


# ---------- 命令 ----------

SAMPLE_SRC = """# 退婚那天

第一章

林晚被赶出顾家那天，下着很大的雨。顾家老夫人把一纸退婚书摔在她脸上，说她一个乡下丫头，配不上顾家的门第。

她的未婚夫顾言站在一旁，一句话也没说。三年前，是林晚在火场里把他背了出来，自己的手臂留下了一大片烧伤。

林晚弯腰捡起退婚书，看着顾言说：“你确定？”顾言冷笑：“我要娶的人是苏家大小姐，你别再缠着我。”

第二章

林晚回到城中村租的小屋，打开了一个落满灰的木箱。里面是一张泛黄的照片和一枚刻着“苏”字的玉佩。

第二天，苏家在酒店办认亲宴。听说苏家二十年前丢了一个女儿，如今终于找回来了。顾家上下都去了，顾言还带着给苏家小姐的订婚戒指。

宴会开始，苏老爷子牵着一个女孩走上台。顾言愣住了，手里的戒指掉在了地上。台上那个人，竟然是林晚。

原来她才是苏家真正的大小姐，而一直以苏家小姐身份和顾言来往的那个女人，只是苏家的养女。

林晚拿起话筒，看向台下的顾言，笑着说了一句话。全场一下子安静了。
"""

SAMPLE_SCRIPT = """# 退婚那天（解说稿）

## 开头

大家好，今天给大家带来一部非常精彩的小说，名字叫做退婚那天，下面我们一起来看看吧。

## 交代人物

女主林晚是一个从乡下来的女孩，她与顾家的少爷顾言有婚约，然而顾家一直看不起她，因此在一个下雨天，顾家老夫人进行了退婚。
三年前林晚曾经在火场中救过顾言，并且自己的手臂也因此留下了大片的烧伤疤痕，但是顾言对此却丝毫不在意。
她回到家里打开了一个木箱，木箱里有一张照片和一块玉佩，玉佩上刻着一个字。
第二天苏家办了认亲宴，顾家的人都去参加了，顾言准备了戒指。
宴会上来了很多人，大家都在等待苏家小姐出场，现场布置得非常豪华，桌上摆满了各种各样的美食。

## 结尾

最后林晚的身份揭晓，原来她才是苏家真正的大小姐，顾言后悔莫及，最终两个人没有在一起。
想看全文的加我微信 → 私信我要书名。
【这里补一句】
"""


def read_in(a):
    if getattr(a, "text", None):
        return a.text.replace("\\n", "\n"), None
    if not getattr(a, "file", None):
        raise hk.UserError("给文件（txt、md、Word），或者用 --text 直接贴（换行写 \\n）")
    f = hk.need_file(a.file, *TEXT_EXT)
    return hk.read_text(f), f


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s（）()]+', "", s or "")[:20] or "解说"


def load_script(a):
    text, f = read_in(a)
    title, lines = parse_script(text)
    if not lines:
        raise hk.UserError("没读到解说词：一行写一句，「画面：」单独一行")
    st = analyze(lines, a.speed)
    return text, f, title or (f.stem if f else "解说稿"), lines, st


def no_ph(text):
    ph = re.findall(r"【[^】]*】", text)
    if ph:
        raise hk.UserError(f"还有没填的【】：{'、'.join(list(dict.fromkeys(ph))[:3])}")


def cmd_sample(a):
    d = Path(a.out).expanduser() if a.out else Path.cwd()
    f1 = hk.new_path(d / "示例小说.md")
    f1.write_text(SAMPLE_SRC, encoding="utf-8")
    f2 = hk.new_path(d / "示例解说稿.md")
    f2.write_text(SAMPLE_SCRIPT, encoding="utf-8")
    print(f"已存：{f1}（两章短小说，拿来出解说骨架）\n已存：{f2}（故意写了开头打招呼、书面语、长句、平淡段、结局讲完、站外导流、箭头）")
    print(f"跑 outline {f1.name} 出骨架；跑 check {f2.name} 看看问题")
    return 0


def cmd_formats(a):
    for k, K in KINDS.items():
        print(f"【{K['name']}】（--kind {k}）{K['who']}")
        for name, sec, tip in K["flow"]:
            print(f"  {name}{f'（约 {sec} 秒）' if sec else '（几段，按时长定）'}：{tip}")
        print(f"  结尾：{K['end']}\n")
    print(f"语速默认每秒 {SPEED:g} 字（一分钟约 {int(SPEED * 60)} 字），--speed 改。")
    return 0


def cmd_outline(a):
    kind = get_kind(a.kind)
    text, f = read_in(a)
    title, ps = paragraphs(text)
    if not ps:
        raise hk.UserError("原文里没读到正文")
    title = a.title or title or (f.stem if f else "解说")
    md = outline_md(title, ps, kind, a.minutes, a.speed)
    out = out_file(a.out, Path.cwd() / f"解说骨架_{safe(title)}.md")
    out.write_text(md + "\n", encoding="utf-8")
    print(md)
    print(f"\n已存：{out}（把【】换成你的解说词，跑 check {out.name} --kind {kind}）")
    return 0


def cmd_check(a):
    kind = get_kind(a.kind)
    text, f, title, lines, st = load_script(a)
    res = check_script(text, lines, st, kind, a.minutes, a.speed)
    print(f"【{f.name if f else '贴的稿子'}】{len(lines)} 句、{st['chars']} 字，约 {st['total'] / 60:.1f} 分钟（{KINDS[kind]['name']}，每秒 {a.speed:g} 字）")
    parts = []
    for x in lines:
        if not parts or parts[-1][0] != x["part"]:
            parts.append([x["part"], 0.0])
        parts[-1][1] += x["sec"]
    print("  " + "　".join(f"{p or '（没分段）'} {s:.0f} 秒" for p, s in parts))
    print()
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")
    return 0


def cmd_board(a):
    text, f, title, lines, st = load_script(a)
    no_ph(text)
    title = a.title or title
    base = Path(a.out).expanduser() if a.out else Path.cwd()
    x = hk.new_path(base / f"分镜表_{safe(title)}.xlsx")
    write_xlsx(x, title, lines, st, a.speed)
    subs = subtitles(lines)
    s = hk.new_path(base / f"字幕_{safe(title)}.srt")
    write_srt(s, subs)
    print(f"已存：{x}（{len(lines)} 个镜头，约 {st['total'] / 60:.1f} 分钟；画面一栏空着的标了黄色）")
    print(f"已存：{s}（{len(subs)} 条，一条不超过 {SUB_MAX} 字；时间按语速估，配完音以配音的字幕为准）")
    return 0


def cmd_export(a):
    text, f, title, lines, st = load_script(a)
    no_ph(text)
    out = out_file(a.out, Path.cwd() / f"配音稿_{safe(title)}.txt")
    out.write_text("\n".join(x["say"] for x in lines) + "\n", encoding="utf-8")
    print(f"已存：{out}（{len(lines)} 句，一行一句，去掉了「画面：」和括号里的提示，约 {st['total'] / 60:.1f} 分钟）")
    left = [m.group(0) for x in lines for m in SYMBOL.finditer(x["say"])]
    if left:
        print(f"注意：还有念不出来的符号「{'」「'.join(left[:3])}」，配音前改成一句话")
    print("配音用 hopkit-voiceover（收费，先报价）；自己录音就照着念。")
    return 0


def doctor():
    import docx  # noqa: F401
    import openpyxl
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="nt.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="出一篇示例小说和一篇有问题的解说稿")
    c.add_argument("--out", help="存到哪个文件夹")
    s.add_parser("formats", help="小说推文、电影解说、短剧解说的结构")
    for name, h in (("outline", "把原文拆成解说骨架"), ("check", "检查解说稿"), ("board", "出分镜表 Excel 和字幕 srt"),
                    ("export", "出给配音用的纯文本")):
        c = s.add_parser(name, help=h)
        c.add_argument("file", nargs="?")
        c.add_argument("--text")
        c.add_argument("--speed", type=float, default=SPEED, help="每秒念几个字，默认 4.5")
        if name in ("outline", "check"):
            c.add_argument("--kind", default="小说", help="小说、电影、短剧，默认 小说")
            c.add_argument("--minutes", type=float, default=3 if name == "outline" else None, help="想做多长（分钟）")
        if name in ("outline", "board"):
            c.add_argument("--title")
        if name != "check":
            c.add_argument("--out", help="outline、export 是文件；board 是文件夹")
    return hk.run(p, {"sample": cmd_sample, "formats": cmd_formats, "outline": cmd_outline, "check": cmd_check,
                      "board": cmd_board, "export": cmd_export}, argv)


if __name__ == "__main__":
    sys.exit(main())
