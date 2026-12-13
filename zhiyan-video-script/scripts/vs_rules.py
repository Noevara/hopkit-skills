"""短视频脚本·分镜：拆脚本（镜头、画面、口播、字幕、时长），按语速算口播时长、每个镜头念不念得完，核对开头三秒、长句、念不出来的符号、极限词、功效、导流、收益承诺；排分镜表和拍摄清单，按口播出字幕。"""
from __future__ import annotations

import re

import hk_route as hk

EXTREME = (r"(全网|全国|全球|行业|业内|史上|销量|全平台)(第一|最)",
           r"最(好|佳|强|优|全|权威|专业|有效|便宜|低价|先进|划算|好用|好吃|好看|实惠)(?![^，。！？\n]{0,4}(之一|的时候|的办法是|的方式是))",
           r"(唯一|顶级|极致|国家级|万能|绝无仅有|史无前例)(?!的?(方法|选择|办法)是)",
           r"100\s*[%％]\s*(有效|成功|通过|保证|纯|天然)",
           r"首个|首家|独家|王牌|NO\.?\s?1\b|TOP\s?1\b|第一品牌|全网最低|史上最低|零风险|无副作用")
EFFECT = re.compile(r"治疗|治愈|根治|药到病除|疗效|抗癌|防癌|降血压|降血糖|降血脂|消炎|杀菌|祛斑|美白|祛痘|丰胸|生发|防脱|增高|"
                    r"排毒|燃脂|躺瘦|狂瘦|瘦\d+斤|减肥|医美级|替代药物|提高免疫力|增强免疫力")
MONEY = re.compile(r"月入\s*[\d一二三四五六七八九十几]+\s*[万千wW]|日赚|日入|躺赚|稳赚|保证赚|一夜暴富|零基础(?:也能)?(?:月入|赚)|轻松月入|副业月入|"
                   r"(?:包|保证)(?:过|上岸|录取|拿证)|不赚(?:钱)?退款|回本")
DIVERT = re.compile(r"微信|威信|vx|VX|wx|WX|加我|私我|私信我|二维码|淘宝|拼多多|闲鱼|线下交易|私下交易|转账|QQ群|qq群|1[3-9]\d{9}")
FAKE = re.compile(r"(最后|仅剩|只剩)\s*\d+\s*(单|件|份|个|名)|错过(再)?等一年|马上(下架|涨价)|今天(不买|错过)|过了今天")
HELLO = re.compile(r"^(大家好|哈喽|嗨|hello|Hello|hi|Hi|各位|我是|今天(给|跟|和|带)大家|欢迎(来到|收看)|本期)")
CTA = re.compile(r"关注|点赞|评论|收藏|转发|下单|小黄车|左下角|购物车|链接|主页|合集|下期|私信|留言|扣\s*\d|点个")
SAY_SYM = re.compile(r"\d+(?:\.\d+)?\s*[%％‰]|[~～/&#@＆＃＠→←↑↓①-⑳★☆]|https?://\S+|www\.\S+|\b[A-Z]{2,}\b|[\U0001F000-\U0001FAFF☀-➿]")
AI_MADE = re.compile(r"AI\s*(生成|画|做|出图|视频|配音|换脸)|数字人|虚拟人|换脸|克隆声音|AI 合成|AIGC", re.I)
KEYS = {"画面": "pic", "镜头": "pic", "内容": "pic", "画面内容": "pic", "动作": "pic",
        "口播": "say", "台词": "say", "旁白": "say", "文案": "say", "配音": "say", "解说": "say", "对白": "say",
        "字幕": "sub", "花字": "sub", "标题字": "sub",
        "景别": "shot", "机位": "shot", "运镜": "move", "时长": "sec", "秒数": "sec", "时间": "sec",
        "音乐": "music", "音效": "music", "BGM": "music", "bgm": "music", "背景音乐": "music",
        "场景": "scene", "地点": "scene", "道具": "prop", "服装": "prop", "演员": "cast", "人物": "cast", "出镜": "cast",
        "备注": "note", "镜号": "no", "序号": "no", "编号": "no"}
FIELDS = ("no", "sec", "shot", "move", "scene", "pic", "say", "sub", "music", "prop", "cast", "note")


def say_len(s):
    """念的字数：汉字、数字一个算一个，英文单词一个算一个"""
    s = re.sub(r"https?://\S+", "", s or "")
    return len(re.findall(r"[一-鿿]", s)) + len(re.findall(r"\d", s)) + len(re.findall(r"[A-Za-z]+", s))


def chars(s):
    return len(re.sub(r"\s", "", s or ""))


def mmss(sec):
    sec = max(0, sec)
    return f"{int(sec // 60):02d}:{sec % 60:04.1f}"


def extreme(t):
    spans = sorted((m.start(), m.end()) for pat in EXTREME for m in re.finditer(pat, t, re.I))
    merged = []
    for a, b in spans:
        if merged and a < merged[-1][1]:
            merged[-1][1] = max(merged[-1][1], b)
        else:
            merged.append([a, b])
    return list(dict.fromkeys(t[a:b] for a, b in merged))


def _sec(v):
    v = v or ""
    m = re.search(r"(?:(\d+):)?(\d+(?:\.\d+)?)\s*[-~～–—至到]\s*(?:(\d+):)?(\d+(?:\.\d+)?)", v)
    if m:
        a = int(m[1] or 0) * 60 + float(m[2])
        b = int(m[3] or 0) * 60 + float(m[4])
        if b > a:
            return b - a
    m = re.search(r"(\d+(?:\.\d+)?)\s*(秒|s|S)?", v or "")
    if not m:
        return None
    x = float(m[1])
    if re.search(r"分钟|分", v) and not re.search(r"秒", v):
        x *= 60
    return x


def _blank():
    return {k: "" for k in FIELDS}


def parse(text):
    """返回 (信息, 镜头列表)。支持三种写法：Markdown 表格；「## 镜头 1」「画面：」「口播：」分块；一段一段的口播稿"""
    meta = {}
    lines = [x.rstrip() for x in text.splitlines()]
    tbl = [x for x in lines if x.strip().startswith("|")]
    shots = []
    if len(tbl) >= 2:
        head = [c.strip() for c in tbl[0].strip().strip("|").split("|")]
        cols = [KEYS.get(re.sub(r"[（(].*?[)）]|\s", "", h), "") for h in head]
        if "say" in cols or "pic" in cols:
            for row in tbl[1:]:
                cells = [c.strip() for c in row.strip().strip("|").split("|")]
                if all(re.fullmatch(r":?-{2,}:?|", c) for c in cells):
                    continue
                s = _blank()
                for k, v in zip(cols, cells):
                    if k:
                        s[k] = (s[k] + " " + v).strip() if s[k] else v.replace("<br>", "\n")
                if any(s[k] for k in ("pic", "say", "sub")):
                    shots.append(s)
            for x in lines:
                m = re.match(r"^\s*(?:#+\s*)?(标题|平台|主题|时长要求|目标时长)\s*[:：]\s*(.+)$", x)
                if m:
                    meta[m[1]] = m[2].strip()
            return meta, _fin(shots)
    cur = None
    block = any(re.match(r"^\s*(?:#{1,4}\s*)?[【\[]?\s*(?:(?:镜头|分镜)\s*\d*|镜\s*\d+|第\s*\d+\s*镜)", x) for x in lines) or \
        any(re.match(r"^\s*(画面|口播|台词|旁白|字幕)\s*[:：]", x) for x in lines)
    if block:
        last = None
        for x in lines:
            t = x.strip()
            if not t:
                continue
            m = re.match(r"^(?:#{1,4}\s*)?[【\[]?\s*(?:(?:镜头|分镜|镜)\s*(\d+)|第\s*(\d+)\s*(?:镜|个镜头))\s*[】\]]?\s*[:：]?\s*(.*)$", t)
            if m:
                cur = _blank()
                cur["no"] = m[1] or m[2]
                rest = m[3].strip()
                if rest:
                    sm = re.search(r"(\d+(?:\.\d+)?)\s*(?:秒|s(?![A-Za-z]))", rest)
                    if sm:
                        cur["sec"] = sm[0]
                        rest = (rest[:sm.start()] + rest[sm.end():]).strip(" ，,|/（）()")
                    if rest:
                        cur["note"] = rest
                shots.append(cur)
                last = None
                continue
            m = re.match(r"^([一-鿿A-Za-z]{2,4})\s*[:：]\s*(.*)$", t)
            if m and m[1] in KEYS:
                k = KEYS[m[1]]
                if cur is None:
                    if k in ("pic", "say", "sub", "shot", "sec"):
                        cur = _blank()
                        shots.append(cur)
                    else:
                        meta[m[1]] = m[2]
                        continue
                elif k in ("pic", "say") and cur[k] and k == "pic" and last != "pic":
                    cur = _blank()
                    shots.append(cur)
                cur[k] = (cur[k] + "\n" + m[2]).strip() if cur[k] else m[2].strip()
                last = k
                continue
            m = re.match(r"^\s*(?:#+\s*)?(标题|平台|主题|目标时长)\s*[:：]\s*(.+)$", t)
            if m and cur is None:
                meta[m[1]] = m[2].strip()
                continue
            if t.startswith("#"):
                if cur is None:
                    meta.setdefault("标题", t.lstrip("# ").strip())
                continue
            if cur is None:
                cur = _blank()
                shots.append(cur)
            k = last if last in ("say", "pic", "sub", "note") else "say"
            cur[k] = (cur[k] + "\n" + t).strip()
        return meta, _fin(shots)
    para = []
    for x in lines + [""]:
        t = x.strip()
        m = re.match(r"^\s*(?:#+\s*)?(标题|平台|主题|目标时长)\s*[:：]\s*(.+)$", t)
        if m:
            meta[m[1]] = m[2].strip()
            continue
        if t.startswith("#"):
            meta.setdefault("标题", t.lstrip("# ").strip())
            continue
        if t:
            para.append(t)
        elif para:
            s = _blank()
            s["say"] = "\n".join(para)
            shots.append(s)
            para = []
    return meta, _fin(shots)


def _fin(shots):
    shots = [s for s in shots if any(s[k] for k in ("pic", "say", "sub"))]
    if not shots:
        raise hk.UserError("脚本里没有内容；写法见 sample：「## 镜头 1」下面写「画面：」「口播：」，或者一段一段写口播")
    for i, s in enumerate(shots, 1):
        s["no"] = s["no"] or str(i)
        s["sec_n"] = _sec(s["sec"])
    return shots


def timeline(shots, speed=4.0):
    """每个镜头的起止：写了时长按写的，没写按口播字数算（至少 2 秒）"""
    t = 0.0
    for s in shots:
        need = say_len(s["say"]) / speed
        s["need"] = need
        d = s["sec_n"] if s["sec_n"] else max(2.0, round(need + 0.4, 1))
        s["dur"] = d
        s["start"], s["end"] = t, t + d
        t += d
    return t


def sentences(s):
    return [x.strip() for x in re.split(r"[。！？!?；;\n]", s or "") if x.strip()]


def check(meta, shots, speed=4.0, target=None):
    out = []
    total = timeline(shots, speed)
    say = "\n".join(s["say"] for s in shots)
    allt = "\n".join(s[k] for s in shots for k in ("pic", "say", "sub", "note"))
    if not target:
        target = _sec(meta.get("目标时长") or "")
    if target:
        if total > target * 1.15:
            out.append(("提醒", f"算下来 {total:.0f} 秒，比目标 {target:.0f} 秒长了 {total - target:.0f} 秒",
                        f"按每秒 {speed:g} 个字算；删掉重复的话，或者把一个镜头的口播拆短"))
        elif total < target * 0.8:
            out.append(("提醒", f"算下来 {total:.0f} 秒，比目标 {target:.0f} 秒短了 {target - total:.0f} 秒", "可以多加一个例子或演示镜头"))
    if not say.strip():
        out.append(("提醒", "没有口播", "纯画面加字幕的也可以，确认一下是不是漏写了"))
    else:
        first = sentences(shots[0]["say"] or say)[:1]
        if first:
            f = first[0]
            if HELLO.search(f):
                out.append(("提醒", f"开头是「{f[:12]}」", "前 3 秒决定划不划走，别先打招呼、自我介绍；第一句直接说看完能得到什么，或者抛一个问题、一个反常识的结论"))
            elif say_len(f) > speed * 3.5:
                out.append(("提醒", f"第一句 {say_len(f)} 个字，要念 {say_len(f) / speed:.0f} 秒", "前 3 秒的话控制在 12 个字左右，把最抓人的那句放最前面"))
        tail = say[-80:]
        if not CTA.search(tail):
            out.append(("提醒", "结尾没有引导", "最后加一句：评论区说说、收藏备用、关注看下一期，或者点左下角的链接"))
    for s in shots:
        tag = f"镜头 {s['no']}"
        if s["sec_n"] and s["need"] > s["sec_n"] + 0.5:
            out.append(("✘", f"{tag} 写了 {s['sec_n']:g} 秒，口播 {say_len(s['say'])} 个字要念 {s['need']:.1f} 秒", "念不完：加长镜头时长，或者删掉几个字"))
        if s["dur"] > 8 and not re.search(r"切|转|推|拉|摇|移|跟|特写|插入|空镜|画中画|分屏", s["pic"]):
            out.append(("提醒", f"{tag} 有 {s['dur']:.0f} 秒", "短视频一般 3～5 秒换一次画面，长镜头里加特写、插入镜头或者换个景别"))
        if s["say"] and not s["pic"] and any(x["pic"] for x in shots):
            out.append(("提醒", f"{tag} 没写画面", "写清楚拍什么，拍的时候不用现想"))
        for x in sentences(s["say"]):
            if say_len(x) > 28 and not re.search(r"[，,、]", x):
                out.append(("提醒", f"{tag} 有一句 {say_len(x)} 个字没有停顿：「{x[:16]}…」", "一口气念不完，中间断开"))
                break
        sym = list(dict.fromkeys(m[0] for m in SAY_SYM.finditer(s["say"])))
        if sym:
            out.append(("提醒", f"{tag} 口播里有念不顺的：{'、'.join(sym[:5])}", "口播稿写成念的样子：50% 写「百分之五十」，网址、英文缩写写成怎么念；字幕里可以保留"))
    seen, rep = set(), []
    for x in re.split(r"[，,。！？!?；;\n]", say):
        x = x.strip()
        k = re.sub(r"[^一-鿿\w]", "", x)
        if len(k) >= 8:
            if k in seen:
                rep.append(x)
            seen.add(k)
    if rep:
        out.append(("提醒", f"有重复的句子：「{rep[0][:16]}」", "同一句说两遍会让人觉得拖，确定是有意强调再留着"))
    hit = extreme(allt)
    if hit:
        out.append(("✘", f"有极限词：{'、'.join(hit[:6])}", "广告法不许说最、第一、顶级、全网最低，换成具体的数字和对比"))
    hit = list(dict.fromkeys(m[0] for m in EFFECT.finditer(allt)))
    if hit:
        out.append(("✘", f"有功效、疗效用语：{'、'.join(hit[:6])}", "普通食品、化妆品、日用品不能说治病、减肥、美白；保健品只说批准的功能"))
    hit = list(dict.fromkeys(m[0] for m in MONEY.finditer(allt)))
    if hit:
        out.append(("✘", f"有收益、结果承诺：{'、'.join(hit[:5])}", "月入几万、躺赚、包过这类说法平台重点处罚，也可能违反广告法；写真实案例要说明是个例"))
    hit = list(dict.fromkeys(m[0] for m in FAKE.finditer(allt)))
    if hit:
        out.append(("提醒", f"有制造紧迫的话：{'、'.join(hit[:5])}", "库存和限时要和后台一致，假装只剩几单算虚假宣传"))
    hit = list(dict.fromkeys(m[0] for m in DIVERT.finditer(allt)))
    if hit:
        out.append(("提醒", f"有站外导流的字眼：{'、'.join(hit[:5])}", "视频里说加微信、报手机号、提别的平台容易限流；要卖货用平台自己的小黄车、店铺"))
    if AI_MADE.search(allt):
        out.append(("提醒", "用了 AI 生成的画面或声音", "按规定发布时要标注「内容由 AI 生成」（抖音、视频号、小红书发布页都有这个选项）；用真人的脸和声音要本人同意"))
    return out, total


def subs(shots, maxlen=16):
    """口播拆成字幕：按标点断句，一行不超过 maxlen 个字，时间按字数在镜头里分"""
    rows = []
    for s in shots:
        text = s["say"] or s["sub"]
        if not text:
            continue
        parts = []
        for seg in re.split(r"(?<=[，,。！？!?；;、：:\n])", text):
            seg = seg.strip()
            if not seg:
                continue
            while chars(seg) > maxlen:
                cut = maxlen
                parts.append(seg[:cut])
                seg = seg[cut:]
            if seg:
                parts.append(seg)
        parts = [re.sub(r"[，,。；;、：:]+$", "", p).strip() for p in parts]
        parts = [p for p in parts if p]
        tot = sum(max(1, say_len(p)) for p in parts) or 1
        t = s["start"]
        span = s["end"] - s["start"]
        for p in parts:
            d = span * max(1, say_len(p)) / tot
            rows.append((t, t + d, p))
            t += d
    return rows


def srt_time(x):
    ms = int(round(x * 1000))
    h, ms = divmod(ms, 3600000)
    m, ms = divmod(ms, 60000)
    s, ms = divmod(ms, 1000)
    return f"{h:02d}:{m:02d}:{s:02d},{ms:03d}"
