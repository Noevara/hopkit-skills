"""剧本杀·剧本创作：本机管剧本（真相、总时间线、线索、角色本），检查同一个人同一时间在两个地方、角色本之间对不上、
凶手在案发时的去向、线索能不能指向凶手、别的嫌疑人有没有干扰线索、剧透、角色本字数是否均衡；排版打印用的角色本、
线索卡、主持人手册 Word 和时间线 Excel。不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

import hk_route as hk

TEXT_EXT = (".md", ".txt", ".docx")
TIME = re.compile(r"^\s*(?:[-*·•]\s*)?(\d{1,2})[:：](\d{2})(?:\s*[-~～—–至到]+\s*(\d{1,2})[:：](\d{2}))?\s*(.*)$")
CLUE = re.compile(r"^\s*[-*·•]?\s*([A-Za-z]{0,2}\d{1,3})\s*(.*)$")
PLACEHOLDER = re.compile(r"×{2,}|[xX]{3,}|XX(?![a-zA-Z])|TODO|待补|待写|【[^】]{0,10}(?:补|写|待)[^】]{0,10}】|（\s*）|\(\s*\)")
MEET = r"(?:和|跟|与|同|见到|遇到|遇见|看见|看到|碰到|撞见|找到|陪着?)"
REMOTE = re.compile(r"电话|微信|短信|视频通话|语音|消息|写信|信里")
SECTIONS = {"时间线": r"时间线|时间轴|行动轨迹", "任务": r"任务|目标|你要做"}

SETTING = """# {name}

人数：{n} 人　类型：（硬核推理 / 情感 / 欢乐 / 机制）　时长：约 4 小时

## 真相
凶手：{killer}
死者：（名字）
案发：22:10 @书房
手法：（怎么做的，用了什么，留下了什么痕迹）
动机：（为什么）

## 角色
{roles}

## 时间线
（真实发生的事，按时间写，一行一件。格式：`21:00-21:30 张三、李四 @书房 吵架`，只有一个时间点的写 `22:10 张三 @书房 …`。
`@` 后面是地点，同一个地方每次写法要一样。check 会拿它核对角色本。）
{timeline}

## 线索
（一行一条：编号 第几轮 @地点 名称：内容 → 指向谁（关键）。指向凶手的至少 3 条，别的嫌疑人也要有干扰线索。
「→」后面的只给主持人看，不印在线索卡上。）
- C01 第一轮 @书房 （名称）：（内容） → {killer}（关键）
"""

BOOK = """# {name}

## 人物介绍
（年龄、身份、和死者是什么关系；这部分可以给别的玩家看）

## 你的故事
（从过去写到案发当天，用「你」来写）

## 时间线
（你当天的行动，格式同 设定.md：`21:00-21:30 @书房 和李四吵架`，不用写自己的名字。
{lie}）

## 你的秘密
（不能告诉别人的事）

## 你的任务
1.
"""

SAMPLE_SETTING = """# 雪夜山庄

人数：4 人　类型：硬核推理　时长：约 3 小时

## 真相
凶手：周医生
死者：庄主沈万山
案发：22:10 @书房
手法：周医生把安眠药换成了加量的降压药，22:10 借送药进了书房，等沈万山发作后伪装成心脏病。
动机：沈万山要揭发周医生十年前的医疗事故。

## 角色
- 周医生：男，45 岁，沈家的私人医生
- 林管家：男，60 岁，在山庄做了三十年
- 沈小姐：女，24 岁，沈万山的女儿
- 陈记者：女，30 岁，来采访的记者

## 时间线
20:00-21:00 周医生、林管家、沈小姐、陈记者 @餐厅 晚饭
21:00-21:40 沈小姐、陈记者 @客厅 聊天
21:00-22:00 林管家 @厨房 收拾
21:10-21:30 周医生 @药房 配药
22:00-22:20 周医生 @书房 给沈万山送药
22:05-22:30 林管家 @花园 锁大门
21:40-22:30 沈小姐 @卧室 一个人看书
21:50-22:20 陈记者 @书房 偷翻文件
22:40 林管家 @书房 发现尸体

## 线索
- C01 第一轮 @书房 药瓶：降压药少了 6 片，瓶身上有周医生的指纹 → 周医生（关键）
- C02 第一轮 @药房 配药记录：21:15 有人取过降压药，签名潦草 → 周医生
- C03 第二轮 @书房 半张信纸：「十年前那台手术，我会让所有人知道」 → 周医生（关键）
- C04 第一轮 @花园 脚印：雪地上一串通往书房窗下的脚印 → 林管家
- C05 第二轮 @卧室 遗嘱草稿：沈万山打算把家产捐出去 → 沈小姐
- C06 第二轮 @书房 相机：陈记者的相机里有书房保险柜的照片，凶手就是拍照的人
"""

SAMPLE_BOOKS = {
    "周医生": """# 周医生

## 人物介绍
45 岁，沈家的私人医生，给沈万山看病五年了。

## 你的故事
你就是杀死沈万山的凶手。十年前你在一台手术里出了事故，病人没救回来，你改了病历。沈万山不知道从哪里知道了这件事，
他说下个月要把材料交给记者。你决定在今晚动手：把他的安眠药换成加量的降压药，看起来就像心脏病发作。

## 时间线
21:10-21:30 @药房 配药，换了药片
22:00-22:20 @书房 给沈万山送药，看他吃下去
（对别人你要说：22:00 以后你一直在药房整理药品。）

## 你的秘密
十年前的医疗事故；今晚换了药。

## 你的任务
1. 不要让别人发现你换了药。
2. 把怀疑引到陈记者身上。
""",
    "林管家": """# 林管家

## 人物介绍
60 岁，在山庄做了三十年管家。

## 你的故事
你从年轻时就跟着老爷。今晚晚饭以后你在厨房收拾，十点去锁花园的大门。雪下得很大，你绕到书房窗下看了一眼，灯还亮着。
十点四十你给老爷送热水，发现他倒在书桌前。

## 时间线
21:00-22:00 @厨房 收拾
22:05-22:30 @花园 锁大门，在书房窗下站了一会儿
22:40 @书房 发现尸体

## 你的秘密
你偷偷拿过老爷的钱给儿子治病。

## 你的任务
1. 找出害死老爷的人。
2. 不要让人知道你拿过钱。
""",
    "沈小姐": """# 沈小姐

## 人物介绍
24 岁，沈万山的女儿，刚从国外回来。

## 你的故事
你和父亲关系不好。晚饭以后你和陈记者在客厅聊了一会儿，九点四十回卧室看书。
你听说父亲要把家产捐出去，心里很不舒服，但你没有去找他。

## 时间线
21:00-21:40 @客厅 和陈记者聊天
21:40-22:30 @卧室 看书
22:00 @花园 和林管家说了几句话

## 你的秘密
你欠了一大笔钱。

## 你的任务
1. 找出凶手。
2. 不要让别人知道你欠钱。
""",
    "陈记者": """# 陈记者

## 人物介绍
30 岁，来采访沈万山的记者。

## 你的故事
沈万山说有一个大新闻要给你。晚饭后你和沈小姐聊天，然后溜进书房想先看看材料。

## 时间线
21:00-21:40 @客厅 和沈小姐聊天
21:50-22:05 @书房 偷翻文件，看见周医生进来，躲到了窗帘后面

## 你的秘密
你拍了保险柜的照片。

## 你的任务
1. 拿到那个大新闻。
""",
}


# ---------- 读剧本 ----------

def parse_time(h, m):
    return int(h) * 60 + int(m)


def fmt(t):
    t %= 1440
    return f"{t // 60:02d}:{t % 60:02d}"


def section(text, pat):
    m = re.search(rf"^#+\s*(?:你的|我的|真实|总)?(?:{pat})[^\n]*\n(.*?)(?=^#+\s|\Z)", text, re.S | re.M)
    return m[1] if m else None


def role_name(stem):
    s = re.sub(r"^(?:角色本|人物本|角色|\d+)[_\-－·\s]*", "", stem)
    return re.sub(r"[_\-－·\s]*(?:角色本|人物本|剧本)$", "", s) or stem


def load_script(path):
    p = Path(path).expanduser()
    if not p.is_dir():
        raise hk.UserError(f"{path} 不是文件夹：剧本要放在一个文件夹里（设定.md + 角色/ 里一人一个文件），没有的先跑 new 或 sample")
    setting_f = next((p / n for n in ("设定.md", "设定.txt", "设定.docx", "主持人手册.md", "真相.md") if (p / n).is_file()), None)
    if not setting_f:
        raise hk.UserError(f"{p} 里没有 设定.md（真相、角色、时间线、线索都写在里面）")
    setting = hk.read_text(setting_f)
    d = p / "角色" if (p / "角色").is_dir() else p / "角色本" if (p / "角色本").is_dir() else None
    books = {}
    if d:
        for f in sorted(d.iterdir()):
            if f.suffix.lower() in TEXT_EXT and not f.name.startswith((".", "~")):
                books[role_name(f.stem)] = hk.read_text(f)
    names = []
    roles = section(setting, "角色|人物")
    info = {}
    if roles:
        for line in roles.splitlines():
            m = re.match(r"^\s*[-*·•]?\s*([一-鿿A-Za-z·]{1,8})\s*[:：]\s*(.*)$", line)
            if m:
                info[m[1]] = m[2].strip()
                if m[1] not in names:
                    names.append(m[1])
    names += [n for n in books if n not in names]
    truth = {}
    tsec = section(setting, "真相|案件真相|答案") or ""
    for k in ("凶手", "死者", "案发", "手法", "动机"):
        m = re.search(rf"^\s*[-*]?\s*{k}\s*[:：]\s*(.+)$", tsec, re.M)
        v = m[1].strip() if m else ""
        truth[k] = "" if re.fullmatch(r"[（(].*[)）]", v) else v
    sc = {"name": re.sub(r"^#\s*", "", setting.strip().splitlines()[0]) if setting.strip() else p.name,
          "root": p, "setting": setting, "books": books, "names": names, "info": info, "truth": truth}
    sc["timeline"] = parse_timeline(section(setting, "时间线|总时间线|真实时间线") or "", names, None, "设定")
    sc["btl"] = {n: parse_timeline(section(t, SECTIONS["时间线"]) or "", names, n, f"{n}的角色本") for n, t in books.items()}
    sc["clues"] = parse_clues(section(setting, "线索|线索卡") or "", names)
    return sc


def parse_timeline(text, names, owner, src):
    """一行：21:00-21:30 张三、李四 @书房 事件。角色本里可以不写自己的名字"""
    out, prev = [], None
    for line in text.splitlines():
        m = TIME.match(line)
        if not m:
            continue
        s = parse_time(m[1], m[2])
        e = parse_time(m[3], m[4]) if m[3] else None
        if prev is not None and s < prev - 360:
            s += 1440
        if e is not None:
            while e < s:
                e += 1440
        prev = s
        rest = m[5].strip()
        place, who_part, event = None, rest, ""
        if "@" in rest or "＠" in rest:
            who_part, _, after = re.split(r"([@＠])", rest, 1)
            mm = re.match(r"([^\s，,。；;:：]+)\s*[，,：:]?\s*(.*)$", after.strip())
            place, event = (mm[1], mm[2]) if mm else (None, after)
        else:
            event = rest
        who = [n for n in names if n in re.split(r"[、，,/\s和与]+", who_part.strip())]
        if not who and owner:
            who = [owner]
            event = (who_part + " " + event).strip()
        meet = [n for n in names if n not in who and re.search(MEET + re.escape(n), event)] if not REMOTE.search(event) else []
        out.append({"s": s, "e": e if e is not None else s + 1, "point": e is None, "who": who, "place": place,
                    "event": event.strip(), "meet": meet, "src": src, "line": line.strip(), "lie": bool(re.search(r"对外|对别人|你要说|假装|谎", line))})
    # 角色本里写「对别人你要说：……」的行不当作真实去向
    return out


def parse_clues(text, names):
    out = []
    for line in text.splitlines():
        m = CLUE.match(line)
        if not m or not line.strip().startswith(("-", "*", "·", "•")) and not re.match(r"^\s*[A-Za-z]{0,2}\d", line):
            continue
        no, rest = m[1].upper(), m[2]
        target, key = [], False
        if re.search(r"→|->|=>|指向", rest):
            rest, _, t = re.split(r"(→|->|=>|指向[:：]?)", rest, 1)
            key = bool(re.search(r"关键|核心|★", t))
            target = [n for n in names if n in t]
        rnd = re.search(r"第[一二三四五六七八九十\d]+轮|[一二三四五]搜", rest)
        place = re.search(r"[@＠]\s*([^\s，,：:]+)", rest)
        body = rest
        for x in (rnd, place):
            if x:
                body = body.replace(x[0], "", 1)
        body = body.strip(" ，,")
        title, _, content = body.partition("：") if "：" in body else body.partition(":")
        if not content:
            title, content = "", body
        out.append({"no": no, "round": rnd[0] if rnd else "", "place": place[1] if place else "", "title": title.strip(),
                    "text": content.strip(), "to": target, "key": key})
    return out


# ---------- 检查 ----------

def overlap(a, b):
    return max(a["s"], b["s"]) < min(a["e"], b["e"])


def span(x):
    return fmt(x["s"]) if x["point"] else f"{fmt(x['s'])}-{fmt(x['e'])}"


def where_at(entries, name, t0, t1):
    return [x for x in entries if name in x["who"] and x["place"] and not x["lie"] and max(x["s"], t0) < min(x["e"], t1)]


def count(s):
    return len(re.sub(r"\s|#", "", s))


def check_timelines(sc):
    res = []
    master, btl = sc["timeline"], sc["btl"]
    # 同一来源里，一个人同时在两个地方
    for src_entries in [master] + list(btl.values()):
        seen = set()
        for i, a in enumerate(src_entries):
            for b in src_entries[i + 1:]:
                if a["lie"] or b["lie"] or not a["place"] or not b["place"] or a["place"] == b["place"] or not overlap(a, b):
                    continue
                for n in set(a["who"]) & set(b["who"]):
                    k = (n, a["line"], b["line"])
                    if k not in seen:
                        seen.add(k)
                        res.append(("✘", f"{a['src']}：{n} {span(a)} 在{a['place']}，{span(b)} 又在{b['place']}，时间重叠了"))
    # 角色本和总时间线对不上
    for n, ents in btl.items():
        for a in ents:
            if a["lie"] or not a["place"]:
                continue
            for b in where_at(master, n, a["s"], a["e"]):
                if b["place"] != a["place"]:
                    tip = "（凶手本里对外的说法要写明「对别人你要说」，不然玩家以为是真的）" if n == sc["truth"]["凶手"] else ""
                    res.append(("✘", f"{n}的角色本写 {span(a)} 在{a['place']}，设定的时间线写 {span(b)} 在{b['place']}{tip}"))
                    break
    # 角色本里说和谁在一起，对方那边对不上
    for n, ents in btl.items():
        for a in ents:
            if a["lie"] or not a["place"]:
                continue
            for o in a["meet"]:
                other = where_at(btl.get(o, []), o, a["s"], a["e"]) or where_at(master, o, a["s"], a["e"])
                bad = [b for b in other if b["place"] != a["place"]]
                if bad and not any(b["place"] == a["place"] for b in other):
                    b = bad[0]
                    res.append(("✘", f"{n}的角色本写 {span(a)} 在{a['place']}「{a['event'][:14]}」，可{b['src']}里{o}这时在{b['place']}（{span(b)}）"))
                elif not other and o in btl:
                    res.append(("⚠", f"{n}的角色本写 {span(a)} 在{a['place']}见到{o}，{o}的角色本和设定的时间线这段时间都没写，补上免得对质时说不清"))
    return res


def check_crime(sc):
    res = []
    t = sc["truth"]
    killer = t["凶手"]
    for k in ("凶手", "案发", "手法", "动机"):
        if not t[k]:
            res.append(("✘", f"设定.md「## 真相」里没写{k}" + ("（格式：案发：22:10 @书房）" if k == "案发" else "")))
    if not killer:
        return res
    if killer not in sc["names"]:
        res.append(("✘", f"真相写的凶手「{killer}」不在角色名单里（角色本文件名、「## 角色」里没有这个名字）"))
        return res
    if sc["books"] and killer not in sc["books"]:
        res.append(("✘", f"凶手「{killer}」没有角色本"))
    m = re.search(r"(\d{1,2})[:：](\d{2})(?:\s*[-~～—至到]+\s*(\d{1,2})[:：](\d{2}))?", t["案发"])
    pm = re.search(r"[@＠]\s*([^\s，,。]+)", t["案发"])
    if not m:
        if t["案发"]:
            res.append(("⚠", "案发没写时间（格式：案发：22:10 @书房），没法核对谁有不在场证明"))
        return res
    s = parse_time(m[1], m[2])
    if s < 360 and any(x["s"] >= 1080 for x in sc["timeline"]):
        s += 1440
    e = parse_time(m[3], m[4]) if m[3] else s + 1
    place = pm[1] if pm else None
    master = sc["timeline"]
    kw = where_at(master, killer, s, e)
    if not kw:
        res.append(("⚠", f"设定的时间线里没写凶手{killer}案发时（{fmt(s)}）在哪"))
    elif place and all(x["place"] != place for x in kw):
        res.append(("✘", f"真相说案发在{place}，可设定的时间线里凶手{killer}这时在{kw[0]['place']}（{span(kw[0])}）"))
    # 其他人：和别人在一起、又不在案发现场的，算有不在场证明
    sus, alibi, unknown = [], [], []
    for n in sc["names"]:
        if n == killer:
            continue
        w = where_at(master, n, s, e)
        if not w:
            unknown.append(n)
            continue
        x = w[0]
        with_others = [o for o in x["who"] if o != n] + x["meet"]
        if place and x["place"] == place:
            sus.append(f"{n}（也在{place}）")
        elif with_others:
            alibi.append(f"{n}（和{'、'.join(with_others)}在{x['place']}）")
        else:
            sus.append(f"{n}（一个人在{x['place']}）")
    if unknown:
        res.append(("⚠", f"设定的时间线里没写案发时（{fmt(s)}）{'、'.join(unknown)}在哪"))
    if not sus and alibi:
        res.append(("⚠", f"案发时除了凶手，其他人都有不在场证明（{'、'.join(alibi)}），太好猜；至少留 1～2 个说不清去向的嫌疑人"))
    else:
        res.append(("·", f"案发时（{fmt(s)}{' @' + place if place else ''}）说不清去向的：{'、'.join(sus)}" + (f"；有人证明的：{'、'.join(alibi)}" if alibi else "")))
    return res


def check_clues(sc):
    res = []
    clues, names, killer = sc["clues"], sc["names"], sc["truth"]["凶手"]
    if not clues:
        return [("✘", "设定.md 里没有「## 线索」，或者格式认不出（一行一条：- C01 第一轮 @书房 名称：内容 → 指向谁）")]
    dup = [k for k, v in Counter(c["no"] for c in clues).items() if v > 1]
    if dup:
        res.append(("✘", "线索编号重复：" + "、".join(dup)))
    to = Counter(n for c in clues for n in c["to"])
    if killer:
        k = [c for c in clues if killer in c["to"]]
        if len(k) < 3:
            res.append(("✘", f"指向凶手{killer}的线索只有 {len(k)} 条，玩家很难推出来，一般要 3 条以上，最好来自不同的地方"))
        if not any(c["key"] for c in k):
            res.append(("⚠", f"指向凶手的线索没有标「关键」的；要有一两条能把手法或动机钉死"))
        places = {c["place"] for c in k if c["place"]}
        if len(k) >= 3 and len(places) == 1:
            res.append(("·", f"指向凶手的线索都在{places.pop()}，搜一个地方就够了，可以分散一点"))
        for n in names:
            if n != killer and to[n] > len(k):
                res.append(("⚠", f"指向{n}的线索（{to[n]} 条）比指向凶手的（{len(k)} 条）还多，留意会不会误导过头"))
        late = [c for c in k if c["round"] and re.search(r"第一轮|一搜", c["round"])]
        if k and len(late) == len(k) and len(k) >= 2:
            res.append(("·", "指向凶手的线索全在第一轮，后面几轮没有反转的东西"))
    for n in names:
        if n != killer and not to[n]:
            res.append(("⚠", f"没有线索指向{n}，玩家会直接排除他/她；每个嫌疑人至少给 1 条干扰线索"))
    for c in clues:
        txt = (c["title"] + "：" if c["title"] else "") + c["text"]
        if re.search(r"凶手|杀害|杀死|真凶", txt):
            res.append(("⚠", f"线索 {c['no']}「{txt[:20]}」直接写了「凶手」「杀死」，等于把答案说出来了；线索只写看到的东西，让玩家自己推"))
        if killer and killer in txt and re.search(r"是\s*" + re.escape(killer) + r"\s*(?:干|做|杀|下)", txt):
            res.append(("⚠", f"线索 {c['no']} 直接点名凶手"))
        if not c["text"]:
            res.append(("✘", f"线索 {c['no']} 没有内容"))
        if PLACEHOLDER.search(txt):
            res.append(("✘", f"线索 {c['no']} 有没填的地方"))
    places = {x["place"] for x in sc["timeline"] if x["place"]}
    odd = sorted({c["place"] for c in clues if c["place"] and places and c["place"] not in places})
    if odd:
        res.append(("·", f"这些搜证地点时间线里没出现过：{'、'.join(odd)}（写法不一样的统一一下）"))
    rounds = Counter(c["round"] or "没写轮次" for c in clues)
    res.append(("·", f"线索 {len(clues)} 条：" + "、".join(f"{k} {v} 条" for k, v in rounds.items())
                + "；指向：" + "、".join(f"{n} {to[n]}" for n in names)))
    return res


def check_books(sc):
    res = []
    books, killer = sc["books"], sc["truth"]["凶手"]
    if not books:
        return [("⚠", "没有角色本：在剧本文件夹里建「角色」文件夹，一人一个文件（张三.md）")]
    for n in sc["names"]:
        if n not in books:
            res.append(("✘", f"「{n}」在角色名单里，但没有角色本"))
    words = {n: count(t) for n, t in books.items()}
    vals = sorted(words.values())
    med = vals[len(vals) // 2]
    low = [n for n, w in words.items() if w < med * 0.75]
    high = [n for n, w in words.items() if w > med * 1.4]
    if low:
        res.append(("⚠", "这几本明显比别人短，玩家会觉得戏份少：" + "、".join(f"{n}（{words[n]} 字）" for n in low) + f"，中位数 {med} 字"))
    if high:
        res.append(("·", "这几本明显比别人长，读本时间会拖：" + "、".join(f"{n}（{words[n]} 字）" for n in high)))
    for n, t in books.items():
        for sec, pat in SECTIONS.items():
            if section(t, pat) is None:
                res.append(("⚠", f"{n}的角色本没有「## {sec}」"))
        if killer and n != killer and re.search(r"你(?:就)?是(?:杀\S{0,4}的)?凶手|是你杀", t):
            res.append(("✘", f"{n}不是凶手，角色本里却写了「你是凶手」"))
        if killer and n == killer and not re.search(r"凶手|你杀|杀了|杀死|害死", t):
            res.append(("⚠", f"凶手{n}的角色本里没写明他/她是凶手，玩家自己不知道"))
        ph = PLACEHOLDER.findall(t)
        if ph:
            res.append(("✘", f"{n}的角色本有没填的地方：{'、'.join(dict.fromkeys(ph[:4]))}"))
        if killer and n != killer and sc["truth"]["手法"]:
            secret = [w for w in re.findall(r"[一-鿿]{4,}", sc["truth"]["手法"]) if len(w) >= 6 and w in t]
            if secret:
                res.append(("⚠", f"{n}的角色本里出现了真相里的手法原话「{secret[0]}」，可能剧透"))
    mention = {n: sum(t.count(n) for m, t in books.items() if m != n) for n in books}
    few = [n for n, k in mention.items() if k == 0 and len(books) > 2]
    if few:
        res.append(("·", f"别人的角色本里一次都没提到：{'、'.join(few)}，这个角色和别人没交集，聊不起来"))
    res.append(("·", "角色本字数：" + "、".join(f"{n} {w}" for n, w in words.items())))
    return res


def check_all(sc):
    res = check_crime(sc) + check_timelines(sc) + check_clues(sc) + check_books(sc)
    out, seen = [], set()
    for r in res:
        if r not in seen:
            seen.add(r)
            out.append(r)
    order = {"✘": 0, "⚠": 1}
    return sorted(out, key=lambda x: order.get(x[0], 2))


# ---------- 排版 ----------

def _doc(a5=False):
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    d = Document()
    s = d.sections[0]
    s.page_width, s.page_height = (Cm(14.8), Cm(21)) if a5 else (Cm(21), Cm(29.7))
    s.left_margin = s.right_margin = Cm(1.8 if a5 else 2.2)
    s.top_margin = s.bottom_margin = Cm(1.6 if a5 else 2)
    st = d.styles["Normal"]
    st.font.name, st.font.size = "Times New Roman", Pt(10.5 if a5 else 11)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
    for name in ("Title", "Heading 1", "Heading 2"):
        h = d.styles[name]
        h.font.name = "Times New Roman"
        h.font.color.rgb = None
        h.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "黑体")
    return d


def _md_into(d, text, skip_title=True):
    """把 markdown 风格的角色本写进 Word：# 标题、## 小节、列表、普通段落"""
    from docx.shared import Pt
    lines = text.splitlines()
    if skip_title and lines and lines[0].startswith("# "):
        lines = lines[1:]
    para = []

    def flush():
        if para:
            q = d.add_paragraph("".join(para))
            q.paragraph_format.first_line_indent = Pt(21)
            q.paragraph_format.line_spacing = 1.4
            para.clear()
    for line in lines:
        t = line.strip()
        if not t:
            flush()
            continue
        m = re.match(r"^(#{2,4})\s*(.+)$", t)
        if m:
            flush()
            d.add_heading(m[2], level=min(len(m[1]) - 1, 2))
        elif re.match(r"^(?:[-*·•]|\d+[.、)]|\d{1,2}[:：]\d{2})\s*", t):
            flush()
            q = d.add_paragraph(re.sub(r"^[-*·•]\s*", "· ", t))
            q.paragraph_format.left_indent = Pt(10)
            q.paragraph_format.space_after = Pt(2)
        else:
            para.append(t)
    flush()


def write_books(out_dir, sc, a5):
    files = []
    for n, t in sc["books"].items():
        d = _doc(a5)
        tt = d.add_paragraph(sc["name"], style="Title")
        tt.alignment = 1
        h = d.add_paragraph(f"{n} · 角色本")
        h.alignment = 1
        h.runs[0].bold = True
        if sc["info"].get(n):
            q = d.add_paragraph(sc["info"][n])
            q.alignment = 1
        q = d.add_paragraph("在主持人说可以之前，不要把本子给别人看")
        q.alignment = 1
        d.add_page_break()
        _md_into(d, t)
        f = hk.new_path(out_dir / f"角色本_{n}.docx")
        d.save(str(f))
        files.append(f)
    return files


def _cell_border(cell, style="dashed"):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tcPr = cell._tc.get_or_add_tcPr()
    b = OxmlElement("w:tcBorders")
    for side in ("top", "left", "bottom", "right"):
        e = OxmlElement(f"w:{side}")
        e.set(qn("w:val"), style)
        e.set(qn("w:sz"), "6")
        e.set(qn("w:color"), "999999")
        b.append(e)
    tcPr.append(b)


def write_cards(out, sc):
    """线索卡：A4 一页 2×4 张，虚线裁开；不印「指向谁」"""
    from docx.enum.table import WD_ROW_HEIGHT_RULE
    from docx.shared import Cm, Pt, RGBColor
    d = _doc()
    s = d.sections[0]
    s.left_margin = s.right_margin = Cm(1.2)
    s.top_margin = s.bottom_margin = Cm(1.2)
    clues = sc["clues"]
    per = 8
    for start in range(0, len(clues), per):
        if start:
            d.add_page_break()
        chunk = clues[start:start + per]
        rows = (len(chunk) + 1) // 2
        t = d.add_table(rows=rows, cols=2)
        for i, c in enumerate(chunk):
            cell = t.cell(i // 2, i % 2)
            _cell_border(cell)
            cell.width = Cm(9.3)
            p = cell.paragraphs[0]
            r = p.add_run(" · ".join(x for x in (c["no"], c["round"], c["place"]) if x))
            r.font.size, r.font.color.rgb = Pt(9), RGBColor(0x66, 0x66, 0x66)
            if c["title"]:
                q = cell.add_paragraph()
                q.alignment = 1
                rr = q.add_run(c["title"])
                rr.bold, rr.font.size = True, Pt(15)
            q = cell.add_paragraph(c["text"])
            q.paragraph_format.line_spacing = 1.3
            for r in q.runs:
                r.font.size = Pt(11)
        for row in t.rows:
            row.height = Cm(6.4)
            row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        for i in range(len(chunk), rows * 2):
            _cell_border(t.cell(i // 2, i % 2), "nil")
    d.save(str(out))


def _widths(t, cms):
    from docx.shared import Cm
    t.autofit = False
    for row in t.rows:
        for c, w in zip(row.cells, cms):
            c.width = Cm(w)


def write_host(out, sc, issues):
    d = _doc()
    tt = d.add_paragraph(sc["name"] + " · 主持人手册", style="Title")
    tt.alignment = 1
    d.add_paragraph("只给主持人看。")
    d.add_heading("真相", level=1)
    for k in ("凶手", "死者", "案发", "手法", "动机"):
        if sc["truth"][k]:
            q = d.add_paragraph()
            q.add_run(f"{k}：").bold = True
            q.add_run(sc["truth"][k])
    if sc["info"]:
        d.add_heading("角色", level=1)
        for n in sc["names"]:
            d.add_paragraph(f"· {n}：{sc['info'].get(n, '')}")
    d.add_heading("真实时间线", level=1)
    t = d.add_table(rows=1, cols=4)
    t.style = "Table Grid"
    for c, h in zip(t.rows[0].cells, ("时间", "谁", "地点", "做了什么")):
        c.text = h
        c.paragraphs[0].runs[0].bold = True
    for x in sorted(sc["timeline"], key=lambda x: x["s"]):
        r = t.add_row().cells
        r[0].text, r[1].text, r[2].text, r[3].text = span(x), "、".join(x["who"]), x["place"] or "", x["event"]
    _widths(t, (2.8, 4.5, 2.4, 6.9))
    d.add_heading("线索发放", level=1)
    t = d.add_table(rows=1, cols=5)
    t.style = "Table Grid"
    for c, h in zip(t.rows[0].cells, ("编号", "轮次", "地点", "线索", "指向")):
        c.text = h
        c.paragraphs[0].runs[0].bold = True
    for c in sorted(sc["clues"], key=lambda c: (c["round"], c["no"])):
        r = t.add_row().cells
        r[0].text, r[1].text, r[2].text = c["no"], c["round"], c["place"]
        r[3].text = (c["title"] + "：" if c["title"] else "") + c["text"]
        r[4].text = "、".join(c["to"]) + ("（关键）" if c["key"] else "")
    _widths(t, (1.3, 1.7, 1.8, 9.0, 2.8))
    bad = [m for lv, m in issues if lv in ("✘", "⚠")]
    if bad:
        d.add_heading("出本前还要改的（check 的结果）", level=1)
        for m in bad:
            d.add_paragraph("· " + m)
    d.save(str(out))


def write_xlsx(out, sc, issues):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    head = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="F8CBAD")
    wb = Workbook()
    ws = wb.active
    ws.title = "时间线"
    names = sc["names"]
    ws.append(["时间"] + names + ["来源"])
    rows = []
    for x in sc["timeline"]:
        rows.append((x["s"], x, "设定"))
    for n, ents in sc["btl"].items():
        for x in ents:
            rows.append((x["s"], x, f"{n}的角色本" + ("（对外说法）" if x["lie"] else "")))
    bad_lines = {m for lv, m in issues if lv == "✘"}
    for _, x, src in sorted(rows, key=lambda r: (r[0], r[2] != "设定")):
        cells = [span(x)] + [(f"@{x['place']} " if x["place"] else "") + x["event"] if n in x["who"] else "" for n in names] + [src]
        ws.append(cells)
        if any(span(x) in m and (x["place"] or "") in m and any(n in m for n in x["who"]) for m in bad_lines):
            for c in ws[ws.max_row]:
                c.fill = red
    ws.column_dimensions["A"].width = 13
    for i in range(len(names)):
        ws.column_dimensions[chr(66 + i) if i < 25 else "Z"].width = 24
    ws.column_dimensions[chr(66 + len(names)) if len(names) < 25 else "Z"].width = 18
    w2 = wb.create_sheet("线索")
    w2.append(["编号", "轮次", "地点", "名称", "内容", "指向", "关键"])
    for c in sc["clues"]:
        w2.append([c["no"], c["round"], c["place"], c["title"], c["text"], "、".join(c["to"]), "✔" if c["key"] else ""])
    for col, w in zip("ABCDEFG", (7, 9, 10, 14, 50, 12, 6)):
        w2.column_dimensions[col].width = w
    w3 = wb.create_sheet("角色")
    w3.append(["角色", "角色本字数", "和平均比", "被别人的本提到", "指向他/她的线索", "是凶手"])
    for i, n in enumerate(names, start=2):
        t = sc["books"].get(n, "")
        w3.append([n, count(t), f"=IF(AVERAGE($B$2:$B${len(names) + 1})=0,\"\",B{i}/AVERAGE($B$2:$B${len(names) + 1}))",
                   sum(b.count(n) for m, b in sc["books"].items() if m != n), sum(n in c["to"] for c in sc["clues"]),
                   "✔" if n == sc["truth"]["凶手"] else ""])
        w3.cell(i, 3).number_format = "0%"
    for col, w in zip("ABCDEF", (12, 12, 10, 14, 16, 8)):
        w3.column_dimensions[col].width = w
    w4 = wb.create_sheet("检查")
    w4.append(["", "问题"])
    for lv, m in issues:
        w4.append([lv, m])
    w4.column_dimensions["B"].width = 110
    for sh in (ws, w2, w3, w4):
        for c in sh[1]:
            c.font, c.fill = Font(bold=True), head
        sh.freeze_panes = "A2"
        for row in sh.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(out)


# ---------- 命令 ----------

def safe_name(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s)[:30] or "新剧本"


def show(res):
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")


def cmd_new(a):
    roles = [x for x in re.split(r"[,，、\s]+", a.roles or "") if x] or [f"角色{i}" for i in range(1, a.players + 1)]
    root = Path(a.out).expanduser() if a.out else Path.cwd() / safe_name(a.name)
    if (root / "设定.md").exists():
        raise hk.UserError(f"{root} 里已经有设定.md，换个名字或者 --out 换文件夹")
    (root / "角色").mkdir(parents=True, exist_ok=True)
    killer = a.killer or roles[0]
    (root / "设定.md").write_text(SETTING.format(
        name=a.name, n=len(roles), killer=killer, roles="\n".join(f"- {r}：（性别，年龄，身份，和死者的关系）" for r in roles),
        timeline="\n".join(f"21:00-21:30 {r} @（地点） （做了什么）" for r in roles)), encoding="utf-8")
    for r in roles:
        f = root / "角色" / f"{r}.md"
        if not f.exists():
            lie = "你是凶手：真实的行动写在这里，对别人的说法另起一行写「对别人你要说：……」" if r == killer else "你不是凶手，照实写"
            f.write_text(BOOK.format(name=r, lie=lie), encoding="utf-8")
    print(f"剧本文件夹：{root}")
    print(f"  设定.md：真相（凶手 {killer}）、角色、真实时间线、线索，只给主持人看")
    print(f"  角色/：{len(roles)} 个角色本（{'、'.join(roles)}），每本有人物介绍、你的故事、时间线、你的秘密、你的任务")
    print(f"写好以后：check {root.name}（查问题）　print {root.name}（出角色本、线索卡、主持人手册 Word 和时间线 Excel）")
    return 0


def cmd_sample(a):
    root = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "示例剧本_雪夜山庄")
    (root / "角色").mkdir(parents=True)
    (root / "设定.md").write_text(SAMPLE_SETTING, encoding="utf-8")
    for n, t in SAMPLE_BOOKS.items():
        (root / "角色" / f"{n}.md").write_text(t, encoding="utf-8")
    print(f"示例剧本：{root}（4 人本，故意留了几处毛病：角色本之间时间对不上、有个嫌疑人没有干扰线索、一条线索剧透、一个角色本太短）")
    print(f"接着跑：check {root.name}")
    return 0


def cmd_check(a):
    sc = load_script(a.script)
    print(f"检查《{sc['name']}》：{len(sc['names'])} 个角色、{len(sc['books'])} 个角色本、时间线 {len(sc['timeline'])} 条、线索 {len(sc['clues'])} 条"
          + (f"，凶手 {sc['truth']['凶手']}" if sc["truth"]["凶手"] else ""))
    show(check_all(sc))
    print("\n这些是按格式和规则对出来的问题；推理是不是严密、故事好不好玩，还要找人试玩（内测）。")
    return 0


def cmd_print(a):
    sc = load_script(a.script)
    issues = check_all(sc)
    out_dir = Path(a.out).expanduser() if a.out else sc["root"] / "打印"
    out_dir.mkdir(parents=True, exist_ok=True)
    files = write_books(out_dir, sc, a.a5) if sc["books"] else []
    if sc["clues"]:
        f = hk.new_path(out_dir / "线索卡.docx")
        write_cards(f, sc)
        files.append(f)
    f = hk.new_path(out_dir / "主持人手册.docx")
    write_host(f, sc, issues)
    files.append(f)
    f = hk.new_path(out_dir / "时间线.xlsx")
    write_xlsx(f, sc, issues)
    files.append(f)
    print(f"出好了，在 {out_dir}：")
    for f in files:
        print(f"  {f.name}")
    print("角色本第一页是封面（角色名），" + ("A5 大小，" if a.a5 else "A4 大小（--a5 改成 A5 小本），") + "线索卡一页 8 张，沿虚线裁开，卡上不印「指向谁」。")
    nb = sum(1 for lv, _ in issues if lv == "✘")
    if nb:
        print(f"注意：check 还有 {nb} 个 ✘ 没改，已写在主持人手册最后，改好再出一次。")
    return 0


def doctor():
    import docx
    import openpyxl
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}，openpyxl {openpyxl.__version__}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="sm.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("new", help="新建剧本文件夹：设定（真相、时间线、线索）和每个人的角色本")
    c.add_argument("name")
    c.add_argument("--roles", help="角色名，逗号分开")
    c.add_argument("--players", type=int, default=6)
    c.add_argument("--killer", help="凶手是谁，默认第一个角色")
    c.add_argument("--out")
    c = s.add_parser("sample", help="出一个 4 人示例剧本（故意带几处毛病）")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查剧本")
    c.add_argument("script", help="剧本文件夹")
    c = s.add_parser("print", help="出角色本、线索卡、主持人手册 Word 和时间线 Excel")
    c.add_argument("script")
    c.add_argument("--a5", action="store_true", help="角色本用 A5 小本")
    c.add_argument("--out")
    return hk.run(p, {"new": cmd_new, "sample": cmd_sample, "check": cmd_check, "print": cmd_print}, argv)


if __name__ == "__main__":
    sys.exit(main())
