"""宝宝起名：读音（声调、拗口、多音字）、谐音、生僻字、重名多、避讳字，按古籍名句出候选名。"""
from __future__ import annotations

import random
import re

import hk_route as hk
from name_corpus import CORPUS, GOOD

COMPOUND = ("欧阳", "司马", "诸葛", "上官", "东方", "皇甫", "尉迟", "公孙", "慕容", "令狐", "夏侯", "长孙", "宇文",
            "端木", "司徒", "澹台", "独孤", "万俟", "南宫", "西门", "轩辕", "闻人", "呼延", "百里", "东郭", "钟离", "申屠")
# 姓氏读音和一般读法不一样的
SURNAME_PY = {"单": "shan4", "曾": "zeng1", "解": "xie4", "仇": "qiu2", "朴": "piao2", "区": "ou1", "查": "zha1",
              "盖": "ge3", "繁": "po2", "召": "shao4", "覃": "qin2", "秘": "bi4", "种": "chong2", "员": "yun4",
              "缪": "miao4", "翟": "zhai2", "柏": "bai3", "华": "hua4", "任": "ren2", "纪": "ji3", "燕": "yan1",
              "葛": "ge3", "曲": "qu1", "宁": "ning4", "牟": "mou2", "尉迟": "yu4 chi2", "万俟": "mo4 qi2",
              "长孙": "zhang3 sun1", "黑": "he4", "沈": "shen3", "薄": "bo2", "过": "guo1", "句": "gou1",
              "乐": "yue4", "隗": "wei3", "那": "na1", "能": "nai4", "折": "she2", "冼": "xian3", "阚": "kan4"}
# 连读起来像这些词的要避开（不带声调比）
BAD = {"du zi teng": "肚子疼", "fan tong": "饭桶", "shi zhen xiang": "屎真香", "wu liao": "无聊", "zao gao": "糟糕",
       "si wang": "死亡", "shi bai": "失败", "bai chi": "白痴", "sha gua": "傻瓜", "ben dan": "笨蛋", "wang ba": "王八",
       "hu tu": "糊涂", "mei qian": "没钱", "pin qiong": "贫穷", "jian ren": "贱人", "bing du": "病毒", "tong ku": "痛苦",
       "bei ju": "悲剧", "fei wu": "废物", "li hun": "离婚", "wu neng": "无能", "zhu tou": "猪头", "gou shi": "狗屎",
       "sha bi": "傻×", "yang wei": "阳痿", "gui zi": "鬼子", "ji nv": "妓女", "xiao san": "小三", "si le": "死了",
       "dan teng": "蛋疼", "sha zi": "傻子", "you du": "有毒", "pi gu": "屁股", "shi ti": "尸体", "bi ti": "鼻涕",
       "zhu ba jie": "猪八戒", "wu gui": "乌龟", "chu nv": "处女", "bao zha": "爆炸"}
# 不算难听，但容易被起外号
MILD = {"lao gong": "老公", "lao po": "老婆", "hou zi": "猴子", "ya tou": "丫头", "tu zi": "兔子", "mei you": "没有",
        "ku zi": "裤子", "gan bei": "干杯", "he shang": "和尚", "chi fan": "吃饭", "ma ma": "妈妈", "ba ba": "爸爸",
        "ye ye": "爷爷", "nai nai": "奶奶", "wu ming": "无名", "lao shi": "老师", "bu zhi": "不知", "mei mei": "妹妹",
        "ge ge": "哥哥", "jie jie": "姐姐", "di di": "弟弟", "xiao hai": "小孩", "da ren": "大人"}
INITIALS = ("SB", "SM", "NB", "TM", "TMD", "CNM", "WC", "BT", "MB", "NC", "JJ", "PP", "DJ", "GG")
POPULAR = set("子轩 梓涵 浩宇 一诺 欣怡 雨泽 梓轩 子涵 宇轩 浩然 依诺 雨桐 若汐 沐宸 梓萱 诗涵 欣妍 思彤 可馨 俊杰 子墨 梓睿 "
              "皓轩 宇航 子豪 雨萱 梓豪 一鸣 浩轩 宇泽 奕辰 沐阳 思涵 紫涵 雨涵 梓琪 语桐 安琪 欣然 梦琪 佳怡 子怡 "
              "博文 博涵 嘉怡 嘉懿 芷若 晨曦 若曦 诗琪 一一 依依 宸宇 宇辰 浩宇 子睿 俊熙 梓晨 沐晨".split())
FAMOUS = {"琼瑶": "琼瑶", "子怡": "章子怡", "思聪": "王思聪", "志玲": "林志玲", "若曦": "若曦（电视剧角色）",
          "李白": "李白", "杜甫": "杜甫", "王维": "王维", "鲁迅": "鲁迅", "王菲": "王菲", "冰冰": "范冰冰", "刘备": "刘备",
          "关羽": "关羽", "张飞": "张飞", "曹操": "曹操", "孙权": "孙权", "周瑜": "周瑜", "诸葛亮": "诸葛亮", "宋江": "宋江",
          "黛玉": "林黛玉", "宝玉": "贾宝玉", "宝钗": "薛宝钗", "李娜": "李娜", "刘翔": "刘翔", "姚明": "姚明"}
# 名字里常见、别人真会读错的多音字（明、青这种另一个读音几乎不用的不提醒）
POLY = set("乐行朝长重会和盛参传调还降便差冲曾单解召茜柏藏都觉奇省识数率相兴种弹载量那华区查盖朴翟莎蔓泊好少中为正骑"
           "将几禅缪员覃秘仇繁宿厦供折尽露薄晟颀乾荷舍俞缘")
DYN = {"张九龄": "唐", "王维": "唐", "张若虚": "唐", "李白": "唐", "杜甫": "唐", "王昌龄": "唐", "王之涣": "唐", "王湾": "唐",
       "崔颢": "唐", "孟郊": "唐", "王勃": "唐", "陶渊明": "东晋", "诸葛亮": "三国", "苏轼": "北宋", "王安石": "北宋",
       "范仲淹": "北宋", "朱熹": "南宋", "杨万里": "南宋", "陆游": "南宋", "郑燮": "清"}


def split(full, surname=None):
    full = full.strip()
    if surname:
        if not full.startswith(surname):
            raise hk.UserError(f"「{full}」不是姓{surname}")
        return surname, full[len(surname):]
    for c in COMPOUND:
        if full.startswith(c) and len(full) > 2:
            return c, full[2:]
    return full[:1], full[1:]


def pys(surname, given):
    from pypinyin import Style, pinyin
    out = SURNAME_PY.get(surname, "").split() or [x[0] for x in pinyin(surname, style=Style.TONE3, neutral_tone_with_five=True)]
    multi = []
    for c in given:
        alts = pinyin(c, style=Style.TONE3, heteronym=True, neutral_tone_with_five=True)[0]
        first = pinyin(c, style=Style.TONE3, neutral_tone_with_five=True)[0][0]
        if first.endswith("5"):
            first = next((x for x in alts if not x.endswith("5")), first)
        out.append(first)
        if c in POLY and len({re.sub(r"\d", "", a) for a in alts}) > 1:
            multi.append((c, [a for a in alts if a[-1] != "5"][:3] or alts[:3]))
    return out, multi


def tone_of(p):
    m = re.search(r"\d", p)
    return int(m[0]) if m else 5


def bare(p):
    return re.sub(r"\d", "", p)


def mark(p):
    """zhang1 -> zhāng"""
    from pypinyin.contrib.tone_convert import to_tone
    return to_tone(p)


def gb_level(c):
    try:
        c.encode("gb2312")
        return 0
    except UnicodeEncodeError:
        pass
    try:
        c.encode("gbk")
        return 1
    except UnicodeEncodeError:
        return 2


SM = re.compile(r"^(zh|ch|sh|[bpmfdtnlgkhjqxrzcsyw])?(.*)$")


def check(full, surname=None, gender=None, avoid="", gen=None, gen_pos=None):
    """返回 (信息, 问题列表)；问题：(级别, 说明)"""
    s, g = split(full, surname)
    out = []
    if not g:
        return {}, [("✘", "只有姓没有名")]
    py, multi = pys(s, g)
    tones = [tone_of(p) for p in py]
    sp = len(py) - len(g)
    info = {"姓": s, "名": g, "拼音": " ".join(mark(p) for p in py), "声调": "".join(map(str, tones))}
    for c in g:
        lv = gb_level(c)
        if lv == 2:
            out.append(("✘", f"「{c}」很生僻，很多系统打不出来（户口、银行、学籍、机票可能都要手写或用同音字）"))
        elif lv == 1:
            out.append(("提醒", f"「{c}」不太常见，个别老系统可能打不出来，上户口前先在当地派出所系统里试一下"))
    for c, alts in multi:
        out.append(("提醒", f"「{c}」是多音字（{'、'.join(mark(a) for a in alts)}），别人可能读错，上户口时确认读音"))
    for c in set(avoid) & set(s + g):
        if c in g:
            out.append(("✘", f"「{c}」和要避开的字（长辈名字等）重了"))
    if gen:
        pos = g.find(gen)
        if pos < 0:
            out.append(("✘", f"没有用字辈「{gen}」"))
        elif gen_pos and pos != gen_pos - 1:
            out.append(("提醒", f"字辈「{gen}」放在了第 {pos + 1} 个字，家里定的是第 {gen_pos} 个"))
    if len(set(tones)) == 1 and len(tones) >= 3:
        out.append(("提醒", f"三个字都是第 {tones[0]} 声，读起来平，没有起伏"))
    elif len(tones) >= 3 and all(t in (3, 4) for t in tones):
        out.append(("提醒", "全是仄声（三声、四声），读起来有点重，最后一个字用一声或二声更响亮"))
    if len(tones) >= 2 and tones[-1] == 3 and tones[-2] == 3:
        out.append(("提醒", "最后两个字都是三声，连读时前一个会变成二声"))
    for i in range(len(py) - 1):
        a, b = SM.match(bare(py[i])), SM.match(bare(py[i + 1]))
        if bare(py[i]) == bare(py[i + 1]) and (s + g)[i] != (s + g)[i + 1]:
            out.append(("提醒", f"「{(s + g)[i]}{(s + g)[i + 1]}」读音一样（{bare(py[i])}），连读不清楚"))
        elif a[1] and a[1] == b[1] and a[1] in ("zh", "ch", "sh", "z", "c", "s", "j", "q", "x", "l", "n", "r"):
            out.append(("提醒", f"「{(s + g)[i]}{(s + g)[i + 1]}」声母都是 {a[1]}，有点绕口"))
        elif a[2] and a[2] == b[2] and len(a[2]) >= 2 and tones[i] == tones[i + 1]:
            out.append(("提醒", f"「{(s + g)[i]}{(s + g)[i + 1]}」韵母、声调都一样，读起来像绕口令"))
    words = [bare(p) for p in py]
    for n in (2, 3):
        for i in range(len(words) - n + 1):
            key = " ".join(words[i:i + n])
            if key in BAD:
                out.append(("✘", f"「{(s + g)[i:i + n]}」念起来像「{BAD[key]}」"))
            elif key in MILD:
                out.append(("提醒", f"「{(s + g)[i:i + n]}」念起来像「{MILD[key]}」，可能被起外号"))
    ini = "".join(w[0].upper() for w in words)
    gini = "".join(w[0].upper() for w in words[sp:]) if len(words) > sp else ""
    for x in (ini, gini):
        if x in INITIALS:
            out.append(("提醒", f"拼音首字母是 {x}，同学可能拿来开玩笑"))
            break
    if g in POPULAR:
        out.append(("提醒", f"「{g}」这几年很多人叫，班上可能有同名的"))
    if gender in ("男", "女"):
        lean = [GOOD.get(c) for c in g]
        opp = "f" if gender == "男" else "m"
        if lean and all(x == opp for x in lean if x) and any(lean):
            out.append(("提醒", f"「{g}」更常见于{'女' if gender == '男' else '男'}孩的名字"))
    if g in FAMOUS or s + g in FAMOUS:
        out.append(("提醒", f"和名人「{FAMOUS.get(g) or FAMOUS.get(s + g)}」重名，别人一听就会联想到"))
    if len(g) == 2 and g[0] == g[1]:
        out.append(("提醒", "叠字名显得亲切，像小名；正式场合不够庄重，可以当小名用"))
    return info, out


def sentences():
    for src, text in CORPUS:
        for sent in re.split(r"[。！？；]", text):
            if sent.strip():
                yield src, sent.strip() + "。"


def label(src):
    parts = src.split("·")
    if parts[0] in DYN:
        return f"{DYN[parts[0]]}·{parts[0]}《{'·'.join(parts[1:])}》"
    return f"《{src}》"


def src_ok(src, want):
    if not want:
        return True
    head = src.split("·")[0]
    for w in want:
        if w in ("唐", "唐诗") and DYN.get(head) == "唐":
            return True
        if w in ("宋", "宋词", "宋诗") and DYN.get(head, "").endswith("宋"):
            return True
        if head == w or head.startswith(w) or w in src:
            return True
    return False


def source_of(g):
    """名字里的字按顺序出现在同一句里的出处"""
    for src, sent in sentences():
        k = 0
        for c in sent:
            if k < len(g) and c == g[k]:
                k += 1
        if k == len(g):
            return src, sent
    return None


def score(issues, like, g):
    sc = 100
    for lv, msg in issues:
        if lv == "✘":
            return None
        if "很多人叫" in msg:
            sc -= 15
        elif "更常见于" in msg:
            sc -= 30
        elif "多音字" in msg:
            sc -= 6
        elif "不太常见" in msg:
            sc -= 10
        else:
            sc -= 8
    sc += 10 * len(set(like) & set(g))
    return sc


def pick(surname, gender=None, want=(), like="", avoid="", gen=None, gen_pos=None, single=False, n=20, seed=None):
    rng = random.Random(seed if seed is not None else surname + (gender or "") + "".join(want))
    pool = {}
    for src, sent in sentences():
        if not src_ok(src, want):
            continue
        cs = [(i, c) for i, c in enumerate(sent) if c in GOOD and c not in avoid and c not in surname]
        if single:
            pairs = [(c,) for _, c in cs]
        elif gen:
            pairs = [((gen, c) if (gen_pos or 1) == 1 else (c, gen)) for _, c in cs if c != gen]
        else:
            pairs = [(a, b) for k, (i, a) in enumerate(cs) for j, b in cs[k + 1:] if a != b and j - i <= 6 and b != "子"]
        for p in pairs:
            g = "".join(p)
            if g in pool:
                continue
            if gender == "男" and all(GOOD.get(c) == "f" for c in p if c in GOOD):
                continue
            if gender == "女" and all(GOOD.get(c) == "m" for c in p if c in GOOD):
                continue
            pool[g] = (src, sent)
    out = []
    for g, (src, sent) in pool.items():
        info, issues = check(surname + g, surname, gender, avoid, gen, gen_pos)
        sc = score(issues, like, g)
        if sc is None:
            continue
        clause = next((x for x in re.split(r"[，、：]", sent) if all(c in x for c in g)), "")
        if clause:
            sc += 6
            if g in clause:
                sc += 4
        out.append((sc + rng.random() * 12, g, info, issues, src, sent))
    out.sort(key=lambda x: -x[0])
    seen, res = {}, []
    for row in out:
        k = (row[1].replace(gen, "", 1) or row[1])[-1] if gen else row[1][-1]
        if seen.get(k, 0) >= 2:
            continue
        seen[k] = seen.get(k, 0) + 1
        res.append(row)
        if len(res) >= n:
            break
    return res, len(pool)
