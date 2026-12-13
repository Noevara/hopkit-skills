"""续写·扩写：比对原文和续写（扩写）稿，核对字数够不够、重复的句子和车轱辘话、照抄原文、新冒出来的人名、和人物设定对不上的性别年龄、人称视角变了、句子长短和对话比例跟原文差太多、AI 腔、引号不配对、结尾没写完、没填的占位符。"""
from __future__ import annotations

import re
from collections import Counter

import hk_route as hk

SURNAME = ("王李张刘陈杨黄赵吴周徐孙马朱胡郭何高林罗郑梁谢宋唐许韩冯邓曹彭曾肖田董袁潘于蒋蔡余杜叶程苏魏吕丁任沈姚卢姜崔钟谭陆汪范金石廖贾夏韦付方白邹孟熊秦邱江尹薛闫段雷侯龙史陶黎贺顾毛郝龚邵万钱严覃武戴莫孔向汤"
           "常温康施文牛樊葛邢安齐易乔伍庞颜倪庄聂章鲁岳翟殷詹申欧耿关兰焦俞左柳甘祝包宁尚符舒阮柯纪梅童凌毕单季裴霍涂成苗谷盛曲翁冉骆蓝路游辛靳管柴蒙鲍华喻祁蒲房滕屈饶解牟艾尤阳时穆农司卓古吉缪简车项连芦麦褚娄窦戚岑景党宫费卜冷晏席卫米柏宗瞿桂全佟应臧闵苟邬边卞姬师和仇栾隋商刁沙荣巫寇桑郎甄丛仲虞敖巩明佘池查麻苑迟邝")
VERB = r"(?:说|道|问|答|笑|喊|叫|想|看|走|站|坐|点头|摇头|皱眉|叹|低声|轻声|回头|转身|愣|心想|看着|望着|拿起|推开|伸手|开口)"
AI_TONE = ("总而言之", "综上所述", "值得一提的是", "不禁", "仿佛.{1,12}一般", "心中五味杂陈", "嘴角(?:微微)?上扬", "闪过一丝",
           "一丝不易察觉", "心中暗想", "深吸一口气", "缓缓(?:说道|开口)", "空气(?:仿佛)?凝固", "时间仿佛静止", "命运的齿轮", "这一刻",
           "他知道", "她知道", "从未有过的", "前所未有的", "无法言喻", "难以言喻", "不由得", "与此同时", "然而，", "在这个.{1,6}的世界里")
PLACE = re.compile(r"×{2,}|[xX]{3,}|_{3,}|某某|【待[^】]{0,10}】|（待补充）|\(待补充\)|TODO|TBD|此处(?:省略|待写)", re.I)
END_P = "。！？!?…」”』）)~～—"


def chars(s):
    return len(re.sub(r"\s", "", s or ""))


def han(s):
    return len(re.findall(r"[一-鿿]", s or ""))


def sentences(s):
    return [x.strip() for x in re.split(r"(?<=[。！？!?…])(?![”」』])|(?<=[。！？!?…][”」』])|\n", s or "") if x.strip()]


def clauses(s):
    return [x.strip() for x in re.split(r"[，,。！？!?；;…\n]", s or "") if x.strip()]


def narr(s):
    """去掉引号里的对话，剩下叙述"""
    return re.sub(r"[「“\"『][^」”\"』]*[」”\"』]", "", s or "")


def key(s):
    return re.sub(r"[^一-鿿A-Za-z0-9]", "", s)


def paras(s):
    return [x.strip() for x in re.split(r"\n\s*\n|\n", s or "") if x.strip()]


def stats(t):
    ss = [x for x in sentences(t) if han(x) >= 2]
    dlg = sum(chars(m) for m in re.findall(r"[「“\"『][^」”\"』]*[」”\"』]", t))
    n = chars(t) or 1
    ps = paras(t)
    return {
        "字数": chars(t),
        "句子": len(ss),
        "平均句长": (sum(han(x) for x in ss) / len(ss)) if ss else 0,
        "对话占比": dlg / n,
        "平均段长": (sum(chars(p) for p in ps) / len(ps)) if ps else 0,
        "第一人称": len(re.findall(r"我(?!们)", narr(t))) / (chars(narr(t)) or 1) * 1000,
        "感叹号": len(re.findall(r"[!！]", t)) / n * 1000,
    }


def names(t):
    """从文本里猜人名：常见姓 + 一两个字，后面跟着说、道、问这类动作，或者在「：」「，」前面；也认「小X」「老X」「阿X」"""
    found = Counter()
    for m in re.finditer(rf"([{SURNAME}][一-鿿]{{1,2}}?|[小老阿][一-鿿])(?={VERB}|[，：:]“|[，：:]「|的(?:手|脸|眼|声音|话))", t):
        found[m[1]] += 1
    for m in re.finditer(r"[「“]([^」”]{0,40})[」”]\s*([一-鿿]{2,3}?)(?:说|道|问)", t):
        if m[2][0] in SURNAME or m[2][0] in "小老阿":
            found[m[2]] += 1
    bad = {"小时", "小心", "小说", "老师", "老板", "老人", "阿姨", "小姐", "王子", "高兴", "方向", "时候", "白天", "明天", "常常", "安静", "江湖", "林间",
           "向前", "向后", "向外", "张开", "张望", "关上", "关门", "和他", "和她", "和我", "于是", "成了", "成为", "全身", "全都", "明白", "单独", "连忙",
           "简直", "路上", "时间", "方才", "毛巾", "金色", "石头", "冷冷", "冷笑", "温柔", "宁可", "米饭", "包里", "包括", "周围", "左右", "左手", "司机"}
    return Counter({k: v for k, v in found.items() if k not in bad})


def read_setting(text):
    """人物设定：一行一个「人物：张三，男，28 岁，医生」或者「张三：男，28 岁」；其余「键：值」当设定记下来"""
    people, other = {}, {}
    for line in (text or "").splitlines():
        s = re.sub(r"^[-*•#\s]+", "", line.strip())
        m = re.match(r"^(?:人物|角色|主角|配角)?\s*[:：]?\s*([一-鿿]{2,4})\s*[:：（(，,]\s*(.+)$", s)
        if m and re.search(r"[男女]|\d+\s*岁|岁", m[2]):
            p = people.setdefault(m[1], {})
            g = re.search(r"(?<![少美])([男女])(?:性|生|孩|人)?(?![人孩友朋])|([男女])(?=[，,、\s）)]|$)", m[2])
            if g:
                p["性别"] = g[1] or g[2]
            a = re.search(r"(\d+)\s*岁", m[2])
            if a:
                p["年龄"] = int(a[1])
            p["其他"] = m[2]
            continue
        m = re.match(r"^([一-鿿]{2,6})\s*[:：]\s*(.+)$", s)
        if m:
            other[m[1]] = m[2]
    return people, other


def check(orig, new, target=None, mode="续写", setting=None):
    out = []
    so, sn = stats(orig), stats(new)
    n = sn["字数"]
    if mode == "扩写":
        if target and n < target * 0.9:
            out.append(("✘", f"扩写后 {n} 字，目标 {target} 字，还差 {target - n} 字", "加细节、场景、对话，不要靠重复的话凑字数"))
        elif target and n > target * 1.15:
            out.append(("提醒", f"扩写后 {n} 字，比目标 {target} 字多了 {n - target} 字", "删掉重复和空泛的句子"))
        if n <= so["字数"]:
            out.append(("✘", f"扩写稿 {n} 字，不比原文 {so['字数']} 字长", "扩写要在原文基础上加内容"))
        miss = []
        for x in sentences(orig):
            k = key(x)
            if len(k) < 8:
                continue
            gs = {k[i:i + 3] for i in range(len(k) - 2)}
            nk = key(new)
            if sum(1 for g in gs if g in nk) / len(gs) < 0.35:
                miss.append(x)
        if miss:
            out.append(("提醒", f"原文有 {len(miss)} 句的意思在扩写稿里找不到：「{miss[0][:18]}…」", "扩写要保留原文的情节和要点，核对是不是漏了或改了"))
        nums_o = set(re.findall(r"\d+(?:\.\d+)?", orig))
        extra = [x for x in dict.fromkeys(re.findall(r"\d+(?:\.\d+)?", new)) if x not in nums_o and len(x) > 1]
        if extra:
            out.append(("提醒", f"扩写稿里有原文没有的数字：{'、'.join(extra[:6])}", "作文、报告扩写时别编数据，核对一下出处"))
    else:
        if target and n < target * 0.9:
            out.append(("✘", f"续写 {n} 字，目标 {target} 字，还差 {target - n} 字", "接着写情节，不要靠重复的话凑字数"))
        elif target and n > target * 1.15:
            out.append(("提醒", f"续写 {n} 字，比目标 {target} 字多了 {n - target} 字", "删掉拖沓的描写"))
        ok = {key(x) for x in sentences(orig) if len(key(x)) >= 10}
        copied = [x for x in sentences(new) if key(x) in ok]
        if copied:
            out.append(("提醒", f"有 {len(copied)} 句和原文一模一样：「{copied[0][:18]}」", "续写从原文结尾往下写，不要把原文再抄一遍"))
        if orig.strip() and new.strip():
            tail = key(orig)[-30:]
            if tail and tail in key(new)[:200]:
                out.append(("提醒", "续写的开头把原文最后一段又写了一遍", "从原文停下的地方接着写"))
    seen, rep = set(), []
    for x in clauses(new):
        k = key(x)
        if len(k) >= 6:
            if k in seen and x not in rep:
                rep.append(x)
            seen.add(k)
    if rep:
        out.append(("✘", f"有 {len(rep)} 句重复：「{rep[0][:18]}」", "同一句写了两遍，删掉或者换个写法"))
    k = key(new)
    grams = Counter(k[i:i + 6] for i in range(len(k) - 5))
    lim = max(3, n // 600 + 2)
    loop = [g for g, c in grams.most_common(30) if c >= lim and not re.fullmatch(r"[A-Za-z0-9]+", g)]
    loop = [g for i, g in enumerate(loop) if not any(g[1:] in h or g[:-1] in h for h in loop[:i])]
    if loop:
        out.append(("提醒", f"这些说法反复出现：{'、'.join(loop[:4])}", "车轱辘话会让人觉得在凑字数，换个说法或者删掉几处"))
    if orig.strip():
        no, nn = names(orig), names(new)
        fresh = [x for x, c in nn.most_common() if x not in no and not any(x in y or y in x for y in no) and x not in orig]
        if setting:
            fresh = [x for x in fresh if x not in setting[0] and x not in str(setting[1])]
        if fresh:
            out.append(("提醒", f"续写里出现了原文没有的人物：{'、'.join(fresh[:5])}", "是新加的角色就在第一次出场时交代一下身份；是原来的人就改回原来的名字"))
        if so["字数"] >= 200 and n >= 200:
            if so["第一人称"] > 8 and sn["第一人称"] < so["第一人称"] * 0.3:
                out.append(("提醒", "原文是第一人称「我」，续写里「我」少了很多", "人称视角要和原文一致"))
            elif so["第一人称"] < 2 and sn["第一人称"] > 10:
                out.append(("提醒", "原文是第三人称，续写里「我」突然多了（对话里的除外）", "核对是不是视角变了"))
            if so["平均句长"] and abs(sn["平均句长"] - so["平均句长"]) / so["平均句长"] > 0.45:
                out.append(("提醒", f"句子长短和原文差得多：原文平均 {so['平均句长']:.0f} 字一句，这里 {sn['平均句长']:.0f} 字",
                            "原文短句多就多用短句，原文长句多就别切得太碎"))
            if so["对话占比"] > 0.15 and sn["对话占比"] < so["对话占比"] * 0.3:
                out.append(("提醒", f"原文对话占 {so['对话占比']:.0%}，续写只有 {sn['对话占比']:.0%}", "原文靠对话推情节的，续写也多用对话"))
            elif so["对话占比"] < 0.05 and sn["对话占比"] > 0.3:
                out.append(("提醒", f"原文几乎没有对话，续写对话占了 {sn['对话占比']:.0%}", "风格要和原文接得上"))
    if setting:
        people, _ = setting
        for nm, p in people.items():
            for sent in sentences(new):
                if nm not in sent:
                    continue
                others = [x for x in people if x != nm and x in sent]
                g = p.get("性别")
                if g and not others:
                    after = sent[sent.index(nm) + len(nm):]
                    wrong = "她" if g == "男" else "他"
                    right = "他" if g == "男" else "她"
                    if wrong in after[:20] and right not in after[:20] and not re.search(r"[「“]", after[:20]):
                        out.append(("提醒", f"{nm}设定是{g}的，这句用了「{wrong}」：「{sent[:20]}」", "核对代词"))
                        break
                a = p.get("年龄")
                m = re.search(rf"{nm}[^。！？]{{0,12}}?(\d+)\s*岁", sent)
                if a and m and abs(int(m[1]) - a) > 1:
                    out.append(("✘", f"{nm}设定是 {a} 岁，这里写成了 {m[1]} 岁", "和设定对齐"))
                    break
    hit = []
    for pat in AI_TONE:
        c = len(re.findall(pat, new))
        if c:
            hit.append((re.findall(pat, new)[0], c))
    hit.sort(key=lambda x: -x[1])
    if sum(c for _, c in hit) >= max(3, n // 800):
        out.append(("提醒", f"AI 腔比较重：{'、'.join(f'{w}×{c}' if c > 1 else w for w, c in hit[:6])}", "换成具体的动作和细节；去 AI 味可以用 hopkit-de-aigc"))
    for a, b in (("「", "」"), ("“", "”"), ("『", "』"), ("（", "）")):
        if new.count(a) != new.count(b):
            out.append(("提醒", f"「{a}」有 {new.count(a)} 个，「{b}」有 {new.count(b)} 个", "引号、括号没配对，找一下漏了哪个"))
            break
    t = new.rstrip()
    if t and t[-1] not in END_P and not t.endswith("完"):
        out.append(("提醒", f"结尾停在「{t[-12:]}」", "像是没写完，补完最后一句"))
    ph = sorted({m[0] for m in PLACE.finditer(new)})
    if ph:
        out.append(("✘", f"还有没填的地方：{'、'.join(ph[:5])}", ""))
    return out, so, sn
