"""小红书文案：拆笔记（标题、正文、话题），核对标题字数、正文长度、话题、emoji、广告法极限词、功效用语、站外导流、诱导互动、合作没标注。"""
from __future__ import annotations

import re

import hk_route as hk

TITLE_MAX = 20
BODY_MAX = 1000
EMOJI = re.compile(r"[0-9#*]\u20e3|[\U0001F000-\U0001FAFF☀-➿⬀-⯿←-⇿〰〽㊗㊙]|\[[^\[\]\s]{1,6}R\]")
INVISIBLE = re.compile(r"[︎️‍\U0001F3FB-\U0001F3FF]")
TAG = re.compile(r"#([^\s#\[\]]{1,30})(?:\[话题\])?#?")
PLACE = re.compile(r"×{2,}|[xX]{2,}|_{3,}|某某|【[^】]{1,10}】|（(?:品牌|产品|店名|价格|地址)）")
# 广告法：绝对化用语
EXTREME = (r"(全网|全国|全球|行业|业内|史上|销量)(第一|最)",
           r"最(好|佳|强|优|全|权威|专业|有效|便宜|低价|先进|划算|好用|好吃|好看)(?![^，。！？\n]{0,4}(之一|的时候|的办法是|的方式是))",
           r"(唯一|顶级|极致|国家级|万能|绝无仅有|史无前例)(?!的?(方法|选择|办法)是)",
           r"100\s*[%％]\s*(有效|成功|通过|保证|纯|天然)",
           r"首个|首家|独家|王牌|领先|NO\.?\s?1\b|TOP\s?1\b|第一品牌|全网最低|史上最低|零风险|无副作用")
# 普通商品不能说的疗效、功效
EFFECT = re.compile(r"治疗|治愈|根治|药到病除|疗效|抗癌|防癌|降血压|降血糖|降血脂|消炎|杀菌|抑菌|祛斑|淡斑|美白|祛痘|丰胸|生发|防脱|增高|"
                    r"排毒|燃脂|躺瘦|狂瘦|月瘦|瘦\d+斤|掉秤|减肥|减重|医美级|处方|替代药物|孕妇可用|婴儿可用")
DIVERT = re.compile(r"微信|威信|薇信|v信|V信|vx|VX|wx|WX|加我|私我|私信我|滴滴我|扣1|扣扣|QQ|qq|1[3-9]\d{9}|淘宝|拼多多|京东|闲鱼|抖音|"
                    r"二维码|公众号|主页链接|购买链接|戳链接|pdd|PDD")
BAIT = re.compile(r"点赞(并|加|\+|＋)?关注|求赞|求关注|互关|互粉|互赞|关注(我)?(就|才)|点赞过\d+|评论区抽|抽奖|转发抽|送\d+份")
COOP = re.compile(r"合作|品牌方|赞助|恰饭|寄来|送的|送给我|官方送|商单|推广|带货|优惠码|折扣码|专属链接|下单")
CLICKBAIT = re.compile(r"震惊|必看|不看后悔|后悔没早|99[%％]的人|所有人都|千万别|赶紧收藏|谁懂啊")


def clean(s):
    return INVISIBLE.sub("", s)


def length(s):
    """按一个字（字母、标点、emoji）算一个"""
    s = clean(s)
    s = EMOJI.sub("○", s)
    return len(s)


def emojis(s):
    return EMOJI.findall(clean(s))


def extreme(t):
    """命中的极限词，重叠的合并成一段"""
    spans = sorted((m.start(), m.end()) for pat in EXTREME for m in re.finditer(pat, t, re.I))
    merged = []
    for a, b in spans:
        if merged and a < merged[-1][1]:
            merged[-1][1] = max(merged[-1][1], b)
        else:
            merged.append([a, b])
    return list(dict.fromkeys(t[a:b] for a, b in merged))


class Note:
    def __init__(self, text, name=""):
        self.name = name
        lines = [x.rstrip() for x in text.splitlines()]
        while lines and not lines[0].strip():
            lines.pop(0)
        if not lines:
            raise hk.UserError("笔记是空的")
        first = re.sub(r"^#{1,6}\s+", "", lines[0].strip())
        first = re.sub(r"^(标题|题目)\s*[:：]\s*", "", first)
        self.title = first
        rest = lines[1:]
        if rest and re.match(r"^(正文|内容)\s*[:：]\s*$", rest[0].strip()):
            rest = rest[1:]
        # 末尾只有话题的几行
        while rest and (not rest[-1].strip() or re.fullmatch(r"(?:\s*" + TAG.pattern + r"\s*)+", rest[-1].strip())):
            rest.pop()
        self.body_lines = rest
        self.tags = list(dict.fromkeys(m[1] for m in TAG.finditer("\n".join(lines[1:]))))

    @property
    def body(self):
        t = "\n".join(self.body_lines).strip("\n")
        return re.sub(r"\n{3,}", "\n\n", t)

    @property
    def paras(self):
        return [x.strip() for x in self.body.split("\n") if x.strip()]

    def text(self):
        """可以直接粘贴的文字：标题、正文、话题"""
        tags = " ".join(f"#{t}" for t in self.tags)
        body = "\n".join(self.body_lines).strip("\n")
        body = re.sub(r"[ \t]*" + TAG.pattern + r"[ \t]*$", "", body, flags=re.M).rstrip()
        body = re.sub(r"\n{3,}", "\n\n", body)
        return f"{self.title}\n\n{body}\n\n{tags}".rstrip() + "\n"


def split_notes(text, name=""):
    parts = re.split(r"(?m)^\s*(?:-{3,}|={3,}|\*{3,})\s*$", text)
    notes = []
    for i, p in enumerate(parts, 1):
        if p.strip():
            notes.append(Note(p, f"{name}#{i}" if len(parts) > 1 else name))
    if not notes:
        raise hk.UserError("文件是空的")
    return notes


def check_title(t):
    out = []
    n = length(t)
    if not t.strip():
        return [("✘", "没有标题", "第一行写标题")]
    if n > TITLE_MAX:
        out.append(("✘", f"标题 {n} 个字，超过 {TITLE_MAX} 个", "小红书标题最多 20 个字（以 App 里显示为准），多出来的发不上去；删掉虚词、把长词换短"))
    elif n < 8:
        out.append(("提醒", f"标题只有 {n} 个字", "可以再具体一点：写清楚是什么、给谁、有什么用，比如加数字、场景"))
    if not re.search(r"\d|[一二三四五六七八九十两]+(个|款|样|件|招|步|天|种|分钟|块)", t) and n <= TITLE_MAX:
        out.append(("提醒", "标题没有数字", "带数字的标题更具体，比如「3 个」「7 天」「100 元内」（不是必须）"))
    hit = extreme(t)
    if hit:
        out.append(("✘", f"标题有极限词：{'、'.join(hit[:4])}", "广告法不许用绝对化用语，改成「我用过最顺手的之一」「很好用」这类说法"))
    m = CLICKBAIT.search(t)
    if m:
        out.append(("提醒", f"标题有「{m[0]}」", "标题党容易被限流，换成具体的好处"))
    return out


def check(e):
    out = check_title(e.title)
    t = e.body
    n = length(t)
    if n == 0:
        out.append(("✘", "没有正文", "标题下面写正文"))
    elif n > BODY_MAX:
        out.append(("✘", f"正文 {n} 个字，超过 {BODY_MAX} 个", "小红书正文最多 1000 字（以 App 为准），挑要紧的写，其余放进图片里"))
    elif n < 100:
        out.append(("提醒", f"正文只有 {n} 个字", "正文写到 200～600 字更容易被搜到：写清楚场景、怎么用、优缺点"))
    long = [p for p in e.paras if length(p) > 150]
    if long:
        out.append(("提醒", f"有 {len(long)} 段超过 150 字", "手机上一大段很难读，三五行一段，段和段之间空一行"))
    k = len(e.tags)
    if k == 0:
        out.append(("提醒", "没有话题标签", "文末加 3～8 个话题，比如 #通勤好物 #打工人；发布时从 App 弹出的话题里选，才会变成蓝色可点的"))
    elif k > 10:
        out.append(("提醒", f"话题有 {k} 个", "3～8 个够了，太多像堆关键词"))
    long_tag = [x for x in e.tags if len(x) > 12]
    if long_tag:
        out.append(("提醒", f"话题太长：#{long_tag[0]}", "话题选大家常搜的短词，太长的没人搜"))
    em = emojis(e.title + t)
    if not em and n >= 150:
        out.append(("提醒", "一个表情都没有", "小红书习惯用表情给段落开头、列清单，加几个读起来轻松"))
    elif len(em) > max(12, n // 25):
        out.append(("提醒", f"表情有 {len(em)} 个，有点多", "每段开头一个就够，太多显得乱"))
    hit = extreme(t)
    if hit:
        out.append(("✘", f"正文有极限词：{'、'.join(hit[:6])}", "广告法不许用绝对化用语（最、第一、顶级、全网最低），改成具体的感受和数字"))
    hit = list(dict.fromkeys(m[0] for m in EFFECT.finditer(e.title + t)))
    if hit:
        out.append(("提醒", f"有功效、疗效用语：{'、'.join(hit[:6])}", "普通食品、普通化妆品不能说治病、减肥、美白（美白要特殊化妆品证），只写自己的使用感受；保健品写注册备案的功能"))
    hit = list(dict.fromkeys(m[0] for m in DIVERT.finditer(e.title + t)))
    if hit:
        out.append(("提醒", f"有站外导流的字眼：{'、'.join(hit[:6])}", "留微信、手机号、别的平台名、写「私我」都容易被限流甚至封号；要卖货用小红书自己的店铺、商品笔记"))
    hit = list(dict.fromkeys(m[0] for m in BAIT.finditer(e.title + t)))
    if hit:
        out.append(("提醒", f"有诱导互动的话：{'、'.join(hit[:4])}", "「点赞关注」「求赞」「评论抽奖」平台会限流；抽奖要用官方的抽奖工具"))
    if COOP.search(t) and not re.search(r"合作|赞助|广告|推广", e.title + t[:60]):
        m = COOP.search(t)
        out.append(("提醒", f"像是商业合作（有「{m[0]}」）", "接品牌的合作要走蒲公英报备、发布时标注合作，私下接单不报备会被处罚；自己买的写清楚「自费」"))
    ph = sorted({m[0] for m in PLACE.finditer(e.title + "\n" + t)})
    if ph:
        out.append(("✘", f"还有没填的地方：{'、'.join(ph[:5])}", ""))
    return out


def similar(a, b, n=8):
    def grams(t):
        t = "".join(re.findall(r"[一-鿿]", t))
        return {t[i:i + n] for i in range(max(len(t) - n + 1, 0))}
    ga, gb = grams(a), grams(b)
    if not ga or not gb:
        return 0.0
    return len(ga & gb) / min(len(ga), len(gb))
