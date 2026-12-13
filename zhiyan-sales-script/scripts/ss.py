"""销售话术·客户跟进：出销售话术 Word（开场白、问需求、十种异议怎么回：太贵、再考虑、别家便宜、不需要、没时间、
问家里人或领导、怕没效果、先发资料、有合作的了、之前被坑过；促成、跟进消息、成交后），单条异议直接出三种回法；
出客户跟进表 Excel（意向 A/B/C/D 自动算下次联系的日子、到期提醒、跟进记录、统计）；检查话术：承诺收益保本、
极限词、贬低同行、疗效、包过包录取、绝对化承诺、编出来的紧迫感、要验证码密码、全是「我们」、没有问句、没约下一步、
没填的【】。不联网。"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from pathlib import Path

import hk_route as hk

TEXT_EXT = (".md", ".txt", ".docx")

# ---------- 检查规则 ----------

RULES = [
    ("⚠", r"保本|保息|稳赚|包赚|躺赚|零风险|无风险|没有风险|只赚不赔|稳定收益|保证收益|收益有保障|固定收益|"
          r"(?:年化|月化|收益率?|回报率?)\s*(?:高达|达到|有|能到)?\s*\d+(?:\.\d+)?\s*%|月入\s*\d+|日赚\s*\d+|"
          r"(?:几|\d+|[一二三四五六七八九十两半])\s*个?月(?:就|即可|就能)?回本|稳稳回本|翻倍",
     "承诺收益或保本：卖理财、保险、加盟、项目时不能说保本、稳赚、年化多少，收益要讲清有风险；只说合同里写明的"),
    ("⚠", r"全网最低|最低价|最便宜|最[好佳优强全新牛]|第一(?![次届期批轮名天位个项季节章条周步年时])|唯一|顶级|极致|史无前例|"
          r"国家级|世界级|全国领先|行业领先|销量冠军|100\s*%|百分之百|万能",
     "极限词：「最」「第一」「唯一」「100%」这类说法广告法不让用，说具体的数据和做法"),
    ("⚠", r"(?:别家|别人家|其他家|同行|他们家|那家|某些商家|外面的|网上的)[^。！？\n]{0,10}"
          r"(?:垃圾|骗子|骗人|坑人|坑|假货|山寨|黑心|割韭菜|智商税|不靠谱|偷工减料|以次充好|不行|很差|太差|一般般|没法比)",
     "贬低同行：不说别家的坏话，客户会反感，也可能被告；说清自己在哪一点上不一样就够了"),
    ("⚠", r"治疗|治愈|根治|药到病除|抗癌|防癌|降血[压糖脂]|增高|排毒|美白|祛斑|祛痘|去皱|"
          r"瘦\s*\d+\s*斤|减\s*\d+\s*斤|提高免疫力|增强免疫|延缓衰老|无副作用|纯天然无害",
     "疗效说法：普通食品、日用品、美容服务不能说治病、美白、减几斤；保健食品只说批文上的功能"),
    ("⚠", r"包过|保过|稳过|必过|包录取|保录取|包拿证|包就业|保就业|提分\s*\d+|提高\s*\d+\s*分|不过全额退|押中|内部名额|内部关系",
     "培训的承诺：不能承诺通过、录取、就业、提分，也不能说有内部名额"),
    ("⚠", r"绝对(?:让您|让你|会|能)?(?:有效|没问题|不会|放心|靠谱|划算|满意)|保证(?:有效|见效|效果|满意|没问题|能)|肯定(?:有效|能|会好)|一用就|立刻见效|马上见效|当天见效",
     "绝对化承诺：「绝对」「保证有效」「立刻见效」说出口就要兑现，兑现不了就是骗；说「大多数客户……」并给真实案例"),
    ("⚠", r"验证码|支付密码|银行卡密码|登录密码|身份证(?:照片|正反面|号)|银行卡号|人脸识别|屏幕共享|远程(?:控制|协助)",
     "向客户要验证码、密码、身份证、银行卡：像诈骗话术，客户会直接拉黑；真要办手续时走正式流程、当面或在官方页面办"),
    ("·", r"今天不(?:买|订|定|交)[^。！？\n]{0,8}(?:涨价|没了|就没|恢复原价)|最后\s*[一1]\s*天|最后\s*\d+\s*个?名额|(?:仅|只)剩\s*\d+\s*[个位名份台套件单]?|马上(?:就)?涨价|"
          r"错过(?:今天|这次)?(?:再等|就没)|过了今天|名额(?:有限|不多)|限时(?!\s*\d)",
     "紧迫感：如果是真的，写清截止的日期和剩多少；编出来的「最后一天」「仅剩 3 个」客户一问就穿帮"),
    ("·", r"亲爱的|宝宝|宝子|美女|帅哥|老板(?:您好|你好)?[!！]+|家人们",
     "称呼太随意：第一次聊用「您」或「X 先生 / 女士」「X 总」，熟了再换"),
]
NEG = re.compile(r"(?:不|别|勿|没有|不能|不会|不敢|不说|不承诺|无法|拒绝|从不)$")
PLACEHOLDER = re.compile(r"【[^】]*】|×{2,}|[xX]{3,}|XX(?![a-zA-Z])|某某|TODO|待补|待定")
QUESTION = re.compile(r"[？?]|吗[。，!！]|呢[。，]|方便说|能问一下|想了解一下")
NEXT_STEP = re.compile(r"约|下次|明天|后天|周[一二三四五六日]|星期|几点|什么时候方便|方便的话|我再|回头|到时候|发您|发给您|加个?微信|来店|上门|试用|体验|面谈|见面|确认一下")
FIN = re.compile(r"理财|基金|保险|保单|收益|投资|加盟|贷款|分期|信用卡|股票|私募|信托")


def count(s):
    s = re.sub(r"\s+", "", s)
    ascii_n = sum(1 for c in s if ord(c) < 128)
    return len(s) - ascii_n + (ascii_n + 1) // 2


def mask(s):
    return re.sub(r"(?<!\d)(1[3-9]\d)\d{4}(\d{4})(?!\d)", r"\1****\2", s)


def check_text(text):
    res = []
    flat = re.sub(r"\s+", "", text)
    hp = list(dict.fromkeys(PLACEHOLDER.findall(text)))
    if hp:
        res.append(("✘", f"有没填的地方：{'、'.join(hp[:8])}"))
    for lv, pat, msg in RULES:
        found = []
        for m in re.finditer(pat, flat):
            if NEG.search(flat[max(0, m.start() - 4):m.start()]):
                continue
            found.append(m.group(0))
        found = list(dict.fromkeys(found))
        if found:
            res.append((lv, f"「{'」「'.join(found[:5])}」：{msg}"))
    if re.search(r"(?<!\d)1[3-9]\d{9}(?!\d)", flat) and re.search(r"客户|顾客|张|王|李|先生|女士", flat):
        res.append(("·", "话术里有手机号：如果是客户的，发给别人看之前打码"))
    n = count(text)
    we, you = flat.count("我们") + flat.count("我司") + flat.count("咱们公司"), flat.count("您") + flat.count("你")
    if we >= 5 and we >= you * 2:
        res.append(("·", f"「我们」说了 {we} 次，「您」只有 {you} 次：都在讲自己；多说客户能得到什么"))
    if n > 80 and not QUESTION.search(flat):
        res.append(("·", "一个问题都没问，全是自己在说；先问客户现在的情况和最在意什么"))
    if n > 40 and not NEXT_STEP.search(flat[-120:]):
        res.append(("·", "结尾没约下一步：说清下次什么时候、用什么方式再联系，或者请客户做一件小事（试用、来店、看资料）"))
    first = re.split(r"[。！？!?\n]", text.strip(), 1)[0]
    if count(first) > 60:
        res.append(("·", f"第一句 {count(first)} 字，开口太长；电话和微信开头一句话说清你是谁、为什么找对方"))
    if n > 300 and re.search(r"微信|消息|私信", flat[:60]):
        res.append(("·", f"{n} 字，一条微信太长客户不看；拆成两三条，或者重点放前三行"))
    if FIN.search(flat):
        res.append(("·", "涉及理财、保险、加盟、贷款：这些行业对销售说法另有规定，话术先给合规的同事看一遍"))
    order = {"✘": 0, "⚠": 1}
    return sorted(res, key=lambda x: order.get(x[0], 2)), n


# ---------- 话术模板 ----------
# {p} 产品  {price} 价格  {edge} 不一样的地方  {me} 名字  {org} 公司或店名  {case} 真实案例  {trial} 试用或退换

OBJ = {
    "太贵": ("客户说太贵了", [
        "理解，花钱谁都想花在刀刃上。方便说说是跟什么比觉得贵吗？是这次预算有限，还是觉得不值这个价？",
        "{p}的价格是 {price}，按能用【多久】算，一天大约【几】块钱；这个价里包括了{edge}，后面不用再另外花钱。",
        "如果这次预算有限，可以先从【小一档的套餐或数量】开始，用得好再加，您看哪种合适？",
    ], "先问清楚「贵」是跟什么比，再回答；不一上来就降价，降价也要换个条件（量、付款方式、少一项服务）"),
    "再考虑": ("客户说我再考虑考虑", [
        "好的，买之前想清楚是对的。方便说说主要在考虑哪一点吗？是价格、效果，还是要再比比别家？",
        "那我把刚才说的几个要点整理一下发您，您【明天下午】方便的话，我再打个电话问问您还有什么顾虑？",
        "如果是担心【效果或合不合适】，可以先{trial}，觉得合适再定。",
    ], "「再考虑」多半是还有顾虑没说出来；问出是哪一点，再约好下次联系的时间"),
    "别家便宜": ("客户说别家更便宜", [
        "您多比几家是对的。方便告诉我是哪家、什么配置吗？我帮您对一下，看价格差在哪儿。",
        "价格不一样，一般差在【用料、售后、服务次数、交付时间】。我们这边是{edge}，您对比的时候可以重点看这几项。",
        "如果配置、服务都一样，他家确实便宜，您选他家也没问题；要是更看重{edge}，可以再考虑我们。",
    ], "不说别家的坏话，帮客户把配置和服务摆在一起对比；对比完客户自己会判断"),
    "不需要": ("客户说不需要", [
        "明白。能问一下您现在【这方面】是怎么解决的吗？",
        "不少客户一开始也觉得用不上，后来是因为【一个常见的具体情况】才来找我们的，您那边有没有遇到过？",
        "那不打扰您了，我发您一份一页纸的简介，哪天用得上，直接找我就行。",
    ], "先了解客户现在怎么做的；真不需要就留个联系方式礼貌结束，不纠缠"),
    "没时间": ("客户说在忙、没时间", [
        "那不耽误您，就占您 30 秒：我是{org}的{me}，我们做{p}，想问问您【这方面】有没有需要？",
        "您看【明天上午还是下午】方便？我那时候再打给您，大概 5 分钟。",
        "我先发您一条文字，您有空了扫一眼，有兴趣回我一个字就行。",
    ], "给两个具体的时间让客户选，比「您什么时候有空」更容易约上"),
    "问家里人": ("客户说要问问家里人或领导", [
        "应该的，这么大的事是要商量。您家里人（或领导）一般最关心哪一点？是价格、效果还是售后？",
        "我把这几点整理成一页，您转给他看更方便：{p}、{price}、{edge}、【售后怎么保障】。",
        "要不约个时间，我当面或者电话跟你们一起把问题讲清楚？【周几】方便吗？",
    ], "帮客户准备好「去说服别人」的材料，能约上真正拍板的人一起聊更好"),
    "怕没效果": ("客户担心没效果、不相信", [
        "您担心的是哪方面的效果？我先听听您想达到什么样。",
        "给您看一个情况差不多的客户：{case}（已经问过对方，同意给别人看）。",
        "我们可以先{trial}；效果因人而异，我不跟您打包票，但会把怎么用、多久能看出变化跟您说清楚。",
    ], "用真实案例和试用来回答，不承诺效果；案例要先征得那位客户同意，隐去姓名和联系方式"),
    "先发资料": ("客户说先发资料看看", [
        "好的，马上发。为了发给您用得上的，问两个问题：您主要想解决什么问题？大概什么时候要用？",
        "资料发您了，重点看第【几】页的【价格和方案】，其他的可以先跳过。",
        "【明天】我再问问您看得怎么样，有不清楚的地方直接问我。",
    ], "发资料之前先问需求，发完约好什么时候回访，不然资料发了就没下文"),
    "有合作的了": ("客户说已经有合作的了", [
        "挺好，有固定合作的省心。方便问一下，现在用着哪方面满意、哪方面还想更好一点？",
        "不用马上换，可以先拿【一小单或一个项目】试试，跟现在的对比一下。",
        "以后要是【交期赶不上、需要备选】，可以随时找我，我先把联系方式留给您。",
    ], "不劝客户立刻换，争取一个小单或做备选；找到对方不满意的那一点再谈"),
    "被坑过": ("客户说以前买过、被坑过", [
        "这种经历确实让人不放心。方便说说当时是哪里出了问题吗？",
        "您说的这个问题，我们是这样做的：【具体做法，比如合同里写明、分阶段付款、验收后再付尾款】。",
        "您可以先{trial}，或者先付一部分，满意了再付剩下的。",
    ], "先听完客户的不满，不急着辩解；把对方担心的那一点用合同、付款方式、试用来兜住"),
}

OPEN = {
    "电话": ["您好，请问是【客户称呼】吗？我是{org}的{me}。之前您【在哪里留过信息或咨询过什么】，想跟您确认一下需求，现在说话方便吗？",
             "您好，我是{org}的{me}，【谁】介绍我联系您的，说您最近在看{p}，想占您两分钟问几个问题，方便吗？"],
    "微信": ["【客户称呼】您好，我是{org}的{me}，刚才【在哪儿】加的您。这是我们{p}的简单介绍（一张图）。您主要想了解哪方面？我按您的情况说。",
             "您好，我是{me}，{org}负责{p}的。您之前问过【什么】，我整理了一份对比，发您看看？"],
    "当面": ["您好，欢迎！随便看看，有想了解的叫我，我是{me}。",
             "您好，今天是想看看{p}吗？是自己用还是送人？我按您的需要介绍。"],
}
ASK = [("现在怎么样", "您现在【这方面】是怎么做的？用的是什么？"),
       ("哪里不满意", "用下来有没有觉得不方便、想换掉的地方？"),
       ("有什么影响", "这个问题平时会耽误多少时间，或者多花多少钱？"),
       ("想要什么样", "如果换一个，您最看重哪几点？预算大概在什么范围？什么时候要用？"),
       ("谁来定", "这件事除了您，还要跟谁商量？")]
CLOSE = ["两个里选一个：「您看是要 A 套餐还是 B 套餐？」「是这周三送还是周五送？」",
         "总结确认：「我确认一下：您要的是【规格】、【数量】、【时间】送到，价格 {price}，对吗？」",
         "说清下一步：「没问题的话，我把合同（订单）发您，您确认后【付款方式】，我们【几天】内【交付】。」",
         "真有截止日期再说：「这个价到【几月几日】，之后恢复【原价】。」（没有就不说）"]
FOLLOW = [(1, "当天", "谢谢您今天抽时间。您刚才说的【客户关心的点】，我查了一下：【答复】。有问题随时找我。"),
          (3, "第 3 天", "【客户称呼】，给您发一个和您情况差不多的客户怎么用的：{case}，您可以参考。"),
          (7, "第 7 天", "上次您说【顾虑】，我们这边【新的办法或答复】，您看能不能解决？"),
          (15, "第 15 天", "分享一个{p}的小技巧：【一条实用的信息】，跟买不买没关系，用得上就好。"),
          (30, "第 30 天", "好久没联系了，最近【这方面】怎么样？现在不需要也没关系，以后有需要随时找我。")]
AFTER = ["成交当天：谢谢您的信任，【交付时间、怎么用、遇到问题找谁】我发您了。",
         "用了几天后：最近用得怎么样？有不会用的地方我教您。",
         "满意了再提：如果觉得好，身边有朋友需要可以介绍给我，我一样认真服务。（不用转发集赞、拉人换奖励这类说法）"]
TIPS = ["先问后说：客户说的时间要比你多",
        "不说别家坏话，做不到的事不答应",
        "每次跟进带一点新东西（答复、案例、技巧），不只是问「考虑得怎么样了」",
        "早上 9 点前、晚上 9 点后不打电话；客户明确说不要了就不再打扰",
        "客户的电话、聊天记录不外传，做案例前先问对方同意"]


def fill(s, a):
    v = {"p": a.product or "【产品】", "price": a.price or "【价格】", "edge": a.edge or "【和别家不一样的地方】",
         "me": a.me or "【你的名字】", "org": a.org or "【公司或店名】",
         "case": "【客户情况、用了多久、结果】", "trial": a.trial or "【试用、体验一次或者先买小份】"}
    return s.format(**v)


def pick_kinds(s):
    if not s:
        return list(OBJ)
    out = []
    for k in re.split(r"[，,、\s]+", s):
        k = ALIAS.get(k.strip(), k.strip())
        if not k:
            continue
        if k not in OBJ:
            raise hk.UserError(f"异议只能从这些里选：{'、'.join(OBJ)}（不认识：{k}）")
        if k not in out:
            out.append(k)
    return out


ALIAS = {"贵": "太贵", "价格高": "太贵", "考虑": "再考虑", "考虑一下": "再考虑", "比价": "别家便宜", "便宜": "别家便宜",
         "别家": "别家便宜", "不要": "不需要", "没需求": "不需要", "忙": "没时间", "在忙": "没时间", "家里人": "问家里人",
         "领导": "问家里人", "老婆": "问家里人", "老公": "问家里人", "效果": "怕没效果", "不信": "怕没效果", "资料": "先发资料",
         "发资料": "先发资料", "有供应商": "有合作的了", "合作": "有合作的了", "被坑": "被坑过", "上过当": "被坑过"}


# ---------- Word ----------

def _doc():
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.4)
    sec.top_margin = sec.bottom_margin = Cm(2.2)
    for name in ("Normal", "Title", "Heading 1", "Heading 2"):
        st = doc.styles[name]
        st.font.name = "Times New Roman"
        st.element.rPr.rFonts.set(qn("w:eastAsia"), "黑体" if name != "Normal" else "宋体")
    doc.styles["Normal"].font.size = Pt(11)
    doc.styles["Normal"].paragraph_format.line_spacing = 1.5
    doc.styles["Normal"].paragraph_format.space_after = Pt(2)
    t = doc.styles["Title"]
    t.font.size = Pt(20)
    t.font.color.rgb = RGBColor(0x1F, 0x1F, 0x1F)
    pPr = t.element.get_or_add_pPr()
    for b in pPr.findall(qn("w:pBdr")):
        pPr.remove(b)
    for name, size in (("Heading 1", 14), ("Heading 2", 12)):
        h = doc.styles[name]
        h.font.size = Pt(size)
        h.font.bold = True
        h.font.color.rgb = None
        h.paragraph_format.space_before = Pt(10)
        h.paragraph_format.space_after = Pt(4)
    return doc, WD_ALIGN_PARAGRAPH


def para(doc, text, bold_head=None, size=None):
    """【】里的标黄，「x：」开头的加粗。"""
    from docx.enum.text import WD_COLOR_INDEX
    from docx.shared import Pt
    p = doc.add_paragraph()
    if bold_head:
        r = p.add_run(bold_head)
        r.bold = True
    for part in re.split(r"(【[^】]*】)", text):
        if not part:
            continue
        r = p.add_run(part)
        if part.startswith("【"):
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        if size:
            r.font.size = Pt(size)
    return p


def write_script(out, a, kinds):
    doc, AL = _doc()
    title = f"{a.product}销售话术" if a.product else "销售话术"
    h = doc.add_heading(title, 0)
    h.alignment = AL.CENTER
    p = para(doc, "黄色的地方换成真实情况；没有的（案例、试用、截止日期）就删掉那句，不要编。", size=9.5)
    p.alignment = AL.CENTER
    doc.add_heading("一、开场白", 1)
    for ch in ([a.channel] if a.channel else list(OPEN)):
        doc.add_heading(ch, 2)
        for s in OPEN[ch]:
            para(doc, "· " + fill(s, a))
    doc.add_heading("二、问需求（先问后说）", 1)
    for k, q in ASK:
        para(doc, fill(q, a), bold_head=f"{k}：")
    doc.add_heading("三、客户这样说，怎么回", 1)
    for i, k in enumerate(kinds, 1):
        head, lines, tip = OBJ[k]
        doc.add_heading(f"{i}. {head}", 2)
        for j, s in enumerate(lines):
            para(doc, fill(s, a), bold_head=f"回法 {'ABC'[j]}：")
        para(doc, tip, bold_head="要点：", size=9.5)
    doc.add_heading("四、促成", 1)
    for s in CLOSE:
        para(doc, "· " + fill(s, a))
    doc.add_heading("五、跟进消息（没成交时）", 1)
    tb = doc.add_table(rows=1, cols=2)
    tb.style = "Table Grid"
    tb.rows[0].cells[0].text, tb.rows[0].cells[1].text = "什么时候", "发什么"
    for _, when, s in FOLLOW:
        row = tb.add_row().cells
        row[0].text = when
        row[1].paragraphs[0].text = ""
        for part in re.split(r"(【[^】]*】)", fill(s, a)):
            if part:
                r = row[1].paragraphs[0].add_run(part)
                if part.startswith("【"):
                    from docx.enum.text import WD_COLOR_INDEX
                    r.font.highlight_color = WD_COLOR_INDEX.YELLOW
    from docx.shared import Cm
    tb.autofit = False
    tb.columns[0].width, tb.columns[1].width = Cm(2.6), Cm(13.6)
    for row in tb.rows:
        row.cells[0].width, row.cells[1].width = Cm(2.6), Cm(13.6)
    for c in tb.rows[0].cells:
        for r in c.paragraphs[0].runs:
            r.bold = True
    doc.add_heading("六、成交以后", 1)
    for s in AFTER:
        para(doc, "· " + fill(s, a))
    doc.add_heading("七、记住几条", 1)
    for s in TIPS:
        para(doc, "· " + s)
    doc.save(str(out))


# ---------- 客户跟进表 ----------

STAGES = ["初次接触", "了解需求", "已报价", "谈条件", "成交", "流失"]
LEVELS = [("A", 2, "这周内可能买：报了价、约了看样或试用、问付款方式"),
          ("B", 5, "有需求、在比较，还没定时间"),
          ("C", 14, "有兴趣但不急，或者预算还没定"),
          ("D", 30, "暂时不需要，留着以后联系")]
HEAD = ["客户", "联系方式", "来源", "意向", "需求", "卡在哪", "阶段", "首次联系", "上次联系", "跟进次数", "下次联系", "提醒", "成交金额", "备注"]
COLMAP = [("客户", r"客户|姓名|名字|名称|公司"), ("联系方式", r"电话|手机|联系|微信"), ("来源", r"来源|从哪"),
          ("意向", r"意向|等级|级别"), ("需求", r"需求|想要"), ("阶段", r"阶段|状态"), ("首次联系", r"首次|第一次"),
          ("上次联系", r"上次|最近|联系日期|跟进日期"), ("跟进次数", r"次数"), ("成交金额", r"金额"), ("备注", r"备注")]


def to_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v or "").strip()
    m = re.fullmatch(r"(?:(\d{4})[-/.年])?(\d{1,2})[-/.月](\d{1,2})[日号]?", s)
    if not m:
        return s or None
    y = int(m[1]) if m[1] else dt.date.today().year
    try:
        return dt.date(y, int(m[2]), int(m[3]))
    except ValueError:
        return s


def read_customers(path):
    f = hk.need_file(path, ".txt", ".csv", ".xlsx")
    rows = []
    if f.suffix.lower() == ".xlsx":
        from openpyxl import load_workbook
        ws = load_workbook(str(f), read_only=True, data_only=True).worksheets[0]
        rows = [["" if c is None else c for c in r] for r in ws.iter_rows(values_only=True)]
    else:
        for line in hk.read_text(f).splitlines():
            if line.strip():
                rows.append([x.strip() for x in re.split(r"\t|[,，]|\s{2,}|\s+(?=\S)", line.strip())])
    rows = [r for r in rows if any(str(x).strip() for x in r)]
    if not rows:
        raise hk.UserError(f"{f.name} 里没有客户")
    first = [str(x) for x in rows[0]]
    idx = {}
    if any(re.search(r"客户|姓名|电话|手机|意向|来源", x) for x in first):
        for i, h in enumerate(first):
            for name, pat in COLMAP:
                if name not in idx and re.search(pat, h):
                    idx[name] = i
                    break
        rows = rows[1:]
    else:
        idx = {n: i for i, n in enumerate(["客户", "联系方式", "来源", "意向", "需求"])}
    out = []
    for r in rows:
        d = {n: (r[i] if i < len(r) else "") for n, i in idx.items()}
        if not str(d.get("客户", "")).strip():
            continue
        lv = str(d.get("意向", "")).strip().upper()[:1]
        d["意向"] = lv if lv in "ABCD" and lv else ""
        for k in ("首次联系", "上次联系"):
            if k in d:
                d[k] = to_date(d[k])
        out.append(d)
    if not out:
        raise hk.UserError(f"{f.name} 里没认出客户名；一行一个客户：客户、联系方式、来源、意向（A/B/C/D）、需求，逗号隔开")
    return out


def write_track(out, customers, nrows, org):
    from openpyxl import Workbook
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = Workbook()
    ws = wb.active
    ws.title = "客户跟进"
    ws.append(HEAD)
    n = max(nrows, len(customers) + 20)
    last = n + 1
    for i in range(n):
        r = i + 2
        d = customers[i] if i < len(customers) else {}
        vals = [d.get(h, "") for h in HEAD]
        vals[HEAD.index("阶段")] = d.get("阶段") or ("初次接触" if d else "")
        vals[10] = f'=IF(OR(I{r}="",D{r}=""),"",I{r}+IFERROR(VLOOKUP(D{r},跟进节奏!$A$2:$B$5,2,FALSE),7))'
        vals[11] = (f'=IF(K{r}="","",IF(OR(G{r}="成交",G{r}="流失"),"",IF(K{r}<TODAY(),"过期 "&(TODAY()-K{r})&" 天",'
                    f'IF(K{r}=TODAY(),"今天联系",IF(K{r}-TODAY()<=2,"还有 "&(K{r}-TODAY())&" 天","")))))')
        ws.append(vals)
        for c in (8, 9, 11):
            ws.cell(r, c).number_format = "m月d日"
        ws.cell(r, 13).number_format = "#,##0"
    thin = Side(style="thin", color="C8D3CC")
    widths = [10, 14, 10, 6, 22, 16, 10, 10, 10, 9, 10, 11, 10, 16]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    for row in ws.iter_rows(min_row=1, max_row=last):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="center")
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E6B4F")
        c.alignment = Alignment(horizontal="center", vertical="center")
    for col in "DGJ":
        for r in range(2, last + 1):
            ws[f"{col}{r}"].alignment = Alignment(horizontal="center", vertical="center")
    dv1 = DataValidation(type="list", formula1='"A,B,C,D"', allow_blank=True)
    dv2 = DataValidation(type="list", formula1='"' + ",".join(STAGES) + '"', allow_blank=True)
    dv3 = DataValidation(type="whole", operator="between", formula1="0", formula2="999", allow_blank=True)
    for dv, col in ((dv1, "D"), (dv2, "G"), (dv3, "J")):
        ws.add_data_validation(dv)
        dv.add(f"{col}2:{col}{last}")
    red, orange, gray = (PatternFill("solid", fgColor=x) for x in ("F6D5D2", "FCE9C8", "EDEDED"))
    ws.conditional_formatting.add(f"L2:L{last}", FormulaRule(formula=[f'LEFT(L2,2)="过期"'], fill=red, font=Font(color="9C2B23", bold=True)))
    ws.conditional_formatting.add(f"L2:L{last}", FormulaRule(formula=[f'L2="今天联系"'], fill=orange, font=Font(bold=True)))
    ws.conditional_formatting.add(f"A2:N{last}", FormulaRule(formula=[f'$G2="成交"'], fill=PatternFill("solid", fgColor="E3F0E6")))
    ws.conditional_formatting.add(f"A2:N{last}", FormulaRule(formula=[f'$G2="流失"'], fill=gray, font=Font(color="888888")))
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:N{last}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:1"
    if org:
        ws.oddHeader.center.text = f"{org} 客户跟进表"

    w2 = wb.create_sheet("跟进记录")
    w2.append(["日期", "客户", "方式", "聊了什么", "客户的反馈", "下一步"])
    for _ in range(300):
        w2.append([])
    for i, w in enumerate([10, 12, 8, 36, 30, 24], 1):
        w2.column_dimensions[w2.cell(1, i).column_letter].width = w
    dv4 = DataValidation(type="list", formula1='"电话,微信,当面,上门,邮件,短信"', allow_blank=True)
    dv5 = DataValidation(type="list", formula1=f"=客户跟进!$A$2:$A${last}", allow_blank=True)
    for dv, col in ((dv4, "C"), (dv5, "B")):
        w2.add_data_validation(dv)
        dv.add(f"{col}2:{col}301")
    for r in range(2, 302):
        w2.cell(r, 1).number_format = "m月d日"
    w2.freeze_panes = "A2"

    w3 = wb.create_sheet("统计")
    rng = lambda c: f"客户跟进!{c}2:{c}{last}"
    w3.append(["项目", "数"])
    w3.append(["客户总数", f"=COUNTA({rng('A')})"])
    w3.append(["今天要联系", f'=COUNTIF({rng("L")},"今天联系")'])
    w3.append(["过期没联系", f'=COUNTIF({rng("L")},"过期*")'])
    w3.append(["两天内要联系", f'=COUNTIF({rng("L")},"还有*")'])
    w3.append(["成交金额合计", f"=SUM({rng('M')})"])
    w3.append(["成交率", f'=IF(B2=0,"",COUNTIF({rng("G")},"成交")/B2)'])
    w3["B6"].number_format = "#,##0"
    w3["B7"].number_format = "0%"
    w3.append([])
    w3.append(["阶段", "客户数"])
    hrow = [w3.max_row]
    for s in STAGES:
        w3.append([s, f'=COUNTIF({rng("G")},A{w3.max_row + 1})'])
    w3.append([])
    w3.append(["意向", "客户数"])
    hrow.append(w3.max_row)
    for lv, _, _ in LEVELS:
        w3.append([lv, f'=COUNTIF({rng("D")},A{w3.max_row + 1})'])
    w3.column_dimensions["A"].width = 14
    w3.column_dimensions["B"].width = 12
    for r in [1] + hrow:
        for c in w3[r]:
            c.font = Font(bold=True)

    w4 = wb.create_sheet("跟进节奏")
    w4.append(["意向", "隔几天联系", "什么样的客户"])
    for row in LEVELS:
        w4.append(list(row))
    w4.append([])
    w4.append(["说明", "", "「下次联系」= 上次联系 + 这里的天数，天数可以改；阶段选「成交」「流失」后不再提醒"])
    for i, s in enumerate(TIPS, 1):
        w4.append(["", "", f"{i}. {s}"])
    w4.column_dimensions["A"].width = 8
    w4.column_dimensions["B"].width = 11
    w4.column_dimensions["C"].width = 70
    for c in w4[1]:
        c.font = Font(bold=True)
    for row in w4.iter_rows():
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="center")
    wb.save(str(out))
    return n


# ---------- 命令 ----------

SAMPLE = """亲爱的您好！我是XX公司的小王，我们公司是行业领先的财富规划机构，我们成立十年来服务了上万名客户，我们的产品是全网最低价，我们的团队都是名校毕业，我们的服务绝对让您满意，我们的客户都说我们好。
我们这款产品保本保息，年化收益高达12%，三个月就回本。别家那些都是割韭菜的，根本没法比。
今天不买明天就涨价，名额只剩3个了。您把身份证号和银行卡号发我，我帮您先占个名额，验证码发我就行。
"""


def read_doc(a):
    if a.text:
        return a.text.replace("\\n", "\n"), None
    if not a.file:
        raise hk.UserError("给一个文件（txt / md / Word），或者用 --text 直接贴")
    f = hk.need_file(a.file, *TEXT_EXT)
    return hk.read_text(f), f


def safe_name(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:20]


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "示例话术.txt")
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"已存：{out}\n故意写了保本和收益承诺、极限词、贬低同行、绝对化承诺、编出来的紧迫感、要身份证银行卡验证码、满篇「我们」、没有问句这些问题；")
    print(f"跑 check {out.name} 看看")
    return 0


def cmd_script(a):
    kinds = pick_kinds(a.kinds)
    name = safe_name(a.product)
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / (f"销售话术_{name}.docx" if name else "销售话术.docx"))
    write_script(out, a, kinds)
    print(f"{a.product or '销售'}话术，异议 {len(kinds)} 种：{'、'.join(kinds)}")
    k = kinds[0]
    print(f"\n例：{OBJ[k][0]}")
    for j, s in enumerate(OBJ[k][1]):
        print(f"  回法 {'ABC'[j]}：{fill(s, a)}")
    miss = [n for n, v in (("产品", a.product), ("价格", a.price), ("和别家不一样的地方", a.edge), ("你的名字", a.me), ("公司或店名", a.org)) if not v]
    if miss:
        print(f"\n没给的用黄色【】占着：{'、'.join(miss)}；案例、试用、截止日期只写真实的")
    print(f"已存：{out}（开场白、问需求、{len(kinds)} 种异议各三种回法、促成、跟进消息、成交以后）")
    return 0


def cmd_reply(a):
    kinds = pick_kinds(a.kind)
    for k in kinds:
        head, lines, tip = OBJ[k]
        print(f"【{head}】")
        for j, s in enumerate(lines):
            print(f"  回法 {'ABC'[j]}：{fill(s, a)}")
        print(f"  要点：{tip}\n")
    print("【】里换成真实情况；案例、试用只写真有的。")
    return 0


def cmd_track(a):
    if not 10 <= a.rows <= 2000:
        raise hk.UserError("--rows 在 10 到 2000 之间")
    customers = read_customers(a.src) if a.src else []
    name = safe_name(a.org)
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / (f"客户跟进表_{name}.xlsx" if name else "客户跟进表.xlsx"))
    n = write_track(out, customers, a.rows, a.org)
    if customers:
        print(f"导入客户 {len(customers)} 个：{'、'.join(str(c['客户']) for c in customers[:6])}{' 等' if len(customers) > 6 else ''}")
        nolv = sum(1 for c in customers if not c.get("意向"))
        if nolv:
            print(f"{nolv} 个没写意向（A/B/C/D），填上后才会算下次联系的日子")
    print("意向 A 隔 2 天、B 隔 5 天、C 隔 14 天、D 隔 30 天联系（「跟进节奏」页可以改）；填「上次联系」后自动算「下次联系」和提醒")
    print(f"已存：{out}（客户跟进 {n} 行、跟进记录、统计、跟进节奏四页）")
    return 0


def cmd_check(a):
    text, f = read_doc(a)
    if not text.strip():
        raise hk.UserError("内容是空的")
    res, n = check_text(text)
    print(f"检查：{f.name if f else '贴的文字'}（{n} 字）\n")
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {mask(m)}")
    print("\n只查常见的说法问题；卖金融、保险、医疗、教育培训还要守各自行业的规定。")
    return 0


def doctor():
    import docx
    import openpyxl
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}，openpyxl {openpyxl.__version__}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="ss.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def info(c):
        c.add_argument("--product", help="卖什么，如 家用净水器")
        c.add_argument("--price", help="价格，如 2980 元")
        c.add_argument("--edge", help="和别家不一样的地方，如 滤芯 3 年免费换")
        c.add_argument("--me", help="你的名字")
        c.add_argument("--org", help="公司或店名")
        c.add_argument("--trial", help="能给的试用或保障，如 7 天无理由退")

    c = s.add_parser("sample", help="出一份写得有问题的示例话术")
    c.add_argument("--out")
    c = s.add_parser("script", help="出销售话术 Word")
    info(c)
    c.add_argument("--channel", choices=tuple(OPEN), help="只出这一种开场白：电话、微信、当面")
    c.add_argument("--kinds", help=f"只出这几种异议（逗号隔开）：{'、'.join(OBJ)}")
    c.add_argument("--out")
    c = s.add_parser("reply", help="客户这样说怎么回：直接出三种回法")
    c.add_argument("kind", help=f"{'、'.join(OBJ)}")
    info(c)
    c = s.add_parser("track", help="出客户跟进表 Excel")
    c.add_argument("--from", dest="src", help="导入客户名单（txt、csv、Excel）")
    c.add_argument("--rows", type=int, default=100)
    c.add_argument("--org")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查销售话术、跟进消息")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    return hk.run(p, {"sample": cmd_sample, "script": cmd_script, "reply": cmd_reply, "track": cmd_track, "check": cmd_check}, argv)


if __name__ == "__main__":
    sys.exit(main())
