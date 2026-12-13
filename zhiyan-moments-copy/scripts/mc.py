"""朋友圈文案：按节日、晒单、招生、开业、上新、活动、日常七类出朋友圈文案模板（每类三版，没给的信息标【】）；
排朋友圈发圈计划 Excel（一天几条、什么时段发什么类型，节日和大促前三天预热）；检查朋友圈文案的折叠（超过 6 行显示「全文」）、
开头太长、广告法极限词、疗效收益承诺、诱导转发集赞、福利没写时间名额领法、最终解释权、抽奖超 5 万、招生承诺提分保过、
晒单露了顾客手机号、没填的【】、表情太多。不联网。"""
from __future__ import annotations

import argparse
import datetime as dt
import math
import re
import sys
from pathlib import Path

import hk_route as hk

TEXT_EXT = (".md", ".txt", ".docx")
SCENES = ("节日", "晒单", "招生", "开业", "上新", "活动", "日常")
WEEK = "一二三四五六日"
LINE_CHARS = 17  # 手机上朋友圈一行大约 17 个汉字

# ---------- 检查规则 ----------

INDUCE = [
    (r"(?:转发|分享)(?:到|至)?.{0,8}(?:朋友圈|微信群|群聊|好友).{0,12}(?:才能|才可|即可|就[能可送领]|送|领|得|抽|返|截图)", "转发朋友圈换奖励"),
    (r"集(?:满)?\s*\d*\s*个?赞|点赞.{0,6}(?:送|领|得|返|抽)|满\s*\d+\s*个?赞|第\s*\d+\s*个?赞", "集赞换奖励"),
    (r"(?:邀请|拉)\s*\d+\s*(?:个|位|名)?\s*(?:好友|人|朋友).{0,10}(?:送|领|得|免费|返|奖励)", "拉人换奖励"),
    (r"助力|砍一刀|帮(?:我)?砍", "助力、砍价"),
    (r"不转不是|转发.{0,6}(?:好运|平安|发财|保佑)|必须转发", "用好运、道德绑架让人转发"),
]
EXTREME = re.compile(r"全网最低|最低价|最便宜|最[好佳优强大全新美牛]|最健康|最有效|第一(?![次届期批轮名天位个项季节章条周步])|唯一|顶级|"
                     r"国家级|世界级|全网首发|首家|独家|极致|销量冠军|绝对|永久|万能|史无前例|100\s*%|百分百|零风险|天花板")
CLAIM = re.compile(r"治疗|治愈|根治|药到病除|抗癌|防癌|降血[压糖脂]|增高|丰胸|排毒|美白|祛斑|祛痘|去皱|瘦\s*\d+\s*斤|减\s*\d+\s*斤|"
                   r"提高免疫力|不生病|百病|稳赚|保本|躺赚|日入\s*\d+|月入\s*[\d一二三四五六七八九十几]+|年入|暴富|刷单|拉人头|零投资|"
                   r"代理.{0,4}(?:月入|躺赚)|无需囤货.{0,6}月入")
EDU = re.compile(r"包过|保过|稳过|必过|包录取|保录取|提分\s*\d+|提高\s*\d+\s*分|不过退款|名师押题|押中|考前密卷|清北名师|状元")
VAGUE_GIFT = re.compile(r"豪礼|神秘(?:大)?礼|惊喜(?:好)?礼|超多福利|福利多多|数量有限|名额有限|先到先得|限量(?!\s*\d)|送不停|大放送")
EXPLAIN = re.compile(r"最终解释权(?:归|属于)?.{0,10}")
GIFT = re.compile(r"送|福利|抽奖|免费|领取|红包|优惠券|券|折扣|\d+\s*折|秒杀|奖品|礼品|赠品|返现|满减|特价|团购|拼团")
PLACEHOLDER = re.compile(r"×{2,}|[xX]{3,}|XX(?![a-zA-Z])|某某|TODO|待补|待定|"
                         r"【[^】]{0,20}(?:填|写|如|什么|几|哪|称呼|名|日期|时间|待|某|…|多少|怎么|谁|原话|数量|价格|地址|规则|内容|"
                         r"一句|一个|一件|一两|规格|好在|不足|为什么|多久|反馈|感受|细节|回答|小事|主打|提醒|适合|退费|营业|/|／)[^】]{0,20}】")
ADDR = re.compile(r"\d+\s*(?:栋|幢|号楼|单元|室)|(?:路|街|巷|弄)\s*\d+\s*号")
TIME_RE = re.compile(r"\d{1,2}\s*月\s*\d{1,2}\s*[日号]|\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{1,2}[:：]\d{2}|\d{1,2}\s*点|今晚|今天|明天|"
                     r"本周[一二三四五六日]|周[一二三四五六日]|星期[一二三四五六日天]|截止|截至|有效期|\d+\s*号")
QUOTA_RE = re.compile(r"\d+\s*(?:名|份|个|位|张|件|人|单|套|盒)|前\s*\d+|共\s*\d+|限\s*\d+|名额\s*\d+|每人限|送完为止")
HOW_RE = re.compile(r"回复|扫码|下单|报名|参与方式|规则|私信|私聊|留言|评论|到店|出示|报「|报\"|备注|接龙")
PRIZE = re.compile(r"(?:价值|总价值|奖品价值|最高奖).{0,6}?(\d+(?:\.\d+)?)\s*(万)?\s*元")
PHONE = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")
IDNO = re.compile(r"(?<!\d)\d{17}[\dXx](?!\d)")
EMOJI = re.compile("[\U0001F300-\U0001FAFF☀-➿]")


def count(s):
    s = re.sub(r"\s+", "", s)
    ascii_n = sum(1 for c in s if ord(c) < 128)
    return len(s) - ascii_n + (ascii_n + 1) // 2


def screen_lines(text):
    """估算在手机朋友圈里占几行"""
    n = 0
    for line in text.strip().splitlines():
        n += max(1, math.ceil(count(line) / LINE_CHARS)) if line.strip() else 1
    return n


def guess_scene(text):
    for scene, pat in (("招生", r"招生|报名|开课|试听|课程|班|学员"), ("开业", r"开业|开张|新店|开门"), ("晒单", r"反馈|好评|回头客|晒单|买家秀|收到.{0,6}评价"),
                       ("活动", r"活动|满减|秒杀|折|优惠|抽奖|福利|券"), ("上新", r"上新|新品|到货|补货"), ("节日", r"快乐|节日|春节|新年|中秋|元旦|圣诞")):
        if re.search(pat, text):
            return scene
    return "日常"


def check_post(text, scene):
    res = []
    flat = re.sub(r"\s+", "", text)
    n = count(text)
    lines = screen_lines(text)
    first = next((l for l in text.strip().splitlines() if l.strip()), "")
    if lines > 6:
        res.append(("·", f"大约占 {lines} 行，超过 6 行朋友圈会折成「全文」，别人只看到前几行；重点放前 2～3 行"))
    if count(first) > 34:
        res.append(("·", f"第一行 {count(first)} 字，开头太长；第一行用一句话说清是什么事"))
    if n > 500:
        res.append(("·", f"{n} 字，太长了；长内容放图片里或者分几天发"))
    found = []
    for pat, name in INDUCE:
        m = re.search(pat, flat)
        if m:
            found.append(f"{name}（「{m[0][:24]}」）")
    if found:
        res.append(("⚠", "诱导分享：" + "；".join(found) + "。微信不允许用奖励引导转发朋友圈、集赞、拉人，被投诉会限制朋友圈或链接；奖励和转发脱钩"))
    ex = list(dict.fromkeys(EXTREME.findall(flat)))
    if ex:
        res.append(("⚠", f"有「{'」「'.join(ex)}」：做生意发的朋友圈也算广告，不能用绝对化用语；换成具体的事实（卖了多少单、比上月便宜多少）"))
    cl = list(dict.fromkeys(CLAIM.findall(flat)))
    if cl:
        res.append(("⚠", f"有「{'」「'.join(cl)}」：普通食品、化妆品不能说疗效，赚钱和做代理不能承诺收益，「刷单」「拉人头」本身违规；删掉或换成能证明的事实"))
    ed = list(dict.fromkeys(EDU.findall(flat)))
    if ed:
        res.append(("⚠", f"有「{'」「'.join(ed)}」：教育培训广告不能承诺考试通过、升学、提分，也不能用考试机构和名校名师的名义做保证"))
    gift = GIFT.findall(flat)
    if gift and (scene in ("活动", "开业") or re.search(r"送|抽奖|免费领|领取|秒杀|红包", flat)):
        miss = []
        if not TIME_RE.search(flat):
            miss.append("时间（哪天开始、哪天截止）")
        if not QUOTA_RE.search(flat):
            miss.append("名额或数量")
        if not HOW_RE.search(flat):
            miss.append("参与方式（到店报什么、私信还是下单备注）")
        if miss:
            res.append(("⚠", f"写了「{'」「'.join(dict.fromkeys(gift[:4]))}」，但没写清：{'、'.join(miss)}；说不清容易被说虚假宣传"))
    vg = list(dict.fromkeys(VAGUE_GIFT.findall(flat)))
    if vg:
        res.append(("⚠", f"「{'」「'.join(vg)}」太虚：写清送什么、送几份（如「帆布袋 1 个，前 30 名」）"))
    ep = EXPLAIN.search(flat)
    if ep:
        res.append(("⚠", f"「{ep[0]}」属于商家单方面的格式条款，不能免掉商家的责任；删掉，把规则写清楚"))
    if re.search(r"抽奖|抽\s*\d+\s*(?:名|位|人)|开奖|幸运", flat):
        for m in PRIZE.finditer(flat):
            if float(m[1]) * (10000 if m[2] else 1) > 50000:
                res.append(("✘", f"抽奖的「{m[0]}」超过 5 万元：抽奖式有奖销售最高奖不能超过 5 万元"))
    if re.search(r"原价|划线价|专柜价", flat) and not re.search(r"(?:原价|划线价|专柜价).{0,12}(?:近|过去)\s*\d+\s*天|成交|售价", flat):
        res.append(("·", "写了「原价」：原价要是最近真实卖过的价格，编一个高原价再打折属于价格欺诈"))
    ph = PHONE.findall(text)
    if ph and scene == "晒单":
        res.append(("⚠", f"晒单里有手机号 {ph[0][:3]}****{ph[0][-4:]}：顾客的手机号、姓名、地址要打码，截图也一样"))
    if scene == "晒单" and ADDR.search(text):
        res.append(("⚠", f"晒单里有详细地址「{ADDR.search(text)[0]}」：顾客的地址要删掉或打码"))
    if IDNO.search(text):
        res.append(("⚠", "有身份证号，发朋友圈前删掉或打码"))
    if scene == "晒单" and not re.search(r"同意|授权|打码|已隐去|匿名", flat):
        res.append(("·", "晒顾客的聊天和照片，先问一句能不能发，截图里的头像、昵称打码"))
    if re.search(r"https?://\S+", text):
        res.append(("·", "朋友圈里的网址点不开，换成小程序、公众号文章或图片"))
    emo = len(EMOJI.findall(text))
    if emo > 12:
        res.append(("·", f"表情 {emo} 个，太花了，像刷屏广告；留几个放在重点前面"))
    if re.search(r"[!！]{3,}", text):
        res.append(("·", "连着好几个感叹号，像硬广"))
    hp = list(dict.fromkeys(PLACEHOLDER.findall(text)))
    if hp:
        res.append(("✘", f"有没填的地方：{'、'.join(hp[:6])}"))
    order = {"✘": 0, "⚠": 1}
    return sorted(res, key=lambda x: order.get(x[0], 2))


def split_posts(text):
    parts = re.split(r"\n\s*(?:-{3,}|={3,}|—{2,}|\*{3,})\s*\n", "\n" + text.strip() + "\n")
    return [p.strip() for p in parts if p.strip()]


# ---------- 模板 ----------

TPL = {
    "节日": [
        "{fest}快乐！\n谢谢这段时间照顾{org}的每一位朋友，祝您和家人{fest}安康。",
        "今天是{fest}。\n{org}{fest}当天【营业时间】，【有节日福利就写清楚，没有就删掉这句】。\n祝大家{fest}快乐～",
        "{fest}的一点小心意：\n{date}到店或下单的朋友，送{gift}，共【几】份，送完为止。\n到店报「{fest}快乐」就行。",
    ],
    "晒单": [
        "今天收到【顾客称呼】的反馈：\n「【顾客原话】」\n谢谢信任～{product}【一句使用提醒】。\n（经顾客同意分享，已打码）",
        "这个月第【几】位回头客。\n{product}【这位顾客为什么又来买】。\n能被记住，比什么都开心。",
        "最近的反馈整理了一下：\n· 【好的反馈】\n· 【好的反馈】\n· 【有人提的不足】，我们【怎么改的】\n好的坏的都记下了。",
    ],
    "招生": [
        "{org}【课程名】{date}开课，【适合谁】。\n上课时间：【每周几、几点】\n地点：{addr}\n想了解的私信我，可以先来试听一节。",
        "【课程名】第【几】期报名中\n学什么：【一两句话】\n适合：【谁】\n时间：{date}开始，共【几】节\n费用：【多少钱，含不含教材】\n名额：【几】人，满了就停",
        "家长常问的几个问题：\n1. 几岁能学？【……】\n2. 不想学了能退吗？【退费规则】\n3. 一个班几个人？【……】\n别的问题直接私信我。",
    ],
    "开业": [
        "{org}{date}开业了！\n地址：{addr}\n营业时间：【……】\n开业这几天到店送{gift}，【送几份、到哪天】，欢迎来坐坐。",
        "筹备了【多久】，{org}终于要开门了。\n{date}开业，地址：{addr}。\n【店里主打什么】。到店报「朋友圈」送{gift}，每人一份，【几】号截止。",
        "新店开业，{date}见～\n📍{addr}",
    ],
    "上新": [
        "上新：{product}\n【规格 / 颜色 / 尺码】\n价格：【……】\n【一句话说清适合谁、哪里不一样】\n想看实物图私信我。",
        "{product}到了，自己先用了【几】天：\n· 【好在哪】\n· 【好在哪】\n· 【不足也写一句，更可信】\n需要的私信。",
        "老顾客问了好几次的{product}，补货了。\n【数量】，【价格】，要的私信～",
    ],
    "活动": [
        "【活动名】\n时间：{date}\n内容：【满多少减多少 / 第二件几折】\n参与方式：【到店 / 下单备注 / 私信】\n名额：【几份，送完为止】",
        "{date}店里有活动：送{gift}。\n【怎么参加】，每人限【几】份。\n活动内容以店里公示为准，有疑问随时问我。",
        "提前说一声：{date}{org}【活动内容】。\n要的可以先私信我登记，到时候直接留。",
    ],
    "日常": [
        "今天店里【一件小事】。\n【一句真实感受】。",
        "【备货 / 打包 / 上课】的一天。\n【一个细节】。",
        "最近被问得最多的问题：【问题】\n我的回答：【……】\n还有想问的，评论区告诉我。",
    ],
}


def make_posts(a):
    v = {
        "org": a.org or "【店名】", "fest": a.festival or "【节日】", "date": a.date or "【几月几号】",
        "addr": a.addr or "【地址】", "product": a.product or "【产品名】",
        "gift": a.gift or "【送什么】",
    }
    return [t.format(**v) for t in TPL[a.scene]]


# ---------- 发圈计划 ----------

LUNAR = {dt.date(2026, 2, 16): "除夕", dt.date(2026, 2, 17): "春节", dt.date(2026, 3, 3): "元宵节", dt.date(2026, 6, 19): "端午节",
         dt.date(2026, 8, 19): "七夕", dt.date(2026, 9, 25): "中秋节", dt.date(2027, 2, 5): "除夕", dt.date(2027, 2, 6): "春节",
         dt.date(2027, 2, 20): "元宵节", dt.date(2027, 6, 9): "端午节", dt.date(2027, 8, 8): "七夕", dt.date(2027, 9, 15): "中秋节",
         dt.date(2028, 1, 25): "除夕", dt.date(2028, 1, 26): "春节", dt.date(2028, 2, 9): "元宵节",
         dt.date(2026, 12, 22): "冬至", dt.date(2027, 12, 22): "冬至", dt.date(2027, 4, 5): "清明", dt.date(2028, 4, 4): "清明"}
FIXED = {(1, 1): "元旦", (2, 14): "情人节", (3, 8): "妇女节", (5, 1): "劳动节", (5, 20): "520", (6, 1): "儿童节", (6, 18): "618",
         (9, 10): "教师节", (10, 1): "国庆节", (11, 11): "双 11", (12, 12): "双 12", (12, 24): "平安夜", (12, 25): "圣诞节"}
BIG = ("春节", "618", "双 11", "双 12", "国庆节", "中秋节", "520", "情人节")
SLOTS = {1: ["20:30"], 2: ["12:00", "20:30"], 3: ["07:30", "12:00", "20:30"], 4: ["07:30", "12:00", "17:30", "21:00"]}
MIX = ["日常", "产品", "干货", "日常", "顾客反馈", "产品", "日常", "干货", "活动", "日常", "产品", "顾客反馈", "日常", "产品"]
WHAT = {
    "日常": ("店里、工作或生活里的一件真事", "现场图 1～3 张"),
    "产品": ("一个产品：适合谁、价格、和别的有什么不同", "实拍图 3～6 张"),
    "干货": ("回答一个顾客常问的问题", "一张文字卡片或步骤图"),
    "顾客反馈": ("顾客原话或聊天截图（先问能不能发，打码）", "截图 1～3 张"),
    "活动": ("活动写清时间、内容、名额、参与方式", "活动海报 1 张"),
    "节日": ("节日祝福 + 当天营业时间，有福利写清楚", "节日海报或门店图"),
    "预热": ("{h}活动预告：哪天、有什么、怎么参加", "预告海报 1 张"),
}


def nth_weekday(y, m, wd, n):
    d = dt.date(y, m, 1)
    d += dt.timedelta(days=(wd - d.weekday()) % 7)
    return d + dt.timedelta(weeks=n - 1)


def holiday(d):
    if d in LUNAR:
        return LUNAR[d]
    if (d.month, d.day) in FIXED:
        return FIXED[(d.month, d.day)]
    if d == nth_weekday(d.year, 5, 6, 2):
        return "母亲节"
    if d == nth_weekday(d.year, 6, 6, 3):
        return "父亲节"
    return ""


def build_plan(start, weeks, per_day):
    rows = []
    days = weeks * 7
    big = {}
    for i in range(days + 7):
        d = start + dt.timedelta(days=i)
        if holiday(d) in BIG:
            big[d] = holiday(d)
    k = 0
    for i in range(days):
        d = start + dt.timedelta(days=i)
        h = holiday(d)
        pre = next(((bh, (bd - d).days) for bd, bh in sorted(big.items()) if 1 <= (bd - d).days <= 3), None)
        for j, t in enumerate(SLOTS[per_day]):
            kind = MIX[k % len(MIX)]
            k += 1
            what, pic = WHAT[kind]
            if h and j == 0:
                kind, (what, pic) = "节日", WHAT["节日"]
            elif pre and j == len(SLOTS[per_day]) - 1:
                kind = "预热"
                what, pic = WHAT["预热"][0].format(h=pre[0]) + f"（还有 {pre[1]} 天）", WHAT["预热"][1]
            rows.append((d, f"周{WEEK[d.weekday()]}", h, t, kind, what, pic))
    return rows


def write_plan(out, start, weeks, per_day, org):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = Workbook()
    ws = wb.active
    ws.title = "发圈计划"
    ws.append(["日期", "星期", "节日", "时间", "类型", "发什么", "配图", "文案（写好贴这里）", "发了没"])
    fill = {"节日": "FCE9C8", "预热": "EEF4EF", "活动": "FFF4D6"}
    rows = build_plan(start, weeks, per_day)
    for d, wk, h, t, kind, what, pic in rows:
        ws.append([d, wk, h, t, kind, what, pic, "", ""])
        r = ws.max_row
        ws.cell(r, 1).number_format = "m月d日"
        if kind in fill:
            for c in ws[r]:
                c.fill = PatternFill("solid", fgColor=fill[kind])
        if wk in ("周六", "周日"):
            ws.cell(r, 2).font = Font(color="B0413E")
    thin = Side(style="thin", color="C8D3CC")
    for i, w in enumerate([9, 6, 8, 7, 9, 36, 18, 44, 7], 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    for row in ws.iter_rows():
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="center")
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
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
    dv = DataValidation(type="list", formula1='"✔"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"I2:I{len(rows) + 1}")
    last = len(rows) + 1
    ws.append([])
    ws.append(["", "", "", "", "已发", f'=COUNTIF(I2:I{last},"✔")&" / {len(rows)} 条"'])
    ws.cell(ws.max_row, 5).font = Font(bold=True)
    ws2 = wb.create_sheet("类型占比")
    ws2.append(["类型", "条数", "占比"])
    kinds = ["日常", "产品", "干货", "顾客反馈", "活动", "节日", "预热"]
    for i, kd in enumerate(kinds, 2):
        ws2.append([kd, f'=COUNTIF(发圈计划!E2:E{last},A{i})', f"=IF(SUM($B$2:$B${len(kinds) + 1})=0,\"\",B{i}/SUM($B$2:$B${len(kinds) + 1}))"])
        ws2.cell(i, 3).number_format = "0%"
    ws2.append([])
    ws2.append(["建议", "日常和干货占一半以上，产品和活动不超过一半；一天 1～3 条，不刷屏"])
    for col, w in zip("ABC", (12, 10, 10)):
        ws2.column_dimensions[col].width = w
    ws3 = wb.create_sheet("发圈要点")
    tips = [("时间", "早 7:30～8:30 通勤、午 12:00～13:00、晚 20:00～22:00 人最多；同一时段别连发"),
            ("开头", "超过 6 行会折成「全文」，前 2～3 行说清是什么事"),
            ("配图", "1、3、4、6、9 张排得整齐；实拍比网图可信"),
            ("福利", "写清送什么、几份、哪天截止、怎么参加；不写「豪礼」「数量有限」"),
            ("不要写", "最好、第一、全网最低；疗效；月入多少；转发集赞送；最终解释权归本店"),
            ("晒单", "顾客聊天和照片先问能不能发，头像、昵称、手机号打码"),
            ("互动", "评论里的问题当天回；节日少发广告，多发祝福和店里的真事")]
    ws3.append(["项目", "说明"])
    for t in tips:
        ws3.append(list(t))
    ws3.column_dimensions["A"].width = 10
    ws3.column_dimensions["B"].width = 80
    for w in (ws2, ws3):
        for row in w.iter_rows():
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="center")
        for c in w[1]:
            c.font = Font(bold=True)
    if org:
        ws.oddHeader.center.text = f"{org} 朋友圈发圈计划"
    wb.save(str(out))
    return rows


# ---------- 命令 ----------

SAMPLE = """🎉🎉🎉【开业大酬宾】🎉🎉🎉 全网最低价！小区门口的水果店今天正式开业啦，感谢各位街坊邻居一直以来的支持和厚爱，我们精选全国各地的优质水果，新鲜直达！！！
转发这条到朋友圈集满20个赞，截图给我就送价值58元的果切一份～
豪礼送不停，数量有限，先到先得！
我们家的橙子吃了能美白、提高免疫力！
抽奖一等奖价值6万元的欧洲游。
本活动最终解释权归本店所有。
---
今天收到老顾客的反馈：「橙子很甜，下次还买」
顾客电话 13812345678，地址幸福小区 3 栋。
"""


def read_doc(a):
    if a.text:
        return a.text.replace("\\n", "\n"), None
    if not a.file:
        raise hk.UserError("给一个文案文件（txt / md / Word），或者用 --text 直接贴；几条之间用一行 --- 隔开")
    f = hk.need_file(a.file, *TEXT_EXT)
    return hk.read_text(f), f


def parse_date(s):
    m = re.fullmatch(r"\s*(?:(\d{4})[-/.年])?\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*[日号]?\s*", s or "")
    if not m:
        raise hk.UserError(f"日期写成 2026-12-07 或 12月7日：「{s}」")
    today = dt.date.today()
    y = int(m[1]) if m[1] else today.year
    try:
        d = dt.date(y, int(m[2]), int(m[3]))
    except ValueError:
        raise hk.UserError(f"日期不存在：「{s}」")
    if not m[1] and d < today - dt.timedelta(days=30):
        d = d.replace(year=y + 1)
    return d


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "示例朋友圈.txt")
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"已存：{out}\n两条朋友圈（用 --- 隔开），故意写了折叠、极限词、集赞、福利不清、疗效、抽奖超额、最终解释权、晒单露手机号这些问题；")
    print(f"跑 check {out.name} 看看")
    return 0


def cmd_tpl(a):
    posts = make_posts(a)
    blocks = []
    for i, p in enumerate(posts, 1):
        res = [r for r in check_post(p, a.scene) if r[0] != "✘"]
        note = "".join(f"\n  {lv} {m}" for lv, m in res)
        blocks.append(f"==== {a.scene} 第 {i} 版（{count(p)} 字，约 {screen_lines(p)} 行）====\n{p}{note}")
    text = "\n\n".join(blocks) + "\n"
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"朋友圈_{a.scene}.txt")
    out.write_text(text, encoding="utf-8")
    print(text)
    blanks = list(dict.fromkeys(re.findall(r"【([^】]+)】", "\n".join(posts))))
    if blanks:
        print(f"【】里的换成真实情况：{'、'.join(blanks[:10])}")
    print("福利、价格、顾客原话只写真实的，不编。")
    print(f"已存：{out}")
    return 0


def cmd_plan(a):
    if not 1 <= a.weeks <= 26:
        raise hk.UserError("--weeks 写 1～26")
    if a.per_day not in SLOTS:
        raise hk.UserError("--per-day 写 1～4")
    start = parse_date(a.start) if a.start else dt.date.today() + dt.timedelta(days=(7 - dt.date.today().weekday()) % 7 or 7)
    name = re.sub(r'[\\/:*?"<>|\s]+', "", a.org or "")[:20]
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"朋友圈计划{('_' + name) if name else ''}.xlsx")
    rows = write_plan(out, start, a.weeks, a.per_day, a.org)
    end = start + dt.timedelta(days=a.weeks * 7 - 1)
    hs = list(dict.fromkeys(f"{d.month}月{d.day}日{h}" for d, _, h, *_ in rows if h))
    print(f"发圈计划：{start:%Y-%m-%d} 到 {end:%Y-%m-%d}，{a.weeks} 周，一天 {a.per_day} 条，共 {len(rows)} 条")
    print(f"时间：{'、'.join(SLOTS[a.per_day])}")
    print("类型轮换：日常、产品、干货、顾客反馈、活动（大约 5 : 4 : 2 : 2 : 1）")
    if hs:
        print(f"这段时间的节日：{'、'.join(hs)}（当天第一条换成节日，大促前三天最后一条换成预告）")
    print(f"已存：{out}")
    return 0


def cmd_check(a):
    text, f = read_doc(a)
    posts = split_posts(text)
    if not posts:
        raise hk.UserError("没读到文字")
    print(f"检查：{f.name if f else '贴的文字'}（{len(posts)} 条）\n")
    for i, p in enumerate(posts, 1):
        scene = a.scene or guess_scene(p)
        res = check_post(p, scene)
        head = re.sub(r"\s+", " ", p)[:24]
        print(f"第 {i} 条「{head}…」（按「{scene}」查，{count(p)} 字，约 {screen_lines(p)} 行）")
        for lv, m in res or [("✔", "没发现明显的问题")]:
            print(f"  {lv} {m}")
        print()
    if len(posts) > 1:
        sims = []
        for i in range(len(posts)):
            for j in range(i + 1, len(posts)):
                x = {posts[i][k:k + 4] for k in range(len(posts[i]) - 3)}
                y = {posts[j][k:k + 4] for k in range(len(posts[j]) - 3)}
                if x and y and len(x & y) / min(len(x), len(y)) > 0.6:
                    sims.append(f"第 {i + 1} 条和第 {j + 1} 条差不多")
        for s in sims:
            print(f"· {s}：一样的文字连着发，容易被折叠成一行，换个说法")
    print("只查常见的违规说法和写法，不保证不被折叠、不被投诉；做生意的朋友圈也受广告法管。")
    return 0


def doctor():
    import openpyxl
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="mc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="出写得有问题的示例朋友圈")
    c.add_argument("--out")
    c = s.add_parser("tpl", help="按场景出三版朋友圈文案")
    c.add_argument("--scene", choices=SCENES, default="日常")
    c.add_argument("--org", help="店名或自己的称呼")
    c.add_argument("--festival", help="节日名")
    c.add_argument("--date", help="日期（开业、开课、活动）")
    c.add_argument("--addr", help="地址")
    c.add_argument("--product", help="产品或课程名")
    c.add_argument("--gift", help="送什么（写具体：帆布袋 1 个）")
    c.add_argument("--out")
    c = s.add_parser("plan", help="出朋友圈发圈计划 Excel")
    c.add_argument("--start", help="从哪天开始，默认下周一")
    c.add_argument("--weeks", type=int, default=4)
    c.add_argument("--per-day", dest="per_day", type=int, default=2)
    c.add_argument("--org", help="店名")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查朋友圈文案（几条用 --- 隔开）")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--scene", choices=SCENES)
    return hk.run(p, {"sample": cmd_sample, "tpl": cmd_tpl, "plan": cmd_plan, "check": cmd_check}, argv)


if __name__ == "__main__":
    sys.exit(main())
