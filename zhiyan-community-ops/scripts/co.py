"""社群运营·私域：出社群 SOP 和活动日历 Excel（每日时段 SOP、按周轮换的内容日历和节日节点、新人 7 天、数据周表）；
出欢迎语、群规、自我介绍、活动公告模板；检查群发文案里的诱导分享（集赞、拉人进群送）、广告法极限词、站外导流、
福利说不清（没写时间名额领取方式、豪礼数量有限、最终解释权）、抽奖最高奖超 5 万、疗效和收益承诺。不联网。"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from pathlib import Path

import hk_route as hk

TEXT_EXT = (".md", ".txt", ".docx")
TYPES = ("通用", "电商", "知识付费", "门店", "母婴")
PLATFORMS = ("微信", "企业微信", "QQ", "抖音", "小红书", "淘宝", "快手", "其他")
WEEK = "一二三四五六日"

# ---------- 检查规则 ----------

INDUCE = [
    (r"(?:转发|分享)(?:到|至)?.{0,8}(?:朋友圈|微信群|群聊|好友|群里).{0,12}(?:才能|才可|即可|就[能可送领]|送|领|得|抽|返|截图)", "转发朋友圈或群换奖励"),
    (r"集(?:满)?\s*\d*\s*个?赞|点赞.{0,6}(?:送|领|得|返|抽)|满\s*\d+\s*个?赞", "集赞换奖励"),
    (r"(?:邀请|拉)\s*\d+\s*(?:个|位|名)?\s*(?:好友|人|朋友|新人).{0,10}(?:进群|入群|助力|关注)?.{0,6}(?:送|领|得|免费|返|奖励|解锁)", "拉人换奖励"),
    (r"(?:好友|朋友)?助力|砍一刀|帮(?:我)?砍|帮忙点一下", "助力、砍价"),
    (r"不转不是|转发.{0,6}(?:好运|平安|发财|保佑)|必须转发|转发后截图", "用好运、道德绑架让人转发"),
]
EXTREME = re.compile(r"全网最低|最低价|最便宜|最[好佳优强大全新]|第一(?![次届期批轮名天位个项季节章条周])|唯一|顶级|国家级|世界级|全网首发|首家|独家|极致|销量冠军|绝对|永久|万能|史无前例|100%|百分百|零风险")
DIVERT = re.compile(r"加(?:我)?(?:微信|vx|VX|wx|WX|微|V|v|威|薇|卫星)|[vV][xX]\s*[:：]?|[wW][xX]\s*[:：]|➕\s*[vV]|十\s*[vV]|微信号|私聊|私信我|扫码加|二维码|淘口令|复制.{0,10}打开.{0,4}(?:淘宝|抖音|拼多多|京东|手机淘宝)|抖音搜|快手搜|小红书搜|拼多多搜|点(?:击)?链接|网盘|QQ\s*群|q群")
VAGUE_GIFT = re.compile(r"豪礼|大礼包(?!\s*[（(：:])|神秘(?:大)?礼|惊喜(?:好)?礼|超多福利|福利多多|数量有限|名额有限|先到先得|限量(?!\s*\d)|送不停|大放送")
EXPLAIN = re.compile(r"最终解释权(?:归|属于)?.{0,10}(?:所有)?")
CLAIM = re.compile(r"治疗|治愈|根治|药到病除|抗癌|防癌|降血压|降血糖|降血脂|增高|丰胸|排毒|减肥\s*\d+\s*斤|瘦\s*\d+\s*斤|提高免疫力|不生病|包治|百病|稳赚|保本|零风险|高回报|日入\s*\d+|月入\s*\d+|躺赚|刷单|返利|拉人头|躺着赚")
GIFT = re.compile(r"送|福利|抽奖|免费|领取|红包|优惠券|券|折扣|\d+\s*折|秒杀|奖品|礼品|赠品|返现|满减|特价|团购|拼团")
PLACEHOLDER = re.compile(r"×{2,}|[xX]{3,}|XX(?![a-zA-Z])|某某|TODO|待补|待定|【[^】]{0,16}(?:填|写|如|什么|几|哪|称呼|名|日期|时间|待|某)[^】]{0,16}】")
TIME_RE = re.compile(r"\d{1,2}\s*月\s*\d{1,2}\s*[日号]|\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{1,2}[:：]\d{2}|\d{1,2}\s*点|今晚|今天|明天|本周[一二三四五六日]|周[一二三四五六日]|星期[一二三四五六日天]|截止|截至|有效期")
QUOTA_RE = re.compile(r"\d+\s*(?:名|份|个|位|张|件|人|单|套|盒)|前\s*\d+|共\s*\d+|限\s*\d+|名额\s*\d+|每人限")
HOW_RE = re.compile(r"回复|扫码|下单|报名|参与方式|参与规则|规则|怎么领|如何领|私聊|接龙|填写|点击|评论|打卡|到店|出示|截图")
CLAIM_RE = re.compile(r"领取|发放|发货|兑奖|核销|有效期|到店使用|自动到账|快递|邮寄|开奖|公布|中奖名单|几天内|工作日内")
PRIZE = re.compile(r"(?:价值|总价值|奖品价值|最高奖).{0,6}?(\d+(?:\.\d+)?)\s*(万)?\s*元")


def count(s):
    return len(re.sub(r"\s", "", s))


def guess_kind(text):
    score = {"群规": len(re.findall(r"群规|禁止|不得|违规|移出|踢|警告|请勿", text)),
             "欢迎语": len(re.findall(r"欢迎|新人|新朋友|入群|进群|加入", text)),
             "活动": len(re.findall(r"活动|福利|抽奖|秒杀|优惠|报名|开奖|领取|红包", text))}
    k = max(score, key=score.get)
    return k if score[k] else "群发"


def check_copy(text, kind, platform):
    res = []
    flat = re.sub(r"\s+", "", text)
    # 诱导分享
    found = []
    for pat, name in INDUCE:
        m = re.search(pat, flat)
        if m:
            found.append(f"{name}（「{m[0][:24]}」）")
    if found:
        res.append(("⚠", "诱导分享：" + "；".join(found) + "。微信的外部链接规范不允许用奖励引导转发朋友圈、拉人、集赞，被举报会限制链接或群功能；"
                    "改成「觉得有用可以分享给需要的朋友」，奖励跟分享脱钩"))
    # 极限词
    ex = list(dict.fromkeys(EXTREME.findall(flat)))
    if ex:
        res.append(("⚠", f"有「{'」「'.join(ex)}」：广告法不能用绝对化用语，换成具体的事实（比上月降了 20 元、卖出 3000 单）"))
    # 站外导流
    dv = list(dict.fromkeys(DIVERT.findall(flat)))
    if dv:
        if platform in ("抖音", "小红书", "淘宝", "快手"):
            res.append(("⚠", f"有{'、'.join('「' + d + '」' for d in dv[:6])}：{platform}的群里引导加微信、去别的平台属于站外导流，轻则删内容，重则限流封号；"
                        "要留联系方式走平台允许的方式（主页、官方私信、店铺客服）"))
        elif any(re.search(r"淘口令|淘宝|抖音|拼多多|京东|快手|小红书", d) for d in dv):
            res.append(("·", f"有{'、'.join('「' + d + '」' for d in dv[:6])}：微信里发淘口令、别的平台链接，容易被屏蔽或折叠，换成小程序或图片说明"))
        if re.search(r"[vV][xX]|➕\s*[vV]|十\s*[vV]|薇|威|卫星", "".join(dv)) and platform not in ("抖音", "小红书", "淘宝", "快手"):
            res.append(("·", "用「vx、薇、➕V」这类谐音写微信：在微信群里没必要，直接写「加我微信」；在别的平台用谐音躲审核，一样会被认出来"))
    # 福利说清楚
    gift = GIFT.findall(flat)
    if gift and (kind == "活动" or (kind == "群发" and len(gift) >= 2 and re.search(r"送|抽奖|免费领|领取|秒杀|开奖|红包", flat))):
        miss = []
        if not TIME_RE.search(flat):
            miss.append("时间（几号几点开始、到哪天截止）")
        if not QUOTA_RE.search(flat):
            miss.append("名额或数量（送多少份）")
        if not HOW_RE.search(flat):
            miss.append("参与方式（回复什么、怎么报名）")
        if not CLAIM_RE.search(flat):
            miss.append("怎么领、什么时候发")
        if miss:
            res.append(("⚠", f"写了「{'」「'.join(dict.fromkeys(gift[:4]))}」，但没写清：{'、'.join(miss)}；福利说不清最容易引起群里争吵和投诉"))
    vg = list(dict.fromkeys(VAGUE_GIFT.findall(flat)))
    if vg:
        res.append(("⚠", f"「{'」「'.join(vg)}」说得太虚：写清送什么、送几份（如「保温杯 1 个，前 30 名」），数量有限就写具体数"))
    ep = EXPLAIN.search(flat)
    if ep:
        res.append(("⚠", f"「{ep[0]}」属于商家单方面的格式条款，不能免掉商家的责任，多地市场监管部门点名过；删掉，把规则写清楚"))
    if re.search(r"抽奖|抽\s*\d+\s*(?:名|位|人)|开奖|幸运", flat):
        for m in PRIZE.finditer(flat):
            v = float(m[1]) * (10000 if m[2] else 1)
            if v > 50000:
                res.append(("✘", f"抽奖的「{m[0]}」超过 5 万元：反不正当竞争法规定抽奖式有奖销售最高奖不能超过 5 万元"))
    cl = list(dict.fromkeys(CLAIM.findall(flat)))
    if cl:
        res.append(("⚠", f"有「{'」「'.join(cl)}」：普通食品、化妆品不能说疗效，理财和赚钱不能承诺收益，「刷单」「拉人头」本身就违规；删掉或换成能证明的事实"))
    # 类型相关
    n = count(text)
    if kind == "欢迎语":
        if n > 200:
            res.append(("·", f"欢迎语 {n} 字，新人进群一屏看不完；留三件事：欢迎、这个群是干什么的、先做什么（看群公告、改备注、领新人福利）"))
        if not re.search(r"群公告|群规|改备注|备注|自我介绍|新人福利|置顶|先看", flat):
            res.append(("·", "欢迎语没告诉新人先做什么；加一句「先看群公告」「改个备注：城市-名字」「回复 1 领新人福利」"))
    if kind == "群规":
        if not re.search(r"警告|提醒|移出|踢|处理|禁言", flat):
            res.append(("⚠", "群规没写违规了怎么处理；写清「第一次私聊提醒，第二次移出」，执行起来才有依据"))
        rules = re.findall(r"(?:^|\n)\s*(?:\d+|[一二三四五六七八九十]+)[.、．)）]", text)
        if len(rules) > 10:
            res.append(("·", f"群规 {len(rules)} 条，太多了没人看；留最重要的 5～7 条"))
    if re.search(r"直接踢|立即踢|一律踢|后果自负|拉黑", flat):
        res.append(("·", "「直接踢」「后果自负」口气太硬；规矩可以严，说法客气点，新人更愿意留下"))
    at = len(re.findall(r"@所有人|@全体成员|@全员", text))
    if at >= 2:
        res.append(("·", f"一条里 @所有人 {at} 次；@所有人一天最多一两次，多了大家会屏蔽群"))
    links = re.findall(r"https?://\S+", text)
    if links and platform in ("微信", "企业微信"):
        res.append(("·", f"有 {len(links)} 个网址：群里的外链点开率低，还可能被拦截；能用小程序、公众号文章或图片代替就换"))
    ph = list(dict.fromkeys(PLACEHOLDER.findall(text)))
    if ph:
        res.append(("✘", f"有没填的地方：{'、'.join(ph[:6])}"))
    if kind in ("群发", "活动") and n > 400:
        res.append(("·", f"一条 {n} 字，群里刷一屏就没人看完；重点放前三行，细节放图片或群公告"))
    emo = len(re.findall(r"[\U0001F300-\U0001FAFF☀-➿]", text))
    if emo > 15:
        res.append(("·", f"表情符号 {emo} 个，太花了，挑几个放在重点前面就行"))
    order = {"✘": 0, "⚠": 1}
    return sorted(res, key=lambda x: order.get(x[0], 2))


# ---------- 模板 ----------

TOPIC = {"通用": "交流{topic}、不定期发福利", "电商": "第一时间看新品、领专属优惠券、问售后", "知识付费": "跟课打卡、提问答疑、领学习资料",
         "门店": "看到店优惠、预约、领会员福利", "母婴": "交流育儿经验、看好物推荐、领新人福利"}
RULE_EXTRA = {"通用": [], "电商": ["售后问题请私聊客服（{owner}），我们会一对一处理，不在群里争论"],
              "知识付费": ["课程资料只限本群同学学习用，请勿外传、转卖"], "门店": ["预约到店请提前一天在群里或私聊{owner}"],
              "母婴": ["群里的育儿经验只供参考，孩子不舒服请及时就医；群里不推荐、不买卖药品"]}


def make_templates(a):
    name = a.name or "【群名】"
    org = a.org or "【店名或品牌】"
    owner = a.owner or "【群主或客服称呼】"
    gift = a.gift or "【新人福利，如：无门槛 10 元券 1 张】"
    topic = a.topic or "【这个群主要做什么】"
    t = a.type
    what = TOPIC[t].format(topic=topic) if t != "通用" or a.topic else topic
    rules = ["进群后请把群昵称改成「城市-名字」，方便大家称呼",
             "不发广告、链接、二维码，不私加群友推销（发现请告诉群主）",
             "不发政治、色情、谣言和与本群无关的内容",
             "有问题直接在群里问，或者私聊" + owner + "，工作时间 2 小时内回复",
             "友好交流，不人身攻击，有分歧私下沟通"]
    rules += [r.format(owner=owner) for r in RULE_EXTRA[t]]
    today = dt.date.today()
    sat = today + dt.timedelta(days=(5 - today.weekday()) % 7 or 7)
    sun = sat + dt.timedelta(days=1)
    rule_txt = "\n".join(f"{i}. {r}" for i, r in enumerate(rules, 1))
    blocks = [
        ("欢迎语·简洁版", f"欢迎新朋友 @新人 加入「{name}」！这里是{org}的群，平时{what}。\n先看一下群公告，把群昵称改成「城市-名字」就好～"),
        ("欢迎语·热情版", f"热烈欢迎 @新人 🎉\n「{name}」又多了一位新朋友！\n在这里你可以：{what}。\n有问题随时 @{owner}，第一次来可以做个简单的自我介绍，大家认识一下～"),
        ("欢迎语·带新人福利", f"欢迎 @新人 加入「{name}」！\n新人福利：{gift}，私聊{owner}回复「新人」领取，7 天内有效。\n群公告里有群规和本周安排，记得看一下～"),
        ("群公告·群规", f"「{name}」群规\n\n{rule_txt}\n\n违规的第一次私聊提醒，第二次请出群，感谢大家一起维护～\n群主：{owner}"),
        ("入群自我介绍模板", "📝 自我介绍\n称呼：\n城市：\n做什么的 / 孩子几岁 / 在学什么：\n进群想了解：\n一个小爱好："),
        ("活动公告模板", f"🎁 {name}活动：【活动名称】\n\n时间：【{sat.month} 月 {sat.day} 日（周六）20:00】开始，【{sun.month} 月 {sun.day} 日（周日）22:00】截止\n"
                    "福利：【送什么】，共【几】份\n参与方式：【在群里回复「报名」/ 接龙 / 下单截图】\n"
                    f"怎么领：【开奖时间和方式，中奖名单群里公布，几天内发货 / 到店核销】\n其他：每人限参与 1 次；有问题私聊{owner}"),
        ("每周预告模板", f"📅 本周预告\n周一：【干货主题】\n周三：【互动话题】\n周五 20:00：【福利活动】\n周日：【一周回顾】\n想看什么内容，评论区告诉{owner}～"),
        ("沉默群友私聊唤醒", f"Hi【称呼】，我是{org}的{owner}。最近群里在【最近的活动或内容】，给你留了【一份资料 / 一张券】，需要的话回我「要」就发你～不打扰你的话也欢迎随时来群里聊聊。"),
    ]
    return blocks


# ---------- 日历 ----------

LUNAR = {dt.date(2026, 2, 17): "春节", dt.date(2026, 3, 3): "元宵节", dt.date(2026, 6, 19): "端午节", dt.date(2026, 8, 19): "七夕",
         dt.date(2026, 9, 25): "中秋节", dt.date(2027, 2, 6): "春节", dt.date(2027, 2, 20): "元宵节", dt.date(2027, 6, 9): "端午节",
         dt.date(2027, 8, 8): "七夕", dt.date(2027, 9, 15): "中秋节", dt.date(2028, 1, 26): "春节"}
FIXED = {(1, 1): "元旦", (2, 14): "情人节", (3, 8): "妇女节", (3, 15): "消费者权益日", (5, 1): "劳动节", (5, 20): "520",
         (6, 1): "儿童节", (6, 18): "618", (9, 10): "教师节", (10, 1): "国庆节", (11, 11): "双 11", (12, 12): "双 12",
         (12, 24): "平安夜", (12, 25): "圣诞节"}
BIG = ("春节", "618", "双 11", "双 12", "国庆节", "中秋节")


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
    if d == nth_weekday(d.year, 11, 3, 4):
        return "感恩节"
    return ""


ROTA = {  # 周一到周日：(主题, 早, 中, 晚)
    "通用": [("本周预告", "早安 + 本周安排", "干货：一个实用技巧", "话题：本周想聊什么"), ("话题互动", "早安 + 行业小新闻", "话题讨论", "群友分享"),
           ("案例分享", "早安 + 一句话干货", "用户案例 / 群友故事", "答疑"), ("干货日", "早安", "干货长文或图解", "答疑"),
           ("福利日", "早安 + 福利预告", "福利规则说明", "20:00 福利活动"), ("轻松日", "周末早安", "轻松话题 / 小调查", "晚安"),
           ("一周回顾", "周日早安", "本周精华整理", "下周预告")],
    "电商": [("上新预告", "早安 + 本周上新", "新品图文", "新品答疑"), ("用法种草", "早安", "使用技巧 / 搭配", "买家问题集中回复"),
           ("买家秀", "早安", "晒单征集", "抽晒单好评送小样"), ("知识日", "早安", "选购知识 / 避坑", "答疑"),
           ("秒杀日", "早安 + 今晚秒杀预告", "秒杀商品和规则", "20:00 限时秒杀"), ("周末团购", "周末早安", "团购接龙", "接龙截止提醒"),
           ("一周回顾", "周日早安", "本周热卖", "下周上新预告")],
    "知识付费": [("本周学习计划", "早安 + 本周学习计划", "知识点讲解", "打卡提醒"), ("打卡日", "早安", "作业 / 练习", "打卡点评"),
             ("答疑日", "早安", "收集问题", "20:00 集中答疑"), ("干货日", "早安", "资料包分享", "打卡提醒"),
             ("直播日", "早安 + 直播预告", "直播大纲", "20:00 直播"), ("复习日", "周末早安", "本周重点回顾", "优秀作业展示"),
             ("一周总结", "周日早安", "打卡排行", "下周预告")],
    "门店": [("本周预告", "早安 + 本周到店福利", "新品 / 新服务", "预约提醒"), ("顾客故事", "早安", "顾客好评 / 前后对比", "答疑"),
           ("会员日", "早安 + 会员日提醒", "会员专享价", "到店核销提醒"), ("知识日", "早安", "保养 / 使用小知识", "答疑"),
           ("周末预约", "早安", "周末预约接龙", "预约确认"), ("到店日", "周末早安", "门店现场图", "晚安"),
           ("一周回顾", "周日早安", "本周顾客晒图", "下周预告")],
    "母婴": [("本周预告", "早安 + 本周安排", "育儿知识", "话题：宝宝这周的变化"), ("问答日", "早安", "收集育儿问题", "20:00 集中答疑"),
           ("好物分享", "早安", "好物测评 / 避坑", "群友晒图"), ("知识日", "早安", "辅食 / 早教小知识", "答疑"),
           ("福利日", "早安 + 福利预告", "福利规则说明", "20:00 福利活动"), ("亲子日", "周末早安", "周末亲子活动推荐", "晚安"),
           ("一周回顾", "周日早安", "本周精华", "下周预告")],
}
SOP = [("07:30-08:30", "早安 + 今日安排", "早上好！今天群里有：……", "固定时间发，养成习惯；不 @所有人"),
       ("12:00-13:00", "干货 / 话题", "今天聊一个问题：……你们平时怎么做？", "一条讲一件事，配图；抛出问题让人接"),
       ("18:00", "晚间活动预热", "今晚 8 点群里有……，记得来", "提前两小时预热，写清时间和福利"),
       ("20:00-21:00", "活动 / 互动 / 答疑", "按日历当天的安排", "一周最多两次 @所有人"),
       ("22:00", "晚安 + 今日总结", "今天群里聊了……，没看到的翻一下～晚安", "把当天精华整理一句话"),
       ("新人进群", "发欢迎语 + 引导看群公告", "见模板「欢迎语」", "进群 10 分钟内欢迎；新人福利 7 天内领"),
       ("群友提问", "工作时间 2 小时内回复", "收到～这个问题我私聊你", "售后、投诉转私聊，不在群里争论"),
       ("有人发广告", "私聊提醒，第二次请出群", "你好，群里不发广告哦，第二次就要请出群啦", "按群规执行，处理完在群里说一句"),
       ("每周日", "看数据、调整下周日历", "填「数据」表", "退群多的那天发了什么，下周避开")]
NEWBIE = [("第 0 天（进群）", "欢迎语 + 引导看群公告、改昵称", "发新人福利领取方式"), ("第 1 天", "私聊问一句需求：为什么进群、想了解什么", "按需求打标签"),
          ("第 2 天", "推一篇最受欢迎的干货 / 案例", "看是否回复"), ("第 3 天", "邀请参加一次群内互动（话题、接龙）", "第一次发言最关键"),
          ("第 4 天", "提醒新人福利快到期", "不要连续推销"), ("第 5 天", "发一个真实用户案例", ""), ("第 6 天", "邀请参加本周福利活动", ""),
          ("第 7 天", "回访：群里内容有没有用、想看什么", "记录反馈，调整日历")]


def build_calendar(start, weeks, t):
    rows = []
    big = {}
    for i in range(weeks * 7 + 7):  # 往后多看一周，好标预热
        d = start + dt.timedelta(days=i)
        h = holiday(d)
        if h in BIG:
            big[d] = h
    for i in range(weeks * 7):
        d = start + dt.timedelta(days=i)
        theme, morning, noon, night = ROTA[t][d.weekday()]
        h = holiday(d)
        note = ""
        if h:
            theme = f"{h}"
            noon = f"{h}主题内容 / 祝福"
            night = f"{h}活动（福利写清时间、名额、领法）" if h not in ("教师节", "儿童节") else f"{h}话题互动"
            if h in ("春节", "国庆节"):
                note = "假期群里人少，内容轻一点，提前排好定时消息"
        else:
            for bd, bh in big.items():
                gap = (bd - d).days
                if 1 <= gap <= 3:
                    theme = f"{bh}预热（还有 {gap} 天）"
                    night = f"{bh}活动预告、提前领券 / 报名"
                    break
        rows.append((d, f"周{WEEK[d.weekday()]}", h, theme, morning, noon, night, note))
    return rows


def _style_sheet(ws, widths, head_row=1):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="C8D3CC")
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    for row in ws.iter_rows(min_row=head_row):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="center")
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
    for c in ws[head_row]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E6B4F")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.freeze_panes = ws.cell(head_row + 1, 1)


def write_plan(out, name, t, start, weeks, owner):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "活动日历"
    ws.append(["日期", "星期", "节日 / 节点", "当天主题", "早 8:00", "中 12:00", "晚 20:00", "负责人", "完成", "备注"])
    hl = PatternFill("solid", fgColor="FCE9C8")
    pre = PatternFill("solid", fgColor="EEF4EF")
    for d, wk, h, theme, mo, no, ni, note in build_calendar(start, weeks, t):
        ws.append([d, wk, h, theme, mo, no, ni, owner, "", note])
        r = ws.max_row
        ws.cell(r, 1).number_format = "m月d日"
        if h:
            for c in ws[r]:
                c.fill = hl
        elif "预热" in theme:
            for c in ws[r]:
                c.fill = pre
        if wk in ("周六", "周日"):
            ws.cell(r, 2).font = Font(color="B0413E")
    _style_sheet(ws, [10, 6, 12, 22, 20, 24, 30, 10, 6, 26])
    ws2 = wb.create_sheet("每日 SOP")
    ws2.append(["时间 / 场景", "做什么", "示例话术", "注意"])
    for row in SOP:
        ws2.append(list(row))
    _style_sheet(ws2, [14, 26, 40, 40])
    ws3 = wb.create_sheet("新人 7 天")
    ws3.append(["第几天", "做什么", "注意", "完成"])
    for row in NEWBIE:
        ws3.append(list(row) + [""])
    _style_sheet(ws3, [16, 44, 30, 8])
    ws4 = wb.create_sheet("数据")
    ws4.append(["周次", "开始日期", "期初人数", "新进", "退群", "期末人数", "退群率", "发言人数", "活跃率", "下单人数", "转化率", "销售额（元）", "这周发生了什么"])
    for w in range(weeks):
        r = w + 2
        ws4.append([f"第 {w + 1} 周", start + dt.timedelta(weeks=w), None if w else "", "", "", f"=IF(C{r}=\"\",\"\",C{r}+D{r}-E{r})",
                    f"=IF(N(C{r})=0,\"\",E{r}/C{r})", "", f"=IF(N(F{r})=0,\"\",H{r}/F{r})", "", f"=IF(N(F{r})=0,\"\",J{r}/F{r})", "", ""])
        if w:
            ws4.cell(r, 3).value = f"=F{r - 1}"
        ws4.cell(r, 2).number_format = "m月d日"
        for col in (7, 9, 11):
            ws4.cell(r, col).number_format = "0.0%"
    tr = weeks + 2
    ws4.append(["合计", "", "", f"=SUM(D2:D{tr - 1})", f"=SUM(E2:E{tr - 1})", "", "", "", "", f"=SUM(J2:J{tr - 1})", "", f"=SUM(L2:L{tr - 1})", ""])
    for c in ws4[tr]:
        c.font = Font(bold=True)
    _style_sheet(ws4, [9, 10, 9, 7, 7, 9, 8, 9, 8, 9, 8, 12, 30])
    ws4.cell(tr + 2, 1).value = "第 1 周的期初人数手填，后面自动接上周期末；活跃率 = 发言人数 ÷ 期末人数，转化率 = 下单人数 ÷ 期末人数。"
    wb.save(str(out))


# ---------- 命令 ----------

SAMPLE = """🔥🔥【双12福利大放送】🔥🔥 @所有人 @所有人

全网最低价！宝宝辅食机今晚秒杀，数量有限，先到先得！
转发这条到朋友圈集满30个赞，截图发群里就送神秘大礼一份～
邀请3个好友进群，免费领价值199元的辅食工具套装！

本产品能提高免疫力，宝宝吃了不生病。
抽奖一等奖价值6万元的家庭旅行！
想要更多优惠加我vx：baby2026，或者复制淘口令打开淘宝。

本活动最终解释权归本店所有。
"""


def read_doc(a):
    if getattr(a, "text", None):
        return a.text.replace("\\n", "\n"), Path.cwd() / "文案.txt"
    if not a.file:
        raise hk.UserError("给一个文案文件（txt / md / Word），或者用 --text 直接贴")
    f = hk.need_file(a.file, *TEXT_EXT)
    return hk.read_text(f), f


def parse_date(s):
    m = re.match(r"^\s*(?:(\d{4})[-/.年])?\s*(\d{1,2})[-/.月]\s*(\d{1,2})[日号]?\s*$", s or "")
    if not m:
        raise hk.UserError(f"日期写成 2026-12-07 或 12月7日：「{s}」")
    y = int(m[1]) if m[1] else dt.date.today().year
    try:
        return dt.date(y, int(m[2]), int(m[3]))
    except ValueError:
        raise hk.UserError(f"日期不存在：「{s}」")


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "示例群发文案.txt")
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"示例文案：{out}（故意写了集赞、拉人进群送、极限词、谐音导流、福利说不清、疗效、抽奖超 5 万、最终解释权）")
    print(f"接着跑：check {out.name}")
    return 0


def cmd_plan(a):
    t = a.type
    if a.start:
        start = parse_date(a.start)
    else:
        today = dt.date.today()
        start = today + dt.timedelta(days=(7 - today.weekday()) % 7 or 7)
    weeks = max(1, min(a.weeks, 26))
    name = a.name or "社群"
    safe = re.sub(r"[\\/:*?<>|\s]+", "", name)[:20]
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"社群运营_{safe}.xlsx")
    write_plan(out, name, t, start, weeks, a.owner or "")
    end = start + dt.timedelta(days=weeks * 7 - 1)
    hs = [(d, h) for d, _, h, *_ in build_calendar(start, weeks, t) if h]
    print(f"「{name}」{t}社群，{start.month}月{start.day}日（周{WEEK[start.weekday()]}）到 {end.month}月{end.day}日，{weeks} 周")
    print("每周轮换：" + "、".join(f"周{WEEK[i]} {r[0]}" for i, r in enumerate(ROTA[t])))
    if hs:
        print("这段时间的节日节点：" + "、".join(f"{d.month}/{d.day} {h}" for d, h in hs))
    print(f"Excel：{out}（活动日历、每日 SOP、新人 7 天、数据周表）")
    if start.year >= 2028 or end.year >= 2028:
        print("· 春节、端午、中秋这些农历节日只算到 2028 年春节，之后的自己补上")
    return 0


def cmd_tpl(a):
    blocks = make_templates(a)
    name = a.name or "社群"
    safe = re.sub(r"[\\/:*?<>|\s]+", "", name)[:20]
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"社群模板_{safe}.txt")
    text = "\n\n".join(f"==== {k} ====\n{v}" for k, v in blocks) + "\n"
    out.write_text(text, encoding="utf-8")
    print(text)
    blanks = list(dict.fromkeys(re.findall(r"【([^】]+)】", text)))
    if blanks:
        print(f"【】里的换成自己的：{'、'.join(blanks[:8])}")
    print(f"已存：{out}")
    return 0


def cmd_check(a):
    text, f = read_doc(a)
    kind = a.kind or guess_kind(text)
    res = check_copy(text, kind, a.platform)
    print(f"检查：{f.name}（按「{kind}」查，平台：{a.platform}；{count(text)} 字）")
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")
    print("\n只查常见的违规说法和写法；平台规则会变，大型活动发之前再看一遍平台最新规定。")
    return 0


def doctor():
    import openpyxl
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="co.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="出一条写得有问题的示例群发文案")
    c.add_argument("--out")
    c = s.add_parser("plan", help="出社群 SOP 和活动日历 Excel")
    c.add_argument("--name", help="群名")
    c.add_argument("--type", choices=TYPES, default="通用")
    c.add_argument("--start", help="从哪天开始，默认下周一")
    c.add_argument("--weeks", type=int, default=4)
    c.add_argument("--owner", help="负责人")
    c.add_argument("--out")
    c = s.add_parser("tpl", help="出欢迎语、群规、自我介绍、活动公告模板")
    c.add_argument("--name", help="群名")
    c.add_argument("--type", choices=TYPES, default="通用")
    c.add_argument("--org", help="店名或品牌")
    c.add_argument("--owner", help="群主或客服称呼")
    c.add_argument("--gift", help="新人福利")
    c.add_argument("--topic", help="这个群主要做什么（通用群用）")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查群发文案、欢迎语、群规")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--kind", choices=("群发", "活动", "欢迎语", "群规"))
    c.add_argument("--platform", choices=PLATFORMS, default="微信")
    return hk.run(p, {"sample": cmd_sample, "plan": cmd_plan, "tpl": cmd_tpl, "check": cmd_check}, argv)


if __name__ == "__main__":
    sys.exit(main())
