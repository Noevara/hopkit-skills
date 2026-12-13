"""爆款内容预检：发布前把文案过一遍。

内置小红书、抖音、视频号、公众号、微博五套发布规则：极限词、绝对化用语、诱导互动和诱导分享、
站外导流、医疗/减肥/金融承诺、抽奖上限（5 万）、未成年人、资质要求。
读 txt/md/Word，逐句标出位置（第几段第几句、第几行）、风险等级、原文、为什么、怎么改；
给 0–100 风险分和一票否决项；生成 Word 预检报告。
不联网、不调用模型、不读用户没指定的文件。
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

PLATFORMS = ("小红书", "抖音", "视频号", "公众号", "微博")
TEXT_EXT = (".txt", ".md", ".docx")
LEVELS = ("高", "中", "低")
WEIGHT = {"高": 6, "中": 3, "低": 1}
LEVEL_ORDER = {"高": 0, "中": 1, "低": 2}
VETO_FLOOR = 60
HARD = ("极限词", "绝对化", "诱导分享", "站外导流", "医疗承诺")

LIMITS = {
    "小红书": {"title": 20, "body": 1000, "tag": True},
    "抖音": {"title": 55, "body": 1000, "tag": False},
    "视频号": {"title": 16, "body": 1000, "tag": False},
    "公众号": {"title": 64, "body": 20000, "tag": False},
    "微博": {"title": 0, "body": 2000, "tag": True},
}

# ---------------------------------------------------------------- 平台规则
# 每条：(话题, 风险, 红线, 改法, 依据)
PLATFORM_RULES = {
    "小红书": {
        "spec": "标题 ≤20 字、正文 ≤1000 字、图片 ≤18 张；正文前 3 行是推荐位展示的钩子。",
        "focus": "站外导流、绝对化用语、医美和减肥承诺、虚假种草、未成年人",
        "items": [
            ("极限词", "高",
             "标题、正文、首图文字都查。「最好用」「第一」「顶级」「国家级」「全网最低」都属绝对化用语，触发限流或下架。",
             "换成个人体验和具体参数，比如「用了三个月，比之前那瓶更服帖」；有检测报告的写报告编号。",
             "《广告法》第九条、社区公约"),
            ("诱导互动", "中",
             "「点赞过百就出下期」「评论区扣 1」「关注后私信领资料」这类用利益或承诺换互动会被降权；诱导分享更重。",
             "把引导放在内容本身，结尾问一个真问题；资料领取走平台合规的私信自动回复。",
             "社区公约"),
            ("站外导流", "高",
             "微信号（含谐音、拼音缩写）、二维码、手机号、「私信我发你链接」、淘宝/拼多多口令；小红书对导流查得最严，轻则限流重则封号。",
             "成交走小红书店铺；需要沟通用专业号私信，话术里不出现外部联系方式。",
             "社区公约、平台处罚规则"),
            ("医疗承诺", "高",
             "医美、口腔、眼科、保健类内容要资质；「根治」「药到病除」「无副作用」「可以停药」直接违规。",
             "只讲自己的经历和就诊过程，不承诺效果；风险、恢复期、个体差异写清楚。",
             "《广告法》第十六、十七条"),
            ("减肥承诺", "高",
             "「七天瘦十斤」「不运动也能瘦」「减肥不反弹」属效果承诺；前后对比图也容易被判违规。",
             "写饮食和运动的真实记录、时间跨度，不写掉秤数字承诺，注明因人而异。",
             "《广告法》第二十八条"),
            ("金融承诺", "高",
             "「保本」「稳赚」「年化 20%」「荐股」；金融类内容需要资质，普通账号不能荐股、推产品。",
             "只做知识科普，注明不构成投资建议；产品信息交给持牌机构发布。",
             "《广告法》、金融营销宣传规定"),
            ("抽奖上限", "高",
             "单次有奖销售最高奖金额不得超过 5 万元；还要写明奖品、参与方式、开奖时间、领奖期限。",
             "超过 5 万拆成多次或降额；规则写在正文，不用「点赞关注才能参与」换参与资格。",
             "《反不正当竞争法》第十条"),
            ("未成年人", "高",
             "不向未成年人推医美、减肥、贷款、酒类；出现未成年人形象要监护人同意，不能诱导未成年人消费。",
             "删掉「学生党必入」「16 岁也能做」这类话术；出镜的未成年人确认年龄和监护人授权。",
             "《未成年人保护法》《广告法》"),
            ("资质要求", "中",
             "医疗、医美、药品、保健食品、金融理财、教育培训、房产，主页或正文要有资质、备案号、广告审查批准文号。",
             "先看有没有资质；没有就换选题，别硬发。",
             "《互联网广告管理办法》"),
        ],
        "extra": ["品牌合作走蒲公英报备，笔记标「广告」或「赞助」。",
                  "搬运、带其他平台水印、拼接盗图会被判非原创。"],
    },
    "抖音": {
        "spec": "视频文案约 55 字、标题别堆关键词；带货必须走小黄车，不能引导私下转账。",
        "focus": "口播和字幕里的绝对化用语、诱导互动、站外导流、医疗健康和金融类目",
        "items": [
            ("极限词", "高",
             "口播、字幕、画面文字同样算广告；「全网最低」「销量第一」「国家级」会被限流或下架。",
             "说具体参数、使用场景和对比条件，别用「最」「第一」「顶级」。",
             "《广告法》第九条"),
            ("诱导互动", "中",
             "「点赞过万就…」「扣 1」「双击关注」；诱导互动、诱导下载、诱导私下交易都处罚。",
             "把互动点放进内容里，别拿承诺换点赞。",
             "平台社区规则"),
            ("站外导流", "高",
             "微信、二维码、手机号、站外链接；评论区置顶联系方式也查。",
             "购物走抖音商城/小黄车；咨询走私信，不出现外部联系方式。",
             "平台电商规则"),
            ("医疗承诺", "高",
             "医疗健康类要执业医师/机构认证；「治好」「根治」「降三高」不允许；减肥、医美是重点类目。",
             "只做科普，标明信息来源；不承诺疗效、不替代就诊。",
             "《广告法》第十六条"),
            ("减肥承诺", "高",
             "前后对比、掉秤数字、「不反弹」都要谨慎；减肥产品需要相应资质。",
             "记录饮食运动过程，不写效果承诺。",
             "《广告法》第二十八条"),
            ("金融承诺", "高",
             "荐股、保本、稳赚、贷款包过都不行；金融内容需资质报备。",
             "不推荐具体产品，注明不构成投资建议。",
             "金融营销宣传规定"),
            ("抽奖上限", "高",
             "最高奖不得超过 5 万元；用平台抽奖工具，写明规则和开奖时间。",
             "超额的拆成多次或降额；规则放在视频和评论区。",
             "《反不正当竞争法》第十条"),
            ("未成年人", "高",
             "未成年人不能带货、不能打赏；出镜要监护人同意，不诱导未成年人消费。",
             "确认出镜人年龄，删掉针对学生的话术。",
             "《未成年人保护法》"),
            ("资质要求", "中",
             "医疗、药品、医疗器械、金融、教育、房产、招商加盟要资质；直播带货要商品资质和类目报备。",
             "开播前把资质传齐，没有就换类目。",
             "《互联网广告管理办法》"),
        ],
        "extra": ["商业推广走巨量引擎/星图报备，标「广告」。",
                  "口播里念出的联系方式，和字幕、评论一样会被识别。"],
    },
    "视频号": {
        "spec": "标题 16 字左右；流量靠社交推荐（群、朋友圈），但别用利益换转发。",
        "focus": "诱导分享到群和朋友圈、加微信导流、养生和减肥内容",
        "items": [
            ("极限词", "高",
             "口播、字幕、封面文字都算；「最」「第一」「国家级」会被限流。",
             "用体验和参数代替绝对化说法。",
             "《广告法》第九条"),
            ("诱导互动", "中",
             "「点赞转发」「关注领福利」；微信生态对诱导分享到群和朋友圈查得最严，可能封禁分享能力。",
             "让内容自己值得转，不承诺转发有奖。",
             "微信外部链接和诱导分享规则"),
            ("站外导流", "高",
             "视频和简介里不能放个人微信号、二维码、手机号；引导加微信会被限流。",
             "成交走视频号小店，深度内容放公众号。",
             "微信平台规则"),
            ("医疗承诺", "高",
             "养生偏方、治病、减肥内容重点审核；医疗健康类需要资质。",
             "只讲通用的健康常识，注明不能替代就医。",
             "《广告法》第十六条"),
            ("减肥承诺", "高",
             "「月瘦十斤」「不反弹」不允许；代餐、减肥产品要有资质。",
             "讲方法和过程，不承诺结果。",
             "《广告法》第二十八条"),
            ("金融承诺", "高",
             "保本、稳赚、荐股都不行；金融类需要资质。",
             "不推产品，不做收益承诺。",
             "金融营销宣传规定"),
            ("抽奖上限", "高",
             "最高奖不得超过 5 万元；抽奖规则要明示，不能「转发到三个群才能参与」。",
             "降额或分次，规则写在视频和评论区。",
             "《反不正当竞争法》第十条"),
            ("未成年人", "高",
             "不诱导未成年人打赏、充值；未成年人出镜要监护人同意。",
             "关闭未成年人打赏，确认出镜授权。",
             "《未成年人保护法》"),
            ("资质要求", "中",
             "医疗、金融、教育、房产要资质；直播要实名和类目报备。",
             "先报备类目，再开播。",
             "《互联网广告管理办法》"),
        ],
        "extra": ["转发到群和朋友圈是主要流量来源，但诱导分享会被限制。",
                  "视频号和小程序、公众号打通，导流优先走自己的合规阵地。"],
    },
    "公众号": {
        "spec": "标题 ≤64 字、摘要 ≤120 字；原创声明和转载白名单提前处理好。",
        "focus": "标题党加绝对化词、诱导分享和集赞、医疗和金融广告缺批文",
        "items": [
            ("极限词", "高",
             "标题和正文都算；标题党加绝对化词容易被投诉删文。",
             "标题写清具体信息，不用「最」「第一」「震惊」。",
             "《广告法》第九条"),
            ("诱导互动", "中",
             "「转发到朋友圈」「集赞」「关注后回复关键词领资料」违反微信诱导分享/关注规则，会被限制接口。",
             "资料领取做成菜单栏或自动回复，不用转发换。",
             "微信公众平台运营规范"),
            ("站外导流", "高",
             "可以放自己的小程序和店铺；外链、诱导下载 App、加个人微信、淘口令导流有风险。",
             "站内闭环：小程序、视频号、店铺；外部合作走合规外链。",
             "微信公众平台运营规范"),
            ("医疗承诺", "高",
             "医疗、药品、医疗器械、保健食品广告要有广告审查批准文号；不得表示功效断言。",
             "先拿批文，再按批文范围写，不扩大适应症。",
             "《广告法》第十六、十八条"),
            ("减肥承诺", "高",
             "「不运动不节食也能瘦」不允许；代餐和减肥产品按食品/保健食品规则。",
             "不承诺效果，写清成分和适用人群。",
             "《广告法》第二十八条"),
            ("金融承诺", "高",
             "不得承诺收益、保本；荐股和贷款中介内容风险高。",
             "只做科普，注明不构成投资建议。",
             "金融营销宣传规定"),
            ("抽奖上限", "高",
             "最高奖不得超过 5 万元；文内写明规则、开奖方式、领奖期限。",
             "超额降额或分次，规则放正文末尾。",
             "《反不正当竞争法》第十条"),
            ("未成年人", "高",
             "不得利用未成年人代言或诱导消费；儿童用品广告有额外限制。",
             "不用未成年人做效果证明，不写「孩子用了就好」。",
             "《广告法》第三十八条"),
            ("资质要求", "中",
             "医疗、药品、医疗器械、保健食品要有广告审查批准文号；金融、教育、房产要资质。",
             "批文编号写在广告显著位置。",
             "《互联网广告管理办法》"),
        ],
        "extra": ["广告要可识别，标「广告」或「推广」。",
                  "诱导分享会被封接口，涨粉靠内容和搜一搜。"],
    },
    "微博": {
        "spec": "普通用户正文 140 字、会员可发长文；话题词用 #…#；抽奖用官方抽奖平台。",
        "focus": "转发抽奖、热搜文案里的绝对化词、荐股和减肥、未报备商业推广",
        "items": [
            ("极限词", "高",
             "博文、话题词、配图文字都算；热搜文案里带「最」也会被处理。",
             "话题词写事实，不写「最强」「第一」。",
             "《广告法》第九条"),
            ("诱导互动", "中",
             "「转发抽奖」「关注+转发」「点赞过万就…」；有奖转发要明示规则。",
             "用官方抽奖平台，规则写清楚。",
             "微博社区公约"),
            ("站外导流", "高",
             "外链、二维码、微信号、手机号；未报备的商业推广会被处理。",
             "商业内容走微任务/微博广告报备。",
             "微博商业推广规则"),
            ("医疗承诺", "高",
             "医疗、医美、保健内容要资质；「根治」「药到病除」不行。",
             "只做科普，不承诺疗效。",
             "《广告法》第十六条"),
            ("减肥承诺", "高",
             "掉秤承诺、减肥产品功效是重点。",
             "记录过程，不写效果保证。",
             "《广告法》第二十八条"),
            ("金融承诺", "高",
             "荐股、保本、稳赚不行；金融类要资质。",
             "不推荐个股，注明不构成投资建议。",
             "金融营销宣传规定"),
            ("抽奖上限", "高",
             "最高奖不得超过 5 万元；转发抽奖用微博官方抽奖平台，写清奖品和开奖时间。",
             "超额降额或分次，规则和开奖时间一起发。",
             "《反不正当竞争法》第十条"),
            ("未成年人", "高",
             "不诱导未成年人参与抽奖、打赏；未成年人出镜要监护人同意。",
             "确认参与门槛和出镜授权。",
             "《未成年人保护法》"),
            ("资质要求", "中",
             "医疗、金融、教育、房产要资质；商业推广走微任务/微博广告报备。",
             "先报备再发，资质信息放主页。",
             "《互联网广告管理办法》"),
        ],
        "extra": ["热搜和话题是主要曝光口，但话题词也要过广告法。",
                  "抽奖不用官方平台，容易被判虚假活动。"],
    },
}

# ---------------------------------------------------------------- 扫描规则
RULES = [
    {
        "cat": "极限词", "level": "高", "veto": True,
        "pat": r"最(?:好|佳|优|棒|强|低|高|大|小|快|慢|美|牛|火|赚|值|便宜|实惠|划算|专业|权威|正宗|有效|安全|健康|先进|新|潮|红|保值|超值|贴心|舒适|好看|好吃|好用|耐用|受欢迎)"
               r"|第一(?:品牌|名|选择|梯队|口碑|销量)|排名第一|销量(?:第一|冠军|领先)"
               r"|No\.?\s*1|TOP\s*1|全网(?:最低|第一|最便宜)|行业(?:第一|领先|标杆)"
               r"|(?:国内|世界|全球|行业)首创|史无前例|前所未有|空前绝后"
               r"|顶级|顶尖|极品|极致|至尊|王牌|冠军|之最|唯一(?:选择|品牌|渠道|官方|授权|一家|正品)|全网唯一|独家|首个|首款|绝版|万能|永久(?:有效|不变|使用|免费|脱毛|美白|去除)|终身(?:免费|有效|保修)"
               r"|国家级|世界级|全球级|国际级|国家免检|驰名商标|独一无二|绝无仅有|仅此一家"
               r"|(?:好用|好吃|好看|好|强|快|便宜|划算|耐用|大|轻)\s*(?:了)?\s*\d+\s*倍",
        "why": "《广告法》第九条禁止「国家级」「最高级」「最佳」等绝对化用语；平台判绝对化会限流、下架，严重的按虚假广告处罚。",
        "fix": "换成能证明的具体说法：用了多久、什么肤质、和哪款对比、检测报告编号；个人体验写「我觉得」，不写「最好」。",
    },
    {
        "cat": "绝对化", "level": "高", "veto": True,
        "pat": r"100\s*%|百分百|百分之百|纯天然|零添加|无添加|绝对(?:是|的|放心|安全|有效|好用|正品|第一|最好|不会|没有|能|值得)|保证(?:有效|效果|瘦|赚|最低|最快)"
               r"|一定能(?:瘦|好|赚|过|上|治)|必定|肯定能|包(?:治|好|过)"
               r"|(?:永不|不会)(?:反弹|复发|褪色|变形|坏)|永久(?:有效|不变|使用)|终身(?:有效|不坏)"
               r"|彻底(?:解决|根治|消除|去掉)|无副作用|没有任何副作用|零风险|绝对安全|永远不(?:反弹|复发|变|坏|褪色)",
        "why": "「100%」「绝对」「永不」「无副作用」这类断言没有依据就是虚假宣传；食品、化妆品、保健品尤其不能这么说。",
        "fix": "删掉绝对化断言，换成有条件的描述和可验证的数据；效果因人而异就明说。",
    },
    {
        "cat": "医疗承诺", "level": "高", "veto": True,
        "pat": r"治疗|治愈|根治|痊愈|药到病除|包治(?:百病)?|特效(?:药|针|疗法)|疗效"
               r"|抗(?:癌|肿瘤|炎|菌|病毒)|降(?:血压|血糖|血脂|尿酸|三高)|消炎|杀菌|消毒"
               r"|处方|替代(?:药物|药品)|停(?:药|用)|药[^，。！？]{0,6}停"
               r"|增强(?:免疫|抵抗力)|提高(?:免疫|抵抗力)|调理(?:内分泌|身体|体质)|排毒|养生(?:秘方|偏方)",
        "why": "医疗、药品、医疗器械广告不得表示功效、安全性的断言或保证，也不能说明治愈率；普通账号更没有资格做诊疗建议。",
        "fix": "只讲自己的就诊经历和医生原话，注明「不能替代就医」；不写「治好」「停药」「无副作用」。",
    },
    {
        "cat": "减肥承诺", "level": "高", "veto": True,
        "pat": r"(?:\d+|[一二三四五六七八九十两])\s*(?:天|日|周|个?月)\s*(?:瘦|减|掉|轻)\s*(?:\d+(?:\.\d+)?|[一二三四五六七八九十两]+)\s*(?:斤|公斤|kg|厘米|cm)"
               r"|(?:月|周|天)瘦\s*\d+|暴瘦|躺瘦|不运动(?:也)?(?:能)?瘦|不节食(?:也)?(?:能)?瘦|不用(?:运动|节食)(?:也)?(?:能)?瘦"
               r"|减肥不反弹|永不反弹|不反弹|瘦身(?:神器|针|药|茶|贴|仪|霜)|燃脂(?:霜|贴|仪|丸)|排油|刮油|轻断食|代餐|减肥药|减肥针|司美格鲁肽|抽脂|吸脂|掉秤",
        "why": "减肥效果承诺属于虚假宣传；「不反弹」「不运动也能瘦」是平台重点打击的话术，减肥产品还要相应资质。",
        "fix": "写饮食和运动的真实记录、时间跨度，不写掉秤数字和「不反弹」；注明个体差异。",
    },
    {
        "cat": "金融承诺", "level": "高", "veto": True,
        "pat": r"保本|保收益|保底(?:收益|利息|本金)|稳赚(?:不赔)?|零风险|无风险|必涨|必赚|包赚|包下款|包过|无视征信|黑户(?:可|也能)"
               r"|翻倍|翻番|年化(?:收益|利率|回报)?\s*\d+|收益率\s*\d+|日息\s*\d+|月息\s*\d+"
               r"|内部消息|内幕消息|荐股|牛股|涨停|财富自由|躺赚|睡后收入|日入\s*\d+|月入\s*\d+\s*万"
               r"|(?:\d+|[一二三四五六七八九十两])\s*个?月回本|(?:投资|本金)[^，。！？]{0,4}回本|投资回报|包赚不亏",
        "why": "金融营销不得承诺保本、收益、无风险；荐股、贷款包过、代理拉人头还涉及资质和非法集资风险。",
        "fix": "只做知识科普，注明「不构成投资建议」；产品信息交给持牌机构，不写收益数字和回本周期。",
    },
    {
        "cat": "诱导分享", "level": "高", "veto": True,
        "pat": r"(?:转发|分享|扩散)(?:到|至)?(?:朋友圈|微信群|群聊|群|好友|三个群|3\s*个群)"
               r"|集赞|点赞.{0,6}(?:抽奖|领|送|换)|关注.{0,4}(?:后)?(?:回复|私信|领取|抽奖|送|领)"
               r"|关注\s*\+\s*转发|转发\s*\+\s*关注|@\s*(?:三|3|五|5)\s*位好友|邀请.{0,4}(?:好友|助力)"
               r"|助力(?:砍价|免费拿|领取)|分享给.{0,6}(?:好友|朋友).{0,6}(?:领|得|送)",
        "why": "用利益换转发、集赞、邀请好友，属于诱导分享；微信生态和多数平台都会限制传播，严重的封号。",
        "fix": "把奖励改成不需要转发也能领，规则里不写「转发到朋友圈」「集赞」。",
    },
    {
        "cat": "诱导互动", "level": "中", "veto": False,
        "pat": r"(?:点|双击|长按)(?:个|一下)?(?:赞|关注|收藏)|求(?:点赞|关注|转发|收藏|评论)|点(?:个)?关注|关注我|加个关注"
               r"|收藏(?:起来|一下|备用)|评论区(?:扣|打|回复)\s*[「\"']?\d|扣\s*[1１](?!\d)|留言(?:区)?(?:告诉我|聊聊)"
               r"|点赞过\s*\d+|赞(?:过|满)\s*\d+|双击\s*666|三连|一键三连|打赏|赞赏|刷(?:礼物|火箭)|评论区见",
        "why": "求点赞、扣 1、关注领资料属于诱导互动，会被降权；用承诺换互动还会被当成诱导分享处理。",
        "fix": "把「扣 1」换成真问题（你更想看哪一个），把资料领取放到主页或合规自动回复。",
    },
    {
        "cat": "站外导流", "level": "高", "veto": True,
        "pat": r"加\s*[Vv](?![a-zA-Z])|(?:加|留|私)(?:我)?(?:的)?(?:微信|薇信|威信|V信|vx|VX|wx|WX|weixin)"
               r"|微信号|薇信|威信|v信|vx号?|wx号?|weixin|二维码|扫码|扫一扫|扫我"
               r"|(?:私信|私我|私聊|后台)(?:我)?(?:发|要|给|拿|领)|主页(?:有|见|简介|置顶)|看(?:我)?(?:主页|简介|置顶)|评论区(?:置顶|第一条)|简介里"
               r"|(?:淘宝|天猫|京东|拼多多|闲鱼|1688)(?:店|链接|搜|下单)|淘口令|复制.{0,4}(?:链接|口令)|点击链接|链接在|下单链接"
               r"|(?:电话|手机号|联系方式|QQ|扣扣|群号|进群|加群)\s*[:：]?\s*\d|(?<!\d)1[3-9]\d{9}(?!\d)"
               r"|(?:公众号|小程序)(?:搜|叫|关注)",
        "why": "平台把站外导流当成把流量带走，轻则限流重则封号；谐音、拼音缩写、二维码同样会被识别。",
        "fix": "成交和沟通走平台自己的店铺、私信、小程序；删掉微信号、二维码、手机号和「私信发链接」。",
    },
]

MINOR_RE = re.compile(r"未成年|未满\s*1[0-8]\s*岁|1[0-7]\s*岁|小学生|中学生|初中生|高中生|儿童|宝宝|孩子|学生党|学生|青少年|童模|幼儿园|初中|高中")
MINOR_RISK_RE = re.compile(r"医美|整形|整容|隆鼻|双眼皮|瘦脸|美白|祛斑|祛痘|早白|变白|白一个度|减肥|瘦身|掉秤|贷款|借钱|信用卡|分期|烟|酒|电子烟|游戏(?:充值|代练)|打赏|充值|兼职|赚钱|代理|加盟|网课|培训|增高|减肥药|处方")
DRAW_RE = re.compile(r"抽奖|抽\s*\d+\s*(?:位|名|人|个)|锦鲤|一等奖|二等奖|最高奖|奖品|奖金|福利(?:送|抽)|免费送|送(?:iPhone|手机|现金|红包)", re.I)
DRAW_RULE_RE = re.compile(r"开奖|公布|规则|参与方式|领奖|截止|抽奖平台|公证")
MONEY_RE = re.compile(r"(\d+(?:\.\d+)?)\s*(万|w|W)\s*(?:元)?|(\d{3,})\s*(?:元|块|块钱)")
QUAL_MARK = re.compile(r"资质|许可证|执业|持证|备案|批准文号|广告审查|国药准字|械字号|妆字号|SC\s*编号|经营许可|认证编号|注册证")
QUAL = [
    ("医疗/医美", re.compile(r"医美|整形|整容|口腔|牙科|眼科|植发|体检|诊所|医院(?:推荐|挂号|预约|广告)|药品|药物|处方|医疗器械|康复(?:中心|机构)|心理咨询(?:师|机构)")),
    ("保健食品", re.compile(r"保健(?:品|食品)|膳食补充|蓝帽子|增强免疫")),
    ("金融理财", re.compile(r"理财|基金|股票|证券|保险|贷款|借款|信贷|外汇|期货|虚拟币|比特币|投资|收益率|年化")),
    ("教育培训", re.compile(r"培训|课程|网课|考研|考公|留学|学科辅导|考证|包过|保过")),
    ("房产/招商加盟", re.compile(r"楼盘|房产|买房|商铺|公寓|招商|加盟|开店|代理(?:商|加盟|招募|模式)")),
    ("化妆品功效", re.compile(r"美白|祛斑|祛痘|抗皱|防晒|染发|烫发|防脱|特殊化妆品")),
]

for _r in RULES:
    _r["re"] = re.compile(_r["pat"], re.I)


# ---------------------------------------------------------------- 基础函数

def chars(s):
    return len(re.sub(r"\s+", "", s or ""))


def clip(s, n=60):
    s = (s or "").replace("\n", " ")
    return s if len(s) <= n else s[:n] + "…"


def uniq(xs, n=5):
    out = []
    for x in xs:
        x = (x or "").strip()
        if x and x not in out:
            out.append(x)
    return out[:n]


def get_platform(name):
    if not name:
        return "小红书"
    name = name.strip()
    if name in PLATFORM_RULES:
        return name
    for k in PLATFORM_RULES:
        if name in k or k in name:
            return k
    raise hk.UserError(f"平台写：{'、'.join(PLATFORMS)}")


def split_paragraphs(text):
    """有空行按空行分段；整篇没空行就一行一段。返回 [[(行文本, 行号), ...], ...]"""
    lines = text.splitlines()
    if any(not x.strip() for x in lines):
        paras, cur = [], []
        for i, x in enumerate(lines, 1):
            if x.strip():
                cur.append((x.strip(), i))
            elif cur:
                paras.append(cur)
                cur = []
        if cur:
            paras.append(cur)
        return paras
    return [[(x.strip(), i)] for i, x in enumerate(lines, 1) if x.strip()]


def split_sentences(line):
    parts = re.split(r"(?<=[。！？!?；;…])", line)
    return [x.strip() for x in parts if x.strip()]


def first_loc(paras, rx):
    for pi, para in enumerate(paras, 1):
        si = 0
        for line_text, lineno in para:
            for sent in split_sentences(line_text):
                si += 1
                if rx.search(sent):
                    return pi, si, lineno, sent
    return None


def max_money(sent):
    best = 0
    for m in MONEY_RE.finditer(sent):
        if m.group(1):
            v = float(m.group(1)) * 10000
        else:
            v = float(m.group(3))
        best = max(best, v)
    return best


# ---------------------------------------------------------------- 扫描

def scan(text, platform):
    paras = split_paragraphs(text)
    hits, seen = [], set()
    first_line = next(((x.strip(), i) for i, x in enumerate(text.splitlines(), 1) if x.strip()), ("", 1))

    def add(pi, si, line, cat, level, words, why, fix, veto=False, sent=""):
        key = (pi, si, cat)
        if key in seen:
            return
        seen.add(key)
        hits.append({"pi": pi, "si": si, "line": line, "cat": cat, "level": level,
                     "words": uniq(words), "why": why, "fix": fix, "veto": veto, "sent": sent})

    for pi, para in enumerate(paras, 1):
        si = 0
        for line_text, lineno in para:
            for sent in split_sentences(line_text):
                si += 1
                for r in RULES:
                    ms = [m.group(0) for m in r["re"].finditer(sent)]
                    if ms:
                        add(pi, si, lineno, r["cat"], r["level"], ms, r["why"], r["fix"], r["veto"], sent)
                if DRAW_RE.search(sent):
                    money = max_money(sent)
                    if money > 50000:
                        add(pi, si, lineno, "抽奖上限", "高",
                            [f"最高奖约 {money:g} 元"],
                            "有奖销售最高奖金额不得超过 5 万元；金额写大了，平台按违规有奖销售处理。",
                            "把最高奖降到 5 万元以内，或拆成多次抽奖；奖品价值别用「价值 X 万元」抬高。",
                            True, sent)
                    elif not DRAW_RULE_RE.search(text):
                        add(pi, si, lineno, "抽奖上限", "中",
                            [DRAW_RE.search(sent).group(0)],
                            "抽奖没写开奖时间、参与方式、领奖期限，平台会按虚假活动处理。",
                            "补一句：X 月 X 日评论区公布，奖品 X，领奖截止 X 月 X 日。",
                            False, sent)
                if MINOR_RE.search(sent) and MINOR_RISK_RE.search(sent):
                    add(pi, si, lineno, "未成年人", "高",
                        [MINOR_RE.search(sent).group(0), MINOR_RISK_RE.search(sent).group(0)],
                        "《未成年人保护法》和广告法限制向未成年人推销医美、减肥、贷款、酒类；「学生党」「16 岁也能用」这类话术是重点。",
                        "删掉针对未成年人的话术；确实面向成年人就写清适用年龄，出镜的未成年人要监护人书面同意。",
                        True, sent)

    if not QUAL_MARK.search(text):
        found = []
        for name, rx in QUAL:
            m = rx.search(text)
            if m:
                found.append((m.start(), name, rx))
        if found:
            found.sort()
            loc = first_loc(paras, found[0][2]) or (1, 1, first_line[1], "")
            names = [x[1] for x in found]
            add(loc[0], loc[1], loc[2], "资质要求", "中", names,
                f"文案涉及{'、'.join(names)}。这些类目要资质、备案号或广告审查批准文号，没有资质发布属于违规广告。",
                "在主页和正文写清资质名称、编号；没有资质就换选题，别用「个人分享」绕过去。",
                False, loc[3])

    # 运营提醒（低）
    lim = LIMITS[platform]
    title, tline = first_line
    if lim["title"] and chars(title) > lim["title"]:
        add(1, 1, tline, "标题超长", "低", [f"{chars(title)} 字 > {lim['title']} 字"],
            f"标题 {chars(title)} 字，超过{platform}建议的 {lim['title']} 字，展示时会被截断。",
            f"把标题压到 {lim['title']} 字以内，前 10 个字放钩子。", False, title)
    if lim["tag"] and "#" not in text:
        add(1, 1, tline, "缺话题标签", "低", ["没带 # 话题"],
            f"{platform}靠话题分发，没带标签曝光会少一截。",
            "加 2–3 个和内容相关的话题，别堆无关热词。", False, title)
    if chars(text) > lim["body"]:
        add(1, 1, tline, "正文超长", "低", [f"{chars(text)} 字 > {lim['body']} 字"],
            f"正文 {chars(text)} 字，超过{platform}的 {lim['body']} 字上限，发出去会被截断或发不了。",
            "拆成两篇，或把细节放到图片、评论区。", False, title)
    n_bang = text.count("！") + text.count("!")
    if n_bang >= 4:
        bpi, bsi, bline, bsent = next(
            ((p_i, s_i, ln, sent)
             for p_i, para in enumerate(paras, 1)
             for s_i, (ln, sent) in enumerate(
                 ((ln, s) for line_text, ln in para for s in split_sentences(line_text)), 1)
             if "！" in sent or "!" in sent),
            (1, 1, tline, title))
        add(bpi, bsi, bline, "感叹号过多", "低", [f"{n_bang} 个感叹号"],
            "感叹号堆太多像硬广，读者划走得更快。",
            "留 1–2 个就够，靠信息而不是标点制造情绪。", False, bsent)

    hits.sort(key=lambda h: (h["pi"], h["si"], LEVEL_ORDER[h["level"]], h["cat"]))
    return hits


def risk_score(hits):
    s = sum(WEIGHT[h["level"]] for h in hits)
    if any(h["veto"] for h in hits):
        s = max(s, VETO_FLOOR)
    return min(100, s)


def grade(sc):
    if sc >= 80:
        return "极高"
    if sc >= 50:
        return "高"
    if sc >= 20:
        return "中"
    return "低"


def counts(hits):
    return {lv: sum(1 for h in hits if h["level"] == lv) for lv in LEVELS}


def veto_list(hits):
    out, seen = [], set()
    for h in hits:
        if h["veto"] and h["cat"] not in seen:
            seen.add(h["cat"])
            out.append((h["cat"], h["words"]))
    return out


def print_hit(h):
    print(f"\n【第{h['pi']}段第{h['si']}句｜第{h['line']}行】{h['level']}风险 · {h['cat']}")
    print(f"  原文：{clip(h['sent'], 64)}")
    print(f"  为什么：{h['why']}")
    print(f"  怎么改：{h['fix']}")


# ---------------------------------------------------------------- Word

def write_docx(out, src, platform, text, hits, sc, g, veto):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor

    gray = RGBColor(0x66, 0x66, 0x66)
    risk_color = {"极高": RGBColor(0xB0, 0x00, 0x00), "高": RGBColor(0xC0, 0x00, 0x00),
                  "中": RGBColor(0xB2, 0x6A, 0x00), "低": RGBColor(0x5A, 0x5A, 0x5A)}
    lv_color = {"高": RGBColor(0xC0, 0x00, 0x00), "中": RGBColor(0xB2, 0x6A, 0x00),
                "低": RGBColor(0x5A, 0x5A, 0x5A)}

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.2)
    sec.top_margin, sec.bottom_margin = Cm(2.3), Cm(2.0)
    for name, font, size in (("Normal", "宋体", 10.5), ("Heading 1", "黑体", 15), ("Heading 2", "黑体", 12)):
        st = doc.styles[name]
        st.font.name = "Times New Roman"
        st.font.size = Pt(size)
        st.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
        st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
    doc.styles["Normal"].paragraph_format.line_spacing = 1.35

    def p(t="", size=None, bold=False, color=None, align=None):
        q = doc.add_paragraph()
        q.paragraph_format.space_after = Pt(3)
        if align is not None:
            q.alignment = align
        r = q.add_run(t)
        r.bold = bold
        if size:
            r.font.size = Pt(size)
        if color:
            r.font.color.rgb = color
        return q

    def h(t, level=1):
        doc.add_heading(t, level=level)

    def tbl(head, rows, widths, size=8.5):
        t = doc.add_table(rows=1, cols=len(head))
        t.style = "Table Grid"
        t.autofit = False
        for c, x in zip(t.rows[0].cells, head):
            r = c.paragraphs[0].add_run(x)
            r.bold = True
            r.font.size = Pt(size)
        for row in rows:
            cells = t.add_row().cells
            for c, x in zip(cells, row):
                r = c.paragraphs[0].add_run(str(x))
                r.font.size = Pt(size)
        for i, w in enumerate(widths):
            t.columns[i].width = Cm(w)
        for row in t.rows:
            for c, w in zip(row.cells, widths):
                c.width = Cm(w)
                for q in c.paragraphs:
                    q.paragraph_format.line_spacing = 1.1
                    q.paragraph_format.space_after = Pt(0)
        return t

    p("内容预检报告", 20, True, align=WD_ALIGN_PARAGRAPH.CENTER)
    p(f"{src}　·　{platform}", 10, color=gray, align=WD_ALIGN_PARAGRAPH.CENTER)
    p()

    h("结论", 1)
    p(f"风险分：{sc}/100（{g}）", 13, True, color=risk_color.get(g, gray))
    c = counts(hits)
    p(f"问题 {len(hits)} 条：高 {c['高']}、中 {c['中']}、低 {c['低']}；一票否决 {len(veto)} 项。")
    if veto:
        p("一票否决（不改完不要发）：", bold=True)
        for cat, words in veto:
            p(f"· {cat}：{'、'.join(words[:6])}")
    else:
        p("没查出一票否决项，按下面的明细把中低风险改一遍就可以发。")

    h("原文", 1)
    raw = text.strip()
    p(clip(raw, 300), 9.5, color=gray)

    h("逐条问题", 1)
    p("位置按「第几段第几句（第几行）」标；先改高风险，中低风险按需处理。", 9, color=gray)
    rows = [(i, f"第{x['pi']}段第{x['si']}句（第{x['line']}行）", x["level"], x["cat"],
             clip(x["sent"], 70), x["why"], x["fix"]) for i, x in enumerate(hits, 1)]
    if rows:
        t = tbl(("序号", "位置", "风险", "类型", "原文", "为什么", "怎么改"), rows,
                (0.9, 2.0, 0.9, 1.7, 3.3, 3.7, 3.9))
        for i, x in enumerate(hits, 1):
            cell = t.rows[i].cells[2].paragraphs[0]
            if cell.runs:
                cell.runs[0].bold = True
                cell.runs[0].font.color.rgb = lv_color[x["level"]]
    else:
        p("没查出问题。")

    r = PLATFORM_RULES[platform]
    h(f"平台重点（{platform}）", 1)
    p(f"字数：{r['spec']}")
    p(f"审核重点：{r['focus']}")
    for x in r.get("extra", [])[:4]:
        p(f"· {x}")

    h("改稿顺序", 1)
    steps = []
    if veto:
        steps.append("先删一票否决项：" + "、".join(cat for cat, _ in veto) + "。这些不改，发出去大概率限流或下架。")
    steps += ["补资质和活动规则：资质编号、开奖时间、领奖期限写在正文能看到的地方。",
              "再压标题、加话题标签、删多余的感叹号。",
              "改完重新跑一遍 check，退出码为 0 再发。"]
    for i, s in enumerate(steps, 1):
        p(f"{i}. {s}")

    h("说明", 1)
    p("本报告按《广告法》《反不正当竞争法》《互联网广告管理办法》《未成年人保护法》的常见条款和平台公开规则查，"
      "不能替代平台审核，也不构成法律意见；平台规则会变，发之前再看一眼平台最新公告。"
      "绕审写法（谐音、拼音、拆字、图片里写字）同样会被识别，本技能不提供绕审建议。", 9, color=gray)

    doc.save(str(out))
    return out


# ---------------------------------------------------------------- 命令

def _load(a):
    f = hk.need_file(a.file, *TEXT_EXT)
    text = hk.read_text(f)
    if not text.strip():
        raise hk.UserError(f"{f.name} 是空的，没东西可查")
    return f, text


def cmd_rules(a):
    platform = get_platform(a.platform)
    r = PLATFORM_RULES[platform]
    print(f"{platform} · 发布前规则清单\n")
    print(f"字数：{r['spec']}")
    print(f"审核重点：{r['focus']}")
    print("清单覆盖：极限词、诱导互动、站外导流、医疗/减肥/金融承诺、抽奖上限（5 万）、未成年人、资质要求。")
    print("依据：《广告法》《反不正当竞争法》《互联网广告管理办法》《未成年人保护法》和平台公开规则；以平台最新公告为准。\n")
    for i, (topic, level, ban, fix, basis) in enumerate(r["items"], 1):
        print(f"{i}. 【{topic}】{level}风险")
        print(f"   红线：{ban}")
        print(f"   改法：{fix}")
        if basis:
            print(f"   依据：{basis}")
        print()
    if r.get("extra"):
        print("其他要查的：")
        for x in r["extra"]:
            print(f"- {x}")
    print(f"\n换成别的平台：rules --platform {'|'.join(PLATFORMS)}")
    print(f"扫具体文案：text 文案.txt --platform {platform}")
    return 0


def cmd_text(a):
    platform = get_platform(a.platform)
    f, text = _load(a)
    hits = scan(text, platform)
    sc = risk_score(hits)
    g = grade(sc)
    c = counts(hits)
    veto = veto_list(hits)
    title = next((x.strip() for x in text.splitlines() if x.strip()), "")
    n_para = len(split_paragraphs(text))
    n_sent = sum(len(split_sentences(l)) for para in split_paragraphs(text) for l, _ in para)

    print(f"预检：{f.name}（{platform}）")
    print(f"字数 {chars(text)}（标题 {chars(title)} 字），{n_para} 段 {n_sent} 句")
    print(f"风险分 {sc}/100（{g}）｜高 {c['高']}、中 {c['中']}、低 {c['低']}，共 {len(hits)} 条")
    if veto:
        print("一票否决 " + str(len(veto)) + " 项：" + "、".join(x[0] for x in veto))
    if not hits:
        print("\n没查出问题。")
    for x in hits:
        print_hit(x)

    out = hk.new_path(Path(a.out).expanduser().with_suffix(".docx") if a.out else Path.cwd() / "内容预检.docx")
    write_docx(out, f.name, platform, text, hits, sc, g, veto)
    print(f"\n已存：{out}（逐条明细、原文、平台重点、改稿顺序）")
    print("先改高风险的；改完用 check 复查，退出码 0 再发。")
    return 0


def cmd_score(a):
    platform = get_platform(a.platform)
    f, text = _load(a)
    hits = scan(text, platform)
    sc = risk_score(hits)
    g = grade(sc)
    c = counts(hits)
    veto = veto_list(hits)
    print(f"风险分：{sc}/100（{g}）")
    print(f"{f.name}（{platform}）　高 {c['高']}、中 {c['中']}、低 {c['低']}，共 {len(hits)} 条")
    if veto:
        print("\n一票否决（改完才能发）：")
        for cat, words in veto:
            print(f"- {cat}：{'、'.join(words[:6])}")
        print("\n先动这几处：")
        for x in [h for h in hits if h["veto"]][:5]:
            print(f"- 第{x['pi']}段第{x['si']}句 {x['cat']}：{x['fix']}")
    else:
        print("\n没有一票否决项。")
    print(f"\n逐条明细和 Word 报告：text {f.name} --platform {platform}")
    return 0


def cmd_check(a):
    platform = get_platform(a.platform)
    f, text = _load(a)
    hits = scan(text, platform)
    hard = [x for x in hits if x["cat"] in HARD]
    rest = [x for x in hits if x["cat"] not in HARD]
    if not hard:
        print(f"{f.name}（{platform}）：没查出硬违规。")
        if rest:
            print(f"另外还有 {len(rest)} 条其他风险（{'、'.join(dict.fromkeys(x['cat'] for x in rest))}），用 text 看全部。")
        return 0
    print(f"{f.name}（{platform}）：硬违规 {len(hard)} 处")
    for x in hard:
        print_hit(x)
    print(f"\n硬违规 {len(hard)} 处（{'、'.join(dict.fromkeys(x['cat'] for x in hard))}），退出码 1。")
    if rest:
        print(f"另有 {len(rest)} 条其他风险（{'、'.join(dict.fromkeys(x['cat'] for x in rest))}），用 text 看全部。")
    return 1


SAMPLE = """全网最低价！这瓶美白精华我用了 7 天，脸白了一个度，效果绝对是同类里最好的
想买的姐妹直接加V：meili2026，或者私信我发你淘口令，比官方便宜一半
敏感肌、痘痘肌都能用，坚持用能根治痘痘，无副作用，医院开的药都可以停
我妈 50 岁用了两个月，斑淡了一大半，比大牌好用 10 倍
这次给粉丝争取到福利：点赞+关注+转发到朋友圈，抽 3 位送全年用量
一等奖是价值 8 万元的医美套餐，评论区扣1参与，开奖时间看我主页
学生党也能冲，16 岁就能用，早用早白
最后 3 小时，错过再等一年，保证正品，假一赔十
我是怎么做到月入 5 万的？跟着我做代理，稳赚不赔，三个月回本，想学的加我微信
"""


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "示例文案.txt")
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"示例：{out}")
    print("这份是故意写满问题的，用来试 text / score / check；别照抄。")
    print(f"下一步：text {out.name} --platform 小红书")
    return 0


def doctor():
    try:
        import docx
        v = getattr(docx, "__version__", "?")
    except ImportError:
        v = "没装"
    print(f"Python {sys.version.split()[0]}，python-docx {v}")
    print(f"平台规则 {len(PLATFORM_RULES)} 套，扫描规则 {len(RULES)} 类 + 抽奖/未成年人/资质/运营提醒")
    print("本机运行，不联网、不调用模型、不用 Key。")
    print("Word 报告要 python-docx，没装就用 pip install python-docx。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="bk.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("rules", help="平台发布规则清单")
    c.add_argument("--platform", default="小红书", help="、".join(PLATFORMS))
    c = s.add_parser("text", help="逐条扫描，出 Word 报告")
    c.add_argument("file")
    c.add_argument("--platform", default="小红书", help="、".join(PLATFORMS))
    c.add_argument("--out")
    c = s.add_parser("score", help="风险分（0–100，越高越危险）和一票否决项")
    c.add_argument("file")
    c.add_argument("--platform", default="小红书", help="、".join(PLATFORMS))
    c = s.add_parser("check", help="只看硬违规，有高风险时退出码 1")
    c.add_argument("file")
    c.add_argument("--platform", default="小红书", help="、".join(PLATFORMS))
    c = s.add_parser("sample", help="造一份带问题的示例文案")
    c.add_argument("--out")
    return hk.run(p, {"rules": cmd_rules, "text": cmd_text, "score": cmd_score,
                      "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
