"""内容日历·选题排期：按平台（小红书、抖音、视频号、公众号）、每周发几条、内容支柱（干货、案例、
观点、日常、促销）排 4 周日历：每条写清日期、星期、发布时间、平台、支柱、选题、形式、标题方向、
配图要求、状态；避开同一支柱连续两天，检查发布频率和平台建议时段；出 Excel 日历、.ics 日程和
Word 选题清单。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import uuid
from datetime import date, datetime, timedelta, timezone
from datetime import time as dtime
from pathlib import Path

import hk_route as hk

PILLARS = ["干货", "案例", "观点", "日常", "促销"]
WEEK_CN = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
PILLAR_COLOR = {"干货": "DCE6F1", "案例": "E2EFDA", "观点": "FFF2CC", "日常": "EDE7F6", "促销": "FCE4E4"}

# 平台节奏：常见发布时段、一周优先发哪天、建议每周条数、平台特点
PLATFORMS = {
    "小红书": {
        "slots": ["12:00", "19:00"],
        "pref": [0, 2, 4, 5, 1, 3, 6],
        "freq": (3, 5),
        "note": "图文为主，午休 12:00 和晚间 19:00 两个高峰；19:00 更适合合集、长图文和案例",
    },
    "抖音": {
        "slots": ["12:00", "18:00"],
        "pref": [1, 3, 5, 0, 2, 4, 6],
        "freq": (4, 7),
        "note": "前 3 秒决定完播；12:00 刷得最多，18:00 通勤和下班前是第二个高峰",
    },
    "视频号": {
        "slots": ["20:00"],
        "pref": [1, 3, 5, 6, 0, 2, 4],
        "freq": (3, 5),
        "note": "信任型内容，真人出镜、说人话；晚上 20:00 家人都在，转发最多",
    },
    "公众号": {
        "slots": ["08:00"],
        "pref": [1, 4, 2, 5, 0, 3, 6],
        "freq": (2, 3),
        "note": "长效内容，早上 8:00 通勤路上读；周二、周五推送打开率最高",
    },
}

# 内容支柱模板：占比是用来配比的，不是硬指标
PILLAR_TEMPLATE = {
    "小红书": {"干货": 0.40, "案例": 0.25, "观点": 0.15, "日常": 0.10, "促销": 0.10},
    "抖音": {"干货": 0.30, "案例": 0.25, "观点": 0.15, "日常": 0.15, "促销": 0.15},
    "视频号": {"干货": 0.30, "案例": 0.25, "观点": 0.20, "日常": 0.15, "促销": 0.10},
    "公众号": {"干货": 0.35, "案例": 0.25, "观点": 0.20, "日常": 0.10, "促销": 0.10},
}

TEMPLATE_NOTE = {
    "小红书": "靠干货和案例吃搜索流量，促销一周最多一条，日常用来立人设、拉近距离。",
    "抖音": "前三秒决定生死，促销要藏在内容里讲，纯叫卖会被直接划走。",
    "视频号": "熟人推荐逻辑，观点和案例比纯干货更吃香，真人出镜、慢一点讲反而留得住。",
    "公众号": "长效内容，靠干货和案例沉淀搜索和老客转发，促销放文末、别占头条。",
}

# 形式：平台 × 支柱
FORM = {
    "小红书": {"干货": "图文", "案例": "图文", "观点": "图文", "日常": "视频", "促销": "图文"},
    "抖音": {"干货": "口播", "案例": "口播", "观点": "口播", "日常": "视频", "促销": "口播"},
    "视频号": {"干货": "口播", "案例": "口播", "观点": "口播", "日常": "视频", "促销": "口播"},
    "公众号": {"干货": "图文", "案例": "图文", "观点": "图文", "日常": "图文", "促销": "图文"},
}

# 配图要求：平台 × 支柱
IMG = {
    ("小红书", "干货"): "封面 3:4 竖版，大字标题不超 12 字；内页 4–6 张，步骤用截图或手写标注",
    ("小红书", "案例"): "封面放前后对比（改前/改后两张拼一起）；内页放数据截图和聊天记录（打码）",
    ("小红书", "观点"): "封面纯色底+一句大字，不加图；内页最多 3 张，用一句话一张的排版",
    ("小红书", "日常"): "手机随手拍，别精修；封面用现场感最强的一张，3–5 张即可",
    ("小红书", "促销"): "封面放产品和价格牌，字要大；内页放实拍、尺码表、发货时间",
    ("抖音", "干货"): "竖屏 9:16，正面半身出镜；关键步骤上字幕，画面每 3 秒换一次",
    ("抖音", "案例"): "开场放结果画面（数据/成品），再切人讲；穿插现场实拍 2–3 段",
    ("抖音", "观点"): "固定机位正面口播，背景干净；金句单独出一屏大字",
    ("抖音", "日常"): "手持跟拍，第一视角；保留环境音，别配太满的背景音乐",
    ("抖音", "促销"): "先拍产品使用场景，再报价格；价格字卡停留不少于 3 秒",
    ("视频号", "干货"): "横屏或竖屏均可，人坐正、光从正面来；要点做成 3 张字卡插在中间",
    ("视频号", "案例"): "真人出镜讲，配 2–3 张现场照片；不要用网图，观众认得出",
    ("视频号", "观点"): "固定场景、固定机位，形成栏目感；片头一句结论压在画面上",
    ("视频号", "日常"): "生活场景实拍，光线自然；少用滤镜，越真实越有人信",
    ("视频号", "促销"): "产品摆桌实拍，价格和期限上字卡；结尾留门店/联系方式",
    ("公众号", "干货"): "头图 900×383，标题压在左侧；正文配 3–5 张流程图或表格截图",
    ("公众号", "案例"): "头图用现场照片；正文插数据表、前后对比图，关键数字加粗",
    ("公众号", "观点"): "头图用纯色/质感图，不放人像；全文最多 2 张配图，靠文字撑",
    ("公众号", "日常"): "头图用当天的实拍；正文 2–4 张照片，配一句说明",
    ("公众号", "促销"): "头图放产品和价格；正文第一屏就放活动规则、时间和参与方式",
}

# 选题库：平台 → 支柱 → [(选题, 开头钩子, 标题方向)]，每个支柱 12 条
TOPICS = {
    "小红书": {
        "干货": [
            ("小红书封面点击率的 7 个改法", "同一篇笔记换了封面，曝光翻了 3 倍，我把改动一条条拆开讲。", "实测对比｜7 个封面改法"),
            ("新手第一个月该发什么：4 周选题表", "别再问「发什么」，照着这张表发 28 天就有手感。", "直接抄｜4 周 12 条选题"),
            ("标题里加这 3 个词，点开率明显变高", "标题我改了上百次，最后只留下 3 个真好用的词。", "实测｜3 个标题词"),
            ("手机拍图够用的 5 个打光办法", "没买灯，靠一扇窗和一张白纸拍出了商单图。", "零成本｜5 个家用打光"),
            ("一篇笔记的 4 段结构：钩子、痛点、方法、收尾", "写笔记总是没话说，是因为你没套结构。", "模板｜4 段结构照着填"),
            ("选题从哪来：3 个地方每天挖 10 条", "选题不用硬想，评论区、搜索框、同行爆款，每天能挖 10 条。", "选题库｜3 个地方天天有"),
            ("12 点和 19 点发，数据差多少", "同一篇笔记改到 19 点发，前两小时的数据完全不一样。", "实测｜两个时段对比"),
            ("标签怎么打：3 个大词 + 2 个精准词", "标签乱打等于白打，我一直用 3+2。", "公式｜3 大词 + 2 精准词"),
            ("被限流先别删，按这 4 步自查", "发出去两小时没动静，先查这 4 项再决定删不删。", "自查清单｜4 步判断"),
            ("同一个选题，图文和视频怎么改", "同一个选题，图文 8000 赞、视频 300 赞，差在开头三秒。", "对比｜图文改视频的 4 处"),
            ("把一次经历拆成 5 篇笔记", "一次旅行我能写 5 篇，靠的是这个拆法。", "方法｜1 件事拆 5 篇"),
            ("新手最该先做的 3 件事（不是买设备）", "别急着买相机，先把这 3 件事做了。", "入门｜先做 3 件再谈设备"),
        ],
        "案例": [
            ("卖花的账号，3 个月从 0 到 5000 粉", "她只做了一件事：每周固定发一束花的搭配。", "拆解｜3 个月 5000 粉怎么来的"),
            ("把自家早餐店搬上小红书，第一个月来了 12 个客人", "开店 6 年，第一次有客人说「我是刷到你才来的」。", "实录｜早餐店的第 1 个月"),
            ("一条吐槽笔记带来 300 个咨询", "我随手吐槽了一句行业乱象，私信爆了三天。", "复盘｜一条吐槽笔记的转化"),
            ("同款产品，别人卖 99 我卖 129", "一样的货，我只多做了一张对比图。", "案例｜贵 30 块为什么还选我"),
            ("宝妈账号的 30 天复盘：哪条爆了，为什么", "30 天发了 18 条，只有 1 条爆了，我把原因扒清楚了。", "复盘｜18 条里爆的那 1 条"),
            ("改了一个简介，私信从 3 条变 30 条", "简介原来写的是「热爱生活」，改完当天私信就多了。", "改前后｜简介这样写才有人问"),
            ("接第一个商单踩的 3 个坑", "第一单 800 块，我差点倒贴 300。", "避坑｜第一次接商单别踩这 3 个"),
            ("照相馆老板：不修图反而更火", "他把原片直接发出来，评论区全在问地址。", "案例｜不修图的照相馆"),
            ("一篇精心写的笔记只有 42 阅读，问题在哪", "我写了 4 小时，数据出来只有 42，逐项对比后找到了原因。", "翻车复盘｜42 阅读的笔记"),
            ("从 0 到 1 万粉，我只做对了一件事：固定栏目", "每周三发同一件事，粉丝是等着看的。", "方法｜固定栏目做到 1 万粉"),
            ("两家卖手作的店，数据差 10 倍", "产品差不多，一家有人问，一家没人看，差在首图。", "对比｜两家手作店的首图"),
            ("客户问「怎么买」，我改了回复话术，成交翻倍", "原来我回「私信」，现在回一句话加一张图。", "话术｜把「私信」换成这句"),
        ],
        "观点": [
            ("别再追热点了，稳定输出比爆款重要", "追了半年热点，粉丝还是那几百个。", "观点｜稳定输出 > 爆款"),
            ("「精致感」正在失效，真实更值钱", "精修图越来越没人点赞，随手拍的反而有人问链接。", "观察｜精致感为什么不灵了"),
            ("我不建议新手一上来就做视频", "图文都写不利索，先别碰镜头。", "建议｜新手先做图文"),
            ("日更不是勤奋，是没想清楚", "日更 3 个月，我删了一半的笔记。", "反思｜日更 3 个月的代价"),
            ("小红书不是朋友圈，别什么都发", "今天吃了什么、孩子考了几分，真的没人关心。", "观点｜这三类内容别发"),
            ("数据不好不代表内容不好，先看这三点", "有些笔记半年后才开始涨，别急着删。", "观点｜数据差不等于内容差"),
            ("低价引流是把双刃剑", "9.9 引来的客人，正价一个都不买。", "观点｜低价引流的代价"),
            ("为什么你的笔记像广告：因为你只在卖", "通篇都是产品有多好，读者凭什么看完。", "观点｜像广告的 3 个特征"),
            ("做账号前先想清楚：你要粉丝还是要客户", "这两个目标，配的内容完全不一样。", "定位｜粉丝还是客户"),
            ("「爆款模板」用多了会毁掉辨识度", "十条里八条长得一样，用户记不住你是谁。", "观点｜模板化的代价"),
            ("不要为了涨粉发和自己无关的内容", "涨来的粉不买你的东西，等于白涨。", "观点｜无关的粉不值钱"),
            ("普通人的优势，恰恰是没有资源", "没有团队，反而拍得出真实的日常。", "观点｜普通人的优势"),
        ],
        "日常": [
            ("我的一天：6 点起床写笔记，9 点开店", "6:00 起床写 300 字，9:00 开门，这才是我的日常。", "日常｜开店人的一天"),
            ("工作室搬家的第 3 天，乱成一团", "纸箱堆到天花板，先拍一张留个纪念。", "日常｜搬家第 3 天"),
            ("这周卖得最好的 3 件，和没人问的 3 件", "同一批货，有的抢空有的落灰，我也没想明白。", "周记｜好卖和难卖的 3 件"),
            ("翻车记录：这批货颜色做错了", "订的是雾霾蓝，收到的是灰绿，我全退了。", "翻车｜这批颜色错了"),
            ("和同行聊了 2 小时，记下 5 句话", "隔壁街的老板说了句「别跟人比便宜」，我记到现在。", "随手记｜同行说的 5 句话"),
            ("周末去逛市集，拍了 20 张图", "别人的摊位摆得真好看，我偷学了 3 招。", "逛摊｜市集上学到的 3 招"),
            ("整理货架的 1 小时，想明白一件事", "把卖不动的挪到最上面，反而有人问了。", "日常｜整理货架想到的"),
            ("今天收到一条长评，读完坐了很久", "她说用了两年，每次搬家都带着。", "日常｜一条长评"),
            ("一个月只休息 2 天，值不值", "算完账我发现，休息那天其实不亏。", "日常｜一个月休 2 天"),
            ("把去年的笔记翻出来看，脸有点红", "去年的标题，现在自己都不想点。", "回看｜去年的笔记"),
            ("第一次直播，手抖着播完 40 分钟", "全程 12 个人看，卖出 3 单，我挺知足。", "第一次｜40 分钟直播"),
            ("店里的猫今天打翻了颜料", "一地蓝，索性拿它当背景拍了一组。", "日常｜猫打翻的颜料"),
        ],
        "促销": [
            ("本周三件 8 折，只做 3 天", "这三件是本季卖得最好的，8 折只到周日。", "活动｜三件 8 折，限 3 天"),
            ("新客首单减 20，限量 50 份", "第一次来的朋友，首单直接减 20，只有 50 份。", "新客｜首单减 20"),
            ("春季上新：第一批只做了 30 件", "面料只够 30 件，卖完要等 20 天。", "上新｜首批 30 件"),
            ("老客回馈：满 199 送手写卡片", "这次每单我都手写一张卡片，写完手都酸了。", "老客｜满 199 送手写卡"),
            ("清仓：样品和微瑕，5 折带走", "样品和微瑕一共 40 件，5 折不退不换。", "清仓｜样品 5 折"),
            ("拼团：3 人成团，每人省 30", "拉两个朋友一起买，每人省 30，明天截单。", "拼团｜3 人成团省 30"),
            ("预售开启：付定金锁价，7 天后发", "定金 20 抵 50，7 天后统一发货。", "预售｜定金 20 抵 50"),
            ("节日礼盒：最后一波，售完不加", "礼盒只剩 18 份，卖完今年不再做。", "礼盒｜最后 18 份"),
            ("会员日：每月 8 号，全场 9 折", "每月 8 号会员日，全场 9 折，老客还能叠加券。", "会员日｜每月 8 号 9 折"),
            ("到店打卡送小样，限本周", "这周到店拍一张发笔记，送一份小样。", "到店｜打卡送小样"),
            ("联名款首发：只有 100 份", "和隔壁工作室联名，一共 100 份，编号发货。", "联名｜100 份编号款"),
            ("换季清单：这 5 件现在买最划算", "换季清仓，我挑出 5 件最值的，价格都标在图里。", "清单｜换季最值的 5 件"),
        ],
    },
    "抖音": {
        "干货": [
            ("3 秒留住人的开头，我总结了 5 种", "前 3 秒划走 70% 的人，这 5 种开头能把人按住。", "干货｜5 种开头句式"),
            ("口播第一句说什么：4 个万能句式", "第一句别说「大家好」，说这句。", "口播｜第一句就这么说"),
            ("手机竖屏拍摄的 6 个机位", "一部手机、一个支架，6 个机位换着拍就不闷。", "拍摄｜6 个机位"),
            ("一条视频只讲一件事：拆成 3 段", "想讲的太多，等于什么都没讲。", "结构｜1 件事 3 段讲完"),
            ("完播率低，先看前 5 秒有没有废话", "把前 5 秒删掉一半，完播率涨了一截。", "诊断｜前 5 秒删什么"),
            ("不用提词器也能顺：分句记忆法", "一镜到底不卡壳，靠的是把稿子拆成短句。", "口播｜不卡壳的方法"),
            ("选题从哪来：把同行爆款改 3 处", "不是抄，是换人、换场景、换结论。", "选题｜爆款改 3 处"),
            ("字幕怎么加才不挡脸", "字幕压在 chin 下面，位置固定在同一个高度。", "剪辑｜字幕位置"),
            ("剪映 5 分钟出片的固定流程", "剪了 200 条之后，我把流程压到 5 分钟。", "流程｜5 分钟出片"),
            ("标题和封面文案的 3 个公式", "封面字超过 9 个，手机上就看不清了。", "公式｜封面 3 种写法"),
            ("同城流量怎么拿：加定位 + 本地词", "同一个视频加个定位，同城播放翻了几倍。", "同城｜定位怎么加"),
            ("开播前 30 分钟的准备清单", "开播前这 6 件事没做，人就白等了。", "清单｜开播前 30 分钟"),
        ],
        "案例": [
            ("卖卤味的老板，一条后厨视频涨 2 万粉", "他把凌晨 4 点熬卤的过程拍了下来。", "案例｜后厨视频涨 2 万粉"),
            ("装修队拍工地，一个月接到 17 个单", "不拍效果图，只拍水电怎么走。", "案例｜工地视频接 17 单"),
            ("宝妈拍娃吃饭，带货月入过万", "一条 15 秒的视频，卖了 400 单辅食碗。", "案例｜娃吃饭的视频"),
            ("汽修店一条「别被坑」带来 40 个到店", "他讲了 3 个 4S 店不会说的项目。", "案例｜一条视频 40 个到店"),
            ("服装店清仓直播，2 小时卖空一半库存", "没有脚本，就一件件上身试。", "案例｜2 小时清一半库存"),
            ("农场主拍摘果，客单价从 30 涨到 90", "把装箱过程拍出来，客人愿意多买。", "案例｜客单价翻 3 倍"),
            ("培训机构把试听课剪成 15 秒，报名翻倍", "只留老师讲得最狠的那一句。", "案例｜15 秒试听课"),
            ("小饭馆拍老板炒菜，外卖单涨了 3 成", "锅气声比任何文案都管用。", "案例｜炒菜视频带外卖"),
            ("跟风拍段子，3 个月没起色", "拍了 60 条段子，一个咨询都没有。", "翻车｜拍了 60 条段子"),
            ("县城水果店靠同城团购日销 200 单", "每天下午 4 点发一条到货视频。", "案例｜县城水果店"),
            ("手艺人拍制作过程，接单排到两个月后", "一把椅子做 12 天，全程拍下来。", "案例｜木工接单排 2 个月"),
            ("从 0 到 1 万粉，他只拍 12 条固定栏目", "每周三条，题材一模一样，只换产品。", "案例｜固定栏目 1 万粉"),
        ],
        "观点": [
            ("别学了，先把你手上的活儿拍出来", "报了 5 个课，不如先拍一条。", "观点｜先拍，再学"),
            ("抖音不是电视台，粗糙一点没关系", "画面糙但真实，比精致但假更留人。", "观点｜粗糙也能火"),
            ("追热点不如固定栏目", "热点追完就散，栏目能攒人。", "观点｜栏目 > 热点"),
            ("不要为了流量编故事，翻车成本很高", "编一次，后面每条都有人扒。", "观点｜编故事的代价"),
            ("直播不是救命稻草", "内容跑不通，开播也没人留。", "观点｜直播救不了内容"),
            ("低价冲量之后，你拿什么留住人", "9.9 卖完，正价一个不回头。", "观点｜低价之后靠什么"),
            ("人设不是演出来的，是选出来的", "你本来是什么样，就放大哪一面。", "观点｜人设怎么选"),
            ("同城生意，粉丝数没那么重要", "5000 个本地粉，比 10 万泛粉值钱。", "观点｜同城看粉丝质量"),
            ("别急着投流，先把内容跑通", "自然流量都留不住，投流就是烧钱。", "观点｜先跑通再投流"),
            ("拍得越专业，越没人信", "太像广告的片子，用户第一反应是划走。", "观点｜太专业反而没人信"),
            ("一个人也能做，但要先定好节奏", "日更做不到，就固定每周三条。", "观点｜一个人的节奏"),
            ("账号做不起来，多半是定位太宽", "什么都发，等于什么都不是。", "观点｜定位要窄"),
        ],
        "日常": [
            ("开店第 100 天，早上 4 点起来备货", "4:10 的市场，灯比人多。", "日常｜开店第 100 天"),
            ("今天的单子做完了，坐下歇会儿", "最后一单送出去，已经晚上 9 点。", "日常｜收工"),
            ("后厨今天出了点状况", "蒸箱坏了，20 份订单全退了。", "日常｜蒸箱坏了"),
            ("带徒弟第一天，教他切菜", "切了 3 斤土豆，手抖得握不住刀。", "日常｜带徒弟"),
            ("下雨天没客人，擦了一下午桌子", "雨天没人来，正好把店擦一遍。", "日常｜下雨天"),
            ("去市场进货，看看今天什么价", "今天的青菜涨了 8 毛，我跟老板磨了 10 分钟。", "日常｜进货"),
            ("店里最忙的 10 分钟，原速放给你看", "中午 12 点，10 分钟出了 14 单。", "日常｜最忙的 10 分钟"),
            ("收工后算账，今天挣了多少", "流水 1860，扣掉成本剩多少，我算给你看。", "日常｜收工算账"),
            ("老顾客来了 8 年，今天带孙子来", "他说这家店比他孙子还大两岁。", "日常｜8 年的老客"),
            ("装修第 3 天，墙面终于好了", "刷了三遍才匀，胳膊抬不起来。", "日常｜装修第 3 天"),
            ("冰箱坏了，损失了多少", "一柜子货全化了，算完心疼。", "日常｜冰箱坏了"),
            ("给自己放一天假，去了趟河边", "一年到头，第一次工作日休息。", "日常｜放一天假"),
        ],
        "促销": [
            ("今天下午 3 点开播，前 50 单半价", "3 点开播，前 50 单半价，抢完恢复原价。", "开播｜前 50 单半价"),
            ("到店报暗号，送一份小菜", "到店说「老规矩」，送一份招牌小菜。", "到店｜报暗号送小菜"),
            ("本周团购：2 人餐 68，限量 100 份", "2 人餐 68，含两荤一素，限量 100 份。", "团购｜2 人餐 68"),
            ("清仓直播，今晚 8 点，卖完下架", "今晚 8 点清仓，卖完直接下架。", "清仓｜今晚 8 点"),
            ("新客首单 9.9，限同城", "同城新客首单 9.9，一人限一次。", "新客｜首单 9.9"),
            ("会员储值 500 送 100", "充 500 送 100，当天就能用。", "储值｜充 500 送 100"),
            ("节日套餐上线，提前订有折扣", "节日套餐提前 3 天订，立减 30。", "套餐｜提前订减 30"),
            ("尾货处理，3 件 99", "尾货 3 件 99，尺码不全，挑到算赚。", "尾货｜3 件 99"),
            ("开业前 3 天，全场 7 折", "开业前 3 天全场 7 折，只做 3 天。", "开业｜前 3 天 7 折"),
            ("老带新：带一位朋友来，各减 20", "带一个朋友来，两个人各减 20。", "老带新｜各减 20"),
            ("限时秒杀，每场只放 20 单", "每场只放 20 单，抢完等下一场。", "秒杀｜每场 20 单"),
            ("换季清仓，最后 2 天", "换季清仓只剩 2 天，卖不掉的打包捐了。", "清仓｜最后 2 天"),
        ],
    },
    "视频号": {
        "干货": [
            ("40 岁转行，我整理了 6 条实在建议", "42 岁那年我换了行，这 6 条是踩过坑才明白的。", "建议｜40 岁转行 6 条"),
            ("带团队 10 年，我只用这 3 张表", "人一多就乱，靠 3 张表把事盯住。", "管理｜3 张表带团队"),
            ("怎么开会才不浪费时间：4 步流程", "会开两小时没结论，多半是少了第 2 步。", "方法｜4 步开会法"),
            ("合同里最容易漏的 5 个条款", "签之前翻到这 5 条，能少赔不少钱。", "清单｜合同必看 5 条"),
            ("给孩子讲题，先讲这一步", "讲十遍不会，是漏了「先问他怎么想」。", "方法｜讲题先讲这步"),
            ("家庭记账：3 个账户就够", "记了 5 年账，最后只留 3 个账户。", "方法｜3 个账户记账"),
            ("中年体检该查什么，按年龄列清楚", "40 岁以后，这几项别省。", "清单｜体检按年龄查"),
            ("第一次见客户，聊这 3 个话题不冷场", "别一上来谈价格，先聊这 3 个。", "方法｜见客户聊什么"),
            ("每周复盘 20 分钟，用这 4 个问题", "一周 20 分钟，比加班一晚上有用。", "方法｜4 个复盘问题"),
            ("怎么拒绝别人又不伤人：3 句话", "拒绝不是翻脸，是把话说清楚。", "方法｜拒绝的 3 句话"),
            ("买房前必须算清的 4 笔钱", "首付只是第一笔，后面还有 3 笔。", "清单｜买房 4 笔钱"),
            ("学一个新技能，先定 90 天", "不定期限的学习，最后都变成收藏。", "方法｜90 天学一样"),
        ],
        "案例": [
            ("社区超市靠邻里群做到月流水 30 万", "一个 200 人的群，撑起一家店的三成流水。", "案例｜邻里群月流水 30 万"),
            ("45 岁开面馆，第一年怎么活下来的", "第一年没赚钱，靠三件事撑住了。", "案例｜面馆第一年"),
            ("20 年会计转做代账，第一批客户从哪来", "离职时带走的不只是经验，还有 3 个老客户。", "案例｜会计转代账"),
            ("夫妻店请了第一个员工之后", "请人之后，反而更累了两个月。", "案例｜夫妻店请人"),
            ("一个乡镇快递站的十年", "十年里，件量涨了 20 倍，人还是那两个。", "案例｜快递站十年"),
            ("退休后做民宿，第一年亏了多少", "装修花了 40 万，第一年入住率不到四成。", "案例｜民宿第一年"),
            ("从大厂离职回县城，收入砍半但睡得好", "工资少一半，通勤从 90 分钟变成 5 分钟。", "案例｜回县城之后"),
            ("一个培训班的口碑是怎么攒起来的", "不投广告，靠毕业学员的家长一句话。", "案例｜培训班的口碑"),
            ("同样的店，换了个招牌生意就好了", "只改了招牌和灯光，进店率翻倍。", "案例｜换招牌之后"),
            ("做砸的一次促销，赔了 2 万学到什么", "满 100 送 50，三天赔了 2 万。", "翻车｜促销赔了 2 万"),
            ("小店怎么把老客留住：一张手写卡", "每单塞一张手写卡，复购多了一截。", "案例｜一张手写卡"),
            ("30 人小厂，靠一个改款活下来", "老产品卖不动，改了一处结构起死回生。", "案例｜小厂改款"),
        ],
        "观点": [
            ("生意难做，但别把原因都推给环境", "同样的街，有人关门有人排队。", "观点｜别都怪环境"),
            ("中年人的稳，是留了退路", "手里有 6 个月生活费，说话才不慌。", "观点｜留退路"),
            ("别看不起小生意", "一个小摊，供出两个大学生。", "观点｜小生意不小"),
            ("经验值钱，但要看对谁", "跟对人，经验是资产；跟错人，是包袱。", "观点｜经验给谁用"),
            ("便宜不是竞争力", "便宜只能赢一次，信任能赢十年。", "观点｜便宜赢不了长期"),
            ("别把员工当成本", "人走了再招，成本更高。", "观点｜员工不是成本"),
            ("熟人社会里，口碑比广告管用", "一条差评，整条街都知道。", "观点｜口碑大于广告"),
            ("该花的钱要花，比如体检", "省体检的钱，最后都花在医院。", "观点｜体检这笔钱"),
            ("别用加班解决管理问题", "加班是症状，不是解药。", "观点｜加班解决不了管理"),
            ("孩子的事，慢一点没关系", "跑得快的孩子，不一定走得远。", "观点｜孩子慢一点"),
            ("不要把全部积蓄押在一个店上", "all in 的故事好听，活下来的少。", "观点｜别 all in"),
            ("会算账，比会吃苦更重要", "忙一年不赚钱，多半是账没算清。", "观点｜先学会算账"),
        ],
        "日常": [
            ("早上 5 点半的菜市场", "这个点的市场，比任何时候都热闹。", "日常｜5 点半的菜市场"),
            ("店里的一天，从开门到打烊", "从卷帘门拉开到最后一盏灯关掉。", "日常｜店里的一天"),
            ("回老家看父母，院子里的柿子熟了", "我妈说今年柿子结得多，让我带一箱走。", "日常｜老家的柿子"),
            ("员工聚餐，喝了点酒说了几句心里话", "平时不说的话，酒后才说得出口。", "日常｜员工聚餐"),
            ("今天停电，我们点了蜡烛", "停电两小时，反而来了不少客人。", "日常｜停电那天"),
            ("整理十年前的账本", "翻到第一本账，字歪歪扭扭。", "日常｜十年前的账本"),
            ("带孙子去公园，遇到老邻居", "十年没见，一眼就认出来了。", "日常｜公园遇到老邻居"),
            ("下雨，店里没什么人，擦了擦货架", "雨天最适合把角角落落擦一遍。", "日常｜雨天擦货架"),
            ("自己修了漏水的水管", "叫师傅要 200，自己买了 15 块的接头。", "日常｜修水管"),
            ("一年的最后一天，算完账坐着发呆", "数字对上了，人却有点空。", "日常｜年末算账"),
            ("第一次用手机拍视频，手抖", "拍了 8 遍才有一条能看。", "日常｜第一次拍视频"),
            ("把老照片翻出来，讲个故事", "这张是 2008 年，店刚开张那天。", "日常｜老照片里的故事"),
        ],
        "促销": [
            ("中秋礼盒预定，老客优先", "礼盒开始预定，老客先挑，数量不多。", "预定｜中秋礼盒"),
            ("会员日：每月 15 号，全场 9 折", "每月 15 号会员日，全场 9 折。", "会员日｜每月 15 号"),
            ("新店开业，前 3 天 8 折", "新店开张，前 3 天 8 折，欢迎来看看。", "开业｜前 3 天 8 折"),
            ("老带新，双方各得 50 元券", "带一位新朋友来，两边各得 50 元券。", "老带新｜各得 50"),
            ("年货预定，满 300 减 50", "年货开始预定，满 300 减 50，可自提。", "年货｜满 300 减 50"),
            ("社区团购第 8 期，今晚截单", "第 8 期团购今晚截单，明早到货。", "团购｜今晚截单"),
            ("换季清仓，到店自提再减 10", "换季清仓，到店自提再减 10。", "清仓｜自提再减 10"),
            ("储值卡：充 1000 送 150", "储值 1000 送 150，全家都能用。", "储值｜充 1000 送 150"),
            ("端午粽子预定，只剩 40 份", "粽子只剩 40 份，预定的优先取。", "预定｜粽子剩 40 份"),
            ("本周特价：3 样家常菜打包 39", "3 样家常菜打包 39，够两个人吃。", "特价｜39 元三样"),
            ("暑期班早鸟价，6 月 30 日前报名", "早鸟价到 6 月 30 日，之后恢复原价。", "早鸟｜6 月 30 日前"),
            ("年末答谢：老客凭消费记录领礼", "老客凭消费记录来店里领一份礼。", "答谢｜老客领礼"),
        ],
    },
    "公众号": {
        "干货": [
            ("一份可以直接用的年度内容规划模板", "每到年底都在补规划，这份模板照着填就行。", "模板｜年度内容规划表"),
            ("怎么写一份让老板看得懂的分析报告", "报告没人看，多半是第一页就没说到点上。", "方法｜报告第一页写什么"),
            ("客户分层：4 个维度、3 个动作", "客户不是越多人越好，是要分层。", "方法｜4 维度分客户"),
            ("从 0 搭建私域：6 个步骤和每步的坑", "私域不是拉个群，6 步走完才算搭起来。", "指南｜私域 6 步"),
            ("招聘面试的 10 个问题，按岗位分", "这 10 个问题，比「你有什么优点」有用。", "清单｜面试 10 问"),
            ("合同审核清单：签之前逐条对", "签合同前，把这份清单逐条过一遍。", "清单｜合同逐条对"),
            ("定价的 3 种方法，各适合什么阶段", "成本加成、竞品参考、价值定价，用错阶段就亏。", "方法｜3 种定价"),
            ("月度复盘的 5 个问题和一个模板", "复盘不是写总结，是回答 5 个问题。", "模板｜月度复盘 5 问"),
            ("怎么开一场 30 分钟就出结论的会", "会前 3 件事做好，30 分钟足够。", "方法｜30 分钟开会"),
            ("做预算：从收入倒推的 4 步", "预算不是拍脑袋，是从目标倒推。", "方法｜预算 4 步"),
            ("培训新人的 30 天计划表", "新人第一个月没人管，三个月就跑了。", "模板｜新人 30 天"),
            ("做一份能落地的 SOP：结构 + 示例", "SOP 写成小说没人看，写成清单才有人用。", "模板｜SOP 怎么写"),
        ],
        "案例": [
            ("一家 12 人的公司，靠复盘把毛利提了 8 个点", "没裁员、没涨价，只改了每周一次的复盘。", "案例｜复盘提毛利 8 个点"),
            ("从年入 50 万到 300 万，他改了三件事", "三件事里，最难的是第二件。", "案例｜三年翻 6 倍"),
            ("一个区域品牌的渠道调整复盘", "砍掉一半经销商，反而卖得更多。", "复盘｜渠道砍一半"),
            ("客户流失 30% 之后，我们做了什么", "流失不是突然发生的，是半年前就开始了。", "复盘｜客户流失 30%"),
            ("一次失败的投放：花了 20 万，回本 3 万", "投放没问题，问题在落地页。", "复盘｜20 万投放回本 3 万"),
            ("把客服变成销售：一个团队的改造记录", "同一批人，加了 3 个动作，转化翻倍。", "案例｜客服变销售"),
            ("涨价 15% 之后，老客为什么没走", "涨价前做了两件事，老客一个没跑。", "案例｜涨价 15%"),
            ("两家门店，同样的位置，差在排班", "同一条街，一家排队一家空。", "对比｜差在排班"),
            ("库存压了 300 万，怎么一步步清掉", "清了 9 个月，代价是毛利率掉了 6 个点。", "复盘｜300 万库存"),
            ("从代工到自有品牌，三年的取舍", "第一年亏，第二年平，第三年才敢投广告。", "案例｜代工转品牌"),
            ("一个 20 年老厂的数字化，做到哪一步", "没上大系统，先把 3 张表搬到线上。", "案例｜老厂数字化"),
            ("招错一个人，损失了多少", "算上招聘、培训、返工和客户流失，数字吓人。", "复盘｜招错人的成本"),
        ],
        "观点": [
            ("增长不是唯一答案，利润才是", "营收翻倍、利润腰斩的公司，我见过太多。", "观点｜要增长还是要利润"),
            ("别用战术勤奋掩盖战略懒惰", "每天忙到 11 点，方向错了全白费。", "观点｜战术勤奋"),
            ("小公司不需要复杂的管理制度", "20 个人以内，三张表比制度管用。", "观点｜小公司别搞制度"),
            ("降价是最容易做的决定，也是最贵的", "降一次价，要用两年才能涨回来。", "观点｜降价的代价"),
            ("客户说的需求，不一定是真需求", "客户要更快的马，其实是要更快到。", "观点｜真需求是什么"),
            ("老板的认知，就是公司的天花板", "公司长不大，往往卡在老板自己。", "观点｜认知天花板"),
            ("别急着扩张，先把单店模型跑通", "一家店不赚钱，十家店只会亏十倍。", "观点｜先跑通单店"),
            ("AI 不会取代你，会用 AI 的人会", "工具只是工具，判断还是人的事。", "观点｜AI 与判断力"),
            ("品牌是省下来的广告费", "有牌子，获客成本能低一半。", "观点｜品牌即成本"),
            ("慢一点，把一件事做透", "什么都做，等于什么都做不好。", "观点｜做透一件事"),
            ("数据不会说谎，但会误导", "只看一个指标，结论一定是错的。", "观点｜数据会误导"),
            ("长期主义是选对方向，然后熬", "方向错了，坚持只是加速失败。", "观点｜长期主义的前提"),
        ],
        "日常": [
            ("这一年的 12 个月，我们做了什么", "把 12 个月的月报翻出来，重新看了一遍。", "年终｜12 个月复盘"),
            ("公司搬家的那天", "搬了 6 个小时，最后一箱是旧合同。", "日常｜搬家那天"),
            ("写在第 100 篇推文", "第 100 篇，说点平时不说的。", "日常｜第 100 篇"),
            ("一次内部复盘会的记录", "会上吵了 40 分钟，最后定了一件事。", "记录｜一次复盘会"),
            ("团队去团建，聊了些工作以外的事", "原来大家都养猫。", "日常｜团建"),
            ("我们招了一个应届生，三个月后的反馈", "他提的 3 个问题，把我们的流程问住了。", "日常｜应届生三个月"),
            ("年末总结：三件做对的事，两件做错的", "做错的那两件，代价都不小。", "年终｜三对两错"),
            ("一位老客户的来信", "合作 7 年，他第一次写信来。", "日常｜老客户的信"),
            ("那两年我们怎么撑过来的", "账上只剩 3 个月工资的时候。", "回顾｜最难的那两年"),
            ("一次加班到凌晨的记录", "凌晨 2 点，楼下保安给我们泡了面。", "日常｜凌晨 2 点"),
            ("换了新的办公室，第一天的样子", "空荡荡的，先拍了张照。", "日常｜新办公室第一天"),
            ("十年了，写给最早的那批客户", "第一批 12 个客户，现在还剩 4 个。", "十年｜写给老客户"),
        ],
        "促销": [
            ("年度会员招募：权益和价格一次说清", "会员权益、价格、怎么用，一次讲清楚。", "会员｜年度权益说明"),
            ("双十一活动规则（附避坑说明）", "规则看着复杂，其实就三条。", "活动｜双十一规则"),
            ("新课上线，前 100 名有早鸟价", "新课上线，前 100 名早鸟价。", "上新｜前 100 名早鸟"),
            ("老客户续费优惠，仅限本月", "续费优惠只到月底，老客户专属。", "续费｜仅限本月"),
            ("年终答谢：三重礼遇", "年终答谢三重礼，老客户都有份。", "答谢｜三重礼遇"),
            ("团购方案：3 人起，阶梯价", "3 人起团，人越多单价越低。", "团购｜阶梯价"),
            ("春季课程表和新价目", "春季课表出来了，价格一并公布。", "课表｜春季班"),
            ("限量体验名额，先到先得", "体验名额 30 个，报满即止。", "体验｜30 个名额"),
            ("企业内训套餐，按人数报价", "内训按人数分档报价，先看方案。", "内训｜按人数报价"),
            ("换季清仓，库存清单公开", "库存清单直接公开，卖完即止。", "清仓｜库存公开"),
            ("推荐有礼：成功推荐一位，双方各得", "推荐一位朋友，两边都有礼。", "推荐｜双方各得"),
            ("年度服务包，含 4 次上门", "年度服务包含 4 次上门，比单次划算。", "服务包｜含 4 次上门"),
        ],
    },
}


def default_start():
    """默认从下一个周一开始排，周一开工最顺。"""
    t = date.today()
    return t + timedelta(days=(7 - t.weekday()) % 7)


def md(d):
    return f"{d.month}/{d.day:02d}"


def wd_cn(d):
    return WEEK_CN[d.weekday()]


def parse_date(s):
    s = str(s).strip()
    if not s:
        raise hk.UserError("--start 要写日期，比如 2026-12-07")
    m = re.match(r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?$", s)
    if not m:
        m = re.match(r"^(\d{4})(\d{2})(\d{2})$", s)
    if not m:
        raise hk.UserError(f"日期认不出：{s}（写成 2026-12-07 这样的）")
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        raise hk.UserError(f"这个日期不存在：{s}")


def cell_date(v):
    """读单元格里的日期，返回 (日期, 是否没写年份)；读不出日期返回 (None, False)。"""
    if isinstance(v, datetime):
        return v.date(), False
    if isinstance(v, date):
        return v, False
    if v is None:
        return None, False
    s = str(v).strip()
    if not s:
        return None, False
    m = re.match(r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3))), False
        except ValueError:
            return None, False
    m = re.match(r"^(\d{1,2})[-/.月](\d{1,2})日?$", s)
    if m:
        try:
            return date(2000, int(m.group(1)), int(m.group(2))), True
        except ValueError:
            return None, False
    return None, False


def parse_pillars(spec, platform):
    if not spec:
        tpl = PILLAR_TEMPLATE[platform]
        return [p for p in PILLARS if tpl[p] >= 0.15][:3]
    got = [x for x in re.split(r"[,，、/\s+]+", spec.strip()) if x]
    if not got:
        raise hk.UserError("--pillars 是空的：写 干货,案例,观点 这样")
    bad = [x for x in got if x not in PILLARS]
    if bad:
        raise hk.UserError(f"不认识的支柱：{'、'.join(bad)}。只能用：{'、'.join(PILLARS)}")
    out = []
    for x in got:
        if x not in out:
            out.append(x)
    return out


def build(platform, weeks, posts_per_week, pillars, start):
    cfg = PLATFORMS[platform]
    dates = []
    for w in range(weeks):
        wstart = start + timedelta(days=7 * w)
        order = cfg["pref"][w % 7:] + cfg["pref"][:w % 7]
        dates += sorted(wstart + timedelta(days=order[k]) for k in range(posts_per_week))
    dates.sort()
    out, counts = [], {}
    for i, d in enumerate(dates):
        pick = None
        for off in range(len(pillars)):
            p = pillars[(i + off) % len(pillars)]
            if out and (d - out[-1]["date"]).days == 1 and out[-1]["pillar"] == p:
                continue
            pick = p
            break
        if pick is None:
            pick = pillars[i % len(pillars)]
        bank = TOPICS[platform][pick]
        n = counts.get(pick, 0)
        counts[pick] = n + 1
        topic, hook, angle = bank[n % len(bank)]
        form = FORM[platform][pick]
        out.append({"date": d, "week": (d - start).days // 7 + 1, "time": cfg["slots"][0],
                    "pillar": pick, "topic": topic, "hook": hook, "angle": angle,
                    "form": form, "img": IMG[(platform, pick)],
                    "status": "待拍" if form in ("视频", "口播") else "待写"})
    return out


# ---------- Excel ----------


def write_xlsx(out, posts, platform, start, title=None):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "日历视图"
    ws.sheet_view.showGridLines = False
    thin = Side(style="thin", color="BFBFBF")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells("A1:H1")
    ws["A1"] = title or f"内容日历 · {platform} · {len(posts)} 条（改完用 plan/check 复查）"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 28

    for j, w in enumerate([13, 20, 20, 20, 20, 20, 20, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    c = ws.cell(2, 1, "周次")
    for j in range(7):
        ws.cell(2, j + 2, WEEK_CN[j])
    for j in range(1, 9):
        c = ws.cell(2, j)
        c.font = Font(bold=True, size=10.5)
        c.fill = PatternFill("solid", fgColor="EDEDED")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bd
    ws.row_dimensions[2].height = 22

    monday0 = start - timedelta(days=start.weekday())
    last = max((p["date"] for p in posts), default=start)
    nw = (last - monday0).days // 7 + 1
    by_date = {}
    for p in posts:
        by_date.setdefault(p["date"], []).append(p)

    for w in range(nw):
        r = 3 + w
        ws.row_dimensions[r].height = 92
        a = ws.cell(r, 1, f"第 {w + 1} 周\n{md(monday0 + timedelta(days=7 * w))}–{md(monday0 + timedelta(days=7 * w + 6))}")
        a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        a.font = Font(size=10, bold=True)
        a.border = bd
        for j in range(7):
            d = monday0 + timedelta(days=7 * w + j)
            cell = ws.cell(r, j + 2)
            ps = by_date.get(d, [])
            if ps:
                p = ps[0]
                txt = f"{md(d)} {p['time']}\n【{p['pillar'] or '缺支柱'}】{p['form']}\n{p['topic'] or '（缺选题）'}"
                if len(ps) > 1:
                    txt += f"\n+{len(ps) - 1} 条见清单"
                cell.value = txt
                cell.fill = PatternFill("solid", fgColor=PILLAR_COLOR.get(p["pillar"], "F2F2F2"))
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            cell.border = bd
            cell.font = Font(size=9.5)

    note_r = 3 + nw + 1
    ws.merge_cells(start_row=note_r, start_column=1, end_row=note_r, end_column=8)
    n = ws.cell(note_r, 1, "发布时段：" + " / ".join(PLATFORMS[platform]["slots"])
                + f"；平台建议每周 {PLATFORMS[platform]['freq'][0]}–{PLATFORMS[platform]['freq'][1]} 条。"
                + " 格子颜色按支柱区分：干货蓝、案例绿、观点黄、日常紫、促销红。")
    n.font = Font(size=9, color="777777")
    n.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    ls = wb.create_sheet("清单")
    head = ["周次", "日期", "星期", "发布时间", "平台", "内容支柱", "选题", "形式",
            "标题方向", "配图要求", "状态"]
    ls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(head))
    t = ls.cell(1, 1, f"{platform} 内容日历清单 · {len(posts)} 条")
    t.font = Font(bold=True, size=13)
    t.alignment = Alignment(horizontal="left", vertical="center")
    ls.row_dimensions[1].height = 26
    for j, h in enumerate(head, 1):
        c = ls.cell(2, j, h)
        c.font = Font(bold=True, size=10)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = bd
    for i, p in enumerate(posts, 3):
        vals = [p["week"], p["date"], wd_cn(p["date"]), p["time"], platform, p["pillar"],
                p["topic"], p["form"], p["angle"], p["img"], p["status"]]
        for j, v in enumerate(vals, 1):
            c = ls.cell(i, j, v)
            c.border = bd
            c.font = Font(size=10)
            c.alignment = Alignment(horizontal="center" if j in (1, 3, 4, 5, 6, 8, 11) else "left",
                                    vertical="center", wrap_text=True)
            if j == 2:
                c.number_format = "yyyy-mm-dd"
        ls.row_dimensions[i].height = 34
    for j, w in enumerate([6, 11.5, 7, 9, 8.5, 9, 30, 7, 24, 30, 7], 1):
        ls.column_dimensions[get_column_letter(j)].width = w
    ls.freeze_panes = "A3"
    ls.auto_filter.ref = f"A2:K{max(2, 2 + len(posts))}"
    ls.sheet_view.showGridLines = False

    wb.save(str(out))


# ---------- 日历 ----------


def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def ics_fold(line):
    out, cur = [], b""
    for ch in line:
        b = ch.encode("utf-8")
        limit = 75 if not out else 74
        if len(cur) + len(b) > limit:
            out.append(cur)
            cur = b""
        cur += b
    out.append(cur)
    return b"\r\n ".join(out) + b"\r\n"


def write_ics(out, posts, platform):
    now = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//hopkit-content-calendar//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:" + ics_esc(f"内容日历·{platform}")]
    for p in posts:
        h, m = (int(x) for x in p["time"].split(":"))
        st = datetime.combine(p["date"], dtime(h, m))
        en = st + timedelta(minutes=30)
        desc = (f"平台：{platform}\n支柱：{p['pillar']}\n形式：{p['form']}\n"
                f"标题方向：{p['angle']}\n开头钩子：{p['hook']}\n配图：{p['img']}\n状态：{p['status']}")
        lines += ["BEGIN:VEVENT",
                  f"UID:{uuid.uuid4().hex}@hopkit-content-calendar",
                  f"DTSTAMP:{now}",
                  f"DTSTART:{st:%Y%m%dT%H%M%S}",
                  f"DTEND:{en:%Y%m%dT%H%M%S}",
                  "SUMMARY:" + ics_esc(f"【{p['pillar']}】{p['topic']}"),
                  "DESCRIPTION:" + ics_esc(desc),
                  "CATEGORIES:" + ics_esc(p["pillar"]),
                  "TRANSP:TRANSPARENT",
                  "END:VEVENT"]
    lines.append("END:VCALENDAR")
    Path(out).write_bytes(b"".join(ics_fold(x) for x in lines))


# ---------- Word ----------


class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.4)

    def run(self, p, text, size=11, font="宋体", bold=False, color=None):
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        r = p.add_run("" if text is None else str(text))
        r.font.name = "Times New Roman"
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r.font.size = Pt(size)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor(*color)
        return r

    def p(self, text="", size=11, font="宋体", bold=False, center=False, before=0, after=2, color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.4
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9.5):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


def write_docx(out, posts, platform, weeks, start, pillars):
    d = Doc()
    end = start + timedelta(days=7 * weeks - 1)
    d.p("选题清单", 20, "黑体", True, center=True, after=2)
    d.p(f"{platform}　｜　{start:%Y-%m-%d} 至 {end:%Y-%m-%d}　｜　{weeks} 周　｜　共 {len(posts)} 条",
        9.5, color=(110, 110, 110), center=True, after=10)

    d.h("怎么用这份清单")
    d.p("每条选题都是现成的，括号里没有占位符，照着写或照着拍就行。开头钩子就是正文/视频的第一句话，"
        "直接照念，别改成「大家好，今天给大家分享」——前三秒的差别全在这一句。", 10.5)
    d.p("标题方向是发布时用的标题写法，可以按平台习惯微调字数；配图要求在 Excel 清单的第 10 列。"
        "每条下面列的「备选」是选题库里还没用上的，临时想换随时可以替换。", 10.5)

    for i, pillar in enumerate(pillars, 1):
        mine = [p for p in posts if p["pillar"] == pillar]
        if not mine:
            continue
        d.h(f"{'一二三四五六'[i - 1]}、{pillar}（{len(mine)} 条）")
        rows = [[f"{p['date']:%m-%d} {wd_cn(p['date'])}", p["topic"], p["hook"], p["angle"]] for p in mine]
        d.table(["日期", "选题", "开头钩子", "标题方向"], rows, [2.9, 4.8, 5.7, 2.8])
        used = {p["topic"] for p in mine}
        rest = [t for t in TOPICS[platform][pillar] if t[0] not in used]
        if rest:
            d.p("备选（可以直接替换上面任意一条）：", 10, "黑体", True, before=2, after=2)
            for topic, hook, angle in rest:
                q = d.p("", 9.5, after=1)
                d.run(q, f"· {topic}　", 9.5, "宋体", True)
                d.run(q, f"钩子：{hook}", 9.5, color=(90, 90, 90))

    d.h("发布前检查")
    for t in ["标题里有没有具体数字或结果？没有就补一个。",
              "开头第一句能不能单独成立？把「大家好」全删掉。",
              "配图有没有占位符（比如「配一张好看的图」）？换成具体要求。",
              "促销类有没有写清时间、数量、怎么参与？三样缺一就别发。",
              "发布时段按清单第 4 列，别随手改到凌晨。"]:
        d.p("· " + t, 10.5, after=1)
    d.hint("这份清单由本机生成，没有联网、没有调用模型；选题来自技能内置的选题库，可以按自己的行业改写。")
    d.save(out)


# ---------- 命令 ----------


def cmd_plan(a):
    platform = (a.platform or "").strip()
    if platform not in PLATFORMS:
        raise hk.UserError(f"不认识的平台：{a.platform or '（空）'}。现在支持：{'、'.join(PLATFORMS)}")
    if not (1 <= a.weeks <= 12):
        raise hk.UserError("--weeks 写 1～12（一次排 1～12 周，默认 4）")
    if not (1 <= a.posts <= 7):
        raise hk.UserError("--posts 写 1～7（每周发几条；一周 7 天，一天最多排 1 条）")
    pillars = parse_pillars(a.pillars, platform)
    start = parse_date(a.start) if a.start else default_start()
    if start.weekday() != 0:
        snap = start + timedelta(days=(7 - start.weekday()) % 7)
        print(f"起始日是{wd_cn(start)}，日历按周一到周日排，从下一个周一 {snap:%Y-%m-%d} 开始。")
        start = snap
    posts = build(platform, a.weeks, a.posts, pillars, start)
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()

    xlsx = hk.new_path(outdir / "内容日历.xlsx")
    ics = hk.new_path(outdir / "内容日历.ics")
    docx = hk.new_path(outdir / "选题清单.docx")
    write_xlsx(xlsx, posts, platform, start)
    write_ics(ics, posts, platform)
    write_docx(docx, posts, platform, a.weeks, start, pillars)

    cfg = PLATFORMS[platform]
    end = start + timedelta(days=7 * a.weeks - 1)
    print(f"内容日历：{platform}　{a.weeks} 周　每周 {a.posts} 条　共 {len(posts)} 条")
    print(f"周期：{start:%Y-%m-%d}（{wd_cn(start)}）至 {end:%Y-%m-%d}　｜　支柱轮换：{' → '.join(pillars)}")
    print(f"平台节奏：{cfg['note']}；常见时段 {'、'.join(cfg['slots'])}")
    print(f"平台建议：{TEMPLATE_NOTE[platform]}")
    if not a.pillars:
        print(f"没指定 --pillars，按平台配比默认用：{'、'.join(pillars)}（要换：--pillars 干货,案例,观点）")
    lo, hi = cfg["freq"]
    if a.posts < lo:
        print(f"⚠ 每周 {a.posts} 条，低于这个平台常见的 {lo}–{hi} 条；想做起来建议加到 {lo} 条以上。")
    elif a.posts > hi:
        print(f"⚠ 每周 {a.posts} 条，高于常见的 {lo}–{hi} 条；先保证质量，别为了凑数发。")
    else:
        print(f"频率：每周 {a.posts} 条，在常见区间 {lo}–{hi} 条之内。")
    if len(pillars) == 1 and a.posts > 1:
        print("⚠ 只给了一个支柱，相邻两天必然重复；至少给两个支柱才轮得开。")

    for w in range(1, a.weeks + 1):
        ws_ = start + timedelta(days=7 * (w - 1))
        print(f"\n第 {w} 周（{md(ws_)}–{md(ws_ + timedelta(days=6))}）")
        week = [p for p in posts if p["week"] == w]
        if not week:
            print("  （空）")
        for p in week:
            print(f"  {p['date']:%m/%d} {wd_cn(p['date'])} {p['time']}  【{p['pillar']}】{p['topic']}　{p['form']}")

    dup = 0
    for x, y in zip(posts, posts[1:]):
        if (y["date"] - x["date"]).days == 1 and y["pillar"] == x["pillar"]:
            dup += 1
    slots = set(PLATFORMS[platform]["slots"])
    bad_t = [p for p in posts if p["time"] not in slots]
    counts = {}
    for p in posts:
        counts[p["week"]] = counts.get(p["week"], 0) + 1
    print()
    print(f"自检：支柱连续两天重复 {dup} 处；每周条数 {'/'.join(str(counts.get(w, 0)) for w in range(1, a.weeks + 1))}；"
          f"发布时间{'都在' if not bad_t else '有 ' + str(len(bad_t)) + ' 条不在'}平台建议时段")
    print(f"已存：\n  {xlsx.resolve()}\n  {ics.resolve()}（{len(posts)} 条日程）\n  {docx.resolve()}")
    print("改完 Excel 用 check 复查：plan 出的清单可以直接改选题和时间，check 会告诉你哪条还得补。")
    return 0


def cmd_check(a):
    from openpyxl import load_workbook
    f = hk.need_file(a.file, ".xlsx", ".xlsm")
    try:
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    ws = wb["清单"] if "清单" in wb.sheetnames else wb[wb.sheetnames[0]]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    if not rows:
        raise hk.UserError("这个表是空的")

    hr, col = None, {}
    for i, r in enumerate(rows[:8]):
        names = [str(v).strip() if v is not None else "" for v in r]
        if "日期" in names and "选题" in names:
            hr = i
            col = {n: j for j, n in enumerate(names) if n}
            break
    if hr is None:
        raise hk.UserError("没找到清单表头：头几行至少要有「日期」和「选题」两列（plan 出的文件自带）")

    def get(r, name):
        j = col.get(name)
        if j is None or j >= len(r):
            return None
        v = r[j]
        return None if v is None else v

    recs = []
    for i, r in enumerate(rows[hr + 1:], hr + 2):
        if all(v is None or str(v).strip() == "" for v in r):
            continue
        dt, yearless = cell_date(get(r, "日期"))
        recs.append({"row": i, "date": dt, "yearless": yearless, "date_raw": get(r, "日期"),
                     "pillar": str(get(r, "内容支柱") or "").strip(),
                     "topic": str(get(r, "选题") or "").strip(),
                     "time": str(get(r, "发布时间") or "").strip()})

    if not recs:
        print(f"{f.name}：清单里没读到数据行（表头在第 {hr + 1} 行，往下是空的）。")
        return 0

    bad = []
    for r in recs:
        if r["date"] is None:
            v = r["date_raw"]
            why = "空着" if v is None or str(v).strip() == "" else f"写的是「{v}」"
            bad.append(("x", r["row"], f"日期认不出（{why}）—— 改成 2026-12-07 这样的日期"))
        elif r["yearless"]:
            bad.append(("!", r["row"],
                        f"日期没写年份（读成 {r['date']:%m/%d}）—— 补成全的，跨年排期和「同一天」的检查才准"))
        if not r["pillar"]:
            bad.append(("x", r["row"], "内容支柱是空的 —— 填 干货/案例/观点/日常/促销 里最接近的一个"))
        elif r["pillar"] not in PILLARS:
            bad.append(("x", r["row"], f"内容支柱「{r['pillar']}」不在模板里 —— 用 干货/案例/观点/日常/促销"))
        if not r["topic"]:
            bad.append(("x", r["row"], "选题是空的 —— 补一条能直接写的选题，别留占位符"))

    by_day = {}
    for r in recs:
        if r["date"]:
            by_day.setdefault(r["date"], []).append(r)
    for d, ps in sorted(by_day.items()):
        if len(ps) > 2:
            bad.append(("x", ps[0]["row"],
                        f"{d:%m/%d} 这天排了 {len(ps)} 条（第 {'、'.join(str(p['row']) for p in ps)} 行）"
                        f"—— 一天最多 2 条，挪掉 {len(ps) - 2} 条"))
        elif len(ps) == 2:
            bad.append(("!", ps[0]["row"],
                        f"{d:%m/%d} 出现 2 条（第 {'、'.join(str(p['row']) for p in ps)} 行）"
                        "—— 确认是有意一天双更，还是重复录入"))

    bad.sort(key=lambda b: (b[1], b[0] != "x"))
    errs = [b for b in bad if b[0] == "x"]
    warns = [b for b in bad if b[0] == "!"]
    days = sorted(r["date"] for r in recs if r["date"] and not r["yearless"])
    span = f"，{days[0]:%m/%d} 至 {days[-1]:%m/%d}" if days else ""
    print(f"检查 {f.name}：清单 {len(recs)} 条{span}")
    for lv, r, msg in bad:
        print(f"{'✘' if lv == 'x' else '⚠'} 第 {r} 行：{msg}")
    if not bad:
        print("没查出问题：日期不重、每天不超 2 条、支柱都填了、选题都有。可以直接照着排。")
    else:
        print(f"\n{len(errs)} 处要改，{len(warns)} 处留意。")
        print("改完再跑一次 check；要重排整周，直接 plan 一份新的，别在旧表上硬改。")
    return 0


SAMPLE = [
    ("2026-12-07", "12:00", "干货", "小红书封面点击率的 7 个改法", "图文"),
    ("2026-12-08", "19:00", "案例", "改了一个简介，私信从 3 条变 30 条", "图文"),
    ("2026-12-09", "12:00", "观点", "别再追热点了，稳定输出比爆款重要", "图文"),
    ("2026-12-09", "19:00", "日常", "工作室搬家的第 3 天，乱成一团", "视频"),
    ("2026-12-09", "19:00", "促销", "本周三件 8 折，只做 3 天", "图文"),
    ("2026-12-10", "12:00", "", "被限流先别删，按这 4 步自查", "图文"),
    ("2026-12-11", "12:00", "干货", "", "图文"),
    ("2026-12-11", "19:00", "案例", "同款产品，别人卖 99 我卖 129", "图文"),
    ("2026-12-12", "12:00", "观点", "低价引流是把双刃剑", "图文"),
    ("2026-12-13", "19:00", "促销", "新客首单减 20，限量 50 份", "图文"),
]


def cmd_sample(a):
    start = date(2026, 12, 7)
    posts = []
    for i, (d, t, pillar, topic, form) in enumerate(SAMPLE):
        dt = date.fromisoformat(d)
        bank = TOPICS["小红书"].get(pillar, [])
        hit = next((x for x in bank if x[0] == topic), None)
        posts.append({"date": dt, "week": (dt - start).days // 7 + 1, "time": t, "pillar": pillar,
                      "topic": topic, "hook": hit[1] if hit else "", "angle": hit[2] if hit else "",
                      "form": form, "img": IMG[("小红书", pillar)] if pillar else "封面 3:4 竖版，大字标题不超 12 字",
                      "status": "待拍" if form in ("视频", "口播") else "待写"})
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "日历示例.xlsx")
    write_xlsx(out, posts, "小红书", start, title="内容日历 · 小红书 · 示例（故意留了 4 个问题，用来试 check）")
    print(f"已存：{out}")
    print("这份示例故意留了 4 个问题，用来试 check 能不能找出来：")
    print("  · 12/09 一天排了 3 条（一天最多 2 条）")
    print("  · 12/11 出现 2 条（确认是双更还是重复录入）")
    print("  · 第 8 行没填内容支柱")
    print("  · 第 9 行选题是空的")
    print("\n接着跑：check 日历示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读能写内容日历 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写选题清单 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print(".ics 是手写的，不需要额外依赖。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("plan", help="按平台、每周条数、内容支柱排内容日历，出 Excel、ics、Word")
    c.add_argument("--platform", required=True, help="小红书 / 抖音 / 视频号 / 公众号")
    c.add_argument("--weeks", type=int, default=4, help="排几周，1～12，默认 4")
    c.add_argument("--posts", type=int, default=3, help="每周发几条，1～7，默认 3")
    c.add_argument("--pillars", help="内容支柱，逗号隔开，比如 干货,案例,观点")
    c.add_argument("--start", help="从哪天开始，比如 2026-12-07；默认下周一")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查日历：日期重复、同一天超过 2 条、支柱缺失、标题空")
    c.add_argument("file")
    c = s.add_parser("sample", help="出一份示例日历 日历示例.xlsx")
    c.add_argument("--out")
    return hk.run(p, {"plan": cmd_plan, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
