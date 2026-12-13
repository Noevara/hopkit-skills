"""小红薯轮播图·多页笔记：按主题拆 6–9 页（封面、痛点、方法、案例、清单、行动、尾页），
每页写标题（≤20 字）、正文（≤120 字）、配图提示（画面、文字位置、颜色），核对字数、标题党、
广告法极限词、功效承诺、站外导流、诱导互动、重复句，出《轮播文案.xlsx》和《轮播文案.txt》。
全部在本机算，不联网、不调模型、不上传数据。"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

import hk_route as hk

# find / list 用本技能自己的 routes.json（hk 默认按 _common 的上一级找，装到别的目录会找不到）
HERE = Path(__file__).resolve().parent
SKILL = HERE.parent
SKILLS = SKILL.parent
hk.routes = lambda: json.loads((SKILL / "references" / "routes.json").read_text(encoding="utf-8"))
hk.installed = lambda slug: (SKILLS / slug / "SKILL.md").exists()

TITLE_MAX = 20
BODY_MAX = 120
PAGES_MIN, PAGES_MAX = 6, 9
KIND_ALL = ("封面页", "痛点页", "方法页", "案例页", "清单页", "行动页", "尾页")

# 违禁词：类别、正则、怎么改
BAD = [
    ("极限词",
     r"(?:最(?:好|佳|强|优|大|新|低|高|便宜|专业|权威|快|全|牛|靠谱)|"
     r"第一(?!步|次|天|周|月|年|件|眼|条|句|章|节|个|位|轮|套|张|页|招|份|层)|"
     r"首个|首家|独家|唯一|顶级|极致|国家级|世界级|全网最低|销量第一|王牌|"
     r"绝无仅有|史无前例|万能|永久|领先|百分百|100\s*[%％]|人人必备)",
     "广告法不许用绝对化用语：把「最好」换成能验证的事实（用了三个月、起球很少），"
     "「第一」「国家级」直接删掉，或者写成「我用过的几款里比较顺手的」"),
    ("功效承诺",
     r"(?:治疗|治愈|根治|药到病除|疗效|抗癌|防癌|降血压|降血糖|降血脂|消炎|杀菌|"
     r"祛斑|淡斑|美白|祛痘|丰胸|生发|防脱|增高|排毒|燃脂|躺瘦|月瘦|瘦\s*\d+\s*斤|"
     r"减肥|减重|医用级|处方|无副作用|纯天然|孕妇可用|婴儿可用)",
     "普通笔记不能承诺疗效和功效：改成自己的使用感受（「用了一个月，闭口少了一些」），"
     "再加一句「效果因人而异」；涉及治病的让人去看医生"),
    ("收益承诺",
     r"(?:稳赚|保本|零风险|包过|包就业|必赚|躺赚|日入\s*\d|月入\s*\d+\s*万|"
     r"无效退款|保证赚|保证通过|必定)",
     "不能承诺收益或结果：只说过程和条件，不说「稳赚」「包过」「一定」；"
     "理财类还要写「不构成投资建议」"),
    ("站外导流",
     r"(?:微信|威信|薇信|vx|VX|wx|WX|加我|私信我|淘宝|拼多多|抖音|快手|公众号|"
     r"二维码|主页链接|1[3-9]\d{9}|QQ群|qq群)",
     "小红书不允许往站外引流：删掉平台名、微信、手机号、二维码；需要沟通，"
     "就让对方在评论区留言，或者用平台内的店铺和商品卡"),
    ("诱导互动",
     r"(?:点赞(?:并|加|\+|＋)?关注|求关注|求赞|互关|互粉|互赞|抽奖|转发抽|"
     r"关注领取|评论区扣|集赞|点赞过\s*\d+)",
     "不能用点赞、关注、抽奖换东西：改成提问式结尾（「你卡在哪一步？」），"
     "让人愿意自己说；福利走平台官方活动"),
    ("标题党",
     r"(?:震惊|必看|不看后悔|后悔没早|99\s*[%％]\s*的人|所有人都|千万别|赶紧收藏|"
     r"谁懂啊|最后一天|限时秒杀)",
     "标题党容易被降权：把「震惊」「必看」换成具体的结果和数字，"
     "参考「8 分钟出门也不重样」这种写法"),
]
BAD = [(cat, re.compile(pat), fix) for cat, pat, fix in BAD]

# 每个主题一份可直接用的素材：痛点、方法、案例、清单、第一步、封面钩子、配色
PROFILES = [
    {
        "keys": ["穿搭", "通勤", "搭配", "衣服", "衣", "显瘦", "风格", "ootd", "OOTD"],
        "audience": "上班族",
        "vis": "衣柜前的全身镜实拍，人站画面右侧 1/3，背景是一排浅色挂衣",
        "palette": ("#F2EFE9", "#1F2A37", "#C2410C"),
        "pains": ["衣柜塞满还是没得穿：买了 30 件，常穿只有 5 件",
                  "早上挑衣服 15 分钟，最后穿回旧卫衣",
                  "不是衣服少，是能互相搭的少",
                  "说不上哪不对：颜色超过三种、上下都宽松",
                  "照抄博主同款，穿上完全不是那个效果"],
        "cost": "每天早上 15 分钟，一年白扔 90 小时；衣柜里一半衣服一年没穿。",
        "methods": [("固定三个基础色", "燕麦、藏青、黑白当底，同色系深浅叠穿。一周五套随手抓都不打架，买衣服也不重复。"),
                    ("只放宽一处", "上半身宽松就配直筒裤和利落的鞋；上下都松，人会横向变宽，拍照尤其明显。"),
                    ("前一晚按周挂好", "周日花 20 分钟，把周一到周五配好挂成一排。早上不用想，3 分钟出门。"),
                    ("配饰放包里常驻", "细项链、耳钉、丝巾放通勤包，素色衣服加一件就有重点，不用天天换衣服。")],
        "case": ("她把 15 分钟缩到 3 分钟",
                 "读者小雅原来每天试三套，改成周日一次配好五套挂起来，一个月没再迟到，还省下两件乱买的钱。\n照抄：前一晚配好，早上只从五套里选。"),
        "checklist": ("通勤衣柜的 5 件底", ["白衬衫，版型微宽松", "直筒西裤，长度盖住鞋面", "薄针织，燕麦或灰",
                                            "乐福鞋，能走 8000 步", "托特包，装得下 13 寸电脑"]),
        "action": ("今晚 20 分钟就能开始", "打开衣柜，挑出最常穿的 5 件，按深浅排一次。\n明天出门只从这 5 件里选，不许临时改。"),
        "hooks": ["8 分钟出门也不重样", "少买 10 件，反而更好穿", "3 个颜色穿一周"],
    },
    {
        "keys": ["护肤", "化妆", "妆", "粉底", "痘", "精华", "面膜", "美妆", "防晒", "口红", "色号"],
        "audience": "化妆新手",
        "vis": "梳妆台前的手部特写，台面只留三件产品",
        "palette": ("#FBF7F4", "#2B2B2B", "#B76E79"),
        "pains": ["瓶瓶罐罐一堆，皮肤还是不稳",
                  "底妆到下午就暗沉、卡粉",
                  "跟着博主买，色号全不对",
                  "换季必起皮，涂什么都刺痛",
                  "面膜囤了一抽屉，想不起来用"],
        "cost": "早晚各五步，光涂完就要 20 分钟；钱花了不少，皮肤还在闹。",
        "methods": [("先减到三步", "洁面、保湿、防晒。两周不加新东西，先看皮肤自己能不能稳下来。"),
                    ("按肤质选质地", "油皮用乳液、干皮用霜。同一瓶面霜干皮够用，油皮会闷出闭口。"),
                    ("底妆薄涂两遍", "第一遍全脸薄薄一层，第二遍只补鼻翼和痘印，比一次涂厚更服帖。"),
                    ("色号在下颌线试", "挤三条在下颌线推开，和脖子最接近的那条才是你的色号。")],
        "case": ("她把 5 步减到 3 步",
                 "读者阿琳停掉精华和面膜，只留洁面、保湿、防晒，三周后闭口少了，一个月省下 400 多。\n照抄：先把最近三个月新加的步骤停掉。"),
        "checklist": ("新手先买这 5 样", ["温和洁面一支", "保湿乳或霜一瓶", "防晒 SPF50 一支",
                                          "遮瑕一支，只补局部", "卸妆产品一份"]),
        "action": ("今晚先停掉两样", "把早晚步骤写在纸上，划掉最近三个月新加的，只留三样，先用一周。"),
        "hooks": ["5 步减到 3 步，皮肤反而稳了", "底妆不暗沉的 3 个动作", "别再乱买色号了"],
    },
    {
        "keys": ["做饭", "菜", "食谱", "早餐", "晚餐", "烘焙", "吃", "下厨", "便当"],
        "audience": "下班回家自己做饭的人",
        "vis": "厨房台面俯拍，一口锅、一块砧板、备好的三格食材",
        "palette": ("#F7F3EA", "#3A2E24", "#D97706"),
        "pains": ["下班到家 8 点，做饭太累",
                  "照着菜谱做，味道总差一口",
                  "买了一堆菜，坏掉一半",
                  "只会那三道菜，吃到腻",
                  "收拾厨房比做饭还久"],
        "cost": "一顿饭来回一个半小时，最后点外卖；一个月外卖钱比买菜多花一倍。",
        "methods": [("一次备三天的料", "周末把菜洗切分装，肉腌好冷冻。工作日回家只需下锅，10 分钟一道。"),
                    ("先热锅再放油", "锅冒烟再下油、下菜，青菜不出水，肉也不粘锅。"),
                    ("调味分两次", "炒的时候放七成盐，起锅前尝一口再补，味道更准。"),
                    ("按套餐买菜", "定 3 个固定搭配（番茄鸡蛋、青椒肉丝、蒜蓉青菜），只买这几样的料。")],
        "case": ("她把做饭压到 25 分钟",
                 "读者小周周日备好三天的菜，工作日回家 25 分钟上桌，一个月外卖从 18 单降到 5 单。\n照抄：周日备菜，分三盒装。"),
        "checklist": ("厨房常备这 5 样", ["鸡蛋一板", "冷冻鸡胸或肉片", "两把绿叶菜", "葱姜蒜各一小份", "生抽、蚝油、盐"]),
        "action": ("今晚先备一顿", "把明天要做的菜洗好切好装盒，调料按份分小碟。明天下锅只要 10 分钟。"),
        "hooks": ["下班 25 分钟吃上热饭", "备一次，管三天", "新手也不会翻车的 3 道菜"],
    },
    {
        "keys": ["收纳", "家居", "整理", "租房", "改造", "清洁", "打扫", "断舍离", "柜子"],
        "audience": "小户型租房的人",
        "vis": "客厅一角的前后对比，同一个角度、同一盏灯",
        "palette": ("#F5F1E8", "#33302B", "#6B8E5A"),
        "pains": ["东西越收越多，柜子永远不够",
                  "收完三天就乱回去",
                  "小户型转身都难",
                  "买了一堆收纳盒，反而更乱",
                  "找不到东西，只能重新买一件"],
        "cost": "一年在「再买一个盒子」上花掉的钱，够换一个真正的衣柜。",
        "methods": [("先减后收", "每类东西只留固定数量（杯子 4 个、T 恤 7 件），多出来的装箱放阳台一个月。"),
                    ("按使用频率分层", "常用的放腰到眼的高度，一年用一次的放顶层，弯腰和踮脚的位置最不值钱。"),
                    ("一类一个盒子", "贴标签，用完必须回盒；盒子不透明就在外面写清单。"),
                    ("留 30% 空位", "柜子留三成空，塞满之后新东西只能堆在台面上。")],
        "case": ("她把 60 平收拾出 80 平的感觉",
                 "读者阿 May 先扔掉 3 袋不用的东西，再按频率重排，客厅腾出一整面墙。\n照抄：先扔，再买盒子。"),
        "checklist": ("先买这 5 样", ["同规格收纳盒 6 个", "抽屉分隔盒一套", "标签纸", "免钉挂钩 4 个", "可折叠收纳箱 2 个"]),
        "action": ("今晚只收一个抽屉", "挑最乱的那个抽屉，倒出来分三堆：留、送、扔。30 分钟能收完。"),
        "hooks": ["收纳前先扔，柜子立刻空一半", "60 平住出 80 平", "收完不再乱的 3 个规矩"],
    },
    {
        "keys": ["学习", "考研", "考公", "英语", "单词", "考试", "复习", "笔记", "背书", "备考", "刷题"],
        "audience": "要考试的人",
        "vis": "书桌俯拍，一套真题、一个错题本、一支三色笔",
        "palette": ("#F3F4F6", "#1F2937", "#2563EB"),
        "pains": ["书翻了三遍，还是记不住",
                  "计划排得满，三天就断",
                  "笔记抄得漂亮，考试用不上",
                  "一坐下就想刷手机",
                  "错题本记了，从来不回看"],
        "cost": "每天坐着 6 小时，真正学进去的可能不到 2 小时；断一次计划，常常断到底。",
        "methods": [("先测再学", "每章先做 5 道题，错的地方才是要学的地方，其余先跳过。"),
                    ("按 25 分钟切块", "一个番茄钟只做一件事，手机放另一个房间，响一次记一笔分心。"),
                    ("错题只记三行", "原题、错因、下次怎么避免。不抄整道题，抄了也不会看。"),
                    ("每周回看一次", "周日把本周错题重做一遍，做对的划掉，还错的留到下周。")],
        "case": ("他把 3 小时缩短到 90 分钟",
                 "读者小林改成先做题再补知识点，同样进度每天少花一半时间，模拟分从 62 到 78。\n照抄：先做一套真题的前 5 题。"),
        "checklist": ("备考只留这 5 样", ["一套真题", "一个错题本", "一支三色笔", "一个计时器", "一张周计划表"]),
        "action": ("今晚做 5 道题", "别从第一章开始看。先做一套真题的前 5 题，看自己卡在哪。"),
        "hooks": ["先做题，再读书，效率翻倍", "每天 90 分钟也能过", "错题本只写三行就够"],
    },
    {
        "keys": ["健身", "减脂", "增肌", "跑步", "瑜伽", "运动", "塑形", "体重", "撸铁", "锻炼"],
        "audience": "刚开始练的人",
        "vis": "健身房或家里地板，瑜伽垫上放哑铃和记录本",
        "palette": ("#EEF2F3", "#1B2A33", "#0F766E"),
        "pains": ["办了卡，去了三次",
                  "练了一个月，体重不掉",
                  "练完腰疼膝盖疼",
                  "不知道练什么，器械不敢碰",
                  "一练就饿，练完吃得更多"],
        "cost": "一年卡费加装备小一万，去的次数两只手数得过来。",
        "methods": [("先定一个动作", "每次只练一个主项（深蹲或推举），做 4 组，组间歇 90 秒，做完就走。"),
                    ("重量先轻后加", "从能标准做 12 次的重量起步，两周加一次，加不动就停。"),
                    ("每周量围度", "腰、臀、大腿每周量一次，比体重更能说明变化。"),
                    ("练前 5 分钟热身", "原地高抬腿加肩绕环，关节热了再上重量。")],
        "case": ("她 3 个月腰围少 6 厘米",
                 "读者小满每周三练，只做深蹲、推举、划船，饮食照常。体重只掉 2 斤，腰围少了 6 厘米。\n照抄：固定三个动作，先做四周。"),
        "checklist": ("新手够用的 5 样", ["一双平底训练鞋", "一根弹力带", "一副可调哑铃", "一张瑜伽垫", "一个训练记录本"]),
        "action": ("明天先练 20 分钟", "热身 5 分钟，深蹲 4 组 × 12 次，拉伸 5 分钟，结束。别加别的。"),
        "hooks": ["每周三练，3 个月换条裤子", "别再只做有氧了", "第一次进健身房练什么"],
    },
    {
        "keys": ["职场", "效率", "时间管理", "加班", "汇报", "简历", "面试", "副业", "工作", "沟通", "会议"],
        "audience": "天天加班的上班族",
        "vis": "工位俯拍，一台合上的电脑、一张写着三件事的便签",
        "palette": ("#F4F4F5", "#18181B", "#4F46E5"),
        "pains": ["一天忙到下班，正事没动",
                  "汇报讲了三分钟，领导还在问重点",
                  "待办列了一屏，一件没做完",
                  "会议一个接一个，方案只能晚上写",
                  "消息一响就看，一天被打断几十次"],
        "cost": "每天加班 2 小时，一年 500 小时，相当于多上三个月班。",
        "methods": [("每天只定三件事", "早上写下今天必须完成的三件，其余都是次要，做完再开消息。"),
                    ("先给结论", "汇报第一句说结论和需要的支持，后面再补两条依据。"),
                    ("上午留 90 分钟不被打断", "关消息、戴耳机，只做最难的那件，会议一律排到下午。"),
                    ("待办标时间", "每条后面写预计分钟数，超过 30 分钟的拆成两步。")],
        "case": ("他把加班从每天 2 小时降到 0",
                 "读者老陈把会议压到下午，上午只写方案，两周后不用带电脑回家。\n照抄：明天上午只做一件事。"),
        "checklist": ("效率工具只留 5 个", ["一个待办清单", "一个日历", "一个笔记软件", "一个计时器", "一个稍后读"]),
        "action": ("明早先写三件事", "到工位先花 5 分钟写下今天必须做完的三件，做完再开消息。"),
        "hooks": ["每天只做三件事，反而不加班", "汇报第一句就说结论", "上午 90 分钟，顶一天"],
    },
    {
        "keys": ["育儿", "宝宝", "辅食", "孩子", "幼儿园", "绘本", "早教", "带娃", "亲子", "娃"],
        "audience": "新手爸妈",
        "vis": "客厅地垫上，绘本、分格辅食盒和一条隔汗巾",
        "palette": ("#FFF7ED", "#3F3F46", "#EA580C"),
        "pains": ["孩子一不顺心就哭闹",
                  "绘本买了一柜子，孩子不翻",
                  "辅食做了一小时，吃两口",
                  "讲道理不听，吼完又后悔",
                  "一天到晚陪着，还是觉得不够"],
        "cost": "每天多花两小时哄，情绪耗光，晚上连话都不想说。",
        "methods": [("先接情绪再讲事", "蹲下来说「我知道你很生气」，等哭声小一点，再说规则。"),
                    ("每天固定 10 分钟专属时间", "手机放远，只陪玩，不纠正不教。孩子闹的次数会明显变少。"),
                    ("绘本按兴趣挑", "孩子喜欢车就买车，先让他坐得住，再慢慢换类型。"),
                    ("辅食一次只加一种", "新食材连吃三天看反应，记在本子上，过敏才追得到源头。")],
        "case": ("她家哭闹从一天 5 次降到 1 次",
                 "读者安安改成先共情再讲规则，两周后孩子能自己说「我生气了」。\n照抄：先接情绪，再讲事。"),
        "checklist": ("新手爸妈先备这 5 样", ["一只吸管杯", "两本厚纸板书", "一套分格辅食盒", "一个记录本", "一条隔汗巾"]),
        "action": ("今晚先做 10 分钟", "关掉手机，陪孩子玩他选的那个游戏，不纠正、不教。"),
        "hooks": ["先说「我知道」，孩子才听得进", "每天 10 分钟，少吼一半", "辅食别一次加三样"],
    },
    {
        "keys": ["拍照", "摄影", "构图", "手机拍", "修图", "旅拍", "相机", "出片", "九宫格", "照片"],
        "audience": "只会用手机拍的人",
        "vis": "窗边一张木桌，一杯咖啡、一本书，自然光斜进来",
        "palette": ("#F5F5F4", "#292524", "#0EA5E9"),
        "pains": ["同样的景，别人拍就是好看",
                  "人像拍出来显矮显胖",
                  "一到晚上就糊",
                  "拍了一百张，一张能用的都没有",
                  "滤镜越加越假，自己都不想看"],
        "cost": "一次旅行拍几百张，回来能发的不到 9 张，设备白背。",
        "methods": [("先找光再构图", "让被拍的人面朝窗户，侧光比顶光显脸小，也比打闪光灯自然。"),
                    ("蹲下拍，脚贴底边", "镜头放在胸口高度，脚留一点边，腿会显长，比例不会怪。"),
                    ("画面只留一个主体", "背景越干净，主体越突出；实在去不掉，就走近两步。"),
                    ("夜景靠稳不靠亮", "靠墙、手肘夹紧，或把手机放栏杆上，比开闪光灯成像好。")],
        "case": ("她用同一部手机拍出了样片感",
                 "读者小鹿只改了两件事：等下午四点的光、蹲下拍。朋友圈被问了三次用什么相机。\n照抄：找一个窗户，蹲下，拍三张。"),
        "checklist": ("不用买设备，先做这 5 件", ["擦干净镜头", "打开网格线", "关掉美颜", "找窗户光", "同一角度拍三张"]),
        "action": ("明天拍一组 9 张", "选一个窗户边，同一个东西拍 9 个角度，挑一张最好的。"),
        "hooks": ["同一部手机，拍出样片感", "人像显高的 3 个动作", "晚上拍照不糊的办法"],
    },
    {
        "keys": ["存钱", "理财", "记账", "预算", "省钱", "消费", "攒钱", "工资", "基金", "存款"],
        "audience": "月光的上班族",
        "vis": "桌面俯拍：一张储蓄卡、一个记账本、一杯白水",
        "palette": ("#F7F6F2", "#262626", "#15803D"),
        "pains": ["月底一算，钱不知道去哪了",
                  "想存钱，总有意外的花销",
                  "看了很多理财，还是不敢动",
                  "工资一到账就花掉一半",
                  "存了三个月，一次旅行清零"],
        "cost": "一年下来账上没变化，同龄人已经存出一笔应急金。",
        "methods": [("先记 7 天账", "只记不改，一周后看哪三类花得最多，再决定砍哪一类。"),
                    ("工资到账先转走 20%", "转到单独的卡，不当活期用，转完再安排开销。"),
                    ("按用途分三个账户", "固定支出、日常花销、应急金，互不挪用。"),
                    ("应急金先存 3 个月", "够三个月开销再谈投资，别拿应急的钱去冒险。")],
        "case": ("她一年存下 4 万",
                 "读者小雨每月到账先转 3000 到独立卡，一年没觉得紧，存下 3.6 万加年终奖。\n照抄：到账当天转 500。"),
        "checklist": ("开始存钱只要 5 步", ["开一张独立储蓄卡", "设自动转账", "记 7 天账", "定一个 3 个月目标", "每月复盘一次"]),
        "action": ("今天就转第一笔", "发工资当天转 500 到独立卡。哪怕只有 500，先把动作做出来。"),
        "hooks": ["工资到账先转走 20%", "一年存下 4 万，没觉得紧", "记账 7 天，找到漏钱的洞"],
    },
]

GENERIC = {
    "keys": [],
    "audience": "刚开始的人",
    "vis": "浅色桌面俯拍，只放一件和主题相关的物品和一支笔",
    "palette": ("#F4F4F4", "#222222", "#B45309"),
    "pains": ["试过几次，都没坚持下来",
              "看了很多教程，动手还是不会",
              "不知道从哪开始",
              "做了一半不知道对不对",
              "做完没人给反馈，越做越没底"],
    "cost": "三个月过去，收藏了几十个教程，一次完整的练习都没做完。",
    "methods": [("先做最小的一步", "{主题}拆到 10 分钟能做完的一件，先完整做一次。"),
                ("固定时间和位置", "每天同一时间、同一个地方做，减少「要不要做」的决定成本。"),
                ("只改一个变量", "一次只调一个做法，两周后再看效果，别同时改三样。"),
                ("记录并回看", "每次做完写一行：做了什么、卡在哪。两周翻一次，问题会自己浮出来。")],
    "case": ("有人用 3 周做到了",
             "读者按「最小一步」开始，每天 10 分钟，三周后能独立走完一遍完整流程。\n照抄：今天先做 10 分钟。"),
    "checklist": ("{主题}先备这 5 样", ["每天 10 分钟的空档", "一个固定的位置", "一份最简单的清单", "一个记录本", "一个两周后的检查日"]),
    "action": ("今天就做 10 分钟", "定好明天的时间，只做最小那一步，做完在本子上打勾。"),
    "hooks": ["别再从教程第一页开始", "每天 10 分钟，3 周见效", "新手最容易踩的 3 个坑"],
}


# ---------- 小工具 ----------

def clen(s):
    """按字数算：中文、字母、数字、标点各算一个，空格和换行不算"""
    return len(re.sub(r"\s+", "", s or ""))


def fit(s, limit):
    """超字数就从末尾整行、整句地删掉，不硬切半个句子"""
    s = (s or "").strip()
    if clen(s) <= limit:
        return s
    keep = []
    for line in s.split("\n"):
        cand = "\n".join(keep + [line])
        if clen(cand) > limit:
            break
        keep.append(line)
    if keep:
        return "\n".join(keep).rstrip()
    out = ""
    for seg in re.split(r"(?<=[。！？；])", s):
        if clen(out + seg) > limit:
            break
        out += seg
    return (out or s[:limit]).rstrip("，、；： ")


def fit_title(s):
    """标题超字数时先在逗号处断开，不硬切半个词"""
    s = (s or "").strip()
    if clen(s) <= TITLE_MAX:
        return s
    out, n = [], 0
    for ch in s:
        if not ch.isspace():
            n += 1
        if n > TITLE_MAX:
            break
        out.append(ch)
    t = "".join(out).rstrip()
    for sep in ("，", "、", "：", "；", " "):
        i = t.rfind(sep)
        if i >= 6:
            return t[:i].rstrip()
    return t


def short_topic(t):
    t = re.sub(r"\s+", "", t or "").strip()
    t = re.split(r"[：:，,。；;！!？?]", t)[0]
    t = re.sub(r"^(怎么|如何|怎样|请问|求问)", "", t)
    t = re.sub(r"(怎么做|怎么办|怎么选|怎么弄|咋做|咋办|是什么|好不好|难不难)$", "", t)
    if len(t) <= 8:
        return t
    t = t[:8]
    t = re.sub(r"(怎么|如何|怎样|为什么|才能|可以|有哪些|的)+$", "", t)
    return t.rstrip("的") or t[:4]


def pick_profile(topic):
    low = topic.lower()
    best, score = GENERIC, 0
    for prof in PROFILES:
        s = sum(len(k) for k in prof["keys"] if k.lower() in low)
        if s > score:
            best, score = prof, s
    return best


def layout(n):
    base = ["封面页", "痛点页", "方法页", "案例页", "清单页", "行动页", "尾页"]
    if n == 6:
        return ["封面页", "痛点页", "方法页", "清单页", "行动页", "尾页"]
    if n == 7:
        return base
    if n == 8:
        return ["封面页", "痛点页", "方法页", "方法页", "案例页", "清单页", "行动页", "尾页"]
    return ["封面页", "痛点页", "痛点页", "方法页", "方法页", "案例页", "清单页", "行动页", "尾页"]


def scan_bad(text):
    """命中的违禁词：[(类别, 词, 怎么改)]，同一个词只报一次"""
    hits, seen = [], set()
    for cat, pat, fix in BAD:
        for m in pat.finditer(text or ""):
            w = m.group(0)
            if (cat, w) in seen:
                continue
            seen.add((cat, w))
            hits.append((cat, w, fix))
    return hits


# ---------- 生成 ----------

def build(topic, audience=None, n=8, sells=None, cases=None):
    prof = pick_profile(topic)
    aud = (audience or prof["audience"]).strip() or prof["audience"]
    short = short_topic(topic)
    seed = sum(ord(c) for c in topic)

    def fill(s):
        return s.replace("{主题}", short)

    kinds = layout(n)
    methods = [(fill(t), fill(b), "招") for t, b in prof["methods"]]
    if sells:
        methods = [(title_of(x), fit(x, BODY_MAX), "要点") for x in sells[:4]] + methods
        methods = methods[:4]
    k = seed % len(methods)
    methods = methods[k:] + methods[:k]

    palette = prof["palette"]
    bg, fg, ac = palette
    hooks = prof["hooks"]
    hook = hooks[seed % len(hooks)]

    if seed % 2:
        cover_body = f"{aud}能直接照着做的一份拆解：{n} 页，从痛点讲到第一步。先存下来，别刷走。"
    else:
        cover_body = f"给{aud}的 {n} 页拆解：先认痛点，再学方法，最后照着清单做。看完明天就能用。"

    pains = [fill(x) for x in prof["pains"]]
    if cases:
        case_t, case_b = "真实案例，照着做有变化", fill(cases[0])
    else:
        case_t, case_b = fill(prof["case"][0]), fill(prof["case"][1])
    list_t = fill(prof["checklist"][0])
    items = [fill(x) for x in prof["checklist"][1]]
    act_t, act_b = fill(prof["action"][0]), fill(prof["action"][1])

    mi = pi = 0
    pages = []
    for i, kind in enumerate(kinds, 1):
        if kind == "封面页":
            title, body = f"{short}：{hook}", cover_body
            vis = f"{fill(prof['vis'])}；背景干净，主体占 2/3，另一侧留白放标题"
            pos = "标题放留白侧，最多两行，字号占画面宽度 70%；正文是标题的 1/3，紧贴标题下方"
            color = f"底 {bg}，主字 {fg}，强调 {ac}；整页只用这三个颜色"
        elif kind == "痛点页":
            pi += 1
            if pi == 1:
                title = "说的是不是你"
                body = f"① {pains[0]}\n② {pains[1]}\n③ {pains[2]}"
                vis = "三格拼图：塞满的衣柜 / 手机闹钟 / 镜子前的半身照，每格动作要具体"
                pos = "顶部一行大字「说的是不是你」，每格底部一行小字，字号统一"
            else:
                title = "拖下去，代价不小"
                body = f"④ {pains[3]}\n⑤ {pains[4]}\n{fill(prof['cost'])}"
                vis = "两格对比：左边拍「现在最烦的那一幕」，右边是日历上被划掉的一整周"
                pos = "上半部分放两格图，下半部分放这段字，字号比标题小一半，左对齐"
            color = f"底 {bg}，问题句 {fg}，数字和关键处用 {ac} 划一道"
        elif kind == "方法页":
            mi += 1
            mt, mb, label = methods[(mi - 1) % len(methods)]
            title = f"第 {mi} 招：{mt}" if label == "招" else f"要点 {mi}：{mt}"
            body = mb
            vis = (f"步骤图：三个编号圆点从左到右，中间用箭头连；配一张和「{mt}」相关的手部特写"
                   if label == "招" else
                   f"实拍特写：给「{mt}」一个近景，图上用小字标细节（尺寸、材质、用法），背景干净")
            pos = ("标题在最上，三个步骤横排，编号压在圆点里，说明文字在圆点下方"
                   if label == "招" else
                   "标题在最上，一张大图铺满中段，细节用引线标到具体位置，字压在留白处")
            color = f"底白 #FFFFFF，编号圆点 {ac}，说明文字 {fg}"
        elif kind == "案例页":
            title, body = case_t, case_b
            vis = "左右对比：左边「之前」的实拍或截图，右边「之后」，同一角度、同一光线"
            pos = "「之前」「之后」标在两张图上方，结论一行压在下方居中"
            color = f"之前用灰 #9CA3AF，之后用 {ac}，底 {bg}"
        elif kind == "清单页":
            title, body = list_t, "\n".join("· " + x for x in items)
            names = [re.split(r"[，,（(]", x)[0] for x in items]
            vis = f"平铺图：{'、'.join(names)} 等距摆开，浅色桌面，光从左上斜进来"
            pos = "标题在顶部，每件物品名压在物品正下方，字号是标题的一半"
            color = f"底 {bg}，物品名 {fg}，价格或备注用 {ac}"
        elif kind == "行动页":
            title, body = act_t, act_b
            vis = "手写便签特写，便签上写「今晚先做一步」，旁边放一支笔和一杯水"
            pos = "标题在便签上方，动作分三行手写列在便签上"
            color = f"便签 #FFF7E6，字 {fg}，打勾用 {ac}"
        else:
            title = "存下来，明天照着做"
            body = f"{short}这篇就到这里。你卡在哪一步？评论区说一句，下一篇按问得最多的写。"
            vis = "纯色底，中间一行字，右下角留账号名位置"
            pos = "一句话居中，字号比页面上其他字都大；账号名放右下角，字号小一半"
            color = f"底 {ac}，字白 #FFFFFF，账号名浅一档"
        pages.append({
            "no": i, "kind": kind,
            "title": fit_title(title), "body": fit(body, BODY_MAX),
            "vis": vis, "pos": pos, "color": color,
        })
    return pages, {"topic": topic, "audience": aud, "n": n, "profile": prof,
                   "sells": bool(sells), "cases": bool(cases)}


def title_of(s):
    """把一条卖点拆成标题 + 正文：取冒号/逗号前的一小段当标题"""
    s = re.sub(r"\s+", " ", s or "").strip()
    head = re.split(r"[：:，,。；;]", s)[0].strip()
    return (head or s)[:14] or "素材卖点"


# ---------- 自检 ----------

def audit(pages):
    """一份文案的问题：[(页码, 级别, 说明, 怎么改)]；页码 0 表示全局"""
    issues = []
    n = len(pages)
    if n < PAGES_MIN:
        issues.append((0, "提醒", f"只有 {n} 页，信息量偏少", "6–9 页最舒服：补一页方法或案例，别用一页讲完"))
    elif n > PAGES_MAX:
        issues.append((0, "提醒", f"{n} 页，超过 9 页", "后面的完读率会明显掉，建议压到 9 页以内，或拆成两篇"))

    seen_t, seen_b = {}, {}
    for p in pages:
        no, kind = p["no"], p["kind"]
        t, b = (p["title"] or "").strip(), (p["body"] or "").strip()
        tl, bl = clen(t), clen(b)

        if not t:
            issues.append((no, "✘", "这页没有标题", "每页第一行放大字标题，20 字以内，说清这页给什么"))
        elif tl > TITLE_MAX:
            issues.append((no, "✘", f"标题 {tl} 字，超了 {tl - TITLE_MAX} 字", "删虚词、把长词换短；超字数的标题在图上会挤成两行甚至被裁掉"))
        elif tl < 6:
            issues.append((no, "提醒", f"标题只有 {tl} 字", "可以再具体一点：写清是什么、给谁、有什么用"))

        if not b:
            issues.append((no, "✘", "这页没有正文", "写 2–3 句：一句结论、一句怎么做、一句为什么"))
        elif bl > BODY_MAX:
            issues.append((no, "✘", f"正文 {bl} 字，超了 {bl - BODY_MAX} 字", "轮播每页阅读时间只有两秒：删掉一半修饰，保留数字和动作"))

        for where, text in (("标题", t), ("正文", b)):
            by_cat = {}
            for cat, w, fix in scan_bad(text):
                by_cat.setdefault(cat, []).append(w)
            for cat, ws in by_cat.items():
                issues.append((no, "✘", f"{where}里有{cat}：" + "、".join(f"「{w}」" for w in ws[:5]),
                               next(f for c, _, f in BAD if c == cat)))

        if not (p.get("vis") or "").strip():
            issues.append((no, "提醒", "没写配图画面", "补一句：拍什么、主体在哪、背景什么颜色"))
        if not (p.get("pos") or "").strip():
            issues.append((no, "提醒", "没写文字位置", "写清字号和位置：标题占画面多少、放在哪一侧"))
        if not (p.get("color") or "").strip():
            issues.append((no, "提醒", "没写颜色", "给一组底色/主字色/强调色，整篇只用这一组"))
        by_cat = {}
        for cat, w, fix in scan_bad((p.get("vis") or "") + (p.get("pos") or "")):
            by_cat.setdefault(cat, []).append(w)
        for cat, ws in by_cat.items():
            issues.append((no, "提醒", f"配图提示里有{cat}：" + "、".join(f"「{w}」" for w in ws[:5])
                           + "（图上的字也算文案）", next(f for c, _, f in BAD if c == cat)))

        if t:
            if t in seen_t:
                issues.append((no, "✘", f"标题和第 {seen_t[t]} 页一模一样", "每页标题换一个角度：痛点、方法、清单各自说各的"))
            else:
                seen_t[t] = no
        if b and bl >= 10:
            if b in seen_b:
                issues.append((no, "✘", f"正文和第 {seen_b[b]} 页完全一样", "重复的一页删掉，换成案例或清单"))
            else:
                seen_b[b] = no

    # 跨页重复句
    sent = {}
    for p in pages:
        for s in re.split(r"[。！？；\n]+", p["body"] or ""):
            s = s.strip(" ·①②③④⑤⑥")
            if clen(s) < 10:
                continue
            sent.setdefault(s, []).append(p["no"])
    for s, nos in sent.items():
        if len(set(nos)) > 1:
            issues.append((nos[-1], "✘", f"「{s[:18]}…」在第 {'、'.join(str(x) for x in sorted(set(nos)))} 页重复出现",
                           "同一句话只留一处；轮播每页都要有新信息，重复句子会让人划走"))

    if pages and pages[0]["kind"] != "封面页":
        issues.append((1, "提醒", "第 1 页不是封面页", "小红书图文第一张就是封面，先放大标题和钩子"))
    if pages and pages[-1]["kind"] != "尾页":
        issues.append((n, "提醒", "最后一页不是尾页", "尾页留一句行动指引和提问，方便收尾"))
    tail = ((pages[-1]["body"] if pages else "") + " "
            + " ".join(p["body"] for p in pages if p["kind"] == "行动页"))
    if pages and not re.search(r"今晚|明天|今天|第一步|先做|照着|开始|现在", tail):
        issues.append((n, "提醒", "结尾没有具体行动", "给一个今晚或明天就能做的动作，带时间"
                                  "（比如「今晚 20 分钟，先挑 5 件」）"))
    seen = {}
    for p in pages:
        seen.setdefault(p["kind"], 0)
        seen[p["kind"]] += 1
    for kind in ("封面页", "痛点页", "方法页", "行动页"):
        if kind not in seen:
            issues.append((0, "提醒", f"没有{kind}", f"轮播至少要有一页{kind}，{PAGES_MIN} 页起"))
    return issues


# ---------- 写文件 ----------

HEADERS = ["页码", "页面类型", "标题", "标题字数", "正文", "正文字数",
           "配图·画面", "配图·文字位置", "配图·颜色", "自检"]


def write_xlsx(path, pages, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    issues = audit(pages)
    per_page = {}
    for no, lv, msg, fix in issues:
        per_page.setdefault(no, []).append((lv, msg))

    wb = Workbook()
    ws = wb.active
    ws.title = "轮播文案"
    ws["A1"] = f"小红薯轮播 · {meta['topic']}（{meta['n']} 页）　每页一行：标题 ≤{TITLE_MAX} 字、正文 ≤{BODY_MAX} 字"
    ws["A1"].font = Font(bold=True, size=12)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(HEADERS))

    thin = Side(style="thin", color="D4D4D8")
    for j, h in enumerate(HEADERS, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for i, p in enumerate(pages, 3):
        bad = [x for x in per_page.get(p["no"], []) if x[0] == "✘"]
        warn = [x for x in per_page.get(p["no"], []) if x[0] == "提醒"]
        if bad:
            mark = "✘ " + "；".join(m for _, m in bad[:2])
        elif warn:
            mark = "△ " + "；".join(m for _, m in warn[:2])
        else:
            mark = f"✔ 标题 {clen(p['title'])} 字 / 正文 {clen(p['body'])} 字"
        vals = [p["no"], p["kind"], p["title"], clen(p["title"]), p["body"], clen(p["body"]),
                p["vis"], p["pos"], p["color"], mark]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(wrap_text=True, vertical="top",
                                    horizontal="center" if j in (1, 2, 4, 6) else "left")
            c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            if j in (3, 5, 7):
                c.font = Font(bold=(j == 3))
        ws.row_dimensions[i].height = 78

    for j, w in enumerate([6, 10, 26, 8, 58, 8, 46, 34, 30, 24], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(path))


def write_txt(path, pages, meta):
    out = [f"小红薯轮播 · {meta['topic']}",
           f"受众：{meta['audience']}　共 {meta['n']} 页",
           ""]
    for p in pages:
        out += [f"【第 {p['no']} 页｜{p['kind']}】",
                f"标题：{p['title']}",
                f"正文：{p['body']}",
                f"配图：{p['vis']}",
                f"　　文字位置：{p['pos']}",
                f"　　颜色：{p['color']}",
                ""]
    out += ["—" * 24,
            "案例页里的小雅、小周是示例人物，发布前换成你自己的真实经历和数字。",
            "配图按每页「画面」出图 → hopkit-imagegen（收费）；封面单独优化 → hopkit-cover-maker（免费）；"
            "发布前查违规 → hopkit-publish-check（免费）。"]
    path.write_text("\n".join(out), encoding="utf-8")


def pair_paths(out_dir, stem):
    d = Path(out_dir).expanduser() if out_dir else Path.cwd()
    i = 1
    while True:
        suf = "" if i == 1 else f"_{i}"
        x, t = d / f"{stem}{suf}.xlsx", d / f"{stem}{suf}.txt"
        if not x.exists() and not t.exists():
            d.mkdir(parents=True, exist_ok=True)
            return x, t
        i += 1


# ---------- 命令 ----------

def load_materials(path):
    """读素材表：找含「卖点/方法/要点」的列当方法，含「案例/例子/场景」的列当案例"""
    from openpyxl import load_workbook
    f = hk.need_file(path, ".xlsx")
    wb = load_workbook(f, read_only=True, data_only=True)
    ws = wb.active
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    if not rows:
        raise hk.UserError("素材表是空的")
    head_i, cols = -1, {}
    for i, row in enumerate(rows[:6]):
        cells = [str(c).strip() if c is not None else "" for c in row]
        sell = [j for j, c in enumerate(cells) if re.search(r"卖点|方法|要点|步骤|优势", c)]
        case = [j for j, c in enumerate(cells) if re.search(r"案例|例子|故事|场景", c)]
        if sell or case:
            head_i, cols = i, {"sell": sell[:1], "case": case[:1]}
            break
    if head_i < 0:
        raise hk.UserError("素材表里没找到「卖点」「案例」这类表头；第一行写：卖点 | 案例")
    sells, cases = [], []
    for row in rows[head_i + 1:]:
        for key, bucket in (("sell", sells), ("case", cases)):
            idx = cols[key]
            if idx:
                v = row[idx[0]] if idx[0] < len(row) else None
                v = str(v).strip() if v is not None else ""
                if v and v not in bucket:
                    bucket.append(v)
    return sells[:4], cases[:2]


def cmd_plan(a):
    topic = (a.topic or "").strip()
    if not topic:
        raise hk.UserError("请用 --topic 写清主题，比如 --topic 通勤穿搭")
    if not PAGES_MIN <= a.pages <= PAGES_MAX:
        raise hk.UserError(f"--pages 只能是 {PAGES_MIN}–{PAGES_MAX}：{a.pages} 页拆不出完整结构"
                           f"（封面、痛点、方法、案例、清单、行动、尾页）")
    sells, cases = ([], [])
    if a.materials:
        sells, cases = load_materials(a.materials)
    pages, meta = build(topic, a.audience, a.pages, sells, cases)
    x, t = pair_paths(a.out_dir, "轮播文案")
    write_xlsx(x, pages, meta)
    write_txt(t, pages, meta)

    issues = audit(pages)
    print(f"主题：{topic}　受众：{meta['audience']}　页数：{meta['n']}（{PAGES_MIN}–{PAGES_MAX}）")
    if a.materials:
        print(f"素材表：用了 {len(sells)} 条卖点、{len(cases)} 条案例")
    print(f"已存：{x}")
    print(f"已存：{t}")
    print()
    for p in pages:
        mark = "" if clen(p["title"]) <= TITLE_MAX and clen(p["body"]) <= BODY_MAX else "  ←超字数"
        print(f"第 {p['no']} 页 {p['kind']}｜{p['title']}　（标题 {clen(p['title'])} 字 / 正文 {clen(p['body'])} 字）{mark}")
    bad = [i for i in issues if i[1] == "✘"]
    print()
    if bad:
        print(f"自检：{len(bad)} 条要改")
        for no, lv, msg, fix in bad[:8]:
            print(f"  ✘ 第 {no} 页：{msg}　→ {fix[:40]}")
    else:
        print(f"自检：✔ 字数、极限词、导流、诱导互动都没查出问题（提醒 {len(issues)} 条）")
    print()
    print("接下来：")
    print("  · 按每页「配图·画面」出图 → hopkit-imagegen（收费，先报价）")
    print("  · 封面单独优化 → hopkit-cover-maker（免费）")
    print("  · 发布前查违规 → hopkit-publish-check（免费）")
    if a.materials:
        print("提醒：案例页用的是素材表里的案例，数字和说法发之前再核一遍。")
    elif any(p["kind"] == "案例页" for p in pages):
        print("提醒：案例页的小雅、小周是示例人物，换成你自己的真实经历再发。")
    return 0


def read_rows(f):
    """读轮播文案 xlsx：按表头认列，返回 (表头位置, 每页 dict)"""
    from openpyxl import load_workbook
    wb = load_workbook(f, read_only=True, data_only=True)
    ws = next((s for s in wb.worksheets if re.search(r"轮播|文案", s.title)), wb.active)
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    if not rows:
        raise hk.UserError(f"{f.name} 里没有内容")

    alias = {
        "no": ("页码", "页", "序号", "页序"),
        "kind": ("页面类型", "类型", "页面", "页型"),
        "title": ("标题", "页标题"),
        "tn": ("标题字数",),
        "body": ("正文", "文案", "内容"),
        "bn": ("正文字数",),
        "vis": ("配图·画面", "画面", "配图画面", "配图"),
        "pos": ("文字位置",),
        "col": ("颜色", "配色"),
    }
    head_i, cols, best = -1, {}, 0
    for i, row in enumerate(rows[:6]):
        cells = [re.sub(r"\s+", "", str(c)) if c is not None else "" for c in row]
        got = {}
        for key, names in alias.items():
            j = next((k for k, c in enumerate(cells) if c in names), None)     # 先认完全一样的
            if j is None:
                j = next((k for k, c in enumerate(cells) if any(n in c for n in names)), None)
            if j is not None:
                got[key] = j
        if len(got) > best:
            head_i, cols, best = i, got, len(got)
    if head_i < 0 or "title" not in cols or "body" not in cols:
        raise hk.UserError("没认出标题和正文列：表头请写「页码、页面类型、标题、正文、配图·画面」")

    pages = []
    for row in rows[head_i + 1:]:
        if not row or all(c is None or str(c).strip() == "" for c in row):
            continue
        def get(key):
            j = cols.get(key)
            if j is None or j >= len(row) or row[j] is None:
                return ""
            return str(row[j]).strip()
        no = get("no")
        p = {
            "no": int(no) if no.isdigit() else len(pages) + 1,
            "kind": get("kind") or "—",
            "title": get("title"),
            "body": get("body"),
            "vis": get("vis"),
            "pos": get("pos"),
            "color": get("col"),
            "tn": get("tn"),
            "bn": get("bn"),
        }
        pages.append(p)
    if not pages:
        raise hk.UserError(f"{f.name} 里没读到页：表头下面要有数据行")
    return ws.title, pages


def cmd_check(a):
    f = hk.need_file(a.file, ".xlsx")
    sheet, pages = read_rows(f)
    issues = audit(pages)

    print(f"检查：{f.name}（sheet：{sheet}，{len(pages)} 页）")
    tl = [clen(p["title"]) for p in pages]
    bl = [clen(p["body"]) for p in pages]
    print(f"页数：{len(pages)} 页" + ("（6–9 页之间，合适）" if PAGES_MIN <= len(pages) <= PAGES_MAX
                                     else f"（建议 {PAGES_MIN}–{PAGES_MAX} 页）"))
    print(f"标题：平均 {sum(tl) / len(tl):.1f} 字，最长 {max(tl)} 字")
    print(f"正文：平均 {sum(bl) / len(bl):.1f} 字，最长 {max(bl)} 字")
    print()

    # 表里自己填的字数对不上
    for p in pages:
        for key, real, name in (("tn", clen(p["title"]), "标题"), ("bn", clen(p["body"]), "正文")):
            if p.get(key) and p[key] != str(real):
                issues.append((p["no"], "提醒", f"表里{name}字数写的是 {p[key]}，实际 {real} 字",
                               "字数以这一列重算的为准；改完正文记得重新跑 check"))

    order = {"✘": 0, "提醒": 1}
    issues.sort(key=lambda x: (x[0], order.get(x[1], 2)))
    if not issues:
        print("✔ 没查出问题：页数、字数、违禁词、重复句都过了。")
    else:
        for no, lv, msg, fix in issues:
            head = f"第 {no} 页" if no else "整篇"
            print(f"{lv} {head}：{msg}")
            print(f"    怎么改：{fix}")
    n_bad = sum(1 for x in issues if x[1] == "✘")
    n_warn = len(issues) - n_bad
    print()
    if issues:
        print(f"共 {len(issues)} 条：✘ {n_bad} 条必须先改，提醒 {n_warn} 条。"
              + ("改完再跑一次 check。" if n_bad else "没有必须改的，提醒挑着改。"))
    else:
        print("可以发了。配图出图后，发布前再用 hopkit-publish-check 查一遍隐私和 AI 声明。")
    if a.strict and n_bad:
        return 1
    return 0


SAMPLE_BAD_PAGES = {
    2: ("通勤穿搭最该先买的是什么",
        "衣柜塞满还是没得穿：买了 30 件，常穿只有 5 件。加我微信发你一份完整清单，"
        "还有全网最低价的购买链接，百分百能搭出效果，第一眼就看得出差别。这段话是故意写长的，"
        "用来测试正文超过一百二十字会不会被查出来，正常写到这里早就应该换页了，不要照着抄，"
        "一页只讲一件事就够了。"),
    5: ("小红书爆款通勤穿搭清单全网最低价百分百显瘦",
        "这 5 件是最好用的，照着买不会错。同一个角度看，前后差别很明显。这段话同样是故意写长的，"
        "用来验证超过一百二十字会不会被提示，实际发布时一页讲一件事就够了，不要堆这么多信息，"
        "读者两秒就要看懂重点在哪。再多写一句，凑到超过一百二十字，好让检查提醒我删掉一些。"),
}


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "轮播示例.xlsx")
    pages, meta = build("通勤穿搭", "上班族", 8)
    # 故意留 3 个问题：标题超字数、极限词、站外导流，外加两页正文超字数
    for no, (title, body) in SAMPLE_BAD_PAGES.items():
        for p in pages:
            if p["no"] == no:
                p["title"], p["body"] = title, body
    write_xlsx(out, pages, meta)
    issues = audit(pages)
    bad = [i for i in issues if i[1] == "✘"]
    print(f"已存：{out}")
    print("这份示例故意留了几个问题，用来看 check 能不能找出来：")
    print("  · 第 2 页标题「最该先买」是极限词，正文里有微信和全网最低价")
    print("  · 第 5 页标题 21 字，超过 20 字")
    print("  · 第 2、5 页正文都超 120 字")
    print(f"（现在自检有 {len(bad)} 条 ✘）")
    print()
    print(f"接着跑：check {out.name}　看逐条怎么改")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读素材表、能写轮播文案 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        rs = hk.routes()
        have = [r["skill"] for r in rs if hk.installed(r["skill"])]
        print(f"关联技能 {len({r['skill'] for r in rs})} 个，同目录已装 {len(set(have))} 个"
              + ("：" + "、".join(dict.fromkeys(have)) if have else ""))
    except (OSError, ValueError) as e:
        ok = False
        print(f"routes.json 读不了：{e}")
    print("这个技能在本机运行：不联网、不调模型、不上传文案。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="lb.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("plan", help="按主题拆 6–9 页，出轮播文案 Excel 和可粘贴文本")
    c.add_argument("--topic", required=True, help="主题，比如 通勤穿搭")
    c.add_argument("--pages", type=int, default=8, help=f"页数 {PAGES_MIN}–{PAGES_MAX}，默认 8")
    c.add_argument("--audience", help="给谁看，比如 上班族、宝妈；不写就按主题自动定")
    c.add_argument("--out-dir", help="输出目录，默认当前目录")
    c.add_argument("--materials", help="素材表 xlsx（表头含「卖点」和「案例」）")

    c = s.add_parser("check", help="查页数、每页字数、违禁词、重复句")
    c.add_argument("file")
    c.add_argument("--strict", action="store_true", help="有 ✘ 就返回退出码 1")

    c = s.add_parser("sample", help="出一份带问题的示例轮播")
    c.add_argument("--out")
    return hk.run(p, {"plan": cmd_plan, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
