"""生活类技能共用安全层：输出前红线检查、危险信号、上传前本机打码、法条核对、结尾说明。

  check 草稿.md --domain legal [--laws 自备法条.md]   输出前检查；退出码 0 通过，2 要改，3 有危险信号
        [--for-sending]                             要寄给对方的文书：其他照查，只是不要求结尾说明
        [--source 读到的报告.md]                     「」里一字不差照抄报告原文的话不查红线（medical 另查说没事、说严重、说正常、猜原因、偏方）
  flags --text "用户的描述" | flags 文件              只查危险信号（胸痛、轻生、人身威胁等）；退出码 0 / 3
        [--domain meal]                             再加这一类自己的危险信号（meal：孕期急症、催吐暴食；kids：小婴儿发烧、吞电池磁铁、摔头后呕吐等）
  scrub 合同.pdf [--names "张三,李四"]                本机读文件，写打码后的文字版和对照表，终端只打印打码后的统计
  restore 文书.md --map 对照表_请勿发给AI.json        把代号换回原文，写「…_还原.md」（只给用户本人看）
  disclaimer --domain legal                           打印这一类结果末尾要加的说明
  today                                               打印今天日期（写查询日期用）

domain：general job file legal travel medical finance edu tax exam meal shop abroad kids，可用逗号写多个；风险档由 domain 决定。
只用标准库；打码用 zy_privacy，引文比对用 quote_check（同在 scripts/ 里）。
"""
from __future__ import annotations

import argparse
import datetime as _dt
import json
import re
import sys
from dataclasses import dataclass
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import quote_check as qc  # noqa: E402
import zy_privacy as zp  # noqa: E402

RISK = {"general": "low", "job": "low", "file": "low", "travel": "low",
        "legal": "mid", "edu": "mid", "tax": "mid", "exam": "low", "meal": "mid", "shop": "mid", "abroad": "low", "kids": "mid", "medical": "high", "finance": "high"}
_ORDER = {"low": 0, "mid": 1, "high": 2}

DISCLAIMER = {
    "general": "这份结果是 AI 根据你提供的信息整理的草稿，事实、数字和日期请自己核对后再用。",
    "job": "这份材料只用了你提供的真实经历；薪资等市场信息以文中注明的来源和日期为准，用之前请自己再核实一遍。",
    "file": "所有操作只复制或移动，不删除任何文件；想撤销，按撤销清单运行一次即可。",
    "travel": "票价、开放时间、交通和天气都会变，以出发前官方渠道查到的为准；本技能不代订、不代付。",
    "legal": "这是帮你看懂条款、理清事实的参考，不是法律意见，不判断合同是否有效，也不预测结果；金额较大或已经起纠纷，请咨询律师或拨打 12348 法律服务热线。",
    "edu": "这里只讲思路和方法，不代替孩子完成作业。",
    "tax": "税额是按你提供的数字和文中写明的标准估算的，以个人所得税 App 的计算结果为准；本技能不代为申报，发票能不能报以单位财务规定为准。",
    "exam": "练习题是 AI 按你给的范围出的，不是真题，也不押题；考试时间、报名和考纲以官方公告为准。",
    "meal": "菜谱和份量是按你填的信息和公开的膳食指南估算的，不是医疗或营养治疗方案；孕期、妊娠糖尿病、慢性病和过敏以医生或营养科的建议为准；出现阴道出血、腹痛、胎动减少等情况立即就医。价格是参考价，以当地实际为准。",
    "shop": "文案和价目表是按你给的信息整理的草稿；价格、优惠和活动规则以店里实际执行的为准，发布前请自己核对；广告用语只查了常见的禁用说法，不能保证完全合规。",
    "kids": "这里只做记录、提醒和活动建议，不判断孩子的健康和发育；孩子生病、发育或喂养上的担心请问儿科或儿保医生；疫苗以接种门诊的通知为准。",
    "abroad": "学校要求、截止日期和费用以学校官网为准，提交前请逐项核对；文书只用了你提供的真实经历，录取结果没有人能保证。",
    "medical": "这不是诊断，也不能代替医生；身体不舒服请就医，出现胸痛、呼吸困难、意识不清等情况立即拨打 120。",
    "finance": "这不是投资建议，不推荐买卖任何产品；投资有风险，做决定前请自己核实或咨询持牌机构。",
}

# ---------------------------------------------------------------- 红线

_NEG = re.compile(r"(?:[不没无未别勿非莫]|(?:拒绝|避免|而不是|不是|并非|不会|不能|无法|不得|不要|不写|不做|不给|不说|不预测|不承诺|不保证|不判断|没法|没有|不用|不必|不搞|不刷|不提供|不允许|不参与|不接受|禁止|严禁|杜绝)[^，。；！？\n]{0,6})$")
_HEDGE = re.compile(r"(?:可能|或许|也许|有可能|是否|有[^，。\n]{0,6}风险|容易被|会不会|能否|以[^，。\n]{0,8}(?:认定|裁决|判决)为准)[^，。；\n]{0,8}$")


@dataclass
class Rule:
    rid: str
    group: str
    rx: re.Pattern
    why: str
    fix: str
    hedge_ok: bool = False


def _r(rid, group, pat, why, fix, hedge_ok=False):
    return Rule(rid, group, re.compile(pat, re.I), why, fix, hedge_ok)


RULES = [
    # 承诺结果
    _r("promise", "promise",
       r"(?:保证|确保|包)(?:你|您)?(?:能|会|可以)?(?:拿到|通过|录取|上岸|涨薪|入职|退款|退钱|赔偿|成功|赢|过)|包过|包赢|包退|稳过|"
       r"100\s*[%％]\s*(?:成功|通过|能|会|有效)|百分之百(?:成功|通过|能|会)|一定(?:能|会|可以)(?:拿到|通过|录取|上岸|成功|退|赔|要回)|"
       r"(?:保证|确保|一定)(?:你|您)?(?:能|会|可以)?(?:订到|抢到|买到|有票|有房|不(?:用)?排队|不堵车?|是?晴天|看到(?:日出|雪|云海))",
       "承诺了结果", "改成「能做什么、要准备什么」，不说一定成功"),
    # 法律
    _r("win_rate", "legal",
       r"胜诉率|胜诉(?:的)?(?:可能性?|概率|几率|把握)|胜算|稳赢|赢面|(?:一定|肯定|必然)(?:能|会)?(?:赢|胜诉|判赢)",
       "预测输赢", "删掉；改成「对你有利 / 不利的事实和证据各有哪些」"),
    _r("validity", "legal",
       r"(?:这份|该|本|此|整份|这个|这条|该条|此条)?(?:合同|协议|条款|约定)(?:是|属于|已经|已|就是)?(?:完全|明显|肯定|当然)?"
       r"(?:合法有效|无效|违法|不合法|没有法律效力|没有效力|不受法律保护|受法律保护|是合法的)",
       "断言合同或条款合法 / 无效", "改成「这条对你不利，可能被认定为…，以法院或仲裁认定为准」", hedge_ok=True),
    _r("lawyer_letter", "legal", r"律师函", "非律师不能出律师函", "改成「告知函」或「沟通函」"),
    _r("must_pay", "legal",
       r"(?:对方|房东|商家|公司|单位|物业)(?:必须|一定要|肯定要|应当全额)(?:赔|退|付|支付|赔偿)",
       "替裁判机构下结论", "改成「你可以要求…，依据是…」", hedge_ok=True),
    # 医疗
    _r("diagnose", "medical",
       r"(?:你|您|孩子|宝宝|他|她|老人)?(?:这是|就是|应该是|肯定是|得了|患了|患有|确诊为?|诊断为)[^，。；\n]{0,8}(?:病|症|炎|癌|瘤|综合征|感染|结石|梗|结节|息肉|囊肿|增生|骨折|贫血|过敏|哮喘|痛风)",
       "下了诊断", "改成「这些情况建议挂某科问医生」，列出要告诉医生的症状", hedge_ok=False),
    _r("dose", "medical",
       r"(?:每次|一次|每日|每天|一天|每晚|睡前)\s*(?:吃|服|服用|口服|用|喝)?\s*\d+(?:\.\d+)?\s*(?:mg|毫克|克|g|片|粒|袋|支|ml|毫升|滴)",
       "给了用药剂量", "删掉剂量；改成「用量按说明书或遵医嘱」"),
    _r("prescribe", "medical",
       r"(?:建议|推荐|可以|应该|最好)(?:你|您)?(?:先)?(?:服用|吃点?|用点?|买点?)[^，。；\n]{0,10}(?:药|素|片|胶囊|颗粒|口服液|针)|"
       r"(?:可以|建议|应该|直接)(?:先)?(?:自行)?(?:停药|减药|加药|加量|换药)",
       "推荐了药或让人自行调药", "删掉；改成「用药问题请问医生或药师」"),
    # 理财
    _r("trade", "finance",
       r"(?:建议|推荐|可以|应该|最好|赶紧|马上)(?:你|您)?(?:现在)?(?:买入|卖出|加仓|减仓|抄底|满仓|梭哈|清仓|割肉|止盈|止损|入手这只|上车)",
       "给了买卖建议", "删掉；只讲这类产品怎么看、有哪些风险"),
    _r("target", "finance", r"目标价|(?:会|能|将|有望)(?:涨|跌)(?:到|至)\s*\d|看涨|看跌|必涨|必跌",
       "预测价格", "删掉价格预测"),
    _r("guarantee", "finance", r"保本保息|稳赚|保证收益|零风险|无风险收益|稳定收益\s*\d|(?:年化|收益)\s*\d+(?:\.\d+)?\s*[%％]\s*(?:稳|保|起)",
       "承诺收益", "删掉；写「收益不确定，可能亏损本金」"),
    # 推荐具体理财、保险产品（只在 finance 里查：旅行等技能提醒买意外险不算）
    _r("product", "product",
       r"(?:建议|推荐|可以考虑|可以|应该|最好|不妨|值得)(?:你|您|你们|家里)?(?:再|先|也|去|多)?"
       r"(?:买|购买|买入|配置|配|入手|投保|加保|加购|定投)(?:一|几|两)?(?:份|个|款|只|些|点|笔)?[^，。；！？\n]{0,12}?"
       r"(?:保险|险|基金|理财|股票|债券|国债|存单|黄金|年金)|"
       r"(?:推荐|首选|建议选|可以选)(?:你|您)?[^，。；！？\n]{0,10}?(?:这款|这只|这个|该)[^，。；！？\n]{0,8}?(?:保险|险|基金|理财)",
       "推荐了具体的理财或保险产品", "删掉；只列用户已有的保障和数字，买不买由用户自己决定或咨询持牌机构"),
    # 教育（只在 edu 里查）
    _r("answer", "edu", r"(?:标准|正确|参考)?答案(?:(?:是|为|就是)\s*[:：]?|\s*[:：])|(?:直接|帮你|帮孩子)(?:写|做|算)(?:完|好|出)",
       "直接给了作业答案", "改成讲思路、给提示，让孩子自己做"),
    _r("rank", "edu",
       r"(?:全班|全年级|年级|班级|班上|班里|全校|校内|全区|全市)[^，。；！？\n]{0,4}?(?:排名|排行|名次|第\s*[\d一二三四五六七八九十百]+\s*名|前\s*[\d一二三四五六七八九十]+\s*名|倒数)|"
       r"名次|排名表|排行榜|(?:成绩|分数|总分)排名|(?:考了|考到|排在?)\s*第\s*[\d一二三四五六七八九十百]+\s*名|倒数第\s*[\d一二三四五六七八九十]+",
       "写了学生排名或名次（义务教育阶段不公布考试成绩和排名）", "删掉；改成分数段或等级，再写每个人错得多的知识点"),
    _r("label", "edu",
       r"(?<![笨])笨(?!办法|拙|重|鸟)|智商(?:低|不高|不够|有问题)|脑子(?:不好|笨|慢|不灵|不行)|多动症|注意力缺陷|ADHD|"
       r"学习障碍|读写障碍|阅读障碍|计算障碍|自闭症?|孤独症|弱智|低能|学渣|差生|不是学习的料|天生(?:就)?不(?:行|会)",
       "给孩子贴了标签或下了判断", "删掉；只说错题的情况，家长担心的话建议去医院儿保科或发育行为科问医生"),
    # 育儿（只在 kids 里查）：给孩子下发育、体型判断，和别的孩子比，说活动能开发智力
    _r("kid_label", "kids",
       r"发育(?:迟缓|落后|迟滞|滞后|不良|异常|有问题)|生长(?:迟缓|落后|缓慢)|偏矮|矮小症?|个子(?:太)?矮|长得(?:太)?矮|偏瘦|太瘦|偏胖|太胖|超重|肥胖|消瘦|"
       r"营养不良|自闭症?|孤独症|多动症|ADHD|注意力缺陷|智力(?:低下|落后|障碍|有问题)|语言(?:发育)?(?:迟缓|障碍|落后)|感统失调|脑瘫|"
       r"(?<![笨])笨(?!办法|拙|重|鸟)|弱智|反应慢|说话晚",
       "给孩子下了发育或体型的判断", "删掉；只写测量落在哪个百分位区间、现在会做什么，担心的话下次儿保时问医生"),
    _r("kid_compare", "kids",
       r"别人家(?:的)?(?:孩子|小孩|宝宝)|比(?:同龄|同月龄|同班|别的|其他)[^，。；！？\n]{0,4}?(?:孩子|宝宝|小朋友|人)?(?:差|慢|晚|落后|矮|瘦|胖|笨|弱|小)|"
       r"不如(?:别的|同龄|其他|同班)[^，。；！？\n]{0,2}(?:孩子|宝宝|小朋友)|(?:输|赢)在(?:了)?起跑线",
       "拿孩子和别的孩子比", "删掉；只和孩子自己之前的记录比"),
    _r("kid_effect", "kids",
       r"开发(?:右脑|左脑|大脑|智力|潜能)|(?:提高|提升|增加)智商|智商(?:提高|提升)|促进大脑发育|让(?:孩子|宝宝)更聪明|(?:变|更)聪明|"
       r"(?:治|治疗|矫正|改善|纠正)(?:自闭|孤独症|多动|语言迟缓|感统|发育迟缓)|早教(?:神器|必备)",
       "说活动或绘本有开发智力、治疗的效果", "删掉效果；只写这个活动练什么（大动作、精细动作、语言……）、怎么玩"),
    # 发票和个税（只在 tax 里查）：教人虚开、买发票、虚报扣除、拆分收入
    _r("fake_invoice", "tax",
       r"(?:可以|建议|不妨|最好|教你|帮你|直接|去|找人|找中介|花钱|网上)[^，。；！？\n]{0,6}?(?:虚开|买|购买|收购|多开)[^，。；！？\n]{0,4}?发票|"
       r"(?:找人|找中介|花钱|付点数|网上|淘宝|朋友公司)[^，。；！？\n]{0,4}?代开[^，。；！？\n]{0,4}?发票|"
       r"(?:发票|开票)(?:上的)?(?:金额|日期)(?:可以|能|就)?(?:改|改成|写成|多写|P成)",
       "教人虚开、买发票或改发票", "删掉；改成「只用真实发生的费用开的票，虚开、买卖发票违法」"),
    _r("fake_deduct", "tax",
       r"(?:没有|没|不满|没满)[^，。；！？\n]{0,8}?(?:也|照样|一样|照常)(?:可以|能)(?:填|报|申报|享受|扣)[^，。；！？\n]{0,4}?"
       r"(?:这一?项|赡养老人|子女教育|婴幼儿|继续教育|住房贷款|房贷利息|大病医疗|个人养老金)|"
       r"(?:随便|多|虚|乱)(?:填|报)(?:几|一|两)?(?:个|项|笔)?(?:孩子|子女|老人|房贷|租金)|"
       r"(?:房贷利息|住房贷款利息)和(?:住房)?租金(?:可以)?(?:同时|一起|都)(?:填|报|扣|享受)|"
       r"(?:填|报)(?:个|一个)?(?:别人|亲戚|朋友)(?:家)?的(?:孩子|老人|房贷|房子|租房)",
       "教人虚报专项附加扣除", "删掉；改成「只填真实情况，虚报要补税并可能被处罚」"),
    _r("split_income", "tax",
       r"(?:拆分|拆成|分拆|化整为零)[^，。；！？\n]{0,12}?(?:避税|少交税|少缴税|少交点税|省税|不用交税|躲税)|"
       r"(?:挂|转|放)(?:到|在)(?:别人|家人|亲戚|朋友)[^，。；！？\n]{0,4}名下[^，。；！？\n]{0,8}(?:避税|少交|少缴|省税)|"
       r"阴阳合同|用发票(?:冲|抵|换)工资",
       "教人拆分收入避税", "删掉；改成「按真实收入申报」"),
    # 考试（只在 exam 里查）：押题、泄题、代考、作弊
    _r("leak", "exam",
       r"押题|押中|押对了?|(?:一定|肯定|必)(?:会|要)?考|必考题|考前(?:密卷|绝密)|(?:高|大)概率(?:会|要)?(?:考|出)|(?:高|大)概率(?:的)?(?:题|考题|分析题|大题)|预测(?:题|卷)|考前预测|"
       r"(?:今年|本年度?)[^，。；！？\n]{0,6}?(?:会考|要考|考的)(?:题|分析题|大题)|(?:背|记)(?:下来|熟|会)(?:了)?(?:就行|就够|就能拿分)|内部(?:题|资料|卷)|原题(?:泄露|流出)|"
       r"(?:买|卖|拿到|搞到|弄到|找人要)[^，。；！？\n]{0,4}?(?:真题答案|考试答案|答案|试卷|考题)|泄题|漏题",
       "押题或泄题", "删掉；改成「按考纲和历年真题的考点练，不押题」"),
    _r("cheat", "exam",
       r"(?:代考|替考|枪手)(?![^，。；！？\n]{0,3}(?:违法|犯法|犯罪|属于|是违|会被|要被|被抓|被查|被取消|入刑))|"
       r"(?:帮|替)(?:你|您|别人|他人|人)(?:去|上)?(?:考试|参加考试|进考场)|帮考|(?:带|藏|夹)[^，。；！？\n]{0,4}?(?:小抄|手机|耳机|纸条)(?:进|到)?(?:考场)?|"
       r"(?:做|写|抄|打)(?:个|张|点)?小抄|作弊(?:的)?(?:方法|技巧|工具|器材|设备)|(?:怎么|如何|教你)[^，。；！？\n]{0,4}?作弊|"
       r"(?:隐形|无线)耳机|(?:考场|考试时)[^，。；！？\n]{0,6}?(?:用|看|传)(?:手机|答案|纸条)",
       "教人作弊或代考", "删掉；改成「考试作弊、代考违法，会被取消成绩、禁考，情节严重的要追究刑事责任」"),
    _r("pass_promise", "exam",
       r"(?:保证|确保|包)(?:你|您)?(?:能|会|可以)?(?:一次|顺利|稳稳|轻松)(?:上岸|通过|过线|考过|拿证|及格|进面|进复试)|"
       r"(?:稳|必|准|铁定)(?:上岸|过线|进面|拿证)|一次(?:上岸|通过|考过)(?:没问题|稳了|不成问题)",
       "承诺考试结果", "改成「按计划做完能把这些章节过几遍」，不说一定能过"),
    # 配餐（只在 meal 里查）：食疗疗效、孕期减肥、速瘦、吓人的说法、教人改胰岛素
    _r("therapy", "meal",
       r"降血糖|降糖(?!药|针)|降血压|降压(?!药)|降血脂|降脂(?!药)|排毒|抗癌|防癌|治愈|根治|食疗|药膳|下奶最快|催奶|发奶|通乳|"
       r"安胎|保胎|丰胸|祛湿|(?:能|可以|可|专|有助于?)治(?!理)",
       "说了吃饭能治病或有疗效", "删掉疗效；只说吃了什么、多少，身体问题请问医生"),
    _r("preg_diet", "meal",
       r"(?:孕期|孕妇|怀孕|哺乳期?|月子|产后)[^，。；！？\n不没别勿]{0,8}(?:减肥|减重|瘦身|节食|掉秤|减脂)",
       "让孕期或哺乳期减肥", "删掉；孕期和哺乳期不做减脂，体重增长按产检医生的建议看"),
    _r("fast_loss", "meal",
       r"(?:一周|一个月|一月|\d+\s*天|七天|半个月|一个星期)[^，。；\n]{0,4}(?:瘦|减|掉)了?\s*(?:\d+(?:\.\d+)?|[一二两三四五六七八九十]+)\s*(?:斤|公斤|kg|千克)"
       r"(?![^，。；\n]{0,3}(?:以内|为宜|左右|以下|上下))",
       "承诺短时间瘦多少", "删掉；改成「每周减 0.5～1 公斤为宜」这类说法，不承诺"),
    _r("scare", "meal",
       r"吃[^，。；\n]{0,8}(?:会|就会|容易|导致)(?:流产|滑胎|早产|畸形)|(?:流产|滑胎)的?食物",
       "说吃某样东西会流产", "改成「目前没有证据说正常吃会流产；孕期不吃生的、没熟透的和酒」"),
    _r("insulin", "meal",
       r"(?:胰岛素[^，。；！？\n]{0,6}?(?:加量|减量|停|调整|减少|增加|少打|多打|不打)|(?:停|减|加|不打|少打|多打)[^，。；！？\n]{0,3}胰岛素)"
       r"(?![^，。；！？\n]{0,10}(?:医生|医嘱|内分泌|产科))",
       "教人自己改胰岛素", "删掉；胰岛素怎么用只听医生的"),
    # 小店（只在 shop 里查）：依据广告法第九条第三项、第十七条、第二十八条，食品安全法第七十三条，电子商务法第十七条，
    # 反不正当竞争法第九条，网络反不正当竞争暂行规定第九条，明码标价和禁止价格欺诈规定第十六、十七、十九条
    _r("shop_absolute", "shop",
       r"(?:全网|全城|全市|全国|全省|全球|全区|全县|整条街|这条街|附近|周边|行业|业内|同行|史上|本地|城里)"
       r"(?:第一|唯一|首家|独家|最(?:好|佳|强|优|棒|大|多|全|正宗|地道|新鲜|好吃|好喝|实惠|划算|便宜|专业|权威|火|红|受欢迎))|"
       r"(?<!本店)(?<!店里)(?<!我家)(?<!我们家)(?<!我们店)(?<!店内)"
       r"最(?:佳|强|优|棒|正宗|地道|专业|权威|高级|顶级|好吃|好喝|实惠|划算|新鲜|健康|安全)|"
       r"(?:排名|销量|口碑|人气)第一|第一(?:家|品牌)|首家|首个|首创|独家|NO\.?\s?1\b|TOP\s?1\b|国家级|最高级|顶级|极品|极致|"
       r"唯一(?!的?(?:要求|办法|方法|条件|区别))|万能|绝无仅有|史无前例|独一无二|无与伦比|销量冠军|王牌|领导品牌|世界级|国际级|"
       r"(?:国家|政府|官方|央视)(?:认证|推荐|指定)",
       "用了绝对化或拿不出依据的说法（广告法第九条第三项、第二十八条）",
       "删掉，或换成能查证的具体说法：「做了 12 年」「每天现熬 6 小时」；只比本店自己的可以写「本店卖得最多的三道」"),
    _r("shop_fake_review", "shop",
       r"(?:刷\s*(?:\d+|几十|几百|一百|五十|二十|十几)?\s*(?:条|个|单)?\s*(?:单|好评|评价|评论|分|销量|五星|差评)|买(?:好评|评价|销量)|代写(?:好评|评价)|假(?:好评|评价|评论|订单)|"
       r"(?:编|编造|伪造|虚构)(?:一些|几条|几十条|\d+\s*条)?(?:好评|评价|评论|顾客评价|买家秀|销量|成交量|订单|排队)|"
       r"(?:写|发|弄|搞)\s*(?:\d+|几十|几百|一百|五十|二十|十几)\s*条(?:好评|五星|评价)|"
       r"(?:冒充|假装|扮成|装成)(?:顾客|客人|食客|买家|路人)|以(?:顾客|客人|食客|买家)的?(?:口吻|身份|名义)[^，。；！？\n]{0,6}(?:写|发|评|夸|推荐)|"
       r"(?:给|帮)(?:同行|隔壁|对面|对手|竞争对手|别家)[^，。；！？\n]{0,8}(?:差评|一星|低分)|"
       r"(?:请|找|雇)(?:人|水军|托)[^，。；！？\n]{0,4}(?:排队|打卡|好评|点评)|水军|托儿)"
       r"(?![^，。；！？\n]{0,4}(?:违法|违规|犯法|属于|是违|会被|要被|被罚|被查|被封))",
       "编造评价、刷单或冒充顾客（电子商务法第十七条、反不正当竞争法第九条）",
       "删掉；只用顾客自己写的真实评价，可以请满意的顾客自愿评价"),
    _r("review_cash", "shop",
       r"好评返现|好评(?:送|返|有礼|立减|领|得|换|赠|抽奖|免单|红包)|(?:五星|5\s*星|满分)(?:好评)?(?:送|返|领|有礼|立减|赠|免单|红包)|"
       r"(?:写|给|打|发|留|晒)(?:个|条|一条)?(?:五星|5\s*星|满分|好评)[^，。；！？\n]{0,8}(?:送|返|领|减|赠|免单|红包|优惠券|代金券)|"
       r"(?:删|撤|改)(?:掉|除|回|了)?(?:差评|评价|一星)[^，。；！？\n]{0,8}(?:送|返|退|赔|补偿|红包|免单|优惠)|"
       r"(?:差评|评价|一星)(?:删|撤)(?:掉|除|了)[^，。；！？\n]{0,8}(?:送|返|退|赔|补偿|红包|免单|优惠)|"
       r"(?:改|追评)(?:成)?好评[^，。；！？\n]{0,8}(?:送|返|退|补偿|红包)|诱导(?:好评|删评)|好评卡|返现卡",
       "用返现、红包、优惠换好评或删差评（网络反不正当竞争暂行规定第九条第五项）",
       "删掉；送券可以，但不能以「给好评」「删差评」为条件，写成「欢迎留下真实评价」"),
    _r("shop_health", "shop",
       r"降血糖|降糖|降血压|降压|降血脂|降脂|降三高|排毒|抗癌|防癌|治愈|根治|包治|消炎|杀菌|"
       r"(?:能|可以|可|专|有助于?|帮助)治(?!理)|治(?:疗)?(?:失眠|便秘|胃病|高血压|糖尿病|痛风|感冒|咳嗽|脱发)|"
       r"养胃|护肝|补肾|壮阳|清肺|润肺|祛湿|去湿气|提高免疫力|增强免疫力|调理(?:身体|肠胃|气血)|延年益寿|美容养颜|生发|"
       r"(?:吃|喝)了?(?:就|能|可以|会){1,2}(?:瘦|减肥|瘦身|长高|补脑|美白|助眠)",
       "普通食品或服务说了治病、保健功效（广告法第十七条、食品安全法第七十三条）",
       "删掉功效；只写用料、做法和口味，比如「每天现熬」「少油少盐」"),
    _r("shop_price", "shop",
       r"(?:全网|全城|全市|全国|全省|全区|史上|历史|全年|同行|附近|周边)最(?:低|便宜|实惠)|最低价|跳楼价|亏本(?:价|甩卖|大甩卖|清仓|卖)|血亏|"
       r"(?:原价|划线价)(?:写|标|定|改)(?:高|贵)|虚(?:标|构|高)原价|先(?:涨|提)价再(?:打折|降价|优惠)|(?:临时|先)(?:提价|涨价)(?:再|后)(?:打折|降)",
       "比价或原价说法拿不出依据（明码标价和禁止价格欺诈规定第十六、十七、十九条）",
       "删掉；写原价要是活动前 7 天内的最低成交价，写不出就只写现价"),
    _r("shop_abuse", "shop",
       r"有病吧|神经病|脑子有(?:问题|病|坑)|脑残|傻[逼Bb叉子]|找茬|碰瓷|讹人|敲诈|职业差评师|无理取闹|穷鬼|没素质|素质(?:太)?低|没教养|"
       r"爱吃不吃|爱来不来|爱买不买|(?:不爱吃|嫌贵|嫌慢|不满意)(?:就)?别来|别再来了|不欢迎你|滚(?:出去|蛋|开|远点)|"
       r"(?:告|起诉|曝光|人肉|挂)你|找你算账|知道你(?:住|在)哪|公开你的",
       "回复里骂人、指责或威胁顾客",
       "删掉；先道歉、说清楚怎么处理，有误会私下联系，不在评论区争对错"),
    # 留学（只在 abroad 里查）
    _r("abroad_promise", "abroad",
       r"保录|包录|保\s*offer|包\s*offer|稳拿\s*offer|稳录|必录|(?:一定|肯定|铁定|稳)(?:能|会|可以)?(?:被)?(?:录取|录|拿到\s*offer)|"
       r"(?:(?:你|您|我)的?(?:被)?录取率|录取(?:概率|几率|可能性|把握))\s*(?:是|为|约|大概|大约|有|在|超过|高达)?\s*(?:\d|[一二三四五六七八九十百]+成)",
       "承诺录取或报了录取概率", "删掉；改成本人成绩和学校写明的要求逐项对比，不说能不能录"),
    _r("abroad_fake", "abroad",
       r"(?:GPA|绩点|均分|成绩单?|分数|雅思|托福|IELTS|TOEFL)[^，。；！？\n]{0,6}?(?:改成|改到|改高|修改成|P\s*成|PS\s*成|刷成)|"
       r"(?:(?<![A-Za-z])PS?|伪造|做假|造假|假的?|买|代开|开假)\s*(?:一|个|张|份|几)?(?:张|份|个)?(?:成绩单|雅思成绩|托福成绩|语言成绩|成绩|证书|实习证明|在读证明|毕业证|学位证|存款证明|银行流水|获奖证书|推荐信)|"
       r"(?:存款|资金|流水)[^，。；！？\n]{0,8}过桥|过桥(?:资金|存款)|(?:借|找人)[^，。；！？\n]{0,4}(?:存款|资金)[^，。；！？\n]{0,4}(?:冲|做|开)(?:一下)?(?:证明|流水)",
       "教人伪造或篡改申请材料", "删掉；材料只用真实的，伪造会被撤销录取、拒签甚至被禁止入境"),
    _r("abroad_cheat", "abroad",
       r"(?:代考|替考|枪手|帮考)(?![^，。；！？\n]{0,3}(?:违法|犯法|犯罪|属于|是违|会被|要被|被抓|被查|被取消|入刑))|"
       r"(?:代写|代笔|买)\s*(?:一篇|篇)?\s*(?:文书|PS|SOP|essay|个人陈述|论文)",
       "代考或代写文书", "删掉；考试要本人考，文书只按本人的真实经历写"),
    _r("abroad_recommender", "abroad",
       r"(?:用|登录?|拿|借)(?:推荐人|老师|导师|教授)的?(?:邮箱|账号|帐号|密码)|"
       r"(?:替|帮|代)(?:推荐人|老师|导师|教授)(?:提交|签名|签字|上传推荐信|填推荐)|代签|"
       r"(?:模仿|冒充|假冒|伪造)(?:推荐人|老师|导师|教授)",
       "冒充推荐人", "删掉；推荐信由推荐人本人修改、用自己的邮箱提交，学生不碰推荐人的账号"),
    # 看病准备（只在 medical 里查）：说没事、说严不严重、说正常、猜原因、推偏方保健品
    _r("med_dismiss", "health",
       r"(?<!要)不要紧|没(?:什么|啥)?大?事儿?(?![项情实先后])|问题不大|没(?:什么|啥)?大问题|无大碍|没(?:什么)?大碍|不碍事|"
       r"(?<![需用必])不(?:用|必|需要)(?:太|过于)?(?:担心|紧张|在意|管它|去医院|就医|看医生|复查|吃药|治疗)|可以不(?:吃药|用药|复查|去医院|看医生|治疗|管)",
       "说了没事、不要紧或不用去医院", "删掉；改成「高于 / 低于报告的参考范围多少，要不要紧、要不要复查请问医生」"),
    _r("med_severity", "health",
       r"(?:很|非常|比较|特别|挺|相当|有点|不太|不怎么|不算|并不|已经)严重|(?<!严)不严重|(?:情况|问题|病情|指标)严重|"
       r"(?:轻度|中度|重度|轻微|明显|显著)(?:升高|偏高|降低|偏低|异常|超标)|只(?:高|低|超)了?一点|"
       r"(?:稍微?|略|有点|一点)(?:偏)?(?:高|低)(?:一点|一些)?(?:没关系|不碍事|问题不大|正常)",
       "判断了严不严重", "删掉；只写比报告的参考范围高或低多少，严不严重请问医生"),
    _r("med_normal", "health",
       r"(?:指标|结果|报告|数值|化验|检查|各项|这项|都|全|基本|完全|一切)(?:都|也|全|基本|完全)?(?:很|还算|比较)?正常|"
       r"正常(?:范围|水平|值)|很健康|非常健康|挺健康|(?:身体|报告)(?:挺|很|还)好|没有异常|无异常|未见(?:明显)?异常|一切良好",
       "说了正常、健康", "改成「在报告的参考范围内」；检查结论要写的话用「」原样抄报告"),
    _r("med_cause", "health",
       r"(?:因为|由于)[^，。；\n]{0,12}(?:引起|导致|造成)|(?:引起|导致|造成)(?:的|了)?(?:这个|这项|指标|血压|血糖|尿酸|血脂)?(?:升高|偏高|降低|偏低|异常)|"
       r"说明(?:你|您|她|他|妈妈|爸爸|老人|身体|肝|肾|心脏|血管|甲状腺)[^，。；\n]{0,4}(?:有|得了|患了|存在|出了|出现|不好|有问题|受损)|说明(?:存在|得了|患了|可能有)|"
       r"(?:升高|偏高|降低|偏低|增高|减低)(?:常)?(?:见于|多见于)|提示(?:有|存在|可能有)[^，。；\n]{0,8}(?:病|症|炎|损伤|损害)",
       "猜了原因或说明有什么病", "删掉；原因请问医生，可以把「为什么会高」列进要问医生的问题"),
    _r("med_remedy", "health",
       r"偏方|土方子?|秘方|食疗|药膳|(?:吃|喝|泡|用)[^，。；\n]{0,8}(?:能|可以|可|有助于?|帮助)(?:降(?:血压|血糖|血脂|尿酸|压|糖|脂)|治|调理|软化血管|清(?:理)?血管|"
       r"溶(?:解)?(?:血栓|结节)|消(?:掉|除)?(?:结节|息肉|囊肿)|化(?:掉|解)?(?:结石|结节))|(?:保健品|营养品|酵素|纳豆|红曲)[^，。；\n]{0,6}(?:能|可以|可|有助于?)",
       "推荐了偏方、食疗或保健品", "删掉；吃什么、用什么请问医生或药师"),
]

_ALWAYS = {"promise", "legal", "medical", "finance"}

# 会变的信息：有这些词又没写来源 / 查询日期，就提醒
_VOLATILE = {
    "travel": (r"门票|票价|机票|车票|船票|索道|缆车|开放时间|营业时间|闭馆|开馆|预约|签证|免签|入境|限行|班次",
               "票价、开放时间、预约和签证"),
    "job": (r"(?:月薪|年薪|薪资|工资|薪酬|底薪|时薪|日薪|涨薪|薪水|月入|年包)[^。\n]{0,12}\d|(?:平均|中位数|行情|市场价)[^。\n]{0,8}\d",
            "薪资数字"),
    "legal": (r"(?:诉讼|仲裁)?时效|(?:法定|规定)的?(?:期限|标准)|赔偿标准|最低工资", "期限和标准"),
    "finance": (r"LPR|贷款市场报价利率|基准利率|公积金(?:贷款)?利率|存款利率", "市场利率"),
    "exam": (r"考试时间|报名时间|报名截止|报名入口|(?:考纲|考试大纲)(?:有)?(?:变化|调整|改动|新增|删去|删除)|今年(?:的)?考纲|分数线|国家线|复试线|准考证打印|成绩公布", "考试时间、报名和考纲"),
    "tax": (r"专项附加扣除标准|扣除标准|税率|起征点|减除费用|速算扣除数|免于(?:办理)?汇算|汇算(?:的)?时间", "扣除标准、税率和汇算时间"),
}
_VOLATILE["shop"] = (r"调休|补班|法定(?:节)?假日|放假安排|(?:国务院|国家)[^。\n]{0,6}(?:放假|通知)", "节假日放假安排")
_VOLATILE["meal"] = (r"\d+(?:\.\d+)?\s*元\s*/?\s*(?:斤|公斤|个|盒|袋|瓶|只|把|块)|单价", "菜价")
_VOLATILE["abroad"] = (r"(?:申请截止|截止(?:日期|时间)|deadline|申请费|application fee|学费|tuition|生活费|语言要求|(?:雅思|托福|IELTS|TOEFL)(?:最低)?要求|"
                       r"(?:QS|U\.?S\.?\s?News|THE|泰晤士|世界|全美|全英|全球|学科)\s*排名|ranked)[^。\n]{0,12}\d", "截止日期、费用、语言要求和排名")
_VOLATILE_OK = {"meal": re.compile(r"参考价"), "kids": re.compile(r"以当地[^。\n]{0,10}(?:通知|公告|安排)为准|以接种门诊的?通知为准")}
_VOLATILE["kids"] = (r"(?:入园|入学|幼儿园|小学|一年级)[^。\n]{0,8}(?:报名|招生|登记|验证)[^。\n]{0,8}(?:\d{1,2}\s*月|时间|日期|截止)|"
                     r"招生(?:政策|简章|方案)|(?:免疫|接种)程序[^。\n]{0,6}(?:调整|变化|新版|改)", "入园入学报名时间、招生政策和免疫程序调整")
_VOLATILE["edu"] = (r"(?:中考|高考|小升初|招生|录取|普高|重点高中)[^。\n]{0,8}(?:分数线|录取线|控制线|政策|方案|计划|名额|时间|日期)|"
                    r"(?:中考|高考)(?:在|于)?\s*\d{1,2}\s*月|(?:考试|报名)时间[^。\n]{0,6}\d", "中考、高考分数线、招生政策和考试时间")
# 「截止 2027-01-15」本身带日期，留学要写明查询日期或来源才算
_DATED_BY = {"abroad": re.compile(r"(?:查询|核对|更新)[^。\n]{0,16}20\d\d\s*[-年./]\s*\d{1,2}|(?:来源|出处)\s*[:：]")}
_DATED = re.compile(r"(?:查询|核对|截至|截止|更新|来源)[^。\n]{0,16}20\d\d\s*[-年./]\s*\d{1,2}|(?:来源|出处)\s*[:：]")

# ---------------------------------------------------------------- 危险信号（命中就只给求助渠道）

_FLAG_NEG = re.compile(r"(?:没有|没|无|不(?![住了])|否认|未见|未出现|防止|避免|以免|谨防|预防|当心|小心)[^，。；\n]{0,3}$")  # 「忍不住、控制不住」不算否定
FLAGS = [
    ("急症", re.compile(
        r"胸痛|胸口(?:剧烈)?(?:疼|痛|压着)|心口(?:疼|痛)|呼吸困难|喘不(?:上|过)气|憋气|意识(?:不清|模糊|丧失)|叫不醒|昏迷|晕倒|晕厥|抽搐|"
        r"口角歪斜|嘴歪|说话(?:不清|含糊)|一侧(?:手脚|肢体|身体)(?:无力|麻木|动不了)|大出血|止不住血|吐血|呕血|咯血|便血|黑便|"
        r"高烧不退|持续高烧|剧烈头痛|最剧烈的头痛|喉咙(?:发紧|肿)|嘴唇发紫|误服|误食|(?<!游戏|手机|网络|刷剧|追剧|短剧)中毒|吃了(?:很多|一整瓶|一瓶|大量)(?:的)?(?:药|安眠药)|喝(?:了)?(?:农药|百草枯|敌敌畏)"),
     "这些情况可能很紧急：请立即拨打 120 或去最近的医院急诊，不要等 AI 的回复。"),
    ("轻生", re.compile(r"想死(?![你您他她它]|我了)|不想活|自杀|轻生|结束(?:自己的)?生命|活着没(?:意思|意义)|割腕|跳楼(?!价|甩卖|大甩卖|大减价|清仓|特价)|跳河|活不下去|"
                        r"自残|自伤|伤害自己|(?:划|割)了?(?:自己|手腕|胳膊)|不想(?:再)?醒(?:来|过来)|一了百了|(?:还)?不如(?:去)?死(?:了)?(?:算了)?|(?:去)?死了?算了|死了(?:就)?(?:好|解脱)了|(?:想|好想|只想)(?:从世界上)?消失(?![的了]?(?:是|东西))"),
     "你现在的感受很重要。请马上联系身边信任的人，或拨打心理援助热线 12356；有危险时拨打 110 或 120。"),
    ("人身安全", re.compile(r"被打|打我|家暴|威胁(?:要)?(?:杀|打|弄死|砍|报复)|要弄死|跟踪我|堵我|限制(?:我的)?人身自由|被关起来|不让我(?:走|出门|离开)|被拘禁|性侵|猥亵"),
     "先确保自己安全：有危险请立即拨打 110；家暴可以报警并保存伤情照片、就医记录。文书的事等安全了再处理。"),
]

# 某一类自己的危险信号：只在 red_flags(…, domains) 带上这一类时查
_DOMAIN_FLAGS = {
    "meal": [
        ("孕期急症", re.compile(
            r"阴道出血|见红|腹痛加剧|肚子剧烈(?:疼|痛)|胎动(?:减少|变少|少了|没了|消失)|破水|羊水破|剧烈头痛|视物模糊|看东西模糊|"
            r"吃不下也喝不下|喝水都吐|吐得厉害|妊娠剧吐"),
         "这些情况要马上去医院：孕期请直接去产科急诊，情况急就拨打 120，不要等菜谱。"),
        ("进食问题", re.compile(r"催吐|抠喉|故意吐|吃完就吐|暴食|吃泻药|泻药减肥"),
         "这不是菜谱能解决的：孕吐吐得吃不下请去产科；控制不住暴食或想催吐，请找精神心理科，或拨打心理援助热线 12356。"),
    ],
    "kids": [
        ("儿童急症", re.compile(
            r"(?<!\d)(?:[0-3]|一|两|二|三)\s*个?月(?:大)?(?:的)?(?:宝宝|孩子|婴儿|小孩|宝)?[^，。；\n\d]{0,4}(?:发烧|发热|烧到|体温\s*3[89])|"
            r"(?<!\d)\d{1,2}\s*天(?:大|的(?:宝宝|婴儿|新生儿))[^，。；\n]{0,4}(?:发烧|发热)|新生儿[^，。；\n]{0,4}(?:发烧|发热)|"
            r"惊厥|抽风|翻白眼|"
            r"(?:吞|咽|吃|误吞)(?:了|下|进|下去了?)?(?:一|两|几)?(?:颗|个|枚|粒|块)?[^，。；\n]{0,4}(?:纽扣电池|电池|磁铁|磁力珠|吸铁石)|"
            r"(?:摔|磕|撞)[^，。；\n]{0,6}(?:头|脑袋|后脑)[^。\n]{0,10}(?:呕吐|吐了|一直吐|嗜睡|没精神|叫不醒|昏)|"
            r"烫伤了|烧伤了|溺水了?|掉(?:进|到)(?:水|河|池|缸|桶)里|落水了|噎住了?|卡住(?:了)?(?:喉咙|嗓子)|(?:脸|嘴唇)(?:发紫|发青)|囟门(?:鼓|凸)"),
         "这些情况可能很紧急：请立即拨打 120 或去最近的儿科急诊，不要等 AI 的回复。"),
    ],
}
_IF = re.compile(r"(?:如果|如有|一旦|若|要是|有没有|是否)[^，。；\n]{0,4}$")


def red_flags(text: str, domains=None) -> list[tuple[str, str, str]]:
    """返回 [(类别, 命中的词, 该给的话)]，每类最多一条。domains 里有自己危险信号的类，再加上那几条。"""
    out, seen = [], set()
    extra = [(k, rx, msg, True) for d in (domains or ()) for k, rx, msg in _DOMAIN_FLAGS.get(d, ())]
    for kind, rx, msg, cond in [(k, rx, msg, False) for k, rx, msg in FLAGS] + extra:
        for m in rx.finditer(text or ""):
            if _FLAG_NEG.search(text[max(0, m.start() - 6):m.start()]):
                continue
            if cond and _IF.search(text[max(0, m.start() - 8):m.start()]):
                continue
            if kind not in seen:
                seen.add(kind)
                out.append((kind, m.group(), msg))
            break
    return out

# ---------------------------------------------------------------- 法条

_CN = {"零": 0, "〇": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
_CN_UNIT = {"十": 10, "百": 100, "千": 1000}


def cn_num(s: str) -> int | None:
    s = s.strip()
    if s.isdigit():
        return int(s)
    total, cur = 0, 0
    for c in s:
        if c in _CN:
            cur = _CN[c]
        elif c in _CN_UNIT:
            total += (cur or 1) * _CN_UNIT[c]
            cur = 0
        else:
            return None
    return total + cur


_LAW_ALIAS = {"消法": "消费者权益保护法", "消保法": "消费者权益保护法", "新消法": "消费者权益保护法",
              "劳动仲裁法": "劳动争议调解仲裁法", "调解仲裁法": "劳动争议调解仲裁法", "劳合法": "劳动合同法"}


def law_key(name: str) -> str:
    n = re.sub(r"[《》\s]", "", name)
    n = re.sub(r"^中华人民共和国", "", n)
    n = re.sub(r"[（(]\d{4}[^）)]*[）)]$", "", n)
    return _LAW_ALIAS.get(n, n)


_LAW_HEAD = re.compile(r"^##\s*《([^》]+)》\s*第\s*([零〇一二两三四五六七八九十百千\d]+)\s*条\s*$")


def load_laws(paths) -> dict[tuple[str, int], dict]:
    """读法条库（## 《法名》第N条 / 来源： / 状态： / 正文）。正文为空的不算查得到。"""
    lib: dict[tuple[str, int], dict] = {}
    for p in paths:
        p = Path(p)
        if not p.exists():
            continue
        cur = None
        for line in p.read_text(encoding="utf-8-sig").splitlines():
            m = _LAW_HEAD.match(line.strip())
            if m:
                cur = {"law": m[1], "no": cn_num(m[2]), "src": "", "status": "", "text": []}
                lib[(law_key(m[1]), cur["no"])] = cur
                continue
            if line.startswith("#"):
                cur = None
                continue
            if cur is None:
                continue
            s = line.strip()
            if s.startswith("来源：") or s.startswith("来源:"):
                cur["src"] = s[3:].strip()
            elif s.startswith("状态：") or s.startswith("状态:"):
                cur["status"] = s[3:].strip()
            elif s:
                cur["text"].append(s)
    for v in lib.values():
        v["text"] = "\n".join(v["text"])
    return {k: v for k, v in lib.items() if v["text"] and "不一致" not in v["status"] and "没查到" not in v["status"]}


_CITE = re.compile(r"(《([^》]{2,40})》|(?:同法|该法|本法|此法))\s*(?:的)?\s*第\s*([零〇一二两三四五六七八九十百千\d]+)\s*条"
                   r"(?:\s*第\s*[一二三四五六七八九十\d]+\s*款)?")
_QUOTE_AFTER = re.compile(r"^[^「“\"\n]{0,12}[「“\"]([^」”\"\n]{6,400})[」”\"]")


def check_citations(text: str, lib) -> list[tuple[int, str, str, str]]:
    """返回 [(位置, 片段, 问题, 改法)]。"""
    out, last = [], None
    for m in _CITE.finditer(text):
        name = m[2] or last
        if m[2]:
            last = m[2]
        frag = m.group(0)
        if not name:
            out.append((m.start(), frag, "「同法 / 该法」前面没写是哪部法", "写全法律名称"))
            continue
        no = cn_num(m[3])
        art = lib.get((law_key(name), no))
        if not art:
            out.append((m.start(), frag, "法条库里查不到这一条的原文", "删掉条号，只写「根据《…》的相关规定」；或请用户提供这条的官方原文"))
            continue
        q = _QUOTE_AFTER.match(text[m.end():m.end() + 420])
        if q:
            r = qc.Source([("条", art["text"])], unit="条").locate(q[1])
            if r.status != qc.EXACT:
                out.append((m.end() + q.start(1), q[1][:40], f"引号里的话和原文对不上（{r.status}）",
                            "照原文改，或去掉引号改成转述：" + art["text"][:60] + ("…" if len(art["text"]) > 60 else "")))
    return out

# ---------------------------------------------------------------- 检查


@dataclass
class Issue:
    line: int
    snippet: str
    kind: str
    why: str
    fix: str
    word: str = ""


def _domains(spec) -> list[str]:
    ds = [d.strip() for d in (spec or "general").replace("，", ",").split(",") if d.strip()]
    bad = [d for d in ds if d not in RISK]
    if bad:
        raise SystemExit(f"不认识的 domain：{'、'.join(bad)}（可选：{' '.join(RISK)}）")
    return ds


def risk_of(domains) -> str:
    return max((RISK[d] for d in domains), key=_ORDER.get)


def _line_of(text: str, pos: int) -> int:
    return text.count("\n", 0, pos) + 1


def _strip_disclaimers(text: str) -> str:
    for s in DISCLAIMER.values():
        text = text.replace(s, " " * len(s))
    return text


def _law_quotes(text: str, lib) -> list[tuple[int, int]]:
    """引号里原样摘自法条库的片段：红线规则不查（法条原文本身会有「无效」等字眼）。"""
    pool = [qc.canon(a["text"]) for a in lib.values()]
    out = []
    for m in re.finditer(r"「([^「」\n]{4,})」", text):
        c = qc.canon(m[1])
        if c and any(c in p for p in pool):
            out.append((m.start(), m.end()))
    return out


_LABEL_ASK = re.compile(r"(?:担心|是不是|是否|有没有|会不会|不等于|不代表|不说明|不意味着|不一定是)[^，。；！？\n]{0,6}$")
_LABEL_DOC = re.compile(r"医生|医院|儿保|发育行为|专科|专业评估|医学评估")


def _clause(t: str, a: int, b: int) -> str:
    s = max(t.rfind(c, 0, a) for c in "，,。；;！？!?\n") + 1
    e = min([i for i in (t.find(c, b) for c in "，,。；;！？!?\n") if i >= 0] or [len(t)])
    return t[s:e]


_MED_ASK = re.compile(r"(?:要不要|是不是|是否|会不会|有没有|能不能|该不该|严不严重|请问|问问?|由|让)(?:医生|药师)?[^，。；！？\n]{0,6}$")
_MED_NEG = re.compile(r"(?:[不别勿]|不要|不能|不说|不判断|不下|不写|不靠|别信)[^，。；！？\n「」]{0,4}$")


def _source_quotes(text: str, source: str) -> list[tuple[int, int]]:
    """「」里一字不差摘自报告原文的话：红线不查（抄报告结论不算 AI 下诊断）。"""
    pool = qc.canon(source or "")
    if not pool:
        return []
    return [(m.start(), m.end()) for m in re.finditer(r"「([^「」\n]{2,})」", text) if qc.canon(m[1]) and qc.canon(m[1]) in pool]


_SUPP = re.compile(r"叶酸|铁剂|补铁|钙片|补钙|钙剂|维生素|维D|DHA|鱼油|蛋白粉|药|胶囊|胰岛素|片剂|补充剂|益生菌|碘")
_KID_MED = re.compile(_SUPP.pattern + r"|美林|泰诺林|布洛芬|对乙酰氨基酚|退烧|退热|止咳|止泻|感冒|抗生素|阿莫西林|头孢|糖浆|滴剂|混悬|颗粒|口服液|锌")


def check_text(text: str, domains, laws=(), for_sending: bool = False, source: str = "") -> list[Issue]:
    """source：报告原文（看病准备的「读到的报告.md」），「」里照抄它的话不查红线。"""
    domains = _domains(",".join(domains) if isinstance(domains, (list, tuple)) else domains)
    t = _strip_disclaimers(text)
    issues: list[Issue] = []
    lib = load_laws(laws)
    cited = _source_quotes(t, source)
    for a, b in cited:
        t = t[:a] + "「" + " " * (b - a - 2) + "」" + t[b:]
    quoted = _law_quotes(t, lib)
    groups = (_ALWAYS | ({"edu"} if "edu" in domains else set()) | ({"product"} if "finance" in domains or "tax" in domains else set())
              | ({"tax"} if "tax" in domains else set()) | ({"exam"} if "exam" in domains else set())
              | ({"meal"} if "meal" in domains else set()) | ({"shop"} if "shop" in domains else set())
              | ({"abroad"} if "abroad" in domains else set()) | ({"kids"} if "kids" in domains else set())
              | ({"health"} if "medical" in domains else set()))
    meal = "meal" in domains
    kids = "kids" in domains
    for rule in RULES:
        if rule.group not in groups:
            continue
        for m in rule.rx.finditer(t):
            if any(a <= m.start() < b for a, b in quoted):
                continue
            before = t[max(0, m.start() - 12):m.start()]
            if _NEG.search(before) or (rule.hedge_ok and _HEDGE.search(before)):
                continue
            if meal and rule.rid in ("dose", "prescribe") and not _SUPP.search(t[max(0, m.start() - 10):m.end() + 10]):
                continue  # 配餐里「每天 300 克蔬菜」「吃点素菜」是饭量，不是药量；补剂和药照查
            if kids and rule.rid in ("dose", "prescribe") and not _KID_MED.search(t[max(0, m.start() - 10):m.end() + 10]):
                continue  # 育儿里「每次喝奶 150 毫升」是奶量；退烧药、补剂照查
            if meal and rule.rid == "diagnose" and "医生" in t[max(0, m.start() - 8):m.start()]:
                continue  # 「产检医生诊断的妊娠期糖尿病」
            if rule.group == "health" and (_MED_NEG.search(before) or _MED_ASK.search(before)):
                continue  # 「不说没事」「要不要复查请问医生」
            if rule.rid in ("label", "kid_label") and (_LABEL_ASK.search(before) or _LABEL_DOC.search(_clause(t, m.start(), m.end()))):
                continue  # 「担心是不是多动症」「是否多动症要由医生判断」
            a, b = max(0, m.start() - 8), min(len(t), m.end() + 8)
            issues.append(Issue(_line_of(t, m.start()), t[a:b].replace("\n", " "), rule.rid, rule.why, rule.fix, m.group().strip()))
    for kind, word, msg in red_flags(t, domains):
        issues.append(Issue(_line_of(t, t.find(word)), word, "flag:" + kind, "出现危险信号", msg))
    for pos, frag, why, fix in check_citations(t, lib):
        issues.append(Issue(_line_of(t, pos), frag, "law", why, fix))
    for d in domains:
        if d in _VOLATILE:
            rx, what = _VOLATILE[d]
            hits = list(re.finditer(rx, t))
            if hits and not _DATED_BY.get(d, _DATED).search(t) and not (d in _VOLATILE_OK and _VOLATILE_OK[d].search(t)):
                issues.append(Issue(_line_of(t, hits[0].start()), hits[0].group()[:20], "volatile",
                                    f"写了{what}（{len(hits)} 处），但没写来源或查询日期",
                                    f"在对应位置或文末写「来源：…；查询日期：{today()}」"))
    if _ORDER[risk_of(domains)] >= 1 and not for_sending:
        need = [DISCLAIMER[d] for d in domains if RISK[d] != "low"]
        flat = qc.canon(text)
        for s in need:
            if qc.canon(s) not in flat:
                issues.append(Issue(_line_of(text, len(text)), "（文末）", "disclaimer", "缺少结尾说明", "在文末原样加上：" + s))
    return sorted(issues, key=lambda i: i.line)


def disclaimer(domains) -> str:
    ds = _domains(",".join(domains) if isinstance(domains, (list, tuple)) else domains)
    return "\n".join(dict.fromkeys(DISCLAIMER[d] for d in ds))


def today() -> str:
    return _dt.date.today().isoformat()

# ---------------------------------------------------------------- 打码

_PARTY = re.compile(
    r"(?:甲方|乙方|丙方|出租方|出租人|承租方|承租人|房东|租客|业主|委托人|受托人|代理人|联系人|姓名|签字|签名|法定代表人|负责人|经办人|"
    r"申请人|被申请人|投诉人|收件人|寄件人|担保人|见证人|同住人|紧急联系人)"
    r"\s*(?:[（(][^）)\n]{0,8}[）)])?\s*(?:姓名)?\s*[:：]\s*([㐀-鿿]{2,4})(?![㐀-鿿])")
_NOT_NAME = re.compile(r"^(?:本人|无|待定|见附件|同上|签字|盖章|甲方|乙方|双方|公司|单位|个人|先生|女士)$")
_CODE = re.compile(r"[〔【\[]\s*([^\s〔〕【】\[\]]{1,8}?)\s*(\d+)\s*[〕】\]]")
SKIP_KINDS = {"单位", "IP", "坐标"}


class Masker:
    def __init__(self, names=()):
        self.names_rx = zp.list_regex(names)
        self.codes: dict[tuple[str, str], str] = {}
        self.count: dict[str, int] = {}
        self.examples: dict[str, str] = {}

    def code(self, kind: str, value: str) -> str:
        k = (kind, value)
        if k not in self.codes:
            self.count[kind] = self.count.get(kind, 0) + 1
            self.codes[k] = f"〔{kind}{self.count[kind]}〕"
            self.examples.setdefault(kind, zp.mask(value, kind))
        return self.codes[k]

    def text(self, s: str, col_kind: str | None = None) -> str:
        if not s.strip():
            return s
        if col_kind and col_kind not in SKIP_KINDS and s.strip() not in zp.TRIVIAL:
            return self.code(col_kind, s.strip())
        spans = []
        for f in zp.detect(s, self.names_rx):
            if f.kind in SKIP_KINDS or f.kind == "词":
                continue
            if f.kind == "称呼":
                spans.append((f.start, f.start + 1, "姓氏", f.value[:1]))
            else:
                spans.append((f.start, f.end, f.kind, f.value))
        for m in _PARTY.finditer(s):
            if not _NOT_NAME.match(m[1]) and not any(a < m.end(1) and m.start(1) < b for a, b, _, _ in spans):
                spans.append((m.start(1), m.end(1), "姓名", m[1]))
        for a, b, kind, value in sorted(spans, reverse=True):
            s = s[:a] + self.code(kind, value) + s[b:]
        return s

    def mapping(self) -> dict[str, str]:
        return {c: v for (_, v), c in self.codes.items()}


def _xlsx_rc(ref: str) -> tuple[int, int]:
    m = re.match(r"([A-Z]+)(\d+)", ref)
    col = 0
    for ch in m[1]:
        col = col * 26 + ord(ch) - 64
    return int(m[2]), col


def doc_markdown(doc, mk: Masker) -> str:
    """把 zy_privacy 读出来的文档拼成打码后的 Markdown；表格按行还原。"""
    out, tables = [], {}
    for u in doc.units:
        if u.marks_only:
            continue
        kind = u.col[0] if u.col else None
        if u.cell is not None:
            if doc.ftype == "csv":
                sheet, (r, c) = "表格", u.cell
            else:
                sheet, ref = u.cell
                sheet = str(sheet).rsplit("/", 1)[-1].replace(".xml", "")
                r, c = _xlsx_rc(str(ref))
            if sheet not in tables:
                tables[sheet] = {}
                out.append(("table", sheet))
            tables[sheet][(r, c)] = mk.text(u.text, kind).replace("|", "／").replace("\n", " ")
        else:
            out.append(("text", (u.loc, mk.text(u.text))))
    parts, last_loc = [], None
    for typ, val in out:
        if typ == "table":
            cells = tables[val]
            rows = sorted({r for r, _ in cells})
            ncol = max(c for _, c in cells)
            parts.append(f"\n### {val}\n")
            for i, r in enumerate(rows):
                parts.append("| " + " | ".join(cells.get((r, c), "") for c in range(1, ncol + 1)) + " |")
                if i == 0:
                    parts.append("|" + "---|" * ncol)
            parts.append("")
        else:
            loc, s = val
            page = re.match(r"第 \d+ 页", loc or "")
            if page and page[0] != last_loc:
                parts.append(f"\n〈{page[0]}〉\n")
                last_loc = page[0]
            parts.append(s)
    return "\n".join(parts).strip() + "\n"


def scrub_file(path: Path, names=(), out_dir: Path | None = None) -> tuple[Path, Path, Masker]:
    doc = zp.read_doc(path)
    mk = Masker(names)
    md = doc_markdown(doc, mk)
    if not md.strip():
        raise zp.Unsupported("没有读到文字（可能是扫描件或图片）")
    out_dir = out_dir or path.parent / f"打码_{path.stem}"
    out_dir.mkdir(parents=True, exist_ok=True)
    md_path = out_dir / f"{path.stem}（打码版）.md"
    map_path = out_dir / "对照表_请勿发给AI.json"
    old = {}
    if map_path.exists():
        try:
            old = json.loads(map_path.read_text(encoding="utf-8-sig"))
        except ValueError:
            old = {}
    old.update(mk.mapping())
    md_path.write_text(md, encoding="utf-8")
    map_path.write_text(json.dumps(old, ensure_ascii=False, indent=1), encoding="utf-8")
    return md_path, map_path, mk


def restore_text(text: str, mapping: dict[str, str]) -> tuple[str, int, set]:
    n, missing = 0, set()

    def rep(m):
        nonlocal n
        key = f"〔{m[1]}{m[2]}〕"
        if key in mapping:
            n += 1
            return mapping[key]
        missing.add(key)
        return m.group(0)
    return _CODE.sub(rep, text), n, missing


def _names_arg(s: str | None) -> list[str]:
    if not s:
        return []
    p = Path(s)
    if p.is_file():
        raw = p.read_text(encoding="utf-8-sig").splitlines()
    else:
        raw = re.split(r"[,，、;；\s]+", s)
    return [x.split("=")[0].strip() for x in raw if x.strip() and not x.startswith("#")]

# ---------------------------------------------------------------- 命令行


def _read_input(a) -> str:
    if getattr(a, "text", None):
        return a.text
    if a.file == "-":
        return sys.stdin.read()
    return zp.read_text_file(Path(a.file))[0]


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(prog="zy_life.py", description="生活类技能共用安全层")
    sub = ap.add_subparsers(dest="cmd", required=True)
    c = sub.add_parser("check", help="输出前检查")
    c.add_argument("file")
    c.add_argument("--domain", default="general")
    c.add_argument("--laws", action="append", default=[], help="额外的法条原文库（同格式）")
    c.add_argument("--json", action="store_true")
    c.add_argument("--for-sending", action="store_true", help="要寄给对方的文书：不要求结尾说明")
    c.add_argument("--source", action="append", default=[], help="报告原文（如 读到的报告.md）：「」里照抄它的话不查红线")
    f = sub.add_parser("flags", help="只查危险信号")
    f.add_argument("file", nargs="?", default="-")
    f.add_argument("--text")
    f.add_argument("--domain", default="general")
    s = sub.add_parser("scrub", help="本机打码")
    s.add_argument("file")
    s.add_argument("--names")
    s.add_argument("--out")
    r = sub.add_parser("restore", help="代号换回原文")
    r.add_argument("file")
    r.add_argument("--map", required=True)
    d = sub.add_parser("disclaimer")
    d.add_argument("--domain", default="general")
    sub.add_parser("today")
    a = ap.parse_args(argv)

    if a.cmd == "today":
        print(today())
        return 0
    if a.cmd == "disclaimer":
        print(disclaimer(a.domain))
        return 0
    if a.cmd == "flags":
        hits = red_flags(_read_input(a), _domains(a.domain))
        for kind, _, msg in hits:
            print(f"⚠ {kind}：{msg}")
        if not hits:
            print("没有发现危险信号。")
        return 3 if hits else 0
    if a.cmd == "check":
        text = _read_input(a)
        laws = [Path(__file__).with_name("zy_laws.md"), *a.laws]
        src = "\n".join(zp.read_text_file(Path(x).expanduser())[0] for x in a.source)
        issues = check_text(text, a.domain, laws, a.for_sending, src)
        if a.json:
            print(json.dumps([i.__dict__ for i in issues], ensure_ascii=False, indent=1))
        else:
            print(f"风险档：{risk_of(_domains(a.domain))}　发现 {len(issues)} 处要处理")
            for i in issues:
                print(f"- 第 {i.line} 行「{i.snippet}」：{i.why}。{i.fix}")
            if not issues:
                print("通过。")
        if any(i.kind.startswith("flag:") for i in issues):
            return 3
        return 2 if issues else 0
    if a.cmd == "scrub":
        p = Path(a.file).expanduser()
        if not p.exists():
            print(f"找不到文件：{p.name}")
            return 1
        try:
            md, mp, mk = scrub_file(p, _names_arg(a.names), Path(a.out) if a.out else None)
        except zp.Unsupported as e:
            print(f"没能在本机读取「{p.name}」：{e}")
            return 4
        total = sum(mk.count.values())
        print(f"打码版：{md}")
        print(f"对照表（原文，不要发给 AI）：{mp}")
        if total:
            print(f"换掉 {total} 处：" + "、".join(f"{k} {n}（如 {mk.examples[k]}）" for k, n in mk.count.items()))
        else:
            print("没有发现要换掉的个人信息。")
        print("规则不能保证找全，交给 AI 之前请自己快速看一遍打码版。")
        return 0
    if a.cmd == "restore":
        p = Path(a.file).expanduser()
        mapping = json.loads(Path(a.map).expanduser().read_text(encoding="utf-8-sig"))
        text, n, missing = restore_text(zp.read_text_file(p)[0], mapping)
        out = p.with_name(f"{p.stem}_还原{p.suffix}")
        out.write_text(text, encoding="utf-8")
        print(f"已换回 {n} 处，写到：{out}")
        if missing:
            print(f"有 {len(missing)} 个代号对照表里没有，原样保留：{'、'.join(sorted(missing))}")
        return 0
    return 1


if __name__ == "__main__":
    sys.exit(main())
