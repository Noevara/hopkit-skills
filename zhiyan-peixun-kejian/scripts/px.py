"""培训课件大纲：按主题和时长排课程大纲（模块、节、可衡量的目标、3–5 条要点、互动形式、分钟数），
总时长严格等于给定小时数；照大纲出讲师手册（每节怎么开场、讲什么、举什么例子、问什么问题、
时间提醒、常见学员问题）；给 10 种互动模板（破冰、案例讨论、角色扮演、quiz、复盘）；
检查现成大纲的时长合计、目标是不是空话、互动占比够不够 30%、有没有评估方式，逐条给改法。
本机运行，不联网、不调用模型；要出 PPT、课程视频、配音转到 hopkit 的付费技能。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

# 互动形式的识别词：时间表「形式」一列里出现这些，就算互动
INTER_WORDS = ("讨论", "演练", "角色扮演", "quiz", "抢答", "投票", "破冰", "复盘", "练习",
               "案例", "工作坊", "互评", "示范", "情景", "游戏", "共创")
# 目标里的空话：学员学完也没法检查
VAGUE = ("了解", "熟悉", "知道", "理解", "认识", "明白", "意识到", "重视", "培养",
         "提升", "增强", "体会", "感受", "掌握")
# 可衡量的动作动词
ACT_VERBS = ("说出", "列出", "写出", "画出", "解释", "演示", "区分", "判断", "完成", "操作",
             "计算", "填写", "设计", "复盘", "找出", "标注", "复述", "举例", "说明", "说清",
             "做到", "使用", "安排", "制定", "独立", "指出", "匹配", "排序", "评估", "检查",
             "约定", "主持", "处理", "画出", "讲清", "选出", "归类", "核对")
BREAK_MIN = 10
STEP = 5


def S(name, kind, form, outcome, points, example):
    """一节：k=讲授 t / 互动 i；form 互动形式；o 可衡量的目标；p 要点 3–5 条；ex 举例提示"""
    return {"n": name, "k": kind, "f": form or "", "o": outcome, "p": list(points), "ex": example}


# ---------- 课程内容库 ----------

PROFILES = {
    "onboarding": {
        "keys": ("入职", "新员工", "新人", "新同事", "onboarding", "上岗", "应届", "试用期"),
        "name": "新员工入职",
        "mods": [
            ("认识公司与团队", [
                S("公司概况与业务版图", "t", "", "说出公司 3 条主要业务线、各自卖给谁、靠什么赚钱", [
                    "公司做什么：3 条业务线，每条一句话讲清客户是谁、卖什么、怎么收费",
                    "钱从哪来：主要收入来源和成本大头，看懂公司靠什么活",
                    "行业位置：主要对手是谁、我们靠什么和它们不一样",
                    "常见误解：新人最容易把一个产品当成整个公司，先把版图看全",
                ], "用公司官网或最近一次全员会的业务数据举例，别念 PPT"),
                S("组织架构与协作关系", "t", "", "在组织图上指出自己岗位的 3 个上游、2 个下游和 1 个审批人", [
                    "汇报关系：直接主管、虚线汇报、谁给你打绩效",
                    "常打交道的部门：每个部门管什么、找谁对接、什么时候找",
                    "审批权限：哪些事自己能定、哪些要报、报到哪一级",
                    "跨部门请求怎么写：背景、要什么、什么时候要、卡住找谁",
                ], "拿一封真实的跨部门邮件当反面教材，当场改成三段式"),
                S("文化与行为准则", "t", "", "举出 2 个符合公司价值观、2 个不符合的具体行为", [
                    "价值观落到日常：每条价值观配一个会表扬的行为和一个会被纠正的行为",
                    "沟通默认规则：什么事发群、什么事发邮件、什么事必须当面或电话",
                    "红线：泄密、数据作假、收受回扣、职场骚扰，一次就处理",
                    "反馈文化：怎么提意见、怎么接批评，先复述再回应",
                ], "讲一个公司内部真实（脱敏）的表扬或处理案例"),
                S("破冰：两真一假", "i", "破冰", "说出同组 3 位同事的姓名、岗位和一个个人特点", [
                    "每人写 3 句话介绍自己，其中 1 句是假的",
                    "小组内互猜，猜错的人补一句真实经历",
                    "讲师把姓名和岗位写在白板上，后面点名用",
                ], "讲师先示范一轮，自己的假话要明显但不能太假"),
            ]),
            ("制度、流程与工具", [
                S("考勤、假期与薪酬", "t", "", "独立算出自己一个月的应出勤天数和请假扣款规则", [
                    "打卡与补卡：时间点、补卡次数、忘打卡怎么处理",
                    "请假：年假、病假、事假、婚丧产假各要提前几天、找谁批、要什么材料",
                    "薪酬：发薪日、工资条在哪看、五险一金基数、个税怎么扣",
                    "加班与调休：怎么申请、怎么算、多久内用完",
                ], "用一个虚拟员工的月工资单，当场算一遍请假扣款"),
                S("办公与 IT 工具上手", "i", "示范演练", "10 分钟内完成账号登录、文件共享、工单提交三个操作", [
                    "账号开通、密码规则、找回密码找谁",
                    "文件命名与共享盘：谁能看、谁能改、离职怎么交接",
                    "工单与审批：在哪提、多久有回音、催办找谁",
                    "设备领用与报修：流程和常见故障自查",
                ], "现场投屏走一遍，学员跟做，讲师巡场"),
                S("合规、保密与信息安全", "t", "", "判断 5 个场景里哪些属于泄密或违规，并说出正确处理", [
                    "客户资料、报价、合同：哪些能对外说、哪些一个字都不能带出去",
                    "密码与设备：弱密码、公共 Wi-Fi、私人 U 盘的风险",
                    "可疑邮件和链接：怎么识别、点了以后第一步做什么",
                    "违规处理与举报渠道：向谁报、会不会被报复",
                ], "用 5 个真假难辨的场景让学员举手判断，再逐条讲"),
                S("quiz：制度抢答", "i", "quiz 抢答", "10 道制度题答对 8 道以上", [
                    "10 道单选，覆盖考勤、假期、报销、保密、IT",
                    "分组抢答，答错扣分，逼着看制度",
                    "讲师只讲错得最多的 3 道",
                ], "题目从本节要点里出，别考偏门条款"),
            ]),
            ("岗位职责与工作方法", [
                S("岗位职责与考核标准", "t", "", "写出自己岗位的 3 项核心职责和对应考核指标", [
                    "岗位说明书怎么读：职责、权限、产出、不做什么",
                    "试用期和转正分别看什么，谁来决定",
                    "目标从哪来：部门目标怎么拆到个人，KPI 或 OKR 怎么对齐",
                    "常见误区：把配合别人当成本职，把自己的产出丢了",
                ], "拿一份脱敏的岗位说明书，现场圈出产出和权限"),
                S("日常工作流程与交接", "t", "", "按流程图独立完成一次日常任务交接", [
                    "日、周、月节奏：每天先做什么、每周交什么、每月复盘什么",
                    "交接四件套：进度、文件、风险、联系人",
                    "卡住了找谁：什么情况自己扛、什么情况必须升级、多久升级",
                    "工作日志：记什么、给谁看、怎么用来复盘",
                ], "用一次真实的交接事故讲四件套缺一样会出什么问题"),
                S("沟通与向上汇报", "i", "角色扮演", "用 3 分钟向主管汇报一件卡住的事，说清现状、影响和两个方案", [
                    "汇报三段式：结论、依据、下一步",
                    "坏消息怎么开口：先说影响和时间，再说原因",
                    "渠道选择：群消息、邮件、当面，各适合什么",
                    "两人一组互演，讲师按结论是否在前 30 秒点评",
                ], "准备三个情境卡：进度延误、资源不够、跨部门不配合"),
                S("小组讨论：入职第一个月的坑", "i", "小组讨论", "列出 5 个新人常见错误和对应的正确做法", [
                    "按三类分：不知道问谁、怕问显得笨、闷头做完才发现方向错",
                    "每组产出 3 条应对办法，写在大白纸上",
                    "全班投票选最有用的一条，讲师补充一条自己的经验",
                ], "讲师先讲一个自己踩过的坑，气氛才起得来"),
            ]),
            ("上手实操与带教", [
                S("办公环境与安全须知", "t", "", "指出工位区 3 个安全出口和 2 个应急联系人", [
                    "工位、门禁、访客接待：谁能进、登记在哪",
                    "消防通道、灭火器位置、紧急集合点",
                    "设备使用：打印机、会议室、电源，坏了找谁",
                    "突发情况：停电、火警、有人晕倒，第一步做什么",
                ], "带学员走一圈，现场指认出口和灭火器"),
                S("第一周任务演练", "i", "情景演练", "20 分钟内完成一个模拟任务，并按标准自评出 2 个改进点", [
                    "发一个真实但脱敏的小任务和交付标准",
                    "允许查手册、问同伴，但不许问讲师标准答案",
                    "交作业后对照标准自评，讲师只点评共性问题",
                ], "任务要能在 20 分钟内做完，宁小勿大"),
                S("导师带教与反馈", "t", "", "和导师约定 30 天内 3 个检查点和 1 个求助方式", [
                    "导师做什么、不做什么：教方法，不替你干活",
                    "每周一次 15 分钟一对一：上周卡点、下周目标、需要什么支持",
                    "接反馈的方法：先复述、再确认、最后说改法",
                    "30-60-90 天计划：每个阶段的可检查产出",
                ], "展示一份写得好和一份写得空的 30 天计划，对比差距"),
                S("复盘：入职第一周自检", "i", "复盘", "写出 3 个已解决的问题和 2 个待解决问题，并指定求助对象", [
                    "开始-停止-继续：这周哪些做法要停、哪些要继续",
                    "把待办写成问题、找谁、什么时候",
                    "交给导师一份，7 天后回访",
                ], "讲师先示范自己的复盘，别让学员对着空白纸发呆"),
            ]),
        ],
    },
    "sales": {
        "keys": ("销售", "签单", "客户开发", "大客户", "to B", "tob", "成交", "业绩"),
        "name": "销售技能",
        "mods": [
            ("客户与市场", [
                S("客户画像与分层", "t", "", "写出目标客户的 3 个特征和 2 个排除条件", [
                    "谁买、谁用、谁付钱：三种角色要分开",
                    "规模、行业、预算怎么分层，哪类客户优先",
                    "什么客户不该跟：付款差、需求假、没决策权",
                    "画像从哪来：拿最近 3 个成交客户反推",
                ], "用最近 3 个成交客户反推画像，别照抄行业报告"),
                S("需求与痛点挖掘", "t", "", "用 5 个问题问出一位客户的显性需求和隐性顾虑", [
                    "显性需求与隐性顾虑：客户说的和真正怕的不是一回事",
                    "提问顺序：现状、影响、期望、决策、预算",
                    "听的比例要超过说，记客户原话",
                    "把需求复述一遍，让客户确认",
                ], "放一段真实通话录音（脱敏）逐句拆，标出哪句是需求"),
                S("竞品对比", "i", "小组讨论", "列出 3 个竞品的差异点和应对话术", [
                    "竞品清单：各自的强项和短板",
                    "不比参数比场景：在客户的使用场景里比",
                    "遇到别人更便宜怎么接：算总成本和使用成本",
                    "每组产出一页对比表，互相挑毛病",
                ], "拿客户最常提的那个竞品做现场对比"),
            ]),
            ("产品与价值", [
                S("产品线与适用场景", "t", "", "说出 3 条产品线各自最适合的客户场景", [
                    "产品线全景：每条线解决什么问题",
                    "哪类客户配哪条线，常见搭配和禁忌",
                    "报价区间和折扣权限，谁能批到多少",
                    "交付周期和履约边界，别承诺做不到的",
                ], "用一张客户场景表现场匹配产品线"),
                S("价值主张与卖点", "t", "", "用一句话讲清产品对某类客户的价值，并给出证据", [
                    "卖点是客户的变化，不是功能列表",
                    "一句话模板：帮谁在多长时间内做到什么",
                    "证据：案例、数据、试用结果，提前准备好",
                    "不同角色听不同的价值：老板听钱，使用者听省事",
                ], "同一款产品对老板、财务、使用者说三种话"),
                S("演示与试用", "i", "示范演练", "8 分钟内完成一次产品演示并拿到 2 个客户反馈", [
                    "演示前先确认客户最在意的一点",
                    "只演 3 个关键动作，别从头点到尾",
                    "边演边问：这样符合你们的流程吗",
                    "收尾一定约定下一步和时间",
                ], "讲师先演一遍标准版，再让学员演，互评"),
            ]),
            ("销售流程", [
                S("从线索到回款", "t", "", "画出本岗位的销售流程 5 个节点和每个节点的交付物", [
                    "线索、商机、方案、签约、回款五个节点",
                    "每个节点的判断标准和退出条件",
                    "CRM 怎么填才有用，别事后补",
                    "常见卡点和责任划分",
                ], "用一个真实商机走一遍流程，标出卡在哪"),
                S("开场与探需", "i", "角色扮演", "90 秒内完成开场并问出客户一个真实痛点", [
                    "开场三句：我是谁、为什么找你、占用多久",
                    "破冰话题库：行业、近期新闻、共同认识的人",
                    "探需问题清单，按顺序问",
                    "两人互演、互换角色，观察员记问题数",
                ], "用三种客户身份卡轮流演"),
                S("报价与谈判", "i", "角色扮演", "在守住底价的前提下，完成一次报价和一次让步交换", [
                    "报价结构：标的、期限、付款、服务",
                    "让步必须换东西：换期限、换量、换预付款",
                    "折扣审批线，谁能批到多少",
                    "谈崩了怎么留后路",
                ], "客户说再降 10% 就签，现场应对"),
                S("异议处理", "i", "角色扮演", "用认同、澄清、证据、推进四步处理 3 类常见异议", [
                    "价格、效果、信任、决策慢四类异议",
                    "先接住情绪再讲事实",
                    "证据要提前准备，别现场编",
                    "处理完一定推进下一步",
                ], "收集学员本周遇到的真实异议当题"),
            ]),
            ("成交与维护", [
                S("逼单与签约", "t", "", "判断一个商机是否具备签约条件，并说出下一步动作", [
                    "签约信号识别：问合同、问发票、问上线时间",
                    "逼单不是催，是清除障碍",
                    "合同和审批流程，常见条款坑",
                    "交接给交付团队要交什么",
                ], "用两个商机对比：一个该逼、一个该放"),
                S("客户维护与转介绍", "t", "", "制定一位老客户 90 天的维护计划和 1 个转介绍请求", [
                    "交付期怎么跟、出问题怎么接",
                    "复购和增购的信号",
                    "转介绍怎么开口不尴尬",
                    "客户档案记什么",
                ], "讲一个转介绍带来的成交案例"),
                S("复盘：本周商机复盘", "i", "复盘", "对 3 个商机写出卡点、原因和下一步", [
                    "赢单和输单各问 3 个问题",
                    "卡在哪个节点、谁的责任、怎么改",
                    "下周只改一件事",
                ], "用 CRM 里的真实商机（脱敏）做样本"),
            ]),
        ],
    },
    "mgmt": {
        "keys": ("管理", "领导力", "带团队", "主管", "manager", "带队", "团队管理", "中层"),
        "name": "管理能力",
        "mods": [
            ("角色转变", [
                S("从做事到带人", "t", "", "列出管理者每天该做和不该做的各 3 件事", [
                    "产出从我做变成团队做",
                    "时间分配：人、事、方向",
                    "哪些活必须放手，哪些必须自己盯",
                    "新经理最容易抢下属的活",
                ], "讲一个自己越做越忙的反例"),
                S("管理者的时间分配", "t", "", "画出自己一周的时间预算，管理类事务不少于 40%", [
                    "四类时间：救火、日常、建设、思考",
                    "复盘一周时间去哪了",
                    "会议要砍一半：能不开、能短、能异步",
                    "留出不被安排的 2 小时",
                ], "用一位学员的真实日历现场拆"),
                S("常见误区", "i", "案例讨论", "判断 5 个管理场景里哪些是误区，并说出改法", [
                    "当老好人、只盯结果不管过程、越级指挥、反馈留到年底",
                    "分组判断并说明理由",
                    "讲师给标准答案和边界",
                ], "用公司内部脱敏案例，别用网络段子"),
            ]),
            ("目标与计划", [
                S("目标拆解", "t", "", "把部门目标拆成 3 个可检查的团队目标和对应指标", [
                    "从上级目标往下拆，不另起炉灶",
                    "结果指标和过程指标配对",
                    "指标要能被下属影响",
                    "拆完和下属对一遍",
                ], "拿一个真实部门目标现场拆"),
                S("计划与排期", "t", "", "为一个季度目标排出里程碑、负责人和检查点", [
                    "里程碑倒推，别从今天往后排",
                    "谁负责、谁配合、什么时候检查",
                    "预留 20% 缓冲",
                    "计划公开到团队，人人知道",
                ], "展示一个排得太满的计划怎么崩"),
                S("周会怎么开", "i", "角色扮演", "用 30 分钟主持一次周会，产出 3 个决定和 3 个待办", [
                    "会前发数据，会上只讨论偏差",
                    "每人 2 分钟：进展、卡点、需要什么",
                    "决定要落到人和时间",
                    "会后 10 分钟内发纪要",
                ], "学员轮流当主持，讲师当计时员"),
            ]),
            ("带人与辅导", [
                S("任务分派", "t", "", "用目标、边界、资源、检查点四要素分派一项任务", [
                    "说清要什么结果，不说怎么做",
                    "给边界：预算、权限、时间",
                    "约定检查点，别中途夺命连环问",
                    "分派给谁：能力乘意愿",
                ], "同一个任务分给新人和老手，说法有什么不同"),
                S("反馈与辅导", "i", "角色扮演", "用 SBI 给出一段具体反馈，并和下属约定改进行动", [
                    "SBI：情境、行为、影响",
                    "先问对方怎么看",
                    "一次只谈一件事",
                    "结尾约定下一步和复查时间",
                ], "用学员带来的真实（脱敏）场景演"),
                S("新人带教", "t", "", "为一位新人制定 30-60-90 天带教计划", [
                    "第一个月：能独立做一件小事",
                    "第二个月：能独立负责一个模块",
                    "第三个月：能对结果负责",
                    "导师和主管分工",
                ], "对比放养和带教两种新人半年后的差距"),
            ]),
            ("绩效与团队", [
                S("绩效面谈", "t", "", "完成一次绩效面谈，说清评级依据和下一周期目标", [
                    "先讲结果和数据，再讲行为",
                    "评级规则提前讲清",
                    "分歧处理：记录、复核、申诉渠道",
                    "面谈后给书面结论",
                ], "演一段下属不服评级的对话"),
                S("激励与非金钱手段", "t", "", "为团队 3 位成员各设计 1 个非金钱激励动作", [
                    "识别每个人的动机：成长、认可、稳定、钱",
                    "公开表扬要具体，别只说辛苦了",
                    "给机会比给奖金更持久",
                    "别用平均主义",
                ], "讲一个零预算但有效的激励做法"),
                S("冲突处理", "i", "案例讨论", "给出一个冲突的处理步骤和两次沟通安排", [
                    "先分开听、再一起谈",
                    "谈利益不谈立场",
                    "留下书面约定",
                    "处理不了往上报",
                ], "用两个部门抢资源的场景"),
                S("复盘：团队管理自检", "i", "复盘", "写出 3 个团队问题和 1 个本月要改的动作", [
                    "团队健康度：目标、能力、氛围、流程",
                    "每人写 3 条",
                    "只选 1 条本月改",
                ], "用匿名问卷结果当输入"),
            ]),
        ],
    },
    "safety": {
        "keys": ("安全", "安全生产", "消防", "EHS", "ehs", "应急", "职业健康", "隐患排查"),
        "name": "安全生产",
        "mods": [
            ("法规与责任", [
                S("安全生产法要点", "t", "", "说出本岗位相关的 3 条法定义务和违背后的责任", [
                    "员工的权利和义务",
                    "三级教育要求",
                    "事故报告时限",
                    "违章的后果",
                ], "用一起真实事故的处理结果讲责任"),
                S("岗位安全责任", "t", "", "写出自己岗位的 3 项安全职责和对应检查动作", [
                    "谁主管谁负责",
                    "班前检查、班中巡查、班后交接",
                    "发现隐患怎么报",
                ], "展示一张岗位安全责任清单"),
                S("事故案例", "i", "案例讨论", "从案例中找出 3 个可预防的环节", [
                    "选同行业案例",
                    "按直接原因、管理原因、可预防点拆",
                    "每组讲一条本岗位能做的",
                ], "用 3 分钟事故视频或图文（脱敏）"),
            ]),
            ("风险识别", [
                S("危险源辨识", "t", "", "用检查表辨识本岗位 5 个危险源并分级", [
                    "物理、化学、机械、电气、人因五类",
                    "辨识方法：看、问、查记录",
                    "风险分级：可能性乘后果",
                    "登记到台账",
                ], "带学员到现场（或看照片）找危险源"),
                S("隐患排查", "t", "", "完成一次班前隐患排查并填写记录", [
                    "查什么：设备、防护、通道、标识",
                    "多久查一次",
                    "发现即改还是上报",
                    "记录怎么填",
                ], "用一张真实隐患照片做示范"),
                S("作业前风险分析", "i", "小组练习", "为一个作业任务写出 5 步风险分析和控制措施", [
                    "拆步骤、每步找风险、定措施、定责任人",
                    "小组交叉点评",
                    "讲师补漏",
                ], "选一个学员明天就要做的任务"),
            ]),
            ("操作规程", [
                S("设备与工具安全", "t", "", "演示设备开机前 3 项检查和停机顺序", [
                    "防护装置、急停、警示标识",
                    "上锁挂牌",
                    "常见违章动作",
                    "维修必须断电",
                ], "现场演示急停和上锁挂牌"),
                S("个体防护用品", "t", "", "正确穿戴 4 类防护用品并说出更换标准", [
                    "什么岗位戴什么",
                    "正确佩戴方法",
                    "什么时候必须换",
                    "不戴的后果",
                ], "拿实物让学员互相检查穿戴"),
                S("特殊作业许可", "t", "", "说出动火、高处、受限空间作业的审批流程", [
                    "三类作业的许可要求",
                    "谁审批、谁监护",
                    "作业前交底",
                    "无票作业的后果",
                ], "展示一张填错的作业票，找问题"),
            ]),
            ("应急处置", [
                S("应急预案与逃生", "i", "情景演练", "在 3 分钟内按预案完成报警、疏散和集合", [
                    "报警说什么：地点、什么、几个人",
                    "疏散路线和集合点",
                    "清点人数",
                    "不许返回",
                ], "现场拉一次不预告的疏散演练"),
                S("急救常识", "t", "", "演示止血包扎和心肺复苏的 3 个关键动作", [
                    "止血、包扎、固定、搬运",
                    "心肺复苏按压位置和频率",
                    "什么时候打 120",
                    "别乱搬伤员",
                ], "用假人演示，学员上手"),
                S("演练复盘", "i", "复盘", "写出演练中 3 个问题和对应整改责任人", [
                    "时间、路线、指令、清点",
                    "只讲问题不讲成绩",
                    "整改要定人和期限",
                ], "用刚做完的演练录像回放"),
            ]),
        ],
    },
    "generic": {
        "keys": (),
        "name": "通用",
        "mods": [
            ("认识问题", [
                S("背景与价值", "t", "", "说出本主题和自身工作的 2 个具体关联", [
                    "{t} 解决什么问题、不解决什么问题",
                    "不学或做错的代价，用案例或数据说",
                    "学完能做什么，先讲结果再讲内容",
                    "让学员先说自己最想解决的问题",
                ], "用学员岗位上的真实场景开场"),
                S("整体框架", "t", "", "画出本主题的框架图，并说出 3 个关键环节", [
                    "先给全景再讲细节",
                    "各部分之间的关系",
                    "哪些是重点、哪些了解即可",
                    "一张图贴在墙上，随时指回来",
                ], "用一张手绘框架图讲，别用十几页目录"),
                S("现状自评", "i", "投票问答", "用 5 道题自评当前水平并标出 2 个短板", [
                    "5 道快速自评题",
                    "现场投票看分布",
                    "每人写 2 个短板",
                    "讲师据此调整重点",
                ], "用手机投票或举手，别用纸质问卷"),
            ]),
            ("核心知识", [
                S("概念与定义", "t", "", "用自己的话说清 3 个核心概念的区别", [
                    "{t} 的核心概念和边界",
                    "容易混的近义词",
                    "判断标准",
                    "做一张对照表",
                ], "用反例说明边界，比正例更清楚"),
                S("关键规则与标准", "t", "", "按标准判断 5 个案例是否合规或合格", [
                    "规则从哪来、为什么这么定",
                    "判断标准清单",
                    "例外情况",
                    "违规的后果",
                ], "用 5 个案例现场判断，先举手再讲"),
                S("常见误区", "i", "案例讨论", "找出案例中的 3 个错误并说出正确做法", [
                    "3 个真实误区案例",
                    "分组找错",
                    "讲师给标准答案",
                    "总结成三不要",
                ], "用学员自己踩过的坑当案例"),
            ]),
            ("方法与工具", [
                S("步骤与流程", "t", "", "按流程独立完成一次操作，步骤不缺不漏", [
                    "步骤拆到可执行",
                    "每步的输入输出",
                    "卡点在哪、怎么处理",
                    "做一张流程卡片，课后可查",
                ], "讲师完整演示一遍，再让学员跟做"),
                S("工具与模板", "t", "", "用模板产出一份合格交付物", [
                    "模板每栏填什么",
                    "常见填错",
                    "工具的最小用法，别炫技",
                    "保存和命名规范",
                ], "展示一份填得好的和一份填得差的"),
                S("上手练习", "i", "示范演练", "20 分钟内完成一次练习，达到评分表的合格线", [
                    "给任务和评分表",
                    "学员做、讲师巡场",
                    "互评 2 分钟",
                    "讲师点评共性问题",
                ], "练习要小到能当堂做完"),
            ]),
            ("应用与评估", [
                S("场景应用", "i", "情景演练", "在两个模拟场景中正确应用，并说明理由", [
                    "设计 2 个贴近岗位的场景",
                    "分组演练",
                    "观察员按清单打分",
                    "讲师点评",
                ], "场景要来自学员真实工作"),
                S("复盘与改进", "i", "复盘", "写出 3 个收获、2 个疑问和 1 个改进动作", [
                    "321 复盘：3 收获、2 疑问、1 动作",
                    "同伴互讲",
                    "讲师收集疑问统一答",
                ], "留足 10 分钟，别压缩"),
                S("行动计划", "t", "", "写出 30 天内 3 个可检查的行动和复查时间", [
                    "每条行动有动作、时间、标准",
                    "找一个人监督",
                    "约定复查方式",
                ], "展示一份写得好和一份写得空的计划"),
            ]),
        ],
    },
}

OPEN = S("开场与破冰", "i", "破冰", "说出自己最想解决的 1 个问题和同组 2 位同学的姓名、岗位", [
    "课程目标：今天学完能做什么，念一遍课程目标",
    "学员自我介绍：姓名、岗位、最想解决的问题",
    "课堂约定：手机静音、有问题随时打断、分组和计分规则",
], "讲师先示范自我介绍，30 秒说完")

CLOSE = S("结课测评与行动计划", "i", "复盘", "结课测评达到 80 分，并写出 30 天内 3 个可检查的行动", [
    "20 道题覆盖全部模块，当场出分、当场讲错题",
    "每人写 3 条行动：做什么、什么时候、怎么算完成",
    "找同伴互相检查一遍，交给主管一份",
    "留 5 分钟答遗留问题",
], "展示一份写得好的行动计划，再展示一份只有口号的")

EXTRA_TMPL = [
    ("综合案例研讨", "i", "案例讨论", "找出案例中 3 个关键判断点，并说出依据",
     ["选一个跨模块的综合案例", "分组讨论，每组给结论和依据", "讲师点评，指出没想到的点"],
     "案例要真实、脱敏，结论有争议"),
    ("专题深化与答疑", "t", "", "列出本节内容在实际工作中的 3 个应用场景和 2 个疑问",
     ["挑 2 个学员最常问的问题讲透", "给 3 个应用场景，让学员对号入座", "留 5 分钟集中答疑，答不了的记下来"],
     "问题提前收集，别现场现编"),
]


def pick_profile(topic):
    best, score = "generic", 0
    for pid, p in PROFILES.items():
        s = sum(len(k) for k in p["keys"] if k.lower() in topic.lower())
        if s > score:
            best, score = pid, s
    return PROFILES[best]


def fmt_hours(h):
    return f"{h:g} 小时"


def round5(x):
    return int(round(x / 5.0) * 5)


def clamp(v, lo, hi):
    return max(lo, min(hi, v))


def cn_no(i):
    nums = "一二三四五六七八九十"
    return nums[i - 1] if 1 <= i <= 10 else str(i)


def _fmt(x, topic):
    return x.replace("{t}", topic)


def get_mods(profile, topic):
    out = []
    for name, secs in profile["mods"]:
        rows = []
        for s in secs:
            d = {k: v for k, v in s.items()}
            d["p"] = [_fmt(p, topic) for p in d["p"]]
            d["o"] = _fmt(d["o"], topic)
            d["ex"] = _fmt(d["ex"], topic)
            rows.append(d)
        out.append([name, rows])
    return out


def add_extras(mods, need):
    k = 0
    while sum(len(secs) for _, secs in mods) < need:
        name, kind, form, outcome, points, ex = EXTRA_TMPL[k % len(EXTRA_TMPL)]
        mi = (k // len(EXTRA_TMPL)) % len(mods)
        mods[mi][1].append(S(f"{mods[mi][0]}：{name}", kind, form, outcome, points, ex))
        k += 1
        if k > need * 4:
            break


def choose(mods, n, min_i):
    """挑 n 节，并保证至少 min_i 节是互动；优先各模块第一节和互动节"""
    allp = [(mi, si) for mi, (_, secs) in enumerate(mods) for si in range(len(secs))]

    def kind(mi, si):
        return mods[mi][1][si]["k"]

    chosen = set()
    for mi, si in sorted(allp, key=lambda x: (x[1], x[0])):
        if len(chosen) >= n:
            break
        if sum(1 for a, b in chosen if kind(a, b) == "i") >= min_i:
            break
        if kind(mi, si) == "i":
            chosen.add((mi, si))
    for mi in range(len(mods)):
        if len(chosen) >= n:
            break
        chosen.add((mi, 0))
    for mi, si in sorted(allp, key=lambda x: (x[1], x[0])):
        if len(chosen) >= n:
            break
        chosen.add((mi, si))
    return chosen


def allocate(weights, minutes, floor=8):
    n = len(weights)
    tw = sum(weights) or 1
    raw = [minutes * w / tw for w in weights]
    base = [max(floor, int(r // STEP) * STEP) for r in raw]
    diff = minutes - sum(base)
    order = sorted(range(n), key=lambda i: -(raw[i] - base[i]))
    k = 0
    while diff >= STEP:
        base[order[k % n]] += STEP
        diff -= STEP
        k += 1
    if diff > 0:
        i = max(range(n), key=lambda j: weights[j])
        base[i] += diff
    elif diff < 0:
        order2 = sorted(range(n), key=lambda i: -(base[i] - raw[i]))
        k = 0
        while diff < 0 and k < 500:
            i = order2[k % n]
            if base[i] - STEP >= floor:
                base[i] -= STEP
                diff += STEP
            k += 1
    if sum(base) != minutes:
        i = max(range(n), key=lambda j: base[j])
        base[i] += minutes - sum(base)
        if base[i] < 1:
            raise hk.UserError("时长太短，排不出这么多节；把 --hours 调大，或减少模块")
    return base


def parse_start(s):
    m = re.fullmatch(r"(\d{1,2})[:：](\d{2})", (s or "09:00").strip())
    if not m:
        raise hk.UserError(f"开始时间「{s}」看不懂，写成 09:00 这样")
    h, mi = int(m[1]), int(m[2])
    if not (0 <= h <= 23 and 0 <= mi <= 59):
        raise hk.UserError(f"开始时间「{s}」不是有效时间")
    return h * 60 + mi


def clock(m):
    return f"{m // 60:02d}:{m % 60:02d}"


def build_plan(topic, hours, audience, start="09:00"):
    topic = (topic or "").strip()
    if not topic:
        raise hk.UserError("用 --topic 说清培训主题，比如 --topic 新员工入职")
    try:
        h = float(hours)
    except (TypeError, ValueError):
        raise hk.UserError("--hours 要给数字，比如 6 或 1.5") from None
    if not (1 <= h <= 40):
        raise hk.UserError("--hours 给 1 到 40 之间（单位：小时，含 1 小时）；太短排不出完整课程")
    total = int(round(h * 60))
    audience = (audience or "学员").strip()
    prof = pick_profile(topic)
    mods = get_mods(prof, topic)

    n_break = total // 120 if total >= 180 else 0
    teaching = total - n_break * BREAK_MIN
    open_min = clamp(round5(teaching * 0.06), 8, 20)
    close_min = clamp(round5(teaching * 0.11), 10, 40)
    body = teaching - open_min - close_min

    n_target = max(3, int(round(body / 25)))
    avail = sum(len(secs) for _, secs in mods)
    if n_target > avail:
        add_extras(mods, n_target)
        avail = sum(len(secs) for _, secs in mods)
    n_target = min(n_target, avail)
    min_i = max(1, int(round(n_target * 0.4)))
    chosen = choose(mods, n_target, min_i)

    mods_out = []
    for mi, (name, secs) in enumerate(mods):
        sel = [secs[si] for si in range(len(secs)) if (mi, si) in chosen]
        if sel:
            mods_out.append({"name": name, "secs": sel})

    flat = [s for m in mods_out for s in m["secs"]]
    weights = [1.25 if s["k"] == "i" else 1.0 for s in flat]
    for s, d in zip(flat, allocate(weights, body)):
        s["dur"] = d

    open_sec = dict(OPEN, p=list(OPEN["p"]), dur=open_min)
    close_sec = dict(CLOSE, p=list(CLOSE["p"]), dur=close_min)

    items = [{"mod": "开场", "sec": open_sec}]
    for m in mods_out:
        for s in m["secs"]:
            items.append({"mod": m["name"], "sec": s})
    items.append({"mod": "结课与评估", "sec": close_sec})

    sched = []
    acc = 0
    left = n_break
    step_at = teaching / (n_break + 1) if n_break else 0
    for i, it in enumerate(items):
        sched.append(it)
        acc += it["sec"]["dur"]
        last_of_mod = (i == len(items) - 1) or items[i + 1]["mod"] != it["mod"]
        if left and acc >= step_at and (last_of_mod or acc >= step_at + 15):
            sched.append({"mod": "—", "sec": {"n": "课间休息", "f": "休息", "k": "b",
                                              "o": "", "p": [], "ex": "", "dur": BREAK_MIN}})
            left -= 1
            step_at += teaching / (n_break + 1)
    while left:
        sched.insert(len(sched) - 1, {"mod": "—", "sec": {"n": "课间休息", "f": "休息", "k": "b",
                                                          "o": "", "p": [], "ex": "",
                                                          "dur": BREAK_MIN}})
        left -= 1

    t = parse_start(start)
    for it in sched:
        it["from"] = clock(t)
        t += it["sec"]["dur"]
        it["to"] = clock(t)
        form = it["sec"].get("f", "")
        it["inter"] = it["sec"]["k"] != "b" and any(w in form.lower() for w in INTER_WORDS)

    inter_min = sum(it["sec"]["dur"] for it in sched if it["inter"])
    ratio = inter_min / teaching if teaching else 0
    n_i = sum(1 for it in sched if it["inter"])

    objs = [f"说出{topic}的整体框架和 3 个关键环节，能向同事复述一遍"]
    for m in mods_out:
        if len(objs) >= 4:
            break
        objs.append(m["secs"][0]["o"])
    objs.append("写出 30 天内 3 个可检查的行动，并找一个人监督")

    return {
        "topic": topic, "audience": audience, "hours": h, "total": total,
        "teaching": teaching, "n_break": n_break, "break_min": BREAK_MIN,
        "open": open_sec, "close": close_sec, "mods": mods_out, "items": sched,
        "inter_min": inter_min, "ratio": ratio, "n_i": n_i,
        "n_secs": 1 + len(flat) + 1, "objectives": objs,
    }


# ---------- Word 输出 ----------

def new_doc():
    try:
        from docx import Document
    except ImportError:
        raise hk.UserError("没装 python-docx：先运行 pip install -r requirements.txt") from None
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "宋体"
    st.font.size = Pt(11)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.top_margin = s.bottom_margin = Cm(2.2)
    s.left_margin = s.right_margin = Cm(2.4)
    fp = s.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for kind, txt in (("begin", None), (None, "PAGE"), ("end", None)):
        r = fp.add_run()
        if kind:
            e = OxmlElement("w:fldChar")
            e.set(qn("w:fldCharType"), kind)
        else:
            e = OxmlElement("w:instrText")
            e.set(qn("xml:space"), "preserve")
            e.text = txt
        r._r.append(e)
    return doc


def para(doc, text="", size=11, bold=False, font="宋体", align=None, before=0, after=4, spacing=1.35):
    from docx.shared import Pt
    q = doc.add_paragraph()
    pf = q.paragraph_format
    pf.line_spacing = spacing
    pf.space_before, pf.space_after = Pt(before), Pt(after)
    if align is not None:
        pf.alignment = align
    if text:
        _run(q, text, size, font, bold)
    return q


def _run(p, text, size=11, font="宋体", bold=False):
    from docx.oxml.ns import qn
    from docx.shared import Pt
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
    r.font.size = Pt(size)
    r.bold = bold
    return r


def heading(doc, text, level=1):
    if level == 1:
        q = para(doc, text, 15, True, "黑体", before=14, after=6)
    elif level == 2:
        q = para(doc, text, 12.5, True, "黑体", before=10, after=4)
    else:
        q = para(doc, text, 11.5, True, "黑体", before=6, after=3)
    q.paragraph_format.keep_with_next = True
    return q


def table(doc, head, rows, widths=None):
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.shared import Cm
    t = doc.add_table(rows=(1 if head else 0) + len(rows), cols=len(rows[0]))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    if head:
        for j, v in enumerate(head):
            cell = t.cell(0, j)
            cell.paragraphs[0].text = ""
            _run(cell.paragraphs[0], str(v), 10, "黑体", True)
            cell.paragraphs[0].paragraph_format.line_spacing = 1.5
    for i, row in enumerate(rows, 1 if head else 0):
        for j, v in enumerate(row):
            cell = t.cell(i, j)
            cell.paragraphs[0].text = ""
            _run(cell.paragraphs[0], str(v), 10, "宋体", not head and j == 0)
            cell.paragraphs[0].paragraph_format.line_spacing = 1.5
    if widths:
        for row in t.rows:
            for j, w in enumerate(widths):
                row.cells[j].width = Cm(w)
    para(doc, "", 4, after=2)
    return t


def detail(doc, sec, num=None):
    """一节的目标、要点、形式、互动、讲师提示"""
    name = sec["n"]
    dur = sec["dur"]
    title = f"{num}　{name}（{dur} 分钟）" if num else f"{name}（{dur} 分钟）"
    heading(doc, title, 3)
    para(doc, f"目标：学完本节，学员能{sec['o']}")
    marks = "①②③④⑤"
    para(doc, "要点：" + " ".join(f"{marks[i]}{p}" for i, p in enumerate(sec["p"][:5])))
    form = sec.get("f") or "讲授"
    para(doc, f"形式：{form}（{dur} 分钟）")
    if sec["k"] == "i":
        para(doc, "互动：分组或配对进行，先说清规则、产出和时间，结束留 5 分钟点评。")
    else:
        para(doc, "互动：每 20 分钟插 1 次提问（约 2 分钟）；要点③后让学员用自己岗位举一个例子（约 3 分钟）。")
    if sec.get("ex"):
        para(doc, f"讲师提示：{sec['ex']}")


def write_outline(plan, out):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    doc = new_doc()
    topic = plan["topic"]
    para(doc, f"{topic}·培训课程大纲", 22, True, "黑体", WD_ALIGN_PARAGRAPH.CENTER, before=60, after=8)
    para(doc, f"对象：{plan['audience']}　｜　总时长：{plan['total']} 分钟（{fmt_hours(plan['hours'])}）　｜　{plan['n_secs']} 节",
         11, align=WD_ALIGN_PARAGRAPH.CENTER, after=14)

    brk = f"{plan['n_break']} 次，共 {plan['n_break'] * BREAK_MIN} 分钟" if plan["n_break"] else "无"
    rows = [
        ("课程主题", topic),
        ("培训对象", plan["audience"]),
        ("总时长", f"{plan['total']} 分钟（{fmt_hours(plan['hours'])}）"),
        ("课间休息", brk),
        ("模块与节数", f"{len(plan['mods'])} 个模块，{plan['n_secs']} 节（含开场、结课）"),
        ("互动占比", f"{plan['ratio']:.0%}（{plan['n_i']} 节，约 {plan['inter_min']} 分钟）"),
        ("评估方式", "课前测 + 模块 quiz + 结课测评（80 分合格）+ 30 天行动回访"),
        ("设计依据", "布鲁姆认知层级 + 成人学习原则（Knowles）"),
    ]
    table(doc, None, rows, widths=[3.2, 12.8])

    heading(doc, "一、课程目标", 2)
    for i, o in enumerate(plan["objectives"], 1):
        para(doc, f"{i}. 学完本课程，学员能{o}")

    heading(doc, "二、时间安排", 2)
    head = ["时间", "模块", "节", "形式", "时长（分钟）", "互动"]
    rows = []
    for it in plan["items"]:
        sec = it["sec"]
        rows.append([f"{it['from']}–{it['to']}", it["mod"], sec["n"], sec.get("f") or "讲授",
                     str(sec["dur"]), "是" if it["inter"] else "—"])
    table(doc, head, rows, widths=[2.6, 2.8, 5.4, 2.4, 1.8, 1.2])
    para(doc, f"合计 {plan['total']} 分钟 = {fmt_hours(plan['hours'])}（含课间休息 {plan['n_break'] * BREAK_MIN} 分钟），"
              f"实际课时 {plan['teaching']} 分钟。", 10, after=8)

    heading(doc, "三、模块与节（每节的目标、要点、互动）", 2)
    detail(doc, plan["open"])
    for mi, m in enumerate(plan["mods"], 1):
        total_m = sum(s["dur"] for s in m["secs"])
        heading(doc, f"模块{cn_no(mi)}　{m['name']}（{len(m['secs'])} 节，{total_m} 分钟）", 2)
        for si, s in enumerate(m["secs"], 1):
            detail(doc, s, f"{mi}.{si}")
    detail(doc, plan["close"])

    heading(doc, "四、评估方式", 2)
    for line in [
        "课前测：5 道题、2 分钟，摸清基础，题目从课程目标里出。",
        "过程评估：每个模块结束 3 道 quiz，加一张讲师观察表（参与度、练习完成情况）。",
        "结课测评：20 道题，80 分合格，不合格补考一次，错题当场讲。",
        "落地评估：30 天行动计划，主管在 30 天后回访完成情况。",
    ]:
        para(doc, "· " + line)

    heading(doc, "五、设计依据与使用说明", 2)
    for line in [
        "布鲁姆认知层级：记忆、理解、应用、分析、评价、创造。目标用可观察的动词，从「说出」「列出」到「完成」「判断」「设计」，不用「了解」「熟悉」这类没法检查的词。",
        "成人学习原则：先讲为什么学和工作的关系；用学员自己的经验当案例；每 20 分钟换一次形式；给选择权和参与感；学完马上用一次。",
        "时间分配：讲授不超过 70%，互动不少于 30%；每节控制在 20–35 分钟，超过就拆。",
        "配套：用 handbook 生成本课讲师手册（每节的开场、讲法、例子、提问、时间提醒、常见问题）；用 check 检查已有大纲的时长、目标和互动占比。",
    ]:
        para(doc, "· " + line)

    para(doc, "说明：本大纲按主题通用模板生成，具体制度、数据、案例请按企业实际替换；涉及法规和安全的，按当地规定和行业标准核对。"
              + ("超过 6 小时的课建议分两天上，本大纲不含午休，午休时间另外加。" if plan["hours"] > 6 else ""),
         9.5, after=2)
    doc.save(str(out))
    return out


# ---------- 解析大纲 ----------

def parse_outline(text):
    """从课程大纲里读节：模块名、节名、分钟、目标、要点、形式"""
    secs, cur = [], None
    for raw in text.splitlines():
        line = raw.strip()
        m = re.match(r"^模块[一二三四五六七八九十]+[　\s]+(.+?)（(\d+)\s*节，\d+\s*分钟）$", line)
        if m:
            cur = {"mod": m.group(1), "n": "", "dur": 0, "o": "", "p": [], "f": ""}
            secs.append(cur)          # 占位，后面把节插进来
            continue
        m = re.match(r"^(\d+\.\d+)[　\s]+(.+?)（(\d+)\s*分钟）$", line)
        if m:
            cur = {"mod": cur["mod"] if cur else "", "n": m.group(2), "dur": int(m.group(3)),
                   "o": "", "p": [], "f": ""}
            secs.append(cur)
            continue
        m = re.match(r"^(开场|结课与评估|开场与破冰|结课测评与行动计划)[　\s]*（(\d+)\s*分钟）$", line)
        if m:
            cur = {"mod": m.group(1), "n": m.group(1), "dur": int(m.group(2)), "o": "", "p": [], "f": ""}
            secs.append(cur)
            continue
        if cur is None:
            continue
        if line.startswith("目标："):
            cur["o"] = re.sub(r"^目标：学完本节，学员能\s*", "", line)
        elif line.startswith("要点："):
            cur["p"] = [x.strip() for x in re.split(r"[①②③④⑤⑥]\s*", line[3:]) if x.strip()]
        elif line.startswith("形式："):
            cur["f"] = line[3:].split("（")[0].strip()
        elif line.startswith("讲师提示：") and not cur.get("ex"):
            cur["ex"] = line[5:].strip()
    return [s for s in secs if s["n"] and s["dur"]]


# ---------- 讲师手册 ----------

HINTS = [
    "先给结论，再给一个反例，最后给判断标准",
    "用白板边画边讲，别念稿",
    "讲完停 10 秒，问「谁能复述一遍」比问「听懂了吗」有用",
    "配一个真实数字或案例，别只讲道理",
    "让学员翻到材料对应页，跟着做一遍",
    "先让学员答，答偏了再纠正",
]

QUESTIONS = [
    "「{p}」在你们岗位上具体是什么样？请一位学员说 30 秒。",
    "如果不按「{p}」做，最坏会出什么问题？",
    "这节内容里，哪一条你明天就能用上？为什么？",
    "有没有人的做法和刚才讲的不一样？说说你的理由。",
    "如果只能记住一条，你选哪条？",
]

QA = [
    ("这个和我岗位有什么关系？",
     "用本节第一个要点回答，举一个学员岗位上的例子；确实没关系的部分，直接说「知道就行」。"),
    ("记不住怎么办？",
     "发一页速查卡，课后 3 天内至少用一次；下次课开头抽 3 分钟回顾。"),
    ("和以前的做法冲突，按哪个来？",
     "按本节讲的新标准；确实冲突的记下来，课后由主管确认，不在课堂上争。"),
    ("出了问题谁负责？",
     "按流程走、及时上报的不追责；隐瞒不报才追责。把上报路径再讲一遍。"),
    ("能不能给个模板？",
     "材料附录或共享盘里有，现场演示怎么填最关键的一栏。"),
]


def sec_of(item):
    return item["sec"]


def handbook_open(sec, idx, prev, plan):
    dur = sec["dur"]
    topic = plan["topic"]
    if idx == 0:
        return (f"欢迎。今天 {fmt_hours(plan['hours'])}的{topic}培训，共 {plan['n_secs']} 节。"
                f"开场先花 {min(5, max(2, dur // 4))} 分钟：每人用一句话说「我岗位上一个和{topic}有关的麻烦」。"
                "说完把课程目标念一遍，让学员知道学完能做什么。")
    if sec["k"] == "i":
        return (f"这节是练不是听：{sec.get('f') or '练习'}，{dur} 分钟。先把规则说清——分几组、产出什么、什么时候停。"
                f"上节我们讲了「{prev}」，这节拿它来练。")
    tail = f"这节 {dur} 分钟，只解决一件事：{sec['o']}。" if sec["o"] else ""
    return f"上节我们讲了「{prev}」。{tail}先问一句：这件事在你们岗位上是怎么做的？请一位学员说 30 秒，再进正题。"


def write_handbook(secs, meta, out):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    doc = new_doc()
    para(doc, f"《{meta['topic']}》讲师手册", 22, True, "黑体", WD_ALIGN_PARAGRAPH.CENTER, before=50, after=8)
    para(doc, f"对象：{meta['audience']}　｜　总时长：{meta['total']} 分钟（{fmt_hours(meta['hours'])}）　｜　{len(secs)} 节",
         11, align=WD_ALIGN_PARAGRAPH.CENTER, after=12)

    heading(doc, "怎么用这本手册", 2)
    for line in [
        "每节按「开场 → 讲什么 → 举例 → 提问 → 时间提醒 → 答疑」六步走，分钟数只是建议。",
        "超时先砍讲授，保住互动和测评；每节结束用 1 分钟收口，回到本节目标。",
        "常见学员问题是按经验写的两条，现场按实际调整；答不了的记下来，课后回访。",
        "手册和大纲配套：大纲给学员看目标和要点，手册给讲师看怎么讲。",
    ]:
        para(doc, "· " + line)

    cur_mod = None
    for idx, sec in enumerate(secs):
        if (sec["mod"] and sec["mod"] != cur_mod and sec["mod"] not in ("开场", "结课与评估")
                and sec["mod"] != sec["n"]):
            cur_mod = sec["mod"]
            heading(doc, cur_mod, 2)
        heading(doc, f"{sec['n']}（{sec['dur']} 分钟）", 3)
        para(doc, f"本节目标：{sec['o'] or '（大纲里没写目标，开场时口头说清学完能做什么）'}")
        prev = secs[idx - 1]["n"] if idx > 0 else ""
        para(doc, "开场：" + handbook_open(sec, idx, prev, meta))

        para(doc, f"讲什么（{sec['dur']} 分钟）：")
        for i, p in enumerate(sec["p"][:5], 1):
            para(doc, f"  {i}. {p}", 10.5)
            para(doc, f"     讲法：{HINTS[(idx + i) % len(HINTS)]}", 10, after=2)
        if not sec["p"]:
            para(doc, "  大纲里没写要点，按本节目标展开 3 条：是什么、为什么、怎么做。", 10.5)

        ex = sec.get("ex") or f"用学员岗位上的一个真实场景讲「{sec['n']}」，最好提前问一位学员要例子。"
        para(doc, f"举例子：{ex}")

        p0 = sec["p"][0] if sec["p"] else sec["n"]
        p1 = sec["p"][1] if len(sec["p"]) > 1 else sec["n"]
        if idx == 0:
            qs = ["你岗位上最大的麻烦是什么？请一位学员先说 30 秒。",
                  "学完今天这几小时，你希望自己能多做哪一件事？"]
        else:
            qs = [QUESTIONS[idx % len(QUESTIONS)].format(p=p0),
                  QUESTIONS[(idx + 2) % len(QUESTIONS)].format(p=p1)]
        para(doc, "提问：")
        for q in qs:
            para(doc, "  · " + q, 10.5)

        half = max(3, sec["dur"] // 2)
        para(doc, "时间提醒：")
        if sec["k"] == "i":
            para(doc, f"  · 分组前把规则和产出写在白板上，第 {max(2, sec['dur'] - 5)} 分钟必须收组，留 5 分钟点评。", 10.5)
        para(doc, f"  · 第 {half} 分钟：停一下，请 2 位学员复述本节最关键的一步。", 10.5)
        if sec["dur"] >= 15:
            para(doc, f"  · 还剩 5 分钟：回到目标「{sec['o'] or sec['n']}」，用一道小题或一句话收口，别拖堂。", 10.5)

        qa = [QA[idx % len(QA)], QA[(idx + 2) % len(QA)]]
        para(doc, "常见学员问题：")
        for q, a in qa:
            para(doc, f"  Q：{q}　A：{a}", 10.5)

    heading(doc, "课前 30 分钟检查清单", 2)
    for line in [
        "投影、翻页笔、计时器；白板笔够不够；材料按人数打印；签到表、名牌。",
        "分组名单提前排好，避免现场乱；每组指定一个桌长。",
        "互动要用的卡片、评分表、模板放到手边。",
        "超时预案：先砍哪一节、哪些内容改成课后阅读，心里有数。",
    ]:
        para(doc, "· " + line)
    heading(doc, "课后跟进", 2)
    for line in [
        "当天统计测评分数，错得多的题下次课前补讲。",
        "收上来的行动计划拍照存档，30 天后回访完成情况。",
        "把学员现场问的高频问题补进手册，下一版直接用。",
    ]:
        para(doc, "· " + line)
    doc.save(str(out))
    return out


# ---------- 命令 ----------

def cmd_outline(a):
    plan = build_plan(a.topic, a.hours, a.audience, a.start)
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "课程大纲.docx")
    write_outline(plan, out)
    print(f"✓ 已生成：{out}")
    print(f"主题：{plan['topic']}｜对象：{plan['audience']}｜总时长：{plan['total']} 分钟（{fmt_hours(plan['hours'])}，含课间休息 {plan['n_break'] * BREAK_MIN} 分钟）")
    print(f"模块：{len(plan['mods'])} 个（开场、结课另计）｜节：{plan['n_secs']} 节｜课时：{plan['teaching']} 分钟")
    print(f"互动：{plan['n_i']} 节，{plan['inter_min']} 分钟，占课时 {plan['ratio']:.0%}")
    if plan["hours"] > 6:
        print("提示：超过 6 小时的课建议分两天上；本大纲不含午休，午休要另外加。")
    print("下一步：handbook 出讲师手册；check 课程大纲.docx 自检")
    return 0


def guess_topic(text, fallback="本课程"):
    m = re.search(r"^(.+?)·培训课程大纲$", text, re.M)
    if m and m[1].strip():
        return m[1].strip()
    return fallback


def outline_meta(text):
    """从大纲首页的信息表里读主题、对象、总时长（含课间休息）"""
    topic, aud, total = guess_topic(text), None, None
    for line in text.splitlines():
        s = line.strip()
        if not s.startswith("|"):
            continue
        cells = [c.strip() for c in s.strip("|").split("|")]
        if len(cells) < 2:
            continue
        if cells[0] == "培训对象":
            aud = cells[1]
        elif cells[0] == "总时长":
            m = re.search(r"(\d+)", cells[1])
            if m:
                total = int(m[1])
    return topic, aud, total


def load_plan_from(a):
    """handbook 用：优先读 --outline，其次读当前目录的 课程大纲.docx，最后按参数生成"""
    if getattr(a, "outline", None):
        f = hk.need_file(a.outline, ".docx", ".txt", ".md")
        text = hk.read_text(f)
        secs = parse_outline(text)
        if not secs:
            raise hk.UserError(f"{f.name} 里没找到「模块一 …（4 节，115 分钟）」和「1.1 …（25 分钟）」这样的标题；用 --topic/--hours 直接生成")
        topic, aud, total = outline_meta(text)
        total = total or sum(s["dur"] for s in secs)
        return secs, {"topic": a.topic or topic, "audience": aud or a.audience,
                      "total": total, "hours": round(total / 60, 2), "n_secs": len(secs)}
    p = Path.cwd() / "课程大纲.docx"
    if p.exists() and not getattr(a, "topic", None):
        text = hk.read_text(p)
        secs = parse_outline(text)
        if secs:
            topic, aud, total = outline_meta(text)
            total = total or sum(s["dur"] for s in secs)
            return secs, {"topic": topic, "audience": aud or a.audience, "total": total,
                          "hours": round(total / 60, 2), "n_secs": len(secs)}
    if not getattr(a, "topic", None):
        raise hk.UserError("没找到 课程大纲.docx；用 --outline 指定大纲，或者用 --topic/--hours 重新排")
    plan = build_plan(a.topic, a.hours or 6, a.audience, a.start)
    secs = [{"mod": "开场", "n": plan["open"]["n"], "dur": plan["open"]["dur"], "o": plan["open"]["o"],
             "p": plan["open"]["p"], "f": plan["open"]["f"], "k": "i", "ex": plan["open"]["ex"]}]
    for m in plan["mods"]:
        for s in m["secs"]:
            secs.append({"mod": m["name"], "n": s["n"], "dur": s["dur"], "o": s["o"], "p": s["p"],
                         "f": s["f"], "k": s["k"], "ex": s["ex"]})
    secs.append({"mod": "结课与评估", "n": plan["close"]["n"], "dur": plan["close"]["dur"],
                 "o": plan["close"]["o"], "p": plan["close"]["p"], "f": plan["close"]["f"],
                 "k": "i", "ex": plan["close"]["ex"]})
    return secs, {"topic": plan["topic"], "audience": plan["audience"], "total": plan["total"],
                  "hours": plan["hours"], "n_secs": plan["n_secs"]}


def cmd_handbook(a):
    secs, meta = load_plan_from(a)
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "讲师手册.docx")
    for s in secs:
        s.setdefault("ex", "")
        s.setdefault("k", "i" if any(w in s.get("f", "").lower() for w in INTER_WORDS) else "t")
    write_handbook(secs, meta, out)
    print(f"✓ 已生成：{out}")
    print(f"课程：{meta['topic']}｜{meta['n_secs']} 节｜{meta['total']} 分钟（{fmt_hours(meta['hours'])}）")
    print("每节都写了：开场、讲什么、举什么例子、问什么问题、时间提醒、常见学员问题")
    return 0


# ---------- 互动模板 ----------

ACTS = [
    ("破冰·两真一假", "5–10 分钟", "8–30 人", "开场破冰",
     ["每人写 3 句自我介绍，其中 1 句是假的", "小组内互猜，猜错的人补一句真实经历", "讲师把姓名和岗位写在白板上"],
     "纸笔｜讲师先示范一轮"),
    ("破冰·找人宾果", "10–15 分钟", "12–40 人", "开场破冰",
     ["发 3×3 宾果卡，每格写一个特征（出过差、养猫、会做饭）", "找符合的人签名，一人一格", "先连成一线的人报出 3 位签名人的名字和岗位"],
     "打印宾果卡、笔｜别设计太私人的问题"),
    ("quiz·抢答", "5–10 分钟", "10–100 人", "知识检查",
     ["10 道单选，投屏出题", "分组举牌或手机抢答，答错扣分", "讲师只讲错得最多的 3 道"],
     "题库、计分板｜题从本节要点里出"),
    ("案例讨论·四角站位", "15–25 分钟", "12–40 人", "案例讨论",
     ["给一个两难案例，四个角贴立场牌", "学员站到自己立场，组内讨论 3 分钟", "每组派一人陈述，允许换边"],
     "案例卡、四张立场牌｜讲师最后给边界，不给标准答案"),
    ("小组讨论·世界咖啡", "25–40 分钟", "12–60 人", "共创",
     ["分 4–6 桌，每桌一个议题、一张大白纸", "每 8 分钟换桌，桌长留下讲上一轮结论", "最后全班过一遍每桌的关键词"],
     "大白纸、马克笔、计时器｜控制在 3 轮以内"),
    ("角色扮演·双人对话", "15–30 分钟", "6–30 人", "技能演练",
     ["两人一组，一个演客户或员工，一个演自己，发角色卡", "演 5 分钟，互换角色再演 5 分钟", "观察员按 3 条清单打分，讲师点评 2 组"],
     "角色卡、评分清单｜角色卡写清目标和底线"),
    ("情景演练·桌面推演", "20–40 分钟", "8–30 人", "应急处置",
     ["给一个突发情景（事故、投诉、系统故障）", "小组按预案走一遍：谁报、报什么、先做什么", "讲师中途加变量（人手不够、联系不上）"],
     "情景卡、预案、白板｜必须复盘，别演完就散"),
    ("示范演练·我做你看你做我看", "10–20 分钟", "1–2 人一组", "技能传授",
     ["讲师完整做一遍，边做边说关键动作", "学员做一遍，讲师只记录不打断", "对照清单反馈 2 个做对的、1 个要改的"],
     "工具设备、检查清单｜学员做的时候别急着纠正"),
    ("复盘·开始-停止-继续", "15–25 分钟", "6–30 人", "复盘",
     ["每人写：要开始做什么、停止做什么、继续做什么", "小组合并同类项，贴到三栏墙上", "全班投票选出本月要改的 1 件事"],
     "便利贴、三栏海报｜只选 1 件事，别列 20 条"),
    ("复盘·321 收尾", "5–10 分钟", "任意", "复盘",
     ["每人写 3 个收获、2 个疑问、1 个明天就做的动作", "两人互讲 2 分钟", "讲师收集疑问，能答的当场答，答不了的记下来回访"],
     "纸笔或在线表单｜留足 8 分钟，别压缩"),
]


def cmd_activities(a):
    print("10 种互动模板（按人数和时长挑）\n")
    marks = "①②③④⑤⑥⑦⑧⑨⑩"
    for i, (name, dur, people, use, steps, note) in enumerate(ACTS):
        print(f"{marks[i]} {name}")
        print(f"   适用：{dur}｜{people}｜用途：{use}")
        print("   怎么做：" + "；".join(steps))
        print(f"   材料与注意：{note}")
        print()
    print("挑法：开场用破冰（5–10 分钟）；讲完一个知识点用 quiz 或四角站位；技能类用角色扮演和示范演练；")
    print("     收尾用开始-停止-继续或 321。互动时间不少于总课时的 30%，每 20 分钟换一次形式。")
    if a.out:
        out = hk.new_path(Path(a.out).expanduser())
        doc = new_doc()
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        para(doc, "培训互动模板（10 种）", 20, True, "黑体", WD_ALIGN_PARAGRAPH.CENTER, after=10)
        rows = [[name, dur, people, use, "；".join(steps), note] for name, dur, people, use, steps, note in ACTS]
        table(doc, ["模板", "适用时长", "人数", "用途", "步骤", "材料与注意"], rows,
              widths=[3.2, 2.2, 2.0, 2.2, 6.0, 3.0])
        doc.save(str(out))
        print(f"\n✓ 已生成：{out}")
    return 0


# ---------- 检查 ----------

def parse_schedule(text):
    rows, declared, hours = [], None, None
    dur_idx = form_idx = inter_idx = None
    for raw in text.splitlines():
        line = raw.strip()
        if not line.startswith("|"):
            continue
        cells = [c.strip() for c in line.strip("|").split("|")]
        if not cells:
            continue
        if "总时长" in cells[0]:
            m = re.search(r"(\d+)", cells[1] if len(cells) > 1 else "")
            if m:
                declared = int(m[1])
            m2 = re.search(r"（(\d+(?:\.\d+)?)\s*小时）", cells[1] if len(cells) > 1 else "")
            if m2:
                hours = float(m2[1])
            continue
        if any("时长" in c for c in cells) and not any(re.fullmatch(r"\d+", c) for c in cells):
            dur_idx = next(i for i, c in enumerate(cells) if "时长" in c)
            form_idx = next((i for i, c in enumerate(cells) if "形式" in c), None)
            inter_idx = next((i for i, c in enumerate(cells) if c.startswith("互动")), None)
            continue
        if dur_idx is None or len(cells) <= dur_idx:
            continue
        v = cells[dur_idx]
        if not re.fullmatch(r"\d+", v):
            continue
        form = cells[form_idx] if form_idx is not None and form_idx < len(cells) else ""
        inter = None
        if inter_idx is not None and inter_idx < len(cells):
            inter = cells[inter_idx] in ("是", "Y", "y", "✓", "✔")
        if inter is None:
            inter = any(w in form.lower() for w in INTER_WORDS)
        rows.append({"dur": int(v), "form": form, "inter": inter,
                     "brk": "休息" in form, "name": cells[2] if len(cells) > 2 else ""})
    return rows, declared, hours


def fallback_durations(text):
    out = []
    for raw in text.splitlines():
        line = raw.strip()
        if not line or line.startswith("|") or "总时长" in line or re.search(r"\d+\s*节，", line):
            continue
        m = re.search(r"（(\d+)\s*分钟）", line) or re.search(r"时长[:：]\s*(\d+)\s*分钟", line)
        if m:
            out.append(int(m[1]))
    return out


def cmd_check(a):
    if a.text:
        text, name = a.text, "（粘贴的文字）"
    else:
        if not a.file:
            raise hk.UserError("给一个文件：check 课程大纲.docx；或者用 --text 直接贴文字")
        f = hk.need_file(a.file, ".docx", ".txt", ".md")
        text, name = hk.read_text(f), f.name
    if not text.strip():
        raise hk.UserError(f"{name} 里没有读到文字")

    rows, declared, hours = parse_schedule(text)
    used_fallback = False
    if not rows:
        durs = fallback_durations(text)
        if durs:
            used_fallback = True
            rows = [{"dur": d, "form": "", "inter": False, "brk": False, "name": ""} for d in durs]

    print(f"检查：{name}\n")

    fails = 0

    # 1 时长
    if not rows:
        fails += 1
        print("✘ 时长合计：没找到每节的时长")
        print("   改法：做一张「时间 | 模块 | 节 | 形式 | 时长（分钟）」的时间表，或者在每节标题后标「（25 分钟）」")
        total_all = 0
    else:
        total_all = sum(r["dur"] for r in rows)
        teach = sum(r["dur"] for r in rows if not r["brk"])
        exp = None
        if a.hours:
            exp = int(round(float(a.hours) * 60))
        elif declared:
            exp = declared
        elif hours:
            exp = int(round(hours * 60))
        if used_fallback:
            print("（提示：没读到时间表，按标题里的分钟数合计）")
        if exp is None:
            print(f"⚠ 时长合计：{total_all} 分钟（课时 {teach} 分钟），没写总时长，没法核对")
        elif total_all == exp:
            print(f"✓ 时长合计：{total_all} 分钟，和填写的 {exp} 分钟一致（课时 {teach} 分钟）")
        else:
            fails += 1
            d = exp - total_all
            word = f"少 {d}" if d > 0 else f"多 {-d}"
            print(f"✘ 时长合计：时间表加起来 {total_all} 分钟，应到 {exp} 分钟，{word} 分钟")
            if d > 0:
                print(f"   改法：补 {d} 分钟——加一节练习或把某节加长；或者把总时长改成 {total_all} 分钟并同步告诉学员")
            else:
                print(f"   改法：砍 {-d} 分钟——先砍重复的讲授，保互动和测评；或者把总时长改成 {total_all} 分钟")

    # 2 目标
    objs = re.findall(r"^目标：(.+)$", text, re.M)
    if not objs:
        fails += 1
        print("✘ 目标：一节都没写「目标：」")
        print("   改法：每节加一行「目标：学完本节，学员能 + 动词 + 对象 + 标准」，动词用 说出、列出、演示、完成、判断")
    else:
        bad = []
        for o in objs:
            hit = [v for v in VAGUE if v in o]
            if hit:
                bad.append((o.strip(), hit))
        if bad:
            fails += 1
            print(f"✘ 目标：{len(objs)} 条里有 {len(bad)} 条是空话，学完没法检查")
            for o, hit in bad[:6]:
                verbs = "、".join(hit)
                print(f"   - 「{o}」：把「{verbs}」换成能观察的动作，比如「说出 3 条」「演示一遍」「独立完成一次」")
            if len(bad) > 6:
                print(f"   …… 还有 {len(bad) - 6} 条同样的问题")
            print("   改法：套「学完本节，学员能 + 动词 + 对象 + 标准」。动词选 说出、列出、写出、演示、判断、计算、填写、完成")
        else:
            weak = [o for o in objs if not any(v in o for v in ACT_VERBS) and not re.search(r"\d", o)]
            if weak:
                print(f"⚠ 目标：{len(objs)} 条都避开了空话，但 {len(weak)} 条看不出怎么验收")
                for o in weak[:3]:
                    print(f"   - 「{o.strip()}」：补一个数量或标准，比如「完成 3 次」「达到 80 分」")
            else:
                print(f"✓ 目标：{len(objs)} 条都写了可衡量的动作")

    # 3 互动占比
    if rows and used_fallback:
        print("⚠ 互动占比：没读到「形式」一列，算不出互动时间")
        print("   改法：时间表里加一列「形式」，写 讲授、小组讨论、角色扮演、quiz、复盘，才能统计互动占比")
    elif rows:
        teach = sum(r["dur"] for r in rows if not r["brk"])
        inter = sum(r["dur"] for r in rows if r["inter"] and not r["brk"])
        ratio = inter / teach if teach else 0
        need = int(teach * 0.3 + 0.999)
        if ratio < 0.3:
            fails += 1
            print(f"✘ 互动占比：{ratio:.0%}（{inter} / {teach} 分钟），低于 30%")
            print(f"   改法：至少再加 {max(5, need - inter)} 分钟互动——比如 2 次 15 分钟小组讨论 + 1 次 20 分钟角色扮演 + 结课 quiz；"
                  "纯讲授的节每 20 分钟插 2 分钟提问")
        elif ratio < 0.4:
            print(f"⚠ 互动占比：{ratio:.0%}（{inter} / {teach} 分钟），刚过 30% 的线，建议做到 40%–50%")
        else:
            print(f"✓ 互动占比：{ratio:.0%}（{inter} / {teach} 分钟），高于 30%")

    # 4 评估
    if re.search(r"评估方式|考核|测评|测验|测试|考试|评分表|合格线", text):
        print("✓ 评估方式：有（课前测、过程 quiz、结课测评、行动计划）")
    else:
        fails += 1
        print("✘ 评估方式：没找到")
        print("   改法：加一节「评估方式」，写清课前测几题、每模块 quiz 几题、结课测评几题和多少分合格、行动计划怎么回访")

    print()
    if fails:
        print(f"结论：{fails} 项要改，逐条按上面的改法改；改完再跑一次 check。")
    else:
        print("结论：4 项都通过。check 只看文字里的硬指标，内容好不好还要人看一遍。")
    return 0


def cmd_sample(a):
    plan = build_plan("新员工入职", 6, "新人", a.start)
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "示例课程大纲.docx")
    write_outline(plan, out)
    print(f"✓ 示例大纲：{out}")
    print(f"主题：新员工入职｜对象：新人｜总时长：{plan['total']} 分钟（6 小时）｜{plan['n_secs']} 节")
    print(f"模块：{len(plan['mods'])} 个｜互动：{plan['n_i']} 节，占课时 {plan['ratio']:.0%}")
    print("拿去改：outline --topic 你的主题 --hours 6 --audience 对象")
    return 0


def doctor():
    import platform
    ok = True
    print(f"Python {platform.python_version()}（{platform.system()}）")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '已装')}")
    except ImportError:
        ok = False
        print("✘ 没装 python-docx：pip install -r requirements.txt")
    import os
    if os.access(os.getcwd(), os.W_OK):
        print(f"当前目录可写：{os.getcwd()}")
    else:
        ok = False
        print(f"✘ 当前目录不可写：{os.getcwd()}，换一个目录再运行")
    print("本技能在本机运行，不联网、不用 Key；出 PPT、课程视频、配音才要转到 hopkit 的付费技能。")
    print("结论：可以用。" if ok else "结论：先按上面的提示补上再用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="px.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("outline", help="按主题和时长排课程大纲，出 Word")
    c.add_argument("--topic", required=True, help="培训主题，比如 新员工入职")
    c.add_argument("--hours", type=float, required=True, help="总时长（小时），比如 6")
    c.add_argument("--audience", default="学员", help="培训对象，比如 新人、销售、班组长")
    c.add_argument("--start", default="09:00", help="开始时间，默认 09:00")
    c.add_argument("--out", help="输出文件名，默认 课程大纲.docx")
    c = s.add_parser("handbook", help="出讲师手册（读大纲或按参数生成）")
    c.add_argument("--outline", help="课程大纲.docx 的路径")
    c.add_argument("--topic")
    c.add_argument("--hours", type=float)
    c.add_argument("--audience", default="学员")
    c.add_argument("--start", default="09:00")
    c.add_argument("--out", help="输出文件名，默认 讲师手册.docx")
    c = s.add_parser("activities", help="10 种互动模板，含适用时长和人数")
    c.add_argument("--out", help="另外出一份 Word")
    c = s.add_parser("check", help="检查大纲的时长、目标、互动占比、评估方式")
    c.add_argument("file", nargs="?")
    c.add_argument("--text", help="直接粘贴文字")
    c.add_argument("--hours", type=float, help="按这个小时数核对总时长")
    c = s.add_parser("sample", help="生成一份示例大纲")
    c.add_argument("--start", default="09:00")
    c.add_argument("--out")
    return hk.run(p, {"outline": cmd_outline, "handbook": cmd_handbook, "activities": cmd_activities,
                      "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
