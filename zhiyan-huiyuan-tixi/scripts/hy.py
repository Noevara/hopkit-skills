#!/usr/bin/env python3
"""会员体系搭建：等级、成长值、积分、权益、成本测算、上手检查。

本机运行，不联网、不调用模型。方案里的数字都是可改的参数，不是拍脑袋的结论：
等级门槛按「客单价 × 年均购买次数」推，权益成本按「人数 × 单次成本 × 年次数 × 核销率」算。
出 Word 方案、Excel 规则表，也能反过来检查一份已经写好的方案。

用法（在技能目录下）：
    PYTHONPATH=../_common python scripts/hy.py levels
    PYTHONPATH=../_common python scripts/hy.py rules
    PYTHONPATH=../_common python scripts/hy.py brief --industry 咖啡 --goal 复购 --members 5000
    PYTHONPATH=../_common python scripts/hy.py sheet
    PYTHONPATH=../_common python scripts/hy.py check 会员体系方案.docx
    PYTHONPATH=../_common python scripts/hy.py sample
    PYTHONPATH=../_common python scripts/hy.py doctor
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

HERE = Path(__file__).resolve().parent
SKILL_ROOT = HERE.parent
# 开发时 hk_route.py 放在 ../_common，ROOT 会指到 skills/；部署时它和本脚本同目录。
if not (hk.ROOT / "references" / "routes.json").is_file():
    hk.ROOT = SKILL_ROOT

# ---------- 行业模板 ----------
# aov 客单价、per_year 年均购买次数、gross 毛利率、md 会员日折扣、service 低成本服务类权益
INDUSTRIES = {
    "咖啡": dict(aov=32, per_year=48, gross=0.65, md=0.90, unit="杯", service="免费升杯 / 加料",
               delivery=True, renew=False, focus="服务、身份",
               note="高频低价：权益要让「常来的人天天用得上」——免费升杯、免排队、会员日。大额折扣会吃掉靠走量攒出来的毛利。",
               risk="一天两杯的人一年能攒上万积分，没有有效期和上限，积分就是白送。"),
    "餐饮": dict(aov=80, per_year=24, gross=0.55, md=0.90, unit="单", service="免费小食 / 加料",
               delivery=True, renew=False, focus="服务、专属",
               note="聚餐场景客单波动大：等级按「近 12 个月累计」而不是单次，别让一顿大餐就升到顶。",
               risk="多人同桌一单只能算一个人的成长值，容易吵架，要提前写清楚。"),
    "美业": dict(aov=380, per_year=6, gross=0.70, md=0.90, unit="次", service="免费护理小项",
               delivery=False, renew=True, focus="服务、专属",
               note="低频高客单：靠 1v1 顾问和预约优先撑住体验，折扣不是重点，别把价格打下来。",
               risk="客户跟着美容师走，人走了会员也走了，权益要挂在门店而不是个人。"),
    "零售": dict(aov=150, per_year=8, gross=0.35, md=0.95, unit="单", service="免费包装 / 改衣",
               delivery=True, renew=False, focus="价格、专属",
               note="毛利薄：折扣类权益一定要算清成本率，通常只能做 95 折和满减，做不了 8 折。",
               risk="毛利 35% 的生意，全场 9 折就是让掉近三成毛利，成本率极易破 15%。"),
    "教育": dict(aov=3000, per_year=1.2, gross=0.55, md=0.95, unit="期", service="免费试听 / 学习资料",
               delivery=False, renew=True, focus="专属、身份",
               note="低频长周期：等级按「累计消费 + 转介绍」算，权益给续费折扣、专属班主任、家长社群。",
               risk="按单次金额分档会让一次报大课的客户直接到顶，后续没有目标；要按累计和续费算。"),
    "健身": dict(aov=1500, per_year=1.0, gross=0.60, md=0.95, unit="年", service="免费体测 / 团课",
               delivery=False, renew=True, focus="服务、身份",
               note="年卡制：等级和续费、带朋友来挂钩；权益给私教体验、储物柜、专属时段。",
               risk="只按办卡金额分档，续费不涨级，第二年就没有续费动力。"),
    "通用": dict(aov=100, per_year=6, gross=0.55, md=0.90, unit="单", service="免费增值服务",
               delivery=True, renew=False, focus="服务、专属",
               note="没有现成行业模板时用这组：客单价 100、年均 6 次、毛利率 55%，拿到自己的数就替换。",
               risk="通用参数只能当起点，毛利率和客单价差一倍，成本率就差一倍。"),
}
DEFAULT_PROFILE = "通用"

LV_NAMES = ("普通会员", "银卡", "金卡", "黑卡")
SHARES = (0.70, 0.20, 0.08, 0.02)
# 各档人均年消费 = 年消费基准 × 系数
SPEND_MULT = (0.55, 1.3, 3.0, 7.0)
# pc: 1 元 1 积分、100 积分抵 1 元 → 1%
POINT_RATE = 0.01
HEALTHY = 0.15

GOALS = {
    "复购": dict(
        text="让老客来得更勤：把「多久来一次」变成能考核的数字，而不是停在「提升粘性」。",
        kpi=("会员复购率（90 天内 ≥2 次）", "会员月均消费次数", "会员消费占比"),
        focus="服务 + 专属：免排队、免费加料、新品优先。折扣只保留每月一次的会员日。",
        warn="复购靠「下次还会来」的理由，不是一次性大额券；券一停，复购就掉。"),
    "拉新": dict(
        text="让新客进来并留下第一条消费记录：会员新增和首单转化是主指标。",
        kpi=("会员新增数", "会员首单转化率", "老带新占比"),
        focus="转介绍奖励 + 首单礼：奖励发给「带来的人」，不是发给注册的人。",
        warn="只考核办卡量，会拿到一堆僵尸会员；新客必须先有一单才算数。"),
    "客单": dict(
        text="让每单多买一点：客单价和加购率是主指标，等级门槛的作用是「再买一点就升级」。",
        kpi=("客单价", "加购率", "高客单订单占比"),
        focus="阶梯满赠 + 加购券：会员日改成「满 X 减 Y」，不要做全单折扣。",
        warn="全场折扣拉不动客单，只会把毛利让出去。"),
    "唤醒": dict(
        text="把沉睡会员叫回来：90 天未消费的召回率是主指标。",
        kpi=("沉睡会员数（90 天未消费）", "召回率", "召回后 30 天复购率"),
        focus="定向召回券：限时、限品类、只发给沉睡会员，别做全员大促。",
        warn="给所有人发大额券，等于给本来就会来的人发钱。"),
}
GOAL_ALIAS = {"复购率": "复购", "回头客": "复购", "留存": "复购", "新客": "拉新", "增长": "拉新",
              "客单价": "客单", "提客单": "客单", "沉睡": "唤醒", "召回": "唤醒"}

# 成长值 / 积分的获取规则（写成命令输出和文档共用一份）
EARN_ROWS = [
    ("消费（实付金额，扣除用券和配送费）", "1 元 = 1 成长值", "无上限，退款按原单扣回",
     "退款、退单按原单扣回；跨店重复下单人工抽查"),
    ("签到", "2", "每天 1 次", "同一手机号 + 同一设备每天只算一次"),
    ("评价", "20（带图 +10）", "每月 ≤4 次", "必须有对应订单，7 天内可评"),
    ("邀请好友", "100", "每月 ≤5 人", "被邀请人完成首单且未退款才发"),
    ("完善资料", "50", "一次性", "手机号已验证"),
    ("生日月消费", "双倍（只算消费部分）", "每年 1 次", "生日以资料为准，一年只能改一次"),
]
POINT_ROWS = [
    ("消费", "1 元 = 1 积分", "无上限，退款扣回", "同上"),
    ("签到", "2（连续 7 天额外 20）", "每天 1 次", "断签重算，不补签"),
    ("评价", "20（带图 +10）", "每月 ≤4 次", "同一订单只能评一次"),
    ("邀请", "100", "每月 ≤5 人", "被邀请人首单后发"),
    ("生日", "当天消费双倍", "每年 1 次", "—"),
    ("完善资料", "50", "一次性", "—"),
]
POINT_USE_ROWS = [
    ("积分抵现", "100 积分 = 1 元", "单笔最多抵订单 30%，且不超过毛利", "不找零、不提现、不转赠"),
    ("积分兑换", "券、周边、加购", "按库存，每月限量", "券有效期 30–90 天，过期不补"),
]

PARAMS = [
    ("等级数", "3–5 档，4 档最佳", "多一档多一套权益和一套运营动作；6 档以上客户记不住，员工也推不动"),
    ("顶级会员占比", "≤2%–3%", "超过 5% 就没有稀缺感，权益成本也压不住"),
    ("相邻档门槛倍率", "2–3 倍", "1.2 倍等于没分档；5 倍以上中间断层，金卡以下没人"),
    ("升级门槛", "≈ 8–12 个月消费", "低于 3 个月消费，两个月就满级，之后没有目标"),
    ("积分返利率", "1%–2%", "3% 以上基本是补贴，不是会员；不超过毛利率的 5%"),
    ("积分抵扣上限", "单笔 ≤30%，且不超过毛利", "防止 0 元单和刷单"),
    ("权益成本率", "≤15%，8%–12% 健康", "包含折扣、赠品、积分成本，不含固定的人员成本"),
    ("等级重算频率", "每年 1 月 1 日", "按月重算会让人天天掉级，投诉翻倍"),
    ("保级线", "= 升级线（100%）", "保级打折等于变相降门槛，等级很快通胀"),
    ("降级保护期", "90 天", "给召回留窗口，也给客服留解释的余地"),
    ("会员日", "每月 1 次，固定日期", "可预期才有仪式感，也方便排产和备货"),
]


# ---------- 小工具 ----------

def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:24] or "会员体系"


def money(v):
    return f"{v:,.0f}"


def nice(v):
    if v >= 5000:
        step = 500
    elif v >= 1000:
        step = 200
    elif v >= 200:
        step = 50
    else:
        step = 10
    return int(round(v / step) * step)


def get_industry(s):
    s = (s or "").strip()
    for k in INDUSTRIES:
        if s and (s in k or k in s):
            return k
    return DEFAULT_PROFILE


def get_goal(s):
    s = (s or "").strip()
    if s in GOALS:
        return s
    for k, v in GOAL_ALIAS.items():
        if s and (k in s or s in k):
            return v
    return "复购"


def levels_for(prof):
    base = prof["aov"] * prof["per_year"]
    th = [0, nice(base * 0.7), nice(base * 2), nice(base * 5)]
    for i in range(1, 4):
        if th[i] <= th[i - 1]:
            th[i] = th[i - 1] + max(10, nice(base * 0.5))
    return list(zip(LV_NAMES, th, SHARES))


def rights_for(prof, ind):
    aov, md = prof["aov"], prof["md"]
    per_day = min(12, max(1, int(round(prof["per_year"]))))
    per_svc = min(24, max(2, int(round(prof["per_year"] * 2))))
    disc = round(md * 10, 1)
    rows = [
        dict(name="生日礼券 ¥20", kind="价格", lv=0, cost=14.0, per=1, use=0.55,
             note="按面值 ×70% 核销率算成本；发券不发现金"),
        dict(name="专属卡面 + 称号 + 会员社群", kind="身份", lv=0, cost=3.0, per=1, use=1.0,
             note="成本极低、感知强，四档都要有，只是叫法不同"),
        dict(name=f"会员日 {disc:g} 折（每月 1 次）", kind="价格", lv=1, cost=round(aov * (1 - md), 1),
             per=per_day, use=0.30, note="固定入口的折扣，比常驻折扣可控得多"),
        dict(name=prof["service"], kind="服务", lv=1, cost=round(min(aov * 0.06, 30), 1),
             per=per_svc, use=0.25, note="低成本高感知，复购最有效的一类"),
        dict(name="转介绍：双方各 ¥50 券", kind="价格", lv=0, cost=30.0, per=1, use=0.15,
             note="只在新客首单后发放，防止互刷"),
        dict(name="免排队 / 预约优先", kind="服务", lv=2, cost=round(min(aov * 0.05, 12), 1),
             per=12, use=0.40, note="几乎不花钱，但高价值客户最在意"),
        dict(name="1v1 顾问 / 专属客服", kind="服务", lv=2, cost=round(min(max(aov * 0.3, 30), 120), 1),
             per=1, use=1.0, note="人力成本要真的算进去，不能当免费"),
        dict(name="新品 / 新课优先体验", kind="专属", lv=2, cost=round(min(max(aov * 0.25, 5), 60), 1),
             per=2, use=0.40, note="制造「别人还没有」的感觉"),
        dict(name="会员专场 / 闭门活动", kind="专属", lv=3, cost=25.0, per=2, use=0.40,
             note="一年 2 次足够，多了不稀罕"),
        dict(name="年度礼盒 / 年度消费报告", kind="身份", lv=3, cost=round(min(max(aov * 0.5, 20), 80), 1),
             per=1, use=0.90, note="年底一次，用来做传播和续费"),
    ]
    if prof.get("delivery"):
        rows.insert(8, dict(name="免费配送 / 包邮", kind="服务", lv=2, cost=6.0, per=12, use=0.30,
                            note="按单均配送成本算，别按平台标价"))
    if prof.get("renew"):
        rows.insert(4, dict(name="续费 / 二次购买 95 折", kind="价格", lv=1, cost=round(aov * 0.05, 1),
                            per=1, use=0.50, note="续费折扣比拉新折扣便宜得多"))
    return rows


def per_member_cost(rights, i, mult=1.0):
    return sum(r["cost"] * r["per"] * r["use"] * mult for r in rights if r["lv"] <= i)


def cost_model(prof, members, lvs, rights, mult=1.0):
    rows = []
    for i, (name, th, share) in enumerate(lvs):
        n = int(round(members * share))
        spend = prof["aov"] * prof["per_year"] * SPEND_MULT[i]
        gmv = n * spend
        margin = gmv * prof["gross"]
        pm = per_member_cost(rights, i, mult)
        rc, pc = n * pm, gmv * POINT_RATE
        rows.append(dict(name=name, n=n, spend=spend, gmv=gmv, margin=margin, per_member=pm,
                         rights=rc, points=pc, total=rc + pc,
                         rate=((rc + pc) / margin) if margin else 0.0))
    tot = {k: sum(r[k] for r in rows) for k in ("n", "gmv", "margin", "rights", "points", "total")}
    tot["rate"] = (tot["total"] / tot["margin"]) if tot["margin"] else 0.0
    return rows, tot


def rate_advice(rate):
    if rate <= 0.05:
        return "偏保守：同行业普遍能做到毛利的 8%–10%，现在还有加码空间——优先加服务类和专属类（成本固定、感知强），别加折扣。"
    if rate <= 0.12:
        return "健康：留了余量做活动和季节性加码。"
    if rate <= HEALTHY:
        return "接近上限：还能跑，但每次加权益前先算一遍，别再加折扣类。"
    return "超线：必须砍。先砍折扣类和低核销率的高价权益，服务类保留。"


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        s = self.d.sections[0]
        s.page_width, s.page_height = Cm(21), Cm(29.7)
        s.top_margin = s.bottom_margin = Cm(2.2)
        s.left_margin = s.right_margin = Cm(2.2)

    def run(self, p, text, size=10.5, font="宋体", bold=False, color=None):
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        r = p.add_run(text)
        r.font.name = "Times New Roman"
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r.font.size = Pt(size)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor(*color)
        return r

    def p(self, text="", size=10.5, font="宋体", bold=False, center=False, before=0, after=2, color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.35
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def h(self, text, size=13):
        from docx.shared import Pt
        q = self.d.add_paragraph(style="Heading 2")
        f = q.paragraph_format
        f.space_before, f.space_after = Pt(10), Pt(4)
        f.line_spacing = 1.2
        f.keep_with_next = True
        self.run(q, text, size, "黑体", True, (30, 30, 30))
        return q

    def table(self, head, rows, widths, size=9):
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
                self.run(c.paragraphs[0], "" if v is None else str(v), size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        from docx.oxml.ns import qn
        tblPr = t._tbl.tblPr
        tw = tblPr.find(qn("w:tblW"))
        if tw is None:
            from docx.oxml import OxmlElement
            tw = OxmlElement("w:tblW")
            tblPr.append(tw)
        tw.set(qn("w:type"), "dxa")
        tw.set(qn("w:w"), str(int(sum(widths) * 567)))  # cm → twips
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


# ---------- 方案内容 ----------

def build_plan(ind, goal_key, members, name=""):
    prof = INDUSTRIES[ind]
    lvs = levels_for(prof)
    rights = rights_for(prof, ind)
    rows, tot = cost_model(prof, members, lvs, rights)
    goal = GOALS[goal_key]
    r2, t2 = cost_model(prof, members, lvs, rights, mult=2.0)
    extra_points = tot["gmv"] * POINT_RATE  # 返利率翻倍多出来的部分

    title = f"{name or ''}会员体系方案".strip()
    sub = (f"行业：{ind}（客单价 ¥{prof['aov']:g}，年均 {prof['per_year']:g} 次，毛利率 {prof['gross'] * 100:g}%）"
           f"　目标：{goal_key}　会员基数：{members} 人")
    B = []

    B.append(("h", "一、现状与目标"))
    B.append(("p", f"行业判断：{prof['note']}"))
    B.append(("p", "现状（下面这组是估算，换成你自己的数再往下看）："))
    B.append(("bullets", [
        f"会员 {members} 人，其中近 90 天有消费的活跃会员约 {money(members * 0.3)} 人（30%）",
        "会员消费占比 45%，非会员 55%",
        "会员复购率（90 天内 ≥2 次）约 25%",
        f"客单价 ¥{prof['aov']:g}，毛利率 {prof['gross'] * 100:g}%",
    ]))
    B.append(("p", f"目标：{goal['text']}"))
    B.append(("bullets", [
        f"{goal['kpi'][0]}：现在按 25% 估，3 个月做到 35%",
        f"{goal['kpi'][1]}：现在约 {prof['per_year'] / 12:.1f} 次/月，做到 +0.5 次",
        f"{goal['kpi'][2]}：现在 45%，做到 55%",
    ]))
    B.append(("hint", "目标要能算：写清算什么、从哪个系统取数、现在多少、三个月后多少。「提升会员粘性」不是目标。"))
    B.append(("p", f"这个目标的取舍：{goal['focus']}"))
    B.append(("hint", goal["warn"]))

    B.append(("h", "二、会员等级设计（4 档）"))
    B.append(("p", "等级只看成长值（近 12 个月累计，每年 1 月 1 日重算）；积分不参与等级。"
                   "4 档是甜点：3 档升一级就到底，6 档以上客户记不住、运营也做不细。"))
    head = ["等级", "升级门槛（成长值）", "约等于消费", "保级条件", "降级规则", "预计占比"]
    trows = []
    keep_txt = ["不需要保级", f"近 12 个月 ≥{money(lvs[1][1])}", f"近 12 个月 ≥{money(lvs[2][1])}",
                f"近 12 个月 ≥{money(lvs[3][1])}"]
    down_txt = ["—", "未保级降为普通会员", "未保级降为银卡", "未保级降为金卡"]
    for i, (nm, th, sh) in enumerate(lvs):
        trows.append([nm, f"{money(th)}", f"≈ ¥{money(th)}", keep_txt[i], down_txt[i], f"{sh * 100:g}%"])
    B.append(("table", head, trows, [1.9, 3.0, 2.3, 3.3, 3.0, 2.2]))
    B.append(("hint", f"门槛怎么来的：年消费基准 = 客单价 ¥{prof['aov']:g} × 年均 {prof['per_year']:g} 次 ≈ "
                      f"¥{money(prof['aov'] * prof['per_year'])}；银卡取 0.7 倍、金卡 2 倍、黑卡 5 倍，相邻档保持 2–3 倍。"
                      "拿到真实消费分布后，按分位数重新定，别照抄。"))
    B.append(("p", "保级和降级规则："))
    B.append(("bullets", [
        "保级线 = 升级线，不打折。保级打折等于变相降门槛，两年后满街黑卡。",
        "统一在每年 1 月 1 日按近 12 个月成长值重算，一次降一档，不跳级降。",
        "给 90 天保护期：1 月 1 日降级，原等级权益保留到 3 月 31 日。",
        "降级前 30 天发提醒：「再消费 X 元可保级」——这是全年最好用的召回理由。",
        "注册不满 12 个月的新会员不降级，只看升级。",
        "黑卡不设名额上限，但每年人工复核：客诉、退款率高的转回金卡。",
    ]))

    B.append(("h", "三、权益矩阵"))
    B.append(("p", "权益分四类，四类都要有：价格（让利）、服务（省时间省事）、专属（别人没有）、身份（被认出来）。"
                   "折扣类成本随 GMV 线性涨，服务类成本固定、感知还更强——预算有限就先做服务。"
                   f"本行业侧重：{prof['focus']}。"))
    head = ["权益", "类型", "普通", "银", "金", "黑", "单次成本", "年次数", "设计意图"]
    trows = []
    for r in rights:
        trows.append([r["name"], r["kind"]] + ["√" if r["lv"] <= i else "—" for i in range(4)]
                     + [f"¥{r['cost']:g}", str(r["per"]), r["note"]])
    trows.append(["积分抵现（100 积分 = 1 元）", "价格", "√", "√", "√", "√", "—", "—", "单列在成本测算，按 GMV 1% 计"])
    B.append(("table", head, trows, [3.1, 1.1, 1.05, 1.05, 1.05, 1.05, 1.7, 1.4, 4.2]))
    B.append(("hint", "单次成本按「实际核销」估，不是面值：¥20 券按 70% 核销算 ¥14。使用率没有历史数据就从 30% 起估，"
                      "上线后按季度用真实核销率替换。"))
    B.append(("p", f"每人每年的权益成本：普通 ¥{rows[0]['per_member']:.0f}、银卡 ¥{rows[1]['per_member']:.0f}、"
                   f"金卡 ¥{rows[2]['per_member']:.0f}、黑卡 ¥{rows[3]['per_member']:.0f}。"
                   f"全量 {members} 人合计约 ¥{money(tot['rights'])}，加积分成本 ¥{money(tot['points'])}，"
                   f"合计 ¥{money(tot['total'])}。"))

    B.append(("h", "四、成长值与积分规则"))
    B.append(("p", "两条线分开：成长值管等级（只增不减，年底重算），积分管抵扣和兑换（会消耗）。"
                   "混在一起，客户永远算不清自己为什么没升级，客服也解释不清。"))
    B.append(("p", "成长值（不消耗，只决定等级）", 11, "黑体", True, 6))
    B.append(("table", ["行为", "成长值", "频次 / 上限", "防刷"],
              [list(x) for x in EARN_ROWS], [5.0, 3.0, 3.4, 5.2]))
    B.append(("p", "积分（会消耗，用来抵现和兑换）", 11, "黑体", True, 6))
    B.append(("table", ["行为", "积分", "频次 / 上限", "防刷"],
              [list(x) for x in POINT_ROWS], [5.0, 3.6, 3.0, 5.0]))
    B.append(("table", ["消耗方式", "比例", "上限", "限制"],
              [list(x) for x in POINT_USE_ROWS], [3.4, 3.6, 4.6, 5.0]))
    B.append(("p", "三个公式（换行业直接套）：", 11, "黑体", True, 6))
    B.append(("bullets", [
        "积分返利率 = 每元获得的积分 ÷ 每积分抵扣所需积分。1 元 1 分、100 分抵 1 元 = 1%；如果 1 元 10 分，就是 10%，基本是在补贴。",
        f"权益成本率 =（权益成本 + 积分成本）÷ 毛利。本方案 {tot['rate'] * 100:.1f}%，建议上限 {HEALTHY * 100:g}%。",
        f"升级门槛 = 客单价 × 年均购买次数 × 系数（银 0.7、金 2、黑 5）= "
        f"{money(lvs[1][1])} / {money(lvs[2][1])} / {money(lvs[3][1])} 成长值。",
    ]))
    B.append(("p", "有效期和清零：", 11, "黑体", True, 6))
    B.append(("bullets", [
        "积分：当年获得，次年 12 月 31 日 24:00 清零（约 12–24 个月）。清零前 30 天、7 天各提醒一次，别偷偷抹掉。",
        "成长值：滚动 12 个月，每年 1 月 1 日随等级一起重算，不单独清零。",
        "券：按券面有效期，过期作废、不补发；兑换的券 30–90 天有效。",
    ]))
    B.append(("p", "防刷（上线前必须写进系统，不能靠人工盯）：", 11, "黑体", True, 6))
    B.append(("bullets", [
        "一个人一个会员身份：手机号 + 微信 unionid 双绑定，同设备同手机号去重。",
        "退货、退款按原单扣回积分和成长值；扣成负数就冻结到下一单补齐。",
        "签到、评价、邀请都设每日/每月上限；邀请必须被邀请人完成首单才发。",
        "单日积分异常（比如一天进账超过 2000 分）进人工审核队列。",
        "积分不可提现、不可转赠、不可开票；抵现部分不参与积分获取。",
        "员工代下单的会员单单独标记，不计入邀请奖励。",
    ]))

    B.append(("h", f"五、成本测算（{members} 名会员）"))
    B.append(("p", f"口径：人数 = 会员数 × 预计占比；人均年消费 = 客单价 × 年均次数 × 档位系数；"
                   f"毛利 = GMV × 毛利率 {prof['gross'] * 100:g}%；权益成本 = 人数 × 每人每年权益成本；"
                   "积分成本 = GMV × 1%。不含人员工资和系统费用。"))
    head = ["档位", "人数", "人均年消费", "GMV", "毛利", "权益成本", "积分成本", "合计", "成本率"]
    trows = [[r["name"], money(r["n"]), money(r["spend"]), money(r["gmv"]), money(r["margin"]),
              money(r["rights"]), money(r["points"]), money(r["total"]), f"{r['rate'] * 100:.1f}%"] for r in rows]
    trows.append(["合计", money(tot["n"]), "—", money(tot["gmv"]), money(tot["margin"]),
                  money(tot["rights"]), money(tot["points"]), money(tot["total"]), f"{tot['rate'] * 100:.1f}%"])
    B.append(("table", head, trows, [1.8, 1.3, 2.0, 2.0, 2.0, 1.9, 1.8, 1.6, 1.5]))
    B.append(("p", f"结论：权益成本率 {tot['rate'] * 100:.1f}%（＝ (权益 {money(tot['rights'])} + 积分 "
                   f"{money(tot['points'])}) ÷ 毛利 {money(tot['margin'])}），健康线 ≤15%。{rate_advice(tot['rate'])}"))
    B.append(("p", "敏感度（这三个数是会上最容易被问的）："))
    B.append(("bullets", [
        f"权益使用率整体翻倍：成本率从 {tot['rate'] * 100:.1f}% 升到 {t2['rate'] * 100:.1f}%，"
        f"多花 ¥{money(t2['total'] - tot['total'])}。所以每个权益都要设年上限。",
        f"积分返利率从 1% 提到 2%：多花 ¥{money(extra_points)}，成本率升到 "
        f"{((t2['rights'] + tot['points'] * 2) / tot['margin']) * 100:.1f}%。",
        "会员数翻倍：成本率基本不变（按比例放大），但人力成本不按比例，实际更省。",
    ]))
    B.append(("hint", "成本测算的 Excel 版本里改人数、毛利率、核销率会自动重算：在技能目录跑 sheet，出 会员规则表.xlsx。"))

    B.append(("h", "六、上线步骤（12 周）"))
    B.append(("table", ["时间", "做什么", "交付物"], [
        ["第 1–2 周", "定目标和口径（复购率、会员销售占比、成本率上限）；拉近 12 个月消费分布，看真实分档线在哪", "目标表、消费分布表"],
        ["第 3–4 周", "定等级、权益和成本，用成本表算一遍；确认系统能配（POS / 小程序 / 企微）", "等级表、权益表、成本测算"],
        ["第 5–6 周", "配置系统；定老客迁移规则（按近 12 个月消费定级 + 90 天保护期）；写客服话术和 FAQ", "配置单、迁移名单、话术"],
        ["第 7–8 周", "小范围灰度：1 家店或 1 个社群跑 2 周，看核销率、成本和投诉", "灰度复盘"],
        ["第 9–12 周", "全量上线；配会员日、生日礼、沉睡召回；建月度看板（新增、活跃、等级分布、成本率、积分余额）", "上线通知、看板"],
    ], [2.2, 9.2, 4.8]))
    B.append(("p", f"上线节奏的重点：先让「{goal['kpi'][0]}」能在看板上看到，再谈加权益。数据跑不出来，方案没法迭代。"))

    B.append(("h", "七、风险与对策"))
    B.append(("table", ["风险", "表现", "对策"], [
        ["权益成本超预算", "使用率估低了，实际核销翻倍", "每个权益设年上限；每季度看成本率，超 15% 先砍折扣类，服务类保留"],
        ["积分变成负债", "积分越积越多、集中兑付", "设有效期 + 单笔抵扣上限；每季度披露积分余额，超年毛利 3% 就收紧获取"],
        ["老客投诉降级", "老客历史消费没算进等级", "上线时按近 12 个月消费一次性定级，给 90 天保护期，降级前 30 天提醒"],
        ["员工不推", "只考核办卡量，不考核复购", "会员注册率、会员复购率写进店长考核；提成按会员消费算"],
        ["系统撑不住", "手工登记、积分对不上", "先做最小闭环（手机号识别 + 积分 + 等级），别一上来做 App"],
        ["合规风险", "储值卡、抽奖、预付卡", "单用途预付卡按当地要求备案；抽奖写清规则和开奖方式，别用「必中」"],
        ["折扣伤价格体系", "会员价比促销价还低", "权益以服务为主；折扣只留一个固定入口（会员日）"],
        [f"行业特有：{ind}", prof["risk"], "上线前先在灰度店验证一轮，再全量"],
    ], [2.8, 5.4, 8.0]))

    B.append(("h", "八、上线前自查"))
    B.append(("bullets", [
        f"等级逐档递增（{' / '.join(money(x[1]) for x in lvs)}），最多 5 档。",
        "升级门槛不低于 8 个月消费，不能两个月就满级。",
        "价格、服务、专属、身份四类权益都有，不是只打折。",
        f"权益成本率 {tot['rate'] * 100:.1f}% ≤ 15%，且每个权益有年上限。",
        "积分返利率 ≤2%，有有效期、有单笔抵扣上限、有防刷规则。",
        "成长值和积分分开写：哪个消耗、哪个不消耗。",
        "降级规则、保级线、90 天保护期写清楚了。",
        "老客迁移规则写了（按近 12 个月消费定级）。",
        "退款、退货怎么扣积分和成长值写了。",
        "谁负责、多久复盘一次写了。",
    ]))
    B.append(("p", "常见错误（这几条在本技能的 check 里会被直接指出来）：", 11, "黑体", True, 6))
    B.append(("bullets", COMMON_MISTAKES))
    B.append(("hint", "本方案由本机脚本按行业参数生成，数字是可改的起点，不是结论；发出去前用真实消费分布替换估算值。"))
    return title, sub, B


COMMON_MISTAKES = [
    "等级太多：6 档以上客户记不住，每档都要配权益和话术，最后只有前两档在运行。4 档够。",
    "升级太容易：门槛低于 3 个月消费，两个月满级，之后没有目标，等级形同虚设。",
    "只升不降：没有保级和降级，两年后黑卡满地，真高价值客户没有优越感，权益成本也收不住。",
    "权益成本失控：把全场折扣当会员权益，卖一单亏一单；折扣类权益成本随销售额线性涨。",
    "权益同质：四档只差折扣比例，没有服务、专属、身份；客户感知不到「升上去有什么用」。",
    "积分通胀：1 元 10 分、100 分抵 1 元 = 10% 返利，比毛利还高；再没有有效期，积分就是负债。",
    "成长值和积分混用：抵现抵掉了成长值，客户不知道为什么降级；两条线必须分开。",
    "没写有效期和降级：客服天天吵，最后靠「特批」解决，规则等于没有。",
    "只看发卡量不看活跃：发十万张卡八万沉睡，等于没做；主指标要看活跃和复购。",
]


# ---------- 渲染 ----------

def render_docx(title, sub, blocks, out):
    d = Doc()
    d.p(title, 20, "黑体", True, center=True, after=4)
    d.p(sub, 9.5, center=True, color=(110, 110, 110), after=10)
    for b in blocks:
        if b[0] == "h":
            d.h(b[1])
        elif b[0] == "p":
            if len(b) > 3:
                d.p(b[1], b[2], b[3], b[4], before=b[5] if len(b) > 5 else 0)
            else:
                d.p(b[1])
        elif b[0] == "hint":
            d.hint(b[1])
        elif b[0] == "table":
            d.table(b[1], b[2], b[3])
        elif b[0] == "bullets":
            for t in b[1]:
                d.p("· " + t, after=1)
    d.save(out)


def render_md(title, sub, blocks):
    lines = [f"# {title}", "", sub, ""]
    for b in blocks:
        if b[0] == "h":
            lines += [f"## {b[1]}", ""]
        elif b[0] == "p":
            lines += [b[1], ""]
        elif b[0] == "hint":
            lines += [f"> {b[1]}", ""]
        elif b[0] == "bullets":
            lines += [f"- {t}" for t in b[1]] + [""]
        elif b[0] == "table":
            head, rows = b[1], b[2]
            lines.append("| " + " | ".join(head) + " |")
            lines.append("|" + "|".join(["---"] * len(head)) + "|")
            for r in rows:
                lines.append("| " + " | ".join(str(x) for x in r) + " |")
            lines.append("")
    return "\n".join(lines)


# ---------- 命令 ----------

def cmd_levels(a):
    ind = get_industry(getattr(a, "industry", None))
    prof = INDUSTRIES[ind]
    lvs = levels_for(prof)
    base = prof["aov"] * prof["per_year"]
    print(f"四档等级模板（按「{ind}」参数：客单价 ¥{prof['aov']:g}、年均 {prof['per_year']:g} 次、"
          f"毛利率 {prof['gross'] * 100:g}%，年消费基准 ¥{money(base)}）\n")
    meta = [
        ("普通会员", "注册即入，占大头；不设门槛",
         "—（没有可降的）", "价格（小额券）、身份（卡面、称号）",
         "入会礼（首单后再发，别进门就送）、生日券、积分、社群入口。不要给常驻折扣。"),
        ("银卡", f"近 12 个月成长值满 0.7 倍年消费（约 {lvs[1][1] / prof['aov']:.0f} 次消费，"
                 f"按客单价 ¥{prof['aov']:g} 算）",
         "未保级降为普通会员", f"价格（会员日折扣）、服务（{prof['service']}）",
         "固定日期的会员日、低成本高感知的服务类权益——复购就靠这一类。"),
        ("金卡", f"近 12 个月满 2 倍年消费（约 {lvs[2][1] / prof['aov']:.0f} 次消费）",
         "未保级降为银卡", "服务（免排队、专属客服）、专属（新品优先）",
         "省时间的权益比省钱更值钱：免排队、优先预约、1v1 顾问、新品先试。"),
        ("黑卡", f"近 12 个月满 5 倍年消费（约 {lvs[3][1] / prof['aov']:.0f} 次消费），或年度消费额前 2%",
         "未保级降为金卡", "身份（年度礼盒、专属活动、被认出来）",
         "稀缺感和被对待的感觉：闭门活动、年度礼盒、主理人见面。别再给折扣。"),
    ]
    for i, (nm, up, down, kinds, give) in enumerate(meta):
        print(f"■ {nm}（预计占比 {SHARES[i] * 100:g}%，门槛 {money(lvs[i][1])} 成长值 ≈ ¥{money(lvs[i][1])}）")
        print(f"   升级：{up}")
        print(f"   保级：{'不需要保级' if i == 0 else f'近 12 个月 ≥{money(lvs[i][1])} 成长值，保级线 = 升级线'}")
        print(f"   降级：{down}；每年 1 月 1 日重算，一次降一档，给 90 天保护期")
        print(f"   权益类型：{kinds}")
        print(f"   具体给什么：{give}")
        print()
    print("门槛怎么定：银卡 0.7 倍、金卡 2 倍、黑卡 5 倍年消费，相邻档 2–3 倍；"
          "黑卡占比控制在 2%–3%，超过 5% 就没有稀缺感。")
    print(f"本行业侧重：{prof['focus']}。{prof['note']}\n")
    print("常见错误：")
    for i, idx in enumerate((0, 1, 3), 1):
        print(f" {i}. {COMMON_MISTAKES[idx]}")
    print("\n换行业看具体数字：brief --industry 咖啡；要规则表和成本测算：sheet。")
    return 0


def cmd_rules(a):
    print("成长值和积分的规则模板（成长值管等级，积分管抵扣；两条线分开）\n")
    print("一、成长值（只增不减，年底重算，不消耗、不兑换）")
    print("   消费：1 元 = 1 成长值（按实付，扣掉用券和配送费）")
    print("   签到 +2 / 天；评价 +20（带图 +10）；邀请 +100；完善资料 +50；生日月消费双倍")
    print("   上限：签到 1 次/天、评价 4 次/月、邀请 5 人/月")
    print("   退款按原单扣回；扣成负数冻结到下一单补齐")
    print("   等级每年 1 月 1 日按近 12 个月成长值重算，一次降一档，给 90 天保护期\n")
    print("二、积分（会消耗，用来抵现和兑换）")
    print("   获得：消费 1 元 = 1 积分；签到 +2（连续 7 天额外 20）；评价 +20（带图 +10）；邀请 +100")
    print("   消耗：100 积分抵 1 元，单笔最多抵订单 30% 且不超过毛利；也可兑换券、周边、加购")
    print("   有效期：当年获得，次年 12 月 31 日 24:00 清零；清零前 30 天、7 天各提醒一次")
    print("   限制：不提现、不转赠、不开票；用积分抵掉的部分不再产生积分\n")
    print("三、公式（换行业直接套）")
    print("   积分返利率 = 每元获得积分 ÷ 每积分抵扣所需积分")
    print("       1 元 1 分 / 100 分抵 1 元 = 1%（健康 1%–2%，超过 3% 就是补贴）")
    print("   权益成本率 =（权益成本 + 积分成本）÷ 毛利（上限 15%，8%–12% 健康）")
    print("   升级门槛 = 客单价 × 年均购买次数 × 系数（银 0.7、金 2、黑 5）")
    print("   每会员年权益成本 = Σ 单次成本 × 年次数 × 核销率（按档位累加）\n")
    print("四、参数建议")
    for k, v, why in PARAMS:
        print(f"   {k}：{v}　—— {why}")
    print("\n五、防刷（写进系统，不靠人工盯）")
    for t in ["手机号 + 微信 unionid 双绑定，同设备同手机号去重",
              "签到、评价、邀请都设每日/每月上限；邀请必须被邀请人完成首单",
              "单日积分进账超过 2000 分进人工审核队列",
              "退款按原单扣回，扣成负数冻结到补齐",
              "员工代下单的会员单单独标记，不计入邀请奖励",
              "每周抽检 10 笔大额积分，看是否同一地址、同一设备"]:
        print(f"   · {t}")
    print("\n六、常见错误")
    for t in COMMON_MISTAKES[3:8]:
        print(f"   · {t}")
    print("\n出方案：brief --industry 咖啡 --goal 复购；出表格：sheet；查已有方案：check 方案.docx")
    return 0


def cmd_brief(a):
    ind = get_industry(a.industry)
    goal = get_goal(a.goal)
    members = a.members
    if members <= 0:
        raise hk.UserError("会员数要大于 0，比如 --members 5000")
    if members > 5000000:
        raise hk.UserError("会员数写得太大了，先按实际会员基数估")
    title, sub, blocks = build_plan(ind, goal, members, a.name or "")
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".docx") if a.out
                      else Path.cwd() / f"会员体系方案{('_' + safe(a.name)) if a.name else ''}.docx")
    render_docx(title, sub, blocks, out)
    prof = INDUSTRIES[ind]
    lvs = levels_for(prof)
    rights = rights_for(prof, ind)
    rows, tot = cost_model(prof, members, lvs, rights)
    print(f"【{ind} · {goal} · {members} 名会员】")
    print("等级门槛（成长值）：" + " / ".join(f"{n} {money(t)}" for n, t, _ in lvs))
    print(f"权益成本率：{tot['rate'] * 100:.1f}%（健康线 ≤{HEALTHY * 100:g}%）{rate_advice(tot['rate'])}")
    print(f"年权益 + 积分成本：¥{money(tot['total'])}（毛利 ¥{money(tot['margin'])}）")
    print(f"已存：{out}")
    print(f"再跑：check {out.name}　表格：sheet")
    return 0


def cmd_sheet(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment

    ind = get_industry(a.industry)
    prof = INDUSTRIES[ind]
    members = a.members if getattr(a, "members", None) else 5000
    lvs = levels_for(prof)
    rights = rights_for(prof, ind)
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".xlsx") if a.out
                      else Path.cwd() / "会员规则表.xlsx")

    wb = Workbook()
    head_font, head_fill = Font(bold=True), PatternFill("solid", fgColor="DCE6F1")
    input_fill = PatternFill("solid", fgColor="FFF2CC")

    def sheet(ws, head, widths, rows):
        ws.append(head)
        for c in ws[1]:
            c.font, c.fill = head_font, head_fill
            c.alignment = Alignment(horizontal="center", vertical="center")
        for r in rows:
            ws.append(r)
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[chr(64 + i)].width = w
        ws.freeze_panes = "A2"

    # 1 等级表
    ws1 = wb.active
    ws1.title = "等级表"
    head = ["等级", "升级门槛（成长值）", "约等于消费（元）", "保级条件", "降级规则", "预计占比", "预计人数"]
    rows = []
    for i, (nm, th, sh) in enumerate(lvs):
        rows.append([nm, th, th,
                     "不需要保级" if i == 0 else f"近 12 个月 ≥{th}",
                     "—" if i == 0 else f"未保级降为{lvs[i - 1][0]}", sh, None])
    sheet(ws1, head, [12, 20, 20, 20, 22, 12, 12], rows)
    for r in range(2, 6):
        ws1[f"G{r}"] = f"=ROUND($B$8*F{r},0)"
        ws1[f"C{r}"] = f"=B{r}"
        ws1[f"F{r}"].number_format = "0.0%"
    ws1["A8"], ws1["B8"] = "会员总数", members
    ws1["B8"].fill = input_fill
    ws1["A8"].font = Font(bold=True)
    ws1["A10"] = "改黄色格子里的会员总数，预计人数会自动重算；门槛和占比也可以直接改，成本测算会跟着变。"

    # 2 权益表
    ws2 = wb.create_sheet("权益表")
    head = ["权益", "类型", "单次成本（元）", "普通", "银卡", "金卡", "黑卡", "年次数上限", "核销率",
            "每人每年-普通", "每人每年-银卡", "每人每年-金卡", "每人每年-黑卡"]
    rows = []
    for r in rights:
        rows.append([r["name"], r["kind"], r["cost"]] + [1 if r["lv"] <= i else 0 for i in range(4)]
                    + [r["per"], r["use"], None, None, None, None])
    n = len(rows) + 1
    sheet(ws2, head, [30, 8, 12, 7, 7, 7, 7, 11, 9, 15, 15, 15, 15], rows)
    for r in range(2, n + 1):
        for col, lv in zip("JKLM", "DEFG"):
            ws2[f"{col}{r}"] = f"=ROUND($C{r}*{lv}{r}*$H{r}*$I{r},2)"
        for c in ("I",):
            ws2[f"{c}{r}"].number_format = "0%"
    ws2[f"A{n + 1}"] = "合计（每人每年）"
    ws2[f"A{n + 1}"].font = Font(bold=True)
    for col in "JKLM":
        ws2[f"{col}{n + 1}"] = f"=SUM({col}2:{col}{n})"
        ws2[f"{col}{n + 1}"].font = Font(bold=True)
    ws2[f"A{n + 3}"] = "成本按「实际核销」估：¥20 券按 70% 核销算 ¥14。核销率没有历史数据就从 30% 起估，上线后按季度替换成真实值。"

    # 3 积分规则
    ws3 = wb.create_sheet("积分规则")
    ws3["A1"], ws3["B1"], ws3["C1"] = "项目", "数值 / 规则", "说明"
    for c in ws3[1]:
        c.font, c.fill = head_font, head_fill
    data = [("每消费 1 元获得积分", 1, "按实付金额，扣掉用券和配送费"),
            ("每积分抵扣金额（元）", 0.01, "100 积分抵 1 元"),
            ("积分返利率", "=B2*B3", "每元获得积分 × 每积分价值；健康 1%–2%，超 3% 是补贴"),
            ("积分抵现上限", 0.3, "单笔最多抵订单 30%，且不超过毛利"),
            ("积分有效期", "次年 12 月 31 日清零", "当年获得，次年年底清零；提前 30 天、7 天提醒"),
            ("单日获得上限", 2000, "超过进人工审核队列"),
            ("单笔抵扣是否产生新积分", "否", "抵掉的部分不再积分")]
    for r in data:
        ws3.append(list(r))
    ws3["B4"].number_format, ws3["B5"].number_format = "0.00%", "0%"
    ws3.append([])
    ws3.append(["行为", "获得", "每日/每月上限", "防刷"])
    for c in ws3[ws3.max_row]:
        c.font, c.fill = head_font, head_fill
    for r in EARN_ROWS:
        ws3.append(["成长值·" + r[0], r[1], r[2], r[3]])
    for r in POINT_ROWS:
        ws3.append(["积分·" + r[0], r[1], r[2], r[3]])
    for i, w in enumerate([26, 18, 26, 40], 1):
        ws3.column_dimensions[chr(64 + i)].width = w

    # 4 成本测算
    ws4 = wb.create_sheet("成本测算")
    head = ["档位", "人数", "人均年消费", "GMV", "毛利", "权益成本", "积分成本", "合计", "成本率"]
    ws4.append(head)
    for c in ws4[1]:
        c.font, c.fill = head_font, head_fill
        c.alignment = Alignment(horizontal="center")
    for i, (nm, th, sh) in enumerate(lvs):
        r = i + 2
        ws4.append([nm, None, round(prof["aov"] * prof["per_year"] * SPEND_MULT[i]),
                    None, None, None, None, None, None])
        ws4[f"B{r}"] = f"=等级表!G{r}"
        ws4[f"D{r}"] = f"=B{r}*C{r}"
        ws4[f"E{r}"] = f"=D{r}*$B$12"
        ws4[f"F{r}"] = f"=B{r}*权益表!{'JKLM'[i]}${n + 1}"
        ws4[f"G{r}"] = f"=D{r}*$B$13"
        ws4[f"H{r}"] = f"=F{r}+G{r}"
        ws4[f"I{r}"] = f"=IF(E{r}=0,0,H{r}/E{r})"
        ws4[f"I{r}"].number_format = "0.0%"
        for col in "BCDEFGH":
            ws4[f"{col}{r}"].number_format = "#,##0"
    ws4.append(["合计"] + [None] * 8)
    for col in "BDEFGH":
        ws4[f"{col}6"] = f"=SUM({col}2:{col}5)"
        ws4[f"{col}6"].number_format = "#,##0"
    ws4["I6"] = "=IF(E6=0,0,H6/E6)"
    ws4["I6"].number_format = "0.0%"
    for c in ws4[6]:
        c.font = Font(bold=True)
    ws4["A8"] = "参数"
    ws4["A8"].font, ws4["A8"].fill = head_font, head_fill
    params = [("行业", ind, ""), ("客单价（元）", prof["aov"], "改这里，权益成本会跟着变"),
              ("年均购买次数", prof["per_year"], ""), ("毛利率", prof["gross"], "毛利 = GMV × 毛利率"),
              ("积分返利率", "=积分规则!B4", "改积分规则表里的获取和抵扣比例"),
              ("健康线", HEALTHY, "成本率超过这行要砍权益")]
    for i, (k, v, note) in enumerate(params):
        r = 9 + i
        ws4[f"A{r}"], ws4[f"B{r}"], ws4[f"C{r}"] = k, v, note
    # 复用固定引用：B12 毛利率、B13 积分返利率
    ws4["B12"].number_format, ws4["B13"].number_format, ws4["B14"].number_format = "0%", "0.00%", "0%"
    ws4["B12"].fill = ws4["B13"].fill = input_fill
    for i, w in enumerate([14, 12, 14, 16, 16, 13, 12, 13, 10], 1):
        ws4.column_dimensions[chr(64 + i)].width = w
    ws4["A16"] = "成本率 =（权益成本 + 积分成本）÷ 毛利；不含人员工资和系统费用。改黄色格子会自动重算。"
    wb.save(str(out))
    rows, tot = cost_model(prof, members, lvs, rights)
    print(f"已存：{out}")
    print("四个 sheet：等级表 / 权益表 / 积分规则 / 成本测算（带公式，改黄色格子自动重算）")
    print(f"当前参数：{ind}，会员 {members} 人，成本率 {tot['rate'] * 100:.1f}%")
    return 0


# ---------- 检查 ----------

def parse_tables(lines):
    tables, cur = [], []
    for ln in lines:
        s = ln.strip()
        if s.startswith("|"):
            cells = [c.strip() for c in s.strip("|").split("|")]
            if cells and all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c):
                continue
            cur.append(cells)
        else:
            if cur:
                tables.append(cur)
                cur = []
    if cur:
        tables.append(cur)
    return tables


def cell_number(cell):
    s = cell.strip()
    m = re.fullmatch(r"(\d[\d,]*)\s*(?:成长值|分|元)?", s)
    if m:
        return int(m.group(1).replace(",", ""))
    m = re.search(r"(?:满|≥|>|达到|达)\s*(\d[\d,]{1,})\s*(?:成长值|分|元)?", s)
    if m:
        return int(m.group(1).replace(",", ""))
    return None


def cmd_check(a):
    if a.file:
        f = hk.need_file(a.file, ".md", ".docx", ".txt")
        text = hk.read_text(f)
        src = f.name
    elif a.text:
        text = a.text
        src = "命令行文本"
    else:
        raise hk.UserError("给一个文件：check 方案.md 或 check 方案.docx；或者用 --text \"方案内容\"")
    lines = text.splitlines()
    issues = []

    # 1. 等级表：门槛递增、档位数量
    tables = parse_tables(lines)
    lvt = None
    for t in tables:
        j = " ".join(t[0]) if t else ""
        if "等级" in j and ("升级" in j or "门槛" in j):
            lvt = t
            break
    if not lvt:
        issues.append(("⚠", "没找到等级表（表头要有「等级」和「升级/门槛」）",
                       "补一张表：等级 | 升级门槛 | 保级 | 降级 | 占比。没有这张表，等级规则就只活在口头。"))
    else:
        rows = [r for r in lvt[1:] if r and r[0]]
        nums = []
        for r in rows:
            v = next((cell_number(c) for c in r[1:] if cell_number(c) is not None), None)
            nums.append([r[0], v])
        if len(rows) > 6:
            issues.append(("✘", f"等级太多：{len(rows)} 档",
                           "砍到 4 档（普通/银/金/黑）。6 档以上客户记不住，每档都要配权益和话术，"
                           "最后只有前两档真的在跑。"))
        elif len(rows) == 6:
            issues.append(("⚠", "等级太多：6 档（建议压到 4 档）",
                           "合并中间档：把「权益几乎一样」的两档并掉，或者删掉没有专属权益的一档。"))
        got = [(n, v) for n, v in nums if v is not None]
        bad = [(got[i - 1], got[i]) for i in range(1, len(got)) if got[i][1] <= got[i - 1][1]]
        if bad:
            p, q = bad[0]
            issues.append(("✘", f"等级门槛没有递增：{p[0]} {money(p[1])} → {q[0]} {money(q[1])}",
                           f"门槛必须逐档往上走，{q[0]} 要高于 {p[0]}；建议相邻档 2–3 倍，"
                           "比如 0 / 1000 / 3000 / 7500。倒挂会让客户在低档就「满级」，高档永远没人。"))
        elif len(got) >= 3:
            ratios = [got[i][1] / got[i - 1][1] for i in range(1, len(got)) if got[i - 1][1] > 0]
            if ratios and max(ratios) > 5:
                issues.append(("⚠", f"相邻档门槛差距太大（最大 {max(ratios):.1f} 倍）",
                               "中间会断层：低档客户看不到升级希望。压到 2–3 倍，或中间补一档。"))
            if ratios and min(ratios) < 1.3:
                issues.append(("⚠", f"相邻档门槛差距太小（最小 {min(ratios):.1f} 倍）",
                               "等于没分档，两档客户被当成同一批人。拉开到 2 倍以上。"))
        if got and got[1][1] < 300:
            issues.append(("⚠", f"{got[1][0]} 的门槛只有 {money(got[1][1])}",
                           "门槛太低，一两次消费就升到顶。至少按 8–12 个月消费定，参考「客单价 × 年均次数 × 0.7」。"))

    # 2. 权益成本
    gm = None
    m = re.search(r"毛利率[^\d%]{0,8}(\d+(?:\.\d+)?)\s*%", text)
    if m:
        gm = float(m.group(1))
    else:
        issues.append(("⚠", "没写毛利率", "成本算不出来。补一句「毛利率 X%」，后面所有测算都靠它。"))

    dis = []
    for d in re.finditer(r"(\d{1,2}(?:\.\d)?)\s*折", text):
        x = float(d.group(1))
        if x >= 10:
            x /= 10
        if 1 <= x < 10:
            dis.append((d.group(0), (10 - x) * 10))
    if dis:
        worst = max(dis, key=lambda t: t[1])
        if gm and worst[1] > gm * 0.6:
            issues.append(("✘", f"折扣性权益过重：{worst[0]} 等于让利 {worst[1]:g}%，"
                                 f"毛利率只有 {gm:g}%",
                           f"让利不能超过毛利率的一半。改成「满 X 减 Y」或只在会员日给，"
                           f"或者把折扣换成服务类权益（免费升杯、免排队、优先预约）。"))
        elif gm and worst[1] > gm * 0.35:
            issues.append(("⚠", f"折扣偏重：{worst[0]} 让利 {worst[1]:g}%（毛利率 {gm:g}%）",
                           "只在固定入口（会员日/指定品类）给，别做常驻全场折扣。"))

    rate = None
    m = re.search(r"成本率[^\d%]{0,10}(\d+(?:\.\d+)?)\s*%", text)
    if m:
        rate = float(m.group(1))
    if rate is not None:
        if rate > 20:
            issues.append(("✘", f"权益成本率 {rate:g}%，已超过毛利的两成",
                           "先砍折扣类和高价低核销的权益（礼盒、专场），服务类保留；"
                           "每个权益设年上限，季度复盘一次。"))
        elif rate > HEALTHY * 100:
            issues.append(("⚠", f"权益成本率 {rate:g}%，超过健康线 {HEALTHY * 100:g}%",
                           "还能跑，但每次加权益前先重算；优先加低成本的服利（免排队、优先预约）。"))
    else:
        issues.append(("⚠", "没写成本测算（权益成本率）",
                       "按「人数 × 每人每年权益成本 + GMV × 积分返利率」算一遍，和毛利比。"
                       "没有这个数，权益就是拍脑袋发的。"))

    # 3. 积分
    earn = None
    m = re.search(r"1\s*元\s*(?:得|送|获|积|累计|奖励|=|＝|:|：|→)?\s*(\d+(?:\.\d+)?)\s*积分", text)
    if m:
        earn = float(m.group(1))
    red = None
    m = re.search(r"(\d+)\s*积分\s*(?:抵|兑|换|可抵|=|＝|:|：)?\s*(\d+(?:\.\d+)?)\s*元", text)
    if m:
        red = float(m.group(1)) / float(m.group(2))
    if earn and red:
        pr = earn / red
        if pr > 0.03:
            issues.append(("✘", f"积分返利率 {pr * 100:.1f}%（{earn:g} 积分/元，{red:g} 积分抵 1 元）",
                           "这已经是在补贴，不是在经营会员。降到 1%–2%：1 元 1 积分、100 积分抵 1 元，"
                           "或 1 元 2 积分、200 积分抵 1 元。"))
        elif pr > 0.02:
            issues.append(("⚠", f"积分返利率 {pr * 100:.1f}% 偏高",
                           "建议压到 1%–2%；把省下来的钱放到服务类权益上，感知更强、成本更可控。"))
    elif "积分" in text:
        issues.append(("⚠", "没写清积分怎么算（每元得多少分、多少分抵 1 元）",
                       "写成一句能算的话：「消费 1 元得 1 积分，100 积分抵 1 元」。"))

    if "积分" in text:
        if re.search(r"永不过期|不过期|永久有效|不清零|永久保", text):
            issues.append(("✘", "写了「积分永不过期」",
                           "积分是负债，不清零就会一直滚，两年后集中兑付直接吃掉利润。改成「当年获得，"
                           "次年 12 月 31 日清零」，并提前 30 天、7 天提醒。"))
        elif not re.search(r"有效期|过期|清零|失效|作废", text):
            issues.append(("✘", "积分没有有效期",
                           "积分是负债，不清零就会一直滚。写「当年获得，次年 12 月 31 日清零」，"
                           "并提前 30 天、7 天提醒。"))
        if not re.search(r"抵扣上限|最多抵|不超过.{0,10}(?:订单|金额|元)", text):
            issues.append(("⚠", "没写单笔抵扣上限",
                           "加一条「单笔最多抵订单 30%，且不超过毛利」，防止 0 元单和刷单。"))
        if not re.search(r"防刷|刷分|风控|设备|同一手机号|退款.{0,6}扣", text):
            issues.append(("⚠", "没写防刷规则",
                           "至少要写：手机号 + 微信双绑定去重、退款按原单扣回、签到/评价/邀请设上限。"))

    if "成长值" in text and not re.search(r"成长值.{0,24}(?:不消耗|不兑换|只用于|不参与)|(?:不消耗|不参与|只用于).{0,20}成长值", text):
        issues.append(("⚠", "没说清成长值和积分的关系",
                       "两条线要分开：成长值只决定等级、不消耗；积分用来抵现和兑换、会消耗。"
                       "否则客户不知道为什么抵了积分还是没升级。"))

    # 4. 降级 / 保级 / 有效期
    if "降级" not in text:
        issues.append(("✘", "没写降级规则",
                       "只升不降两年就通胀，黑卡满地。写：每年 1 月 1 日按近 12 个月成长值重算，一次降一档。"))
    elif not re.search(r"降级(?:为|到|至)|降为|降一档|降到|未保级|未达标.{0,8}降级", text):
        issues.append(("✘", "只出现了「降级」这个词，没写降到哪一档、什么时候降",
                       "补一句能执行的：「每年 1 月 1 日按近 12 个月成长值重算，未达保级线的降一档，"
                       "银卡降到普通会员、金卡降到银卡、黑卡降到金卡」。"))
    if not re.search(r"保护期|缓冲|宽限", text):
        issues.append(("⚠", "没写降级保护期",
                       "加 90 天保护期：1 月 1 日降级，原权益保留到 3 月 31 日；降级前 30 天提醒「再消费 X 元可保级」。"))
    if not re.search(r"保级线|保级条件|保级标准|保级.{0,12}(?:≥|满|达到)|(?:≥|满|达到).{0,12}保级", text):
        issues.append(("⚠", "没写保级条件",
                       "写清每档的保级线（建议等于升级线），否则等级只进不出，也没法解释什么叫「掉级」。"))

    # 5. 权益单一
    kinds = [k for k in ("价格", "服务", "专属", "身份") if k in text]
    if "价格" in text or "折" in text:
        if len(kinds) <= 2:
            issues.append(("⚠", f"权益类型太单一（只有 {'、'.join(kinds) or '折扣'}）",
                           "补齐服务（免排队、免费加料）、专属（新品优先）、身份（专属卡面、年度礼盒）三类。"
                           "只靠折扣，成本随销售额线性涨，客户也只认价格。"))

    print(f"检查：{src}\n")
    if not issues:
        print("✔ 没查出硬伤：门槛递增、权益成本、积分规则、降级和有效期都写到了。")
    for lv, title, fix in issues:
        print(f"{lv} {title}")
        print(f"   → 改法：{fix}")
    xb = sum(1 for i in issues if i[0] == "✘")
    wb_ = sum(1 for i in issues if i[0] == "⚠")
    print(f"\n共 {len(issues)} 条：✘ {xb} 条必须改，⚠ {wb_} 条建议改。")
    if xb:
        print("结论：先改完 ✘ 再上线，不然大概率是「发了卡没人用」或者「用了就亏」。")
    elif wb_:
        print("结论：能上线，把 ⚠ 逐条补上会更稳。")
    else:
        print("结论：可以上线。上线后每月看一次成本率和积分余额。")
    print("\n完整方案：brief --industry 咖啡 --goal 复购；规则表：sheet。")
    return 0


def cmd_sample(a):
    ind = get_industry(getattr(a, "industry", None) or "咖啡")
    title, sub, blocks = build_plan(ind, "复购", 3000, "示例")
    md = render_md(title, sub, blocks)
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".md") if a.out
                      else Path.cwd() / f"会员体系示例方案_{safe(ind)}.md")
    out.write_text(md, encoding="utf-8")
    print(md)
    print(f"\n已存：{out}")
    print(f"再跑：check {out.name}　要 Word：brief --industry {ind} --goal 复购 --members 3000")
    return 0


def doctor():
    v = {"python-docx": "没装", "openpyxl": "没装"}
    try:
        import docx
        v["python-docx"] = getattr(docx, "__version__", "已装")
    except ImportError:
        pass
    try:
        import openpyxl
        v["openpyxl"] = openpyxl.__version__
    except ImportError:
        pass
    print(f"Python {sys.version.split()[0]}")
    for k, s in v.items():
        print(f"{k} {s}" + ("（出 Word / Excel 要用，pip install -r requirements.txt）" if s == "没装" else ""))
    try:
        n = len(hk.routes())
        print(f"关联技能 {n} 个（references/routes.json）")
    except (OSError, ValueError):
        print("references/routes.json 读不到，find/list 用不了，其余命令不受影响")
    print("本技能在本机运行：不联网、不调用模型、不用注册和 Key。")
    print("会员卡设计、海报出图要调模型，转 hopkit-imagegen（收费，先报价）。")
    print("结论：可以用。" if "没装" not in v.values() else "结论：缺依赖，先 pip install -r requirements.txt")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="hy.py", description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("levels", help="4 档等级模板：升级、保级、降级、每档给什么权益")
    c.add_argument("--industry", help="行业，默认通用")
    s.add_parser("rules", help="成长值和积分的规则模板、公式、参数")
    c = s.add_parser("brief", help="按行业出完整方案（Word）")
    c.add_argument("--industry", default=DEFAULT_PROFILE, help="咖啡/餐饮/美业/零售/教育/健身，默认通用")
    c.add_argument("--goal", default="复购", help="复购/拉新/客单/唤醒")
    c.add_argument("--members", type=int, default=5000, help="会员数，默认 5000")
    c.add_argument("--name", help="给谁做的（写进标题）")
    c.add_argument("--out")
    c = s.add_parser("sheet", help="出会员规则表（Excel，带公式）")
    c.add_argument("--industry", default=DEFAULT_PROFILE)
    c.add_argument("--members", type=int, default=5000)
    c.add_argument("--out")
    c = s.add_parser("check", help="检查一份方案的坑")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c = s.add_parser("sample", help="出一份示例方案")
    c.add_argument("--industry")
    c.add_argument("--out")
    return hk.run(p, {"levels": cmd_levels, "rules": cmd_rules, "brief": cmd_brief,
                      "sheet": cmd_sheet, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
