"""活动方案·活动策划：按活动类型和人数出一份方案表（基本信息、预算、流程、倒排、物料、分工），
核对预算超没超、人均多少、流程时间冲突、倒排任务有没有逾期、物料有没有人负责，再导出 Word 方案和执行单。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import datetime as dt
import math
import re
import sys
from pathlib import Path

import hk_route as hk

# 预算：(类别, 项目, 单价, 数量表达式, 单位)。p 人数，t 桌数（10 人一桌），b 大巴数（45 座）
TYPES = {
    "年会": {
        "start": "17:30",
        "budget": [("场地餐饮", "场地 + 桌餐", 3000, "t", "桌"), ("舞台", "舞台、灯光、音响、LED", 15000, "1", "项"),
                   ("人员", "主持人", 5000, "1", "人"), ("节目", "节目道具、服装租借", 300, "8", "个"),
                   ("奖品", "抽奖奖品（一二三等奖、阳光普照）", 150, "p", "人"), ("物料", "背景板、签到墙、桌卡、手卡", 4000, "1", "项"),
                   ("物料", "邀请函、节目单印刷", 5, "p", "份"), ("人员", "摄影摄像", 4000, "1", "项"), ("交通", "接驳车（按需）", 0, "b", "辆")],
        "flow": [(30, "签到入场", "签到、拍照墙、领抽奖券", "签到组"), (10, "开场", "开场视频、主持开场", "主持"),
                 (10, "领导致辞", "年度致辞", "主持"), (30, "颁奖", "优秀员工、优秀团队颁奖", "颁奖组"),
                 (60, "晚宴、节目上半场", "开席、节目 1～4", "节目组"), (10, "第一轮抽奖", "三等奖", "主持"),
                 (45, "节目下半场", "节目 5～8", "节目组"), (15, "终极抽奖", "一二等奖", "主持"), (15, "合影散场", "全体合影、送客", "全体")],
        "back": [(60, "定主题、预算、日期，报批"), (45, "订场地、签合同（看容纳人数、舞台层高、停车）"), (40, "发通知征集节目"),
                 (30, "定主持、舞美灯光供应商"), (21, "奖品采购（发票抬头核对）"), (14, "物料设计定稿、下单印刷"),
                 (10, "节目第一次彩排"), (7, "确认人数、排座位、发邀请函"), (3, "物料到场核对，走台彩排"),
                 (1, "场地搭建、总彩排、设备测试"), (0, "活动当天"), (-3, "结算报销、发照片、复盘")],
        "stuff": [("签到表、笔", 2, "签到组"), ("抽奖券、抽奖箱（或抽奖小程序）", 1, "主持"), ("桌卡", "t", "签到组"),
                  ("节目单", "p", "节目组"), ("奖品、证书、奖杯", 1, "颁奖组"), ("备用话筒电池", 8, "舞台组"),
                  ("急救包", 1, "后勤"), ("插线板", 4, "舞台组")],
        "risk": ["主持临时来不了：提前定一名备用主持，台本共享", "设备故障：开场前 2 小时完成音视频测试，备 U 盘和备用电脑",
                 "喝酒：安排代驾或班车，未成年人、孕期同事不劝酒", "人多拥挤：控制入口人流，留出安全通道"],
    },
    "团建": {
        "start": "08:00",
        "budget": [("交通", "大巴往返", 2500, "b", "辆"), ("活动", "拓展项目、场地", 150, "p", "人"),
                   ("餐饮", "午餐", 80, "p", "人"), ("餐饮", "晚餐", 120, "p", "人"), ("保险", "团体意外险", 10, "p", "人"),
                   ("物料", "队旗、队服", 60, "p", "人"), ("物料", "饮用水、零食", 20, "p", "人"), ("人员", "拓展教练", 800, "max(1,math.ceil(p/30))", "人"),
                   ("住宿", "住宿（两天时按需）", 0, "math.ceil(p/2)", "间")],
        "flow": [(30, "集合出发", "点名、上车", "领队"), (90, "路上", "车上破冰小游戏", "领队"), (30, "开营分组", "分队、起队名、喊口号", "教练"),
                 (120, "拓展项目", "团队协作项目", "教练"), (90, "午餐休息", "", "后勤"), (150, "下午活动", "对抗赛", "教练"),
                 (30, "总结颁奖", "颁奖、合影", "领队"), (90, "返程", "", "领队")],
        "back": [(30, "定目的地、预算、日期，报批"), (21, "比较 2～3 家供应商报价、签合同（含保险、退改条款）"),
                 (14, "发通知、报名（收集身份证号买保险、饮食禁忌、晕车）"), (7, "定分组、车辆座次，买保险"),
                 (3, "看天气预报，定雨天备选方案"), (1, "物料打包，发集合提醒"), (0, "活动当天"), (-3, "报销、发照片、问卷")],
        "stuff": [("名单、分组表", 2, "领队"), ("队旗、队服", "p", "后勤"), ("急救包、晕车药、防晒、驱蚊", 1, "后勤"),
                  ("饮用水", "p*2", "后勤"), ("扩音器", 2, "教练"), ("奖品", 1, "领队")],
        "risk": ["下雨：提前定室内备选场地或改期条款", "受伤：带急救包，记下最近医院；买团体意外险",
                 "掉队走失：每队设队长，集合点名", "身体不适：高强度项目自愿参加，心脏病、孕期不参加"],
    },
    "讲座沙龙": {
        "start": "14:00",
        "budget": [("场地", "会议室或场地", 3000, "1", "场"), ("嘉宾", "讲课费", 3000, "2", "人"), ("嘉宾", "嘉宾交通住宿", 1000, "2", "人"),
                   ("餐饮", "茶歇", 40, "p", "人"), ("物料", "易拉宝、桌签", 200, "2", "个"), ("物料", "资料印刷", 5, "p", "份"),
                   ("宣传", "海报设计、推文", 0, "1", "项"), ("人员", "摄影", 1500, "1", "项"), ("礼品", "嘉宾礼品", 300, "2", "份")],
        "flow": [(30, "签到", "签到、入座", "签到组"), (5, "开场", "主持介绍主题和嘉宾", "主持"), (40, "嘉宾分享一", "", "嘉宾"),
                 (40, "嘉宾分享二", "", "嘉宾"), (15, "茶歇", "", "后勤"), (40, "圆桌讨论", "", "主持"), (20, "问答", "现场提问", "主持"),
                 (10, "合影结束", "", "全体")],
        "back": [(30, "定主题、嘉宾人选，发邀请"), (21, "嘉宾确认、订场地"), (14, "海报推文发布、开放报名"),
                 (7, "收嘉宾课件、确认行程"), (3, "第二轮宣传、确认报名人数、订茶歇"), (1, "场地设备调试、打印签到表"),
                 (0, "活动当天"), (-2, "发讲课费、推文回顾、整理资料")],
        "stuff": [("签到表", 2, "签到组"), ("嘉宾桌签、水", 4, "后勤"), ("翻页笔、转接头", 2, "技术"),
                  ("话筒", 3, "技术"), ("易拉宝", 2, "签到组"), ("嘉宾礼品", 2, "主持")],
        "risk": ["嘉宾临时来不了：备一位本单位分享人，或改线上连线", "投影不兼容：提前收课件、备转接头",
                 "报名多到场少：报名人数按 6～7 成估到场人数，提前一天再提醒"],
    },
    "发布会": {
        "start": "14:00",
        "budget": [("场地", "场地", 20000, "1", "场"), ("舞美", "舞台搭建、背景", 30000, "1", "项"), ("设备", "灯光、音响、LED 屏", 20000, "1", "项"),
                   ("人员", "主持人", 8000, "1", "人"), ("媒体", "媒体邀请、车马费", 500, "10", "家"), ("礼品", "伴手礼", 150, "p", "份"),
                   ("餐饮", "茶歇", 60, "p", "人"), ("人员", "摄影摄像、直播", 10000, "1", "项"), ("物料", "资料袋、印刷", 30, "p", "份")],
        "flow": [(45, "签到", "嘉宾、媒体签到，领资料袋", "签到组"), (5, "开场", "暖场视频", "导演"), (5, "主持开场", "", "主持"),
                 (10, "领导致辞", "", "主持"), (30, "产品发布", "产品介绍、演示", "产品"), (15, "合作伙伴发言", "", "主持"),
                 (20, "媒体问答", "", "主持"), (10, "合影", "", "全体"), (30, "体验交流", "体验区、采访", "产品")],
        "back": [(60, "定发布内容、日期、预算"), (45, "订场地、定舞美设计"), (30, "邀请嘉宾和媒体"), (21, "定稿新闻稿、演讲稿、视频"),
                 (14, "物料下单"), (7, "确认嘉宾媒体名单、座位"), (3, "彩排、走台"), (1, "搭建、总彩排、设备测试"),
                 (0, "发布会当天"), (-1, "发通稿、汇总报道")],
        "stuff": [("嘉宾名单、座位图", 2, "签到组"), ("资料袋（新闻稿、产品资料）", "p", "媒体组"), ("样机、演示设备", 2, "产品"),
                  ("备用电脑", 1, "技术"), ("话筒", 4, "技术"), ("伴手礼", "p", "签到组")],
        "risk": ["演示失败：备录好的视频，现场两台设备", "网络不稳：直播用独立网络并备 4G/5G", "敏感提问：提前准备问答口径"],
    },
    "开业": {
        "start": "09:30",
        "budget": [("布置", "拱门、气球、地毯", 2000, "1", "项"), ("布置", "花篮", 300, "6", "个"), ("表演", "舞狮", 3000, "1", "场"),
                   ("布置", "电子礼炮、彩带", 1000, "1", "项"), ("人员", "主持人", 3000, "1", "人"), ("设备", "音响", 3000, "1", "项"),
                   ("礼品", "到店礼品", 30, "p", "份"), ("宣传", "传单、线上推广", 2000, "1", "项"), ("人员", "摄影", 1500, "1", "项")],
        "flow": [(30, "暖场", "音乐、迎宾", "主持"), (5, "主持开场", "", "主持"), (10, "嘉宾致辞", "", "主持"),
                 (10, "舞狮点睛", "", "表演"), (5, "剪彩", "", "主持"), (60, "开业活动", "到店优惠、抽奖", "店员")],
        "back": [(30, "定日期、预算、优惠方案"), (21, "查当地对门前搭建、燃放、占道的规定"), (14, "订舞狮、主持、布置"),
                 (10, "宣传开始（传单、朋友圈、本地号）"), (5, "邀请嘉宾、确认人数"), (1, "布置场地、测音响"),
                 (0, "开业当天"), (-7, "统计到店和成交，复盘")],
        "stuff": [("剪彩用品（彩球、剪刀、托盘、手套）", 1, "主持"), ("签到本", 1, "店员"), ("礼品", "p", "店员"),
                  ("优惠券、传单", "p*2", "店员"), ("灭火器", 2, "店员")],
        "risk": ["下雨：备雨棚", "围观人多：门前留通道，有人维持秩序", "燃放：多数城市禁放，用电子礼炮"],
    },
    "亲子活动": {
        "start": "09:30",
        "budget": [("场地", "场地", 3000, "1", "场"), ("材料", "手工材料", 40, "p", "份"), ("餐饮", "点心饮料", 30, "p", "人"),
                   ("保险", "意外险", 10, "p", "人"), ("人员", "主持、老师", 1500, "1", "人"), ("礼品", "小礼品、证书", 20, "p", "份"),
                   ("人员", "摄影", 1000, "1", "项"), ("物料", "急救包、湿巾", 200, "1", "项")],
        "flow": [(20, "签到", "签到、贴姓名贴", "签到组"), (10, "暖场游戏", "", "主持"), (40, "亲子手工", "", "老师"),
                 (15, "休息、点心", "", "后勤"), (30, "亲子游戏", "", "主持"), (15, "作品展示、颁证书", "", "主持"), (10, "合影结束", "", "全体")],
        "back": [(21, "定主题、场地、预算"), (14, "发报名（收集孩子年龄、过敏信息）"), (7, "采购材料、试做一遍"),
                 (3, "买保险、确认人数"), (1, "场地布置、物料分装"), (0, "活动当天"), (-2, "发照片、问卷")],
        "stuff": [("签到表、姓名贴", "p", "签到组"), ("手工材料包", "p", "老师"), ("剪刀（儿童圆头）", "p", "老师"),
                  ("急救包、湿巾", 2, "后勤"), ("垃圾袋", 10, "后勤"), ("证书", "p", "主持")],
        "risk": ["孩子走失：只从一个出入口进出，家长全程陪同", "过敏：报名时问清楚，点心避开坚果等",
                 "受伤：工具用儿童款，备急救包"],
    },
    "通用": {
        "start": "14:00",
        "budget": [("场地", "场地", 0, "1", "场"), ("餐饮", "餐饮", 0, "p", "人"), ("物料", "物料印刷", 0, "1", "项"),
                   ("人员", "主持、工作人员", 0, "1", "项"), ("宣传", "宣传", 0, "1", "项"), ("交通", "交通", 0, "1", "项")],
        "flow": [(30, "签到", "", "签到组"), (10, "开场", "", "主持"), (60, "主体环节", "", ""), (15, "休息", "", "后勤"),
                 (45, "主体环节二", "", ""), (10, "合影结束", "", "全体")],
        "back": [(30, "定主题、预算、日期"), (21, "订场地、供应商"), (14, "发通知、报名"), (7, "确认人数和分工"),
                 (3, "物料到位"), (1, "布置、彩排"), (0, "活动当天"), (-3, "结算、复盘")],
        "stuff": [("签到表", 2, "签到组"), ("急救包", 1, "后勤")],
        "risk": ["天气、设备、人员临时变动：每项想好备选"],
    },
}
ALIAS = {"年会": "年会", "晚会": "年会", "尾牙": "年会", "团建": "团建", "拓展": "团建", "秋游": "团建", "春游": "团建",
         "讲座": "讲座沙龙", "沙龙": "讲座沙龙", "分享会": "讲座沙龙", "论坛": "讲座沙龙", "发布会": "发布会", "开业": "开业",
         "开业庆典": "开业", "亲子": "亲子活动", "亲子活动": "亲子活动", "其他": "通用", "通用": "通用"}
RESERVE = 0.08
LONG_OK = ("餐", "晚宴", "午餐", "路上", "返程", "拓展", "活动", "休息", "自由", "体验", "下午", "主体")


def type_of(s):
    k = ALIAS.get(s or "通用")
    if not k:
        raise hk.UserError(f"活动类型写 {'、'.join(dict.fromkeys(ALIAS.values()))}（或 晚会、拓展、讲座、开业庆典 这些叫法）")
    return k


def qty(expr, p):
    t, b = math.ceil(p / 10), max(1, math.ceil(p / 45))
    return int(eval(expr, {"math": math, "max": max, "min": min}, {"p": p, "t": t, "b": b}))


def hm(s):
    if isinstance(s, dt.time):
        return s.hour * 60 + s.minute
    if isinstance(s, dt.datetime):
        return s.hour * 60 + s.minute
    if isinstance(s, (int, float)) and 0 <= s < 1:
        return round(s * 1440)
    m = re.fullmatch(r"\s*(\d{1,2})[:：](\d{2})\s*", str(s or ""))
    if not m:
        return None
    return int(m[1]) * 60 + int(m[2])


def fmt(m):
    return f"{m // 60 % 24:02d}:{m % 60:02d}"


def day_of(s):
    if isinstance(s, dt.datetime):
        return s.date()
    if isinstance(s, dt.date):
        return s
    m = re.fullmatch(r"\s*(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?\s*", str(s or ""))
    if not m:
        return None
    try:
        return dt.date(int(m[1]), int(m[2]), int(m[3]))
    except ValueError:
        return None


def money(v):
    if v in (None, ""):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").replace("，", "").replace("元", "").strip()
    m = re.fullmatch(r"(-?\d+(?:\.\d+)?)\s*(万|w|W)?", s)
    if not m:
        return None
    return float(m[1]) * (10000 if m[2] else 1)


def style(ws, widths):
    from openpyxl.styles import Alignment, Font, PatternFill
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + i)].width = w
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DDEBF7")
        c.alignment = Alignment(vertical="center")
    ws.freeze_panes = "A2"


def cmd_types(a):
    for k, v in TYPES.items():
        names = [x for x, y in ALIAS.items() if y == k and x != k]
        tot = sum(x[2] * qty(x[3], 100) for x in v["budget"])
        cost = f"100 人示例预算约 {tot * (1 + RESERVE):,.0f} 元（含 {RESERVE:.0%} 预备金）" if tot else "预算只列项目，单价按报价自己填"
        print(f"{k}{'（' + '、'.join(names) + '）' if names else ''}：流程 {len(v['flow'])} 段，倒排 {len(v['back'])} 项；{cost}")
    print("\n示例单价是常见的中档价，各地差别大，拿到报价后改成实际的。")
    return 0


def cmd_template(a):
    import openpyxl
    from openpyxl.styles import Font
    k = type_of(a.type)
    T = TYPES[k]
    p = a.people
    if not 1 <= p <= 5000:
        raise hk.UserError("--people 写 1～5000")
    day = day_of(a.date) if a.date else None
    if a.date and not day:
        raise hk.UserError("--date 写成 2026-12-28")
    start = hm(a.start or T["start"])
    if start is None:
        raise hk.UserError("--start 写成 14:00")
    cap = money(a.budget) if a.budget else None
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "基本信息"
    ws.append(["项目", "内容"])
    for row in [("活动名称", a.name or f"{k}（改成实际名称）"), ("活动类型", k), ("日期", day.isoformat() if day else "（填日期，如 2026-12-28）"),
                ("开始时间", fmt(start)), ("地点", a.place or "（填地点）"), ("人数", p), ("预算上限（元）", cap if cap else "（填预算上限）"),
                ("主办 / 负责人", "（填）"), ("活动目的", "（一句话：为什么办、希望参加的人得到什么）")]:
        ws.append(list(row))
    style(ws, [18, 60])
    b = wb.create_sheet("预算")
    b.append(["类别", "项目", "单价（元）", "数量", "单位", "小计（元）", "负责人", "备注"])
    rows = T["budget"]
    for i, (cat, item, price, q, unit) in enumerate(rows, 2):
        n = qty(q, p)
        b.append([cat, item, price, n, unit, f"=C{i}*D{i}", "", "示例单价，按报价改" if price else "填实际单价"])
    last = len(rows) + 1
    b.append(["预备金", f"不可预见费用（小计的 {RESERVE:.0%}）", None, None, "", f"=ROUND(SUM(F2:F{last})*{RESERVE},0)", "", "超支先从这里出"])
    b.append(["合计", "", None, None, "", f"=SUM(F2:F{last + 1})", "", ""])
    b.append(["人均", "", None, None, "", f"=ROUND(F{last + 2}/{p},0)", "", f"按 {p} 人"])
    for r in range(last + 1, last + 4):
        b.cell(r, 1).font = Font(bold=True)
        b.cell(r, 6).font = Font(bold=True)
    for r in range(2, last + 4):
        for c in (3, 6):
            b.cell(r, c).number_format = "#,##0"
    style(b, [12, 34, 12, 8, 6, 14, 10, 22])
    f = wb.create_sheet("流程")
    f.append(["开始", "结束", "环节", "内容", "负责人", "物料 / 设备"])
    t = start
    for mins, seg, what, who in T["flow"]:
        f.append([fmt(t), fmt(t + mins), seg, what, who, ""])
        t += mins
    style(f, [8, 8, 18, 30, 10, 20])
    d = wb.create_sheet("倒排")
    d.append(["截止日期", "提前几天", "任务", "负责人", "状态", "备注"])
    for n, task in T["back"]:
        d.append([(day - dt.timedelta(days=n)).isoformat() if day else "", n, task, "", "未开始", ""])
    style(d, [12, 9, 46, 10, 8, 20])
    m = wb.create_sheet("物料")
    m.append(["物料", "数量", "用途 / 环节", "负责人", "准备好了", "备注"])
    for item, q, who in T["stuff"]:
        m.append([item, qty(str(q), p) if isinstance(q, str) else q, "", who, "否", ""])
    style(m, [30, 8, 16, 10, 9, 20])
    r = wb.create_sheet("应急")
    r.append(["风险", "应对"])
    for x in T["risk"]:
        k1, _, k2 = x.partition("：")
        r.append([k1, k2])
    style(r, [18, 60])
    g = wb.create_sheet("分工")
    g.append(["小组", "负责人", "成员", "负责的事", "联系电话"])
    whos = list(dict.fromkeys([x[3] for x in T["flow"] if x[3]] + [x[2] for x in T["stuff"]]))
    for w in whos:
        g.append([w, "", "", "", ""])
    style(g, [10, 10, 24, 30, 14])
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    out.mkdir(parents=True, exist_ok=True)
    fn = hk.new_path(out / f"{(a.name or k)}_活动方案表.xlsx")
    wb.save(fn)
    est = sum(x[2] * qty(x[3], p) for x in rows) * (1 + RESERVE)
    print(f"✔ {fn}")
    print(f"  {k}，{p} 人；工作表：基本信息、预算、流程、倒排、物料、应急、分工")
    if est:
        print(f"  示例预算约 {est:,.0f} 元（人均 {est / p:,.0f} 元，含 {RESERVE:.0%} 预备金）" + (f"；上限 {cap:,.0f} 元，{'超了 ' + format(est - cap, ',.0f') + ' 元' if est > cap else '在上限内'}" if cap else ""))
    else:
        print("  预算表只列了常见项目，单价按报价填")
    print(f"  流程 {fmt(start)}～{fmt(t)}，共 {t - start} 分钟")
    if day and (day - dt.date.today()).days < max(n for n, _ in T["back"]):
        late = [task for n, task in T["back"] if day - dt.timedelta(days=n) < dt.date.today() and n > 0]
        if late:
            print(f"  ⚠ 离活动只有 {(day - dt.date.today()).days} 天，倒排里 {len(late)} 项的截止日期已经过了：{'；'.join(late[:3])}…")
    print(f"  {'单价是示例，拿到报价后改「预算」表；' if est else ''}改完用 check 核对，用 doc 出 Word 方案")
    return 0


def read_book(path):
    import openpyxl
    f = hk.need_file(path, ".xlsx")
    wb = openpyxl.load_workbook(f, data_only=False)
    return f, wb


def rows_of(ws):
    head = [str(c.value or "").strip() for c in ws[1]]
    out = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if all(v in (None, "") for v in r):
            continue
        out.append({head[i]: r[i] for i in range(min(len(head), len(r))) if head[i]})
    return out


def col(row, *names):
    for n in names:
        for k, v in row.items():
            if k.startswith(n):
                return v
    return None


def info_of(wb):
    if "基本信息" not in wb.sheetnames:
        return {}
    return {str(r.get("项目") or "").strip(): r.get("内容") for r in rows_of(wb["基本信息"])}


def budget_of(wb, people):
    if "预算" not in wb.sheetnames:
        return None
    items, notes = [], []
    reserve = None
    for i, r in enumerate(rows_of(wb["预算"]), 2):
        cat = str(col(r, "类别") or "").strip()
        if cat in ("合计", "人均", "总计"):
            continue
        price, n = money(col(r, "单价")), money(col(r, "数量"))
        sub = col(r, "小计")
        if cat == "预备金":
            reserve = (i, sub)
            continue
        val = price * n if price is not None and n is not None else None
        given = money(sub) if not (isinstance(sub, str) and sub.startswith("=")) else None
        if val is None and given is not None:
            val = given
        if given is not None and price is not None and n is not None and abs(given - price * n) > 0.5:
            notes.append(f"第 {i} 行「{col(r, '项目')}」小计 {given:,.0f} 和 单价×数量 {price * n:,.0f} 对不上")
        items.append((i, cat or "其他", str(col(r, "项目") or ""), val or 0.0, col(r, "负责人")))
    return items, reserve, notes


def cmd_check(a):
    f, wb = read_book(a.file)
    info = info_of(wb)
    p = money(info.get("人数")) or 0
    cap = money(info.get("预算上限（元）") or info.get("预算上限"))
    day = day_of(info.get("日期"))
    kind = str(info.get("活动类型") or "")
    today = day_of(a.today) if a.today else dt.date.today()
    if a.today and not today:
        raise hk.UserError("--today 写成 2026-12-01")
    bad, ok, tips = [], [], []
    for k in ("活动名称", "日期", "地点"):
        v = str(info.get(k) or "")
        if not v or v.startswith("（"):
            bad.append(f"基本信息「{k}」还没填")
    b = budget_of(wb, p)
    total = 0
    if b:
        items, reserve, notes = b
        sub = sum(x[3] for x in items)
        rv = sub * RESERVE
        if reserve:
            rr = reserve[1]
            if isinstance(rr, str) and rr.startswith("="):
                m = re.search(r"\*\s*([\d.]+)", rr)
                rv = sub * float(m[1]) if m else rv
            elif money(rr) is not None:
                rv = money(rr)
        total = sub + rv
        cats = {}
        for _, c, _, v, _ in items:
            cats[c] = cats.get(c, 0) + v
        print(f"预算：{len(items)} 项，小计 {sub:,.0f} 元 + 预备金 {rv:,.0f} 元 = {total:,.0f} 元" + (f"，人均 {total / p:,.0f} 元（{p:.0f} 人）" if p else ""))
        for c, v in sorted(cats.items(), key=lambda kv: -kv[1]) if sub else []:
            print(f"  {c}：{v:,.0f} 元（{v / sub:.0%}）")
        if cap:
            if total > cap:
                bad.append(f"预算超了 {total - cap:,.0f} 元（上限 {cap:,.0f}）：先看占比最大的「{max(cats, key=cats.get)}」能不能砍")
            else:
                ok.append(f"预算在上限内，还剩 {cap - total:,.0f} 元")
        else:
            tips.append("基本信息里没写预算上限，没法比超没超")
        if sub and rv / sub < 0.03:
            tips.append(f"预备金只有 {rv / sub:.0%}，一般留 5%～10%")
        zero = [x[2] or x[1] for x in items if not x[3]]
        if zero:
            tips.append(f"{len(zero)} 项金额是 0 或没填（{'；'.join(zero[:4])}）：要花钱就填上，用不到就删掉这行")
        noown = [x[2] for x in items if x[3] and not x[4]]
        if noown:
            tips.append(f"{len(noown)} 项预算没写负责人（{'；'.join(noown[:4])}）")
        bad += notes
    else:
        bad.append("没有「预算」表")
    if "流程" in wb.sheetnames:
        fl = rows_of(wb["流程"])
        segs = []
        for i, r in enumerate(fl, 2):
            s, e = hm(col(r, "开始")), hm(col(r, "结束"))
            name = str(col(r, "环节") or "")
            if s is None or e is None:
                bad.append(f"流程第 {i} 行「{name}」时间没写或写法不对（写成 14:00）")
                continue
            if e <= s:
                bad.append(f"流程第 {i} 行「{name}」结束 {fmt(e)} 不晚于开始 {fmt(s)}")
                continue
            segs.append((i, s, e, name, col(r, "负责人")))
        for (i1, s1, e1, n1, _), (i2, s2, e2, n2, _) in zip(segs, segs[1:]):
            if s2 < e1:
                bad.append(f"流程「{n1}」{fmt(s1)}～{fmt(e1)} 和「{n2}」{fmt(s2)} 开始重叠了 {e1 - s2} 分钟")
            elif s2 - e1 >= 10:
                tips.append(f"流程「{n1}」和「{n2}」之间空了 {s2 - e1} 分钟，没安排")
        for i, s, e, n, who in segs:
            if e - s > 45 and not any(x in n for x in LONG_OK):
                tips.append(f"「{n}」{e - s} 分钟偏长：讲话、致辞超过 40 分钟容易冷场，可以拆开或加互动")
            if not who:
                tips.append(f"流程「{n}」没写负责人")
        if segs:
            s0, e0 = segs[0][1], max(x[2] for x in segs)
            print(f"流程：{len(segs)} 段，{fmt(s0)}～{fmt(e0)}，共 {e0 - s0} 分钟")
            if e0 > 22 * 60:
                tips.append(f"结束时间 {fmt(e0)} 偏晚，想想散场交通（班车、打车）")
            if "亲子" in kind and e0 - s0 > 180:
                tips.append("亲子活动超过 3 小时，小孩子容易累")
    if "倒排" in wb.sheetnames:
        late, todo = [], 0
        for r in rows_of(wb["倒排"]):
            d0 = day_of(col(r, "截止"))
            st = str(col(r, "状态") or "")
            task = str(col(r, "任务") or "")
            if st not in ("完成", "已完成", "done"):
                todo += 1
                if d0 and d0 < today:
                    late.append(f"{task}（{d0:%m-%d}）")
            if day and d0 and d0 > day and not any(x in task for x in ("复盘", "报销", "结算", "照片", "问卷", "通稿", "报道", "讲课费", "统计", "推文")):
                bad.append(f"倒排「{task}」截止 {d0} 在活动日之后")
        print(f"倒排：还有 {todo} 项没完成" + (f"，离活动 {(day - today).days} 天" if day else ""))
        if late:
            bad.append(f"{len(late)} 项已经过了截止日期没完成：{'；'.join(late[:5])}")
    if "物料" in wb.sheetnames:
        ms = rows_of(wb["物料"])
        notready = [str(col(r, "物料")) for r in ms if str(col(r, "准备好") or "否") not in ("是", "好了", "已备", "√", "✔", "yes")]
        noone = [str(col(r, "物料")) for r in ms if not col(r, "负责人")]
        print(f"物料：{len(ms)} 项，{len(ms) - len(notready)} 项准备好了")
        if noone:
            bad.append(f"{len(noone)} 项物料没人负责：{'；'.join(noone[:5])}")
        if day and notready and (day - today).days <= 3:
            bad.append(f"离活动不到 3 天，还有 {len(notready)} 项物料没准备好：{'；'.join(notready[:5])}")
    print()
    for t in ok:
        print(f"  ✔ {t}")
    for t in bad:
        print(f"  ✘ {t}")
    for t in tips:
        print(f"  ⚠ {t}")
    print("结论：" + ("没发现硬伤" if not bad else f"{len(bad)} 处要改"))
    return 0


def set_font(doc):
    from docx.oxml.ns import qn
    from docx.shared import Pt
    for name in ("Normal", "Heading 1", "Heading 2", "Title"):
        s = doc.styles[name]
        s.font.name = "Microsoft YaHei"
        s.element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    doc.styles["Normal"].font.size = Pt(10.5)


def table(doc, head, rows, widths=None):
    from docx.shared import Cm
    t = doc.add_table(rows=1, cols=len(head))
    t.style = "Table Grid"
    for i, h in enumerate(head):
        t.rows[0].cells[i].text = str(h)
        for r in t.rows[0].cells[i].paragraphs[0].runs:
            r.bold = True
    for row in rows:
        cs = t.add_row().cells
        for i, v in enumerate(row):
            cs[i].text = "" if v is None else str(v)
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    return t


def cmd_doc(a):
    from docx import Document
    f, wb = read_book(a.file)
    info = info_of(wb)
    p = money(info.get("人数")) or 0
    doc = Document()
    set_font(doc)
    name = str(info.get("活动名称") or "活动方案")
    doc.add_heading(f"{name} 活动方案", 0)
    doc.add_heading("一、活动概况", 1)
    table(doc, ["项目", "内容"], [(k, v) for k, v in info.items() if k and v not in (None, "") and not str(v).startswith("（")], [4, 12])
    if a.text:
        doc.add_heading("二、活动内容", 1)
        for para in hk.read_text(hk.need_file(a.text, ".md", ".txt")).split("\n"):
            s = para.strip()
            if not s:
                continue
            if s.startswith("## "):
                doc.add_heading(s[3:], 2)
            elif s.startswith("# "):
                doc.add_heading(s[2:], 2)
            elif s.startswith(("- ", "* ")):
                doc.add_paragraph(s[2:], style="List Bullet")
            else:
                doc.add_paragraph(s)
    n = 3 if a.text else 2
    cn = "一二三四五六七八九十"
    if "流程" in wb.sheetnames:
        doc.add_heading(f"{cn[n - 1]}、活动流程", 1)
        n += 1
        table(doc, ["时间", "环节", "内容", "负责人"], [(f"{fmt(hm(col(r, '开始')) or 0)}～{fmt(hm(col(r, '结束')) or 0)}", col(r, "环节"), col(r, "内容"), col(r, "负责人")) for r in rows_of(wb["流程"])], [3, 3.5, 7, 2.5])
    b = budget_of(wb, p)
    if b:
        items, reserve, _ = b
        sub = sum(x[3] for x in items)
        rv = sub * RESERVE
        if reserve and money(reserve[1]) is not None:
            rv = money(reserve[1])
        doc.add_heading(f"{cn[n - 1]}、经费预算", 1)
        n += 1
        rows = [(x[1], x[2], f"{x[3]:,.0f}") for x in items] + [("预备金", "", f"{rv:,.0f}"), ("合计", "", f"{sub + rv:,.0f}")]
        if p:
            rows.append(("人均", f"{p:.0f} 人", f"{(sub + rv) / p:,.0f}"))
        table(doc, ["类别", "项目", "金额（元）"], rows, [3, 9, 4])
    if "倒排" in wb.sheetnames:
        doc.add_heading(f"{cn[n - 1]}、筹备进度", 1)
        n += 1
        table(doc, ["截止日期", "任务", "负责人", "状态"], [(col(r, "截止"), col(r, "任务"), col(r, "负责人"), col(r, "状态")) for r in rows_of(wb["倒排"])], [3, 9, 2.5, 2])
    if "分工" in wb.sheetnames:
        rs = [r for r in rows_of(wb["分工"])]
        if rs:
            doc.add_heading(f"{cn[n - 1]}、人员分工", 1)
            n += 1
            table(doc, ["小组", "负责人", "成员", "负责的事"], [(col(r, "小组"), col(r, "负责人"), col(r, "成员"), col(r, "负责的事")) for r in rs], [2.5, 2.5, 5, 6])
    if "物料" in wb.sheetnames:
        doc.add_heading(f"{cn[n - 1]}、物料清单", 1)
        n += 1
        table(doc, ["物料", "数量", "负责人", "准备好了"], [(col(r, "物料"), col(r, "数量"), col(r, "负责人"), col(r, "准备好")) for r in rows_of(wb["物料"])], [8, 2, 3, 3])
    if "应急" in wb.sheetnames:
        doc.add_heading(f"{cn[n - 1]}、应急预案", 1)
        for r in rows_of(wb["应急"]):
            doc.add_paragraph(f"{col(r, '风险')}：{col(r, '应对')}", style="List Bullet")
    out = Path(a.out).expanduser() if a.out else f.parent
    out.mkdir(parents=True, exist_ok=True)
    g = hk.new_path(out / f"{name}_活动方案.docx")
    doc.save(g)
    print(f"✔ {g}")
    if "流程" in wb.sheetnames:
        doc2 = Document()
        set_font(doc2)
        doc2.add_heading(f"{name} 现场执行单", 1)
        if info.get("日期"):
            doc2.add_paragraph(f"日期：{info.get('日期')}　地点：{info.get('地点') or ''}")
        table(doc2, ["时间", "环节", "负责人", "物料 / 设备", "完成"], [(f"{fmt(hm(col(r, '开始')) or 0)}～{fmt(hm(col(r, '结束')) or 0)}", col(r, "环节"), col(r, "负责人"), col(r, "物料"), "□") for r in rows_of(wb["流程"])], [3, 4.5, 2.5, 5, 1.5])
        h = hk.new_path(out / f"{name}_执行单.docx")
        doc2.save(h)
        print(f"✔ {h}（现场打印，按时间打勾）")
    return 0


def doctor():
    import platform
    import openpyxl
    import docx  # noqa: F401
    print(f"Python {platform.python_version()}（{platform.system()}）；Excel、Word 组件：有（openpyxl {openpyxl.__version__}）")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="ev.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("types", help="活动类型和示例预算")
    c = s.add_parser("template", help="出活动方案表（Excel）")
    c.add_argument("--type", default="通用")
    c.add_argument("--people", type=int, required=True)
    c.add_argument("--date")
    c.add_argument("--start", help="开始时间 14:00")
    c.add_argument("--budget", help="预算上限：80000 或 8万")
    c.add_argument("--name")
    c.add_argument("--place")
    c.add_argument("--out")
    c = s.add_parser("check", help="核对方案表")
    c.add_argument("file")
    c.add_argument("--today", help="按哪天算逾期（默认今天）")
    c = s.add_parser("doc", help="导出 Word 方案和现场执行单")
    c.add_argument("file")
    c.add_argument("--text", help="方案正文（md / txt）：主题、亮点、宣传等，放在概况后面")
    c.add_argument("--out")
    return hk.run(p, {"types": cmd_types, "template": cmd_template, "check": cmd_check, "doc": cmd_doc}, argv)


if __name__ == "__main__":
    sys.exit(main())
