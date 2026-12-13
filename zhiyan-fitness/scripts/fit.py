"""减肥·健身计划：算 BMI、基础代谢、每天该吃多少（热量和三大营养素）、多久到目标体重；出 4 周训练计划 Excel；
按体重记录看进度、该不该调；查常见食物热量。本机运行，免费。"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import re
import sys
from pathlib import Path

import hk_route as hk

ACT = {1: (1.2, "久坐，基本不运动"), 2: (1.375, "轻度：每周运动 1～3 次，或每天走路较多"), 3: (1.55, "中度：每周运动 3～5 次"),
       4: (1.725, "较高：每周运动 6～7 次"), 5: (1.9, "很高：体力劳动或一天练两次")}
GOALS = {"减脂": "减脂", "减肥": "减脂", "瘦": "减脂", "增肌": "增肌", "增重": "增肌", "维持": "维持", "塑形": "维持", "保持": "维持"}
KCAL_KG = 7700


def goal_of(s):
    for k, v in GOALS.items():
        if k in s:
            return v
    raise hk.UserError(f"--goal 写 减脂、增肌 或 维持（{s}）")


def sex_of(s):
    if s in ("男", "m", "M", "male"):
        return "男"
    if s in ("女", "f", "F", "female"):
        return "女"
    raise hk.UserError("--sex 写 男 或 女")


def bmi_level(b):
    return "偏瘦" if b < 18.5 else "正常" if b < 24 else "超重" if b < 28 else "肥胖"


# ---------------------------------------------------------------- 算热量


def calc(sex, age, h, w, act, goal, bf=None, target=None, pace=None):
    hm = h / 100
    bmi = w / hm ** 2
    if bf:
        lbm = w * (1 - bf / 100)
        bmr, how = 370 + 21.6 * lbm, "Katch-McArdle 公式（用了体脂率）"
    else:
        bmr = 10 * w + 6.25 * h - 5 * age + (5 if sex == "男" else -161)
        how = "Mifflin-St Jeor 公式"
    tdee = bmr * ACT[act][0]
    floor = 1500 if sex == "男" else 1200
    note = []
    if goal == "减脂":
        want = {"慢": 0.005, "中": 0.0075, "快": 0.01}.get(pace or "中", 0.0075)
        deficit = min(w * want * KCAL_KG / 7, 750, tdee * 0.25)
        kcal = tdee - deficit
        if kcal < floor:
            note.append(f"按算出来的缺口会低于 {floor} 千卡，定在 {floor}，更低的话营养很难吃够，也容易反弹")
            kcal = floor
        deficit = tdee - kcal
        if deficit < 200:
            note.append("你的消耗本来就不高，靠少吃能拉开的缺口很小：先把每天步数和运动加上去，比继续少吃更有用")
    elif goal == "增肌":
        kcal = tdee + min(300, tdee * 0.1)
    else:
        kcal = tdee
    kcal = round(kcal / 50) * 50
    ref_w = min(w, 24 * hm ** 2) if bmi >= 28 else w
    pk = {"减脂": 1.6, "增肌": 1.8, "维持": 1.2}[goal]
    pro = pk * ref_w
    fat = max(kcal * 0.25 / 9, 0.6 * w)
    carb = (kcal - pro * 4 - fat * 9) / 4
    if carb < 100:
        note.append("碳水不到 100 克，会很难坚持、训练没力气；建议把热量往上调一点，或者多动一点")
    per_week = (tdee - kcal) * 7 / KCAL_KG
    out = dict(bmi=bmi, level=bmi_level(bmi), bmr=bmr, how=how, tdee=tdee, kcal=kcal, pro=pro, fat=fat, carb=carb,
               per_week=per_week, note=note, healthy=(18.5 * hm ** 2, 23.9 * hm ** 2), ref_w=ref_w, pk=pk)
    if target:
        diff = w - target
        if goal == "减脂" and diff > 0 and per_week > 0:
            out["weeks"] = diff / per_week
        elif goal == "增肌" and diff < 0:
            out["weeks"] = -diff / 0.25
    return out


def cmd_calc(a):
    sex, goal = sex_of(a.sex), goal_of(a.goal)
    if not (10 <= a.age <= 100 and 120 <= a.height <= 230 and 30 <= a.weight <= 300):
        raise hk.UserError("年龄、身高（厘米）、体重（公斤）看看是不是写错了单位")
    if a.activity not in ACT:
        raise hk.UserError("--activity 写 1～5：" + "；".join(f"{k} {v[1]}" for k, v in ACT.items()))
    hm = a.height / 100
    bmi = a.weight / hm ** 2
    if a.age < 18:
        raise hk.UserError("未满 18 岁还在长身体，不按成年人的公式算热量、不排节食减肥。可以多运动（每天 60 分钟中高强度活动）、少喝含糖饮料、少吃零食；"
                           "体重确实超标的，请家长带着去医院儿科或营养科评估")
    if a.special:
        raise hk.UserError("孕期、哺乳期不做减重或增肌的热量计划，吃多少、体重长多少请按产检医生的建议；吃什么可以用家庭菜谱技能排孕期 / 哺乳期餐")
    if goal == "减脂" and bmi < 18.5:
        raise hk.UserError(f"BMI {bmi:.1f}，已经偏瘦（< 18.5），不建议再减。想要线条好看可以选「维持」或「增肌」，配合力量训练")
    if a.target and goal == "减脂" and a.target / hm ** 2 < 18.5:
        raise hk.UserError(f"目标 {a.target} 公斤时 BMI 是 {a.target / hm ** 2:.1f}，低于 18.5 偏瘦了。你身高的健康体重是 "
                           f"{18.5 * hm ** 2:.1f}～{23.9 * hm ** 2:.1f} 公斤，目标请定在这个范围里")
    r = calc(sex, a.age, a.height, a.weight, a.activity, goal, a.bodyfat, a.target, a.pace)
    print(f"BMI {r['bmi']:.1f}（{r['level']}；中国成人标准：18.5～23.9 正常，24～27.9 超重，≥ 28 肥胖）")
    print(f"你这个身高的健康体重：{r['healthy'][0]:.1f}～{r['healthy'][1]:.1f} 公斤")
    if a.waist:
        lim = 90 if sex == "男" else 85
        print(f"腰围 {a.waist} 厘米：" + (f"≥ {lim}，属于中心型肥胖（腹部脂肪多），比体重更值得关注" if a.waist >= lim else f"< {lim}，正常"))
    print(f"\n基础代谢 ≈ {r['bmr']:.0f} 千卡（{r['how']}）")
    print(f"每天总消耗 ≈ {r['tdee']:.0f} 千卡（活动水平 {a.activity}：{ACT[a.activity][1]}）")
    print(f"\n目标：{goal}　每天吃 ≈ {r['kcal']} 千卡")
    print(f"  蛋白质 {r['pro']:.0f} 克（{r['pk']} 克 × {r['ref_w']:.0f} 公斤{'，按健康体重上限算' if r['ref_w'] < a.weight else ''}）")
    print(f"  脂肪 {r['fat']:.0f} 克　碳水 {r['carb']:.0f} 克")
    print(f"  大概相当于：蛋白质 ≈ 鸡蛋、瘦肉、鱼虾、豆腐、牛奶分到三餐，每餐一掌心肉 + 一杯奶或一个蛋；主食每餐约 {r['carb'] / 3 / 0.26 * 0.6:.0f} 克米饭（熟重，一拳约 150 克；其余碳水来自水果、奶、蔬菜）")
    if goal == "减脂":
        pw = r["per_week"]
        print(f"\n按这个吃，每周大约减 {pw:.2f} 公斤（体重的 {pw / a.weight * 100:.1f}%）；前一两周掉得快些是水分，别当真")
        if "weeks" in r:
            end = dt.date.today() + dt.timedelta(weeks=r["weeks"])
            print(f"到 {a.target} 公斤大约 {r['weeks']:.0f} 周（{end:%Y 年 %m 月}前后），中间会有平台期，实际多留 20%～30% 的时间")
    elif goal == "增肌":
        print("\n增肌要配合力量训练（plan 命令），体重每周涨 0.1～0.25 公斤比较合适，涨得太快多半是脂肪")
    for n in r["note"]:
        print("⚠ " + n)
    print("\n这是估算，误差 10% 左右很正常：按这个吃两到三周，用 progress 命令看体重变化再调。")
    if r["bmi"] >= 28 or (a.waist and a.waist >= (90 if sex == "男" else 85)):
        print("体重明显超标，有高血压、糖尿病、脂肪肝、关节痛的，开始前先去医院（内分泌科、营养科或减重门诊）看一下。")
    return 0


# ---------------------------------------------------------------- 训练计划

# 名称, 类型, 场地(家/馆/都), 难度(0新手 1有基础), 器械, 伤膝, 伤腰, 伤肩, 练哪里, 要点
EX = [
    ("徒手深蹲", "蹲", "家", 0, "", 1, 0, 0, "大腿、臀部", "脚与肩同宽，屁股往后坐，膝盖朝脚尖方向，蹲到大腿接近水平，起身时整个脚掌发力"),
    ("坐椅深蹲", "蹲", "家", 0, "椅子", 0, 0, 0, "大腿、臀部", "蹲到屁股轻碰椅面马上站起，不坐实；膝盖不舒服就换高一点的椅子"),
    ("高脚杯深蹲", "蹲", "馆", 0, "哑铃", 1, 0, 0, "大腿、臀部", "双手捧哑铃贴胸，上身挺直往下蹲，膝盖不内扣"),
    ("腿举", "蹲", "馆", 0, "器械", 1, 0, 0, "大腿、臀部", "腰背贴紧靠垫，放下时膝盖不超过胸口太多，推起时膝盖不锁死"),
    ("杠铃深蹲", "蹲", "馆", 1, "杠铃", 1, 1, 1, "大腿、臀部、核心", "先空杆练动作；杠放斜方肌上，吸气收紧腹部再蹲，一定在深蹲架里做并设好保护杆"),
    ("臀桥", "髋", "家", 0, "", 0, 0, 0, "臀部、大腿后侧", "仰卧屈膝，脚跟发力把臀部顶起到身体成一条线，顶端夹臀停 1 秒，不要用腰顶"),
    ("单腿臀桥", "髋", "家", 1, "", 0, 0, 0, "臀部", "一条腿伸直，另一条腿发力，左右各做"),
    ("臀推", "髋", "馆", 0, "器械或杠铃", 0, 0, 0, "臀部", "上背靠凳，下巴微收，顶到最高处夹臀，下放时控制速度"),
    ("哑铃罗马尼亚硬拉", "髋", "馆", 1, "哑铃", 0, 1, 0, "大腿后侧、臀部", "膝盖微屈，屁股往后推，哑铃贴着腿下放到小腿中段，背始终挺直"),
    ("坐姿腿弯举", "髋", "馆", 0, "器械", 0, 0, 0, "大腿后侧", "大腿压紧，慢放慢起"),
    ("后撤步弓步", "单腿", "家", 1, "", 1, 0, 0, "大腿、臀部、平衡", "一条腿往后撤一大步，两膝都弯到约 90 度，前脚发力站回来"),
    ("保加利亚分腿蹲", "单腿", "馆", 1, "哑铃、凳子", 1, 0, 0, "大腿、臀部", "后脚背搭在凳上，前腿下蹲，上身略前倾"),
    ("侧卧抬腿", "单腿", "家", 0, "", 0, 0, 0, "臀部外侧", "侧躺，上面的腿伸直往上抬到 45 度，脚尖朝前不朝上"),
    ("跪姿俯卧撑", "推", "家", 0, "", 0, 0, 1, "胸、手臂后侧", "膝盖着地，从膝盖到头成一条线，胸口贴近地面再推起"),
    ("上斜俯卧撑", "推", "家", 0, "桌子或床沿", 0, 0, 1, "胸、手臂后侧", "手撑在桌沿，越高越容易；身体成一条线，不塌腰"),
    ("俯卧撑", "推", "家", 1, "", 0, 0, 1, "胸、手臂后侧、核心", "手略宽于肩，肘部与身体约 45 度，不塌腰不撅屁股"),
    ("器械推胸", "推", "馆", 0, "器械", 0, 0, 1, "胸、手臂后侧", "座椅调到把手与胸口中部齐平，推出时不锁死肘关节"),
    ("哑铃卧推", "推", "馆", 1, "哑铃、凳子", 0, 0, 1, "胸、手臂后侧", "肩胛骨夹紧贴凳，哑铃下放到胸口两侧，推起时两手不碰撞"),
    ("哑铃推肩", "推举", "馆", 0, "哑铃", 0, 1, 1, "肩膀", "坐姿背靠凳，从耳朵高度推到头顶，腰不后仰"),
    ("弹力带推肩", "推举", "家", 0, "弹力带", 0, 0, 1, "肩膀", "踩住弹力带，从肩膀推到头顶"),
    ("俯身 YTW 伸展", "拉", "家", 0, "", 0, 0, 0, "上背、后肩", "俯身或趴着，手臂依次摆成 Y、T、W 字，挤压肩胛骨，停 2 秒"),
    ("弹力带划船", "拉", "家", 0, "弹力带", 0, 0, 0, "上背", "弹力带固定在门把手上，往肚脐方向拉，夹紧肩胛骨"),
    ("哑铃单臂划船", "拉", "馆", 0, "哑铃、凳子", 0, 0, 0, "背部", "一手一膝撑在凳上，背挺直，哑铃往髋部方向拉"),
    ("坐姿划船", "拉", "馆", 0, "器械", 0, 0, 0, "背部", "挺胸，往肚脐方向拉，先夹肩胛再弯手臂"),
    ("绳索面拉", "拉", "馆", 0, "器械", 0, 0, 0, "后肩、上背", "绳索调到脸的高度，往额头方向拉，两手分开"),
    ("高位下拉", "下拉", "馆", 0, "器械", 0, 0, 0, "背部", "握距略宽于肩，拉到锁骨附近，上身微后仰，不用身体甩"),
    ("辅助引体向上", "下拉", "馆", 1, "器械", 0, 0, 1, "背部、手臂", "用辅助器械或弹力带减重，下放到手臂接近伸直"),
    ("毛巾下拉", "下拉", "家", 0, "毛巾", 0, 0, 0, "背部", "双手拉紧毛巾举过头，往下拉到脑后或胸前，肩胛骨下沉"),
    ("平板支撑", "核心", "都", 0, "", 0, 0, 0, "腹部、核心", "前臂撑地，身体成一条线，收腹夹臀，正常呼吸"),
    ("死虫", "核心", "都", 0, "", 0, 0, 0, "腹部", "仰卧，腰贴地，对侧手脚慢慢伸直再收回，腰不能离地"),
    ("鸟狗式", "核心", "都", 0, "", 0, 0, 0, "腰背、核心", "四点跪姿，对侧手脚伸直停 2 秒，身体不歪"),
    ("侧平板支撑", "核心", "都", 1, "", 0, 0, 1, "侧腹", "侧身用一侧前臂撑起，身体成一条线，左右各做"),
    ("卷腹", "核心", "都", 0, "", 0, 1, 0, "腹部", "仰卧屈膝，用腹部把肩膀卷离地面，不用手拉脖子"),
]
CARDIO = [("快走", "都", 0, "能说话但不能唱歌的速度"), ("椭圆机", "馆", 0, "对膝盖友好"), ("动感单车", "馆", 0, "对膝盖友好"),
          ("坡度快走（跑步机）", "馆", 0, "坡度 6%～10%，速度 5～6 公里每小时"), ("慢跑", "都", 1, "体重明显超标或膝盖不舒服的先不跑"),
          ("开合跳 / 原地高抬腿", "家", 1, "楼下有人的家里改成原地快走")]
DAYS = {2: ["周二", "周五"], 3: ["周一", "周三", "周五"], 4: ["周一", "周二", "周四", "周五"],
        5: ["周一", "周二", "周三", "周五", "周六"], 6: ["周一", "周二", "周三", "周四", "周五", "周六"]}
SPLITS = {
    "全身A": ["蹲", "推", "拉", "髋", "核心"], "全身B": ["髋", "推举", "下拉", "单腿", "核心"], "全身C": ["蹲", "推", "拉", "单腿", "核心", "核心"],
    "上肢": ["推", "拉", "推举", "下拉", "核心"], "下肢": ["蹲", "髋", "单腿", "髋", "核心"],
    "推": ["推", "推举", "推", "核心"], "拉": ["下拉", "拉", "拉", "核心"], "腿": ["蹲", "髋", "单腿", "核心"],
}
PLAN = {2: ["全身A", "全身B"], 3: ["全身A", "全身B", "全身C"], 4: ["上肢", "下肢", "上肢", "下肢"],
        5: ["上肢", "下肢", "推", "拉", "腿"], 6: ["推", "拉", "腿", "推", "拉", "腿"]}


def pick_ex(kind, place, level, limits, k, taken=()):
    safe = [e for e in EX if e[1] == kind and e[3] <= level
            and not (("膝" in limits and e[5]) or ("腰" in limits and e[6]) or ("肩" in limits and e[7]))]
    ok = [e for e in safe if e[2] in (place, "都")] or ([] if kind == "推举" and "肩" in limits else safe)
    if not ok:
        return None
    ok.sort(key=lambda e: -e[3])
    for n in range(len(ok)):
        e = ok[(k + n) % len(ok)]
        if e[0] not in taken:
            return e
    return None


def dose(goal, kind, week):
    sets = 2 if week == 1 else 3
    if kind == "核心":
        return sets, "30～45 秒" if week < 3 else "45～60 秒", "45 秒"
    if goal == "增肌":
        return (sets if week == 1 else 4 if week == 4 else 3), "8～12 次", "90 秒"
    if goal == "减脂":
        return sets, "12～15 次", "60 秒"
    return sets, "10～15 次", "60～90 秒"


def cmd_plan(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    goal = goal_of(a.goal)
    place = "馆" if a.place in ("健身房", "馆", "gym") else "家"
    level = 1 if a.level in ("有基础", "进阶", "1") else 0
    if a.days not in DAYS:
        raise hk.UserError("--days 写每周练几天：2～6（新手 2～3 天就够）")
    days = a.days
    if level == 0 and days > 4:
        print("⚠ 新手先每周 3 天，练一两个月习惯了再加；这次按 3 天排")
        days = 3
    limits = "".join(a.limit or [])
    if "肩" in limits and days > 4:
        print("⚠ 肩部不舒服时每周最多排 4 天；这次按 4 天排")
        days = 4
    full = ["全身A", "全身B", "全身C", "全身A"][:days]
    split = full if "肩" in limits or not level and days > 3 else PLAN[days]
    wd = DAYS[days]
    rows, used = [], {}
    for week in range(1, 5):
        for i, (dname, sname) in enumerate(zip(wd, split)):
            taken = set()
            for j, kind in enumerate(SPLITS[sname]):
                e = pick_ex(kind, place, level, limits, i + j + (week > 2), taken)
                if not e:
                    continue
                taken.add(e[0])
                sets, reps, rest = dose(goal, kind, week)
                used[e[0]] = e
                rows.append([f"第 {week} 周", dname, sname, e[0], sets, reps, rest, ""])
            mins = {"减脂": "20～30", "增肌": "10", "维持": "15～20"}[goal]
            c = [x for x in CARDIO if x[1] in (place, "都") and x[2] <= level and not ("膝" in limits and x[0] in ("慢跑", "开合跳 / 原地高抬腿"))]
            cx = c[(i + week) % len(c)]
            rows.append([f"第 {week} 周", dname, sname, f"有氧：{cx[0]}", 1, f"{mins} 分钟", "", ""])
        if goal == "减脂":
            rest_days = [d for d in ["周一", "周二", "周三", "周四", "周五", "周六", "周日"] if d not in wd][:2]
            for d in rest_days:
                rows.append([f"第 {week} 周", d, "活动日", "快走或骑车", 1, "30～45 分钟", "", ""])
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    f = hk.new_path(out / f"{goal}训练计划_{'健身房' if place == '馆' else '在家'}_{days}天.xlsx")
    wb = Workbook()
    thin = Side(style="thin", color="999999")
    bd = Border(top=thin, bottom=thin, left=thin, right=thin)
    hd = PatternFill("solid", fgColor="DCEBDD")

    def sheet(ws, head, data, widths):
        ws.append(head)
        for r in data:
            ws.append(r)
        for c, w in zip("ABCDEFGHIJ", widths):
            ws.column_dimensions[c].width = w
        for row in ws.iter_rows():
            for cell in row:
                cell.border = bd
                cell.alignment = Alignment(vertical="center", wrap_text=True)
        for cell in ws[1]:
            cell.font, cell.fill = Font(bold=True), hd
        ws.freeze_panes = "A2"
    ws = wb.active
    ws.title = "4周计划"
    sheet(ws, ["周", "哪天", "训练", "动作", "组数", "每组", "组间休息", "完成打 ✓"], rows, (8, 7, 8, 22, 6, 12, 10, 10))
    ws2 = wb.create_sheet("动作要点")
    sheet(ws2, ["动作", "练哪里", "要用", "要点"], [[e[0], e[8], e[4] or "不用器械", e[9]] for e in used.values()], (18, 16, 14, 70))
    ws3 = wb.create_sheet("说明")
    notes = [
        ["重量怎么选", "每组做到最后 2 次有点吃力、但动作不变形（还能再做 2 次左右）。轻松做完就下次加一点重量或次数，做不完就减"],
        ["第 1 周", "每个动作 2 组，重点学动作，不追重量"],
        ["第 2～4 周", "3 组；每周比上周多做 1～2 次或加一点重量。第 4 周做完可以重新生成下一个 4 周"],
        ["热身", "练前 5～8 分钟：快走或原地踏步 3 分钟，再做关节活动（转肩、转髋、空蹲 10 次）"],
        ["放松", "练后拉伸大腿前后侧、臀部、胸、背，每个部位 20～30 秒"],
        ["有氧", "减脂每周中等强度运动累计 150～300 分钟；平时每天走 6000～8000 步以上比单练一小时更管用"],
        ["休息", "同一个部位隔 48 小时再练；睡够 7 小时；肌肉酸痛两三天是正常的"],
        ["马上停下", "胸口痛或发闷、头晕眼花、心跳乱、关节刺痛，立刻停止；反复出现去医院"],
    ]
    if "肩" in limits:
        notes.append(["肩部", "卧推、俯卧撑、推肩这类推的动作先不排，用全身训练轮换；肩不疼了、医生说可以再加"])
    if limits:
        notes.append(["已避开", f"{'、'.join(x for x in ('膝', '腰', '肩') if x in limits)}部不适时容易加重的动作；做的时候仍然疼就停，去医院康复科或运动医学科看看"])
    sheet(ws3, ["", ""], notes, (14, 90))
    ws3.delete_rows(1)
    wb.save(f)
    print(f"已生成：{f}")
    print(f"每周 {days} 天（{'、'.join(wd)}），{'健身房' if place == '馆' else '在家'}，{'有基础' if level else '新手'}，目标{goal}")
    for i, (d, s) in enumerate(zip(wd, split)):
        names = [r[3] for r in rows if r[0] == "第 2 周" and r[1] == d]
        print(f"  {d}（{s}）：{'、'.join(names)}")
    return 0


# ---------------------------------------------------------------- 体重记录


def read_log(f):
    if f.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        ws = load_workbook(f, read_only=True, data_only=True).worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
    else:
        rows = [r for r in csv.reader(hk.read_text(f).splitlines())]
    if not rows:
        raise hk.UserError("记录是空的")
    head = [str(h or "").strip() for h in rows[0]]
    idate = next((i for i, h in enumerate(head) if "日期" in h or h.lower() == "date"), None)
    iw = next((i for i, h in enumerate(head) if "体重" in h or h.lower().startswith("weight")), None)
    iwa = next((i for i, h in enumerate(head) if "腰围" in h), None)
    if idate is None or iw is None:
        raise hk.UserError("表头要有「日期」和「体重」两列（log 命令能生成模板）")
    out = []
    for r in rows[1:]:
        d, w = (r[idate] if idate < len(r) else None), (r[iw] if iw < len(r) else None)
        if d in (None, "") or w in (None, ""):
            continue
        if isinstance(d, dt.datetime):
            d = d.date()
        elif not isinstance(d, dt.date):
            m = re.match(r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})", str(d).strip())
            if not m:
                continue
            d = dt.date(int(m[1]), int(m[2]), int(m[3]))
        try:
            w = float(str(w).replace("kg", "").replace("公斤", "").strip())
        except ValueError:
            continue
        if "斤" in head[iw] and "公斤" not in head[iw]:
            w /= 2
        wa = None
        if iwa is not None and iwa < len(r) and r[iwa] not in (None, ""):
            try:
                wa = float(r[iwa])
            except (TypeError, ValueError):
                wa = None
        out.append((d, w, wa))
    out.sort()
    return out


def cmd_log(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    f = hk.new_path(out / "体重记录.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "记录"
    ws.append(["日期", "体重（公斤）", "腰围（厘米）", "步数", "训练了吗", "备注"])
    for c in ws[1]:
        c.font = Font(bold=True)
    d0 = dt.date.today()
    for i in range(a.days):
        ws.append([d0 + dt.timedelta(days=i)])
        ws.cell(row=i + 2, column=1).number_format = "yyyy-mm-dd"
    for c, w in zip("ABCDEF", (12, 14, 14, 10, 10, 30)):
        ws.column_dimensions[c].width = w
    ws2 = wb.create_sheet("怎么称")
    for t in ["每天早上起床、上完厕所、吃早饭前称，穿差不多的衣服", "每天的数字会上下跳 0.5～1 公斤（喝水、吃咸、经期都会），看每周平均",
              "腰围：站直、正常呼气后，在肚脐上方一点（最细处）水平量一圈；一周量一次就行", "记满 2～3 周用 progress 命令看进度"]:
        ws2.append([t])
    ws2.column_dimensions["A"].width = 80
    wb.save(f)
    print(f"已生成：{f}（从今天起 {a.days} 天）")
    return 0


def cmd_progress(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".txt")
    data = read_log(f)
    span = (data[-1][0] - data[0][0]).days if data else 0
    if len(data) < 3 or span < 13:
        raise hk.UserError(f"只有 {len(data)} 次记录、前后 {span + 1 if data else 0} 天，至少记满 2 周再看，几天的波动说明不了什么")
    goal = goal_of(a.goal)
    start = data[0][0]
    weeks = {}
    for d, w, wa in data:
        k = (d - start).days // 7
        weeks.setdefault(k, []).append((w, wa))
    print(f"{f.name}：{len(data)} 次记录（{data[0][0]} ～ {data[-1][0]}）")
    print("周　　　 次数  平均（公斤）  比上周")
    avgs = []
    for k in sorted(weeks):
        ws = [x[0] for x in weeks[k]]
        m = sum(ws) / len(ws)
        diff = "" if not avgs else f"{m - avgs[-1][1]:+.2f}"
        d0 = start + dt.timedelta(days=7 * k)
        print(f"{d0:%m-%d} 起  {len(ws):>3}    {m:8.2f}      {diff}")
        avgs.append((k, m))
    pts = [(d, w) for d, w, _ in data if (data[-1][0] - d).days <= 28]
    if len(pts) < 3:
        pts = [(d, w) for d, w, _ in data]
    xs = [(d - pts[0][0]).days for d, _ in pts]
    ys = [w for _, w in pts]
    mx, my = sum(xs) / len(xs), sum(ys) / len(ys)
    rate = sum((x - mx) * (y - my) for x, y in zip(xs, ys)) / sum((x - mx) ** 2 for x in xs) * 7
    w = my
    pct = rate / w * 100
    print(f"\n最近 {(pts[-1][0] - pts[0][0]).days + 1} 天（{len(pts)} 次记录）平均每周 {rate:+.2f} 公斤（{pct:+.2f}%）")
    waists = [(d, wa) for d, _, wa in data if wa]
    if len(waists) >= 2:
        print(f"腰围 {waists[0][1]:.1f} → {waists[-1][1]:.1f} 厘米（{waists[-1][1] - waists[0][1]:+.1f}）")
    adj = 0
    if goal == "减脂":
        if pct < -1.0:
            print("掉得偏快（每周超过体重的 1%）：容易掉肌肉、没精神、反弹。每天加 100～200 千卡（多一份主食或一杯奶）。")
            adj = +150
        elif pct <= -0.25:
            print("速度合适，按现在的吃法和运动继续。")
        elif waists and len(waists) >= 2 and waists[-1][1] < waists[0][1] - 1:
            print("体重变化不大但腰围在小，多半是在长肌肉、掉脂肪，继续就好。")
        else:
            print("基本没动（每周不到 0.25%）。先老实对一遍：周末、零食、饮料、做菜的油有没有算进去？都算了的话：")
            print("  每天再少 100～150 千卡，或者每天多走 2000～3000 步，二选一，先试两周。")
            adj = -125
    elif goal == "增肌":
        if pct > 0.5:
            print("涨得偏快（每周超过 0.5%），多半是脂肪：每天少 100～200 千卡。")
            adj = -150
        elif pct >= 0.1:
            print("速度合适。看训练重量有没有在涨，有就继续。")
        else:
            print("体重没怎么涨：每天加 150～200 千卡（加一份主食或一杯奶加一把坚果）。")
            adj = +175
    else:
        print("体重稳定在 ±0.25% 以内就算维持住了。" if abs(pct) <= 0.25 else f"体重在{'涨' if pct > 0 else '降'}：每天{'少' if pct > 0 else '多'}吃 100 千卡左右。")
    if a.kcal and adj:
        print(f"→ 每天从 {a.kcal} 千卡调到 {a.kcal + adj} 千卡左右，两周后再看。")
    if a.chart:
        chart(f, data)
    return 0


def chart(f, data):
    from openpyxl import Workbook
    from openpyxl.chart import LineChart, Reference
    wb = Workbook()
    ws = wb.active
    ws.title = "体重"
    ws.append(["日期", "体重", "7 天平均"])
    ws_ = [w for _, w, _ in data]
    for i, (d, w, _) in enumerate(data):
        win = ws_[max(0, i - 6):i + 1]
        ws.append([d, w, round(sum(win) / len(win), 2) if i >= 6 else None])
        ws.cell(row=i + 2, column=1).number_format = "mm-dd"
    ch = LineChart()
    ch.title, ch.y_axis.title, ch.height, ch.width = "体重变化", "公斤", 9, 20
    ch.add_data(Reference(ws, min_col=2, max_col=3, min_row=1, max_row=len(data) + 1), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=len(data) + 1))
    lo, hi = min(ws_), max(ws_)
    ch.y_axis.scaling.min, ch.y_axis.scaling.max = int(lo - 1), int(hi + 2)
    ch.y_axis.delete = ch.x_axis.delete = False
    ws.add_chart(ch, "E2")
    g = hk.new_path(f.with_name(f"{f.stem}_曲线.xlsx"))
    wb.save(g)
    print(f"曲线：{g}")


# ---------------------------------------------------------------- 食物热量

# 每 100 克可食部：千卡、蛋白质、脂肪、碳水（参考中国食物成分表等，同一种食物品种和做法不同会差不少）
FOOD = {
    "米饭": (116, 2.6, 0.3, 25.9), "大米": (346, 7.4, 0.8, 77.9), "馒头": (223, 7.0, 1.1, 47.0), "面条": (110, 3.9, 0.4, 24.0),
    "挂面": (346, 10.3, 0.6, 75.6), "白粥": (46, 1.1, 0.3, 9.8), "小米粥": (46, 1.4, 0.7, 8.4), "燕麦片": (367, 15.0, 6.7, 61.6),
    "全麦面包": (246, 8.5, 3.4, 46.0), "白面包": (265, 8.3, 5.1, 49.0), "玉米": (112, 4.0, 1.2, 22.8), "红薯": (86, 1.6, 0.1, 20.1),
    "土豆": (77, 2.0, 0.1, 17.5), "包子": (227, 7.9, 8.9, 29.6), "饺子": (220, 8.7, 9.6, 24.5), "方便面": (473, 9.5, 21.1, 61.6),
    "油条": (388, 6.9, 17.6, 51.0),
    "鸡蛋": (144, 13.3, 8.8, 2.8), "牛奶": (54, 3.0, 3.2, 3.4), "脱脂牛奶": (33, 3.4, 0.2, 4.8), "酸奶": (72, 2.5, 2.7, 9.3),
    "无糖酸奶": (61, 3.5, 3.3, 4.7), "豆浆": (31, 2.9, 1.6, 1.2), "豆腐": (84, 6.6, 5.3, 3.4), "豆腐干": (142, 16.2, 3.6, 11.5),
    "鸡胸肉": (133, 19.4, 5.0, 2.5), "鸡腿": (181, 16.0, 13.0, 0.0), "猪里脊": (155, 20.2, 7.9, 0.7), "猪肉": (395, 13.2, 37.0, 2.4),
    "牛肉": (106, 20.2, 2.3, 1.2), "羊肉": (118, 20.5, 3.9, 0.2), "三文鱼": (139, 17.2, 7.8, 0.0), "草鱼": (113, 16.6, 5.2, 0.0),
    "虾": (93, 18.6, 0.8, 2.8), "乳清蛋白粉": (400, 78.0, 6.0, 8.0),
    "西兰花": (36, 4.1, 0.6, 4.3), "白菜": (18, 1.5, 0.1, 3.2), "菠菜": (28, 2.6, 0.3, 4.5), "黄瓜": (16, 0.8, 0.2, 2.9),
    "番茄": (20, 0.9, 0.2, 4.0), "生菜": (15, 1.3, 0.3, 2.0), "胡萝卜": (39, 1.0, 0.2, 8.8), "青菜": (20, 1.6, 0.3, 3.0),
    "苹果": (53, 0.4, 0.2, 13.7), "香蕉": (93, 1.4, 0.2, 22.0), "橙子": (48, 0.8, 0.2, 11.1), "西瓜": (31, 0.5, 0.1, 6.8),
    "葡萄": (45, 0.5, 0.2, 10.3), "牛油果": (161, 2.0, 15.3, 7.4),
    "花生": (574, 24.8, 44.3, 21.7), "核桃": (627, 14.9, 58.8, 19.1), "食用油": (899, 0.0, 99.9, 0.0), "白糖": (400, 0.0, 0.0, 99.9),
    "可乐": (43, 0.0, 0.0, 10.8), "啤酒": (32, 0.4, 0.0, 3.0), "薯片": (536, 7.0, 34.6, 53.0), "巧克力": (589, 4.3, 40.1, 53.4),
}
UNIT = {("鸡蛋", "个"): 50, ("牛奶", "盒"): 250, ("牛奶", "杯"): 250, ("脱脂牛奶", "盒"): 250, ("豆浆", "杯"): 300,
        ("米饭", "碗"): 150, ("馒头", "个"): 100, ("包子", "个"): 80, ("饺子", "个"): 20, ("苹果", "个"): 200, ("香蕉", "根"): 100,
        ("橙子", "个"): 150, ("酸奶", "杯"): 150, ("无糖酸奶", "杯"): 150, ("可乐", "罐"): 330, ("啤酒", "瓶"): 500, ("啤酒", "罐"): 330,
        ("油条", "根"): 70, ("食用油", "勺"): 10, ("白粥", "碗"): 250, ("小米粥", "碗"): 250, ("乳清蛋白粉", "勺"): 30,
        ("玉米", "根"): 150, ("红薯", "个"): 200, ("鸡腿", "个"): 100, ("方便面", "包"): 100}


def cmd_food(a):
    toks = a.items
    if len(toks) % 2:
        raise hk.UserError("写成「食物 分量」成对：米饭 150 鸡蛋 2个 牛奶 1盒（分量不写单位就是克）")
    rows, tot, miss = [], [0.0] * 4, []
    for name, q in zip(toks[::2], toks[1::2]):
        key = name if name in FOOD else next((k for k in FOOD if k in name or name in k), None)
        m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*(克|g|ml|毫升)?([^\d]*)", q.strip())
        if not m:
            raise hk.UserError(f"「{q}」看不懂：写 150（克）或 2个、1碗")
        if not key:
            miss.append(f"{name} {q}")
            continue
        n, unit = float(m[1]), m[3].strip()
        if unit in ("斤", "两", "公斤", "kg"):
            grams = n * {"斤": 500, "两": 50, "公斤": 1000, "kg": 1000}[unit]
        elif unit:
            g = UNIT.get((key, unit))
            if not g:
                raise hk.UserError(f"「{key}」不知道 1{unit} 多重，写成克数")
            grams = n * g
        else:
            grams = n
        v = [x * grams / 100 for x in FOOD[key]]
        tot = [s + x for s, x in zip(tot, v)]
        rows.append((key, grams, v))
    if rows:
        print("食物　　　　    克数    千卡  蛋白质    脂肪    碳水")
        for k, g, v in rows:
            print(f"{k}{'　' * max(0, 6 - len(k))}{g:8.0f}  {v[0]:6.0f}  {v[1]:6.1f}  {v[2]:6.1f}  {v[3]:6.1f}")
        print(f"合计{'　' * 4}{sum(r[1] for r in rows):8.0f}  {tot[0]:6.0f}  {tot[1]:6.1f}  {tot[2]:6.1f}  {tot[3]:6.1f}")
    if miss:
        print(f"\n表里没有、没算进去：{'、'.join(miss)}。有包装的看营养成分表（能量千焦 ÷ 4.18 = 千卡），没有的按相近的食物估")
        print(f"表里有：{'、'.join(FOOD)}")
    print("参考值：同一种食物品种、做法不同差得不少（炒菜的油要另算，1 勺约 10 克 90 千卡），有包装的以包装为准。")
    return 0


def doctor():
    import openpyxl  # noqa: F401
    print(f"Python {sys.version.split()[0]}；Excel 组件：有")
    print("这个技能不联网、不用 Key，身体数据不上传。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="fit.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("calc", help="算 BMI、消耗、每天吃多少")
    c.add_argument("--sex", required=True)
    c.add_argument("--age", type=int, required=True)
    c.add_argument("--height", type=float, required=True, help="厘米")
    c.add_argument("--weight", type=float, required=True, help="公斤")
    c.add_argument("--activity", type=int, default=2, help="1 久坐 2 轻度 3 中度 4 较高 5 很高")
    c.add_argument("--goal", default="减脂")
    c.add_argument("--target", type=float, help="目标体重（公斤）")
    c.add_argument("--bodyfat", type=float, help="体脂率 %%（体脂秤或测过的）")
    c.add_argument("--waist", type=float, help="腰围（厘米）")
    c.add_argument("--pace", choices=["慢", "中", "快"], help="减脂速度：每周体重的 0.5%% / 0.75%% / 1%%")
    c.add_argument("--special", action="store_true", help="孕期或哺乳期")
    c = s.add_parser("plan", help="出 4 周训练计划 Excel")
    c.add_argument("--goal", default="减脂")
    c.add_argument("--days", type=int, default=3)
    c.add_argument("--place", default="家里", help="家里 / 健身房")
    c.add_argument("--level", default="新手", help="新手 / 有基础")
    c.add_argument("--limit", nargs="+", help="哪里不舒服要避开：膝 腰 肩")
    c.add_argument("--out")
    c = s.add_parser("log", help="生成体重记录表")
    c.add_argument("--days", type=int, default=56)
    c.add_argument("--out")
    c = s.add_parser("progress", help="按体重记录看进度")
    c.add_argument("file")
    c.add_argument("--goal", default="减脂")
    c.add_argument("--kcal", type=int, help="现在每天吃多少千卡")
    c.add_argument("--chart", action="store_true", help="另出一份带曲线的 Excel")
    c = s.add_parser("food", help="算一餐的热量")
    c.add_argument("items", nargs="+")
    return hk.run(p, {"calc": cmd_calc, "plan": cmd_plan, "log": cmd_log, "progress": cmd_progress, "food": cmd_food}, argv)


if __name__ == "__main__":
    sys.exit(main())
