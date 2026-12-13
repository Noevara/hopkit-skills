"""养猫·养狗：疫苗驱虫日程（Excel + 手机日历）、每天喂多少、能不能吃、症状先分轻重、几岁相当于人几岁。
本机运行，免费，不联网。只是一般养宠常识，不替代兽医诊断。"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
import uuid
from pathlib import Path

import hk_route as hk

KIND = {"猫": "猫", "猫咪": "猫", "喵": "猫", "cat": "猫", "狗": "狗", "犬": "狗", "狗狗": "狗", "dog": "狗"}
CORE = {"猫": "猫三联", "狗": "犬核心疫苗（四联 / 六联 / 八联）"}
WEEK = dt.timedelta(weeks=1)
DAY = dt.timedelta(days=1)


def kind_of(s):
    k = KIND.get(str(s or "").strip().lower())
    if not k:
        raise hk.UserError("--kind 写 猫 或 狗")
    return k


def day_of(s, what="日期"):
    m = re.fullmatch(r"\s*(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?\s*", str(s or ""))
    try:
        return dt.date(int(m[1]), int(m[2]), int(m[3])) if m else None
    except ValueError:
        return None


def need_day(s, what):
    d = day_of(s)
    if not d:
        raise hk.UserError(f"{what} 写成 2026-09-01")
    return d


def age_days(s):
    """3个月、10周、2岁、1岁半、1年3个月 → 天数"""
    t = str(s or "").replace(" ", "")
    if not t:
        return None
    total, hit = 0.0, False
    for n, u in re.findall(r"(\d+(?:\.\d+)?)(岁|年|个月|月|周|天)", t):
        total += float(n) * {"岁": 365, "年": 365, "个月": 30.4, "月": 30.4, "周": 7, "天": 1}[u]
        hit = True
    if "半" in t and re.search(r"(岁|年)半", t):
        total += 182
        hit = True
    if not hit:
        if re.fullmatch(r"\d+(\.\d+)?", t):
            return float(t) * 365
        return None
    return total


def birth_of(a, today):
    if a.birth:
        b = need_day(a.birth, "--birth")
        if b > today:
            raise hk.UserError("--birth 晚于今天")
        return b, False
    if a.age:
        d = age_days(a.age)
        if d is None:
            raise hk.UserError("--age 写成 3个月、10周、2岁、1岁半")
        return today - dt.timedelta(days=round(d)), True
    raise hk.UserError("给出生日期 --birth 2026-09-01，或现在多大 --age 3个月（不知道就写个大概）")


def ago(days):
    if days < 70:
        return f"{days // 7} 周"
    if days < 365:
        return f"{days / 30.4:.0f} 个月"
    y, m = divmod(round(days / 30.4), 12)
    return f"{y} 岁" + (f" {m} 个月" if m else "")


def plan_items(k, birth, today, core_done, last_core, rabies, deworm, outdoor, end):
    items = []

    def add(d, what, note, kind="疫苗"):
        items.append([d, kind, what, note])

    def due(d, what, note, kind, step):
        """从 d 开始每 step 天一次；过期的只补一次（挪到今天）"""
        if d < today:
            add(today, what, f"{note}（本该 {d} 做，已经过了，尽快补）", kind)
            d = today + dt.timedelta(days=step)
        while d <= end:
            add(d, what, note, kind)
            d += dt.timedelta(days=step)

    W16 = 16 * 7
    n = core_done or 0
    done = n >= 3 or (n >= 2 and (last_core - birth).days >= W16)
    if done:
        series_end = last_core
    else:
        d = max(last_core + 4 * WEEK, today) if last_core else max(today + WEEK, birth + 8 * WEEK)
        long_gap = last_core and (today - last_core).days > 6 * 7
        while True:
            d = max(d, birth + 8 * WEEK)
            n += 1
            note = f"第 {n} 针"
            if n == 1:
                note += "（到家先观察 1～2 周、驱完虫、精神食欲正常再打）"
            if long_gap:
                note += f"（离上一针已经 {(today - last_core).days // 7} 周，问医院是接着打还是重新开始）"
                long_gap = False
            last = (d - birth).days >= W16 and n >= 2
            if last:
                note += "，首免最后一针"
            add(d, CORE[k], note)
            if last:
                break
            d += 4 * WEEK
        series_end = d
    due(series_end + dt.timedelta(days=365), CORE[k], "加强针（每年还是 1～3 年一次，按医院建议）", "疫苗", 365)
    reg = "；办养犬登记要狂犬免疫证明" if k == "狗" else ""
    if rabies:
        due(rabies + dt.timedelta(days=365), "狂犬疫苗", "年度加强" + reg, "疫苗", 365)
    else:
        r = max(birth + dt.timedelta(days=W16), today if done else series_end)
        add(r, "狂犬疫苗", "第一针（可以和最后一针核心疫苗同一天，也可以晚 1～2 周，按医院）" + reg)
        due(r + dt.timedelta(days=365), "狂犬疫苗", "年度加强" + reg, "疫苗", 365)
    # 体内驱虫：8 周前每 2 周，半岁前每月，之后每 3 个月
    first = birth + dt.timedelta(days=14 if k == "狗" else 21)

    def step_at(d):
        age = (d - birth).days
        return 14 if age < 56 else 30 if age < 183 else 91

    d = deworm + dt.timedelta(days=step_at(deworm)) if deworm else max(today, first)
    note = "按体重选药，看说明书的最小月龄和体重"
    if d < today:
        add(today, "体内驱虫", f"{note}（本该 {d} 做，已经过了，尽快补）", "驱虫")
        d = today + dt.timedelta(days=step_at(today))
    while d <= end:
        add(d, "体内驱虫", note, "驱虫")
        d += dt.timedelta(days=step_at(d))
    d = max(today, birth + 8 * WEEK)
    step = 30 if (k == "狗" or outdoor) else 91
    while d <= end:
        add(d, "体外驱虫", "防跳蚤、蜱虫" + ("；猫绝不能用狗用的体外驱虫药（含氯菊酯的会中毒）" if k == "猫" else "；夏天、常去草地每月一次"), "驱虫")
        d += dt.timedelta(days=step)
    sp = birth + dt.timedelta(days=152 if k == "猫" else 183)
    if sp >= today:
        add(sp, "问绝育", "猫一般 5～6 个月；狗看体型，大型犬医院可能建议 1 岁以后", "其他")
    d = birth + dt.timedelta(days=365)
    while d <= end:
        old = (d - birth).days >= 7 * 365
        if d >= today:
            add(d, "体检", "老年体检（查血、尿、牙）" if old else "年度体检（满 7 岁后半年一次）", "其他")
        d += dt.timedelta(days=182 if old else 365)
    items.sort(key=lambda x: (x[0], x[1]))
    return items


def write_ics(path, name, items):
    now = dt.datetime.now(dt.timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//pet-plan//CN", "CALSCALE:GREGORIAN", "METHOD:PUBLISH"]
    for d, kind, what, note in items:
        lines += ["BEGIN:VEVENT", f"UID:{uuid.uuid4()}", f"DTSTAMP:{now}",
                  f"DTSTART;VALUE=DATE:{d:%Y%m%d}", f"DTEND;VALUE=DATE:{d + DAY:%Y%m%d}",
                  f"SUMMARY:{esc(name + ' ' + what)}", f"DESCRIPTION:{esc(note)}",
                  "BEGIN:VALARM", "ACTION:DISPLAY", f"DESCRIPTION:{esc(name + ' ' + what)}", "TRIGGER:-PT15H", "END:VALARM",
                  "END:VEVENT"]
    lines.append("END:VCALENDAR")
    path.write_bytes(b"".join(fold(x) for x in lines))


def fold(line):
    out, cur = [], b""
    for ch in line:
        b = ch.encode("utf-8")
        if len(cur) + len(b) > (75 if not out else 74):
            out.append(cur)
            cur = b""
        cur += b
    out.append(cur)
    return b"\r\n ".join(out) + b"\r\n"


def esc(s):
    return str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def cmd_plan(a):
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    k = kind_of(a.kind)
    today = need_day(a.today, "--today") if a.today else dt.date.today()
    birth, guess = birth_of(a, today)
    last_core = need_day(a.last_core, "--last-core") if a.last_core else None
    rabies = need_day(a.rabies, "--rabies") if a.rabies else None
    deworm = need_day(a.deworm, "--deworm") if a.deworm else None
    if a.core is not None and not 0 <= a.core <= 6:
        raise hk.UserError("--core 写打过几针（0～6）")
    if a.core and not last_core:
        raise hk.UserError("打过几针就要给最后一针的日期：--last-core 2026-11-01")
    years = a.years
    if not 1 <= years <= 5:
        raise hk.UserError("--years 写 1～5")
    end = today + dt.timedelta(days=round(365 * years))
    items = plan_items(k, birth, today, a.core, last_core, rabies, deworm, a.outdoor, end)
    name = a.name or k
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "日程"
    ws.append(["日期", "类别", "项目", "说明", "做了打勾", "实际日期", "医院 / 药名 / 批号"])
    red = PatternFill("solid", fgColor="FCE4D6")
    for d, kind, what, note in items:
        ws.append([d.isoformat(), kind, what, note, "", "", ""])
        if "已经过了" in note or "离上一针" in note:
            for c in ws[ws.max_row]:
                c.fill = red
    for c in ws[1]:
        c.font = Font(bold=True)
    for col, w in zip("ABCDEFG", (12, 8, 30, 60, 9, 12, 22)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    w = wb.create_sheet("体重记录")
    w.append(["日期", "体重（kg）", "吃的什么、多少", "精神 / 便便", "备注"])
    w.append([today.isoformat(), "", "", "", ""])
    for col, wd in zip("ABCDE", (12, 10, 30, 16, 20)):
        w.column_dimensions[col].width = wd
    n = wb.create_sheet("说明")
    for t in [f"{name}（{k}），出生 {birth}{'（按年龄估的）' if guess else ''}，今天 {ago((today - birth).days)}",
              "疫苗日程按常见的做法排：核心疫苗满 8 周开始，每 3～4 周一针，最后一针要在满 16 周以后；之后 1 年加强一次。",
              "每家医院、每种疫苗的安排不完全一样，以医院给的为准；把实际打的日期记在「实际日期」里。",
              "刚到家先观察 1～2 周、驱完虫、精神食欲正常再打疫苗；打完一周内不洗澡、少折腾，留意脸肿、呕吐、呼吸急，有就马上回医院。",
              "驱虫药按体重选，看清最小月龄和体重；猫不能用狗用的体外驱虫药。",
              "红底的是过期要补的：补打、补驱前问医院要不要重新开始。"]:
        n.append([t])
    n.column_dimensions["A"].width = 100
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    out.mkdir(parents=True, exist_ok=True)
    f = hk.new_path(out / f"{name}_疫苗驱虫日程.xlsx")
    wb.save(f)
    g = hk.new_path(out / f"{name}_疫苗驱虫日程.ics")
    write_ics(g, name, items)
    print(f"{name}{'（' + k + '）' if name != k else ''}：出生 {birth}{'（按年龄估的）' if guess else ''}，今天 {ago((today - birth).days)}；排到 {end}")
    late = [x for x in items if "已经过了" in x[3] or "离上一针" in x[3]]
    if late:
        print(f"⚠ {len(late)} 项过期了要补：" + "；".join(x[2] for x in late) + "。补打前问医院要不要重新开始")
    print("最近要做的：")
    for d, kind, what, note in [x for x in items if x[0] >= today][:6]:
        print(f"  {d}（{(d - today).days} 天后）{what}：{note}")
    cnt = {}
    for x in items:
        cnt[x[1]] = cnt.get(x[1], 0) + 1
    print("共 " + "、".join(f"{v} 次{k2}" for k2, v in cnt.items()))
    print(f"✔ {f}")
    print(f"✔ {g}（手机或电脑日历导入，每项提前一天晚上 9 点提醒）")
    return 0


def rer(w):
    return 70 * w ** 0.75


def cmd_feed(a):
    k = kind_of(a.kind)
    w = a.weight
    if not 0.2 <= w <= 100:
        raise hk.UserError("--weight 写公斤，0.2～100")
    if k == "猫" and w > 15:
        raise hk.UserError("猫的体重一般在 15 公斤以下，看看是不是写成了斤（1 公斤 = 2 斤）")
    days = age_days(a.age) if a.age else None
    if a.age and days is None:
        raise hk.UserError("--age 写成 3个月、2岁")
    if days is not None and days < 42:
        raise hk.UserError("不到 6 周的还在吃奶或刚断奶，喂奶糕、幼猫幼犬奶粉，量按包装和医院说的来，不用这个算")
    ideal = a.ideal
    note = []
    if a.bcs:
        if not 1 <= a.bcs <= 9:
            raise hk.UserError("--bcs 写 1～9（4～5 是正好）")
        if a.bcs > 5 and not ideal:
            ideal = round(w / (1 + 0.1 * (a.bcs - 5)), 1)
            note.append(f"体况 {a.bcs} 分，按每多 1 分约重 10% 估，理想体重约 {ideal} kg")
        if a.bcs < 4:
            note.append(f"体况 {a.bcs} 分偏瘦，先去医院查查有没有病（甲亢、肾病、寄生虫），再加量")
    if not a.bcs and not ideal and ((k == "猫" and w > 7) or (k == "狗" and w > 45)):
        note.append("这个体重可能偏胖，摸一下肋骨（轻按能摸到、看不到是正好），胖了用 --bcs 体况分 或 --ideal 理想体重重算")
    goal = a.goal
    if ideal and not goal:
        goal = "减重" if ideal < w * 0.97 else "增重" if ideal > w * 1.03 else "维持"
    goal = goal or "维持"
    if goal not in ("维持", "减重", "增重"):
        raise hk.UserError("--goal 写 维持、减重、增重")
    young = days is not None and days < 365 if k == "猫" else days is not None and days < (548 if w >= 20 else 365)
    senior = days is not None and days >= (11 if k == "猫" else 8) * 365
    if a.special:
        raise hk.UserError("怀孕、哺乳期吃得多（哺乳期可以到平时的 2～4 倍），一般自由采食幼猫 / 幼犬粮，量请医院按体重变化定")
    base = rer(w)
    if young:
        f = 3.0 if days < 120 else (2.5 if k == "猫" else 2.0)
        why = "幼年长身体"
        if goal == "减重":
            note.append("还在长身体，不按减重算；胖了先少给零食、多玩")
            goal = "维持"
    elif goal == "减重":
        ideal = ideal or round(w * 0.9, 1)
        base = rer(ideal)
        f = 0.8 if k == "猫" else 1.0
        why = f"按理想体重 {ideal} kg 减重"
    elif goal == "增重":
        ideal = ideal or round(w * 1.1, 1)
        base = rer(ideal)
        f = 1.3 if k == "猫" else 1.7
        why = f"按目标体重 {ideal} kg 慢慢增重"
    else:
        if k == "猫":
            f = 1.0 if a.lazy else 1.2 if a.neutered else 1.4
        else:
            f = 1.3 if a.lazy else 1.6 if a.neutered else 1.8
            if a.active:
                f = 2.0
        why = ("绝育" if a.neutered else "没绝育") + ("、不爱动" if a.lazy else "、很爱运动" if a.active and k == "狗" else "") + "的成年" + k
    kcal = base * f
    dry = a.dry or (3800 if k == "猫" else 3600)
    wet_kcal = 0.0
    if a.wet:
        wet_kcal = a.wet * (a.wet_kcal or (90 if k == "猫" else 100)) / 100
    left = kcal * 0.9 - wet_kcal
    print(f"{k}，{w} kg{('，' + ago(round(days))) if days is not None else ''}；{why}")
    print(f"每天大约要 {kcal:,.0f} 千卡（静息 {rer(w if base == rer(w) else ideal):,.0f} × {f}）")
    if left <= 0:
        print(f"  湿粮 {a.wet:.0f} 克已经够了（约 {wet_kcal:,.0f} 千卡），不用再加干粮")
    else:
        g = left / dry * 1000
        print(f"  干粮：每天约 {g:,.0f} 克（按每公斤 {dry:,.0f} 千卡算，零食留 10%）" + (f"，另外湿粮 {a.wet:.0f} 克（约 {wet_kcal:,.0f} 千卡）" if a.wet else ""))
        meals = 4 if (young and days < 120) else 3 if young else 2
        if k == "猫" and not young:
            meals = "2～3"
        print(f"  分 {meals} 顿；零食每天不超过 {kcal * 0.1:,.0f} 千卡")
    water = w * (50 if k == "猫" else 55)
    print(f"  每天喝水（含湿粮里的水）大约 {water:,.0f} 毫升" + ("；猫不爱喝水的多给湿粮、多放几个水碗" if k == "猫" else ""))
    if goal == "减重":
        lo, hi = (0.005, 0.01) if k == "猫" else (0.01, 0.02)
        weeks = (w - ideal) / (w * (lo + hi) / 2) if ideal < w else 0
        print(f"  减重：每周掉体重的 {lo:.1%}～{hi:.0%}（约 {w * lo * 1000:,.0f}～{w * hi * 1000:,.0f} 克）就好，到 {ideal} kg 大约 {weeks:.0f} 周；每 2 周称一次再调")
        if k == "猫":
            note.append("猫不能饿着减肥：一两天不吃就可能得脂肪肝，量要慢慢减")
    if senior:
        note.append("老年了，体重掉得快、喝水变多要去医院查（肾、甲状腺、糖尿病）")
    for t in note:
        print(f"  ⚠ {t}")
    print("这是按常用公式估的，同样体重的个体能差 20%；看包装上的「代谢能（千卡/公斤）」用 --dry 写进来更准，按 2～4 周的体重变化再调。")
    return 0


# (名称, 别名, 猫, 狗, 说明)；级别：毒 = 不能吃，少 = 少量可以，可 = 可以
FOODS = [
    ("巧克力", "可可 黑巧", "毒", "毒", "可可碱会让心跳乱、抽搐，越黑越毒"),
    ("葡萄", "葡萄干 提子", "毒", "毒", "狗吃了可能急性肾衰，几颗也可能出事；猫也不要给"),
    ("洋葱", "葱 大蒜 蒜 韭菜 蒜苗 洋葱圈", "毒", "毒", "破坏红细胞引起贫血，熟的、粉末、汤里的都算；猫更敏感"),
    ("木糖醇", "无糖口香糖 无糖糖果 代糖", "毒", "毒", "狗吃了血糖骤降、肝衰竭，看花生酱、口香糖配料表"),
    ("酒", "啤酒 白酒 酒精 生面团 酵母面团", "毒", "毒", "一点点就可能酒精中毒；生面团在肚子里发酵也会产生酒精"),
    ("咖啡", "茶 奶茶 可乐 能量饮料 咖啡因", "毒", "毒", "咖啡因中毒"),
    ("夏威夷果", "澳洲坚果", "毒", "毒", "狗吃了会无力、发抖、发烧"),
    ("牛油果", "鳄梨", "少", "少", "果肉少量一般没事，果核会堵肠子，皮和叶不要给"),
    ("百合", "百合花 萱草 黄花菜", "毒", "少", "猫：花、叶、花粉、花瓶里的水都可能引起急性肾衰，吃了立刻去医院"),
    ("人用药", "布洛芬 对乙酰氨基酚 扑热息痛 感冒药 退烧药 止痛药 阿司匹林", "毒", "毒", "猫吃一片对乙酰氨基酚就可能致命；不要自己喂人吃的药"),
    ("熟骨头", "鸡骨头 鱼刺 骨头", "毒", "毒", "熟骨头容易碎成尖片，扎伤、堵塞肠胃"),
    ("果核", "桃核 杏核 樱桃核 李子核 苹果籽 芒果核", "毒", "毒", "核和籽含氰苷，还会堵肠子；果肉去核后少量可以"),
    ("生鸡蛋", "生蛋 生蛋清", "少", "少", "可能带沙门氏菌；煮熟的可以"),
    ("牛奶", "奶 纯牛奶", "少", "少", "很多猫狗乳糖不耐，喝了拉肚子；宠物专用奶可以"),
    ("咸的", "腊肉 火腿 咸菜 薯片 卤味 剩菜 火锅", "毒", "毒", "盐多、调料多，伤肾、胰腺炎（尤其肥肉）"),
    ("肥肉", "五花肉 炸鸡 油炸", "少", "毒", "油大容易得胰腺炎，狗尤其要小心"),
    ("生肉", "生鱼 生鸡肉 生肉", "少", "少", "可能带细菌、寄生虫；生骨肉喂养要专门学过再做"),
    ("金枪鱼罐头", "人吃的罐头", "少", "少", "人吃的罐头盐和油多，偶尔一点可以，不能当饭"),
    ("狗粮", "", "少", "可", "猫长期吃狗粮会缺牛磺酸，伤心脏和眼睛"),
    ("猫粮", "", "可", "少", "狗偶尔吃一点没事，猫粮脂肪蛋白高，狗长期吃容易胖、胰腺炎"),
    ("线", "毛线 绳子 橡皮筋 缝衣针 丝带 头绳", "毒", "毒", "吞下去会缠住肠子；露在嘴外或屁股外不要拉，马上去医院"),
    ("精油", "茶树油 香薰 薄荷油 柑橘精油", "毒", "少", "猫肝脏代谢不了很多精油，香薰机也别对着猫"),
    ("植物", "绿萝 滴水观音 万年青 郁金香 水仙 杜鹃 夹竹桃 铁树 苏铁", "毒", "毒", "嘴巴灼伤、呕吐，夹竹桃伤心脏、苏铁伤肝；猫咬叶子的家里别养"),
    ("鸡胸肉", "鸡肉 熟鸡肉", "可", "可", "煮熟、不放盐和调料"),
    ("熟鸡蛋", "鸡蛋 蛋黄", "可", "可", "煮熟的，一周两三个就好"),
    ("胡萝卜", "", "可", "可", "煮熟或切小块"),
    ("南瓜", "", "可", "可", "煮熟、不放糖，便秘时少量有帮助"),
    ("西兰花", "花椰菜", "少", "少", "煮熟少量，吃多了胀气"),
    ("黄瓜", "", "可", "可", "切小块"),
    ("苹果", "", "可", "可", "去核去籽"),
    ("香蕉", "", "少", "少", "糖多，少量"),
    ("蓝莓", "", "可", "可", ""),
    ("西瓜", "", "少", "少", "去皮去籽，少量"),
    ("草莓", "", "少", "少", "少量"),
    ("梨", "", "少", "少", "去核去籽，少量"),
    ("米饭", "大米 白米饭", "少", "可", "煮软；猫是肉食动物，米饭只能少量"),
    ("三文鱼", "鱼肉 熟鱼", "可", "可", "煮熟、去刺"),
    ("酸奶", "", "少", "少", "无糖的少量，有的会拉肚子"),
    ("番茄", "西红柿", "少", "少", "熟透的红番茄少量；青番茄和茎叶不要"),
    ("玉米", "", "少", "少", "玉米粒少量可以，玉米芯会堵肠子"),
    ("花生酱", "", "少", "少", "先看配料表没有木糖醇，盐少的少量"),
    ("猫草", "猫薄荷", "可", "少", "给猫的"),
    ("坚果", "花生 核桃 杏仁 开心果 瓜子", "少", "少", "油大不好消化，加了盐的不要；夏威夷果狗不能吃"),
    ("柑橘", "橘子 橙子 柚子 柠檬", "少", "少", "猫一般不吃，狗少量果肉可以，皮和籽不要"),
    ("菠萝", "", "少", "少", "少量果肉"),
    ("豆腐", "", "少", "少", "少量没事，不要调味"),
]
LV = {"毒": "✘ 不能吃", "少": "⚠ 少量可以", "可": "✔ 可以"}


def cmd_eat(a):
    k = kind_of(a.kind)
    idx = 2 if k == "猫" else 3
    words = [w for x in a.food for w in re.split(r"[，,、\s]+", x) if w]
    if not words:
        raise hk.UserError("写要查的食物，比如 eat --kind 狗 葡萄 苹果")
    miss = []
    for w in words:
        hit = [r for r in FOODS if w == r[0] or w in r[1].split() or (len(w) >= 2 and (w in r[0] or r[0] in w))]
        if not hit:
            hit = [r for r in FOODS if any(len(x) >= 2 and (x in w or w in x) for x in r[1].split())]
        if not hit:
            miss.append(w)
            continue
        r = hit[0]
        print(f"{w}：{LV[r[idx]]}" + (f"（{r[0]}类）" if w != r[0] else "") + (f" —— {r[4]}" if r[4] else ""))
    if miss:
        print(f"没查到：{'、'.join(miss)}。拿不准的先别给，问医院。")
    if any(re.search("吃了|误食|已经", x) for x in a.food) or a.ate:
        print("\n已经吃了不能吃的：记下吃了什么、多少、多久前，带上包装，马上去医院；不要自己催吐（猫狗催吐要医生做）。")
    print("零食加起来不超过每天热量的 10%；新的东西先给一点，看一两天有没有吐、拉。")
    return 0


# (关键词, 级别, 物种(None=都算), 说明)；1 立刻去医院，2 今天去，3 观察 24 小时，4 在家看
RULES = [
    (r"尿不出|尿闭|蹲.{0,4}(猫砂|砂盆).{0,6}(没|不|很久)|频繁.{0,2}(蹲|跑).{0,2}(猫砂|砂盆|厕所)|一直蹲|尿不出来", 1, "猫", "尿不出来（尤其公猫）可能是尿道堵住了，几个小时就会危及生命"),
    (r"呼吸困难|喘不上|张嘴呼吸|张口呼吸|呼吸很快|舌头发紫|牙龈发紫|牙龈发白|喘得厉害", 1, None, "呼吸困难、舌头牙龈发紫发白是急症；猫张嘴喘气本身就不正常"),
    (r"抽搐|抽筋|昏迷|叫不醒|口吐白沫|晕倒", 1, None, "抽搐、昏迷要马上去，路上别往嘴里塞东西"),
    (r"后腿.{0,3}(瘫|拖|动不了|不能动)|突然瘫|站不起来|走不了路", 1, None, "突然瘫、站不起来；猫后腿突然瘫、脚冰凉可能是血栓"),
    (r"(吃|吞|舔|啃|误食).{0,6}(百合|巧克力|葡萄|木糖醇|洋葱|大蒜|药|老鼠药|杀虫剂|防冻液|消毒水|84|精油|电池|夹竹桃|铁树)", 1, None, "吃了有毒的东西：带上包装，马上去，越早处理越好；不要自己催吐"),
    (r"(吞|吃|咽).{0,6}(线|绳|针|袜子|骨头|玩具|橡皮筋|丝带|塑料|硬币|石头)", 1, None, "吞了异物：线露在外面不要拉，马上去拍片"),
    (r"肚子(胀|鼓|大)|腹部(胀|膨)|干呕.{0,4}吐不出|想吐吐不出", 1, "狗", "肚子胀大、干呕吐不出（大型深胸犬）可能是胃扭转，几个小时内会危及生命"),
    (r"吐血|呕血|黑便|柏油|大量出血|流血不止|血止不住", 1, None, "吐血、黑便（柏油样）、止不住的出血要马上去"),
    (r"中暑|热射病|晒了很久|闷在车里", 1, None, "中暑：先挪到阴凉处、用常温水（不要冰水）打湿身体，边降温边去医院"),
    (r"车祸|被车|坠楼|掉下楼|从高处|摔下来|被咬|被狗咬|被猫咬|骨折", 1, None, "车祸、坠楼、咬伤即使看着没事也可能内出血，要去检查"),
    (r"眼球(突出|掉出)|眼睛.{0,2}(爆|突出)", 1, None, "眼球突出要马上去，路上用湿纱布盖住"),
    (r"难产|生了.{0,6}(生不出|很久)|羊水破了.{0,6}没生", 1, None, "难产：用力 30 分钟以上没生出来、两只之间超过 2 小时，马上去"),
    (r"便血|拉血|血便|尿血|尿里有血", 2, None, "便血、尿血要今天去查"),
    (r"(一直|反复|好几次|多次|不停|连续)吐|吐了\s*[3-9三四五六七八九十]\s*次|吐个不停|喝水就吐", 2, None, "反复呕吐容易脱水，今天去"),
    (r"(一直|反复|好几次|多次|不停|连续|水样)\s*(拉稀|腹泻|拉肚子)|拉了\s*[3-9三四五六七八九十]\s*次", 2, None, "反复腹泻容易脱水，今天去"),
    (r"黄疸|眼白.{0,2}黄|牙龈.{0,2}黄|皮肤.{0,2}黄", 2, None, "发黄可能是肝胆的问题，今天去"),
    (r"眼睛.{0,4}(睁不开|受伤|划伤|充血|浑浊|发白)|眯眼", 2, None, "眼睛睁不开、受伤、浑浊，今天去，别等"),
    (r"不着地|腿.{0,2}(悬|提起来)|一碰就叫|很疼|疼得叫", 2, None, "腿不着地、一碰就叫说明很疼，今天去拍片"),
    (r"(喝水|喝得).{0,4}(特别多|变多|很多)|尿(特别多|变多|量大)|多饮多尿", 2, None, "喝多尿多可能是肾病、糖尿病、甲亢（老猫老狗常见），这几天去查血查尿"),
    (r"(不吃|没食欲|没胃口|不进食|绝食).{0,6}(两天|2天|48|三天|3天|一天|1天|24)|(两天|2天|三天|3天|一天|1天).{0,4}(不吃|没吃)", 2, None, "超过一天不吃要去医院；猫两天不吃就可能得脂肪肝"),
    (r"咳嗽.{0,6}(呼吸快|喘)|喘.{0,4}咳", 1, None, "咳嗽带呼吸急促要马上去"),
    (r"体重.{0,4}(掉|下降|变轻|瘦了)|越来越瘦|消瘦", 3, None, "体重明显往下掉要约时间做个检查"),
    (r"不吃|没食欲|没胃口|吃得少", 3, None, "没胃口：看 24 小时，有零食也不吃、同时吐拉或没精神就去"),
    (r"呕吐|吐了|吐毛球|吐毛", 3, None, "吐一两次、精神好、能吃：先停 4～6 小时的食物，之后少量多次；再吐或没精神就去"),
    (r"拉稀|腹泻|软便|拉肚子", 3, None, "拉一两次、精神好：清淡少量喂，看 24 小时；带血、反复、没精神就去"),
    (r"打喷嚏|流鼻涕|流眼泪|眼屎", 3, None, "精神食欲好可以先观察；不吃、鼻涕发黄发绿、发烧就去"),
    (r"咳嗽", 3, None, "偶尔咳一两声可以观察，频繁或越来越重就去"),
    (r"瘸|跛|一瘸一拐", 3, None, "还能着地可以限制活动观察 1～2 天，不好转就去"),
    (r"挠|抓痒|痒|掉毛|脱毛|皮屑|红疹|跳蚤|蜱虫|耳朵臭|甩头", 3, None, "皮肤痒、耳朵臭多是跳蚤、螨虫、真菌，这几天去看，别乱用人用药膏"),
    (r"口臭|流口水|牙结石|牙龈红", 3, None, "口臭、流口水多是牙的问题；突然大量流口水要想想是不是吃了什么"),
    (r"没精神|精神差|蔫|不爱动|总睡觉|躲起来", 3, None, "没精神本身就是信号，和别的症状一起出现就去"),
]
LEVEL = {1: "🔴 立刻去医院（急诊）", 2: "🟠 今天去医院", 3: "🟡 先观察，24 小时内不好转或变重就去", 4: "🟢 在家观察"}


def cmd_symptom(a):
    k = kind_of(a.kind)
    text = " ".join(a.text)
    days = age_days(a.age) if a.age else None
    hits = []
    for pat, lv, sp, msg in RULES:
        if sp and sp != k:
            continue
        if re.search(pat, text):
            if msg not in (x[1] for x in hits):
                hits.append((lv, msg))
    young = days is not None and days < 183
    gi = re.search(r"吐|拉稀|腹泻|拉肚子|软便", text)
    weak = re.search(r"没精神|精神差|蔫|不吃|没食欲|没胃口|不爱动", text)
    if young and gi:
        hits.append((1 if weak else 2, f"幼{k}（不到半岁）上吐下泻容易脱水，也要排除{'猫瘟' if k == '猫' else '细小、犬瘟'}，尤其疫苗还没打完的"))
    if gi and weak and not young:
        hits.append((2, "吐或拉，同时没精神或不吃，今天去"))
    senior = days is not None and days >= 10 * 365
    if senior and (gi or weak) and hits and min(h[0] for h in hits) == 3:
        hits.append((2, "老年的猫狗扛不住，别等，今天去看看"))
    if not hits:
        print("没对上常见的症状描述。拿不准就去医院，或者描述得具体一点：吐 / 拉 几次、多久了、吃不吃、精神怎么样、有没有吃到什么。")
        return 0
    lv = min(h[0] for h in hits)
    print(f"{k}{('，' + ago(round(days))) if days is not None else ''}：{LEVEL[lv]}")
    for l, m in sorted(hits):
        print(f"  {'●' if l == lv else '·'} {m}")
    print("\n路上 / 去之前：")
    print("  · 记下：什么时候开始、几次、吃喝、精神、最近换粮或吃到什么；吐的、拉的拍照片，带上可疑的包装")
    print("  · 不要喂人用药（对乙酰氨基酚、布洛芬对猫狗都可能致命），不要自己催吐")
    if lv <= 2:
        print("  · 先打电话给医院说明情况，晚上找 24 小时急诊医院")
    print("\n这是按常见情况分轻重，不是诊断；拿不准、越来越重就去医院。")
    return 0


def cmd_age(a):
    k = kind_of(a.kind)
    d = age_days(a.age)
    if d is None:
        raise hk.UserError("--age 写成 3个月、2岁、1岁半")
    y = d / 365
    if k == "猫":
        size, add = "", 4
    else:
        w = a.weight
        if w is None:
            size, add = "中型犬（没写体重，按中型）", 5
        elif w < 10:
            size, add = "小型犬", 4
        elif w < 25:
            size, add = "中型犬", 5
        elif w < 45:
            size, add = "大型犬", 6
        else:
            size, add = "巨型犬", 7
    if y < 1:
        pts = [(0, 0), (1 / 12, 1), (3 / 12, 4), (6 / 12, 10), (1, 15)]
        h = next(h0 + (h1 - h0) * (y - y0) / (y1 - y0) for (y0, h0), (y1, h1) in zip(pts, pts[1:]) if y <= y1)
    elif y < 2:
        h = 15 + (y - 1) * 9
    else:
        h = 24 + (y - 2) * add
    stage = ("幼年" if y < 1 else "青年" if y < 3 else "成年" if y < (7 if k == "猫" else 7 if add <= 5 else 6)
             else "中老年" if y < (11 if k == "猫" else 10 if add <= 4 else 8) else "老年")
    print(f"{k}{' ' + size if size else ''} {ago(round(d))} ≈ 人的 {h:.0f} 岁（{stage}）")
    tips = {"幼年": "打疫苗、驱虫、社会化（多接触人和声音）的关键期",
            "青年": "精力最旺，多陪玩；该绝育的绝育",
            "成年": "每年体检、洗牙看情况，控制体重",
            "中老年": "开始每半年体检，留意喝水、体重、牙、关节",
            "老年": "每半年体检；地上铺防滑、饭碗垫高，少折腾"}
    print(f"  {tips[stage]}")
    print("这是常用的粗略换算，个体差别大。")
    return 0


def doctor():
    import platform
    import openpyxl
    print(f"Python {platform.python_version()}（{platform.system()}）；Excel 组件：有（openpyxl {openpyxl.__version__}）")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="pet.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("plan", help="疫苗驱虫日程：Excel + 日历文件")
    c.add_argument("--kind", required=True)
    c.add_argument("--birth", help="出生日期 2026-09-01")
    c.add_argument("--age", help="不知道生日就写现在多大：3个月、2岁")
    c.add_argument("--name")
    c.add_argument("--core", type=int, help="核心疫苗（猫三联 / 犬几联）已经打了几针")
    c.add_argument("--last-core", help="最后一针核心疫苗的日期")
    c.add_argument("--rabies", help="上次打狂犬疫苗的日期")
    c.add_argument("--deworm", help="上次体内驱虫的日期")
    c.add_argument("--outdoor", action="store_true", help="猫会出门（体外驱虫每月一次）")
    c.add_argument("--years", type=float, default=2, help="排几年（默认 2）")
    c.add_argument("--today")
    c.add_argument("--out")
    c = s.add_parser("feed", help="每天喂多少")
    c.add_argument("--kind", required=True)
    c.add_argument("--weight", type=float, required=True, help="体重（公斤）")
    c.add_argument("--age")
    c.add_argument("--neutered", action="store_true", help="绝育了")
    c.add_argument("--lazy", action="store_true", help="不爱动、容易胖")
    c.add_argument("--active", action="store_true", help="狗每天运动很多")
    c.add_argument("--goal", help="维持 / 减重 / 增重")
    c.add_argument("--ideal", type=float, help="理想体重（公斤）")
    c.add_argument("--bcs", type=int, help="体况评分 1～9")
    c.add_argument("--dry", type=float, help="干粮每公斤多少千卡（看包装「代谢能」）")
    c.add_argument("--wet", type=float, help="每天喂多少克湿粮")
    c.add_argument("--wet-kcal", type=float, help="湿粮每 100 克多少千卡")
    c.add_argument("--special", action="store_true", help="怀孕或哺乳期")
    c = s.add_parser("eat", help="能不能吃")
    c.add_argument("--kind", required=True)
    c.add_argument("--ate", action="store_true", help="已经吃了")
    c.add_argument("food", nargs="+")
    c = s.add_parser("symptom", help="症状先分轻重")
    c.add_argument("--kind", required=True)
    c.add_argument("--age")
    c.add_argument("text", nargs="+")
    c = s.add_parser("age", help="相当于人几岁")
    c.add_argument("--kind", required=True)
    c.add_argument("--age", required=True)
    c.add_argument("--weight", type=float, help="狗的体重（公斤），分体型")
    return hk.run(p, {"plan": cmd_plan, "feed": cmd_feed, "eat": cmd_eat, "symptom": cmd_symptom, "age": cmd_age}, argv)


if __name__ == "__main__":
    sys.exit(main())
