"""劳动仲裁·法律材料：算仲裁时效、经济补偿和赔偿金、二倍工资、加班费、未休年假工资，列欠薪、辞退、租房等纠纷要准备的材料，出仲裁申请书、起诉状提纲（Word）。本机运行，不联网。不是律师意见。"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from pathlib import Path

import hk_route as hk
from law_rules import (COMMON_LABOR, DISCLAIM, LAWS, LIMIT_ALIAS, LIMITS, MAT_ALIAS, MATERIALS, NOTICE_OK, REASONS, STEPS, TIPS)

LAW2008 = dt.date(2008, 1, 1)
DAYS_M = 21.75  # 月计薪天数
REASON_ALIAS = {"协商解除": "协商", "公司协商": "协商", "辞退": "违法辞退", "违法解除": "违法辞退", "无故辞退": "违法辞退", "被辞退": "违法辞退",
                "不能胜任": "不胜任", "经济性裁员": "裁员", "合同到期": "到期不续", "到期": "到期不续", "不续签": "到期不续",
                "被迫离职": "被迫辞职", "被迫解除": "被迫辞职", "第38条": "被迫辞职", "辞职": "主动辞职", "自己辞职": "主动辞职",
                "严重违纪": "开除", "试用期": "开除", "破产": "公司关闭", "倒闭": "公司关闭", "注销": "公司关闭", "病": "医疗期满"}


# ---------- 日期 ----------

def to_date(s, what="日期"):
    if s is None or s == "":
        return None
    if isinstance(s, dt.date):
        return s
    t = str(s).strip()
    if t in ("今天", "today"):
        return dt.date.today()
    m = re.fullmatch(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?", t) or re.fullmatch(r"(\d{4})(\d{2})(\d{2})", t)
    if not m:
        raise hk.UserError(f"{what}「{s}」看不懂，写成 2026-03-01 这样")
    try:
        return dt.date(int(m[1]), int(m[2]), int(m[3]))
    except ValueError:
        raise hk.UserError(f"{what}「{s}」不是有效的日子")


def add_months(d, n):
    y, m = divmod(d.month - 1 + n, 12)
    y, m = d.year + y, m + 1
    last = (dt.date(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)).day
    return dt.date(y, m, min(d.day, last))


def span(a, b):
    """a 到 b（不含 b）有几年几个月几天"""
    if b <= a:
        return 0, 0, 0
    months = (b.year - a.year) * 12 + b.month - a.month
    if add_months(a, months) > b:
        months -= 1
    rest = (b - add_months(a, months)).days
    return months // 12, months % 12, rest


def ymd(y, m, d):
    s = " ".join(x for x in (f"{y} 年" if y else "", f"{m} 个月" if m else "", f"{d} 天" if d else "") if x)
    return s or "0 天"


def ds(d):
    return f"{d.year}年{d.month}月{d.day}日"


def money(x):
    return f"{x:,.2f}".rstrip("0").rstrip(".") + " 元"


# ---------- 补偿 ----------

def n_count(y, m, d):
    """经济补偿按几个月：满一年一个月，六个月以上按一年，不满六个月半个月"""
    if m >= 6:
        return y + 1
    return y + (0.5 if m or d else 0)


def old_count(y, m, d):
    """2008 年以前的年限，当时的规定：不满一年按一年"""
    return y + (1 if m or d else 0)


def reason_of(x):
    if not x:
        return None
    k = REASON_ALIAS.get(x, x)
    if k not in REASONS:
        raise hk.UserError(f"离职原因「{x}」不认得，可以写：{'、'.join(REASONS)}")
    return k


class Item:
    def __init__(self, name, amount, how, basis, claim=None):
        self.name, self.amount, self.how, self.basis = name, amount, how, basis
        self.claim = claim or name


def compute(a):
    """-> (项目列表, 提醒)"""
    items, notes = [], []
    start, end = to_date(a.start, "入职日期"), to_date(a.end, "离职日期")
    wage = a.wage
    if start and end and end < start:
        raise hk.UserError("离职日期在入职日期前面了，看一下是不是写反了")
    reason = reason_of(a.reason)
    if reason and not (start and end and wage):
        raise hk.UserError("算补偿要有 --start 入职日期、--end 离职日期、--wage 离职前 12 个月的平均月工资")
    if reason:
        kind = REASONS[reason][1]
        stop = end + dt.timedelta(days=1)
        base, capped = wage, False
        if a.min_wage and wage < a.min_wage:
            base = a.min_wage
            notes.append(f"月工资低于填的当地最低工资标准，按最低工资 {money(a.min_wage)} 算（实施条例第二十七条）")
        if a.avg and wage > a.avg * 3:
            base, capped = a.avg * 3, True
            notes.append(f"月工资超过当地上年度职工月平均工资的三倍，基数按 {money(base)} 封顶，年限最多算 12 年（第四十七条）")
        elif not a.avg and wage > 15000:
            notes.append("没填 --avg：月工资高于当地上年度职工月平均工资三倍的，基数要按三倍封顶、年限最多 12 年；查一下当地人社局公布的数再算一遍")
        if kind == "0":
            notes.append(f"「{reason}」：{REASONS[reason][2]}")
        elif kind == "2N":
            y, m, d = span(start, stop)
            n = n_count(y, m, d)
            if capped:
                n = min(n, 12)
            items.append(Item("违法解除劳动合同赔偿金", 2 * n * base,
                              f"工作 {ymd(y, m, d)}，按 {n:g} 个月；{money(base)} × {n:g} × 2",
                              "劳动合同法第四十八条、第八十七条，实施条例第二十五条（年限从入职算）",
                              "违法解除劳动合同赔偿金"))
        else:
            seg = max(start, LAW2008)
            y, m, d = span(seg, stop)
            n = n_count(y, m, d)
            if capped:
                n = min(n, 12)
            how = f"{'2008 年起' if start < LAW2008 else ''}工作 {ymd(y, m, d)}，按 {n:g} 个月；{money(base)} × {n:g}"
            total = n * base
            if start < LAW2008:
                oy, om, od = span(start, LAW2008)
                if reason == "到期不续":
                    notes.append(f"2008 年以前的 {ymd(oy, om, od)}：当时合同到期终止没有经济补偿，只算 2008 年以后的")
                else:
                    on = old_count(oy, om, od)
                    if reason in ("协商", "不胜任"):
                        on = min(on, 12)
                    total += on * wage
                    how += f"；2008 年以前 {ymd(oy, om, od)} 按当时的规定估 {on:g} 个月（不满一年按一年），{money(wage)} × {on:g}"
                    notes.append("2008 年以前的年限按当时的规定算（劳动合同法第九十七条），各地执行有差别，这部分只是估算")
            items.append(Item("解除劳动合同经济补偿", total, how, f"劳动合同法第四十六条、第四十七条（{REASONS[reason][0]}）"))
            if reason in NOTICE_OK and a.no_notice:
                lw = a.last_wage or wage
                items.append(Item("代通知金（额外一个月工资）", lw, f"上个月工资 {money(lw)}", "劳动合同法第四十条、实施条例第二十条"))
            elif reason in NOTICE_OK:
                notes.append("公司没提前 30 天书面通知你的，加 --no-notice 再算，多一个月工资（代通知金）")
    if a.no_contract or a.sign:
        if not (start and wage):
            raise hk.UserError("算二倍工资要有 --start 入职日期和 --wage 月工资")
        f = add_months(start, 1)
        last = add_months(start, 12) - dt.timedelta(days=1)
        stops = [last]
        if a.sign:
            stops.append(to_date(a.sign, "签合同日期") - dt.timedelta(days=1))
        if end:
            stops.append(end)
        to = min(stops)
        if to < f:
            notes.append("入职一个月内就签了合同（或一个月内就离职了），没有二倍工资")
        else:
            y, m, d = span(f, to + dt.timedelta(days=1))
            mon = min(11, y * 12 + m + round(d / 30, 2))
            items.append(Item("未签书面劳动合同的二倍工资差额", mon * wage,
                              f"{ds(f)} 到 {ds(to)}，约 {mon:g} 个月 × {money(wage)}（多给的那一倍）",
                              "劳动合同法第八十二条、实施条例第六条、第七条"))
            if to == last and not a.sign:
                notes.append("满一年还没签书面合同的，视为已经订立无固定期限劳动合同（劳动合同法第十四条）")
            notes.append("二倍工资的时效各地口径不一（有的按每月分别算一年、有的从满一年或离职时算），超过一年的部分可能拿不全，越早申请越好")
    if a.unpaid:
        items.append(Item("拖欠的工资", a.unpaid, "按你给的欠薪金额", "劳动法第五十条、劳动合同法第三十条"))
    if a.leave:
        lw = a.leave_wage or wage
        if not lw:
            raise hk.UserError("算未休年假工资要有 --wage 月工资（剔除加班工资后的月平均工资）")
        day = lw / DAYS_M
        items.append(Item("未休年休假工资", a.leave * day * 2, f"{a.leave:g} 天 × 日工资 {money(round(day, 2))}（{money(lw)} ÷ 21.75）× 200%",
                          "职工带薪年休假条例第五条、企业职工带薪年休假实施办法第十条、第十一条"))
    if a.ot:
        ob = a.ot_base or wage
        if not ob:
            raise hk.UserError("算加班费要有 --wage 或 --ot-base（加班费的计算基数）")
        hour = ob / DAYS_M / 8
        for kind, hrs in parse_ot(a.ot):
            rate = {"平日": 1.5, "休息日": 2, "法定": 3}[kind]
            nm = "法定节假日" if kind == "法定" else kind
            items.append(Item(f"{nm}加班费", hrs * hour * rate, f"{hrs:g} 小时 × 小时工资 {money(round(hour, 2))} × {rate * 100:.0f}%",
                              "劳动法第四十四条", f"拖欠的{nm}加班工资"))
        notes.append("加班费要先由你举证加了班；休息日加班公司安排了补休的，不再给 200%；实行综合工时、不定时工时的另算")
    for c in a.claim or []:
        m = re.fullmatch(r"\s*(.+?)\s*[:：=]\s*([\d,，.]+)\s*元?\s*", c)
        if not m:
            raise hk.UserError(f"--claim「{c}」写成「名称:金额」，例如 退还押金:3000")
        items.append(Item(m[1], float(m[2].replace(",", "").replace("，", "")), "按你给的金额", "", m[1]))
    if a.min_wage and items:
        line = a.min_wage * 12
        small = [x.name for x in items if x.amount <= line]
        if small:
            notes.append(f"单项不超过当地月最低工资 12 个月（{money(line)}）的「{'、'.join(small)}」，仲裁裁决对公司是终局的，公司不能再起诉拖时间（劳动争议调解仲裁法第四十七条）")
    if end:
        dl = add_months(end, 12)
        left = (dl - dt.date.today()).days
        if left < 0:
            notes.append(f"离职已经超过一年（{ds(end)} 离职，一年期到 {ds(dl)}）：仲裁时效可能过了，除非中间向公司要过、投诉过（时效中断），先问 12333 或律师")
        elif left < 60:
            notes.append(f"离一年的仲裁时效只剩 {left} 天（到 {ds(dl)}），抓紧申请")
    return items, notes


def parse_ot(s):
    out = []
    for part in re.split(r"[,，;；、\s]+", s.strip()):
        if not part:
            continue
        m = re.fullmatch(r"(平日|工作日|延时|休息日|周末|双休|法定|节假日|法定节假日)[:：=]?([\d.]+)(?:小时|h)?", part)
        if not m:
            raise hk.UserError(f"--ot「{part}」看不懂，写成 平日:20,休息日:16,法定:8（单位小时）")
        k = {"工作日": "平日", "延时": "平日", "周末": "休息日", "双休": "休息日", "节假日": "法定", "法定节假日": "法定"}.get(m[1], m[1])
        out.append((k, float(m[2])))
    return out


# ---------- 命令 ----------

def print_items(items, notes):
    if not items:
        print("按给的情况，没有算出要主张的钱。")
    total = 0
    for i, x in enumerate(items, 1):
        total += x.amount
        print(f"{i}. {x.name}：{money(round(x.amount, 2))}")
        print(f"   怎么算：{x.how}")
        if x.basis:
            print(f"   依据：{x.basis}")
    if len(items) > 1:
        print(f"\n合计：{money(round(total, 2))}")
    for n in notes:
        print(f"⚠ {n}")
    return total


def cmd_calc(a):
    if not any((a.reason, a.no_contract, a.sign, a.unpaid, a.leave, a.ot, a.claim)):
        raise hk.UserError("要算什么？--reason 离职原因（算补偿）、--no-contract / --sign（二倍工资）、--unpaid（欠薪）、--leave（未休年假）、--ot（加班费）")
    items, notes = compute(a)
    print_items(items, notes)
    print("\n" + DISCLAIM)


def cmd_limit(a):
    k = LIMIT_ALIAS.get(a.kind, a.kind)
    if k not in LIMITS:
        raise hk.UserError(f"种类可以写：{'、'.join(LIMITS)}（欠工资、开除、工伤、押金这类说法也认）")
    years, start_txt, law, extra = LIMITS[k]
    print(f"{k}：时效 {'15 天' if years == 0 else f'{years} 年'}，从{start_txt}起算（{law}）")
    print(f"  {extra}")
    if k == "欠薪" and a.in_job:
        print("  你还在职：拖欠劳动报酬的不受一年限制，但离职后要在一年内申请。")
        return
    d = to_date(a.date, "日期") if a.date else None
    if not d:
        print("  加 --date 起算那天，帮你算到哪天截止。")
        return
    dl = d + dt.timedelta(days=15) if years == 0 else add_months(d, 12 * years)
    left = (dl - dt.date.today()).days
    print(f"  从 {ds(d)} 起算，最晚 {ds(dl)}（最后一天是节假日的，顺延到节后第一个工作日）")
    if left < 0:
        print(f"  ⚠ 已经过了 {-left} 天。中间向对方要过钱、投诉过、对方答应过的，时效从那天重新算；拿着这些记录去问 12333 或律师。")
    else:
        print(f"  还剩 {left} 天。{'抓紧！' if left < 60 else ''}别等到最后几天，材料要时间准备。")
    print("\n" + DISCLAIM)


def mat_kinds(s):
    out = []
    for x in re.split(r"[,，、\s]+", s or ""):
        if not x:
            continue
        k = MAT_ALIAS.get(x, x)
        if k not in MATERIALS:
            raise hk.UserError(f"「{x}」不认得，可以写：{'、'.join(MATERIALS)}")
        if k not in out:
            out.append(k)
    return out


def materials_md(kinds):
    L = []
    seen = set()
    for k in kinds:
        L += [f"## {k}", ""]
        for what, xs in MATERIALS[k]:
            key = (what, tuple(xs))
            if key in seen and (what, xs) in COMMON_LABOR:
                L.append(f"**证明{what}**：同上")
                continue
            seen.add(key)
            L.append(f"**证明{what}**" if what not in ("去哪", "后面的步骤") else f"**{what}**")
            L += [f"- [ ] {x}" for x in xs]
            L.append("")
        if TIPS.get(k):
            L += ["**提醒**"] + [f"- {x}" for x in TIPS[k]] + [""]
    labor = [k for k in kinds if k != "租房"]
    if labor:
        L += ["## 劳动仲裁怎么走", ""] + [f"{i}. {x}" for i, x in enumerate(STEPS["劳动"], 1)] + [""]
    if "租房" in kinds:
        L += ["## 租房纠纷怎么走", ""] + [f"{i}. {x}" for i, x in enumerate(STEPS["租房"], 1)] + [""]
    L += ["证据先整理成复印件（照片、截图打印出来，注明时间和是谁发的），原件开庭时带上；录音整理成文字稿。", "", DISCLAIM]
    return "\n".join(L)


def cmd_materials(a):
    kinds = mat_kinds(a.type)
    if not kinds:
        raise hk.UserError(f"--type 写纠纷种类：{'、'.join(MATERIALS)}，可以写几个，用逗号隔开")
    md = f"# 材料清单：{'、'.join(kinds)}\n\n" + materials_md(kinds)
    if a.out:
        out = hk.new_path(Path(a.out).expanduser().with_suffix(".md"))
        out.write_text(md, encoding="utf-8")
        print(f"清单：{out}")
    else:
        print(md)


def cmd_laws(a):
    for t, x in LAWS:
        print(f"【{t}】{x}")
    print("\n离职原因和补偿：")
    for k, (say, kind, why) in REASONS.items():
        print(f"  {k}：{say} → {'经济补偿 N' if kind == 'N' else '赔偿金 2N' if kind == '2N' else '没有补偿'}。{why}")
    print("\n法条是摘要，原文以国家法律法规数据库为准。" + DISCLAIM)


def _run(p, text, size=12, font="仿宋", bold=False):
    from docx.oxml.ns import qn
    from docx.shared import Pt
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
    r.font.size = Pt(size)
    r.bold = bold
    return r


def cmd_draft(a):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Cm, Pt
    rent = a.type in ("租房", "起诉状", "民事")
    items, notes = ([], []) if rent and not a.claim else compute(a)
    me, them = a.me or "（姓名）", a.company or ("（对方姓名或公司全称）" if rent else "（公司全称，以营业执照为准）")
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.top_margin = s.bottom_margin = Cm(2.54)
    s.left_margin = s.right_margin = Cm(2.8)

    def para(text="", align=None, indent=True, size=14, font="仿宋", bold=False, before=0):
        q = doc.add_paragraph()
        pf = q.paragraph_format
        pf.line_spacing = 1.5
        pf.space_after = Pt(0)
        pf.space_before = Pt(before)
        if indent:
            pf.first_line_indent = Pt(size * 2)
        if align is not None:
            pf.alignment = align
        if text:
            _run(q, text, size, font, bold)
        return q

    title = "民事起诉状" if rent else "劳动人事争议仲裁申请书"
    para(title, WD_ALIGN_PARAGRAPH.CENTER, False, 22, "黑体", True)
    para()
    para("申请人：" if not rent else "原告：", indent=False, font="黑体")
    para(f"{me}，性别：　，出生日期：　年　月　日，民族：　，身份证号：　　　　　，住址：　　　　　，联系电话：　　　　　。")
    para("被申请人：" if not rent else "被告：", indent=False, font="黑体")
    org = not rent or bool(re.search(r"公司|中心|酒店|公寓|中介|集团|工作室|店$", them))
    para(f"{them}，" + ("住所地：　　　　　，统一社会信用代码：　　　　　，法定代表人：　　　，职务：　　　，" if org else "性别：　，身份证号：　　　　　，住址：　　　　　，")
         + "联系电话：　　　　　。")
    para("仲裁请求：" if not rent else "诉讼请求：", indent=False, font="黑体", before=6)
    total = 0
    n = 0
    for x in items:
        n += 1
        total += x.amount
        verb = re.match(r"(退还|返还|支付|赔偿|赔付)", x.claim)
        act = x.claim if verb else f"支付{x.claim}"
        para(f"{n}. 请求裁决被申请人{act}{money(round(x.amount, 2))}；" if not rent else f"{n}. 判令被告{act}{money(round(x.amount, 2))}；")
    if not items:
        n += 1
        para(f"{n}. （写清楚要什么、多少钱，比如：请求{'裁决被申请人支付' if not rent else '判令被告返还'}……共计　　元）；")
    if len(items) > 1:
        para(f"以上合计{money(round(total, 2))}。")
    if rent:
        para(f"{n + 1}. 本案诉讼费用由被告承担。")
    para("事实与理由：", indent=False, font="黑体", before=6)
    start, end = to_date(a.start, "入职日期"), to_date(a.end, "离职日期")
    if rent:
        para("1. 租房经过：原告于　年　月　日与被告签订房屋租赁合同，租赁　　　（地址）房屋，月租金　　元，押金　　元，租期自　年　月　日至　年　月　日。（附合同、转账记录）")
        para("2. 退租、交接：原告于　年　月　日（提前通知／合同到期）退租，已交还钥匙、结清水电燃气费用，房屋无人为损坏。（附交接视频、照片、结清单）")
        para("3. 对方不退：被告以　　　　为由拒不退还押金（或扣除　　元），无合同依据、无实际损失。原告多次催要未果。（附聊天记录）")
        para("4. 依据民法典第五百零九条、第五百七十七条及租赁合同约定，被告应当返还押金并承担相应责任。")
    else:
        para(f"1. 劳动关系：申请人于{ds(start) if start else '　年　月　日'}入职被申请人，岗位　　　，月工资{money(a.wage) if a.wage else '　　元'}"
             f"（应得工资，含奖金、提成、津贴）。{'双方未签订书面劳动合同。' if a.no_contract else '双方签订了劳动合同。'}（附社保记录、工资流水、考勤等）")
        k = reason_of(a.reason) if a.reason else None
        if end:
            para(f"2. 离职经过：{ds(end)}，" + {"违法辞退": "被申请人以　　　为由（或无任何理由）辞退申请人，未提供合法依据（附辞退通知／聊天记录）。",
                                            "被迫辞职": "因被申请人　　　（未及时足额支付劳动报酬／未依法缴纳社会保险），申请人依据劳动合同法第三十八条书面通知解除劳动合同（附解除通知及送达记录）。",
                                            "协商": "被申请人提出解除劳动合同，双方协商一致解除（附协商记录）。"}.get(k, "双方劳动关系解除／终止，原因：　　　　。"))
        else:
            para("2. 现在的情况：　　　　（在职／离职，什么时候、为什么）。")
        i = 3
        for x in items:
            para(f"{i}. {x.name}：{x.how}。依据{x.basis or '　　'}。")
            i += 1
        para(f"{i}. 申请人多次向被申请人主张，被申请人至今未支付。为维护合法权益，依据劳动争议调解仲裁法第二条、第二十七条，特申请仲裁，请依法裁决。")
    para("此致", before=12)
    para(("　　　　劳动人事争议仲裁委员会" if not rent else "　　　　人民法院"), indent=False)
    para(f"{'申请人' if not rent else '具状人'}（签名）：", WD_ALIGN_PARAGRAPH.RIGHT, False, before=12)
    para("　　年　　月　　日", WD_ALIGN_PARAGRAPH.RIGHT, False)
    para(f"附：1. 本{'起诉状' if rent else '申请书'}副本　份（按对方人数）；2. 身份证复印件；3. 证据清单及证据复印件　份。", indent=False, size=12, before=12)
    doc.add_page_break()
    para("填写说明（提交前删掉这一页）", WD_ALIGN_PARAGRAPH.CENTER, False, 16, "黑体", True)
    for t in ["空着（　）的地方填你的真实信息；公司全称、统一社会信用代码在国家企业信用信息公示系统查。",
              "请求的金额是按你给的数估算的，提交前核对工资基数、日期；当地仲裁委有固定格式的，照它的格式抄过去。",
              "事实部分只写发生了什么、哪天、有什么证据，不写情绪和猜测；每一条后面注明对应的证据。"] + notes + [DISCLAIM]:
        para("· " + t, indent=False, size=12)
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".docx") if a.out else Path.cwd() / f"{title}-{me.strip('（）')}.docx")
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))
    print(f"{title}（提纲）：{out}")
    if items:
        print_items(items, [])
    print("空格处要你自己填；最后一页是填写说明，提交前删掉。\n" + DISCLAIM)


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def add_calc_args(c):
    c.add_argument("--start", help="入职日期，例如 2021-03-15")
    c.add_argument("--end", help="离职日期（最后工作日）")
    c.add_argument("--wage", type=float, help="离职前 12 个月的平均月工资（应得，税前，含奖金提成）")
    c.add_argument("--reason", help="离职原因：" + "、".join(REASONS))
    c.add_argument("--no-notice", action="store_true", help="公司没提前 30 天书面通知（不胜任、医疗期满、客观变化时加一个月工资）")
    c.add_argument("--last-wage", type=float, help="上个月工资（代通知金用，默认同 --wage）")
    c.add_argument("--avg", type=float, help="当地上年度职工月平均工资（算三倍封顶）")
    c.add_argument("--min-wage", type=float, help="当地月最低工资标准")
    c.add_argument("--no-contract", action="store_true", help="没签书面劳动合同（算二倍工资）")
    c.add_argument("--sign", help="后来补签合同的日期（算二倍工资）")
    c.add_argument("--unpaid", type=float, help="拖欠的工资总额")
    c.add_argument("--leave", type=float, help="当年没休的年假天数")
    c.add_argument("--leave-wage", type=float, help="算年假工资的月工资（剔除加班费，默认同 --wage）")
    c.add_argument("--ot", help="加班小时：平日:20,休息日:16,法定:8")
    c.add_argument("--ot-base", type=float, help="加班费计算基数（默认同 --wage）")
    c.add_argument("--claim", nargs="+", help="别的请求，名称:金额，例如 退还押金:3000")


def main(argv=None):
    p = argparse.ArgumentParser(prog="law.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("calc", help="算经济补偿、赔偿金、二倍工资、加班费、年假工资")
    add_calc_args(c)
    c = s.add_parser("limit", help="算仲裁时效、诉讼时效到哪天")
    c.add_argument("kind", help="、".join(LIMITS))
    c.add_argument("--date", help="起算那天")
    c.add_argument("--in-job", action="store_true", help="还在职（欠薪用）")
    c = s.add_parser("materials", help="要准备的材料清单")
    c.add_argument("--type", required=True, help="、".join(MATERIALS) + "，可以写几个")
    c.add_argument("--out")
    c = s.add_parser("draft", help="出仲裁申请书 / 起诉状提纲（Word）")
    c.add_argument("--type", default="劳动", help="劳动（默认，仲裁申请书）或 租房（民事起诉状）")
    c.add_argument("--me", help="你的名字")
    c.add_argument("--company", help="公司全称 / 对方名字")
    add_calc_args(c)
    c.add_argument("--out")
    s.add_parser("laws", help="用到的法条摘要")
    return hk.run(p, {"calc": cmd_calc, "limit": cmd_limit, "materials": cmd_materials, "draft": cmd_draft, "laws": cmd_laws}, argv)


if __name__ == "__main__":
    sys.exit(main())
