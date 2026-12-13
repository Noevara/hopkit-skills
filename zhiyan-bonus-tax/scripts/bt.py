"""年终奖个税测算：按中国个人所得税综合所得税率表，算「全年一次性奖金单独计税」和「并入当年综合所得」
两种方式的税额和到手，找 3.6 万 / 14.4 万 / 30 万 / 42 万 / 66 万 / 96 万 六个临界点和「多发一元、
多缴几千」的盲区，出 Excel 测算表和 Word 测算说明。全部本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

BASIC = 60000.0          # 基本减除费用：每年 6 万元
CAP_INPUT = 100000000.0  # 单个数超过 1 亿基本是单位写错了

DISCLAIM = ("政策口径：居民个人取得全年一次性奖金，可以选择单独计税，该政策已延续至 2027 年底；"
            "测算结果以财政部、税务总局最新公告为准，不构成税务意见。")

# 综合所得年度税率表：(应纳税所得额上限, 税率, 速算扣除数)
ANNUAL = [(36000.0, 0.03, 0.0), (144000.0, 0.10, 2520.0), (300000.0, 0.20, 16920.0),
          (420000.0, 0.25, 31920.0), (660000.0, 0.30, 52920.0), (960000.0, 0.35, 85920.0),
          (None, 0.45, 181920.0)]
# 年终奖单独计税用的按月换算税率表：(奖金÷12 的上限, 税率, 速算扣除数)
MONTHLY = [(3000.0, 0.03, 0.0), (12000.0, 0.10, 210.0), (25000.0, 0.20, 1410.0),
           (35000.0, 0.25, 2660.0), (55000.0, 0.30, 4410.0), (80000.0, 0.35, 7160.0),
           (None, 0.45, 15160.0)]
CRITICAL = [36000, 144000, 300000, 420000, 660000, 960000]
EPS = 0.005


# ---------- 算税 ----------

def tax_of(taxable):
    """综合所得年度税额。"""
    t = max(0.0, float(taxable))
    if t == 0:
        return 0.0
    for cap, rate, qd in ANNUAL:
        if cap is None or t <= cap + 1e-9:
            return round(t * rate - qd, 2)
    return 0.0


def annual_rate(taxable):
    """综合所得适用的 (税率, 速算扣除数)。"""
    t = max(0.0, float(taxable))
    for cap, rate, qd in ANNUAL:
        if cap is None or t <= cap + 1e-9:
            return rate, qd
    return 0.45, 181920.0


def bonus_rate(bonus):
    """年终奖单独计税：奖金 ÷ 12 找 (税率, 速算扣除数)。"""
    m = float(bonus) / 12.0
    for cap, rate, qd in MONTHLY:
        if cap is None or m <= cap + 1e-9:
            return rate, qd
    return 0.45, 15160.0


def bonus_tax(bonus):
    """单独计税的年终奖税额 = 奖金 × 税率 − 速算扣除数（速算扣除数按月的，只扣一次）。"""
    b = max(0.0, float(bonus))
    if b == 0:
        return 0.0
    rate, qd = bonus_rate(b)
    return round(b * rate - qd, 2)


def evaluate(bonus, salary, deduct, insurance=0.0):
    """一个人、一笔奖金，算两种方式。"""
    base = salary - deduct - insurance                     # 不含奖金的综合所得应纳税所得额
    taxable_c = max(0.0, base)
    rate_c, qd_c = annual_rate(taxable_c)
    tax_c = tax_of(taxable_c)
    rate_b, qd_b = bonus_rate(bonus) if bonus > 0 else (0.0, 0.0)
    tax_b = bonus_tax(bonus)
    tax_sep = round(tax_c + tax_b, 2)

    taxable_m = max(0.0, base + bonus)
    rate_m, qd_m = annual_rate(taxable_m)
    tax_merge = tax_of(taxable_m)

    gross = salary + bonus
    net_sep = round(gross - insurance - tax_sep, 2)
    net_merge = round(gross - insurance - tax_merge, 2)
    diff = round(tax_merge - tax_sep, 2)                  # > 0：单独计税更省
    return {
        "base": round(base, 2), "taxable_c": round(taxable_c, 2), "rate_c": rate_c, "qd_c": qd_c,
        "tax_c": tax_c, "rate_b": rate_b, "qd_b": qd_b, "tax_b": tax_b,
        "tax_sep": tax_sep, "taxable_m": round(taxable_m, 2), "rate_m": rate_m, "qd_m": qd_m,
        "tax_merge": tax_merge, "gross": round(gross, 2),
        "net_sep": net_sep, "net_merge": net_merge, "diff": diff,
        "better": "单独计税" if diff > 0 else ("并入综合所得" if diff < 0 else "两种一样"),
        "saving": round(abs(diff), 2),
        "eff_sep": round(tax_sep / gross, 6) if gross else 0.0,
        "eff_merge": round(tax_merge / gross, 6) if gross else 0.0,
    }


def blind_upper(b):
    """临界点 b 之后第 2 档的「追平上界」：奖金多发到这个数，到手才和 b 时一样多。"""
    net0 = b - bonus_tax(b)
    rate2, qd2 = bonus_rate(b + 1)
    if rate2 >= 1:
        return None
    return round((net0 - qd2) / (1 - rate2), 2)


def blind_zone(bonus):
    """这笔奖金是否落在盲区，返回 (临界点, 上界) 或 None。"""
    for b in CRITICAL:
        up = blind_upper(b)
        if up is not None and b < bonus <= up + 1e-9:
            return b, up
    return None


def critical_rows():
    rows = []
    for b in CRITICAL:
        t0, t1 = bonus_tax(b), bonus_tax(b + 1)
        n0, n1 = b - t0, (b + 1) - t1
        up = blind_upper(b)
        rows.append({"bonus": b, "tax": t0, "tax_next": t1, "more": round(t1 - t0, 2),
                     "net": round(n0, 2), "net_next": round(n1, 2),
                     "net_drop": round(n0 - n1, 2), "upper": up,
                     "gap": round(up - b, 2) if up is not None else None})
    return rows


def tier_rows(salary, deduct, insurance, lo=10000, hi=1000000, step=10000):
    lo, hi, step = int(lo), int(hi), int(step)
    bs = list(range(lo, hi + 1, step))
    for b in CRITICAL:
        for x in (b, b + 1):
            if lo <= x <= hi and x not in bs:
                bs.append(x)
    return [(b, evaluate(b, salary, deduct, insurance)) for b in sorted(bs)]


def flip_points(salary, deduct, insurance, lo=0, hi=2000000, step=1000):
    """两种方式谁更省的分界点（按 1000 元扫一遍，再细化到 1 元）。"""
    def d(b):
        return evaluate(b, salary, deduct, insurance)["diff"]

    pts, prev = [], None
    b = lo
    while b <= hi:
        cur = d(b)
        if prev is not None and (prev > 0) != (cur > 0) and abs(prev) > EPS:
            a, c = b - step, b
            while c - a > 1:
                m = (a + c) // 2
                if (d(a) > 0) == (d(m) > 0):
                    a = m
                else:
                    c = m
            if (d(a) > 0) != (d(c) > 0):
                pts.append(c)
        prev, b = cur, b + step
    return pts[:5]


# ---------- 参数校验 ----------

def validate(bonus, salary, deduct, insurance):
    """返回提醒列表；不合规直接 hk.UserError。"""
    for name, v in (("年终奖", bonus), ("全年工资", salary), ("减除费用", deduct), ("三险一金", insurance)):
        if v is None:
            raise hk.UserError(f"缺{name}：请把这个数填上（年终奖和全年工资必填）")
        if v != v or v in (float("inf"), float("-inf")):
            raise hk.UserError(f"{name}不是有效的数字")
        if v < 0:
            raise hk.UserError(f"{name}不能是负数（现在是 {v:,.2f}）")
        if v > CAP_INPUT:
            raise hk.UserError(f"{name} {v:,.0f} 元超过 1 亿，像是单位写错了（万元要乘 10000）")
    if deduct > salary:
        raise hk.UserError(f"减除费用 {deduct:,.0f} 超过了全年工资 {salary:,.0f}：工资要填全年应发合计，"
                           f"不是某一个月的；如果确实只有这些工资，减除费用最多填到工资数")
    if insurance > salary:
        raise hk.UserError(f"三险一金 {insurance:,.0f} 超过了全年工资 {salary:,.0f}，请核对（这里填个人缴纳部分）")
    warn = []
    if 0 < deduct < BASIC:
        warn.append(f"减除费用不满 60,000（基本减除费用是每年 60,000），确认是不是漏了专项附加扣除")
    if salary > 0 and (deduct - BASIC) > salary * 0.8:
        warn.append("专项附加扣除占工资的比例偏高，确认没把单位缴的社保、公积金算进来")
    if bonus == 0:
        warn.append("年终奖是 0，两种方式结果一样")
    if salary == 0 and bonus > 0:
        warn.append("全年工资是 0、只有奖金：并入方式下奖金也要先减 60,000 再算，结果可能和直觉不同")
    return warn


# ---------- 输出小工具 ----------

def fmt(x, nd=0):
    try:
        return f"{float(x):,.{nd}f}"
    except (TypeError, ValueError):
        return str(x)


def pct(x, nd=2):
    return f"{x * 100:,.{nd}f}%"


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    gap = max(0, n - dw(s))
    return (" " * gap + s) if right else (s + " " * gap)


def head_row(cols, widths):
    print("  ".join(pad(c, w) for c, w in zip(cols, widths)))
    print("  ".join("-" * w for w in widths))


def row_out(cells, widths, rights):
    print("  ".join(pad(c, w, r) for c, w, r in zip(cells, widths, rights)))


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


def docx_single(out, bonus, salary, deduct, insurance, e, warns):
    d = Doc()
    d.p("年终奖个税测算说明", 20, "黑体", True, center=True, after=2)
    d.p(f"奖金 {fmt(bonus)} 元　｜　全年工资 {fmt(salary)} 元　｜　本机测算，不联网、不上传", 9.5,
        color=(110, 110, 110), center=True, after=10)

    d.h("一、填进来的数")
    d.table(["项目", "金额（元）", "说明"], [
        ["全年工资（综合所得收入）", fmt(salary), "工资薪金等综合所得的全年应发合计（税前）"],
        ["减除费用", fmt(deduct), "基本减除费用 60,000 + 专项附加扣除 + 依法确定的其他扣除"],
        ["三险一金", fmt(insurance), "个人缴纳的养老、医疗、失业和住房公积金（专项扣除）"],
        ["年终奖", fmt(bonus), "全年一次性奖金，单独计税政策下一年只能用一次"],
    ], [5.2, 3.4, 7.4])
    d.hint("全年工资和年终奖都填税前（应发）数；三险一金填个人负担的部分，不是单位缴的那一半。")

    d.h("二、怎么算")
    d.p("方式一：年终奖单独计税。年终奖不并入综合所得，先拿「奖金 ÷ 12」去查按月换算的税率表，"
        "找到税率和速算扣除数，再对全额奖金算：税额 = 奖金 × 税率 − 速算扣除数。速算扣除数按月的，只扣一次，不乘 12。", after=4)
    d.p("方式二：并入当年综合所得。奖金和工资加在一起，先减 60,000、三险一金和专项附加扣除，"
        "剩下的按综合所得年度税率表算，全年只算一次，多退少补。", after=4)
    d.table(["项目", "单独计税", "并入综合所得", "差（并入−单独）"], [
        ["应纳税所得额", fmt(e["taxable_c"]) + "（工资部分）", fmt(e["taxable_m"]), fmt(e["taxable_m"] - e["taxable_c"])],
        ["适用税率", pct(e["rate_c"], 0), pct(e["rate_m"], 0), "—"],
        ["综合所得部分税额", fmt(e["tax_c"]), "—（见合计）", "—"],
        ["年终奖适用税率", pct(e["rate_b"], 0) + "（按月表）", "—", "—"],
        ["年终奖税额（单独）", fmt(e["tax_b"]), "—", "—"],
        ["合计税额", fmt(e["tax_sep"]), fmt(e["tax_merge"]), fmt(e["tax_merge"] - e["tax_sep"])],
        ["税后到手", fmt(e["net_sep"]), fmt(e["net_merge"]), fmt(e["net_merge"] - e["net_sep"])],
    ], [4.6, 4.2, 4.0, 3.2])
    d.hint("税后到手 = 全年工资 + 年终奖 − 三险一金 − 个税。公积金、补充医疗等另有规定的按当地口径。")

    d.h("三、哪种更省")
    if abs(e["diff"]) < EPS:
        d.p("两种方式税额一样，都是 %s 元，顺手选单独计税就行（少填一张并入的数据）。" % fmt(e["tax_sep"]))
    else:
        d.p(f"选「{e['better']}」更省，少缴 {fmt(e['saving'])} 元；两种方式到手差 {fmt(abs(e['net_sep'] - e['net_merge']))} 元。", 11, bold=True)
        d.p(f"单独计税合计 {fmt(e['tax_sep'])} 元（实际税负 {pct(e['eff_sep'])}），"
            f"并入综合所得合计 {fmt(e['tax_merge'])} 元（实际税负 {pct(e['eff_merge'])}）。")

    d.h("四、临界点提醒")
    d.p("下面六个数是单独计税的临界点（奖金 ÷ 12 正好踩到 3,000 / 12,000 / 25,000 / 35,000 / 55,000 / 80,000 这一档的上沿）。"
        "奖金只多 1 元，整笔奖金就跳到下一档，速算扣除数却只多几百上千，会出现「多发一元、多缴几千」的盲区。", after=4)
    rows = []
    for r in critical_rows():
        rows.append([fmt(r["bonus"]), fmt(r["tax"]), fmt(r["tax_next"]),
                     "+" + fmt(r["more"]), fmt(r["net"]), fmt(r["net_next"]),
                     fmt(r["upper"]) if r["upper"] else "—",
                     fmt(r["gap"]) if r["gap"] else "—"])
    d.table(["临界点", "临界点税额", "多发 1 元税额", "多缴", "临界点到手", "多发 1 元到手",
             "多发到多少才追平", "盲区宽度"], rows, [2.2, 2.2, 2.2, 1.9, 2.2, 2.2, 2.4, 1.8], 8.5)
    d.hint("最后一列：奖金从临界点往上多发这么多，到手才回到临界点的水平；这段区间里多发钱反而少拿钱。")

    z = blind_zone(bonus)
    if z:
        b, up = z
        d.p(f"⚠ 这笔奖金正好落在 {fmt(b)} 元的盲区里：奖金在 {fmt(b)} 到 {fmt(up)} 元之间，"
            f"到手都不如直接发 {fmt(b)} 元。", 11, bold=True, color=(176, 32, 32))
    else:
        nxt = next((b for b in CRITICAL if b > bonus), None)
        if nxt:
            d.p(f"这笔奖金没落在盲区；距离下一个临界点（{fmt(nxt)} 元）还有 {fmt(nxt - bonus)} 元，"
                f"再往上加就要留意跨档。")
        else:
            d.p("这笔奖金已经超过 96 万的临界点，往上没有档位跳跃，但 45% 的税率会一直跟着。")

    d.h("五、怎么选（给个人的建议）")
    d.p("1. 先算，别猜：单独计税不是永远更省。工资高、奖金相对小时单独计税通常更省；"
        "奖金特别大、综合所得应纳税所得额本身已经很高时，并入反而可能因为速算扣除数只扣一次而少缴。以本表结果为准。", after=3)
    d.p("2. 一年只能用一次：单独计税每个纳税年度只能用一次，同一年有两笔奖金的，另一笔要并入工资。", after=3)
    d.p("3. 先看专项附加扣除够不够：子女教育、赡养老人、房贷房租、继续教育、大病医疗没报的，先补上；"
        "扣除多的人，并入综合所得常常更划算。", after=3)
    d.p("4. 别为了避税拆奖金：把奖金拆到几个月工资里发，属于改变所得性质，有税务风险；"
        "该做的是在临界点附近调整金额，而不是改科目。", after=3)
    d.p("5. 跨档就调：奖金刚过临界点几元到几万元的，和单位商量把超出部分挪到下一年、或者转成其他合规福利，比硬发划算。")

    d.h("六、政策口径和免责")
    d.p("全年一次性奖金单独计税政策延续至 2027 年底；本测算按居民个人综合所得年度税率表和按月换算税率表计算，"
        "不含境外所得、经营所得、股权激励等特殊情形。", after=3)
    d.p("结果以财政部、税务总局最新公告为准，不构成税务意见；金额较大或情形复杂的，请咨询主管税务机关或税务师。",
        10, color=(120, 120, 120))

    d.h("附：税率表")
    d.table(["级数", "综合所得应纳税所得额（元）", "税率", "速算扣除数"], [
        ["1", "不超过 36,000", "3%", "0"],
        ["2", "36,000 – 144,000", "10%", "2,520"],
        ["3", "144,000 – 300,000", "20%", "16,920"],
        ["4", "300,000 – 420,000", "25%", "31,920"],
        ["5", "420,000 – 660,000", "30%", "52,920"],
        ["6", "660,000 – 960,000", "35%", "85,920"],
        ["7", "超过 960,000", "45%", "181,920"],
    ], [1.8, 8.4, 2.4, 3.4], 9)
    d.table(["级数", "奖金 ÷ 12（元）", "税率", "速算扣除数"], [
        ["1", "不超过 3,000", "3%", "0"],
        ["2", "3,000 – 12,000", "10%", "210"],
        ["3", "12,000 – 25,000", "20%", "1,410"],
        ["4", "25,000 – 35,000", "25%", "2,660"],
        ["5", "35,000 – 55,000", "30%", "4,410"],
        ["6", "55,000 – 80,000", "35%", "7,160"],
        ["7", "超过 80,000", "45%", "15,160"],
    ], [1.8, 8.4, 2.4, 3.4], 9)
    d.hint("上表用于年终奖单独计税：先奖金 ÷ 12 找到税率和速算扣除数，再 奖金 × 税率 − 速算扣除数。")
    d.save(out)


def docx_file(out, people, src):
    d = Doc()
    d.p("年终奖个税测算说明（多人）", 20, "黑体", True, center=True, after=2)
    d.p(f"数据来源：{src}　｜　{len(people)} 人　｜　本机测算，不联网、不上传", 9.5,
        color=(110, 110, 110), center=True, after=10)

    d.h("一、逐人结果")
    rows = []
    for p in people:
        e = p["e"]
        rows.append([p["name"], fmt(p["bonus"]), fmt(e["tax_sep"]), fmt(e["tax_merge"]),
                     e["better"], fmt(e["saving"]), fmt(e["net_sep"]), p["note"]])
    d.table(["姓名", "年终奖", "单独计税合计", "并入合计", "更省", "省税额", "单独到手", "提醒"],
            rows, [1.8, 2.0, 2.6, 2.4, 2.4, 2.0, 2.4, 4.4], 8.5)
    d.hint("税后到手 = 全年工资 + 年终奖 − 三险一金 − 个税。提醒里的「盲区」表示这笔奖金多发 1 元反而少拿钱。")

    n_better_sep = sum(1 for p in people if p["e"]["better"] == "单独计税")
    n_better_merge = sum(1 for p in people if p["e"]["better"] == "并入综合所得")
    total_sep = sum(p["e"]["tax_sep"] for p in people)
    total_merge = sum(p["e"]["tax_merge"] for p in people)
    total_opt = sum(min(p["e"]["tax_sep"], p["e"]["tax_merge"]) for p in people)
    d.p(f"合计：{len(people)} 人里单独计税更省 {n_better_sep} 人、并入更省 {n_better_merge} 人。"
        f"都按单独计税共 {fmt(total_sep)} 元，都并入共 {fmt(total_merge)} 元，"
        f"各人挑更省的共 {fmt(total_opt)} 元（比全选单独少 {fmt(total_sep - total_opt)} 元）。", after=4)

    d.h("二、怎么算")
    d.p("方式一（单独计税）：年终奖不并入综合所得，奖金 ÷ 12 查按月换算税率表，"
        "税额 = 奖金 × 税率 − 速算扣除数（速算扣除数按月的，只扣一次）。", after=3)
    d.p("方式二（并入综合所得）：奖金 + 全年工资 − 60,000 − 三险一金 − 专项附加扣除，"
        "剩下的按综合所得年度税率表算，全年一次。", after=3)
    d.p("同一纳税年度里，单独计税每人只能用一次；同一年两笔奖金，另一笔只能并入。")

    d.h("三、临界点提醒")
    rows = []
    for r in critical_rows():
        rows.append([fmt(r["bonus"]), fmt(r["tax"]), fmt(r["tax_next"]), "+" + fmt(r["more"]),
                     fmt(r["upper"]) if r["upper"] else "—", fmt(r["gap"]) if r["gap"] else "—"])
    d.table(["临界点", "临界点税额", "多发 1 元税额", "多缴", "多发到多少才追平", "盲区宽度"],
            rows, [2.6, 3.0, 3.2, 2.4, 3.4, 2.4], 9)
    d.hint("奖金刚过临界点、还没到「追平」数的那一段，多发钱反而少拿钱；给这几个人定奖金时，尽量贴着临界点或直接跨过去。")

    d.h("四、政策口径和免责")
    d.p("全年一次性奖金单独计税政策延续至 2027 年底；本测算按居民个人综合所得年度税率表和按月换算税率表计算，"
        "不含境外所得、经营所得、股权激励等特殊情形。", after=3)
    d.p("结果以财政部、税务总局最新公告为准，不构成税务意见。", 10, color=(120, 120, 120))
    d.save(out)


# ---------- Excel ----------

def write_single_xlsx(out, bonus, salary, deduct, insurance, e):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    wb = Workbook()
    ws = wb.active
    ws.title = "两种方式对比"
    ws["A1"] = "年终奖个税测算（单独计税 vs 并入综合所得）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = "本机测算，不联网、不上传；税率按综合所得年度税率表和按月换算表"
    ws["A2"].font = Font(size=9, color="787878")
    head = ["项目", "单独计税", "并入综合所得", "差额（并入−单独）"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    rows = [
        ("全年工资（综合所得收入）", salary, salary, 0, "#,##0"),
        ("减除费用", deduct, deduct, 0, "#,##0"),
        ("三险一金", insurance, insurance, 0, "#,##0"),
        ("年终奖", bonus, bonus, 0, "#,##0"),
        ("应纳税所得额", e["taxable_c"], e["taxable_m"], e["taxable_m"] - e["taxable_c"], "#,##0"),
        ("适用税率", e["rate_c"], e["rate_m"], None, "0%"),
        ("综合所得部分税额", e["tax_c"], None, None, "#,##0.00"),
        ("年终奖适用税率", e["rate_b"], None, None, "0%"),
        ("年终奖税额（单独）", e["tax_b"], None, None, "#,##0.00"),
        ("合计税额", e["tax_sep"], e["tax_merge"], e["tax_merge"] - e["tax_sep"], "#,##0.00"),
        ("税后到手", e["net_sep"], e["net_merge"], e["net_merge"] - e["net_sep"], "#,##0.00"),
        ("实际税负", e["eff_sep"], e["eff_merge"], e["eff_merge"] - e["eff_sep"], "0.00%"),
    ]
    for i, (name, a1, a2, a3, nf) in enumerate(rows, 5):
        ws.cell(i, 1, name).font = Font(bold=name in ("合计税额", "税后到手"))
        for j, v in enumerate((a1, a2, a3), 2):
            c = ws.cell(i, j, v)
            c.number_format = nf
    r = 5 + len(rows) + 1
    ws.cell(r, 1, "结论").font = Font(bold=True, size=11)
    ws.cell(r, 2, f"{e['better']}更省 {fmt(e['saving'])} 元")
    ws.cell(r + 1, 1, "说明").font = Font(bold=True)
    ws.cell(r + 1, 2, "年终奖适用税率按「奖金 ÷ 12」查按月换算表；速算扣除数只扣一次，不乘 12。")
    ws.cell(r + 2, 1, "口径").font = Font(bold=True)
    ws.cell(r + 2, 2, "到手 = 全年工资 + 年终奖 − 三险一金 − 个税；政策延续至 2027 年底，以财政部、税务总局最新公告为准。")
    for j, w in enumerate([24, 16, 16, 18], 1):
        ws.column_dimensions[chr(64 + j)].width = w

    ws2 = wb.create_sheet("临界点表")
    h2 = ["临界点（元）", "临界点税额", "多发 1 元税额", "多缴税额", "临界点到手",
          "多发 1 元到手", "到手减少", "多发到多少才追平（元）", "盲区宽度（元）"]
    for j, h in enumerate(h2, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FCE4D6")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, rw in enumerate(critical_rows(), 2):
        vals = [rw["bonus"], rw["tax"], rw["tax_next"], rw["more"], rw["net"],
                rw["net_next"], rw["net_drop"], rw["upper"], rw["gap"]]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i, j, v)
            c.number_format = "#,##0.00" if j > 1 else "#,##0"
    r2 = len(critical_rows()) + 3
    ws2.cell(r2, 1, "怎么用").font = Font(bold=True)
    ws2.cell(r2, 2, "奖金落在「临界点 ~ 追平点」之间时，多发钱到手反而更少；定奖金时贴着临界点，或一次跨过盲区。")
    for j, w in enumerate([14, 14, 15, 13, 14, 14, 12, 22, 14], 1):
        ws2.column_dimensions[chr(64 + j)].width = w

    ws3 = wb.create_sheet("不同奖金档位测算")
    h3 = ["年终奖（元）", "单独计税税额", "并入综合所得税额", "差额（并入−单独）",
          "更省的方式", "省税额", "单独计税到手", "并入到手", "备注"]
    for j, h in enumerate(h3, 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E2EFDA")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, (b, ee) in enumerate(tier_rows(salary, deduct, insurance), 2):
        note = ""
        if b in CRITICAL:
            note = "临界点"
        elif b in [c + 1 for c in CRITICAL]:
            note = "临界点 +1 元"
        z = blind_zone(b)
        if z:
            note = f"盲区（多发到 {fmt(z[1])} 才追平）"
        vals = [b, ee["tax_sep"], ee["tax_merge"], ee["diff"], ee["better"], ee["saving"],
                ee["net_sep"], ee["net_merge"], note]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(i, j, v)
            if j in (1, 2, 3, 4, 6, 7, 8):
                c.number_format = "#,##0.00" if j != 1 else "#,##0"
        if note.startswith("盲区"):
            ws3.cell(i, 9).font = Font(color="C00000")
    for j, w in enumerate([14, 15, 17, 17, 14, 12, 14, 14, 30], 1):
        ws3.column_dimensions[chr(64 + j)].width = w
    ws3.freeze_panes = "A2"
    wb.save(str(out))


def write_file_xlsx(out, people, src):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    wb = Workbook()
    ws = wb.active
    ws.title = "逐人测算"
    ws["A1"] = f"年终奖个税测算（{len(people)} 人）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = f"数据来源：{src}；本机测算，不联网、不上传"
    ws["A2"].font = Font(size=9, color="787878")
    head = ["姓名", "全年工资", "减除费用", "三险一金", "年终奖", "综合所得应纳税所得额",
            "单独计税·综合所得", "单独计税·奖金", "单独计税合计", "并入合计", "差额（并入−单独）",
            "更省的方式", "省税额", "单独到手", "并入到手", "提醒"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True, vertical="center")
    ws.row_dimensions[4].height = 34
    for i, p in enumerate(people, 5):
        e = p["e"]
        vals = [p["name"], p["salary"], p["deduct"], p["insurance"], p["bonus"],
                e["taxable_c"], e["tax_c"], e["tax_b"], e["tax_sep"], e["tax_merge"],
                e["diff"], e["better"], e["saving"], e["net_sep"], e["net_merge"], p["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if 2 <= j <= 15:
                c.number_format = "#,##0.00" if j in (7, 8, 9, 10, 11, 13, 14, 15) else "#,##0"
        if p["note"].startswith("盲区"):
            ws.cell(i, 16).font = Font(color="C00000")
    for j, w in enumerate([10, 12, 11, 11, 12, 18, 16, 14, 14, 13, 17, 16, 12, 13, 13, 34], 1):
        ws.column_dimensions[chr(64 + j) if j <= 26 else "A" + str(j)].width = w
    ws.freeze_panes = "A5"

    ws2 = wb.create_sheet("临界点表")
    h2 = ["临界点（元）", "临界点税额", "多发 1 元税额", "多缴税额", "临界点到手",
          "多发 1 元到手", "到手减少", "多发到多少才追平（元）", "盲区宽度（元）"]
    for j, h in enumerate(h2, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FCE4D6")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, rw in enumerate(critical_rows(), 2):
        vals = [rw["bonus"], rw["tax"], rw["tax_next"], rw["more"], rw["net"],
                rw["net_next"], rw["net_drop"], rw["upper"], rw["gap"]]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i, j, v)
            c.number_format = "#,##0.00" if j > 1 else "#,##0"
    for j, w in enumerate([14, 14, 15, 13, 14, 14, 12, 22, 14], 1):
        ws2.column_dimensions[chr(64 + j)].width = w
    wb.save(str(out))


# ---------- 命令 ----------

def read_staff(f):
    """读工资+奖金表，返回 [{name, salary, deduct, insurance, bonus}]。"""
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx")
    alias = {
        "name": ("姓名", "员工姓名", "员工", "名字", "人员"),
        "salary": ("全年工资", "年工资", "工资总额", "工资", "全年收入", "年收入", "综合所得收入"),
        "deduct": ("减除费用", "扣除费用", "减除合计", "专项附加扣除", "扣除合计"),
        "insurance": ("三险一金", "五险一金", "社保公积金", "专项扣除", "社保"),
        "bonus": ("年终奖", "全年一次性奖金", "年终奖金", "奖金"),
    }

    def nh(s):
        t = str(s or "")
        t = re.sub(r"[（(][^）)]*[）)]", "", t)
        return re.sub(r"[\s　]", "", t)

    def to_num(v):
        if v is None or v == "":
            return None
        if isinstance(v, (int, float)):
            return float(v)
        s = str(v).replace(",", "").replace("，", "").replace(" ", "").replace("元", "")
        s = s.replace("¥", "").replace("￥", "")
        if s in ("", "-", "—", "–"):
            return None
        try:
            return float(s)
        except ValueError:
            raise hk.UserError(f"「{v}」不是数字")

    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(max_row=12, values_only=True)]
        hrow, cols = None, {}
        for i, r in enumerate(rows):
            cells = [nh(c) for c in r]
            hit = {}
            for key, names in alias.items():
                for j, c in enumerate(cells):
                    if c and (c in names or any(c.startswith(n) for n in names)):
                        hit[key] = j
                        break
            if "salary" in hit and "bonus" in hit:
                hrow, cols = i, hit
                break
        if hrow is None:
            continue
        out = []
        for ri, r in enumerate(ws.iter_rows(min_row=hrow + 2, values_only=True), start=hrow + 2):
            if not any(v not in (None, "") for v in r):
                continue

            def g(k):
                j = cols.get(k)
                return to_num(r[j]) if j is not None and j < len(r) else None
            try:
                salary, bonus = g("salary"), g("bonus")
                deduct, insurance = g("deduct"), g("insurance")
            except hk.UserError as ex:
                raise hk.UserError(f"{f.name} 第 {ri} 行：{ex}")
            if salary is None and bonus is None:
                continue
            name = r[cols["name"]] if "name" in cols and cols["name"] < len(r) else None
            out.append({
                "name": str(name).strip() if name not in (None, "") else f"第 {len(out) + 1} 人",
                "salary": salary or 0.0,
                "deduct": BASIC if deduct is None else deduct,
                "insurance": insurance or 0.0,
                "bonus": bonus if bonus is not None else 0.0,
            })
        if out:
            wb.close()
            return out
    wb.close()
    raise hk.UserError(f"{f.name} 里没认出「全年工资」和「年终奖」两列；表头写「全年工资」「年终奖」就行，括号里的单位会自动忽略")


def bonus_net(bonus):
    """只算奖金这一块的到手（奖金 − 奖金税），用来比较盲区里少拿多少。"""
    return round(bonus - bonus_tax(bonus), 2)


def person_note(bonus):
    z = blind_zone(bonus)
    if not z:
        return ""
    b, up = z
    loss = round(bonus_net(b) - bonus_net(bonus), 2)
    return f"⚠ 盲区：比发 {fmt(b)} 元到手少 {fmt(loss)} 元，发到 {fmt(up)} 元才追平"


def cmd_calc(a):
    if a.file:
        return calc_file(a)
    bonus = a.bonus
    salary = a.salary
    deduct = BASIC if a.deduct is None else a.deduct
    insurance = a.insurance or 0.0
    warns = validate(bonus, salary, deduct, insurance)
    e = evaluate(bonus, salary, deduct, insurance)

    print("年终奖个税测算（本机算，不联网、不上传）\n")
    print("【输入】")
    print(f"  全年工资（综合所得收入）  {fmt(salary):>12} 元")
    print(f"  减除费用（基本+专项附加） {fmt(deduct):>12} 元" + ("　（默认按基本减除 60,000，可用 --deduct 改）" if a.deduct is None else ""))
    print(f"  三险一金（个人缴纳）      {fmt(insurance):>12} 元")
    print(f"  年终奖                    {fmt(bonus):>12} 元")

    print("\n【方式一：年终奖单独计税】")
    print(f"  综合所得应纳税所得额 = {fmt(salary)} − {fmt(deduct)} − {fmt(insurance)} = {fmt(e['taxable_c'])} 元")
    print(f"  适用税率 {pct(e['rate_c'], 0)}，速算扣除数 {fmt(e['qd_c'])}　→　综合所得税额 {fmt(e['tax_c'])} 元")
    if bonus > 0:
        print(f"  年终奖 {fmt(bonus)} ÷ 12 = {fmt(bonus / 12, 2)} 元　→　税率 {pct(e['rate_b'], 0)}，速算扣除数 {fmt(e['qd_b'])}")
        print(f"  年终奖税额 = {fmt(bonus)} × {pct(e['rate_b'], 0)} − {fmt(e['qd_b'])} = {fmt(e['tax_b'])} 元")
    print(f"  合计税额 {fmt(e['tax_sep'])} 元　｜　税后到手 {fmt(e['net_sep'])} 元")

    print("\n【方式二：并入当年综合所得】")
    print(f"  应纳税所得额 = {fmt(salary)} + {fmt(bonus)} − {fmt(deduct)} − {fmt(insurance)} = {fmt(e['taxable_m'])} 元")
    print(f"  适用税率 {pct(e['rate_m'], 0)}，速算扣除数 {fmt(e['qd_m'])}　→　合计税额 {fmt(e['tax_merge'])} 元")
    print(f"  税后到手 {fmt(e['net_merge'])} 元")

    print("\n【结论】")
    if abs(e["diff"]) < EPS:
        print(f"  两种方式税额一样，都是 {fmt(e['tax_sep'])} 元。")
    else:
        print(f"  {e['better']}更省：少缴 {fmt(e['saving'])} 元（到手多 {fmt(abs(e['net_sep'] - e['net_merge']))} 元）。")
        print(f"  实际税负：单独计税 {pct(e['eff_sep'])}，并入综合所得 {pct(e['eff_merge'])}。")

    z = blind_zone(bonus)
    if z:
        b, up = z
        print(f"  ⚠ 这笔奖金落在 {fmt(b)} 元的盲区（{fmt(b)} 到 {fmt(up)}）："
              f"比发 {fmt(b)} 元到手少 {fmt(bonus_net(b) - bonus_net(bonus))} 元。")
    nxt = next((b for b in CRITICAL if b > bonus), None)
    if nxt and not z:
        print(f"  距离下一个临界点 {fmt(nxt)} 还有 {fmt(nxt - bonus)} 元。")
    elif not nxt:
        print("  奖金已超过 96 万的临界点，往上没有档位跳跃。")
    for w in warns:
        print(f"  提示：{w}")

    out_x = hk.new_path((Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()) / "年终奖测算.xlsx")
    out_d = hk.new_path((Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()) / "测算说明.docx")
    write_single_xlsx(out_x, bonus, salary, deduct, insurance, e)
    docx_single(out_d, bonus, salary, deduct, insurance, e, warns)
    print(f"\n已存：{out_x}")
    print(f"已存：{out_d}")
    return 0


def calc_file(a):
    f = hk.need_file(a.file, ".xlsx")
    people = read_staff(f)
    errs = []
    for i, p in enumerate(people, 1):
        try:
            p["warns"] = validate(p["bonus"], p["salary"], p["deduct"], p["insurance"])
        except hk.UserError as ex:
            errs.append(f"  · 第 {i} 行（{p['name']}）：{ex}")
    if errs:
        raise hk.UserError("这张表有 {} 处不能算，先改表：\n{}".format(len(errs), "\n".join(errs)))
    for p in people:
        p["e"] = evaluate(p["bonus"], p["salary"], p["deduct"], p["insurance"])
        p["note"] = person_note(p["bonus"])

    print(f"读到 {len(people)} 人（{f.name}）\n")
    widths = [10, 12, 12, 12, 10, 12, 40]
    head_row(["姓名", "年终奖", "单独合计", "并入合计", "更省", "省税额", "提醒"], widths)
    for p in people:
        e = p["e"]
        short = {"单独计税": "单独", "并入综合所得": "并入", "两种一样": "一样"}[e["better"]]
        row_out([p["name"], fmt(p["bonus"]), fmt(e["tax_sep"]), fmt(e["tax_merge"]),
                 short, fmt(e["saving"]), p["note"]], widths, [0, 0, 1, 1, 0, 1, 0])

    sep_n = sum(1 for p in people if p["e"]["better"] == "单独计税")
    mer_n = sum(1 for p in people if p["e"]["better"] == "并入综合所得")
    ts = sum(p["e"]["tax_sep"] for p in people)
    tm = sum(p["e"]["tax_merge"] for p in people)
    to = sum(min(p["e"]["tax_sep"], p["e"]["tax_merge"]) for p in people)
    print(f"\n合计 {len(people)} 人：单独计税更省 {sep_n} 人，并入更省 {mer_n} 人。")
    print(f"都按单独计税 {fmt(ts)} 元，都并入 {fmt(tm)} 元，各人挑更省的 {fmt(to)} 元"
          f"（比全选单独少 {fmt(ts - to)} 元）。")
    bad = [p["name"] for p in people if p["note"].startswith("⚠")]
    if bad:
        print(f"⚠ 落在盲区：{'、'.join(bad)}——奖金贴着临界点给，或一次跨过盲区。")

    d = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_x = hk.new_path(d / "年终奖测算.xlsx")
    out_d = hk.new_path(d / "测算说明.docx")
    write_file_xlsx(out_x, people, f.name)
    docx_file(out_d, people, f.name)
    print(f"\n已存：{out_x}")
    print(f"已存：{out_d}")
    return 0


def describe_flips(pts, salary, deduct, insurance):
    """把挨得很近的两个分界点合并成一段，避免「领先 0 元」这种噪音。"""
    out, i = [], 0
    while i < len(pts):
        b = pts[i]
        if i + 1 < len(pts) and pts[i + 1] - b <= 10000:
            c = pts[i + 1]
            mid = evaluate(b, salary, deduct, insurance)
            best = max(abs(evaluate(x, salary, deduct, insurance)["diff"])
                       for x in range(int(b), int(c) + 1, 500))
            out.append(f"奖金 {fmt(b)}–{fmt(c)} 元：这一小段「{mid['better']}」略好（最多 {fmt(best)} 元），"
                       f"两头还是另一方更省")
            i += 2
            continue
        after = evaluate(b, salary, deduct, insurance)
        out.append(f"奖金 {fmt(b)} 元往上 →「{after['better']}」更省，领先 {fmt(after['saving'])} 元")
        i += 1
    return out


def cmd_table(a):
    salary, deduct = a.salary, a.deduct
    insurance = a.insurance or 0.0
    validate(0.0, salary, deduct, insurance)
    lo, hi = a.lo, a.hi
    rows = tier_rows(salary, deduct, insurance, lo, hi)

    print(f"奖金档位对比｜全年工资 {fmt(salary)}，减除费用 {fmt(deduct)}，三险一金 {fmt(insurance)}")
    print("（1 万 – 20 万每 1 万一行，20 万 – 100 万每 5 万一行；另加临界点和临界点 +1）\n")
    widths = [12, 12, 12, 16, 10, 13, 8]
    head_row(["奖金", "单独计税", "并入计税", "差额（并入−单独）", "更省", "单独到手", "标记"], widths)
    shown = 0
    for b, e in rows:
        if not (b % 50000 == 0 or b <= 200000 or b in CRITICAL or b in [c + 1 for c in CRITICAL]):
            continue
        mark = ""
        if b in CRITICAL:
            mark = "临界点"
        elif b in [c + 1 for c in CRITICAL]:
            mark = "+1 元"
        elif blind_zone(b):
            mark = "盲区"
        short = {"单独计税": "单独", "并入综合所得": "并入", "两种一样": "一样"}[e["better"]]
        row_out([fmt(b), fmt(e["tax_sep"]), fmt(e["tax_merge"]), fmt(e["diff"]),
                 short, fmt(e["net_sep"]), mark], widths, [0, 1, 1, 1, 0, 1, 0])
        shown += 1
    print(f"（表里 {len(rows)} 档，这里显示 {shown} 行；全量在 xlsx）")

    fl = flip_points(salary, deduct, insurance, lo, hi)
    if fl:
        print("\n两种方式的分界点（奖金跨过这里，更省的一方就换人）：")
        for line in describe_flips(fl, salary, deduct, insurance):
            print("  · " + line)

    print("\n临界点与盲区（单独计税）：")
    widths2 = [10, 12, 12, 10, 20, 12]
    head_row(["临界点", "临界点税额", "多发1元税额", "多缴", "多发到多少才追平", "盲区宽度"], widths2)
    for r in critical_rows():
        row_out([fmt(r["bonus"]), fmt(r["tax"]), fmt(r["tax_next"]), "+" + fmt(r["more"]),
                 fmt(r["upper"]) or "—", fmt(r["gap"]) or "—"], widths2, [0, 1, 1, 1, 1, 1])

    d = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(d / "年终奖档位对比.xlsx")
    write_table_xlsx(out, rows, salary, deduct, insurance)
    print(f"\n已存：{out}")
    return 0


def write_table_xlsx(out, rows, salary, deduct, insurance):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    ws = wb.active
    ws.title = "奖金档位对比"
    ws["A1"] = f"年终奖档位对比（全年工资 {fmt(salary)}，减除费用 {fmt(deduct)}，三险一金 {fmt(insurance)}）"
    ws["A1"].font = Font(bold=True, size=12)
    h = ["年终奖（元）", "单独计税税额", "并入综合所得税额", "差额（并入−单独）", "更省的方式",
         "单独到手", "并入到手", "备注"]
    for j, x in enumerate(h, 1):
        c = ws.cell(3, j, x)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, (b, e) in enumerate(rows, 4):
        note = "临界点" if b in CRITICAL else ("临界点 +1 元" if b in [c + 1 for c in CRITICAL] else "")
        if blind_zone(b):
            note = "盲区"
        for j, v in enumerate([b, e["tax_sep"], e["tax_merge"], e["diff"], e["better"],
                               e["net_sep"], e["net_merge"], note], 1):
            c = ws.cell(i, j, v)
            if j in (1, 2, 3, 4, 6, 7):
                c.number_format = "#,##0.00" if j != 1 else "#,##0"
        if note in ("临界点", "临界点 +1 元"):
            for j in range(1, 9):
                ws.cell(i, j).fill = PatternFill("solid", fgColor="FFF2CC")
        if note == "盲区":
            ws.cell(i, 8).font = Font(color="C00000", bold=True)
    for j, w in enumerate([14, 15, 17, 17, 14, 14, 14, 16], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"
    wb.save(str(out))


def cmd_check(a):
    bad = 0
    if a.file:
        f = hk.need_file(a.file, ".xlsx")
        people = read_staff(f)
        print(f"检查 {f.name}：读到 {len(people)} 人\n")
        for i, p in enumerate(people, 1):
            try:
                w = validate(p["bonus"], p["salary"], p["deduct"], p["insurance"])
                flags = [f"工资 {fmt(p['salary'])}，减除 {fmt(p['deduct'])}，三险一金 {fmt(p['insurance'])}，"
                         f"奖金 {fmt(p['bonus'])}"]
                if w:
                    print(f"  ⚠ 第 {i} 行（{p['name']}）：" + "；".join(w))
                    bad += 1
                else:
                    print(f"  ✔ 第 {i} 行（{p['name']}）：" + "，".join(flags))
            except hk.UserError as ex:
                print(f"  ✘ 第 {i} 行（{p['name']}）：{ex}")
                bad += 1
        print()
        print("结论：" + ("全部能算。" if not bad else f"{bad} 行要改，改完再 calc。"))
        return 0 if not bad else 2

    if a.bonus is not None or a.salary is not None:
        bonus = a.bonus if a.bonus is not None else 0.0
        salary = a.salary if a.salary is not None else 0.0
        deduct = BASIC if a.deduct is None else a.deduct
        insurance = a.insurance or 0.0
        w = validate(bonus, salary, deduct, insurance)
        print(f"参数：工资 {fmt(salary)}，减除 {fmt(deduct)}，三险一金 {fmt(insurance)}，奖金 {fmt(bonus)}")
        if w:
            for x in w:
                print(f"  ⚠ {x}")
        else:
            print("  ✔ 参数没问题，可以 calc。")
        return 0

    print("参数校验：用已知算例检查算税引擎")
    cases_b = [(36000, 1080), (36001, 3390.10), (60000, 5790), (144000, 14190),
               (144001, 27390.20), (300000, 58590), (300001, 72340.25),
               (420000, 102340), (420001, 121590.30), (660000, 193590),
               (660001, 223840.35), (960000, 328840), (960001, 416840.45)]
    cases_a = [(0, 0), (36000, 1080), (36001, 1080.10), (144000, 11880), (180000, 19080),
               (300000, 43080), (420000, 73080), (660000, 145080), (960000, 250080),
               (1200000, 358080)]
    bad = 0
    for b, want in cases_b:
        got = bonus_tax(b)
        if abs(got - want) > 0.01:
            print(f"  ✘ 奖金 {fmt(b)}：算得 {fmt(got, 2)}，应为 {fmt(want, 2)}")
            bad += 1
    for t, want in cases_a:
        got = tax_of(t)
        if abs(got - want) > 0.01:
            print(f"  ✘ 应纳税所得额 {fmt(t)}：算得 {fmt(got, 2)}，应为 {fmt(want, 2)}")
            bad += 1
    for r in critical_rows():
        if abs((r["bonus"] - r["tax"]) - r["net"]) > 0.01 or abs(r["more"]) <= 0:
            print(f"  ✘ 临界点 {fmt(r['bonus'])} 的税额/到手对不上")
            bad += 1
    if bad:
        print(f"结论：{bad} 个算例不对，先别用。")
        return 2
    print(f"  ✔ 奖金算例 {len(cases_b)} 个、综合所得算例 {len(cases_a)} 个、临界点 6 个，全部对得上")
    print("结论：引擎正常，可以 calc。")
    print(f"（{DISCLAIM}）")
    return 0


SAMPLE = [
    ("张一", 96000, 90000, 18000, 36000, "综合所得低，并入更划算"),
    ("李二", 180000, 60000, 24000, 36001, "比 3.6 万多 1 元的踩线"),
    ("王三", 240000, 84000, 36000, 100000, "常规情况"),
    ("赵四", 420000, 60000, 48000, 144000, "正好 14.4 万临界点"),
    ("钱五", 150000, 60000, 0, 600000, "奖金占比高"),
    ("孙六", 600000, 96000, 72000, 960001, "刚过 96 万，落在盲区"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "年终奖示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "工资奖金"
    ws["A1"] = "示例：6 人的工资和年终奖（数字是编的，只用来试 calc / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["姓名", "全年工资（元）", "减除费用（元）", "三险一金（元）", "年终奖（元）", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if 2 <= j <= 5:
                c.number_format = "#,##0"
    for j, w in enumerate([10, 16, 16, 14, 15, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    ws2 = wb.create_sheet("填表说明")
    for i, t in enumerate([
        "全年工资：综合所得收入合计（税前、应发），不是月薪。",
        "减除费用：基本减除 60,000 + 专项附加扣除（子女教育、赡养老人、房贷房租、继续教育等）。",
        "三险一金：个人缴纳的养老、医疗、失业和住房公积金；单位缴的那部分不填。",
        "年终奖：全年一次性奖金，单独计税一年只能用一次。",
        "表头写「全年工资」「年终奖」就能认出，括号里的单位会忽略。",
    ], 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 80
    wb.save(str(out))
    print(f"已存：{out}")
    print("6 个人，故意放了 3 个典型：")
    print("  · 张一：综合所得低，并入反而更省")
    print("  · 李二：年终奖 36,001，比临界点多 1 元")
    print("  · 孙六：年终奖 960,001，刚过 96 万，落在盲区")
    print("\n接着跑：calc 年终奖示例.xlsx　和　check 年终奖示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读工资表、能写测算 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写测算说明 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("税率表：综合所得 7 档 3%–45%、年终奖按月的 7 档，内置 23 个已知算例自检")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="bt.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def add_common(c):
        c.add_argument("file", nargs="?", help="工资+奖金表（.xlsx，给了就按表里每个人算）")
        c.add_argument("--bonus", type=float, help="年终奖（元，税前）")
        c.add_argument("--salary", type=float, help="全年工资（综合所得收入合计，元，税前应发）")
        c.add_argument("--deduct", type=float, help="减除费用合计（基本 60000 + 专项附加扣除 + 其他，默认 60000）")
        c.add_argument("--insurance", type=float, default=0.0, help="三险一金，个人缴纳部分（元，默认 0）")
        c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")
        c.add_argument("--lo", type=float, default=10000.0, help=argparse.SUPPRESS)
        c.add_argument("--hi", type=float, default=1000000.0, help=argparse.SUPPRESS)

    c = s.add_parser("calc", help="算两种方式的税额和到手，出 Excel 和 Word")
    add_common(c)
    c = s.add_parser("table", help="出 1 万到 100 万奖金档位的对比表")
    add_common(c)
    c = s.add_parser("check", help="参数校验（负数、减除费用超过工资等）")
    add_common(c)
    c = s.add_parser("sample", help="造一份 6 人的工资+奖金示例表")
    c.add_argument("--out")
    return hk.run(p, {"calc": cmd_calc, "table": cmd_table, "check": cmd_check,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
