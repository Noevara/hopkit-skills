#!/usr/bin/env python3
"""个税与税费计算：工资薪金累计预扣、年终奖单独/并入对比、劳务报酬和稿酬预扣、增值税与附加。

全部本机算，不联网、不调模型；税率和优惠以税务机关最新口径为准。
"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

BASIC_MONTH = 5000.0    # 工资薪金每月基本减除费用
BASIC_YEAR = 60000.0    # 综合所得年度基本减除费用
CAP_AMOUNT = 1e8        # 单笔超过 1 亿基本是单位写错
EPS = 0.005

DISCLAIM = "测算参考，以税务机关口径和最新政策为准，不构成税务意见。"

# 综合所得年度税率表：(应纳税所得额上限, 税率, 速算扣除数)
ANNUAL = [(36000.0, 0.03, 0.0), (144000.0, 0.10, 2520.0), (300000.0, 0.20, 16920.0),
          (420000.0, 0.25, 31920.0), (660000.0, 0.30, 52920.0), (960000.0, 0.35, 85920.0),
          (None, 0.45, 181920.0)]
# 年终奖单独计税：奖金 ÷ 12 查按月换算表
BONUS_MONTHLY = [(3000.0, 0.03, 0.0), (12000.0, 0.10, 210.0), (25000.0, 0.20, 1410.0),
                 (35000.0, 0.25, 2660.0), (55000.0, 0.30, 4410.0), (80000.0, 0.35, 7160.0),
                 (None, 0.45, 15160.0)]
# 劳务报酬预扣：(应纳税所得额上限, 预扣率, 速算扣除数)
LABOR = [(20000.0, 0.20, 0.0), (50000.0, 0.30, 2000.0), (None, 0.40, 7000.0)]

CRITICAL = [36000, 144000, 300000, 420000, 660000, 960000]
CITY = {"市区": 0.07, "县城/镇": 0.05, "其他": 0.01}
VAT_SMALL = (1, 3)
VAT_GENERAL = (6, 9, 13)

FIELD_CN = {"salary": "月工资", "bonus": "年终奖", "labor": "劳务报酬",
            "royalty": "稿酬", "social": "社保公积金", "special": "专项附加扣除"}
MONEY_FIELDS = ("salary", "bonus", "labor", "royalty", "social", "special")


# ---------- 算税 ----------

def tax_of(taxable):
    """综合所得年度税额（七级超额累进）。"""
    t = max(0.0, float(taxable))
    if t <= 0:
        return 0.0
    for cap, rate, qd in ANNUAL:
        if cap is None or t <= cap + 1e-9:
            return round(t * rate - qd, 2)
    return 0.0


def rate_of(taxable):
    t = max(0.0, float(taxable))
    for cap, rate, qd in ANNUAL:
        if cap is None or t <= cap + 1e-9:
            return rate, qd
    return 0.45, 181920.0


def bonus_rate(bonus):
    m = max(0.0, float(bonus)) / 12.0
    for cap, rate, qd in BONUS_MONTHLY:
        if cap is None or m <= cap + 1e-9:
            return rate, qd
    return 0.45, 15160.0


def bonus_tax(bonus):
    """年终奖单独计税：奖金 × 税率 − 速算扣除数（按月的扣除数只扣一次）。"""
    b = max(0.0, float(bonus))
    if b <= 0:
        return 0.0
    rate, qd = bonus_rate(b)
    return round(max(0.0, b * rate - qd), 2)


def labor_base(amount):
    """劳务报酬预扣的应纳税所得额：≤800 为 0，≤4000 减 800，>4000 减 20%。"""
    a = max(0.0, float(amount))
    if a <= 800:
        return 0.0
    return a - 800 if a <= 4000 else a * 0.8


def labor_tax(amount):
    base = labor_base(amount)
    if base <= 0:
        return 0.0
    for cap, rate, qd in LABOR:
        if cap is None or base <= cap + 1e-9:
            return round(max(0.0, base * rate - qd), 2)
    return 0.0


def labor_income(amount):
    """汇算时劳务报酬计入的收入额：一律收入 ×（1−20%）。"""
    return round(max(0.0, float(amount)) * 0.8, 2)


def royalty_base(amount):
    """稿酬预扣的减除费用：≤800 为 0，≤4000 减 800，>4000 减 20%。"""
    a = max(0.0, float(amount))
    if a <= 800:
        return 0.0
    return a - 800 if a <= 4000 else a * 0.8


def royalty_tax(amount):
    """稿酬预扣：收入额减按 70%，再按 20% 预扣。"""
    return round(royalty_base(amount) * 0.7 * 0.2, 2)


def royalty_income(amount):
    """汇算时稿酬计入的收入额：收入 × 80% × 70%。"""
    return round(max(0.0, float(amount)) * 0.8 * 0.7, 2)


def vat_calc(amount, rate_pct, included, city_rate, halve):
    """增值税和附加税。included=True 表示 amount 是含税金额。"""
    r = float(rate_pct) / 100.0
    if included:
        ex = round(amount / (1.0 + r), 2)
        vat = round(ex * r, 2)
        inc = round(float(amount), 2)
    else:
        ex = round(float(amount), 2)
        vat = round(ex * r, 2)
        inc = round(ex + vat, 2)
    urban = round(vat * city_rate, 2)
    edu = round(vat * 0.03, 2)
    local = round(vat * 0.02, 2)
    if halve:
        urban, edu, local = round(urban / 2, 2), round(edu / 2, 2), round(local / 2, 2)
    sur = round(urban + edu + local, 2)
    total = round(vat + sur, 2)
    return {"rate_pct": float(rate_pct), "included": bool(included),
            "amount": round(float(amount), 2), "ex": ex, "inc": inc, "vat": vat,
            "urban": urban, "edu": edu, "local": local, "sur": sur, "total": total,
            "city_rate": city_rate, "halve": bool(halve),
            "burden": round(total / inc, 6) if inc else 0.0}


def vat_note(vat):
    half = "附加税费已按「六税两费」减半计算。" if vat["halve"] else "「六税两费」减半要显式加 --halve。"
    if "小规模" in vat["type"]:
        return ("小规模纳税人月销售额 10 万元（季度 30 万元）以下免征增值税，本表不做免税判断，"
                "按实际申报口径为准。" + half)
    return ("一般纳税人这里只算销项，不含进项抵扣；城建税按纳税人所在地选 7% / 5% / 1%。" + half)


def critical_rows():
    """六个临界点：税额、多发 1 元多缴多少、盲区到哪才追平。"""
    out = []
    for b in CRITICAL:
        t0, t1 = bonus_tax(b), bonus_tax(b + 1)
        rate2, qd2 = bonus_rate(b + 1)
        net0 = b - t0
        upper = round((net0 - qd2) / (1 - rate2), 2) if rate2 < 1 else None
        out.append({"bonus": b, "tax": t0, "tax_next": t1, "more": round(t1 - t0, 2),
                    "net": round(net0, 2), "net_next": round((b + 1) - t1, 2),
                    "net_drop": round(net0 - ((b + 1) - t1), 2),
                    "upper": upper, "gap": round(upper - b, 2) if upper else None})
    return out


def blind_zone(bonus):
    for r in critical_rows():
        if r["upper"] and r["bonus"] < bonus <= r["upper"] + 1e-9:
            return r["bonus"], r["upper"]
    return None


# ---------- 解析 ----------

def parse_money(v, where="金额"):
    """把 12000、12,000、¥12,000、1.2万、1.2 万元、8千 都认成数字。"""
    if v is None:
        return None
    if isinstance(v, bool):
        raise hk.UserError(f"{where}「{v}」不是数字")
    if isinstance(v, (int, float)):
        x = float(v)
    else:
        s = str(v).strip()
        if s == "":
            return None
        s = s.replace("，", ",").replace(" ", "").replace("　", "").replace(" ", "")
        neg = s.startswith("(") and s.endswith(")")
        if neg:
            s = s[1:-1]
        if s.startswith("-"):
            neg, s = True, s[1:]
        mult = 1.0
        m = re.search(r"(万|w|W|千|k|K)元?$", s)
        if m:
            mult = 10000.0 if m.group(1) in "万wW" else 1000.0
            s = s[:m.start()]
        s = (s.replace(",", "").replace("¥", "").replace("￥", "").replace("$", "")
              .replace("元", "").replace("人民币", ""))
        if s in ("", "-", "—", "–", "/"):
            return None
        try:
            x = float(s) * mult
        except ValueError:
            raise hk.UserError(f"{where}「{v}」不是数字：填 12000、12,000、¥12,000 或 1.2万 都行")
        if neg:
            x = -x
    if x != x or x in (float("inf"), float("-inf")):
        raise hk.UserError(f"{where}不是有效数字")
    return x


def parse_month(v):
    """1、01、1月、2025-01、2025年1月、202501、日期格式 都认成 1–12。"""
    if isinstance(v, (dt.datetime, dt.date)):
        return v.month
    s = str(v if v is not None else "").strip()
    if not s:
        raise hk.UserError("月份空着")
    if re.fullmatch(r"\d{1,2}", s):
        m = int(s)
    elif re.fullmatch(r"\d{6}", s):
        m = int(s[4:6])
    elif re.fullmatch(r"\d{4}[-/年.]\d{1,2}([-/月.]\d{1,2}日?)?", s):
        m = int(re.findall(r"\d+", s)[1])
    else:
        hit = re.search(r"(\d{1,2})\s*月", s)
        if hit:
            m = int(hit.group(1))
        else:
            hit = re.search(r"(\d{1,2})(?!\d)\D*$", s)
            if not hit:
                raise hk.UserError(f"月份「{v}」认不出来：写 1–12、1月、2025-01 或 2025年1月")
            m = int(hit.group(1))
    if not 1 <= m <= 12:
        raise hk.UserError(f"月份「{v}」不在 1–12 之间")
    return m


def norm_header(s):
    t = str(s if s is not None else "").strip()
    t = re.sub(r"[（(][^）)]*[）)]", "", t)   # 去掉表头括号里的单位
    return re.sub(r"[\s　]", "", t)


def unit_mult(s):
    m = re.search(r"[（(]([^）)]*)[）)]", str(s if s is not None else ""))
    if not m:
        return 1.0
    u = m.group(1)
    if "万" in u:
        return 10000.0
    if "千" in u:
        return 1000.0
    return 1.0


def money_header_mult(s):
    """表头写「（万元）」「（千元）」时整列乘倍数；写「（元）」或不写按元。"""
    return unit_mult(s)


ALIAS = {
    "name": ("姓名", "员工姓名", "员工", "名字", "人员", "纳税人"),
    "month": ("月份", "所属月份", "发放月份", "年月", "期间", "账期", "日期"),
    "salary": ("月工资", "应发工资", "工资薪金", "工资", "月薪", "应发合计", "应发", "收入"),
    "bonus": ("年终奖", "全年一次性奖金", "年终奖金", "奖金"),
    "labor": ("劳务报酬", "劳务收入", "劳务费", "劳务"),
    "royalty": ("稿酬所得", "稿酬", "稿费"),
    "social": ("社保公积金个人", "个人社保", "社保公积金", "五险一金", "三险一金", "社保", "公积金"),
    "special": ("专项附加扣除", "专项附加", "附加扣除"),
}


def has_unit(v):
    """单元格自己带单位（1.2万、8千）时，不再乘表头的（万元）倍数。"""
    return isinstance(v, str) and bool(re.search(r"(万|千|w|W|k|K)元?$", v.strip()))


def read_income(f):
    """读收入表，返回逐行 dict 列表。列名认 ALIAS 里的写法，金额带逗号/¥/万都能读。"""
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx，.xls 请先在 Excel 里另存为 .xlsx")
    try:
        found_header = False
        for ws in wb.worksheets:
            data = [list(r) for r in ws.iter_rows(values_only=True)]
            hrow, cols, mults = None, {}, {}
            for i, r in enumerate(data[:15]):
                hit, mul = {}, {}
                for key, names in ALIAS.items():
                    for j, c in enumerate(r):
                        h = norm_header(c)
                        if not h:
                            continue
                        if h in names or any(h.startswith(n) for n in names):
                            if key not in hit:
                                hit[key] = j
                                mul[key] = money_header_mult(c)
                            break
                if "salary" in hit or "bonus" in hit:
                    hrow, cols, mults = i, hit, mul
                    break
            if hrow is None:
                continue
            found_header = True

            out = []
            for ri, r in enumerate(data[hrow + 1:], start=hrow + 2):
                if not any(v not in (None, "") for v in r):
                    continue

                def g(key):
                    j = cols.get(key)
                    if j is None or j >= len(r):
                        return None
                    x = parse_money(r[j], f"{f.name} 第 {ri} 行 {FIELD_CN[key]}")
                    if x is None:
                        return None
                    return x * (1.0 if has_unit(r[j]) else mults.get(key, 1.0))

                vals = {}
                for key in MONEY_FIELDS:
                    vals[key] = g(key)
                if all(v is None for v in vals.values()):
                    continue
                name = ""
                if "name" in cols and cols["name"] < len(r) and r[cols["name"]] not in (None, ""):
                    name = str(r[cols["name"]]).strip()
                name = name or f"第 {len(out) + 1} 人"
                month = 0
                if "month" in cols and cols["month"] < len(r):
                    try:
                        month = parse_month(r[cols["month"]])
                    except hk.UserError as ex:
                        raise hk.UserError(f"{f.name} 第 {ri} 行（{name}）：{ex}。写 1–12 就行")
                row = {"name": name, "month": month, "row": ri}
                for key in MONEY_FIELDS:
                    row[key] = vals[key] if vals[key] is not None else 0.0
                out.append(row)
            if out:
                for n, row in enumerate(out, 1):
                    if not row["month"]:
                        row["month"] = n if n <= 12 else 12
                return out
        if found_header:
            return []   # 表头认出来了，但一行数据都没有
        raise hk.UserError(
            f"{f.name} 里没认出工资列：表头写「姓名」「月份」「月工资」「年终奖」「劳务报酬」"
            f"「稿酬」「社保公积金」「专项附加扣除」；括号里的单位（元/万元）会按表头换算")
    finally:
        wb.close()


def group_rows(rows):
    """按人分组、按月排序；同一人同月多行的合并成一行。"""
    order, bucket = [], {}
    for r in rows:
        if r["name"] not in bucket:
            bucket[r["name"]] = []
            order.append(r["name"])
        bucket[r["name"]].append(r)
    people = []
    for name in order:
        rs = sorted(bucket[name], key=lambda x: (x["month"], x["row"]))
        merged, dups = [], []
        for r in rs:
            if merged and merged[-1]["month"] == r["month"]:
                m = merged[-1]
                for k in MONEY_FIELDS:
                    m[k] = round(m[k] + r[k], 2)
                m["rows"].append(r["row"])
                dups.append(r["month"])
                continue
            rr = dict(r)
            rr["rows"] = [r["row"]]
            merged.append(rr)
        people.append({"name": name, "rows": merged, "dups": sorted(set(dups))})
    return people


# ---------- 校验 ----------

def validate_person(p):
    """返回 (错误, 提醒)。错误会让 check 和 compute 停下来。"""
    errs, warns = [], []
    name = p["name"]
    rows = p["rows"]
    for r in rows:
        loc = "第 " + "、".join(str(x) for x in r["rows"]) + f" 行（{name}，{r['month']} 月）"
        for k in MONEY_FIELDS:
            v = r[k]
            if v != v or v in (float("inf"), float("-inf")):
                errs.append(f"{loc}：{FIELD_CN[k]}不是有效数字")
            elif v < 0:
                errs.append(f"{loc}：{FIELD_CN[k]} {v:,.2f} 是负数。收入不填负数——"
                            f"退款、冲红、上月多发的扣回，把这行改成实际应发数，负数部分不在这里抵")
            elif v > CAP_AMOUNT:
                errs.append(f"{loc}：{FIELD_CN[k]} {v:,.0f} 超过 1 亿，像单位写错了。"
                            f"表头标了「（万元）」的，数值按万元填（1.2 就是 12,000 元）；"
                            f"表头写「（元）」却填了万元数，去掉 10000 倍或改表头")
        if r["salary"] <= 0 and (r["labor"] > 0 or r["royalty"] > 0):
            warns.append(f"{loc}：工资是 0、只有劳务/稿酬，这个月累计仍然按 5,000 减除；"
                         f"如果这个人当月是离职/停薪，确认一下对不对")
        if r["social"] + r["special"] > r["salary"] > 0:
            warns.append(f"{loc}：社保公积金 + 专项附加扣除 {r['social'] + r['special']:,.0f} "
                         f"大于这个月工资 {r['salary']:,.0f}，本月不用预扣；多半是社保里混进了单位缴的部分")

    salary = round(sum(r["salary"] for r in rows), 2)
    social = round(sum(r["social"] for r in rows), 2)
    special = round(sum(r["special"] for r in rows), 2)
    bonus = round(sum(r["bonus"] for r in rows), 2)
    labor = round(sum(r["labor"] for r in rows), 2)
    royalty = round(sum(r["royalty"] for r in rows), 2)

    if social + special > salary + EPS:
        errs.append(
            f"{name}：全年社保公积金 {social:,.0f} + 专项附加扣除 {special:,.0f} = "
            f"{social + special:,.0f}，大于全年工资 {salary:,.0f}（扣除大于收入）。"
            f"两种常见原因：①工资填的是某一个月、不是全年合计，或者有几个月漏了行；"
            f"②社保公积金里填了单位缴的那一半。改法：工资填全年应发合计（税前），"
            f"社保只填个人扣的部分；确实只干了几个月的话，把 12 个月都列上，没上班的月份工资写 0")
    if salary > 0 and social > salary * 0.5:
        warns.append(f"{name}：社保公积金占工资 {social / salary * 100:,.0f}%，偏高，"
                     f"确认只填了个人缴纳部分（养老 8%、医疗 2%、失业 0.5%、公积金 5–12%）")
    if salary <= 0 and bonus <= 0 and labor <= 0 and royalty <= 0:
        errs.append(f"{name}：全年收入都是 0，这个人没有可算的数——删掉这人的行，或把收入补上")
    bonus_months = [r["month"] for r in rows if r["bonus"] > 0]
    if len(bonus_months) > 1:
        warns.append(f"{name}：年终奖出现在 {len(bonus_months)} 个月（{'、'.join(map(str, bonus_months))} 月），"
                     f"全年一次性奖金一年只能用一次，本表按一笔合计算；另一笔应并入当月工资，"
                     f"改法：把第二笔的钱加到那个月的工资列")
    if p["dups"]:
        warns.append(f"{name}：{'、'.join(map(str, p['dups']))} 月有重复行，已按月合并算；"
                     f"同一人同月填一行就行")
    if rows and rows[0]["month"] != 1:
        warns.append(f"{name}：表里从 {rows[0]['month']} 月开始，累计减除费用按「在本表里的第几个月」算"
                     f"（5000 × 任职月份数）；如果 1 月起就在本单位，把前面几个月也列上")
    z = blind_zone(bonus) if bonus > 0 else None
    if z:
        b, up = z
        warns.append(f"{name}：年终奖 {bonus:,.0f} 落在 {b:,.0f} 元的盲区（{b:,.0f}–{up:,.0f}），"
                     f"发到 {b:,.0f} 元或发到 {up:,.0f} 元以上，到手都更多")
    return errs, warns


def validate_vat(vat_type, rate):
    if rate is None:
        return
    allowed = VAT_SMALL if vat_type == "小规模" else VAT_GENERAL
    if round(float(rate)) not in allowed or abs(float(rate) - round(float(rate))) > 1e-9:
        if vat_type == "小规模":
            raise hk.UserError(f"小规模纳税人没有 {float(rate):g}% 这一档：只有 1%（现行减按）和 3%（法定征收率）。"
                               f"要算 6% / 9% / 13% 请用 --vat-type 一般纳税人")
        raise hk.UserError(f"一般纳税人没有 {float(rate):g}% 这一档：可选 6%（服务）、9%（建筑/运输/不动产）、"
                           f"13%（货物）。小规模请用 --vat-type 小规模，只有 1% 和 3%")


def vat_default_rate(vat_type, rate):
    if rate is not None:
        return float(rate)
    return 1.0 if vat_type == "小规模" else 6.0


# ---------- 单人测算 ----------

def calc_person(p):
    rows = p["rows"]
    monthly = []
    cum_inc = cum_soc = cum_sp = 0.0
    withheld = 0.0
    prev_rate = None
    for i, r in enumerate(rows, 1):
        cum_inc = round(cum_inc + r["salary"], 2)
        cum_soc = round(cum_soc + r["social"], 2)
        cum_sp = round(cum_sp + r["special"], 2)
        basic = round(BASIC_MONTH * i, 2)
        taxable = round(max(0.0, cum_inc - basic - cum_soc - cum_sp), 2)
        rate, qd = rate_of(taxable)
        tax_cum = tax_of(taxable)
        due = round(max(0.0, tax_cum - withheld), 2)   # 算出来是负数的月份不退税，结转下期
        withheld = round(withheld + due, 2)
        monthly.append({
            "month": r["month"], "salary": r["salary"], "social": r["social"],
            "special": r["special"], "basic": basic, "cum_income": cum_inc,
            "cum_deduct": round(basic + cum_soc + cum_sp, 2), "cum_taxable": taxable,
            "rate": rate, "qd": qd, "tax_cum": tax_cum, "tax": due,
            "net": round(r["salary"] - r["social"] - due, 2),
            "rate_changed": prev_rate is not None and abs(rate - prev_rate) > 1e-9,
        })
        prev_rate = rate

    salary = round(sum(r["salary"] for r in rows), 2)
    social = round(sum(r["social"] for r in rows), 2)
    special = round(sum(r["special"] for r in rows), 2)
    bonus = round(sum(r["bonus"] for r in rows), 2)
    labor_pays = [r["labor"] for r in rows if r["labor"] > 0]
    royalty_pays = [r["royalty"] for r in rows if r["royalty"] > 0]
    labor = round(sum(labor_pays), 2)
    royalty = round(sum(royalty_pays), 2)

    labor_inc = round(sum(labor_income(x) for x in labor_pays), 2)
    royalty_inc = round(sum(royalty_income(x) for x in royalty_pays), 2)
    income_amount = round(salary + labor_inc + royalty_inc, 2)
    taxable = round(max(0.0, income_amount - BASIC_YEAR - social - special), 2)
    rate, qd = rate_of(taxable)
    annual_tax = tax_of(taxable)

    labor_wh = round(sum(labor_tax(x) for x in labor_pays), 2)
    royalty_wh = round(sum(royalty_tax(x) for x in royalty_pays), 2)
    prepaid = round(withheld + labor_wh + royalty_wh, 2)
    settle = round(annual_tax - prepaid, 2)

    bt = bonus_tax(bonus)
    sep = round(annual_tax + bt, 2)
    merged = tax_of(round(taxable + bonus, 2))
    diff = round(merged - sep, 2)
    better = "单独计税" if diff > EPS else ("并入综合所得" if diff < -EPS else "两种一样")
    saving = round(abs(diff), 2)
    total_tax = round(min(sep, merged), 2)
    gross = round(salary + bonus + labor + royalty, 2)

    return {**p, "monthly": monthly, "salary": salary, "social": social, "special": special,
            "bonus": bonus, "labor": labor, "royalty": royalty, "labor_inc": labor_inc,
            "royalty_inc": royalty_inc, "income_amount": income_amount, "taxable": taxable,
            "rate": rate, "qd": qd, "annual_tax": annual_tax, "withheld": withheld,
            "labor_wh": labor_wh, "royalty_wh": royalty_wh, "prepaid": prepaid, "settle": settle,
            "bonus_rate": bonus_rate(bonus)[0] if bonus > 0 else 0.0,
            "bonus_qd": bonus_rate(bonus)[1] if bonus > 0 else 0.0,
            "bonus_tax": bt, "sep": sep, "merged": merged, "diff": diff, "better": better,
            "saving": saving, "total_tax": total_tax, "gross": gross,
            "eff": round(total_tax / gross, 6) if gross else 0.0,
            "eff_comp": round(annual_tax / income_amount, 6) if income_amount else 0.0,
            "blind": blind_zone(bonus) if bonus > 0 else None}


# ---------- 输出小工具 ----------

def fmt(x, nd=0):
    try:
        return f"{float(x):,.{nd}f}"
    except (TypeError, ValueError):
        return str(x)


def pct(x, nd=2):
    return f"{float(x) * 100:,.{nd}f}%"


def signed(x):
    v = float(x)
    if abs(v) < EPS:
        return "0"
    return ("+ " if v > 0 else "− ") + fmt(abs(v), 2)


def settle_text(x):
    v = float(x)
    if abs(v) < EPS:
        return "0"
    return ("补 " if v > 0 else "退 ") + fmt(abs(v), 2)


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
        sec.top_margin = sec.bottom_margin = Cm(2.0)
        sec.left_margin = sec.right_margin = Cm(2.2)
        self.width = 16.6

    def run(self, p, text, size=10.5, font="宋体", bold=False, color=None):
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

    def p(self, text="", size=10.5, font="宋体", bold=False, center=False, before=0, after=3, color=None):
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
        q = self.p(text, size, "黑体", True, before=12, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        ncol = len(widths)
        t = self.d.add_table(rows=len(allr), cols=ncol)
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j in range(ncol):
                v = r[j] if j < len(r) else ""
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=5)
        return t

    def save(self, out):
        self.d.save(str(out))


# ---------- Excel ----------

def _sheet_title(ws, title, subtitle, head, row=3, fill="DCE6F1"):
    from openpyxl.styles import Alignment, Font, PatternFill
    ws.cell(1, 1, title).font = Font(bold=True, size=13)
    ws.cell(2, 1, subtitle).font = Font(size=9, color="787878")
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(horizontal="center", wrap_text=True, vertical="center")
    ws.row_dimensions[row].height = 34


def _widths(ws, widths):
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def write_xlsx(out, people, vat, src):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    tot = {
        "salary": round(sum(p["salary"] for p in people), 2),
        "bonus": round(sum(p["bonus"] for p in people), 2),
        "labor": round(sum(p["labor"] for p in people), 2),
        "royalty": round(sum(p["royalty"] for p in people), 2),
        "social": round(sum(p["social"] for p in people), 2),
        "special": round(sum(p["special"] for p in people), 2),
        "tax": round(sum(p["total_tax"] for p in people), 2),
    }
    tot["gross"] = round(sum(p["gross"] for p in people), 2)
    tot["eff"] = round(tot["tax"] / tot["gross"], 6) if tot["gross"] else 0.0

    # 1 人员汇总
    ws = wb.active
    ws.title = "人员汇总"
    head = ["姓名", "工资合计", "年终奖", "劳务报酬", "稿酬", "社保公积金", "专项附加扣除",
            "综合所得收入额", "应纳税所得额", "适用税率", "年度应纳税额", "已预扣合计",
            "应补（退）", "年终奖单独合计", "年终奖并入合计", "更省的方式", "差额（并入−单独）",
            "全年个税合计", "实际税负率"]
    _sheet_title(ws, f"个税与税费测算（{len(people)} 人）",
                 f"数据来源：{src}；本机测算，不联网、不上传；金额单位：元", head)
    for i, p in enumerate(people, 4):
        vals = [p["name"], p["salary"], p["bonus"], p["labor"], p["royalty"], p["social"],
                p["special"], p["income_amount"], p["taxable"], p["rate"], p["annual_tax"],
                p["prepaid"], p["settle"], p["sep"], p["merged"], p["better"], p["diff"],
                p["total_tax"], p["eff"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 10:
                c.number_format = "0%"
            elif j == 19:
                c.number_format = "0.00%"
            elif j >= 2:
                c.number_format = "#,##0.00"
        if p["settle"] > EPS:
            ws.cell(i, 13).font = Font(color="C00000")
    r = 4 + len(people)
    ws.cell(r, 1, "合计").font = Font(bold=True)
    for j, key in ((2, "salary"), (3, "bonus"), (4, "labor"), (5, "royalty"), (6, "social"),
                   (7, "special"), (18, "tax")):
        c = ws.cell(r, j, tot[key])
        c.number_format = "#,##0.00"
        c.font = Font(bold=True)
    c = ws.cell(r, 19, tot["eff"])
    c.number_format = "0.00%"
    c.font = Font(bold=True)
    ws.cell(r + 2, 1, "口径").font = Font(bold=True)
    ws.cell(r + 2, 2, "工资按累计预扣法；年终奖两种方式取更省的一种计入「全年个税合计」；"
                      "实际税负率 = 全年个税合计 ÷ 全年税前收入（工资+年终奖+劳务+稿酬）")
    ws.cell(r + 3, 2, DISCLAIM)
    _widths(ws, [10, 12, 12, 12, 11, 12, 13, 14, 14, 9, 13, 12, 12, 14, 14, 12, 15, 12, 11])
    ws.freeze_panes = "B4"

    # 2 每月明细
    ws = wb.create_sheet("每月明细")
    head = ["姓名", "月份", "月工资", "社保公积金", "专项附加扣除", "累计收入",
            "累计减除费用", "累计扣除合计", "累计应纳税所得额", "适用税率", "速算扣除数",
            "累计税额", "本月预扣", "本月税后工资"]
    _sheet_title(ws, "每月预扣明细（累计预扣法）",
                 "本月预扣 = 累计税额 − 已预扣累计；税后工资 = 月工资 − 社保公积金 − 本月预扣（专项附加不发现金）",
                 head, fill="E2EFDA")
    i = 4
    for p in people:
        for m in p["monthly"]:
            vals = [p["name"], m["month"], m["salary"], m["social"], m["special"],
                    m["cum_income"], m["basic"], m["cum_deduct"], m["cum_taxable"], m["rate"],
                    m["qd"], m["tax_cum"], m["tax"], m["net"]]
            for j, v in enumerate(vals, 1):
                c = ws.cell(i, j, v)
                if j == 10:
                    c.number_format = "0%"
                elif j >= 3:
                    c.number_format = "#,##0.00"
            if m["rate_changed"]:
                for j in range(1, 15):
                    ws.cell(i, j).fill = PatternFill("solid", fgColor="FFF2CC")
                ws.cell(i, 10).font = Font(bold=True, color="C00000")
            i += 1
    ws.cell(i + 1, 1, "黄色行：累计所得跨了税率档，这个月的税额会跳一下（累计法的正常现象，全年合计不变）。")
    _widths(ws, [10, 6, 11, 12, 13, 12, 13, 13, 16, 9, 11, 12, 11, 13])
    ws.freeze_panes = "C4"

    # 3 年终奖对比
    ws = wb.create_sheet("年终奖对比")
    head = ["姓名", "年终奖", "综合所得应纳税所得额", "年终奖适用税率", "年终奖单独税额",
            "单独计税合计", "并入后应纳税所得额", "并入综合所得合计", "差额（并入−单独）",
            "更省的方式", "省税额", "盲区提醒"]
    _sheet_title(ws, "年终奖：单独计税 vs 并入综合所得",
                 "单独计税：奖金÷12 查按月表；并入：奖金加进综合所得按年度表算", head, fill="FCE4D6")
    for i, p in enumerate(people, 4):
        note = ""
        if p["blind"]:
            b, up = p["blind"]
            note = f"盲区：发 {fmt(b)} 元或 {fmt(up)} 元以上到手更多"
        vals = [p["name"], p["bonus"], p["taxable"], p["bonus_rate"], p["bonus_tax"],
                p["sep"], round(p["taxable"] + p["bonus"], 2), p["merged"], p["diff"],
                p["better"], p["saving"], note]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 4:
                c.number_format = "0%"
            elif j >= 2:
                c.number_format = "#,##0.00"
        if note:
            ws.cell(i, 12).font = Font(color="C00000")
    _widths(ws, [10, 12, 18, 13, 14, 14, 18, 16, 17, 13, 11, 34])
    ws.freeze_panes = "B4"

    # 4 临界点
    ws = wb.create_sheet("临界点")
    head = ["临界点（元）", "临界点税额", "多发 1 元税额", "多缴税额", "临界点到手",
            "多发 1 元到手", "到手减少", "多发到多少才追平（元）", "盲区宽度（元）"]
    _sheet_title(ws, "年终奖临界点与盲区",
                 "奖金只多 1 元就整笔跳档；落在「临界点～追平点」之间，多发钱反而少拿钱", head, fill="E2EFDA")
    for i, rw in enumerate(critical_rows(), 4):
        vals = [rw["bonus"], rw["tax"], rw["tax_next"], rw["more"], rw["net"], rw["net_next"],
                rw["net_drop"], rw["upper"], rw["gap"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.number_format = "#,##0.00" if j > 1 else "#,##0"
    _widths(ws, [13, 13, 14, 12, 13, 13, 11, 22, 13])

    # 5 增值税附加
    ws = wb.create_sheet("增值税附加")
    head = ["项目", "数值", "说明"]
    _sheet_title(ws, "增值税与附加税费",
                 f"参数：{vat['type']}｜{vat['city']}｜{'含税' if vat['included'] else '不含税'}金额"
                 f"｜{'附加减半' if vat['halve'] else '附加全额'}；本机测算", head, fill="FCE4D6")
    rows = [
        ("纳税人类型", vat["type"], "小规模纳税人或一般纳税人"),
        ("征收率 / 税率", vat["rate_pct"] / 100.0, "小规模 1%、3%；一般纳税人 6%、9%、13%"),
        ("金额口径", "含税" if vat["included"] else "不含税", "输入的是含税还是不含税销售额"),
        ("金额（输入）", vat["amount"], "发票金额或销售额"),
        ("不含税销售额", vat["ex"], "含税金额 ÷（1+征收率）；不含税金额直接取数"),
        ("增值税", vat["vat"], "不含税销售额 × 征收率"),
        (f"城建税（{vat['city']} {vat['city_rate'] * 100:g}%）", vat["urban"], "增值税 × 城建税税率"),
        ("教育费附加（3%）", vat["edu"], "增值税 × 3%"),
        ("地方教育附加（2%）", vat["local"], "增值税 × 2%"),
        ("附加税费合计", vat["sur"], "城建 + 教育费附加 + 地方教育附加"),
        ("税费合计", vat["total"], "增值税 + 附加税费"),
        ("综合税负", vat["burden"], "税费合计 ÷ 含税销售额"),
    ]
    for i, (a, b, c) in enumerate(rows, 4):
        ws.cell(i, 1, a)
        cell = ws.cell(i, 2, b)
        if isinstance(b, float) and a == "综合税负":
            cell.number_format = "0.00%"
        elif isinstance(b, float) and a == "征收率 / 税率":
            cell.number_format = "0%"
        elif isinstance(b, (int, float)):
            cell.number_format = "#,##0.00"
        ws.cell(i, 3, c).alignment = Alignment(wrap_text=True, vertical="center")
    r = 4 + len(rows) + 1
    ws.cell(r, 1, "提示").font = Font(bold=True)
    ws.cell(r, 2, vat_note(vat))
    ws.cell(r + 1, 2, DISCLAIM)
    _widths(ws, [22, 16, 62])

    # 6 税率表
    ws = wb.create_sheet("税率表")
    ws.cell(1, 1, "税率表和口径").font = Font(bold=True, size=13)
    ws.cell(2, 1, "工资、年终奖、劳务稿酬、增值税与附加").font = Font(size=9, color="787878")
    i = 4

    def block(title, head):
        nonlocal i
        ws.cell(i, 1, title).font = Font(bold=True, size=11)
        i += 1
        for j, h in enumerate(head, 1):
            c = ws.cell(i, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="D9E1F2")
            c.alignment = Alignment(horizontal="center")
        i += 1

    def tier_rows_of(table, unit):
        nonlocal i
        for k, (cap, rate, qd) in enumerate(table, 1):
            if cap is None:
                rng = f"超过 {fmt(table[-2][0])}"
            elif k == 1:
                rng = f"不超过 {fmt(cap)}"
            else:
                rng = f"{fmt(table[k - 2][0])} – {fmt(cap)}"
            ws.cell(i, 1, k)
            ws.cell(i, 2, rng + unit)
            ws.cell(i, 3, rate).number_format = "0%"
            ws.cell(i, 4, qd).number_format = "#,##0"
            i += 1
        return i

    block("一、居民个人综合所得年度税率表（工资、年终奖并入、劳务、稿酬汇算都用这张）",
          ["级数", "应纳税所得额（元）", "税率", "速算扣除数"])
    i = tier_rows_of(ANNUAL, "")
    i += 1
    block("二、年终奖单独计税：奖金 ÷ 12 查这张按月换算表", ["级数", "奖金÷12（元）", "税率", "速算扣除数"])
    i = tier_rows_of(BONUS_MONTHLY, "")
    i += 1
    block("三、劳务报酬预扣（按应纳税所得额查）", ["级数", "应纳税所得额（元）", "预扣率", "速算扣除数"])
    i = tier_rows_of(LABOR, "")
    i += 1
    block("四、增值税与附加", ["项目", "档位 / 计税依据", "税率", ""])
    for name, desc, rate_ in [
        ("增值税（小规模）", "不含税销售额", "1%（现行减按）、3%"),
        ("增值税（一般）", "不含税销售额（销项）", "6%（服务）、9%（建筑/运输/不动产）、13%（货物）"),
        ("城建税", "增值税", "7%（市区）、5%（县城/镇）、1%（其他）"),
        ("教育费附加", "增值税", "3%"),
        ("地方教育附加", "增值税", "2%"),
    ]:
        ws.cell(i, 1, name)
        ws.cell(i, 2, desc)
        ws.cell(i, 3, rate_)
        i += 1
    i += 1
    ws.cell(i, 1, "口径：工资薪金累计预扣；劳务报酬、稿酬预扣后年终并入综合所得汇算；"
                  "年终奖单独计税政策延续至 2027 年底。")
    ws.cell(i + 1, 1, DISCLAIM)
    _widths(ws, [40, 30, 30, 14])
    wb.save(str(out))


# ---------- 报告 ----------

def docx_report(out, people, vat, src):
    n = len(people)
    months = sorted({m["month"] for p in people for m in p["monthly"]})
    d = Doc()
    d.p("个税与税费测算说明", 20, "黑体", True, center=True, after=2)
    d.p(f"数据来源：{src}　｜　{n} 人　｜　月份 {'、'.join(map(str, months))}　｜　"
        f"本机测算，不联网、不上传", 9, color=(110, 110, 110), center=True, after=10)

    d.h("一、算的是什么")
    d.table(["项目", "内容"], [
        ["范围", "居民个人工资薪金、全年一次性奖金、劳务报酬、稿酬；企业增值税及附加税费"],
        ["数据", f"{src}：每人每月一行，含月工资、年终奖、劳务报酬、稿酬、社保公积金（个人部分）、专项附加扣除"],
        ["金额", "全部是税前（应发）金额，单位元；表头写「万元」会按 ×10000 换算"],
        ["没算", "境外所得、经营所得、股权激励、年金、一次性补偿、多处工资合并、进项抵扣"],
    ], [3.2, 13.4])

    d.h("二、工资薪金：累计预扣法")
    d.p("每月不是把当月工资单独算，而是把从 1 月到这个月的收入、扣除全加起来算累计税额，再减已经扣过的：", after=2)
    d.p("累计应纳税所得额 = 累计工资收入 − 5,000 × 任职月份数 − 累计社保公积金 − 累计专项附加扣除", 10.5, "黑体")
    d.p("本月应预扣 = 累计应纳税所得额 × 适用税率 − 速算扣除数 − 累计已预扣（算出负数时本月按 0，结转下期）",
        10.5, "黑体")
    d.p("所以年初税率低、年中累计所得跨档后，某个月的税额会跳一下，这是正常的，全年合计不变。", after=4)
    rows = []
    for p in people:
        rows.append([p["name"], fmt(p["salary"]), fmt(p["social"]), fmt(p["special"]),
                     fmt(p["taxable"]), pct(p["rate"], 0), fmt(p["annual_tax"]),
                     fmt(p["prepaid"]), settle_text(p["settle"])])
    d.table(["姓名", "年工资", "社保公积金", "专项附加", "应纳税所得额", "税率", "年度税额",
             "已预扣", "应补（退）"], rows, [2.0, 2.3, 2.3, 2.2, 2.4, 1.5, 2.2, 2.0, 2.0], 8.5)
    d.hint("「已预扣」= 工资累计预扣 + 劳务报酬预扣 + 稿酬预扣。「应补（退）」是汇算结果：正数补税，负数退税。")

    d.h("三、年终奖：单独计税还是并入综合所得")
    d.p("方式一（单独计税）：奖金 ÷ 12 查按月换算表，税额 = 奖金 × 税率 − 速算扣除数，速算扣除数只扣一次。", after=2)
    d.p("方式二（并入综合所得）：奖金加进综合所得应纳税所得额，一起按年度税率表算。", after=4)
    rows = []
    for p in people:
        rows.append([p["name"], fmt(p["bonus"]), fmt(p["bonus_tax"]), fmt(p["sep"]),
                     fmt(p["merged"]), p["better"], fmt(p["saving"])])
    d.table(["姓名", "年终奖", "单独·奖金税额", "单独计税合计", "并入合计", "更省", "省税"],
            rows, [2.0, 2.4, 2.8, 2.8, 2.4, 2.8, 2.0], 8.5)
    d.p("临界点和盲区（单独计税）：奖金刚过临界点 1 元，整笔跳到下一档，会出现「多发钱、到手反而少」。", after=3)
    rows = []
    for r in critical_rows():
        rows.append([fmt(r["bonus"]), fmt(r["tax"], 2), fmt(r["tax_next"], 2), "+" + fmt(r["more"], 2),
                     fmt(r["upper"], 2) if r["upper"] else "—", fmt(r["gap"], 2) if r["gap"] else "—"])
    d.table(["临界点", "临界点税额", "多发 1 元税额", "多缴", "多发到多少才追平", "盲区宽度"],
            rows, [2.6, 3.0, 3.2, 2.4, 3.6, 2.6], 9)
    d.hint("奖金落在「临界点～追平点」之间时，多发钱到手更少；要么贴着临界点发，要么一次跨过盲区。")

    d.h("四、劳务报酬和稿酬")
    d.p("劳务报酬预扣：一次收入不超过 800 元不预扣；不超过 4,000 元减 800 元；4,000 元以上减 20%。"
        "应纳税所得额不超过 20,000 元按 20%，20,000–50,000 元按 30%（速算扣除 2,000），"
        "超过 50,000 元按 40%（速算扣除 7,000）。", after=3)
    d.p("稿酬预扣：先按上面同样规则减费用，收入额再减按 70% 计算，按 20% 预扣（实际约 11.2%）。", after=3)
    d.p("年度汇算：劳务报酬按「收入 × 80%」、稿酬按「收入 × 80% × 70%」计入综合所得收入额，"
        "和工资合并按年度税率表算，再减掉已经预扣的税——预扣多了会退税，预扣少了要补税。", after=4)
    rows = []
    for p in people:
        rows.append([p["name"], fmt(p["labor"]), fmt(p["labor_wh"]), fmt(p["royalty"]),
                     fmt(p["royalty_wh"]), fmt(p["labor_inc"] + p["royalty_inc"])])
    d.table(["姓名", "劳务报酬", "劳务预扣税", "稿酬", "稿酬预扣税", "汇算计入的收入额"],
            rows, [2.2, 3.0, 2.8, 2.8, 2.8, 3.2], 8.5)
    d.hint("汇算时劳务一律按 80%、稿酬按 56% 计入收入额，和预扣时的 800 元减除不完全一样，差额在汇算里找平。")

    d.h("五、增值税与附加税费")
    d.p(f"按{vat['type']}、{vat['rate_pct']:g}% 征收率/税率、{vat['city']}（城建税 {vat['city_rate'] * 100:g}%）测算。", after=3)
    d.p("不含税销售额 = 含税金额 ÷（1 + 征收率）；增值税 = 不含税销售额 × 征收率；"
        "附加税费 = 增值税 ×（城建税税率 + 3% + 2%）。", 10.5, "黑体", after=4)
    d.table(["项目", "数值", "说明"], [
        ["金额（" + ("含税" if vat["included"] else "不含税") + "）", fmt(vat["amount"], 2), "输入数"],
        ["不含税销售额", fmt(vat["ex"], 2), "含税 ÷（1+征收率）"],
        ["增值税", fmt(vat["vat"], 2), "不含税 × 征收率"],
        [f"城建税（{vat['city']} {vat['city_rate'] * 100:g}%）", fmt(vat["urban"], 2), "增值税 × 城建税率"],
        ["教育费附加 3%", fmt(vat["edu"], 2), "增值税 × 3%"],
        ["地方教育附加 2%", fmt(vat["local"], 2), "增值税 × 2%"],
        ["附加税费合计", fmt(vat["sur"], 2), "三项相加"],
        ["税费合计", fmt(vat["total"], 2), "增值税 + 附加"],
        ["综合税负", pct(vat["burden"]), "税费合计 ÷ 含税销售额"],
    ], [5.2, 4.4, 7.0])
    d.hint(vat_note(vat))

    d.h("六、边界和没算的")
    for line in [
        "只算居民个人：非居民个人按月表算，口径不同；境外所得要单独抵免。",
        "工资只按本表这一家单位的收入算；同一年在两家单位拿工资的，汇算要把两边合起来。",
        "年终奖一年只能用一次单独计税；同一年两笔奖金，另一笔只能并入工资。",
        "专项附加扣除按填的数全额扣，不校验凭证和额度（子女教育、赡养老人、房贷房租等有上限）。",
        "社保公积金按填的金额扣，不校验当地缴费基数上下限和比例。",
        "增值税只按一个税率算一档，混合经营、差额征税、免税项目、进项抵扣都没算。",
    ]:
        d.p("· " + line, 10, after=1)

    d.h("七、免责")
    d.p(DISCLAIM + "政策会调整（如小规模征收率、附加税费减免），实际申报前请以主管税务机关口径和最新文件为准；"
        "金额较大或情形复杂的，建议请税务师复核。", 10, color=(120, 120, 120))

    d.h("附：税率表")
    d.table(["级数", "综合所得应纳税所得额（元）", "税率", "速算扣除数"], [
        ["1", "不超过 36,000", "3%", "0"],
        ["2", "36,000 – 144,000", "10%", "2,520"],
        ["3", "144,000 – 300,000", "20%", "16,920"],
        ["4", "300,000 – 420,000", "25%", "31,920"],
        ["5", "420,000 – 660,000", "30%", "52,920"],
        ["6", "660,000 – 960,000", "35%", "85,920"],
        ["7", "超过 960,000", "45%", "181,920"],
    ], [1.8, 8.6, 2.4, 3.4], 9)
    d.table(["级数", "奖金 ÷ 12（元）", "税率", "速算扣除数"], [
        ["1", "不超过 3,000", "3%", "0"],
        ["2", "3,000 – 12,000", "10%", "210"],
        ["3", "12,000 – 25,000", "20%", "1,410"],
        ["4", "25,000 – 35,000", "25%", "2,660"],
        ["5", "35,000 – 55,000", "30%", "4,410"],
        ["6", "55,000 – 80,000", "35%", "7,160"],
        ["7", "超过 80,000", "45%", "15,160"],
    ], [1.8, 8.6, 2.4, 3.4], 9)
    d.table(["级数", "劳务报酬应纳税所得额（元）", "预扣率", "速算扣除数"], [
        ["1", "不超过 20,000", "20%", "0"],
        ["2", "20,000 – 50,000", "30%", "2,000"],
        ["3", "超过 50,000", "40%", "7,000"],
    ], [1.8, 8.6, 2.4, 3.4], 9)
    d.table(["税种", "档位", "计税依据"], [
        ["增值税（小规模）", "1%（现行减按）、3%", "不含税销售额"],
        ["增值税（一般）", "6%、9%、13%", "不含税销售额（销项）"],
        ["城建税", "7%（市区）、5%（县城/镇）、1%（其他）", "增值税"],
        ["教育费附加", "3%", "增值税"],
        ["地方教育附加", "2%", "增值税"],
    ], [4.4, 7.4, 4.8], 9)
    d.save(out)


# ---------- 命令 ----------

SAMPLE_PEOPLE = [
    ("张一", 12000, 15000, 2000, 2000, 36000, 0, 0, "7 月调薪；年终奖正好 3.6 万临界点"),
    ("李二", 25000, 25000, 3500, 3000, 144000, 30000, 0, "3 月一笔劳务 3 万；年终奖 14.4 万"),
    ("王三", 8000, 8000, 1200, 1000, 12000, 0, 20000, "6 月一笔稿酬 2 万；年终奖两种算法一样"),
    ("赵四", 45000, 45000, 5200, 5000, 300000, 0, 0, "高收入；年终奖 30 万，单独计税明显更省"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "收入记录.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "收入记录"
    ws["A1"] = "示例：4 个人 12 个月的收入记录（数字是编的，只用来试 check / compute）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["姓名", "月份", "月工资（元）", "年终奖（元）", "劳务报酬（元）", "稿酬（元）",
            "社保公积金（元）", "专项附加扣除（元）"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    i = 3
    for name, s1, s2, social, special, bonus, labor, royalty, _note in SAMPLE_PEOPLE:
        for m in range(1, 13):
            vals = [name, m, s1 if m <= 6 else s2, bonus if m == 12 else 0,
                    labor if m == 3 else 0, royalty if m == 6 else 0, social, special]
            for j, v in enumerate(vals, 1):
                c = ws.cell(i, j, v)
                if j >= 3:
                    c.number_format = "#,##0"
            i += 1
    for j, w in enumerate([10, 6, 12, 12, 13, 11, 14, 16], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("填表说明")
    lines = [
        "一行 = 一个人一个月。同一个人 12 个月就是 12 行，月份写 1–12。",
        "月工资：这个月的应发工资（税前），不是到手数。",
        "年终奖：全年一次性奖金，填在发钱的那个月；一年只有一笔能按单独计税算。",
        "劳务报酬 / 稿酬：填在收到钱的那个月，没有就写 0；一次收入一行。",
        "社保公积金：只填个人扣的部分（养老、医疗、失业、住房公积金），单位缴的不填。",
        "专项附加扣除：子女教育、赡养老人、房贷房租、继续教育、大病医疗，按月填。",
        "金额可以写 12000、12,000、¥12,000、1.2万；表头写「（万元）」会整列 ×10000。",
        "",
        "这份示例 4 个人各有特点：",
    ] + [f"· {n}：{note}" for n, *_rest, note in SAMPLE_PEOPLE]
    for k, t in enumerate(lines, 1):
        ws2.cell(k, 1, t)
    ws2.column_dimensions["A"].width = 82
    wb.save(str(out))

    print(f"已存：{out}")
    print("4 个人 × 12 个月，一共 48 行。几个人各有代表性：")
    for name, *_rest, note in SAMPLE_PEOPLE:
        print(f"  · {name}：{note}")
    print("\n接着跑：tc.py check " + out.name + "　→　tc.py compute " + out.name)
    return 0


def load_people(f):
    rows = read_income(f)
    if not rows:
        raise hk.UserError(
            f"{f.name} 里没有一个人：表里只有表头或全是空行。至少填一个人、一个月，"
            f"列名写「姓名」「月份」「月工资」；没有现成的表就先跑 sample 生成 收入记录.xlsx")
    return group_rows(rows)


def check_file(path):
    try:
        f = hk.need_file(path, ".xlsx")
        people = load_people(f)
    except hk.UserError as ex:
        print(f"✘ {ex}")
        return 2
    print(f"检查 {f.name}：{len(people)} 人，"
          f"{sum(len(p['rows']) for p in people)} 行\n")
    bad = 0
    warns_all = 0
    for p in people:
        errs, warns = validate_person(p)
        print(f"  {p['name']}：月工资 {fmt(sum(r['salary'] for r in p['rows']))}，"
              f"社保 {fmt(sum(r['social'] for r in p['rows']))}，"
              f"专项附加 {fmt(sum(r['special'] for r in p['rows']))}，"
              f"年终奖 {fmt(sum(r['bonus'] for r in p['rows']))}，"
              f"劳务 {fmt(sum(r['labor'] for r in p['rows']))}，"
              f"稿酬 {fmt(sum(r['royalty'] for r in p['rows']))}")
        for e in errs:
            print(f"    ✘ {e}")
        for w in warns:
            print(f"    ⚠ {w}")
        bad += len(errs)
        warns_all += len(warns)
        if not errs and not warns:
            print("    ✔ 没发现问题")
    print()
    if bad:
        print(f"结论：{bad} 处要改，改完再 compute。")
        return 2
    print(f"结论：{len(people)} 人全部能算" + (f"；{warns_all} 条提醒看一眼就行。" if warns_all else "。"))
    return 0


def selftest():
    cases_annual = [(0, 0), (36000, 1080), (36001, 1080.10), (144000, 11880), (300000, 43080),
                    (420000, 73080), (660000, 145080), (960000, 250080), (1200000, 358080)]
    cases_bonus = [(36000, 1080), (36001, 3390.10), (144000, 14190), (144001, 27390.20),
                   (300000, 58590), (420000, 102340), (960000, 328840)]
    cases_labor = [(800, 0), (4000, 640), (20000, 3200), (30000, 5200), (60000, 12400),
                   (80000, 18600)]
    cases_royalty = [(800, 0), (3000, 308), (10000, 1120)]
    bad = 0
    for t, want in cases_annual:
        got = tax_of(t)
        if abs(got - want) > 0.01:
            print(f"  ✘ 综合所得应纳税所得额 {fmt(t)}：算得 {fmt(got, 2)}，应为 {fmt(want, 2)}")
            bad += 1
    for b, want in cases_bonus:
        got = bonus_tax(b)
        if abs(got - want) > 0.01:
            print(f"  ✘ 年终奖 {fmt(b)}：算得 {fmt(got, 2)}，应为 {fmt(want, 2)}")
            bad += 1
    for a, want in cases_labor:
        got = labor_tax(a)
        if abs(got - want) > 0.01:
            print(f"  ✘ 劳务报酬 {fmt(a)}：预扣 {fmt(got, 2)}，应为 {fmt(want, 2)}")
            bad += 1
    for a, want in cases_royalty:
        got = royalty_tax(a)
        if abs(got - want) > 0.01:
            print(f"  ✘ 稿酬 {fmt(a)}：预扣 {fmt(got, 2)}，应为 {fmt(want, 2)}")
            bad += 1
    v = vat_calc(113000, 13, True, CITY["市区"], False)
    if abs(v["ex"] - 100000) > 0.01 or abs(v["vat"] - 13000) > 0.01:
        print(f"  ✘ 增值税 113,000 含税 13%：不含税 {fmt(v['ex'], 2)}、税额 {fmt(v['vat'], 2)}")
        bad += 1
    v = vat_calc(101000, 1, True, CITY["市区"], False)
    if abs(v["ex"] - 100000) > 0.01 or abs(v["vat"] - 1000) > 0.01 or abs(v["sur"] - 120) > 0.01:
        print(f"  ✘ 增值税 101,000 含税 1% 附加：{fmt(v['ex'], 2)} / {fmt(v['vat'], 2)} / {fmt(v['sur'], 2)}")
        bad += 1
    # 累计预扣：月薪 20,000、社保 2,000、专项 1,000，第 4 个月跨档
    rows = [{"month": m, "row": m, "salary": 20000.0, "social": 2000.0, "special": 1000.0,
             "bonus": 0.0, "labor": 0.0, "royalty": 0.0} for m in range(1, 13)]
    p = calc_person({"name": "自检", "rows": rows, "dups": []})
    want = [360, 360, 360, 1200]
    got = [round(m["tax"], 2) for m in p["monthly"][:4]]
    if any(abs(g - w) > 0.01 for g, w in zip(got, want)):
        print(f"  ✘ 累计预扣前 4 个月：算得 {got}，应为 {want}")
        bad += 1
    if abs(p["withheld"] - p["annual_tax"]) > 0.01:
        print(f"  ✘ 全年预扣合计 {fmt(p['withheld'], 2)} 与年度税额 {fmt(p['annual_tax'], 2)} 不等")
        bad += 1
    if bad:
        print(f"结论：{bad} 个算例不对，先别用。")
        return 2
    total = len(cases_annual) + len(cases_bonus) + len(cases_labor) + len(cases_royalty) + 4
    print(f"  ✔ 综合所得 {len(cases_annual)} 个、年终奖 {len(cases_bonus)} 个、"
          f"劳务 {len(cases_labor)} 个、稿酬 {len(cases_royalty)} 个、增值税 2 个、累计预扣 2 个，全部对得上")
    print(f"  （共 {total} 个算例）")
    print("结论：引擎正常，可以 compute。")
    print(f"（{DISCLAIM}）")
    return 0


def check_vat(a):
    vat_type = a.vat_type or "小规模"
    try:
        validate_vat(vat_type, a.vat_rate)
    except hk.UserError as ex:
        print(f"✘ {ex}")
        return 2
    rate = vat_default_rate(vat_type, a.vat_rate)
    label = "小规模纳税人" if vat_type == "小规模" else vat_type
    print(f"  ✔ {label}，征收率/税率 {rate:g}%：档位没有问题。")
    print(f"（{DISCLAIM}）")
    return 0


def cmd_check(a):
    if a.file:
        return check_file(a.file)
    if a.vat_rate is not None or a.vat_type is not None:
        return check_vat(a)
    return selftest()


def cmd_compute(a):
    if a.file:
        f = hk.need_file(a.file, ".xlsx")
    else:
        guess = Path.cwd() / "收入记录.xlsx"
        if not guess.is_file():
            raise hk.UserError("没给收入表：写成 tc.py compute 收入记录.xlsx（当前目录没有 收入记录.xlsx，"
                               "先跑 tc.py sample 生成一份）")
        f = guess
        print(f"没指定文件，用当前目录的 {f.name}\n")

    vat_type = a.vat_type
    try:
        validate_vat(vat_type, a.vat_rate)
    except hk.UserError as ex:
        raise hk.UserError(str(ex))
    if a.amount < 0:
        raise hk.UserError(f"金额 {a.amount:,.2f} 是负数：填正数（退款、红冲另做一张负数发票时，"
                           f"把方向反过来算，别在这里填负号）")
    rate = vat_default_rate(vat_type, a.vat_rate)

    people = load_people(f)
    errs_all, warns_all = [], []
    for p in people:
        e, w = validate_person(p)
        errs_all += e
        warns_all += w
    if errs_all:
        raise hk.UserError("这张表有 {} 处不能算，先改：\n{}".format(
            len(errs_all), "\n".join("  · " + x for x in errs_all)))

    people = [calc_person(p) for p in people]
    vat = vat_calc(a.amount, rate, a.amount_type == "含税", CITY[a.city], a.halve)
    vat.update({"type": "小规模纳税人" if vat_type == "小规模" else "一般纳税人",
                "city": a.city})

    print(f"读到 {len(people)} 人（{f.name}），月份 "
          f"{'、'.join(map(str, sorted({m['month'] for p in people for m in p['monthly']})))}\n")

    widths = [8, 11, 10, 9, 9, 11, 10, 10, 10, 9, 8]
    head_row(["姓名", "年工资", "年终奖", "劳务", "稿酬", "年度税额", "已预扣", "应补(退)",
              "年终奖更省", "省税", "税负率"], widths)
    for p in people:
        short = {"单独计税": "单独", "并入综合所得": "并入", "两种一样": "一样"}[p["better"]]
        row_out([p["name"], fmt(p["salary"]), fmt(p["bonus"]), fmt(p["labor"]), fmt(p["royalty"]),
                 fmt(p["annual_tax"]), fmt(p["prepaid"]), settle_text(p["settle"]),
                 short if p["bonus"] > 0 else "—", fmt(p["saving"]) if p["bonus"] > 0 else "—",
                 pct(p["eff"])],
                widths, [0, 1, 1, 1, 1, 1, 1, 1, 0, 1, 1])
    tot_tax = sum(p["total_tax"] for p in people)
    tot_gross = sum(p["gross"] for p in people)
    print(f"\n合计：全年个税（含年终奖）{fmt(tot_tax)} 元，税前收入 {fmt(tot_gross)} 元，"
          f"综合税负 {pct(tot_tax / tot_gross) if tot_gross else '0.00%'}。")

    print("\n【年终奖怎么选】")
    for p in people:
        if p["bonus"] <= 0:
            continue
        if p["better"] == "两种一样":
            print(f"  · {p['name']}：年终奖 {fmt(p['bonus'])}，两种算法税额一样（{fmt(p['sep'])} 元），选单独计税省事。")
        else:
            print(f"  · {p['name']}：年终奖 {fmt(p['bonus'])}，选「{p['better']}」少缴 {fmt(p['saving'])} 元。")
        if p["blind"]:
            b, up = p["blind"]
            print(f"    ⚠ {fmt(p['bonus'])} 落在 {fmt(b)} 元盲区（{fmt(b)}–{fmt(up)}），"
                  f"发 {fmt(b)} 或 {fmt(up)} 以上到手更多。")
    if not any(p["bonus"] > 0 for p in people):
        print("  表里没有年终奖，跳过。")

    print("\n【临界点】奖金刚过这些数，整笔跳到下一档：")
    widths2 = [10, 13, 14, 11, 13, 14, 6]
    head_row(["临界点", "临界点税额", "多发 1 元", "多缴", "多发到追平", "盲区宽度", "风险"], widths2)
    for r in critical_rows():
        row_out([fmt(r["bonus"]), fmt(r["tax"], 2), fmt(r["tax_next"], 2), "+" + fmt(r["more"], 2),
                 fmt(r["upper"], 2) if r["upper"] else "—", fmt(r["gap"], 2) if r["gap"] else "—",
                 "跳档" if r["more"] > 1000 else ""], widths2, [0, 1, 1, 1, 1, 1, 0])

    print("\n【增值税与附加】")
    print(f"  {vat['type']}，征收率/税率 {vat['rate_pct']:g}%，"
          f"{'含税' if vat['included'] else '不含税'}金额 {fmt(vat['amount'], 2)} 元")
    print(f"  不含税销售额 = {fmt(vat['ex'], 2)} 元")
    print(f"  增值税 = {fmt(vat['vat'], 2)} 元")
    print(f"  城建税（{vat['city']} {vat['city_rate'] * 100:g}%）{fmt(vat['urban'], 2)}　"
          f"教育费附加 3% {fmt(vat['edu'], 2)}　地方教育附加 2% {fmt(vat['local'], 2)}")
    print(f"  附加合计 {fmt(vat['sur'], 2)} 元，税费合计 {fmt(vat['total'], 2)} 元，"
          f"综合税负 {pct(vat['burden'])}")
    print("  提示：" + vat_note(vat))

    if warns_all:
        print("\n【提醒】")
        for w in warns_all:
            print("  ⚠ " + w)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_x = hk.new_path(out_dir / "税费测算.xlsx")
    out_d = hk.new_path(out_dir / "计税口径说明.docx")
    write_xlsx(out_x, people, vat, f.name)
    docx_report(out_d, people, vat, f.name)
    print(f"\n已存：{out_x}")
    print(f"已存：{out_d}")
    print(f"（{DISCLAIM}）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读收入表、能写税费测算 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写计税口径说明 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("税率表：综合所得 7 档 3%–45%、年终奖按月 7 档、劳务预扣 3 档、增值税 1/3/6/9/13")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="tc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def add_vat(c, default_type="小规模"):
        c.add_argument("--vat-type", choices=["小规模", "一般纳税人"], default=default_type,
                       help="纳税人类型（默认小规模）")
        c.add_argument("--vat-rate", type=float, help="征收率/税率：小规模 1 或 3，一般纳税人 6/9/13")
        c.add_argument("--amount", type=float, default=100000.0,
                       help="增值税金额（默认 100000）")
        c.add_argument("--amount-type", choices=["含税", "不含税"], default="含税",
                       help="--amount 是含税还是不含税（默认含税）")
        c.add_argument("--city", choices=list(CITY), default="市区",
                       help="城建税档位：市区 7%%、县城/镇 5%%、其他 1%%（默认市区）")
        c.add_argument("--halve", action="store_true", help="附加税费减半（六税两费优惠，按当地口径）")

    c = s.add_parser("compute", help="按收入表算个税、年终奖、劳务稿酬、增值税附加，出 Excel 和 Word")
    c.add_argument("file", nargs="?", help="收入表（.xlsx，一行一人一月）；不给就用当前目录的 收入记录.xlsx")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")
    add_vat(c)

    c = s.add_parser("check", help="校验收入表或参数；不带参数时自检算税引擎")
    c.add_argument("file", nargs="?", help="收入表（.xlsx）")
    add_vat(c, default_type=None)

    c = s.add_parser("sample", help="造一份 4 人 12 个月的示例收入表")
    c.add_argument("--out", help="存到哪个文件（默认当前目录 收入记录.xlsx）")

    return hk.run(p, {"compute": cmd_compute, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
