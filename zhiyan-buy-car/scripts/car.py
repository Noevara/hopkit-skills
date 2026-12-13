"""买车·购车对比：算落地价（购置税、保险、车船税、上牌）、车贷月供和真实年化利率、每年养车费用，
几台车放一张表比 5 年总花费；核对 4S 店报价单里的收费项。本机运行，免费。"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import re
import sys
from pathlib import Path

import hk_route as hk

TYPES = {"油": "燃油", "燃油": "燃油", "汽油": "燃油", "柴油": "燃油", "油车": "燃油",
         "混动": "油电混动", "油电混动": "油电混动", "hev": "油电混动", "双擎": "油电混动",
         "电": "纯电", "纯电": "纯电", "电车": "纯电", "ev": "纯电",
         "插混": "插混", "phev": "插混", "dm-i": "插混", "插电混动": "插混", "增程": "增程", "erev": "增程"}
# 车船税（乘用车，元/年）：各省在国家幅度内自定，这里取常见值
VTAX = [(1.0, 300), (1.6, 420), (2.0, 480), (2.5, 900), (3.0, 1920), (4.0, 3480), (99, 5280)]
DEALER = {
    "金融服务费": "贷款的费用应写在贷款合同里；4S 店另收「金融服务费」被监管部门多次点名不合规，可以拒交，硬收的打 12315 投诉",
    "贷款服务费": "同金融服务费，可以拒交",
    "按揭服务费": "同金融服务费，可以拒交",
    "出库费": "车本来就该出库交给你，不该另收",
    "pdi": "PDI 检测是交车前厂家要求的检查，费用厂家已经出了，不该另收",
    "交车费": "不该另收",
    "上牌服务费": "代办上牌可以收点跑腿费，官方工本费只要一两百；超过 1000 元偏高，可以自己去车管所办",
    "上牌费": "官方工本费（号牌、行驶证）一两百元，代办一般几百；超过 1000 元偏高",
    "精品": "装潢精品自愿买，店里不能因为你不买精品就不卖车；可以要求不装，或者折进车价谈",
    "装潢": "同精品，自愿",
    "延保": "自愿买，先看原厂质保几年几万公里",
    "续保押金": "押金换「必须在店里续保」，可以不交；交了要写清楚什么时候退",
    "保险押金": "同续保押金，可以不交",
    "临牌费": "临时号牌工本费只要几元到几十元",
    "手续费": "贷款手续费要算进真实年化利率里比（loan 命令加 --fee）",
}


def car_type(s):
    t = TYPES.get(str(s or "").strip().lower())
    if not t:
        raise hk.UserError(f"类型「{s}」看不懂：写 油 / 混动 / 纯电 / 插混 / 增程")
    return t


def money(s, name="金额", wan_ok=False):
    if s in (None, ""):
        return 0.0
    if isinstance(s, (int, float)):
        v = float(s)
        return v * 10000 if wan_ok and 0 < abs(v) < 1000 else v
    t = str(s).strip().replace(",", "").replace("，", "").replace("¥", "").replace("￥", "")
    m = re.fullmatch(r"(-?\d+(?:\.\d+)?)\s*(万元|万|w|W|元|块)?", t)
    if not m:
        raise hk.UserError(f"{name}「{s}」看不懂：写 15.98（万）或 159800（元）")
    v = float(m[1])
    if m[2] in ("万元", "万", "w", "W") or (wan_ok and not m[2] and 0 < abs(v) < 1000):
        v *= 10000
    return v


def pad(s, w):
    n = sum(2 if ord(ch) > 0x2E7F else 1 for ch in s)
    return s + " " * max(0, w - n)


def fmt(v):
    return f"{v:,.0f}"


def wan(v):
    return f"{v / 10000:.2f} 万"


def purchase_tax(price, typ, year=None):
    year = year or dt.date.today().year
    full = price / 1.13 * 0.10
    if typ in ("纯电", "插混", "增程"):
        if year <= 2025:
            cut = min(full, 30000)
            how = "新能源车 2025 年底前免征，每辆最多免 3 万"
        elif year <= 2027:
            cut = min(full / 2, 15000)
            how = "新能源车 2026～2027 年减半征收，每辆最多减 1.5 万"
        else:
            cut = 0
            how = "新能源车减免政策到 2027 年底，之后按全额算，以当时政策为准"
        return full - cut, f"成交价 ÷ 1.13 × 10%，{how}；车型要在工信部《减免车辆购置税的新能源汽车车型目录》里"
    return full, "成交价 ÷ 1.13 × 10%"


def vessel_tax(typ, disp):
    if typ in ("纯电", "插混", "增程"):
        return 0, "新能源车免征"
    if not disp:
        return 420, "没写排量，按 1.0～1.6 升估"
    v = next(t for lim, t in VTAX if disp <= lim)
    if typ == "油电混动":
        return v / 2, f"{disp} 升，节能车目录里的混动减半（各省不同）"
    return v, f"{disp} 升（各省不同）"


def insurance(price, typ, seats=5):
    ci = 950 if seats < 6 else 1100
    biz = 1000 + 400 + price * 0.011 + 100
    if typ in ("纯电", "插混", "增程"):
        biz *= 1.25
    return ci, round(biz, -1)


def landed(price, typ, disp=None, seats=5, insure=None, plate=500, year=None):
    tax, tax_how = purchase_tax(price, typ, year)
    ci, biz = insurance(price, typ, seats)
    if insure:
        biz = max(insure - ci, 0)
    vt, vt_how = vessel_tax(typ, disp)
    rows = [("裸车价（成交价）", price, ""), ("购置税", tax, tax_how), (f"交强险（{'6 座以下' if seats < 6 else '6 座以上'}家用）", ci, "固定价，第一年不打折"),
            ("商业险" + ("" if insure else "（估）"), biz, "" if insure else "三者险 200 万 + 车损险 + 座位险，各家报价差得多，以保险公司报价为准"),
            ("车船税", vt, vt_how + "；上牌当年按剩余月份交"), ("上牌费（估）", plate, "自己去车管所只要一两百元")]
    return rows, sum(r[1] for r in rows)


def pay_equal(p, rate, n):
    r = rate / 100 / 12
    if r == 0:
        return [p / n] * n
    m = p * r * (1 + r) ** n / ((1 + r) ** n - 1)
    return [m] * n


def pay_principal(p, rate, n):
    r = rate / 100 / 12
    return [p / n + (p - p / n * k) * r for k in range(n)]


def apr(net, pays):
    lo, hi = 0.0, 1.0
    if sum(pays) <= net:
        return 0.0
    for _ in range(200):
        mid = (lo + hi) / 2
        pv = sum(x / (1 + mid) ** (k + 1) for k, x in enumerate(pays))
        lo, hi = (mid, hi) if pv > net else (lo, mid)
    return lo * 12 * 100


def yearly(typ, km, l100, kwh100, oil, elec, ev_share, insure_first, vt, parking, other):
    if typ in ("燃油", "油电混动"):
        if not l100:
            raise hk.UserError("油车、混动要写百公里油耗（--l100，看车型的综合油耗再加 10%～20% 比较接近实际）")
        energy = km / 100 * l100 * oil
        how = f"{km:,.0f} 公里 × {l100} 升/百公里 × {oil} 元"
    elif typ == "纯电":
        if not kwh100:
            raise hk.UserError("纯电要写百公里电耗（--kwh100，一般 13～20 度，冬天高 20%～40%）")
        energy = km / 100 * kwh100 * elec
        how = f"{km:,.0f} 公里 × {kwh100} 度/百公里 × {elec} 元"
    else:
        if not (l100 and kwh100):
            raise hk.UserError("插混、增程要写亏电油耗（--l100）和电耗（--kwh100），用电比例 --ev-share（家里能充电一般 0.6～0.8）")
        energy = km / 100 * (ev_share * kwh100 * elec + (1 - ev_share) * l100 * oil)
        how = f"{km:,.0f} 公里，{ev_share:.0%} 用电 {kwh100} 度 × {elec} 元、其余用油 {l100} 升 × {oil} 元"
    per10k = {"燃油": 800, "油电混动": 700, "插混": 600, "增程": 600, "纯电": 300}[typ]
    maint = max(per10k * km / 10000, per10k * 0.6)
    ins = insure_first * 0.85
    rows = [("油费 / 电费", energy, how), ("保养（估）", maint, "按每万公里 " + fmt(per10k) + " 元估，换轮胎、刹车片另算"),
            ("保险（第二年起，估）", ins, "没出险第二年一般有折扣，按首年 85% 估"), ("车船税", vt, ""),
            ("停车", parking * 12, f"每月 {fmt(parking)} 元" if parking else "没写，按 0 算"),
            ("其他", other, "洗车、过路费、违章等，自己填" if not other else "")]
    return rows, sum(r[1] for r in rows)


def cmd_price(a):
    typ = car_type(a.type)
    price = money(a.price, "价格", True) - money(a.discount, "优惠", True)
    if price <= 0:
        raise hk.UserError("价格减去优惠后不能小于等于 0")
    rows, total = landed(price, typ, a.disp, a.seats, money(a.insure, "保险") if a.insure else None, a.plate)
    print(f"{typ}　成交价 {wan(price)}" + (f"（指导价 {wan(money(a.price, wan_ok=True))} 优惠 {wan(money(a.discount, wan_ok=True))}）" if a.discount else ""))
    print()
    for name, v, how in rows:
        print(f"  {pad(name, 24)}{fmt(v):>9}" + (f"　{how}" if how else ""))
    extra = 0
    flags = []
    for it in a.item or []:
        if "=" not in it:
            raise hk.UserError(f"--item 写成 名称=金额：{it}")
        k, v = it.split("=", 1)
        v = money(v, k)
        extra += v
        note = next((d for key, d in DEALER.items() if key in k.lower()), "")
        print(f"  {pad(k, 24)}{fmt(v):>9}" + (f"　⚠ {note}" if note else ""))
        if note:
            flags.append(k)
    print(f"\n  落地价 ≈ {fmt(total + extra)} 元（{wan(total + extra)}）")
    if extra:
        print(f"  不算报价单上那些另收的：{fmt(total)} 元")
    if flags:
        print(f"\n  报价单里可以谈或可以拒的：{'、'.join(flags)}")
    print("\n保险、上牌是估的；购置税按成交价（发票价）算，发票价要和合同价一致。去店里让销售出一张逐项列明的报价单再对。")
    return 0


def cmd_loan(a):
    price = money(a.price, "价格", True) if a.price else 0
    if a.amount:
        p = money(a.amount, "贷款金额", True)
    elif price:
        d = a.down if a.down is not None else 0.3
        p = price * (1 - d) if d < 1 else price - money(d, "首付", True)
    else:
        raise hk.UserError("写 --amount 贷多少，或者 --price 车价 加 --down 首付比例（0.3）或首付金额")
    if p <= 0:
        raise hk.UserError("贷款金额要大于 0")
    n = int(a.years * 12)
    if n < 1 or n > 96:
        raise hk.UserError("--years 1～8 年")
    fee = money(a.fee, "手续费") if a.fee else 0
    print(f"贷款 {fmt(p)} 元，{a.years:g} 年 {n} 期，年利率 {a.rate:g}%" + (f"，另收手续费 / 服务费 {fmt(fee)} 元" if fee else ""))
    res = {}
    for name, f in (("等额本息", pay_equal), ("等额本金", pay_principal)):
        pays = f(p, a.rate, n)
        res[name] = pays
        it = sum(pays) - p
        line = f"  {name}：" + (f"每月 {fmt(pays[0])} 元" if name == "等额本息" else f"第一个月 {fmt(pays[0])}，逐月减少，最后一个月 {fmt(pays[-1])} 元")
        print(line + f"；利息共 {fmt(it)} 元" + (f"，加手续费共多花 {fmt(it + fee)} 元" if fee else ""))
    real = apr(p - fee, res["等额本息"])
    print(f"\n真实年化利率（等额本息，算上手续费）≈ {real:.2f}%")
    if fee or a.rate == 0:
        print("  「0 息」「低息」但另收手续费的，要看这个真实年化利率：它比你的钱放着能拿到的收益（存款、理财）高，就少贷或全款更划算。")
    if a.rate > 0 and real > a.rate * 1.5:
        print("  ⚠ 真实年化比报的利率高很多：等额本息每月都在还本金，实际占用的钱越来越少，按「利息 ÷ 本金 ÷ 年数」报出来的「月息」「年费率」会显得很低。")
    if a.bonus:
        b = money(a.bonus, "贷款优惠")
        cost = sum(res["等额本息"]) - p + fee
        print(f"\n店里说贷款才给优惠 {fmt(b)} 元：贷款多花 {fmt(cost)} 元，"
              + ("贷款划算（可以问能不能提前还款、提前还违约金多少）" if b > cost else "不如全款"))
    if a.out:
        from openpyxl import Workbook
        f = hk.new_path(Path(a.out).expanduser() / f"还款计划_{p:.0f}元_{n}期.xlsx")
        wb = Workbook()
        ws = wb.active
        ws.title = "还款计划"
        ws.append(["期数", "等额本息月供", "等额本金月供"])
        for k in range(n):
            ws.append([k + 1, round(res["等额本息"][k], 2), round(res["等额本金"][k], 2)])
        ws.append(["合计", round(sum(res["等额本息"]), 2), round(sum(res["等额本金"]), 2)])
        wb.save(f)
        print(f"\n还款计划：{f}")
    return 0


def cmd_cost(a):
    typ = car_type(a.type)
    price = money(a.price, "价格", True) if a.price else 0
    vt, _ = vessel_tax(typ, a.disp)
    ins = money(a.insure, "保险") if a.insure else (sum(insurance(price, typ)) if price else 0)
    if not ins:
        print("⚠ 没写车价也没写保险（--insure），保险按 0 算")
    rows, tot = yearly(typ, a.km, a.l100, a.kwh100, a.oil, a.elec, a.ev_share, ins, vt, a.parking, money(a.other) if a.other else 0)
    print(f"{typ}　每年开 {a.km:,.0f} 公里，每年养车大约：\n")
    for name, v, how in rows:
        print(f"  {pad(name, 20)}{fmt(v):>8}" + (f"　{how}" if how else ""))
    print(f"\n  合计 ≈ {fmt(tot)} 元 / 年，每月 {fmt(tot / 12)} 元，每公里 {tot / a.km:.2f} 元")
    print("油价、电价、保险都按你填的或估的算；纯电冬天电耗会高 20%～40%，没有家充、全靠公共快充的电费按 1.2～1.8 元一度算。")
    return 0


COLS = ["车型", "价格（万）", "优惠（万）", "类型", "排量", "座位", "百公里油耗", "百公里电耗", "首年保险（元）", "残值率", "备注"]


def cmd_template(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    f = hk.new_path(out / "购车对比.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "候选车"
    ws.append(COLS)
    for r in [["车型A（油车）", 13.98, 1.5, "油", 1.5, 5, 6.8, "", "", 0.5, "把店里报价填进来"],
              ["车型B（混动）", 16.58, 1.0, "混动", 2.0, 5, 4.8, "", "", 0.55, ""],
              ["车型C（插混）", 14.98, 1.2, "插混", 1.5, 5, 5.2, 16, "", 0.45, "亏电油耗填百公里油耗"],
              ["车型D（纯电）", 18.98, 2.0, "纯电", "", 5, "", 14.5, "", 0.4, ""]]:
        ws.append(r)
    for c in ws[1]:
        c.font = Font(bold=True)
    for c, w in zip("ABCDEFGHIJK", (18, 10, 10, 8, 7, 6, 11, 11, 13, 8, 24)):
        ws.column_dimensions[c].width = w
    ws2 = wb.create_sheet("怎么填")
    for t in ["一行一台车；价格写指导价（万），优惠写店里给的现金优惠（万）",
              "类型：油 / 混动 / 纯电 / 插混 / 增程；排量写升数（油车、混动要写，算车船税）",
              "百公里油耗：油车、混动填综合油耗再加 10%～20%；插混、增程填亏电油耗。百公里电耗：纯电、插混、增程填（度）",
              "首年保险：有保险公司报价就填，不填按估算",
              "残值率：开到第 N 年卖掉大概能卖成交价的几成，不确定就空着（不算残值）",
              "填好后：compare 购车对比.xlsx --km 每年公里 --years 几年"]:
        ws2.append([t])
    ws2.column_dimensions["A"].width = 100
    wb.save(f)
    print(f"已生成：{f}（车型 A～D 是示例数字，换成你看的车和店里报价）")
    return 0


def read_cars(f):
    if f.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        rows = [list(r) for r in load_workbook(f, read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True)]
    else:
        rows = list(csv.reader(hk.read_text(f).splitlines()))
    rows = [r for r in rows if any(x not in (None, "") for x in r)]
    if len(rows) < 2:
        raise hk.UserError("表里没有车，用 template 命令生成模板照着填")
    head = [str(h or "").strip() for h in rows[0]]

    def col(*keys):
        return next((i for i, h in enumerate(head) if any(k in h for k in keys)), None)
    idx = {"name": col("车型", "车"), "price": col("价格", "指导价"), "disc": col("优惠"), "type": col("类型"), "disp": col("排量"),
           "seats": col("座"), "l100": col("油耗"), "kwh": col("电耗"), "ins": col("保险"), "res": col("残值")}
    if idx["name"] is None or idx["price"] is None or idx["type"] is None:
        raise hk.UserError("表头至少要有「车型」「价格（万）」「类型」三列")

    def g(r, k):
        i = idx[k]
        return r[i] if i is not None and i < len(r) and r[i] not in (None, "") else None

    def num(x, name):
        if x is None:
            return None
        try:
            return float(str(x).replace("升", "").replace("L", "").replace("%", "").strip())
        except ValueError:
            raise hk.UserError(f"「{name}」这一格写的「{x}」不是数字")
    cars = []
    for r in rows[1:]:
        if g(r, "name") is None:
            continue
        nm = str(g(r, "name")).strip()
        res = num(g(r, "res"), nm + " 残值率")
        cars.append({"name": nm, "price": money(g(r, "price"), nm + " 价格", True), "disc": money(g(r, "disc"), nm + " 优惠", True),
                     "type": car_type(g(r, "type")), "disp": num(g(r, "disp"), nm + " 排量"), "seats": int(num(g(r, "seats"), nm) or 5),
                     "l100": num(g(r, "l100"), nm + " 油耗"), "kwh": num(g(r, "kwh"), nm + " 电耗"),
                     "ins": money(g(r, "ins"), nm + " 保险") if g(r, "ins") else None,
                     "res": (res / 100 if res and res > 1 else res)})
    return cars


def cmd_compare(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".txt")
    cars = read_cars(f)
    out = []
    for c in cars:
        price = c["price"] - c["disc"]
        rows, land = landed(price, c["type"], c["disp"], c["seats"], c["ins"])
        ins_first = rows[2][1] + rows[3][1]
        vt = rows[4][1]
        try:
            yr, ytot = yearly(c["type"], a.km, c["l100"], c["kwh"], a.oil, a.elec, a.ev_share, ins_first, vt, a.parking, 0)
        except hk.UserError:
            need = {"燃油": "百公里油耗", "油电混动": "百公里油耗", "纯电": "百公里电耗"}.get(c["type"], "百公里油耗和百公里电耗")
            raise hk.UserError(f"「{c['name']}」是{c['type']}，表里要填{need}") from None
        interest = 0.0
        if a.loan:
            p = price * (1 - a.down)
            interest = sum(pay_equal(p, a.rate, int(a.loan_years * 12))) - p
        resale = price * c["res"] if c["res"] else 0
        total = land + interest + ytot * a.years - ins_first * 0.85 - vt - resale
        out.append({**c, "成交价": price, "购置税": rows[1][1], "落地价": land, "利息": interest, "每年养车": ytot, "能源": yr[0][1],
                    "残值": resale, "总花费": total, "每公里": total / (a.km * a.years)})
    out.sort(key=lambda x: x["总花费"])
    best = out[0]["总花费"]
    print(f"{len(out)} 台车，每年 {a.km:,.0f} 公里、开 {a.years} 年" + (f"、贷款首付 {a.down:.0%} {a.loan_years:g} 年 {a.rate:g}%" if a.loan else "、全款")
          + f"；油价 {a.oil} 元/升，电价 {a.elec} 元/度\n")
    print(pad("车型", 20) + "   落地价  每年养车  其中油电" + ("     利息" if a.loan else "") + "     残值     总花费  每公里")
    for x in out:
        nm = x["name"][:10]
        print(f"{pad(nm, 20)}{fmt(x['落地价']):>9} {fmt(x['每年养车']):>9} {fmt(x['能源']):>9}"
              + (f" {fmt(x['利息']):>7}" if a.loan else "") + f" {fmt(x['残值']):>8} {fmt(x['总花费']):>10}  {x['每公里']:>6.2f}"
              + ("" if x["总花费"] == best else f"　多 {fmt(x['总花费'] - best)}"))
    print(f"\n总花费 = 落地价{' + 贷款利息' if a.loan else ''} + 第 2～{a.years} 年的保险、车船税 + {a.years} 年油电、保养、停车 − 残值（第一年保险和车船税已经在落地价里）")
    print(f"残值率按表里填的算，要填开 {a.years} 年后卖掉的残值率；没填的按 0，几台车要么都填、要么都不填才好比。")
    if any(x["type"] in ("纯电", "插混", "增程") for x in out):
        print("新能源车：家里或单位能不能装充电桩差别很大，没有的电价改成 1.2～1.8 再算一次（--elec）。")
    if not a.out:
        a.out = str(f.parent)
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    g = hk.new_path(Path(a.out).expanduser() / f"{f.stem}_结果.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "对比"
    keys = ["name", "type", "成交价", "购置税", "落地价", "每年养车", "能源", "利息", "残值", "总花费", "每公里"]
    ws.append(["车型", "类型", "成交价", "购置税", "落地价", "每年养车", "其中油电费", "贷款利息", "残值", f"{a.years} 年总花费", "每公里"])
    for x in out:
        ws.append([round(x[k], 2) if isinstance(x[k], float) else x[k] for k in keys])
    for c in ws[1]:
        c.font, c.fill = Font(bold=True), PatternFill("solid", fgColor="DCEBDD")
    for c, w in zip("ABCDEFGHIJK", (20, 8, 11, 10, 11, 10, 11, 10, 10, 13, 8)):
        ws.column_dimensions[c].width = w
    for row in ws.iter_rows(min_row=2):
        for cell in row[2:10]:
            cell.number_format = "#,##0"
    ws2 = wb.create_sheet("条件")
    for t in [f"每年 {a.km:,.0f} 公里，开 {a.years} 年", f"油价 {a.oil} 元/升，电价 {a.elec} 元/度，插混增程用电比例 {a.ev_share:.0%}",
              f"停车每月 {fmt(a.parking)} 元", ("贷款：首付 %.0f%%，%g 年，年利率 %g%%" % (a.down * 100, a.loan_years, a.rate)) if a.loan else "全款",
              "保险、保养、上牌是估算；购置税按 2026～2027 年政策（新能源减半，每辆最多减 1.5 万）"]:
        ws2.append([t])
    ws2.column_dimensions["A"].width = 80
    wb.save(g)
    print(f"\n结果表：{g}")
    return 0


def doctor():
    import openpyxl  # noqa: F401
    print(f"Python {sys.version.split()[0]}；Excel 组件：有")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="car.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("price", help="算落地价、核对报价单")
    c.add_argument("--price", required=True, help="指导价或成交价：15.98（万）或 159800（元）")
    c.add_argument("--discount", help="优惠（万或元）")
    c.add_argument("--type", required=True, help="油 / 混动 / 纯电 / 插混 / 增程")
    c.add_argument("--disp", type=float, help="排量（升）")
    c.add_argument("--seats", type=int, default=5)
    c.add_argument("--insure", help="首年保险总价（交强 + 商业），有报价就填")
    c.add_argument("--plate", type=float, default=500, help="上牌费，默认 500")
    c.add_argument("--item", action="append", help="报价单上另收的：金融服务费=3000，可写多次")
    c = s.add_parser("loan", help="车贷月供、真实年化利率")
    c.add_argument("--price")
    c.add_argument("--down", type=float, help="首付比例 0.3 或首付金额")
    c.add_argument("--amount", help="贷款金额")
    c.add_argument("--years", type=float, default=3)
    c.add_argument("--rate", type=float, default=0, help="年利率 %%（0 息写 0）")
    c.add_argument("--fee", help="手续费 / 金融服务费（元）")
    c.add_argument("--bonus", help="贷款才给的优惠（元）")
    c.add_argument("--out", help="输出还款计划 Excel 的文件夹")
    c = s.add_parser("cost", help="每年养车费用")
    c.add_argument("--type", required=True)
    c.add_argument("--price", help="成交价，用来估保险")
    c.add_argument("--disp", type=float)
    c.add_argument("--km", type=float, default=15000, help="每年开多少公里")
    c.add_argument("--l100", type=float, help="百公里油耗（升）")
    c.add_argument("--kwh100", type=float, help="百公里电耗（度）")
    c.add_argument("--oil", type=float, default=7.5, help="油价 元/升")
    c.add_argument("--elec", type=float, default=0.6, help="电价 元/度（家充 0.5～0.7，公共快充 1.2～1.8）")
    c.add_argument("--ev-share", type=float, default=0.7, help="插混、增程用电比例")
    c.add_argument("--insure", help="每年保险（元）")
    c.add_argument("--parking", type=float, default=0, help="每月停车费")
    c.add_argument("--other", help="其他每年费用")
    c = s.add_parser("template", help="生成购车对比模板 Excel")
    c.add_argument("--out")
    c = s.add_parser("compare", help="几台车比落地价和 N 年总花费")
    c.add_argument("file")
    c.add_argument("--km", type=float, default=15000)
    c.add_argument("--years", type=int, default=5)
    c.add_argument("--oil", type=float, default=7.5)
    c.add_argument("--elec", type=float, default=0.6)
    c.add_argument("--ev-share", type=float, default=0.7)
    c.add_argument("--parking", type=float, default=0)
    c.add_argument("--loan", action="store_true", help="按贷款算利息")
    c.add_argument("--down", type=float, default=0.3)
    c.add_argument("--loan-years", type=float, default=3)
    c.add_argument("--rate", type=float, default=3.5)
    c.add_argument("--out")
    return hk.run(p, {"price": cmd_price, "loan": cmd_loan, "cost": cmd_cost, "template": cmd_template, "compare": cmd_compare}, argv)


if __name__ == "__main__":
    sys.exit(main())
