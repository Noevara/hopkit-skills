"""装修预算：读一张装修需求表（面积、户型、档位、城市、含家电、风格），按档位单价把装修拆成
13 个分项算钱，估主材用量，排 8 道工序和 4 个付款节点，另出一份报价陷阱和验收要点清单。
全部本机算，不联网、不调模型、不上传数据。"""
from __future__ import annotations

import argparse
import datetime as dt
import math
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

# 档位：单价区间（元/㎡ 建筑面积，硬装+软装口径）、基准单价、设计费比例、管理费比例、家电包（元/套）
LEVELS = {
    "简装": {"range": (800, 1000), "base": 900, "design": 0.03, "manage": 0.08, "appliance": 25000},
    "中档": {"range": (1300, 1800), "base": 1550, "design": 0.05, "manage": 0.09, "appliance": 50000},
    "高档": {"range": (2500, 4000), "base": 2800, "design": 0.08, "manage": 0.10, "appliance": 90000},
}
LEVEL_ALIAS = {
    "简": "简装", "简装": "简装", "简单": "简装", "经济": "简装", "经济型": "简装", "基础": "简装",
    "低档": "简装", "普通": "简装", "简装修": "简装",
    "中": "中档", "中档": "中档", "中等": "中档", "标准": "中档", "中端": "中档", "中档型": "中档",
    "高": "高档", "高档": "高档", "高端": "高档", "精": "高档", "精装": "高档", "豪华": "高档",
}

# 城市档：人工费的差别比材料大得多，所以只按人工占比放大
CITY_FACTOR = {"一线": 1.25, "新一线": 1.10, "二线": 1.05, "其他": 1.00}
CITIES = {
    "一线": ("北京", "上海", "深圳", "广州"),
    "新一线": ("成都", "杭州", "重庆", "武汉", "西安", "苏州", "南京", "天津", "长沙", "郑州",
               "东莞", "青岛", "合肥", "佛山", "宁波"),
    "二线": ("无锡", "昆明", "福州", "厦门", "哈尔滨", "长春", "南昌", "济南", "大连", "贵阳",
             "温州", "石家庄", "泉州", "南宁", "金华", "常州", "珠海", "惠州", "嘉兴", "南通",
             "中山", "保定", "兰州", "台州", "徐州", "太原", "绍兴", "烟台", "廊坊", "乌鲁木齐"),
}

# 风格：只影响造型和软装相关的分项
STYLES = {
    "现代简约": 1.00, "极简": 0.98, "北欧": 1.02, "日式": 1.03, "原木": 1.02, "奶油": 1.05,
    "法式": 1.06, "美式": 1.08, "新中式": 1.10, "复古": 1.10, "轻奢": 1.12, "工业": 1.05,
    "混搭": 1.03,
}

# 分项：项目、类别、占基准单价的比例、干什么、人工占比、风格敏感度
ITEMS = [
    ("拆改", "硬装", 0.04, "拆墙、砌墙、铲墙皮、垃圾清运", 0.80, 0.0),
    ("水电", "硬装", 0.10, "强弱电改造、给排水、开关插座点位", 0.70, 0.0),
    ("防水", "硬装", 0.03, "厨卫阳台防水、闭水试验", 0.60, 0.0),
    ("瓦工", "硬装", 0.12, "贴砖、地面找平、门槛石窗台石", 0.65, 0.0),
    ("木工", "硬装", 0.08, "吊顶造型、背景墙、现场柜体", 0.60, 1.0),
    ("油漆", "硬装", 0.08, "腻子、乳胶漆、木器漆", 0.65, 0.6),
    ("吊顶", "硬装", 0.05, "厨卫集成吊顶、客餐厅石膏板", 0.55, 0.8),
    ("门窗", "硬装", 0.08, "室内门、门套窗套、五金", 0.35, 0.0),
    ("橱柜", "硬装", 0.08, "厨房橱柜、台面、五金", 0.30, 0.0),
    ("卫浴", "硬装", 0.07, "马桶、花洒、浴室柜、龙头", 0.25, 0.0),
    ("灯具", "硬装", 0.04, "主灯、筒灯射灯、开关面板", 0.40, 0.0),
    ("地板", "硬装", 0.10, "木地板、踢脚线、辅料", 0.30, 0.0),
    ("软装", "软装", 0.13, "家具、窗帘、布艺、装饰画", 0.25, 1.0),
]

WORK = [
    # 工序、前置、里程碑、付款节点
    ("拆除", "—", "拆改完成、垃圾清运下楼", ""),
    ("水电", "拆除", "水电隐蔽验收（打压、绝缘电阻）", "② 水电验收 30%"),
    ("防水", "水电", "闭水试验 48 小时合格", ""),
    ("瓦工", "防水", "泥木验收（空鼓、平整度、坡度）", "③ 泥木验收 30%"),
    ("木工", "瓦工", "木作验收（基层、五金、收口）", ""),
    ("油漆", "木工", "油漆验收（平整、无流坠、无色差）", ""),
    ("安装", "油漆", "安装完成（门、橱柜、卫浴、灯具）", ""),
    ("软装", "安装", "竣工验收、软装进场交付", "④ 竣工验收 10%"),
]

CN_NUM = {"一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}

ALIAS = {
    "name": ("方案", "方案名称", "房号", "名称", "编号", "项目", "案例", "户型名称", "户号"),
    "net": ("套内面积", "套内", "使用面积"),
    "rate": ("得房率", "套内率", "实用率"),
    "area": ("面积", "建筑面积", "建面", "平米", "平方"),
    "layout": ("户型", "房型", "结构", "格局"),
    "rooms": ("卧室数", "房间数", "室数", "几室", "卧室"),
    "level": ("档位", "装修档次", "档次", "装修标准", "标准"),
    "city": ("城市", "所在城市", "地区", "城市名称"),
    "appliance": ("含家电", "是否含家电", "家电", "包家电"),
    "style": ("风格", "装修风格", "设计风格"),
    "unit": ("单价", "每平米单价", "每平单价", "元每平米"),
    "quote": ("报价总额", "预算总额", "已报价", "总报价", "合同价", "总价"),
}
FIELD_ORDER = ("name", "net", "rate", "area", "layout", "rooms", "level", "city",
               "appliance", "style", "unit", "quote")
ALL_ALIAS = tuple(a for k in FIELD_ORDER for a in ALIAS[k])

DISCLAIM = ("预算是按面积、档位、城市和常见市场价估出来的参考值，不是报价；实际以装修公司的"
            "报价单和合同为准。主材用量是估算，开工前按现场量房复尺调整。")

SYM = {"✘": "✘", "⚠": "⚠", "·": "·"}


# ---------- 小工具 ----------

def money(x):
    try:
        return f"{float(x):,.0f}"
    except (TypeError, ValueError):
        return str(x)


def dec(x, nd=1):
    try:
        return f"{float(x):,.{nd}f}"
    except (TypeError, ValueError):
        return str(x)


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    gap = max(0, n - dw(s))
    return (" " * gap + s) if right else (s + " " * gap)


def norm_header(v):
    s = str(v or "").strip().replace("（", "(").replace("）", ")")
    s = s.replace("　", "").replace(" ", "").replace("：", "").replace(":", "")
    s = re.sub(r"[\(\[]\s*[^\)\]]*[\)\]]", "", s)   # 去掉括号里的单位
    return s.lower()


def num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    m = re.search(r"-?\d+(?:\.\d+)?", str(v).replace(",", ""))
    return float(m.group()) if m else None


def pick_city(name):
    t = str(name or "").strip()
    if not t:
        return "其他", 1.00, False
    for tier, names in CITIES.items():
        if any(n in t for n in names):
            return tier, CITY_FACTOR[tier], True
    return "其他", 1.00, False


def pick_style(name):
    t = str(name or "").strip()
    if not t:
        return "现代简约", 1.00, False
    if t in STYLES:
        return t, STYLES[t], True
    for k, v in STYLES.items():
        if k in t or t in k:
            return k, v, True
    return "现代简约", 1.00, False


def pick_level(name):
    t = str(name or "").strip()
    if not t:
        return None
    t2 = t
    for suf in ("装修", "档", "型", "版", "级", "标准"):
        t2 = t2.replace(suf, "")
    t2 = t2.strip()
    for k in (t, t2):
        if k in LEVEL_ALIAS:
            return LEVEL_ALIAS[k]
    return None


def pick_bool(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v != 0
    t = str(v).strip().lower()
    if t in ("是", "含", "包含", "有", "要", "y", "yes", "true", "1", "含家电"):
        return True
    if t in ("否", "不含", "不包含", "无", "不要", "n", "no", "false", "0", "不含家电", "空"):
        return False
    return None


def parse_layout(s):
    """户型 → (卧室, 厅, 卫)。认不出返回 None。"""
    t = str(s or "")
    if not t.strip():
        return None

    def grab(pat):
        m = re.search(pat, t)
        if not m:
            return None
        g = m.group(1)
        return int(g) if g.isdigit() else CN_NUM.get(g)

    br = grab(r"([0-9]+|[一二两三四五六七八九十])\s*[室房]")
    if br is None:
        return None
    lr = grab(r"([0-9]+|[一二两三四五六七八九十])\s*厅")
    wr = grab(r"([0-9]+|[一二两三四五六七八九十])\s*[卫厕]")
    if lr is None:
        lr = max(1, br - 1) if br >= 2 else 1
    if wr is None:
        wr = 1 if br <= 2 else 2
    return br, lr, wr


# ---------- 读表 ----------

def read_rows(f):
    from openpyxl import load_workbook
    wb = load_workbook(str(f), data_only=True)
    best = None
    for ws in wb.worksheets:
        grid = [[c.value for c in row] for row in
                ws.iter_rows(min_row=1, max_row=min(ws.max_row or 1, 300),
                             max_col=min(ws.max_column or 1, 30))]
        hr, score = None, 0
        for i, row in enumerate(grid[:12]):
            hits = sum(1 for v in row if v is not None and any(a in norm_header(v) for a in ALL_ALIAS))
            if hits > score:
                hr, score = i, hits
        if score >= 2 and (best is None or score > best[3]):
            best = (ws, grid, hr, score)
    if best is None:
        raise hk.UserError(f"{f.name} 里没找到表头：需要至少两列，如「面积」「户型」「档位」")
    ws, grid, hr, _ = best
    heads = grid[hr]
    cols = {}
    for j, v in enumerate(heads):
        if v is None or j in cols.values():
            continue
        h = norm_header(v)
        if not h:
            continue
        for k in FIELD_ORDER:
            if k in cols:
                continue
            if any(h == norm_header(a) or norm_header(a) in h for a in ALIAS[k]):
                cols[k] = j
                break
    if "area" not in cols and "net" not in cols:
        raise hk.UserError(f"{f.name} 里没找到面积列：表头写「面积」「建筑面积」或「套内面积」")

    out = []
    for i in range(hr + 1, len(grid)):
        row = grid[i]
        filled = [v for v in row if v is not None and str(v).strip() != ""]
        if len(filled) < 2:          # 空行，或者整行只写了备注
            continue
        d = {k: (row[j] if j < len(row) else None) for k, j in cols.items()}
        d["__row"] = i + 1
        out.append(d)
    if not out:
        raise hk.UserError(f"{f.name} 的表头下面没有数据行")
    return out, ws.title


# ---------- 校验 + 计算配置 ----------

def inspect(d, idx, opt):
    """返回 (cfg, issues)。issues 是 [(符号, 说明)]。cfg 为 None 表示有 ✘ 不能算。"""
    iss = []

    def add(sym, msg):
        iss.append((sym, msg))

    name = str(d.get("name") or "").strip() or f"方案{idx}"
    if not str(d.get("name") or "").strip():
        add("⚠", "方案名是空的，按「方案%d」算" % idx)

    # 面积 / 套内
    area = num(d.get("area"))
    net = num(d.get("net"))
    rate = num(d.get("rate"))
    if rate is not None and rate > 1.5:
        rate = rate / 100.0
    if area is None and net is None:
        add("✘", "没有面积：填建筑面积（㎡）或套内面积（㎡）")
        return None, iss
    if area is None and net is not None:
        rate = rate if rate else 0.80
        area = net / rate
        add("·", f"只给了套内 {dec(net)}㎡，按得房率 {rate:.2f} 折出建筑面积 {dec(area)}㎡")
    if area is not None and (area <= 0 or area > 1000):
        add("✘", f"面积 {area:g}㎡ 不合理：要在 0–1000㎡ 之间（别墅、自建房请分楼层填）")
        return None, iss
    if area is not None and area < 20:
        add("⚠", f"面积只有 {area:g}㎡，确认是不是只填了一个房间")

    if rate is None:
        rate = opt["rate"]
        if net is None:
            add("·", f"没填得房率，按 {rate:.2f} 算套内面积")
    elif not (0.5 <= rate <= 1.0):
        add("✘", f"得房率 {rate:g} 不合理：一般在 0.60–0.95 之间（填 80 或 0.8 都行）")
        return None, iss

    net = net if net is not None else area * rate
    if net > area:
        add("✘", f"套内面积 {dec(net)}㎡ 比建筑面积 {dec(area)}㎡ 还大，两列填反了？")
        return None, iss

    # 户型 / 房间数
    lay = str(d.get("layout") or "").strip()
    rooms = num(d.get("rooms"))
    parsed = parse_layout(lay)
    if parsed is None and rooms is None:
        add("✘", "户型认不出卧室数：写成「三室两厅一卫」「3房2厅」，或者单独填「卧室数」")
        return None, iss
    if parsed is None:
        br = int(rooms)
        lr = max(1, br - 1) if br >= 2 else 1
        wr = 1 if br <= 2 else 2
        add("⚠", f"户型「{lay}」认不出，只按卧室数 {br} 间算（厅、卫按经验取值）")
        lay = f"{br}室"
    else:
        br, lr, wr = parsed
        if rooms is not None and int(rooms) != br:
            add("✘", f"户型「{lay}」是 {br} 室，但「卧室数」写的是 {int(rooms)}，两处对不上")
            return None, iss
    if not (1 <= br <= 8):
        add("✘", f"卧室数 {br} 间不合理：按 1–8 间算，更复杂的请拆成几套")
        return None, iss
    if wr < 1:
        wr = 1

    # 档位
    level = pick_level(d.get("level"))
    if level is None:
        raw = str(d.get("level") or "").strip()
        add("✘", f"档位「{raw or '空'}」认不出：只能填 简装 / 中档 / 高档（也可写 经济型、标准、豪华）")
        return None, iss

    # 城市 / 风格
    city_raw = str(d.get("city") or "").strip()
    tier, cf, cok = pick_city(city_raw)
    if not city_raw:
        add("·", f"没填城市，按其他城市算（人工系数 {cf:.2f}）")
    elif not cok:
        add("⚠", f"城市「{city_raw}」没在名单里，按其他城市算（人工系数 {cf:.2f}）")
    style_raw = str(d.get("style") or "").strip()
    style, sf, sok = pick_style(style_raw)
    if not style_raw:
        add("·", f"没填风格，按现代简约算（系数 {sf:.2f}）")
    elif not sok:
        add("⚠", f"风格「{style_raw}」没在名单里，按现代简约算（系数 {sf:.2f}）")

    # 含家电
    app = pick_bool(d.get("appliance"))
    if app is None:
        app = False
        if d.get("appliance") not in (None, ""):
            add("⚠", f"「含家电」写的是「{d.get('appliance')}」，认不出，按不含家电算")
        else:
            add("·", "没写含不含家电，按不含算（要含就在表里写「是」）")

    # 单价覆盖
    unit = num(d.get("unit"))
    base = LEVELS[level]["base"]
    if unit is not None:
        if unit <= 0:
            add("✘", f"单价 {unit:g} 元/㎡ 不合理")
            return None, iss
        if unit > 15000:
            add("⚠", f"单价 {money(unit)} 元/㎡ 高得不寻常，确认不是把总价填进来了")
        if abs(unit - base) / base > 0.001:
            add("·", f"用表里的单价 {money(unit)} 元/㎡ 代替档位基准 {money(base)} 元/㎡")
        base = unit

    # 已有报价 vs 档位区间（换算成元/㎡ 再比）
    quote = num(d.get("quote"))
    lo, hi = LEVELS[level]["range"]
    lo_c, hi_c = lo * cf, hi * cf
    if quote is not None and quote > 0:
        qu = quote / area
        if qu > hi_c * 1.2:
            add("⚠", f"已有报价 {money(quote)} 元（{money(qu)} 元/㎡），比{level}上限 "
                     f"{money(hi_c * 1.2)} 元/㎡ 高 20% 以上，偏高")
        elif qu < lo_c * 0.8:
            add("⚠", f"已有报价 {money(quote)} 元（{money(qu)} 元/㎡），比{level}下限 "
                     f"{money(lo_c * 0.8)} 元/㎡ 低 20% 以上，偏低")
        else:
            add("·", f"已有报价 {money(quote)} 元（{money(qu)} 元/㎡）在{level}区间内")

    cfg = {
        "name": name, "row": d.get("__row"), "area": area, "net": net, "rate": rate,
        "br": br, "lr": lr, "wr": wr, "layout": lay, "level": level, "base": base,
        "city": city_raw or "其他", "tier": tier, "cf": cf,
        "style": style, "sf": sf, "app": app, "quote": quote,
    }
    return cfg, iss


# ---------- 预算计算 ----------

def calc(cfg, opt):
    base, cf, sf = cfg["base"], cfg["cf"], cfg["sf"]
    area, net = cfg["area"], cfg["net"]
    lv = LEVELS[cfg["level"]]
    rows = []
    for nm, cat, share, note, labor, sw in ITEMS:
        f_city = (1 - labor) + labor * cf
        f_style = 1 + (sf - 1) * sw
        unit = base * share * f_city * f_style
        rows.append({"name": nm, "cat": cat, "note": note, "unit": unit,
                     "qty": area, "uom": "㎡", "amount": unit * area})
    hard = sum(r["amount"] for r in rows if r["cat"] == "硬装")
    soft = sum(r["amount"] for r in rows if r["cat"] == "软装")
    core = hard + soft
    app_amt = lv["appliance"] * (1 + (cf - 1) * 0.35) if cfg["app"] else 0.0
    design = core * lv["design"]
    manage = core * opt["manage"] if opt["manage"] is not None else core * lv["manage"]
    reserve = core * opt["reserve"]
    fees = design + manage + reserve
    total = core + app_amt + fees
    core_unit = core / area
    lo, hi = lv["range"]
    lo_c, hi_c = lo * cf, hi * cf
    if core_unit > hi_c * 1.2:
        verdict, mark = f"偏高（{money(core_unit)} 元/㎡ > 上限 {money(hi_c)}）", "偏高"
    elif core_unit < lo_c * 0.8:
        verdict, mark = f"偏低（{money(core_unit)} 元/㎡ < 下限 {money(lo_c)}）", "偏低"
    else:
        verdict, mark = f"在区间内（{money(lo_c)}–{money(hi_c)} 元/㎡）", "正常"
    return {
        "rows": rows, "hard": hard, "soft": soft, "core": core, "app": app_amt,
        "design": design, "manage": manage, "reserve": reserve, "fees": fees,
        "total": total, "core_unit": core_unit, "total_unit": total / area,
        "net_unit": total / net, "verdict": verdict, "mark": mark,
        "range": (lo_c, hi_c),
    }


def materials(cfg, opt):
    S, br, lr, wr = cfg["net"], cfg["br"], cfg["lr"], cfg["wr"]
    fs = opt["floor_share"]
    floor_total = S * 1.05
    floor_wood = floor_total * fs
    floor_tile = floor_total - floor_wood
    wall_tile = wr * 22 + 16
    tile_all = floor_tile + wall_tile
    paint_area = S * 2.5
    paint_l = paint_area / 10.0
    putty_kg = paint_area * opt["putty_rate"]
    pts = br * 4 + lr * 6 + 8 + wr * 4 + 3
    low_pts = br + 2
    wire_total = pts * 12
    cabinet = min(5.0, max(3.0, 2.8 + S / 60))
    return [
        ("地砖", "800×800 抛釉", floor_tile, "㎡",
         f"套内 {dec(S)} × 1.05 × (1−{fs:.2f})", f"约 {math.ceil(floor_tile / 0.64)} 片（每片 0.64㎡）"),
        ("木地板", "强化或多层实木", floor_wood, "㎡",
         f"套内 {dec(S)} × 1.05 × {fs:.2f}", f"约 {math.ceil(floor_wood / 2.0)} 箱（每箱 2㎡）"),
        ("墙砖（厨卫）", "300×600 釉面", wall_tile, "㎡",
         f"卫生间 {wr} 间 × 22 + 厨房 16", "含 5% 损耗"),
        ("乳胶漆", "18L/桶，刷两遍", paint_l, "L",
         f"墙面 {dec(paint_area)}㎡（套内 × 2.5）× 1/10 L/㎡", f"约 {math.ceil(paint_l / 18)} 桶"),
        ("腻子", "20kg/袋", putty_kg, "kg",
         f"墙面 {dec(paint_area)}㎡ × {opt['putty_rate']:g}kg/㎡", f"约 {math.ceil(putty_kg / 20)} 袋（0.35 是薄批一遍；正常批两三遍按 1.5–2kg/㎡ 约 {math.ceil(paint_area * 1.75 / 20)} 袋）"),
        ("水泥", "P.O 42.5，50kg/袋", tile_all * 0.22, "袋",
         f"铺贴 {dec(tile_all)}㎡ × 0.22 袋/㎡", "含找平、贴砖砂浆"),
        ("砂子", "中砂", tile_all * 0.03, "m³",
         f"铺贴 {dec(tile_all)}㎡ × 0.03m³/㎡", ""),
        ("电线 2.5mm²", "铜芯 BV", wire_total * 0.7, "m",
         f"强电点位 {pts} 个 × 12m × 70%", f"约 {math.ceil(wire_total * 0.7 / 100)} 卷（100m/卷）"),
        ("电线 4mm²", "铜芯 BV", wire_total * 0.3, "m",
         f"强电点位 {pts} 个 × 12m × 30%（空调、厨电）", f"约 {math.ceil(wire_total * 0.3 / 100)} 卷"),
        ("弱电线", "网线、电视线", low_pts * 15, "m",
         f"弱电点位 {low_pts} 个 × 15m", ""),
        ("PPR 水管", "冷热水管 25 管", S * 0.8, "m",
         f"套内 {dec(S)} × 0.8m/㎡", "含管件，走顶走墙"),
        ("室内门", "实木复合门", br + wr, "樘",
         f"卧室 {br} + 卫生间 {wr}", "含门套、合页、门锁"),
        ("入户门套", "单套", 1, "套", "按 1 套计", ""),
        ("橱柜", "地柜 + 台面", cabinet, "延米",
         "2.8 + 套内/60，限 3–5 延米", "水槽、灶台下柜另计"),
        ("衣柜 / 柜体", "现场制作或定制", br * 2.0 + 1.0, "延米",
         f"卧室 {br} × 2 + 玄关餐边 1", "按投影面积另核价"),
        ("吊顶", "石膏板 + 集成吊顶", 10 + S * 0.18, "㎡",
         "厨卫 10 + 套内 × 0.18", ""),
        ("门槛石 / 窗台石", "大理石或石英石", wr + 1, "块",
         f"卫生间 {wr} + 1", ""),
        ("开关插座面板", "86 型", pts, "个",
         f"强电点位 {pts} 个", "含开关、五孔、网口面板"),
        ("美缝 / 收边", "环氧彩砂", tile_all * 0.25, "㎡",
         f"铺贴 {dec(tile_all)}㎡ × 0.25", ""),
    ]


def schedule(cfg, total, start):
    S, br, wr = cfg["net"], cfg["br"], cfg["wr"]
    days = {
        "拆除": 2 + math.ceil(S / 60),
        "水电": 4 + math.ceil(S / 30),
        "防水": 3 + wr + 2,
        "瓦工": 6 + math.ceil(S / 15),
        "木工": 4 + math.ceil(S / 30),
        "油漆": 5 + math.ceil(S / 25),
        "安装": 3 + br,
        "软装": 2 + math.ceil(br / 2),
    }
    cur = start
    rows, marks = [], {}
    for i, (nm, dep, ms, pay) in enumerate(WORK, 1):
        d = days[nm]
        s, e = cur, cur + dt.timedelta(days=d - 1)
        rows.append({"no": i, "name": nm, "dep": dep, "days": d, "start": s, "end": e,
                     "milestone": ms, "pay": pay, "peak": nm in ("水电", "瓦工")})
        marks[nm] = e
        cur = e + dt.timedelta(days=1)
    total_days = (cur - start).days
    ratios = [("① 开工交底", 0.30, start - dt.timedelta(days=3), "开工交底、材料下单", "拆除开工前付"),
              ("② 水电验收", 0.30, marks["水电"], "水电隐蔽验收合格", "水电完工、验收签字后付"),
              ("③ 泥木验收", 0.30, marks["木工"], "瓦工木工验收合格", "泥木完工后付，油漆进场前"),
              ("④ 竣工验收", 0.10, marks["软装"], "竣工验收、软装交付", "验收合格后付，可留质保金")]
    nodes = [{"name": n, "ratio": r, "date": d, "milestone": m, "note": note,
              "amount": total * r} for n, r, d, m, note in ratios]
    return rows, nodes, total_days


# ---------- 输出：Excel ----------

def _sheet_title(ws, text, sub, ncol):
    from openpyxl.styles import Alignment, Font
    ws.cell(1, 1, text).font = Font(bold=True, size=13)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(3, ncol))
    ws.cell(2, 1, sub).font = Font(size=9, color="787878")
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max(3, ncol))
    ws.cell(2, 1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 30


def _head(ws, row, cols):
    from openpyxl.styles import Alignment, Font, PatternFill
    for j, c in enumerate(cols, 1):
        cell = ws.cell(row, j, c)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.fill = PatternFill("solid", fgColor="EDEDED")
    ws.row_dimensions[row].height = 26


def write_budget_xlsx(out, plans, opt):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    wb = Workbook()

    # --- 分项预算 ---
    ws = wb.active
    ws.title = "分项预算"
    _sheet_title(ws, "装修预算 · 分项报价", f"口径：{DISCLAIM}", 17)
    cols = ["方案", "建筑面积㎡", "套内㎡", "户型", "档位", "城市", "含家电", "硬装(元)", "软装(元)",
            "家电(元)", "设计费", "管理费", "不可预见", "合计(元)", "元/㎡建面", "元/㎡套内", "档位判定"]
    _head(ws, 4, cols)
    r = 5
    for p in plans:
        c, res = p["cfg"], p["calc"]
        vals = [c["name"], round(c["area"], 1), round(c["net"], 1), c["layout"], c["level"],
                c["city"], "是" if c["app"] else "否", round(res["hard"]), round(res["soft"]),
                round(res["app"]), round(res["design"]), round(res["manage"]), round(res["reserve"]),
                round(res["total"]), round(res["total_unit"]), round(res["net_unit"]), res["verdict"]]
        for j, v in enumerate(vals, 1):
            cell = ws.cell(r, j, v)
            if j in (2, 3):
                cell.number_format = "#,##0.0"
            elif j in (8, 9, 10, 11, 12, 13, 14):
                cell.number_format = "#,##0"
            elif j in (15, 16):
                cell.number_format = "#,##0"
            cell.alignment = Alignment(vertical="center", wrap_text=j == 17)
        if res["mark"] != "正常":
            ws.cell(r, 17).font = Font(color="C00000", bold=True)
        r += 1
    r += 1
    ws.cell(r, 1, "说明：档位判定用的是「硬装+软装」的元/㎡（800–1000、1300–1800、2500+ 本来就是硬软装口径），"
                  "区间已按城市人工系数放大；含家电、设计费、管理费、不可预见费的全包单价另看「元/㎡建面」。"
            ).font = Font(size=9, color="787878")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=17)
    ws.cell(r, 1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 30

    # --- 每个方案的明细 ---
    r += 2
    for p in plans:
        c, res = p["cfg"], p["calc"]
        ws.cell(r, 1, f"【{c['name']}】{c['layout']}　{dec(c['area'])}㎡（套内 {dec(c['net'])}㎡）　"
                      f"{c['level']} · {c['city']} · {c['style']}　"
                      f"{'含家电' if c['app'] else '不含家电'}"
                ).font = Font(bold=True, size=11)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
        r += 1
        _head(ws, r, ["类别", "项目", "干什么", "单价(元/㎡)", "数量", "单位", "金额(元)", "占合计"])
        r += 1
        block_start = r
        for cat in ("硬装", "软装"):
            for it in [x for x in res["rows"] if x["cat"] == cat]:
                ws.cell(r, 1, cat)
                ws.cell(r, 2, it["name"])
                ws.cell(r, 3, it["note"])
                ws.cell(r, 4, round(it["unit"], 1)).number_format = "#,##0.0"
                ws.cell(r, 5, round(it["qty"], 1)).number_format = "#,##0.0"
                ws.cell(r, 6, it["uom"])
                ws.cell(r, 7, round(it["amount"])).number_format = "#,##0"
                ws.cell(r, 8, 0.0)
                ws.cell(r, 3).alignment = Alignment(wrap_text=True, vertical="top")
                r += 1
            sub = res["hard"] if cat == "硬装" else res["soft"]
            ws.cell(r, 2, f"{cat}小计").font = Font(bold=True)
            ws.cell(r, 7, round(sub)).font = Font(bold=True)
            ws.cell(r, 7).number_format = "#,##0"
            r += 1
        if c["app"]:
            ws.cell(r, 1, "家电")
            ws.cell(r, 2, "家电包")
            ws.cell(r, 3, "空调、冰箱、洗衣机、电视、热水器、油烟机灶具")
            ws.cell(r, 4, "—")
            ws.cell(r, 5, 1)
            ws.cell(r, 6, "套")
            ws.cell(r, 7, round(res["app"])).number_format = "#,##0"
            r += 1
        lv = LEVELS[c["level"]]
        for nm, val, pct in (("设计费", res["design"], lv["design"]),
                             ("管理费", res["manage"], (res["manage"] / res["core"]) if res["core"] else 0),
                             ("不可预见费", res["reserve"], opt["reserve"])):
            ws.cell(r, 1, "费用")
            ws.cell(r, 2, nm)
            ws.cell(r, 3, "按硬装+软装小计计取")
            ws.cell(r, 4, f"{pct * 100:.0f}%")
            ws.cell(r, 5, round(res["core"])).number_format = "#,##0"
            ws.cell(r, 6, "元")
            ws.cell(r, 7, round(val)).number_format = "#,##0"
            r += 1
        ws.cell(r, 2, "费用小计").font = Font(bold=True)
        ws.cell(r, 7, round(res["fees"])).font = Font(bold=True)
        ws.cell(r, 7).number_format = "#,##0"
        r += 1
        for i in range(block_start, r):
            a = ws.cell(i, 7).value or 0
            ws.cell(i, 8, round(a / res["total"], 4) if res["total"] else 0).number_format = "0.0%"
        ws.cell(r, 2, "合计").font = Font(bold=True, size=11)
        ws.cell(r, 7, round(res["total"])).font = Font(bold=True, size=11)
        ws.cell(r, 7).number_format = "#,##0"
        ws.cell(r, 8, 1.0).number_format = "0.0%"
        r += 1
        ws.cell(r, 2, "占套内单价 / 占建面单价").font = Font(bold=True)
        ws.cell(r, 7, f"{money(res['net_unit'])} 元/㎡套内　{money(res['total_unit'])} 元/㎡建面")
        r += 1
        ws.cell(r, 2, "档位判定")
        ws.cell(r, 7, res["verdict"])
        if res["mark"] != "正常":
            ws.cell(r, 7).font = Font(color="C00000", bold=True)
        r += 2

    for j, w in enumerate([14, 22, 34, 12, 11, 8, 14, 10, 12, 10, 12, 10, 12, 14, 12, 12, 34], 1):
        ws.column_dimensions[chr(64 + j) if j <= 26 else "A"].width = w
    ws.freeze_panes = "A5"

    # --- 主材用量 ---
    ws2 = wb.create_sheet("主材用量")
    _sheet_title(ws2, "主材用量估算", "按套内面积和房间数估的，开工前现场量房复尺；损耗已含在地砖、墙砖、木地板里。", 7)
    _head(ws2, 4, ["方案", "材料", "规格", "用量", "单位", "怎么算的", "折算"])
    r = 5
    for p in plans:
        c = p["cfg"]
        for m in p["mats"]:
            ws2.cell(r, 1, c["name"])
            ws2.cell(r, 2, m[0])
            ws2.cell(r, 3, m[1])
            v = m[2]
            ws2.cell(r, 4, round(v, 1) if m[3] in ("㎡", "m³", "kg", "L") else round(v))
            ws2.cell(r, 4).number_format = "#,##0.0" if m[3] in ("㎡", "m³", "kg", "L") else "#,##0"
            ws2.cell(r, 5, m[3])
            ws2.cell(r, 6, m[4])
            ws2.cell(r, 7, m[5])
            for j in (3, 6, 7):
                ws2.cell(r, j).alignment = Alignment(wrap_text=True, vertical="top")
            r += 1
        r += 1
    for j, w in enumerate([14, 18, 22, 12, 8, 38, 34], 1):
        ws2.column_dimensions[chr(64 + j)].width = w
    ws2.freeze_panes = "A5"

    # --- 付款节点 ---
    ws3 = wb.create_sheet("付款节点")
    _sheet_title(ws3, "付款节点", "按总价比例排的；合同里写清「验收签字后付款」，尾款留 5–10% 做质保金更稳。", 6)
    _head(ws3, 4, ["方案", "节点", "比例", "金额(元)", "对应里程碑", "说明"])
    r = 5
    for p in plans:
        c = p["cfg"]
        for n in p["nodes"]:
            ws3.cell(r, 1, c["name"])
            ws3.cell(r, 2, n["name"])
            ws3.cell(r, 3, n["ratio"]).number_format = "0%"
            ws3.cell(r, 4, round(n["amount"])).number_format = "#,##0"
            ws3.cell(r, 5, n["milestone"])
            ws3.cell(r, 6, n["note"]).alignment = Alignment(wrap_text=True, vertical="top")
            r += 1
        ws3.cell(r, 2, f"{c['name']} 合计").font = Font(bold=True)
        ws3.cell(r, 4, round(p["calc"]["total"])).font = Font(bold=True)
        ws3.cell(r, 4).number_format = "#,##0"
        r += 2
    for j, w in enumerate([14, 16, 10, 14, 26, 32], 1):
        ws3.column_dimensions[chr(64 + j)].width = w
    ws3.freeze_panes = "A5"

    wb.save(str(out))


# ---------- 输出：排期 Excel ----------

def write_schedule_xlsx(out, plans):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    wb = Workbook()
    ws = wb.active
    ws.title = "工序排期"
    _sheet_title(ws, "工序排期", "按自然日排，没扣周末和节假日；物业停工、材料等货要往前顺延。"
                                "开工日期可以用 --start 2026-03-01 指定。", 10)
    _head(ws, 4, ["方案", "序号", "工序", "前置工序", "工期(天)", "开始", "结束",
                  "里程碑", "付款节点", "验收要点"])
    r = 5
    tips = {"拆除": "拆到毛坯、承重结构不动、垃圾清运到物业指定点",
            "水电": "给水打压 8 公斤 30 分钟不掉压、绝缘电阻 ≥0.5MΩ、强弱电间距 ≥30cm",
            "防水": "地面满刷、淋浴区上翻 1.8m、闭水 48 小时到楼下看",
            "瓦工": "小锤逐块敲无空鼓、2m 靠尺平整度 ≤3mm、地漏处最低",
            "木工": "轻钢龙骨、石膏板错缝、拐角整板套割",
            "油漆": "阴阳角顺直、2m 靠尺 ≤3mm、无流坠色差砂眼",
            "安装": "门缝均匀、橱柜水平、卫浴打胶饱满、灯具通电",
            "软装": "家具进场、窗帘轨道、整体观感、开荒保洁"}
    for p in plans:
        c = p["cfg"]
        for s in p["sch"]:
            ws.cell(r, 1, c["name"])
            ws.cell(r, 2, s["no"])
            ws.cell(r, 3, s["name"])
            ws.cell(r, 4, s["dep"])
            ws.cell(r, 5, s["days"])
            ws.cell(r, 6, s["start"]).number_format = "yyyy-mm-dd"
            ws.cell(r, 7, s["end"]).number_format = "yyyy-mm-dd"
            ws.cell(r, 8, s["milestone"])
            ws.cell(r, 9, s["pay"] or "—")
            ws.cell(r, 10, tips.get(s["name"], ""))
            ws.cell(r, 10).alignment = Alignment(wrap_text=True, vertical="top")
            ws.cell(r, 8).alignment = Alignment(wrap_text=True, vertical="top")
            r += 1
        ws.cell(r, 3, f"{c['name']} 合计 {p['days']} 天").font = Font(bold=True)
        ws.cell(r, 1, c["name"])
        r += 2
    for j, w in enumerate([14, 6, 10, 12, 10, 12, 12, 30, 18, 44], 1):
        ws.column_dimensions[chr(64 + j)].width = w
    ws.freeze_panes = "A5"

    ws2 = wb.create_sheet("里程碑与付款")
    _sheet_title(ws2, "里程碑与付款对齐", "每个付款节点都挂在一道工序的验收上，验收没签字不付款。", 7)
    _head(ws2, 4, ["方案", "节点", "里程碑", "比例", "金额(元)", "计划日期", "说明"])
    r = 5
    for p in plans:
        c = p["cfg"]
        for n in p["nodes"]:
            ws2.cell(r, 1, c["name"])
            ws2.cell(r, 2, n["name"])
            ws2.cell(r, 3, n["milestone"])
            ws2.cell(r, 4, n["ratio"]).number_format = "0%"
            ws2.cell(r, 5, round(n["amount"])).number_format = "#,##0"
            ws2.cell(r, 6, n["date"]).number_format = "yyyy-mm-dd"
            ws2.cell(r, 7, n["note"])
            r += 1
        r += 1
    for j, w in enumerate([14, 16, 26, 10, 14, 14, 30], 1):
        ws2.column_dimensions[chr(64 + j)].width = w
    ws2.freeze_panes = "A5"
    wb.save(str(out))


# ---------- 输出：避坑清单 Word ----------

PITFALLS = [
    ("报价与合同", "「先低价套进来，开工再慢慢增项」",
     "报价比同城同档低 20% 以上，多半靠后期增项补，最后总价反而更高",
     "合同写「本合同为闭口价，除业主书面变更外不再另行收费」，附完整图纸和材料清单"),
    ("报价与合同", "管理费、垃圾清运、成品保护、开荒保洁不在报价里",
     "开工后才说「这些另收」，一项就是几千",
     "报价单必须含管理费比例、垃圾清运（含下楼费）、材料搬运、成品保护、开荒保洁"),
    ("报价与合同", "材料只写品牌不写型号：「立邦漆」「东鹏砖」",
     "到场的是同品牌最低端系列，想换就加钱",
     "写品牌 + 系列 + 型号 + 规格 + 等级，进场对单验收，不一致拒收并留证"),
    ("报价与合同", "柜体按投影面积还是展开面积，说法含糊",
     "同一组柜子两种算法差价能到 30%，五金算不算又是一笔",
     "合同写死计价方式（投影面积含五金）、板材品牌厚度、超出部分单价"),
    ("拆改", "承重墙、剪力墙、配重墙被「设计师说能拆」",
     "结构安全和物业验收都过不去，出事责任在业主",
     "只拆非承重墙；动结构前拿原始结构图问物业，拆改清单和图纸签字后附进合同"),
    ("拆改", "拆旧垃圾算谁的、运到哪、几车",
     "拆除费不含下楼和清运，临时加价按车收",
     "写明垃圾清运到物业指定堆放点、含下楼费、每车多少钱、超出怎么算"),
    ("水电", "「水电按实结算」，报价按 40 个点位，做完变成 70 个",
     "水电是增项重灾区，翻一倍很常见",
     "签合同前出点位图，写死点位数量和单价，超出按约定单价结算并提前书面确认"),
    ("水电", "线管绕路、横平竖直只是嘴上说",
     "米数多算 30%，你看不出来",
     "验收看线管横平竖直、转弯用弯管器、线管里不能有接头，实测米数双方签字"),
    ("水电", "冷热水管同槽、强弱电同管、不做打压",
     "后期水温不稳、跳闸、漏水砸砖",
     "水电分槽、冷热水管间距 ≥10cm 热水在上、强弱电间距 ≥30cm；给水打压 8 公斤 30 分钟不掉压、绝缘电阻 ≥0.5MΩ"),
    ("防水", "防水只刷一遍、墙面只刷 30cm",
     "淋浴区渗水到隔壁和楼下，返工要砸砖",
     "地面满刷、淋浴区上翻 ≥1.8m、其余墙面 ≥30cm、刷 2–3 遍、闭水 48 小时到楼下确认"),
    ("防水", "厨房、阳台、洗衣区不做防水",
     "只看卫生间，结果阳台漏水到楼下",
     "厨房、阳台、洗衣区地面都做，门槛石下做挡水条，门口做防水上翻"),
    ("瓦工", "瓷砖空鼓不查，签字就完事",
     "空鼓的砖几年后脱落，砸到人",
     "小锤逐块敲，单块空鼓面积 >5% 或边角空鼓要返工；留 5% 同批次砖备用"),
    ("瓦工", "地漏不在最低点、坡度不够",
     "洗完澡积水，靠扫",
     "泼水试验 2 分钟内排干，地漏处比四周低 5mm，验收时现场泼水"),
    ("木工", "吊顶用木龙骨、石膏板接缝不处理",
     "半年后接缝开裂，拐角裂缝最明显",
     "轻钢龙骨、石膏板错缝安装、接缝贴防裂带、拐角整板套割不开缝"),
    ("油漆", "腻子不挂网、不找平，乳胶漆兑水过多",
     "墙面开裂、阴阳角不直、遮盖力差透底",
     "新旧墙交接和开槽处挂网，阴阳角用靠尺验，2m 靠尺误差 ≤3mm；乳胶漆按说明兑水（一般 ≤10%），现场开封留桶"),
    ("安装", "安装顺序错，先装柜后装门、先铺地板后刷墙",
     "返工拆柜、地板划伤，谁都不认",
     "按排期走：门 → 橱柜 → 卫浴 → 灯具 → 地板，软装最后进场；地板铺完做保护"),
    ("软装", "窗帘按米算、家具虚报，清单含糊",
     "软装是「看不见的增项」，一单多出上万",
     "软装单独列清单，写品牌型号和单价，能自购的自己买，送货安装费提前问清"),
    ("验收与付款", "尾款一次付清才给保修，增项口头说",
     "付完钱找不到人，质保成空话",
     "留 5–10% 质保金，竣工 3–6 个月后付；任何增项先签字后施工；合同写保修期（水电 5 年、其他 2 年）"),
]


class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.4)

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

    def h(self, text, size=12.5):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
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
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


def write_pitfalls_docx(out, plans):
    d = Doc()
    d.p("装修避坑清单", 18, "黑体", True, center=True, after=4)
    names = "、".join(f"{p['cfg']['name']}（{p['cfg']['level']} {dec(p['cfg']['area'])}㎡）" for p in plans)
    d.p(f"适用：{names}", 10, center=True, after=2)
    d.p(f"共 {len(PITFALLS)} 条，按工序排；每条的「怎么防」都能直接抄进合同或验收单。", 9,
        center=True, color=(110, 110, 110), after=8)

    last = None
    idx = 0
    for sec, trap, why, fix in PITFALLS:
        if sec != last:
            d.h(f"■ {sec}")
            d.table(["#", "常见说法 / 陷阱", "问题在哪", "怎么防（写进合同 / 验收要点）"],
                    [], [1.1, 4.4, 4.4, 6.6])
            last = sec
        idx += 1
        # 往当前节的表里加一行
        t = d.d.tables[-1]
        row = t.add_row()
        for j, v in enumerate([str(idx), trap, why, fix]):
            c = row.cells[j]
            c.width = [1.1, 4.4, 4.4, 6.6][j]
            c.paragraphs[0].text = ""
            d.run(c.paragraphs[0], v, 9, "黑体" if j == 0 else "宋体", j == 0)

    d.h("■ 三张表怎么配合用")
    d.p("1. 先看《装修预算.xlsx》的「分项预算」：哪一项占比高、哪一项明显低于市场，先跟装修公司对这两处。", 9.5)
    d.p("2. 再看「主材用量」：拿着这张表去对报价单里的材料数量，数量对不上就是损耗或重复计价。", 9.5)
    d.p("3. 最后看「付款节点」和《工序排期.xlsx》：把付款节点挂到验收上，验收没签字不付款。", 9.5)
    d.p("4. 增项一律先签字后施工，口头说的不算；材料进场对单，型号不符拒收。", 9.5)

    d.p(after=6)
    d.p(f"免责声明：{DISCLAIM}", 9, color=(120, 120, 120))
    d.save(str(out))


# ---------- 命令 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "装修需求"
    ws["A1"] = "装修需求表（改这一张就行：面积、户型、档位、城市、含家电、风格）"
    ws["A1"].font = Font(bold=True, size=12)
    ws.merge_cells("A1:J1")
    heads = ["方案", "面积", "户型", "档位", "城市", "含家电", "风格", "得房率", "单价", "报价总额"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.fill = PatternFill("solid", fgColor="EDEDED")
    rows = [
        ("方案一", 89, "三室两厅一卫", "简装", "成都", "否", "现代简约", 0.80, None, None),
        ("方案二", 118, "三室两厅两卫", "中档", "杭州", "是", "新中式", 0.78, None, None),
        ("方案三", 165, "四室两厅两卫", "高档", "上海", "是", "轻奢", 0.82, None, None),
    ]
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (2, 8):
                c.number_format = "0.00" if j == 8 else "#,##0"
            c.alignment = Alignment(horizontal="center")
    ws.cell(7, 1, "说明：面积填建筑面积（㎡）；得房率 0.60–0.95，不填按 0.80；单价填了就用它代替档位基准单价；"
                  "报价总额可以不填，填了就跟你已有的报价比一下档位区间。").font = Font(size=9, color="787878")
    ws.merge_cells("A7:J7")
    ws.cell(7, 1).alignment = Alignment(wrap_text=True, vertical="top")
    for j, w in enumerate([12, 10, 18, 10, 10, 10, 12, 10, 10, 12], 1):
        ws.column_dimensions[chr(64 + j)].width = w
    ws.freeze_panes = "A3"
    out = hk.new_path(a.out or "装修需求.xlsx")
    wb.save(str(out))
    print(f"已存：{out}")
    print("3 套需求：89㎡ 简装（成都，不含家电）、118㎡ 中档（杭州，含家电）、165㎡ 高档（上海，含家电）")
    print(f"\n接着跑：check {out.name}　和　budget {out.name}")
    return 0


def cmd_check(a):
    if not a.file:
        return self_test()
    f = hk.need_file(a.file, ".xlsx", ".xlsm")
    rows, sheet = read_rows(f)
    opt = {"rate": 0.80, "manage": None, "reserve": 0.05, "floor_share": 0.45, "putty_rate": 0.35}
    print(f"读 {f.name}（工作表「{sheet}」）· {len(rows)} 套\n")
    bad = warn = 0
    for i, d in enumerate(rows, 1):
        cfg, iss = inspect(d, i, opt)
        n_b = sum(1 for s, _ in iss if s == "✘")
        n_w = sum(1 for s, _ in iss if s == "⚠")
        bad += n_b
        warn += n_w
        flag = "✘" if n_b else ("⚠" if n_w else "✔")
        head = f"{flag} 第 {d['__row']} 行　{str(d.get('name') or f'方案{i}')}"
        if cfg:
            head += f"　{cfg['layout']} {dec(cfg['area'])}㎡　{cfg['level']} · {cfg['city']}"
        print(head)
        for sym, msg in iss:
            if sym == "·":
                continue
            print(f"    {sym} {msg}")
        if not iss:
            print("    · 面积、户型、档位都对得上")
        print()
    print(f"合计：✘ {bad} 处、⚠ {warn} 处")
    if bad:
        print("先把 ✘ 改掉再跑 budget；⚠ 不拦，但会影响估算的准头。")
        return 1
    print(f"可以跑了：budget {f.name}")
    return 0


def self_test():
    cases = [
        ("正常：118㎡ 中档三室两厅", {"方案": "A", "面积": 118, "户型": "三室两厅两卫", "档位": "中档"}, set()),
        ("面积 0", {"方案": "B", "面积": 0, "户型": "两室一厅", "档位": "简装"}, {"✘"}),
        ("面积 -5", {"方案": "C", "面积": -5, "户型": "两室一厅", "档位": "简装"}, {"✘"}),
        ("面积 1200（超 1000）", {"方案": "D", "面积": 1200, "户型": "五室两厅", "档位": "高档"}, {"✘"}),
        ("档位写错「欧式」", {"方案": "E", "面积": 90, "户型": "两室一厅", "档位": "欧式"}, {"✘"}),
        ("档位写「豪华版」按高档算", {"方案": "E2", "面积": 90, "户型": "两室一厅", "档位": "豪华版"}, set()),
        ("户型三室但卧室数写 2", {"方案": "F", "面积": 90, "户型": "三室两厅", "档位": "中档", "卧室数": 2}, {"✘"}),
        ("面积写成「118㎡」文本", {"方案": "G", "面积": "118㎡", "户型": "三室两厅", "档位": "中档"}, set()),
        ("得房率 0.85", {"方案": "H", "面积": 100, "户型": "三室两厅", "档位": "中档", "得房率": 0.85}, set()),
        ("简装 118㎡ 报价 30 万（偏高）",
         {"方案": "I", "面积": 118, "户型": "三室两厅", "档位": "简装", "报价总额": 300000}, {"⚠"}),
        ("中档 118㎡ 报价 5 万（偏低）",
         {"方案": "J", "面积": 118, "户型": "三室两厅", "档位": "中档", "报价总额": 50000}, {"⚠"}),
    ]
    opt = {"rate": 0.80, "manage": None, "reserve": 0.05, "floor_share": 0.45, "putty_rate": 0.35}
    ok = True
    print("自检（不读文件，用内置算例；看 ✘ 和 ⚠ 有没有按预期出现）\n")
    for title, raw, want in cases:
        d = {}
        for k, v in raw.items():
            for f in FIELD_ORDER:
                if norm_header(k) == norm_header(f) or any(norm_header(a) == norm_header(k) for a in ALIAS[f]):
                    d[f] = v
                    break
        d["__row"] = 1
        cfg, iss = inspect(d, 1, opt)
        got = {s for s, _ in iss if s in ("✘", "⚠")}
        hit = got == want
        ok = ok and hit
        print(f"{'✔' if hit else '✘'} {title}")
        msgs = [m for s, m in iss if s in ("✘", "⚠")]
        print(f"    → {msgs[0] if msgs else '没有 ✘ 和 ⚠'}")
    print(f"\n{'自检通过：面积、档位、户型、报价区间都能拦。' if ok else '自检没通过，看上面 ✘ 的几项。'}")
    return 0 if ok else 1


def cmd_budget(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm")
    opt = {"rate": 0.80, "manage": a.manage_rate, "reserve": a.reserve_rate,
           "floor_share": a.floor_share, "putty_rate": a.putty_rate}
    if a.manage_rate is not None and not (0 <= a.manage_rate <= 0.2):
        raise hk.UserError(f"--manage-rate {a.manage_rate} 不像比例：写 0.09 表示 9%（8%–10% 是常见区间）")
    if not (0 <= a.reserve_rate <= 0.2):
        raise hk.UserError(f"--reserve-rate {a.reserve_rate} 不像比例：写 0.05 表示 5%")
    if not (0 <= a.floor_share <= 1):
        raise hk.UserError(f"--floor-share {a.floor_share} 要在 0–1 之间（0.45 表示 45% 地面走木地板）")
    if a.putty_rate <= 0:
        raise hk.UserError("--putty-rate 要大于 0（默认 0.35kg/㎡）")

    rows, sheet = read_rows(f)
    plans, blockers = [], []
    for i, d in enumerate(rows, 1):
        cfg, iss = inspect(d, i, opt)
        bad = [m for s, m in iss if s == "✘"]
        if bad:
            blockers.append(f"第 {d['__row']} 行：{bad[0]}")
            continue
        res = calc(cfg, opt)
        plans.append({"cfg": cfg, "calc": res, "iss": iss})
    if blockers:
        raise hk.UserError(f"{f.name} 有 {len(blockers)} 处要改，先跑 check 看清楚：\n  " + "\n  ".join(blockers))
    if not plans:
        raise hk.UserError(f"{f.name} 里没有能算的装修需求")

    start = a.start or dt.date.today()
    for p in plans:
        p["mats"] = materials(p["cfg"], opt)
        p["sch"], p["nodes"], p["days"] = schedule(p["cfg"], p["calc"]["total"], start)

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out1 = hk.new_path(outdir / "装修预算.xlsx")
    out2 = hk.new_path(outdir / "工序排期.xlsx")
    out3 = hk.new_path(outdir / "避坑清单.docx")
    write_budget_xlsx(out1, plans, opt)
    write_schedule_xlsx(out2, plans)
    write_pitfalls_docx(out3, plans)

    print(f"读 {f.name}（工作表「{sheet}」）· {len(plans)} 套 · 开工 {start.isoformat()}\n")
    hdr = ("方案", "面积", "档位", "硬装+软装", "合计", "元/㎡建面", "天数", "档位判定")
    print(f"{pad(hdr[0], 12)} {pad(hdr[1], 10, True)} {pad(hdr[2], 6)} "
          f"{pad(hdr[3], 12, True)} {pad(hdr[4], 12, True)} {pad(hdr[5], 10, True)} "
          f"{pad(hdr[6], 6, True)}  {hdr[7]}")
    print("-" * 96)
    for p in plans:
        c, r = p["cfg"], p["calc"]
        print(f"{pad(c['name'], 12)} {pad(dec(c['area']) + '㎡', 10, True)} {pad(c['level'], 6)} "
              f"{pad(money(r['core']), 12, True)} {pad(money(r['total']), 12, True)} "
              f"{pad(money(r['total_unit']), 10, True)} {pad(str(p['days']), 6, True)}  {r['mark']}")
        if r["mark"] != "正常":
            print(f"{'':12} {r['verdict']}")
    tot = sum(p["calc"]["total"] for p in plans)
    if len(plans) > 1:
        print(f"\n合计（{len(plans)} 套）{money(tot)} 元")
    print()
    print(f"已存：{out1}（分项预算 / 主材用量 / 付款节点）")
    dl = [p["days"] for p in plans]
    dtext = f"{min(dl)}" if min(dl) == max(dl) else f"{min(dl)}–{max(dl)}"
    print(f"      {out2}（工序排期 / 里程碑与付款，{dtext} 天）")
    print(f"      {out3}（{len(PITFALLS)} 条避坑清单）")
    print(f"\n接着看：先对「分项预算」里占比最高的三项，再拿「主材用量」去核报价单的数量。")
    return 0


def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    for mod, pkg in (("openpyxl", "openpyxl"), ("docx", "python-docx")):
        try:
            m = __import__(mod)
            v = getattr(m, "__version__", "")
            print(f"{pkg}：已装 {v}".rstrip())
        except ImportError:
            print(f"{pkg}：没装，跑 pip install -r requirements.txt")
    print("本技能自带的功能不用注册、不用 Key、不联网，装修需求表不上传。")
    print("结论：可以用。")


def main(argv=None):
    p = argparse.ArgumentParser(prog="rb.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("sample", help="造一份 3 套的装修需求表")
    c.add_argument("--out")

    c = s.add_parser("check", help="逐套检查面积、档位、户型、报价区间；不带文件则自检")
    c.add_argument("file", nargs="?")

    c = s.add_parser("budget", help="出分项预算 Excel、工序排期 Excel 和避坑清单 Word")
    c.add_argument("file")
    c.add_argument("--start", type=dt.date.fromisoformat, help="开工日期，如 2026-03-01（默认今天）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")
    c.add_argument("--manage-rate", type=float, help="管理费比例，默认按档位 8%%/9%%/10%%；写 0.09 表示 9%%")
    c.add_argument("--reserve-rate", type=float, default=0.05, help="不可预见费比例，默认 0.05")
    c.add_argument("--floor-share", type=float, default=0.45, help="地面走木地板的占比，默认 0.45")
    c.add_argument("--putty-rate", type=float, default=0.35, help="腻子按墙面每㎡多少公斤，默认 0.35")

    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "budget": cmd_budget}, argv)


if __name__ == "__main__":
    sys.exit(main())
