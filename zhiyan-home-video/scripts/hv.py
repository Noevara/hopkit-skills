"""房源视频·讲房套装：读一张房源信息表，算单价、首付、月供和三种口径的税费，排卖点顺序，
写 60 / 75 / 90 秒的讲房口播稿、逐镜拍摄表、可直接复制的字幕，再给抖音 / 视频号 / 小红书各 3 个标题，
出《讲房稿.docx》和《镜头表.xlsx》。全部本机算，不联网、不调模型、不上传房源数据。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

SPEED = 4.5                 # 口播速度：每秒 4.5 个字（约 270 字/分钟）
DEFAULT_DOWN = 30.0         # 首付比例，%
DEFAULT_RATE = 3.5          # 商贷年利率，%
DEFAULT_YEARS = 30          # 贷款年限
VAT_RATE = 0.053            # 不满二：增值税 5% + 附加约 0.3%，粗算
PIT_RATE = 0.01             # 个税核定征收 1%
STATUSES = ("满五唯一", "满二", "不满二")
CAP = 1e9
SEC_CHOICES = (60, 75, 90)

DISCLAIM = ("价格、首付、月供、税费都是按表里数字和常用口径粗算的，不是报价、不是银行批贷结果、也不是缴税凭证；"
            "实际以银行批贷、不动产登记中心和税务窗口的口径为准。")

# 表头别名：先认完全一致的，再认以别名开头的（「总层数」不会被「楼层」抢走）
ALIAS = {
    "community": ("小区", "楼盘", "小区名称", "小区名", "楼盘名称", "项目", "所在小区", "小区/楼盘"),
    "area": ("面积", "建筑面积", "建面", "面积数", "套内面积", "产权面积"),
    "layout": ("户型", "房型", "居室", "户型结构", "几室几厅"),
    "floor": ("楼层", "所在楼层", "楼层位置", "层位"),
    "floors": ("总层数", "楼层总数", "总楼层", "楼高", "总高", "总层高"),
    "total": ("总价", "售价", "报价", "挂牌价", "总价金额"),
    "unit": ("单价", "均价", "单价金额"),
    "orient": ("朝向", "方向", "朝向格局"),
    "deco": ("装修", "装修情况", "装修程度", "装修标准"),
    "year": ("建成年代", "建成年份", "建成年", "建筑年代", "房龄", "房龄年代"),
    "tax": ("税费", "满五唯一", "税费情况", "产权", "满五", "增值税情况", "税费/满五唯一"),
    "sell": ("卖点", "亮点", "优势", "核心卖点", "房源亮点", "标签"),
    "around": ("周边", "配套", "周边配套", "交通", "地段", "周边交通"),
    "view": ("看房时间", "看房", "预约看房", "看房方式", "看房安排"),
}

# 卖点规则：(优先级, 短标签, 命中词, 口播句)
POINT_RULES = [
    (1, "地铁", ("地铁", "地铁口", "近地铁", "双地铁", "地铁站", "轨交"),
     "出门就是地铁，通勤时间好算，加班晚回家也不用打车。"),
    (1, "学区", ("学区", "学位", "重点小学", "重点中学", "名校"),
     "学区在这边，孩子上学不用跨片区折腾。"),
    (1, "地段", ("地段", "市中心", "核心区", "CBD", "老城区"),
     "地段摆在这儿，下楼就是配套，上班也不远。"),
    (1, "医院", ("三甲", "医院"),
     "附近有医院，家里有老人孩子的心里踏实。"),
    (1, "公园", ("公园", "绿地", "河边", "湖景", "江景"),
     "旁边就是公园，遛娃遛狗都有地方去。"),
    (2, "南北通透", ("南北通透",),
     "南北通透，两边开窗就有对流，夏天不闷。"),
    (2, "户型方正", ("户型方正", "方正", "无浪费"),
     "户型方正，家具怎么摆都不别扭，也没有浪费的过道。"),
    (2, "采光", ("采光", "朝南", "南向", "采光好", "全明"),
     "采光好，白天基本不用开灯。"),
    (2, "明厨明卫", ("明厨明卫", "双明"),
     "厨房和卫生间都有窗，潮气散得快。"),
    (2, "得房率高", ("得房率", "赠送", "套内"),
     "得房率高，同样的钱买到更多能用的面积。"),
    (2, "电梯房", ("电梯",),
     "有电梯，老人小孩上下楼都省劲。"),
    (2, "楼层好", ("楼层", "中楼层", "高楼层", "低楼层"),
     "楼层合适，采光和隐私都照顾到了。"),
    (2, "阳台", ("阳台", "露台", "飘窗"),
     "阳台够用，晾晒和放个小桌都行。"),
    (3, "装修", ("精装", "豪装", "新装修", "装修好"),
     "装修能直接住，省一笔装修款和几个月工期。"),
    (3, "拎包入住", ("拎包入住", "带家具", "家电齐", "家电齐全"),
     "家具家电都留着，拎包就能住。"),
    (3, "家电齐全", ("家电",),
     "家电齐全，接房就能用。"),
    (4, "满五唯一", ("满五唯一", "满五", "唯一住房"),
     "满五唯一，个税和增值税都省了。"),
    (4, "满二", ("满二", "满两年", "满 2"),
     "满二，增值税免了，过户能省一笔。"),
    (4, "价格", ("低于市场价", "低价", "降价", "急售", "可谈", "性价比", "单价低", "诚意"),
     "价格是这套房最直接的优势，诚心卖，能谈。"),
]
TIER_WHERE = {1: "小区段 / 亮点段开头", 2: "户型走位段", 3: "亮点段", 4: "价格段"}
SEG_LABEL = {"钩子": "钩子", "小区": "小区", "户型": "户型走位", "亮点": "亮点",
             "价格": "价格与税费", "号召": "行动号召"}

BANNED = ("最好", "最佳", "最高", "最低", "最优", "第一", "顶级", "顶尖", "绝版", "绝无仅有",
          "独一无二", "史无前例", "空前", "全市", "全国", "抢购", "秒杀", "稳赚", "必涨",
          "保值", "增值", "包入学", "保证入学", "唯一")


# ---------- 小工具 ----------

def fmt(x, nd=0):
    try:
        return f"{float(x):,.{nd}f}"
    except (TypeError, ValueError):
        return str(x)


def f2(x):
    if x is None:
        return ""
    s = f"{float(x):,.2f}"
    return s.rstrip("0").rstrip(".") if "." in s else s


def wan(x):
    if x is None:
        return "—"
    s = f"{float(x) / 10000:,.2f}"
    return s.rstrip("0").rstrip(".") if "." in s else s


def pct(x, nd=2):
    return f"{x * 100:,.{nd}f}%"


def shorten(s, n=22):
    s = str(s or "").strip()
    return s if len(s) <= n else s[: n - 1] + "…"


def sub_brief(s, n=24):
    """把一长串「；」分隔的信息压成能当字幕的短句：取前两段，去掉结尾标点。"""
    parts = [x.strip() for x in re.split(r"[；;、，,]", str(s or "")) if x.strip()]
    out = "｜".join(parts[:2]) if parts else ""
    return out if len(out) <= n else shorten(out, n).rstrip("…")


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


# ---------- 读表 ----------

def nh(s):
    """表头归一：去括号里的单位、去空格。"""
    t = str(s or "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t)


def to_num(v):
    if v is None or v == "":
        return None
    if isinstance(v, bool):
        raise hk.UserError(f"「{v}」不是数字")
    if isinstance(v, (int, float)):
        if v != v or v in (float("inf"), float("-inf")):
            raise hk.UserError("「{}」不是有效数字".format(v))
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    if s in ("", "-", "—", "–", "无", "暂无"):
        return None
    m = re.fullmatch(r"(-?\d+(?:\.\d+)?)\s*(万|亿|元|㎡|平米|平方米|m2|平|年)?", s)
    if not m:
        raise hk.UserError(f"「{v}」不是数字（这一格要么填数，要么留空）")
    x = float(m.group(1))
    u = m.group(2)
    if u == "万":
        x *= 10000
    elif u == "亿":
        x *= 1e8
    return x


def money(v, header_wan):
    """金额统一成元。返回 (元, 是否按万元猜的)。"""
    x = to_num(v)
    if x is None:
        return None, False
    if isinstance(v, str) and re.search(r"[万亿]", v):
        return x, False                       # 单元格自己写了「万」「亿」，已经换过
    if header_wan:
        return x * 10000, False
    if abs(x) < 100000:                       # 房源表习惯写「435」= 435 万
        return x * 10000, True
    return x, False


def _grid(f):
    if f.suffix.lower() == ".csv":
        raw = f.read_bytes()
        text = None
        for enc in ("utf-8-sig", "gb18030", "utf-8"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise hk.UserError(f"{f.name} 的编码认不出，另存成 UTF-8 或 GBK 的 CSV 再试")
        return [(f.stem, [list(r) for r in csv.reader(io.StringIO(text))])]
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx；旧版 .xls 先另存为 .xlsx")
    grids = [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]
    wb.close()
    return grids


def _header(rows):
    """在前 12 行里找表头：认出至少 2 列且含面积或总价。"""
    for i, r in enumerate(rows[:12]):
        cells = [nh(c) for c in r]
        exact, pref = {}, {}
        for j, c in enumerate(cells):
            if not c:
                continue
            for k, names in ALIAS.items():
                if c in names:
                    exact.setdefault(k, j)
                elif k not in pref and any(c.startswith(n) and len(c) > len(n) for n in names):
                    pref[k] = j
        hit = dict(pref)
        hit.update(exact)
        if len(hit) >= 2 and ("area" in hit or "total" in hit):
            return i, hit
    return None, {}


def _wan_flags(rows, i, hit):
    out = {}
    r = rows[i]
    for k in ("total", "unit"):
        j = hit.get(k)
        if j is not None and j < len(r) and "万" in str(r[j] or ""):
            out[k] = True
    return out


def _tax_status(text):
    t = re.sub(r"[\s　]", "", str(text or ""))
    if not t:
        return "未知"
    if "不满二" in t or "未满二" in t or "不满两年" in t or "未满两年" in t:
        return "不满二"
    if "满五唯一" in t or ("唯一" in t and "满五" in t) or ("唯一住房" in t and "满" in t):
        return "满五唯一"
    if "满五" in t:
        return "满五唯一" if "唯一" in t else "满二"
    if "满二" in t or "满两年" in t or "满2" in t:
        return "满二"
    return "未知"


def _floor(text, total):
    t = re.sub(r"[\s　]", "", str(text or ""))
    word = next((w for w in ("低层", "中层", "高层", "底层", "顶层") if w in t), "")
    m = re.search(r"(\d+)\s*/\s*(\d+)", t)
    no = int(m.group(1)) if m else None
    tot = int(m.group(2)) if m else (int(total) if total else None)
    if no is None:
        m2 = re.search(r"(\d+)", t)
        if m2 and not word:
            no = int(m2.group(1))
    return no, tot, word


def read_listings(f):
    for title, rows in _grid(f):
        hrow, hit = _header(rows)
        if hrow is None:
            continue
        wanf = _wan_flags(rows, hrow, hit)
        out = []
        for ri, r in enumerate(rows[hrow + 1:], start=hrow + 2):
            if not any(v not in (None, "") for v in r):
                continue

            def g(k):
                j = hit.get(k)
                return r[j] if j is not None and j < len(r) else None

            def num(k, name, header_wan=False):
                """总价按「万元」猜（房源表习惯），单价只在表头写了「万」时才换算，面积不动。"""
                v = g(k)
                try:
                    if k == "total":
                        return money(v, header_wan)
                    x = to_num(v)
                    if x is not None and header_wan and not (isinstance(v, str) and re.search(r"[万亿]", v)):
                        x *= 10000
                    return x, False
                except hk.UserError as ex:
                    raise hk.UserError(f"第 {ri} 行：{name}{ex}")

            try:
                area = num("area", "面积（㎡）")[0]
                total, guessed = num("total", "总价", wanf.get("total", False))
                unit_price = num("unit", "单价", wanf.get("unit", False))[0]
            except hk.UserError:
                raise
            year_raw = g("year")
            try:
                year = int(to_num(year_raw)) if to_num(year_raw) is not None else None
                if year is not None and year < 1800:
                    year = None
            except hk.UserError:
                year = None
            tf_raw = g("floors")
            try:
                tf = int(to_num(tf_raw)) if to_num(tf_raw) is not None else None
            except hk.UserError:
                tf = None
            floor_text = str(g("floor") or "").strip()
            fn, tf2, fw = _floor(floor_text, tf)
            sell_text = str(g("sell") or "").strip()
            tags = [x for x in re.split(r"[、,，;；/\s　]+", sell_text) if x]
            tax_text = str(g("tax") or "").strip()
            rec = {
                "row": ri, "sheet": title,
                "community": str(g("community") or "").strip(),
                "area": area, "layout": str(g("layout") or "").strip(),
                "floor_text": floor_text, "floor_no": fn, "floor_word": fw,
                "total_floors": tf2 if tf2 else tf,
                "total": total, "total_guessed_wan": guessed,
                "unit_price": unit_price,
                "orient": str(g("orient") or "").strip(),
                "deco": str(g("deco") or "").strip(),
                "year": year,
                "tax": _tax_status(tax_text), "tax_text": tax_text,
                "sell_text": sell_text, "tags": tags,
                "around": str(g("around") or "").strip(),
                "view": str(g("view") or "").strip(),
            }
            out.append(rec)
        if out:
            return out
        raise hk.UserError(f"{f.name}（{title}）里只有表头、没有房源行：往下填一套房再跑")
    raise hk.UserError(
        f"{f.name} 里没认出房源表头：至少要有一列「面积」或「总价」，再加「小区」这些。"
        f"表头照 sample 造的《房源示例.xlsx》写就行，括号里的单位会自动忽略")


# ---------- 算 ----------

def monthly_payment(principal, rate_pct, years):
    """等额本息月供。"""
    if principal <= 0:
        return 0.0
    n = max(1, int(round(years * 12)))
    r = rate_pct / 100.0 / 12.0
    if r == 0:
        return principal / n
    f = (1 + r) ** n
    return principal * r * f / (f - 1)


def deed_rate(area, home=1):
    """契税：首套 140㎡ 及以下 1%、以上 1.5%；二套 1% / 2%；三套及以上 3%。"""
    if home == 1:
        return 0.01 if area <= 140 else 0.015
    if home == 2:
        return 0.01 if area <= 140 else 0.02
    return 0.03


def tax_bundle(total, area, status, home=1):
    deed = total * deed_rate(area, home)
    vat = 0.0 if status in ("满五唯一", "满二") else total * VAT_RATE
    pit = 0.0 if status == "满五唯一" else total * PIT_RATE
    return {"deed": round(deed, 2), "vat": round(vat, 2), "pit": round(pit, 2),
            "sum": round(deed + vat + pit, 2)}


def compute(p, down_pct, rate, years, home=1):
    area, total = p["area"], p["total"]
    if not area or area <= 0:
        return None, "缺面积（或面积不是正数）"
    if not total or total <= 0:
        return None, "缺总价（或总价不是正数）"
    if area > 10000:
        return None, f"面积 {fmt(area)} ㎡ 大得不像一套房，像单位写错了（万㎡？还是把总价填到面积列了）"
    if total > CAP:
        return None, f"总价 {fmt(total)} 元超过 10 亿，像单位写错了（万元要乘 10000）"
    unit = total / area
    down = total * down_pct / 100.0
    loan = max(0.0, total - down)
    monthly = monthly_payment(loan, rate, years)
    n = int(round(years * 12))
    interest = monthly * n - loan if loan > 0 else 0.0
    taxes = {st: tax_bundle(total, area, st, home) for st in STATUSES}
    status = p["tax"] if p["tax"] in STATUSES else "不满二"
    return {
        "area": area, "total": total, "unit": unit,
        "down_pct": down_pct, "down": down, "loan": loan,
        "rate": rate, "years": years, "months": n,
        "monthly": monthly, "interest": interest,
        "taxes": taxes, "status": status,
        "tax_total": taxes[status]["sum"],
        "tax_unknown": p["tax"] not in STATUSES,
    }, None


# ---------- 卖点 ----------

def _hay(p):
    return {
        "周边": p["around"],
        "卖点": p["sell_text"],
        "税费": p["tax_text"],
        "装修": p["deco"],
        "户型": p["layout"],
        "朝向": p["orient"],
    }


def _evidence(p, kws):
    hay = _hay(p)
    for where in ("周边", "卖点", "税费", "装修", "朝向", "户型"):
        txt = hay.get(where) or ""
        for kw in kws:
            if kw and kw in txt:
                return f"表里{where}栏写「{shorten(txt, 24)}」"
    return f"表里只写了「{kws[0]}」这个标签，没写具体信息——拍之前补一句"


def rank_points(p, c):
    """按 地段/学区/地铁 > 户型/采光/楼层 > 装修/家电 > 价格 排序，给一句话卖点 + 支撑证据。

    税费两档按「税费」栏的实际状态判断，不做子串匹配——「不满二」里也有「满二」三个字。
    """
    text = "，".join([p["sell_text"], p["deco"], p["around"], p["layout"], p["orient"]])
    picked, seen = [], set()
    for tier, short, kws, say in POINT_RULES:
        if short in seen:
            continue
        if short in ("满五唯一", "满二"):
            hit = p["tax"] == short
        else:
            hit = any(kw and kw in text for kw in kws)
        if hit:
            picked.append({"tier": tier, "short": short, "say": say,
                           "title": f"{short}：{say.rstrip('。')}",
                           "ev": _evidence(p, kws),
                           "where": TIER_WHERE[tier]})
            seen.add(short)

    if not picked:  # 表里没写卖点，就从字段里推，推什么写清楚
        if p["tax"] == "满五唯一":
            picked.append({"tier": 4, "short": "满五唯一", "say": "满五唯一，个税和增值税都省了。",
                           "title": "满五唯一：个税和增值税都省了", "ev": "表里税费栏写「满五唯一」",
                           "where": TIER_WHERE[4]})
        if any(k in (p["orient"] or "") for k in ("南", "东南", "西南")):
            picked.append({"tier": 2, "short": "采光", "say": "朝南，采光好，白天基本不用开灯。",
                           "title": "采光：朝南，白天基本不用开灯", "ev": f"表里朝向栏写「{p['orient']}」",
                           "where": TIER_WHERE[2]})
        if p["total_floors"] and p["total_floors"] <= 6:
            picked.append({"tier": 2, "short": "楼层好", "say": "楼层不高，上下楼不依赖电梯。",
                           "title": "楼层：楼层不多，上下楼方便", "ev": f"表里总层数写 {p['total_floors']} 层",
                           "where": TIER_WHERE[2]})
    picked.sort(key=lambda x: (x["tier"], POINT_RULES.index(
        next(r for r in POINT_RULES if r[1] == x["short"])) if any(r[1] == x["short"] for r in POINT_RULES) else 99))
    return picked


# ---------- 口播稿 ----------

def est_secs(t):
    n = len(re.sub(r"\s", "", t))
    return max(1.0, round(n / SPEED * 2) / 2)


def layout_say(layout):
    m = re.match(r"(\d)\s*室\s*(\d)\s*厅", layout or "")
    if m:
        return f"{m.group(1)} 室 {m.group(2)} 厅"
    return layout or "两居"


def build_script(p, c, pts, target):
    comm = p["community"] or "这套房"
    a = f2(c["area"])
    w = wan(c["total"])
    lay = layout_say(p["layout"])
    orient = p["orient"]          # 没写就别说朝向，别替房东编一个
    tf = p["total_floors"]

    def mk(seg, text, sub, tier=60, opt=False):
        return {"seg": seg, "text": text, "sub": sub, "tier": tier, "opt": opt,
                "secs": est_secs(text)}

    items = []
    # 钩子
    items.append(mk("钩子", f"总价 {w} 万，在{comm}，能买到一套 {a} 平 {lay}，今天带你看实物。",
                    f"{comm}｜{a}㎡ {lay}｜总价{w}万"))

    # 小区
    parts = [f"小区是{comm}"]
    if p["year"]:
        parts.append(f"{p['year']} 年建成")
    if tf:
        parts.append(f"一共 {tf} 层")
    items.append(mk("小区", "，".join(parts) + "。",
                    f"{comm}" + (f"｜{p['year']}年" if p["year"] else "")))
    if p["around"]:
        items.append(mk("小区", f"周边{p['around']}。", sub_brief(p["around"], 22), 75, opt=True))

    # 户型走位（这是最容易砍的一段，短版优先保留前两句）
    hs = [
        (f"进门是客厅，{orient}向的窗，白天基本不用开灯。" if orient
         else "进门是客厅，窗户不小，白天基本不用开灯。",
         f"客厅｜{orient}向" if orient else "客厅", 60, True),
        (f"户型是 {lay}，一条走廊串起来，动静分得开。", f"户型｜{lay}", 60, True),
        ("主卧放一张双人床加两个衣柜，剩下的过道也够走。", "主卧", 60, True),
        ("次卧做儿童房或者书房都行，窗户不小。", "次卧", 75, True),
        ("厨房和卫生间在另一头，做饭的味道进不了客厅。", "厨房｜卫生间", 75, True),
        ("阳台在客厅外面，晾晒、放个小桌都够用。", "阳台", 90, True),
    ]
    for text, sub, tier, opt in hs:
        items.append(mk("户型", text, sub, tier, opt))

    # 亮点（按卖点排序）
    for i, pt in enumerate(pts[:4]):
        items.append(mk("亮点", pt["say"], pt["short"], 60 if i < 2 else (75 if i == 2 else 90), i >= 2))

    # 价格与税费（这一段不砍：价格和税费是买家最关心的）
    items.append(mk("价格", f"总价 {w} 万，单价 {fmt(c['unit'])} 元一平。",
                    f"总价{w}万｜单价{fmt(c['unit'])}元/㎡", 60))
    items.append(mk("价格", f"首付 {f2(c['down_pct'])}% 大概 {wan(c['down'])} 万，贷款 {wan(c['loan'])} 万，"
                           f"{c['years']} 年月供约 {fmt(c['monthly'])} 元。",
                    f"首付{wan(c['down'])}万｜月供{fmt(c['monthly'])}元", 60))
    items.append(mk("价格", f"税费按{c['status']}算大约 {wan(c['tax_total'])} 万，以过户时的实际票据为准。",
                    f"税费约{wan(c['tax_total'])}万（{c['status']}）", 60))

    # 行动号召
    view = p["view"] or "表里没写，拍之前定一个"
    items.append(mk("号召", f"看房时间：{view}；想看的私信我，我把户型和税费明细发你。",
                    "看房：" + (view.split("，")[0] if view else "私信约"), 60))
    items.append(mk("号召", "评论区扣 1，约好时间我在小区门口等你。", "评论区扣 1", 90, True))

    chosen = [it for it in items if it["tier"] <= target]
    dropped = [it for it in items if it["tier"] > target]
    total = sum(it["secs"] for it in chosen)
    while total > target + 2.5:
        cand = [it for it in chosen if it["opt"]]
        if not cand:
            break
        it = cand[-1]
        chosen.remove(it)
        dropped.append(it)
        total -= it["secs"]
    # 砍多了再挑一句补回来，尽量贴着目标秒数
    while True:
        best, bestd = None, None
        for it in dropped:
            nt = total + it["secs"]
            if nt <= target + 2.5 and abs(nt - target) < abs(total - target) - 0.01:
                if best is None or abs(nt - target) < bestd:
                    best, bestd = it, abs(nt - target)
        if best is None:
            break
        dropped.remove(best)
        chosen.append(best)
        total += best["secs"]

    order = ["钩子", "小区", "户型", "亮点", "价格", "号召"]
    segs = []
    for s in order:
        ls = [it for it in chosen if it["seg"] == s]
        if ls:
            segs.append({"seg": s, "lines": ls})

    diff = total - target
    if abs(diff) <= 3:
        hint = f"合计 {total:g} 秒，和目标 {target} 秒对得上（差 {diff:+.1f} 秒）。"
    elif diff > 0:
        hint = (f"合计 {total:g} 秒，比目标 {target} 秒多 {diff:.1f} 秒：念的时候把「亮点」段说紧一点，"
                f"或把「户型」段最后一句砍掉。")
    else:
        hint = (f"合计 {total:g} 秒，比目标 {target} 秒少 {-diff:.1f} 秒：在「亮点」段补一句卖点，"
                f"或者每句之间多停半秒。")
    return segs, total, hint


# ---------- 镜头 ----------

SHOT_STYLE = {
    "钩子": ("中景", "站在小区门口，机器平视，人退后一步把门头带进画面", "开场：报小区、面积、户型、总价，背景带小区门头",
             "轻快钢琴或 lo-fi，BPM 90–110，比人声低 12 dB"),
    "小区": ("全景", "从小区大门外往里走，或楼栋正面斜 45°", "外立面、门禁、单元门、绿化、停车位，3–4 个空镜，每个 1–2 秒",
             "同一首铺底，音量压到人声之下"),
    "户型": ("全景→中景", "站在门口，机身贴墙，45° 往里推，走一步换一个房间", "从门口 45° 往里推，把房间关系拍全",
             "轻钢琴，走位时不断句"),
    "亮点": ("特写", "对着卖点对应的位置，用 1x 别用广角", "对着卖点对应的位置拍特写，别用广角",
             "同一首不换歌，特写时再压低一点"),
    "价格": ("中景", "站在客厅最亮的地方，背后留一个房间做景深", "中景：报总价和单价，画面带到窗外",
             "报数字那一句把 BGM 压到 -18 dB"),
    "号召": ("近景", "小区门口或楼下，机器略低", "近景：看镜头说完停 1 秒，别急着关机器",
             "收尾，最后一个字说完留 0.5 秒再停"),
}

ROOM_SHOT = ["客厅：从门口 45° 往里推，带到窗",
             "全景：站在客厅一角，把户型关系拍全",
             "主卧：从门口拍床和衣柜，别贴墙",
             "次卧：拍窗户和柜体",
             "厨房、卫生间：开门先拍窗，再拍台面",
             "阳台：拍栏杆外的景，2 秒空镜"]
OUT_SHOT = {
    "地铁": "站口/站牌：站外远景，别拍到路人和门牌",
    "学区": "学校门口：只拍校门和路牌，别拍学生",
    "地段": "从楼栋窗口拍街区全景，或小区外的主干道",
    "公园": "公园入口或楼下绿化，2 秒空镜",
    "医院": "医院外景，远景，别拍到门口的人",
}


def build_shots(segs, p):
    shots, n = [], 0
    for s in segs:
        for k, ln in enumerate(s["lines"]):
            n += 1
            view, cam, what, bgm = SHOT_STYLE[s["seg"]]
            if s["seg"] == "小区":
                what = ("外立面、门禁、单元门、绿化、停车位，3–4 个空镜，每个 1–2 秒" if k == 0
                        else "沿路边走边拍：地铁口、学校、超市，别拍人脸")
                if k > 0:
                    cam = "手持稳定器边走边拍，别倒退着走"
            elif s["seg"] == "户型":
                what = ROOM_SHOT[k % len(ROOM_SHOT)]
            elif s["seg"] == "亮点":
                if ln["sub"] in OUT_SHOT:
                    view, what = "全景", OUT_SHOT[ln["sub"]]
                    cam = "机位在屋外或楼下，人不出镜"
                else:
                    what = f"特写：对着「{ln['sub']}」对应的位置，别用广角"
            elif s["seg"] == "价格" and k > 0:
                what = "中景：说数字时看镜头，画面带到窗外"
            elif s["seg"] == "号召" and k > 0:
                what = "中景：说完把门带上，收尾镜头"
            shots.append({"no": n, "seg": s["seg"], "view": view, "cam": cam,
                          "what": what, "secs": ln["secs"], "sub": ln["sub"], "bgm": bgm})
    return shots


# ---------- 标题 ----------

def region_of(p, city=""):
    if city:
        return city
    for txt in (p["community"], p["around"]):
        m = re.search(r"([一-龥]{2,4}(?:市|区|县))", txt or "")
        if m:
            return m.group(1)
    return ""


def title_guard(t):
    s = str(t).replace("满五唯一", "")
    for b in BANNED:
        if b in s:
            return f"「{b}」"
    m = re.search(r"最[一-龥]{0,3}", s)
    return f"「{m.group(0)}」" if m else None


def make_titles(p, c, pts, region):
    comm = p["community"] or "这套房"
    a = f2(c["area"])
    lay = layout_say(p["layout"])
    w = wan(c["total"])
    down = wan(c["down"])
    top = pts[0]["short"] if pts else "户型方正"
    tax = "满五唯一" if c["status"] == "满五唯一" else ("满二" if c["status"] == "满二" else "税费按实际")
    area_word = region or comm
    head = comm if (not region or comm.startswith(region)) else region + comm
    ow = p["orient"] or ""
    if ow and not ow.endswith(("向", "通透")):
        ow += "向"
    return {
        "抖音": [
            f"{head}，{a}㎡ {lay}，总价{w}万，{top}，看完再决定",
            f"{a}㎡ {lay}｜总价{w}万｜{comm}｜{tax}",
            f"总价{w}万，{area_word}这套{a}㎡ {lay}，{top}",
        ],
        "视频号": [
            f"{comm}实拍：{a}㎡ {lay}，总价{w}万，{top}",
            f"{a}㎡ {lay}，{ow}，总价{w}万｜{area_word}" if ow else f"{a}㎡ {lay}，总价{w}万｜{area_word}",
            f"{head} {a}㎡ {lay}，{tax}，总价{w}万",
        ],
        "小红书": [
            f"{area_word}买房｜{comm} {a}㎡ {lay}，总价{w}万",
            f"{a}㎡ {lay}｜{top}｜首付约{down}万",
            f"{comm}这套{a}㎡，{top}，总价{w}万",
        ],
    }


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

    def table(self, head, rows, widths, size=9):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                if j >= len(widths):
                    continue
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


def write_docx(out, p, c, pts, segs, total, target, hint, titles, region):
    d = Doc()
    d.p("房源讲房稿", 20, "黑体", True, center=True, after=2)
    d.p(f"{p['community'] or '房源'}｜{f2(c['area'])} ㎡ {p['layout'] or ''}｜总价 {wan(c['total'])} 万"
        f"｜目标 {target} 秒｜本机生成，不联网", 9.5, color=(110, 110, 110), center=True, after=10)

    d.h("一、房源快照")
    rows = [
        ["小区", p["community"] or "（空）", "开场第一句就报小区名，别念错字"],
        ["面积", f"{f2(p['area'])} ㎡", "报建筑面积；要说套内，先跟房东确认过"],
        ["户型", p["layout"] or "（空）", f"念成「{layout_say(p['layout'])}」，别念成数字串"],
        ["楼层", (f"第 {p['floor_no']} 层（共 {p['total_floors']} 层）" if p["floor_no"] and p["total_floors"]
                  else (p["floor_text"] or "（空）")),
         "报具体层号；只写「中层」的话，视频里说了等于没说"],
        ["朝向", p["orient"] or "（空）", "和镜头里的窗对得上，别把北向说成南向"],
        ["装修", p["deco"] or "（空）", "和画面一致；毛坯别说成精装，镜头一扫就露馅"],
        ["建成年代", str(p["year"]) + " 年" if p["year"] else "（空）", "老房子顺带说一句贷款年限可能受影响"],
        ["税费", p["tax_text"] or "（空）", f"按「{c['status']}」口径算，结尾补一句「以实际票据为准」"],
        ["周边", p["around"] or "（空）", "地铁说步行几分钟，别说「几分钟车程」"],
        ["看房时间", p["view"] or "（空）", "说清楚哪天、几点，比「随时」有用"],
    ]
    d.table(["项目", "表里写的", "讲的时候注意"], rows, [2.6, 6.4, 7.0], 9)
    if c["tax_unknown"]:
        d.p("税费一栏没写清满五 / 满二 / 不满二，价格段按最不利的「不满二」估，拍之前务必问清产证时间。",
            10, bold=True, color=(176, 32, 32))

    d.h("二、价格怎么算")
    d.table(["项目", "数", "怎么算的"], [
        ["总价", f"{fmt(c['total'])} 元（{wan(c['total'])} 万）", "表里填的总价"],
        ["建筑面积", f"{f2(c['area'])} ㎡", "表里填的面积"],
        ["单价", f"{fmt(c['unit'])} 元/㎡", "总价 ÷ 面积"],
        ["首付", f"{fmt(c['down'])} 元（{wan(c['down'])} 万）", f"总价 × {f2(c['down_pct'])}%"],
        ["贷款", f"{fmt(c['loan'])} 元（{wan(c['loan'])} 万）", "总价 − 首付"],
        ["月供", f"{fmt(c['monthly'])} 元/月",
         "全款，没有月供" if c["loan"] <= 0 else f"等额本息，年利率 {c['rate']}%，{c['years']} 年（{c['months']} 期）"],
        ["利息总额", f"{fmt(c['interest'])} 元（{wan(c['interest'])} 万）", "月供 × 期数 − 贷款"],
    ], [3.0, 6.0, 7.0])
    d.hint("月供 = 贷款 × 月利率 × (1 + 月利率)^期数 ÷ ((1 + 月利率)^期数 − 1)，月利率 = 年利率 ÷ 12；"
           "等额本金月供逐月递减，这里按等额本息算，实际以银行批贷为准。")

    d.h("三、税费三种口径")
    rows = []
    for st in STATUSES:
        t = c["taxes"][st]
        rows.append([st + ("（本套）" if st == c["status"] else ""),
                     fmt(t["deed"]), fmt(t["vat"]), fmt(t["pit"]), fmt(t["sum"]), pct(t["sum"] / c["total"])])
    d.table(["口径", "契税", "增值税及附加", "个税", "合计", "占总价"], rows,
            [3.6, 2.7, 3.0, 2.7, 2.7, 1.5], 9)
    d.p("契税：首套 140 ㎡ 及以下 1%、以上 1.5%；二套 1% / 2%；三套及以上 3%，本套按首套算。", 9.5, after=2)
    d.p("增值税及附加：满二（含）以上免；不满二按 5.3% 全额粗算（增值税 5% + 附加约 0.3%）。", 9.5, after=2)
    d.p("个税：满五唯一免；其余按 1% 核定粗算，实际可能按差额 20%，两种口径各地不同。", 9.5, after=2)
    d.hint("三种口径都是以总价为基数粗算，不含中介费、评估费、登记费；实际以税务窗口核定为准。")

    d.h("四、卖点排序")
    if pts:
        rows = [[str(i + 1), f"{pt['tier']} 档", pt["title"], pt["ev"], pt["where"]]
                for i, pt in enumerate(pts)]
        d.table(["序", "优先级", "一句话卖点", "支撑证据", "放在哪"], rows, [1.0, 1.6, 6.2, 5.4, 2.8], 9)
        d.hint("1 档：地段 / 学区 / 地铁；2 档：户型 / 采光 / 楼层；3 档：装修 / 家电；4 档：价格。"
               "拍的时候按这个顺序说，前面先给最硬的。")
    else:
        d.p("表里没写卖点，周边、税费也没提供能用的信息，这一版只按面积、户型、价格说话。"
            "补一列「卖点」再跑一次，稿子会具体很多。")

    d.h("五、口播稿")
    rows, t = [], 0.0
    for s in segs:
        for ln in s["lines"]:
            t += ln["secs"]
            rows.append([SEG_LABEL[s["seg"]], ln["text"], f"{ln['secs']:g}"])
    d.table(["段落", "台词（照着念，标点处停顿）", "秒"], rows, [2.9, 10.9, 1.6], 9)
    d.p(hint, 10.5, bold=True)
    d.hint(f"秒数是按每秒 {SPEED:g} 个字（约 270 字/分钟）估的；念快了少两秒、念慢了多两秒都正常，"
           "正式拍之前掐表读一遍。")

    d.h("六、平台标题")
    rows = [[pf, t_, str(len(t_))] for pf, ts in titles.items() for t_ in ts]
    d.table(["平台", "标题（可直接复制）", "字数"], rows, [2.2, 12.6, 1.6], 9)
    d.hint("标题只写表里有的事实：小区、面积、户型、总价、税费状态。不写「最好」「第一」「绝版」这类极限词，"
           "学区、地铁这类信息按实际核实后再说。")

    d.h("七、开拍前 6 条")
    for i, line in enumerate([
        "先跑一遍 check：单价和总价、楼层和总层数、装修前后对不上的，先改表，别到镜头前才发现。",
        "镜头从门口开始，一个房间一个镜号，走位跟着镜头表走，别来回折返。",
        "每个房间先拍 2 秒空镜再说话，后期好剪；横屏竖屏各拍一条备用。",
        "报数字（总价、单价、首付、月供）时看镜头，语速放慢，数字后面停半秒。",
        "字幕照「字幕」那一列直接贴，别现场改；改了口播稿和字幕就对不上了。",
        "税费、学区、地铁距离这三类话，结尾都补一句「以实际为准」，别打包票。",
    ], 1):
        d.p(f"{i}. {line}", 10, after=3)

    d.h("八、口径和免责")
    d.p("首付比例、贷款利率、贷款年限都可以用参数改（默认 30%、3.5%、30 年），改完月供会跟着变。", after=3)
    d.p(DISCLAIM, 9.5, color=(120, 120, 120))
    d.save(out)


# ---------- Excel ----------

def write_xlsx(out, p, c, pts, segs, shots, titles, region):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter as col

    wb = Workbook()
    ws = wb.active
    ws.title = "镜头表"
    ws["A1"] = f"讲房镜头表｜{p['community']}｜{f2(c['area'])} ㎡ {p['layout']}"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = "按镜号顺序拍；字幕一列直接复制到剪辑软件的字幕轨"
    ws["A2"].font = Font(size=9, color="787878")
    head = ["镜号", "景别", "机位/走位", "拍什么", "时长（秒）", "字幕（可复制）", "BGM 提示"]
    for j, h in enumerate(head, 1):
        cx = ws.cell(3, j, h)
        cx.font = Font(bold=True)
        cx.fill = PatternFill("solid", fgColor="DCE6F1")
        cx.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, s in enumerate(shots, 4):
        vals = [s["no"], s["view"], s["cam"], s["what"], s["secs"], s["sub"], s["bgm"]]
        for j, v in enumerate(vals, 1):
            cx = ws.cell(i, j, v)
            cx.alignment = Alignment(vertical="top", wrap_text=j in (3, 4, 6, 7))
            if j == 5:
                cx.number_format = "0.0"
    r = 4 + len(shots)
    ws.cell(r, 1, "合计").font = Font(bold=True)
    ws.cell(r, 5, round(sum(s["secs"] for s in shots), 1)).number_format = "0.0"
    ws.cell(r, 4, f"{len(shots)} 个镜头")
    for j, w in enumerate([6, 10, 26, 34, 10, 30, 28], 1):
        ws.column_dimensions[col(j)].width = w
    ws.freeze_panes = "A4"
    ws.row_dimensions[3].height = 28

    ws2 = wb.create_sheet("口播稿")
    h2 = ["段号", "段落", "台词", "预计秒数", "累计秒数", "字幕"]
    for j, h in enumerate(h2, 1):
        cx = ws2.cell(1, j, h)
        cx.font = Font(bold=True)
        cx.fill = PatternFill("solid", fgColor="E2EFDA")
        cx.alignment = Alignment(horizontal="center")
    t, row = 0.0, 2
    for si, s in enumerate(segs, 1):
        for k, ln in enumerate(s["lines"]):
            t += ln["secs"]
            vals = [si if k == 0 else "", SEG_LABEL[s["seg"]] if k == 0 else "",
                    ln["text"], ln["secs"], round(t, 1), ln["sub"]]
            for j, v in enumerate(vals, 1):
                cx = ws2.cell(row, j, v)
                cx.alignment = Alignment(vertical="top", wrap_text=j in (3, 6))
                if j in (4, 5):
                    cx.number_format = "0.0"
            row += 1
    for j, w in enumerate([7, 9, 62, 11, 11, 28], 1):
        ws2.column_dimensions[col(j)].width = w
    ws2.freeze_panes = "A2"

    ws3 = wb.create_sheet("房源数据")
    h3 = ["字段", "表里写的", "算出来的", "口径"]
    for j, h in enumerate(h3, 1):
        cx = ws3.cell(1, j, h)
        cx.font = Font(bold=True)
        cx.fill = PatternFill("solid", fgColor="FFF2CC")
        cx.alignment = Alignment(horizontal="center")
    rows3 = [
        ["小区", p["community"], "", "开场报小区名"],
        ["面积", f2(p["area"]), f"{f2(c['area'])} ㎡", "建筑面积"],
        ["户型", p["layout"], layout_say(p["layout"]), "口播念法"],
        ["楼层", p["floor_text"], f"第 {p['floor_no']} 层（共 {p['total_floors']} 层）" if p["floor_no"] and p["total_floors"] else (p["floor_text"] or ""), "层号 / 总层数"],
        ["朝向", p["orient"], "", "和画面一致"],
        ["装修", p["deco"], "", "和画面一致"],
        ["建成年代", str(p["year"] or ""), "", "产证时间另算"],
        ["税费", p["tax_text"], c["status"], "满五唯一 / 满二 / 不满二"],
        ["总价", f"{fmt(p['total'])}（{wan(p['total'])} 万）", f"{fmt(c['total'])} 元", "统一换成元"],
        ["单价", f"{fmt(p['unit_price'])}" if p["unit_price"] else "（空）", f"{fmt(c['unit'])} 元/㎡", "总价 ÷ 面积"],
        ["首付", "", f"{fmt(c['down'])} 元（{f2(c['down_pct'])}%）", "总价 × 首付比例"],
        ["贷款", "", f"{fmt(c['loan'])} 元", "总价 − 首付"],
        ["月供", "", f"{fmt(c['monthly'])} 元/月", f"等额本息 {c['rate']}% / {c['years']} 年"],
        ["税费合计", "", f"{fmt(c['tax_total'])} 元（{wan(c['tax_total'])} 万）", f"按 {c['status']} 口径"],
        ["周边", p["around"], "", "地铁说步行时间"],
        ["看房时间", p["view"], "", "说清楚哪天几点"],
    ]
    for i, r in enumerate(rows3, 2):
        for j, v in enumerate(r, 1):
            ws3.cell(i, j, v).alignment = Alignment(vertical="top", wrap_text=True)
    for j, w in enumerate([14, 34, 30, 28], 1):
        ws3.column_dimensions[col(j)].width = w

    ws4 = wb.create_sheet("平台标题")
    h4 = ["平台", "标题", "字数", "卖点词", "地域词"]
    for j, h in enumerate(h4, 1):
        cx = ws4.cell(1, j, h)
        cx.font = Font(bold=True)
        cx.fill = PatternFill("solid", fgColor="FCE4D6")
        cx.alignment = Alignment(horizontal="center")
    top = pts[0]["short"] if pts else ""
    i = 2
    for pf, ts in titles.items():
        for t_ in ts:
            for j, v in enumerate([pf, t_, len(t_), top, region], 1):
                ws4.cell(i, j, v).alignment = Alignment(vertical="top", wrap_text=j == 2)
            i += 1
    for j, w in enumerate([10, 58, 8, 12, 12], 1):
        ws4.column_dimensions[col(j)].width = w

    ws5 = wb.create_sheet("拍摄清单")
    for j, h in enumerate(["序号", "事项", "为什么"], 1):
        cx = ws5.cell(1, j, h)
        cx.font = Font(bold=True)
        cx.fill = PatternFill("solid", fgColor="E2EFDA")
        cx.alignment = Alignment(horizontal="center")
    for i, (a_, b_) in enumerate([
        ("手机 + 稳定器，广角别开，用 1x", "广角拉变形，房子显得空，客户到现场会觉得被坑"),
        ("领夹麦或手机外接麦", "小区里风噪大，机内麦基本没法用"),
        ("补光：过道、卫生间带一个小灯", "老房子暗，暗段剪不掉"),
        ("先拍空镜再说话", "后期加字幕、加转场要靠空镜"),
        ("每个房间拍一条完整的，别切碎", "切碎了剪辑时对不上口播"),
        ("结尾拍关门、走出单元门", "收尾镜头，视频更像成品"),
    ], 2):
        ws5.cell(i, 1, i - 1)
        ws5.cell(i, 2, a_).alignment = Alignment(wrap_text=True, vertical="top")
        ws5.cell(i, 3, b_).alignment = Alignment(wrap_text=True, vertical="top")
    for j, w in enumerate([6, 40, 52], 1):
        ws5.column_dimensions[col(j)].width = w
    wb.save(str(out))


# ---------- 校验 ----------

def validate_opts(a):
    if a.seconds not in SEC_CHOICES:
        raise hk.UserError(f"--seconds 只支持 {' / '.join(str(s) for s in SEC_CHOICES)} 秒三档，现在填的是 {a.seconds}；"
                           f"按 60 秒发抖音、75 秒发视频号、90 秒发小红书的最常见")
    if not (0 <= a.down <= 100):
        raise hk.UserError(f"--down 是首付比例（%），要在 0–100 之间，现在填的是 {a.down:g}")
    if not (0 <= a.rate <= 24):
        raise hk.UserError(f"--rate 是年利率（%），要在 0–24 之间，现在填的是 {a.rate:g}")
    if not (1 <= a.years <= 30):
        raise hk.UserError(f"--years 是贷款年限，要在 1–30 年之间，现在填的是 {a.years}")
    if a.home not in (1, 2, 3):
        raise hk.UserError(f"--home 是第几套（1 首套、2 二套、3 三套及以上），现在填的是 {a.home}")


# ---------- 命令 ----------

def cmd_plan(a):
    validate_opts(a)
    if not a.file:
        raise hk.UserError("请给一个房源表：hv.py plan 房源示例.xlsx（没有表先跑 sample 造一份）")
    f = hk.need_file(a.file, ".xlsx", ".csv")
    listings = read_listings(f)
    if not listings:
        raise hk.UserError(f"{f.name} 里没有读到房源行")
    if not (1 <= a.pick <= len(listings)):
        raise hk.UserError(f"表里有 {len(listings)} 套，--pick 只能填 1–{len(listings)}")

    p = listings[a.pick - 1]
    c, why = compute(p, a.down, a.rate, a.years, a.home)
    if c is None:
        raise hk.UserError(f"第 {a.pick} 套（{p['community'] or '没写小区'}）{why}，先把表补全再出稿")

    pts = rank_points(p, c)
    region = region_of(p, a.city)
    segs, total, hint = build_script(p, c, pts, a.seconds)
    shots = build_shots(segs, p)
    titles = make_titles(p, c, pts, region)
    bad_titles = [(t_, title_guard(t_)) for ts in titles.values() for t_ in ts if title_guard(t_)]

    print("房源视频·讲房套装（本机生成，不联网、不上传）\n")
    print(f"读表：{f.name}，共 {len(listings)} 套，这次出第 {a.pick} 套")
    for i, q in enumerate(listings, 1):
        mark = "→" if i == a.pick else " "
        print(f" {mark} {i}. {q['community'] or '（没写小区）'}｜{f2(q['area']) or '?'} ㎡｜"
              f"{q['layout'] or '?'}｜{wan(q['total']) if q['total'] else '?'} 万")
    if p["total_guessed_wan"]:
        print("  （总价按「万元」解读：表里写的是 " + fmt(p["total"] / 10000) + "，没写单位）")

    print("\n【价格】")
    print(f"  总价 {fmt(c['total'])} 元（{wan(c['total'])} 万）　面积 {f2(c['area'])} ㎡　"
          f"单价 {fmt(c['unit'])} 元/㎡")
    print(f"  首付 {f2(c['down_pct'])}% = {fmt(c['down'])} 元（{wan(c['down'])} 万）　"
          f"贷款 {fmt(c['loan'])} 元（{wan(c['loan'])} 万）")
    if c["loan"] <= 0:
        print("  月供 0 元（首付 100%，全款，没有贷款）")
    else:
        print(f"  月供 {fmt(c['monthly'])} 元（等额本息，年利率 {c['rate']}%，{c['years']} 年，共 {c['months']} 期）")
    print(f"  利息合计 {fmt(c['interest'])} 元（{wan(c['interest'])} 万）")

    print("\n【税费三口径】")
    widths = [10, 12, 13, 11, 12, 9]
    head_row(["口径", "契税", "增值税及附加", "个税", "合计", "占总价"], widths)
    for st in STATUSES:
        t = c["taxes"][st]
        row_out([st, fmt(t["deed"]), fmt(t["vat"]), fmt(t["pit"]), fmt(t["sum"]),
                 pct(t["sum"] / c["total"], 1)], widths, [0, 1, 1, 1, 1, 1])
    print(f"  表里税费写的是「{p['tax_text'] or '空'}」，按「{c['status']}」这一档算"
          + ("（没写清，按最不利的一档估）" if c["tax_unknown"] else ""))

    print("\n【卖点排序】")
    if not pts:
        print("  （表里没写卖点，周边也没填，稿子只按面积、户型和价格说话）")
    for i, pt in enumerate(pts[:5], 1):
        print(f"  {i}. [{pt['tier']} 档] {pt['title']}")
        print(f"     证据：{pt['ev']}")

    print(f"\n【口播稿 {a.seconds} 秒】")
    t = 0.0
    for s in segs:
        print(f"  — {SEG_LABEL[s['seg']]} —")
        for ln in s["lines"]:
            t += ln["secs"]
            print(f"    {ln['secs']:>4.1f}s  {ln['text']}")
    print(f"  合计 {t:g} 秒　{hint}")

    print(f"\n【镜头表】{len(shots)} 个镜头，合计 {sum(s['secs'] for s in shots):g} 秒")

    print("\n【平台标题】")
    for pf, ts in titles.items():
        print(f"  {pf}")
        for t_ in ts:
            print(f"    · {t_}（{len(t_)} 字）")
    if bad_titles:
        print(f"  ⚠ 有 {len(bad_titles)} 条标题出现极限词，逐条改掉再发")
    else:
        print("  已过极限词检查（不写「最好」「第一」「绝版」这类词）")

    d = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_d = hk.new_path(d / "讲房稿.docx")
    out_x = hk.new_path(d / "镜头表.xlsx")
    write_docx(out_d, p, c, pts, segs, total, a.seconds, hint, titles, region)
    write_xlsx(out_x, p, c, pts, segs, shots, titles, region)
    print(f"\n已存：{out_d}")
    print(f"已存：{out_x}")
    print("（" + DISCLAIM + "）")
    return 0


def inspect(p):
    """一套房的问题清单：(标记, 说明)。"""
    out = []
    area, total = p["area"], p["total"]
    if area is None or area <= 0:
        out.append(("✘", "面积没填或不是正数，单价、税费都算不了——补建筑面积（㎡）"))
    if total is None or total <= 0:
        out.append(("✘", "总价没填或不是正数——补总价（单位写清是元还是万元）"))
    if area and area > 10000:
        out.append(("⚠", f"面积写的是 {fmt(area)} ㎡，大得不像一套房——核对单位，或是不是把总价填到面积列了"))
    if total and total > CAP:
        out.append(("⚠", f"总价写的是 {fmt(total)} 元，超过 10 亿——写在「万元」列里的数要乘 10000，别重复乘"))

    if area and area > 0 and total and total > 0:
        calc = area * p["unit_price"] if p["unit_price"] else None
        if calc:
            diff = total - calc
            if abs(diff) > max(total * 0.01, 10000):
                out.append(("⚠", f"单价和总价对不上：一处总价写 {wan(total)} 万，另一处单价 {fmt(p['unit_price'])} 元/㎡ × "
                                 f"面积 {f2(area)} ㎡ = {wan(calc)} 万，差 {wan(abs(diff))} 万（{pct(abs(diff) / total, 1)}）"))
            else:
                out.append(("·", f"单价对得上：{fmt(p['unit_price'])} × {f2(area)} = {wan(calc)} 万，总价 {wan(total)} 万"))
        else:
            out.append(("·", f"表里没填单价，按总价 ÷ 面积算出 {fmt(total / area)} 元/㎡"))
        out.append(("·", f"单价 {fmt(total / area)} 元/㎡，首付 30% 约 {wan(total * 0.3)} 万，"
                         f"30 年月供约 {fmt(monthly_payment(total * 0.7, DEFAULT_RATE, DEFAULT_YEARS))} 元"))

    fn, tf, fw = p["floor_no"], p["total_floors"], p["floor_word"]
    if fn and tf and fn > tf:
        out.append(("✘", f"楼层超过总层数：一处写第 {fn} 层，另一处总层数写 {tf} 层"))
    elif fw and tf:
        if tf <= 6:
            out.append(("⚠", f"楼层说不清：一处写「{p['floor_text']}」，另一处总层数写 {tf} 层——"
                             f"{tf} 层楼里的「{fw}」到底指几层没人知道，视频里要报具体层号"))
        else:
            out.append(("·", f"楼层写「{p['floor_text']}」，总层数 {tf} 层，够用；能补具体层号更好"))

    deco, sell = p["deco"], p["sell_text"]
    jing = [k for k in ("精装", "豪装", "新装修") if k in deco or k in sell]
    mao = [k for k in ("毛坯", "清水") if k in deco or k in sell]
    if jing and mao:
        where_j = "装修栏" if any(k in deco for k in ("精装", "豪装", "新装修")) else "卖点栏"
        where_m = "装修栏" if any(k in deco for k in ("毛坯", "清水")) else "卖点栏"
        out.append(("⚠", f"装修前后矛盾：一处写「{jing[0]}」（{where_j}），另一处写「{mao[0]}」（{where_m}）——"
                         f"镜头一扫就露馅，拍之前定下来到底是精装还是毛坯"))

    if p["tax"] == "未知":
        t = f"税费栏写「{p['tax_text']}」" if p["tax_text"] else "税费栏是空的"
        out.append(("·", f"{t}，认不出满五唯一 / 满二 / 不满二，价格段会按最不利的「不满二」估"))
    elif p["tax_text"] and p["tax"] not in p["tax_text"]:
        out.append(("·", f"税费按「{p['tax']}」理解（原文「{shorten(p['tax_text'], 20)}」）"))

    st = p["tax"]
    if st in STATUSES:
        if st != "满五唯一" and "满五唯一" in sell:
            out.append(("⚠", f"税费前后矛盾：一处卖点写「满五唯一」，另一处税费栏写「{p['tax_text']}」——"
                             f"满五唯一省的是个税和增值税，说错了过户时会吵"))
        elif st == "不满二" and re.search(r"(?<!不)满二", sell):
            out.append(("⚠", f"税费前后矛盾：一处卖点写「满二」，另一处税费栏写「{p['tax_text']}」——"
                             f"不满二要多缴约 5.3% 增值税，这句说错要赔钱"))

    if p["year"] and (p["year"] < 1950 or p["year"] > 2030):
        out.append(("⚠", f"建成年代写的是 {p['year']}，不像年份——核实一下是不是写成了别的数"))

    m = re.search(r"(\d)\s*[室房]", p["layout"] or "")
    if m and area:
        rooms = int(m.group(1))
        if rooms >= 4 and area < 70:
            out.append(("⚠", f"户型和面积对不上：一处写 {p['layout']}，另一处面积只有 {f2(area)} ㎡"))
        elif rooms <= 1 and area > 120:
            out.append(("⚠", f"户型和面积对不上：一处写 {p['layout']}，另一处面积 {f2(area)} ㎡ 偏大"))

    for key, name, note in (("orient", "朝向", "视频里说朝向要有画面撑着，补上"),
                            ("deco", "装修", "补上，亮点段才有话说"),
                            ("around", "周边", "补上地铁/学校/商超，卖点排序会更准"),
                            ("view", "看房时间", "补上具体时间，结尾的号召才有用"),
                            ("sell_text", "卖点", "补两三个标签（地铁、南北通透、满五唯一），稿子会具体很多")):
        if not p.get(key):
            out.append(("·", f"{name}栏是空的：{note}"))
    return out


def cmd_check(a):
    if not a.file:
        raise hk.UserError("请给一个房源表：hv.py check 房源示例.xlsx（没有表先跑 sample 造一份）")
    f = hk.need_file(a.file, ".xlsx", ".csv")
    listings = read_listings(f)
    print(f"检查 {f.name}：读到 {len(listings)} 套（只提示问题，不改表）\n")
    n_x = n_w = n_i = 0
    for i, p in enumerate(listings, 1):
        issues = inspect(p)
        print(f"第 {i} 套 {p['community'] or '（没写小区）'}｜{f2(p['area']) or '?'} ㎡｜{p['layout'] or '?'}｜"
              f"{wan(p['total']) if p['total'] else '?'} 万")
        for mark, text in issues:
            print(f"  {mark} {text}")
            if mark == "✘":
                n_x += 1
            elif mark == "⚠":
                n_w += 1
            else:
                n_i += 1
        print()

    print(f"合计：✘ {n_x} 处、⚠ {n_w} 处、· {n_i} 条。")
    if n_x:
        print("有 ✘：这些改完才能出稿（缺面积或总价，算不出单价和税费）。")
        return 2
    if n_w:
        print("有 ⚠：能出稿，但视频里说出去会被客户当场问住，建议先对着表核一遍。")
    else:
        print("没有矛盾。")
    print("改完跑：hv.py plan 这套表.xlsx")
    return 0


SAMPLE = [
    ("西湖区阳光花园", 89.5, "3室2厅1卫", "5/18", 18, 435, 48603, "南北", "精装", 2008, "满五唯一",
     "地铁、学区、南北通透、精装", "地铁2号线西湖站 500 米；江南小学、西湖中学；楼下是商圈",
     "周末全天，工作日晚上 7 点后"),
    ("余杭区翠湖名邸", 108, "3室2厅2卫", "中层", 6, 453.6, 42000, "南", "精装", 2003, "满二",
     "楼层、采光、明厨明卫", "翠湖公园北门；社区超市、菜场", "周六周日"),
    ("拱墅区金桂苑", 76, "2室1厅1卫", "3/11", 11, 298, 39211, "东南", "精装", 2009, "满二",
     "毛坯、价格可谈、电梯", "地铁5号线金桂站 800 米；社区医院", "提前一天约"),
    ("滨江区明德雅苑", 132, "4室2厅2卫", "8/26", 26, 660, 46000, "南北", "简装", 2012, "不满二",
     "学区、户型方正、电梯", "江南实验学校；地铁1号线江陵路站 1.2 公里；商场", "周末"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter as col
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "房源示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "房源"
    ws["A1"] = "示例：4 套房（数字是编的，只用来试 check / plan；里面故意留了 3 处矛盾）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["小区", "面积（㎡）", "户型", "楼层", "总层数", "总价（万元）", "单价（元/㎡）", "朝向",
            "装修", "建成年代", "税费", "卖点", "周边", "看房时间"]
    for j, h in enumerate(head, 1):
        cx = ws.cell(2, j, h)
        cx.font = Font(bold=True)
        cx.fill = PatternFill("solid", fgColor="DCE6F1")
        cx.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            cx = ws.cell(i, j, v)
            if j in (2, 6):
                cx.number_format = "#,##0.0" if j == 2 else "#,##0.0"
            if j == 7:
                cx.number_format = "#,##0"
    for j, w in enumerate([18, 10, 12, 10, 9, 12, 14, 8, 9, 10, 11, 26, 40, 22], 1):
        ws.column_dimensions[col(j)].width = w
    ws.freeze_panes = "A3"
    ws.row_dimensions[2].height = 32

    ws2 = wb.create_sheet("填表说明")
    for i, t in enumerate([
        "这张表里故意留了 3 处矛盾，用来试 check：",
        "  1）第 3 行（翠湖名邸）楼层写「中层」，总层数写 6 —— 6 层楼说「中层」等于没说；",
        "  2）第 4 行（金桂苑）装修写「精装」，卖点里又写「毛坯」；",
        "  3）第 5 行（明德雅苑）总价 660 万，单价 46,000 × 132 ㎡ 只有 607.2 万，差 52.8 万。",
        "",
        "表头认这些写法（括号里的单位会自动忽略）：",
        "  小区 / 楼盘 / 项目；面积 / 建筑面积；户型 / 房型；楼层；总层数 / 总楼层；",
        "  总价 / 售价 / 报价（写「总价（万元）」或单元格写「435万」都能认）；单价 / 均价；",
        "  朝向；装修 / 装修情况；建成年代 / 建筑年代；税费（写「满五唯一」「满二」「不满二」）；",
        "  卖点 / 亮点（用、隔开，比如「地铁、南北通透、满五唯一」）；周边 / 配套；看房时间。",
        "",
        "总价没写单位、数字又小于 100000 的，按「万元」理解；写成 4350000 就按元算。",
    ], 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 88
    wb.save(str(out))
    print(f"已存：{out}")
    print("4 套房，故意留了 3 处矛盾：")
    print("  · 翠湖名邸：楼层写「中层」，总层数写 6 层")
    print("  · 金桂苑：装修写「精装」，卖点里又写「毛坯」")
    print("  · 明德雅苑：总价 660 万，单价 46,000 × 132 ㎡ 只有 607.2 万")
    print("\n接着跑：check 房源示例.xlsx　和　plan 房源示例.xlsx --seconds 75")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读房源表、能写镜头表 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写讲房稿 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("口播稿按每秒 4.5 个字估时长；月供按等额本息；税费按满五唯一 / 满二 / 不满二三种口径粗算")
    print("这个技能在本机运行：不联网、不用 Key、不上传房源数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="hv.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def add_common(c):
        c.add_argument("file", nargs="?", help="房源表（.xlsx 或 .csv）")
        c.add_argument("--pick", type=int, default=1, help="出第几套（从 1 开始，默认第 1 套）")
        c.add_argument("--seconds", type=int, default=75, help="口播时长：60 / 75 / 90 秒，默认 75")
        c.add_argument("--down", type=float, default=DEFAULT_DOWN, help="首付比例 %%，默认 30")
        c.add_argument("--rate", type=float, default=DEFAULT_RATE, help="商贷年利率 %%，默认 3.5")
        c.add_argument("--years", type=int, default=DEFAULT_YEARS, help="贷款年限，默认 30")
        c.add_argument("--home", type=int, default=1, help="第几套：1 首套、2 二套、3 三套及以上（影响契税），默认 1")
        c.add_argument("--city", default="", help="地域词（默认从小区名、周边里认「XX区/XX市」，认不出就用小区名）")
        c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")

    c = s.add_parser("plan", help="出讲房稿和镜头表（主命令）")
    add_common(c)
    c = s.add_parser("check", help="查表里的矛盾（单价、楼层、装修、税费）")
    c.add_argument("file", nargs="?", help="房源表（.xlsx 或 .csv）")
    c = s.add_parser("sample", help="造一份 4 套房的房源示例表")
    c.add_argument("--out")
    return hk.run(p, {"plan": cmd_plan, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
