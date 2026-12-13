"""装修报价陷阱核对：读装修公司的报价明细（项目、单位、数量、单价、工艺说明、品牌型号、
是否含辅材、备注）和户型信息（面积、房型、厨房、卫生间），逐项算小计和平方单价，
用常见项目单价区间判明显偏高 / 偏低，查常见漏项、数量与面积不符、品牌型号空白、
按「项」笼统报价、增项条款、首付比例过高，并校验负数、零单价、重名、单位不认识。
本机出核对表、陷阱清单、汇总三份 Excel。不联网、不调模型、不上传数据。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("报价陷阱核对只按报价表和户型信息里的数字算：单价区间是常见区间，不是市场价结论；"
            "最终以合同、图纸和现场量为准，签之前把「另计」「按实结算」逐条写死。")

D = Decimal
Z = D("0")
Q2 = D("0.01")


def q2(x):
    return x.quantize(Q2, rounding=ROUND_HALF_UP)


def money(x):
    return float(q2(x)) if x is not None else None


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- 表头 ----------

ITEM_ALIASES = {
    "item": ("项目", "项目名称", "工程项目", "施工项目", "名称", "内容", "分项"),
    "unit": ("单位", "计量单位", "计价单位"),
    "qty": ("数量", "工程量", "面积", "米数"),
    "price": ("单价", "综合单价", "单价元", "价格"),
    "craft": ("工艺说明", "施工工艺", "工艺", "做法", "工艺标准", "施工说明"),
    "brand": ("品牌型号", "品牌", "型号", "规格型号", "材料品牌", "主材品牌"),
    "aux": ("是否含辅材", "含辅材", "辅材", "是否含材料", "含材料"),
    "note": ("备注", "备注说明", "说明", "附注"),
}
ITEM_ORDER = ["item", "unit", "qty", "price", "craft", "brand", "aux", "note"]
ITEM_NAME = {"item": "项目", "unit": "单位", "qty": "数量", "price": "单价", "craft": "工艺说明",
             "brand": "品牌型号", "aux": "是否含辅材", "note": "备注"}

HOUSE_ALIASES = {
    "area": ("面积", "建筑面积", "套内面积", "房屋面积"),
    "type": ("房型", "户型"),
    "kitchen": ("是否含厨房", "含厨房", "厨房"),
    "bath2": ("是否含两个卫生间", "两个卫生间", "是否双卫", "双卫"),
    "pay": ("付款比例", "首付比例", "首付"),
}
HOUSE_ORDER = ["area", "type", "kitchen", "bath2"]

PAY_ALIASES = {
    "node": ("节点", "阶段", "付款节点", "付款阶段", "项目"),
    "ratio": ("比例", "比例%", "百分比", "付款比例", "首付比例", "占比"),
}
PAY_ORDER = ["node", "ratio"]

YES = ("是", "有", "含", "包含", "包", "y", "yes", "true", "1", "√", "对", "已含")
NO = ("否", "无", "不含", "不包", "没", "n", "no", "false", "0", "×", "未含")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases, order):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in aliases[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(order):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            hit = [a for a in aliases[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def find_header(rows, aliases, order, need=("item", "price")):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        if not all(k in cols for k in need):
            continue
        sc = len(cols) + (2 if "qty" in cols else 0) + (2 if "unit" in cols else 0)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


# ---------- 读文件 ----------

def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    if suffix != ".xlsx":
        raise hk.UserError(f"{f.name} 不是 .xlsx 文件")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        names = list(wb.sheetnames)
        if sheet:
            if sheet not in names:
                raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(names)}")
            use = [sheet]
        else:
            use = names
        out = []
        for name in use:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        if not sheet:
            out = [(n, r) for n, r in out]
        return names, out
    finally:
        wb.close()


def pick_sheet(books, names, preferred):
    for n, rows in books:
        if n == preferred:
            return n, rows
    for pref in preferred:
        for n, rows in books:
            if pref in n:
                return n, rows
    return books[0]


def parse_num(v, percent=False):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float, Decimal)):
        x = D(str(v))
    else:
        s = str(v).strip().replace(",", "").replace("，", "")
        s = re.sub(r"(人民币|元|¥|￥|\s)", "", s)
        m = re.search(r"-?\d+(?:\.\d+)?", s)
        if not m:
            return None
        try:
            x = D(m.group())
        except InvalidOperation:
            return None
    if percent:
        if "%" in str(v):
            return x
        if "成" in str(v):
            return x * 10
        if 0 < x < 1:
            return x * 100
    return x


def parse_yn(v):
    s = norm(v)
    if not s:
        return None
    if s in YES:
        return True
    if s in NO:
        return False
    return None


def text(v):
    if v is None:
        return ""
    return str(v).strip()


# ---------- 单位、分类、参考价 ----------

UNIT_MAP = {
    "㎡": "㎡", "m2": "㎡", "m²": "㎡", "平方米": "㎡", "平米": "㎡", "平方": "㎡", "平": "㎡",
    "米": "米", "m": "米", "延米": "米", "延长米": "米", "跑米": "米", "米/延米": "米",
    "樘": "樘", "扇": "樘", "镗": "樘",
    "项": "项", "套": "套", "个": "个", "只": "个", "位": "个",
    "组": "组", "处": "处", "间": "间", "台": "台", "块": "块", "张": "张",
    "根": "根", "件": "件", "条": "条", "米2": "㎡",
}
UNITS = "、".join(dict.fromkeys(UNIT_MAP.values()))

CAT_RULES = [
    ("水电", ("水电", "强电", "弱电", "电线", "水管", "布线", "配电箱", "开关", "插座", "网线")),
    ("防水", ("防水", "闭水", "刷防水")),
    ("瓦工", ("地砖", "墙砖", "瓷砖", "铺贴", "贴砖", "找平", "美缝", "踢脚线", "过门石",
             "砌墙", "包立管", "石材", "窗台石", "门槛石")),
    ("木工", ("吊顶", "石膏板", "柜", "橱柜", "木门", "门套", "窗套", "隔断", "木饰面", "垭口")),
    ("油漆", ("乳胶漆", "墙漆", "墙面漆", "刷漆", "油漆", "涂料", "腻子", "壁纸", "墙布")),
    ("安装", ("洁具", "马桶", "花洒", "龙头", "灯具", "灯", "面板", "五金", "地漏", "浴霸",
             "晾衣架", "安装")),
]

RANGES = [
    {"name": "水电改造", "lo": D("80"), "hi": D("180"), "unit": "㎡",
     "keys": ("水电改造", "水电", "电路改造", "水路改造")},
    {"name": "防水", "lo": D("60"), "hi": D("120"), "unit": "㎡", "keys": ("防水", "闭水")},
    {"name": "墙面乳胶漆", "lo": D("25"), "hi": D("60"), "unit": "㎡",
     "keys": ("乳胶漆", "墙漆", "墙面漆", "刷漆")},
    {"name": "地砖铺贴", "lo": D("50"), "hi": D("120"), "unit": "㎡",
     "keys": ("地砖", "铺贴", "贴砖", "瓷砖")},
    {"name": "吊顶", "lo": D("120"), "hi": D("260"), "unit": "㎡", "keys": ("吊顶",)},
    {"name": "木门", "lo": D("800"), "hi": D("2500"), "unit": "樘",
     "keys": ("木门", "室内门", "房门", "卧室门")},
    {"name": "橱柜", "lo": D("800"), "hi": D("2000"), "unit": "米",
     "keys": ("橱柜", "地柜", "吊柜", "台面")},
]

MATERIAL_KEYS = ("砖", "瓷砖", "地砖", "墙砖", "乳胶漆", "漆", "木门", "橱柜", "柜", "洁具",
                 "马桶", "花洒", "龙头", "灯具", "灯", "面板", "开关", "插座", "电线", "水管",
                 "地板", "石材", "五金", "地漏", "浴霸", "石膏板", "铝扣板", "玻璃", "壁纸",
                 "墙布", "台面")

MUST_ITEMS = [
    ("防水", ("防水", "闭水"),
     "卫生间、厨房、阳台的防水必须单列，只写「贴砖」往往不含防水",
     "让对方把防水按 ㎡ 单列，写清刷几遍、上返高度，闭水试验 48 小时。"),
    ("地面找平", ("找平",),
     "铺地板、铺地砖前的找平常被漏掉，后期按实际面积另收",
     "先问地面平整度，需要找平就按 ㎡ 写进报价，写清厚度和材料。"),
    ("垃圾清运", ("垃圾", "清运"),
     "拆改垃圾、施工垃圾清运常写成「另计」或干脆不写",
     "按车或按 ㎡ 包干写进合同，写明上楼费、外运证谁出。"),
    ("成品保护", ("成品保护", "保护"),
     "门窗、地板、已装设备不保护，施工磕碰了算谁的说不清",
     "要求成品保护单列，写清保护范围、材料和损坏赔偿。"),
    ("开关面板", ("面板",),
     "只报水电布线、不报开关插座面板，是最常见的漏项之一",
     "按个报价，写清品牌型号和数量；先数一遍全屋点位。"),
    ("保洁", ("保洁", "开荒"),
     "完工开荒保洁不写，交房前还要再掏一笔",
     "写进合同含开荒保洁，或明确按 ㎡ 收费多少。"),
]

PAY_HOW = ("首付压到 30%–50%，水电验收付一部分，竣工验收留 5%–10% 尾款；"
           "每笔付款对应一个可验收的节点，别按日期付。")


def unit_of(v):
    s = norm(v)
    if not s:
        return "", None
    return UNIT_MAP.get(s, ""), UNIT_MAP.get(s)


def category_of(item):
    for name, keys in CAT_RULES:
        if any(k in item for k in keys):
            return name
    return "其他"


def ref_of(item, unit):
    for r in RANGES:
        if any(k in item for k in r["keys"]):
            if r["unit"] != unit:
                return dict(r, mismatch=True)
            return dict(r, mismatch=False)
    return None


def add_issue(row, level, msg, kind, how="", traps=None):
    row["issues"].append((level, msg))
    if traps is not None:
        traps.append({"kind": kind, "where": f"第 {row['row']} 行 · {row['item'] or '（空项目）'}",
                      "level": level, "what": msg, "how": how, "amount": row.get("subtotal")})


# ---------- 解析报价 ----------

def parse_rows(raw, hrow, cols, area):
    rows = []
    for i in range(hrow + 1, len(raw)):
        r = raw[i] + [None] * 12
        item = text(r[cols["item"]]) if "item" in cols else ""
        vals = [r[c] for c in cols.values() if c < len(r)]
        if not item and all(v in (None, "") for v in vals):
            continue
        unit_raw = text(r[cols["unit"]]) if "unit" in cols else ""
        unit, _ = unit_of(unit_raw)
        qty = parse_num(r[cols["qty"]]) if "qty" in cols else None
        price = parse_num(r[cols["price"]]) if "price" in cols else None
        craft = text(r[cols["craft"]]) if "craft" in cols else ""
        brand = text(r[cols["brand"]]) if "brand" in cols else ""
        aux = parse_yn(r[cols["aux"]]) if "aux" in cols else None
        note = text(r[cols["note"]]) if "note" in cols else ""
        rows.append({
            "row": i + 1, "item": item, "unit_raw": unit_raw, "unit": unit,
            "qty": qty, "price": price, "craft": craft, "brand": brand,
            "aux": aux, "aux_raw": "" if aux is None else ("是" if aux else "否"),
            "note": note, "subtotal": None, "sqm": None, "cat": category_of(item),
            "ref": ref_of(item, unit), "verdict": "", "issues": [],
        })
    return rows


def read_house(path, sheet=None):
    names, books = open_book(path, sheet)
    name, rows = pick_sheet(books, names, ["户型信息", "户型", "房屋信息"])
    info = {}
    for r in rows[:60]:
        for i, v in enumerate(r):
            k = norm(v)
            if not k:
                continue
            for role in ("area", "type", "kitchen", "bath2"):
                if role in info or k not in HOUSE_ALIASES[role]:
                    continue
                for j in range(i + 1, len(r)):
                    val = r[j]
                    if val in (None, ""):
                        continue
                    if role == "area":
                        x = parse_num(val)
                        if x is not None:
                            info[role] = x
                            break
                    elif role in ("kitchen", "bath2"):
                        x = parse_yn(val)
                        if x is not None:
                            info[role] = x
                            break
                    else:
                        if norm(val) not in HOUSE_ALIASES["type"] and not parse_num(val):
                            info[role] = text(val)
                            break
    if "area" not in info:
        hrow, cols, _ = find_header(rows, HOUSE_ALIASES, HOUSE_ORDER, need=("area",))
        if hrow is not None and hrow + 1 < len(rows):
            below = rows[hrow + 1] + [None] * 8
            for role, ci in cols.items():
                if role in info or ci >= len(below):
                    continue
                if below[ci] in (None, ""):
                    continue
                if role == "area":
                    x = parse_num(below[ci])
                    if x is not None:
                        info[role] = x
                elif role in ("kitchen", "bath2"):
                    x = parse_yn(below[ci])
                    if x is not None:
                        info[role] = x
                else:
                    info[role] = text(below[ci])
    return name, info


def read_payment(books):
    for name, rows in books:
        if not any(k in name for k in ("付款", "首付", "阶段")):
            continue
        hrow, cols, _ = find_header(rows, PAY_ALIASES, PAY_ORDER, need=("ratio",))
        if hrow is None or "ratio" not in cols:
            continue
        nodes = []
        for i in range(hrow + 1, len(rows)):
            r = rows[i] + [None] * 4
            node = text(r[cols["node"]]) if "node" in cols else ""
            ratio = parse_num(r[cols["ratio"]], percent=True)
            if ratio is None:
                continue
            nodes.append({"node": node or f"第 {i + 1} 行", "ratio": ratio})
        if nodes:
            first = next((n for n in nodes if any(k in n["node"] for k in ("首付", "定金", "开工", "签约"))), nodes[0])
            return first, nodes, name
    return None, [], ""


# ---------- 计算与检查 ----------

def analyze(rows, area, house=None, first_pay=None, pay_nodes=None, pay_sheet=""):
    traps = []
    house = house or {}

    if area is None:
        traps.append({"kind": "数据错误", "where": "户型信息", "level": "✘",
                      "what": "户型信息里没找到面积，平方单价算不了", "how": "在户型信息.xlsx 里写「面积」和数字，或加 --area 直接给。", "amount": None})
    elif area <= 0:
        traps.append({"kind": "数据错误", "where": "户型信息", "level": "✘",
                      "what": f"面积是 {area}，必须大于 0", "how": "按购房合同或房产证的建筑面积改对。", "amount": None})

    seen = {}
    for r in rows:
        item = r["item"]
        if not item:
            add_issue(r, "✘", "项目名空着，这一行没法核对", "数据错误",
                      "补上项目名；空行直接删掉。", traps)
        if r["qty"] is None:
            add_issue(r, "✘", "数量空着", "数据错误", "问清楚工程量；按项报价就写清含哪些。", traps)
        elif r["qty"] < 0:
            add_issue(r, "✘", f"数量是负数（{r['qty']}）", "数据错误", "改成正数；减项请单列一张减项表。", traps)
        elif r["qty"] == 0:
            add_issue(r, "⚠", "数量是 0", "数据错误", "确认是不是还没定；0 数量的行不计入总价。", traps)
        if r["price"] is None:
            add_issue(r, "✘", "单价空着", "数据错误", "补单价；只给总价的按项报价要拆开。", traps)
        elif r["price"] < 0:
            add_issue(r, "✘", f"单价是负数（{r['price']}）", "数据错误", "改成正数。", traps)
        elif r["price"] == 0:
            add_issue(r, "✘", "单价是 0", "数据错误", "确认是不是赠送项；不是就补单价，是就写「赠送」。", traps)
        if r["unit_raw"] and not r["unit"]:
            add_issue(r, "⚠", f"单位「{r['unit_raw']}」不认识", "数据错误",
                      f"改成认识的单位：{UNITS}。", traps)
        elif not r["unit_raw"]:
            add_issue(r, "⚠", "单位空着", "数据错误",
                      f"补单位：{UNITS}；单位不清，后面单价和工程量都对不上。", traps)

        if r["qty"] is not None and r["price"] is not None and r["qty"] > 0 and r["price"] > 0:
            r["subtotal"] = q2(r["qty"] * r["price"])
            if area and area > 0:
                r["sqm"] = q2(r["subtotal"] / area)

        key = norm(item)
        if key:
            if key in seen:
                add_issue(r, "⚠", f"项目重复：第 {seen[key]} 行也有「{item}」，确认不是重复计价", "重复项",
                          "同名项目合并成一行，或注明是哪个房间、哪一期。", traps)
            else:
                seen[key] = r["row"]

        ref = r["ref"]
        if ref and r["price"] is not None and r["price"] > 0:
            if ref.get("mismatch"):
                r["verdict"] = f"单位不是{ref['unit']}，未比价"
            elif r["price"] < ref["lo"]:
                r["verdict"] = "明显偏低"
                add_issue(r, "⚠", f"单价 {r['price']:g} 元/{ref['unit']} 低于常见区间 "
                          f"{ref['lo']:g}–{ref['hi']:g}", "单价异常",
                          "问清是不是不含辅材或主材；低开高走的，后面会用增项找回来。", traps)
            elif r["price"] > ref["hi"]:
                r["verdict"] = "明显偏高"
                add_issue(r, "⚠", f"单价 {r['price']:g} 元/{ref['unit']} 高于常见区间 "
                          f"{ref['lo']:g}–{ref['hi']:g}", "单价异常",
                          "让对方拆开人工、辅材、主材；拿同小区同工艺的两份报价对比再谈。", traps)
            else:
                r["verdict"] = "在区间内"
        elif ref:
            r["verdict"] = "价格缺失"

        if not r["brand"] and any(k in item for k in MATERIAL_KEYS):
            add_issue(r, "⚠", "材料没写品牌型号，验收没依据", "材料信息",
                      "补品牌、系列、型号；写「同档次」不算，必须能查到具体型号。", traps)

        if r["unit"] == "项" and r["subtotal"] is not None and r["subtotal"] > 2000:
            add_issue(r, "⚠", f"按「项」笼统报价 {r['subtotal']:g} 元（超过 2000）", "笼统报价",
                      "要求拆成数量 × 单价；拆不开的写清包含哪些工序、材料、工程量上限。", traps)

        for kw in ("另计", "按实结算", "不含"):
            if kw in r["note"]:
                add_issue(r, "⚠", f"备注里有「{kw}」，是增项口子", "增项条款",
                          "删掉或写死：要么含在单价里，要么写清单价、上限、什么情况才收。", traps)
                break

    all_text = " ".join(norm(r["item"]) for r in rows)
    paint = [r for r in rows if any(k in r["item"] for k in ("乳胶漆", "墙漆", "墙面漆", "刷漆"))]
    paint_qty = sum((r["qty"] for r in paint if r["qty"] and r["qty"] > 0), Z)

    for name, keys, why, how in MUST_ITEMS:
        if not any(k in all_text for k in keys):
            traps.append({"kind": "漏项", "where": "全表", "level": "⚠",
                          "what": f"没看到「{name}」：{why}", "how": how, "amount": None})

    if not paint:
        traps.append({"kind": "漏项", "where": "全表", "level": "⚠",
                      "what": "没看到墙面乳胶漆（或墙漆）", "how": "按建筑面积 × 2.5–3 估涂刷面积，让对方按 ㎡ 单列。",
                      "amount": None})
    elif area and area > 0:
        need = q2(area * D("2.5"))
        if paint_qty < need:
            traps.append({"kind": "数量异常", "where": "墙面乳胶漆", "level": "⚠",
                          "what": f"乳胶漆面积合计 {paint_qty:g} ㎡，低于建筑面积 × 2.5 = {need:g} ㎡",
                          "how": "按实际涂刷面积（建筑面积 × 2.5–3，扣门窗后）重新核；少报的面积后面会补成增项。",
                          "amount": None})

    if first_pay is not None:
        if first_pay <= 0 or first_pay > 100:
            traps.append({"kind": "数据错误", "where": "付款比例", "level": "✘",
                          "what": f"首付比例 {first_pay:g}% 不在 0–100 之间", "how": "按合同付款条款改对。", "amount": None})
        elif first_pay > 60:
            traps.append({"kind": "条款风险", "where": f"付款比例（{pay_sheet or '手工给出'}）", "level": "⚠",
                          "what": f"首付比例 {first_pay:g}% 超过 60%，钱先付完、主动权在施工方",
                          "how": PAY_HOW, "amount": None})

    valid = [r for r in rows if r["subtotal"] is not None]
    total = q2(sum((r["subtotal"] for r in valid), Z))
    cats = {}
    for r in valid:
        cats[r["cat"]] = cats.get(r["cat"], Z) + r["subtotal"]
    cat_rows = [{"name": k, "amount": q2(v), "ratio": q2(v / total * 100) if total else Z,
                 "n": sum(1 for r in valid if r["cat"] == k)}
                for k, v in sorted(cats.items(), key=lambda kv: -kv[1])]

    counts = {"✘": sum(1 for t in traps if t["level"] == "✘"),
              "⚠": sum(1 for t in traps if t["level"] == "⚠")}
    kinds = {}
    for t in traps:
        kinds[t["kind"]] = kinds.get(t["kind"], 0) + 1

    res = {
        "rows": rows, "area": area, "house": house, "total": total,
        "n": len(rows), "valid": len(valid), "cats": cat_rows,
        "traps": traps, "counts": counts, "kinds": kinds,
        "first_pay": first_pay, "pay_nodes": pay_nodes or [],
        "paint_qty": paint_qty,
        "sqm_total": q2(total / area) if area and area > 0 else None,
    }
    return res


# ---------- Excel ----------

def _st():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "fill": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "grey": PatternFill("solid", fgColor="F2F2F2"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "Font": Font,
    }


def _head(ws, row, head, st):
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = st["Font"](bold=True)
        c.fill = st["fill"]
        c.alignment = st["center"]
        c.border = st["box"]


def build_detail(out, res):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    st = _st()
    wb = Workbook()
    ws = wb.active
    ws.title = "逐项核对"
    area = res["area"]
    ws.append([f"装修报价逐项核对（{res['n']} 项，总价 {res['total']:,.2f} 元"
               + (f"，面积 {area:g} ㎡，每平米 {res['sqm_total']:,.2f} 元" if area and area > 0 else "") + "）"])
    ws["A1"].font = st["Font"](bold=True, size=12)
    ws.append([DISCLAIM])
    ws["A2"].alignment = st["wrap"]

    head = ["序号", "项目", "分类", "单位", "数量", "单价（元）", "小计（元）", "平方单价（元/㎡）",
            "参考区间", "单价判断", "品牌型号", "工艺说明", "是否含辅材", "问题标记", "备注"]
    ws.append(head)
    _head(ws, 3, head, st)
    r0 = 4
    for i, r in enumerate(res["rows"], 1):
        ref = r["ref"]
        ref_txt = (f"{ref['lo']:g}–{ref['hi']:g} 元/{ref['unit']}" if ref else "")
        ws.append([i, r["item"], r["cat"], r["unit"] or r["unit_raw"], money(r["qty"]),
                   money(r["price"]), money(r["subtotal"]), money(r["sqm"]),
                   ref_txt, r["verdict"], r["brand"], r["craft"], r["aux_raw"],
                   "；".join(m for _, m in r["issues"]), r["note"]])
        rr = r0 + i - 1
        for j in range(1, len(head) + 1):
            c = ws.cell(rr, j)
            c.border = st["box"]
            if j in (2, 11, 12, 14, 15):
                c.alignment = st["wrap"]
            if j in (5, 6, 7, 8):
                c.number_format = "#,##0.00"
        lv = [l for l, _ in r["issues"]]
        fill = st["red"] if "✘" in lv else (st["yellow"] if "⚠" in lv else None)
        if fill:
            for j in range(1, len(head) + 1):
                ws.cell(rr, j).fill = fill
    tot = r0 + len(res["rows"])
    ws.cell(tot, 1, "合计").font = st["Font"](bold=True)
    ws.cell(tot, 2, f"{res['n']} 项（有效 {res['valid']} 项）").font = st["Font"](bold=True)
    ws.cell(tot, 7, money(res["total"])).font = st["Font"](bold=True)
    ws.cell(tot, 7).number_format = "#,##0.00"
    ws.cell(tot, 8, money(res["sqm_total"])).font = st["Font"](bold=True)
    ws.cell(tot, 8).number_format = "#,##0.00"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).fill = st["green"]
        ws.cell(tot, j).border = st["box"]
    widths = [6, 24, 9, 8, 9, 11, 13, 15, 18, 11, 16, 30, 12, 42, 24]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("口径说明")
    ws2["A1"] = "这份核对表怎么算的"
    ws2["A1"].font = st["Font"](bold=True, size=12)
    notes = [
        ("小计", "数量 × 单价，四舍五入到分；数量或单价缺失、为负的行不计入总价"),
        ("平方单价", "小计 ÷ 建筑面积；用来看每一项摊到每平米是多少钱，不是这一项的单价"),
        ("单价判断", "拿单价和常见区间比：低于下限「明显偏低」，高于上限「明显偏高」；单位不同的不比价"),
        ("常见区间", "水电改造 80–180 元/㎡、防水 60–120 元/㎡、墙面乳胶漆 25–60 元/㎡、"
                    "地砖铺贴 50–120 元/㎡、吊顶 120–260 元/㎡、木门 800–2500 元/樘、橱柜 800–2000 元/延米"),
        ("漏项", "防水、地面找平、垃圾清运、成品保护、开关面板、保洁，以及墙面乳胶漆；"
                 "没写不等于不需要，先问是不是另计"),
        ("数量异常", "乳胶漆合计面积低于建筑面积 × 2.5，提示面积少报、后面会补增项"),
        ("材料信息", "砖、漆、门、柜、洁具、灯具、面板、水电线管等材料，品牌型号空着就标出来"),
        ("笼统报价", "单位是「项」且小计超过 2000 元，要求拆成数量 × 单价"),
        ("增项条款", "备注含「另计」「按实结算」「不含」，都当成增项口子标出来"),
        ("付款比例", "首付超过 60% 标提示；比例从「付款方式」表读，或 --first-pay 直接给"),
        ("口径", "只按表里的报价算，不判断工艺好坏、不替施工方估价；最终以合同和现场量为准"),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws2.cell(i, 1, k).font = st["Font"](bold=True)
        ws2.cell(i, 2, v).alignment = st["wrap"]
        ws2.cell(i, 1).border = st["box"]
        ws2.cell(i, 2).border = st["box"]
    ws2.column_dimensions["A"].width = 12
    ws2.column_dimensions["B"].width = 88

    wb.save(str(out))
    return out


KIND_ORDER = ["数据错误", "漏项", "单价异常", "数量异常", "笼统报价", "增项条款", "条款风险", "材料信息", "重复项"]


def build_traps(out, res):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    st = _st()
    wb = Workbook()
    ws = wb.active
    ws.title = "陷阱清单"
    ws.append([f"装修报价陷阱清单（✘ {res['counts']['✘']} 条、⚠ {res['counts']['⚠']} 条；每条都写了怎么谈）"])
    ws["A1"].font = st["Font"](bold=True, size=12)
    ws.append([DISCLAIM])
    ws["A2"].alignment = st["wrap"]
    head = ["序号", "类型", "位置", "严重度", "问题", "怎么谈 / 怎么改", "涉及小计（元）"]
    ws.append(head)
    _head(ws, 3, head, st)

    traps = sorted(res["traps"], key=lambda t: (0 if t["level"] == "✘" else 1,
                                                KIND_ORDER.index(t["kind"]) if t["kind"] in KIND_ORDER else 99))
    for i, t in enumerate(traps, 1):
        ws.append([i, t["kind"], t["where"], t["level"], t["what"], t["how"], money(t["amount"])])
        rr = 3 + i
        for j in range(1, len(head) + 1):
            c = ws.cell(rr, j)
            c.border = st["box"]
            if j in (3, 5, 6):
                c.alignment = st["wrap"]
            if j == 7:
                c.number_format = "#,##0.00"
        fill = st["red"] if t["level"] == "✘" else st["yellow"]
        for j in range(1, len(head) + 1):
            ws.cell(rr, j).fill = fill
    if not traps:
        ws.cell(4, 1, "没查出明显陷阱；仍建议拿报价单和同小区同工艺的另一份对比。")

    for j, w in enumerate([6, 12, 26, 8, 46, 62, 15], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("按类型统计")
    ws2["A1"] = "陷阱按类型统计"
    ws2["A1"].font = st["Font"](bold=True, size=12)
    head2 = ["类型", "条数", "其中 ✘", "其中 ⚠"]
    ws2.append(head2)
    _head(ws2, 2, head2, st)
    for i, k in enumerate(KIND_ORDER, 3):
        items = [t for t in traps if t["kind"] == k]
        if not items and k not in res["kinds"]:
            continue
        ws2.cell(i, 1, k)
        ws2.cell(i, 2, len(items))
        ws2.cell(i, 3, sum(1 for t in items if t["level"] == "✘"))
        ws2.cell(i, 4, sum(1 for t in items if t["level"] == "⚠"))
        for j in range(1, 5):
            ws2.cell(i, j).border = st["box"]
    for j, w in enumerate([14, 10, 10, 10], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return out


def build_summary(out, res):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    st = _st()
    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws.append(["项目", "数值", "说明"])
    _head(ws, 1, ["项目", "数值", "说明"], st)
    h = res["house"]
    area = res["area"]
    kinds = res["kinds"]
    overview = [
        ("建筑面积（㎡）", float(area) if area is not None else "—", "来自户型信息"),
        ("房型", h.get("type", "—"), "来自户型信息"),
        ("是否含厨房", "是" if h.get("kitchen") is True else ("否" if h.get("kitchen") is False else "—"), ""),
        ("是否两个卫生间", "是" if h.get("bath2") is True else ("否" if h.get("bath2") is False else "—"), ""),
        ("报价项目数", res["n"], "表里读到的项目行数"),
        ("有效项目数", res["valid"], "数量、单价都有效、计入总价的行"),
        ("报价总价（元）", money(res["total"]), "有效项目小计合计"),
        ("每平米造价（元/㎡）", money(res["sqm_total"]) if res["sqm_total"] is not None else "—", "总价 ÷ 建筑面积"),
        ("风险 ✘", res["counts"]["✘"], "必须先改：负数、零单价、面积缺失等"),
        ("提醒 ⚠", res["counts"]["⚠"], "谈价和签合同前逐条确认"),
        ("漏项", kinds.get("漏项", 0), "常见项目没在报价里出现"),
        ("单价异常", kinds.get("单价异常", 0), "明显高于或低于常见区间"),
        ("数量异常", kinds.get("数量异常", 0), "数量与面积明显不符"),
        ("笼统报价", kinds.get("笼统报价", 0), "按「项」且超过 2000 元"),
        ("增项条款", kinds.get("增项条款", 0), "备注含另计、按实结算、不含"),
        ("条款风险", kinds.get("条款风险", 0), "付款比例等合同条款"),
        ("材料信息缺失", kinds.get("材料信息", 0), "材料没写品牌型号"),
        ("重复项", kinds.get("重复项", 0), "同名项目出现多次"),
        ("数据错误", kinds.get("数据错误", 0), "数量、单价、单位等问题"),
    ]
    for i, (k, v, n) in enumerate(overview, 2):
        ws.cell(i, 1, k).font = st["Font"](bold=True)
        ws.cell(i, 2, v)
        ws.cell(i, 3, n).alignment = st["wrap"]
        for j in range(1, 4):
            ws.cell(i, j).border = st["box"]
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 52

    ws2 = wb.create_sheet("分类占比")
    ws2.append(["分类", "金额（元）", "占比（%）", "项目数"])
    _head(ws2, 1, ["分类", "金额（元）", "占比（%）", "项目数"], st)
    for i, c in enumerate(res["cats"], 2):
        ws2.cell(i, 1, c["name"])
        ws2.cell(i, 2, money(c["amount"])).number_format = "#,##0.00"
        ws2.cell(i, 3, money(c["ratio"])).number_format = "0.00"
        ws2.cell(i, 4, c["n"])
        for j in range(1, 5):
            ws2.cell(i, j).border = st["box"]
    tr = 2 + len(res["cats"])
    ws2.cell(tr, 1, "合计").font = st["Font"](bold=True)
    ws2.cell(tr, 2, money(res["total"])).font = st["Font"](bold=True)
    ws2.cell(tr, 2).number_format = "#,##0.00"
    ws2.cell(tr, 3, 100 if res["total"] else 0).font = st["Font"](bold=True)
    ws2.cell(tr, 3).number_format = "0.00"
    ws2.cell(tr, 4, res["valid"]).font = st["Font"](bold=True)
    for j in range(1, 5):
        ws2.cell(tr, j).fill = st["green"]
        ws2.cell(tr, j).border = st["box"]
    for j, w in enumerate([14, 16, 12, 10], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("口径说明")
    ws3["A1"] = "汇总口径"
    ws3["A1"].font = st["Font"](bold=True, size=12)
    lines = [
        "总价只加有效项目：数量、单价都有且大于 0；负数、零单价、缺失的行标出来但不进总价。",
        "每平米造价 = 总价 ÷ 建筑面积，用来横向对比不同报价，不含家电、家具、设计费（除非报价里单列）。",
        "分类按项目名称里的关键词分：水电、防水、瓦工、木工、油漆、安装、其他。",
        "风险计数按陷阱清单的条数算，一条问题算一条，不按金额加权。",
        DISCLAIM,
    ]
    for i, t in enumerate(lines, 3):
        ws3.cell(i, 1, t).alignment = st["wrap"]
        ws3.merge_cells(start_row=i, start_column=1, end_row=i, end_column=3)
    ws3.column_dimensions["A"].width = 100

    wb.save(str(out))
    return out


# ---------- 命令 ----------

def run_pipeline(a, verbose=False):
    report = hk.need_file(a.file, ".xlsx")
    names, books = open_book(report, getattr(a, "sheet", None))
    sheet, rows = pick_sheet(books, names, ["报价明细", "报价", "明细", "预算"])
    hrow, cols, _ = find_header(rows, ITEM_ALIASES, ITEM_ORDER)
    if hrow is None:
        raise hk.UserError("报价明细里没认出表头：至少要有一列「项目」、一列「单价」，"
                           "数量、单位也建议写；表头放在前 15 行里")
    if "qty" not in cols:
        raise hk.UserError("没找到「数量」列：报价表要有数量，才能算小计和平方单价")
    raw_rows = parse_rows(rows, hrow, cols, None)

    house_name, house = "", {}
    area = parse_num(a.area) if getattr(a, "area", None) else None
    hp = Path(a.house).expanduser() if getattr(a, "house", None) else report.parent / "户型信息.xlsx"
    house_given = bool(getattr(a, "house", None)) or hp.is_file()
    if house_given:
        hp = hk.need_file(hp, ".xlsx")
        house_name, house = read_house(hp, getattr(a, "house_sheet", None))
        if area is None:
            area = house.get("area")
    if area is None and not house_given:
        raise hk.UserError("没找到面积：把户型信息.xlsx 放在报价表旁边，或用 --house 指定、--area 直接给")

    first_pay = parse_num(a.first_pay, percent=True) if getattr(a, "first_pay", None) else None
    pay_nodes, pay_sheet = [], ""
    if first_pay is None:
        first, pay_nodes, pay_sheet = read_payment(books)
        if first:
            first_pay = first["ratio"]

    res = analyze(raw_rows, area, house, first_pay, pay_nodes, pay_sheet)

    out_dir = Path(a.out_dir).expanduser() if getattr(a, "out_dir", None) else Path.cwd()
    f1 = build_detail(hk.new_path(out_dir / "核对表.xlsx"), res)
    f2 = build_traps(hk.new_path(out_dir / "陷阱清单.xlsx"), res)
    f3 = build_summary(hk.new_path(out_dir / "汇总.xlsx"), res)

    print(f"读表：{report.name} · 工作表「{sheet}」· 表头第 {hrow + 1} 行 · "
          f"认出 {len(cols)} 列（{'、'.join(ITEM_NAME[c] for c in ITEM_ORDER if c in cols)}）")
    if house_name:
        print(f"户型：{hp.name} · 工作表「{house_name}」· 面积 {area:g} ㎡"
              + (f" · {house['type']}" if house.get("type") else ""))
    print(f"项目 {res['n']} 行（有效 {res['valid']} 行），总价 {res['total']:,.2f} 元"
          + (f"，每平米 {res['sqm_total']:,.2f} 元" if res["sqm_total"] is not None else ""))
    print(f"风险：✘ {res['counts']['✘']} 条、⚠ {res['counts']['⚠']} 条"
          f"（漏项 {res['kinds'].get('漏项', 0)}、单价异常 {res['kinds'].get('单价异常', 0)}、"
          f"条款 {res['kinds'].get('增项条款', 0) + res['kinds'].get('条款风险', 0)}）")
    if res["traps"]:
        print("\n前 10 条问题：")
        show = sorted(res["traps"], key=lambda t: 0 if t["level"] == "✘" else 1)[:10]
        for t in show:
            print(f"  {t['level']} [{t['kind']}] {t['where']}：{t['what']}")
    print(f"\n已存：{f1}\n已存：{f2}\n已存：{f3}")
    return 0


def cmd_review(a):
    return run_pipeline(a, verbose=False)


def cmd_check(a):
    if getattr(a, "file", None):
        return run_pipeline(a, verbose=True)
    return self_check()


# ---------- 自检 ----------

def mk(row, item, unit, qty, price, brand="", note="", craft="", aux=None):
    unit_c, _ = unit_of(unit)
    return {"row": row, "item": item, "unit_raw": unit, "unit": unit_c,
            "qty": D(qty) if qty is not None else None,
            "price": D(price) if price is not None else None,
            "craft": craft, "brand": brand, "aux": aux,
            "aux_raw": "" if aux is None else ("是" if aux else "否"),
            "note": note, "subtotal": None, "sqm": None, "cat": category_of(item),
            "ref": ref_of(item, unit_c), "verdict": "", "issues": []}


def self_check():
    print("内置例子自检（装修报价陷阱核对）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def find(res, kind=None, text=None, level=None):
        return [t for t in res["traps"]
                if (kind is None or t["kind"] == kind)
                and (text is None or text in t["what"])
                and (level is None or t["level"] == level)]

    print("\n例子 1：7 项常规报价，面积 90 ㎡，小计、平方单价、区间判断")
    rows = [
        mk(4, "水电改造", "㎡", 90, 150),
        mk(5, "防水", "㎡", 20, 100),
        mk(6, "墙面乳胶漆", "㎡", 200, 35),
        mk(7, "地砖铺贴", "㎡", 80, 300),
        mk(8, "吊顶", "㎡", 20, 100),
        mk(9, "木门", "樘", 3, 1200),
        mk(10, "橱柜", "米", 4, 1500),
    ]
    r = analyze(rows, D("90"))
    ok(r["total"] == D("58100.00"), f"总价 = 13500+2000+7000+24000+2000+3600+6000 = {r['total']}（应 58100）")
    ok(r["sqm_total"] == D("645.56"), f"每平米 = 58100 ÷ 90 = {r['sqm_total']}（应 645.56）")
    ok(r["rows"][0]["subtotal"] == D("13500.00"), f"水电小计 90 × 150 = {r['rows'][0]['subtotal']}（应 13500）")
    ok(r["rows"][0]["sqm"] == D("150.00"), f"水电平方单价 13500 ÷ 90 = {r['rows'][0]['sqm']}（应 150）")
    ok(r["rows"][0]["verdict"] == "在区间内", f"水电 150 元/㎡ 在 80–180 内：{r['rows'][0]['verdict']}")
    ok(r["rows"][3]["verdict"] == "明显偏高", f"地砖 300 元/㎡ 高于 120：{r['rows'][3]['verdict']}")
    ok(len(find(r, "单价异常", "高于常见区间", "⚠")) == 1, "地砖高价 → 1 条单价异常 ⚠")
    ok(r["rows"][4]["verdict"] == "明显偏低", f"吊顶 100 元/㎡ 低于 120：{r['rows'][4]['verdict']}")
    ok(len(find(r, "单价异常", "低于常见区间", "⚠")) == 1, "吊顶低价 → 1 条单价异常 ⚠")

    print("\n例子 2：漏项、乳胶漆面积、笼统报价、增项条款、品牌空白、首付比例")
    rows2 = [
        mk(4, "水电改造", "㎡", 90, 150),
        mk(5, "垃圾清运", "项", 1, 3000, note="按实结算，不含下楼费"),
        mk(6, "地砖铺贴", "㎡", 80, 90, brand=""),
        mk(7, "墙面乳胶漆", "㎡", 180, 35, brand="立邦 净味120"),
    ]
    r2 = analyze(rows2, D("90"), first_pay=D("65"))
    names = {t["what"].split("：")[0] for t in find(r2, "漏项")}
    ok("没看到「防水」" in names, "防水缺失 → 报漏项")
    ok("没看到「地面找平」" in names, "地面找平缺失 → 报漏项")
    ok("没看到「成品保护」" in names, "成品保护缺失 → 报漏项")
    ok("没看到「开关面板」" in names, "开关面板缺失 → 报漏项")
    ok("没看到「保洁」" in names, "保洁缺失 → 报漏项")
    ok(any("乳胶漆面积合计 180" in t["what"] for t in find(r2, "数量异常")),
       "乳胶漆 180 ㎡ < 90 × 2.5 = 225 → 报数量异常")
    ok(any("按「项」笼统报价" in t["what"] for t in find(r2, "笼统报价")),
       "垃圾清运按项 3000 元 → 报笼统报价")
    ok(any("按实结算" in t["what"] for t in find(r2, "增项条款")),
       "备注「按实结算」→ 报增项条款")
    ok(len(find(r2, "材料信息", "品牌型号")) == 1, "地砖没写品牌 → 1 条材料信息")
    ok(any("65% 超过 60%" in t["what"] for t in find(r2, "条款风险")),
       "首付 65% → 报条款风险")
    r2b = analyze(rows2, D("90"), first_pay=D("50"))
    ok(not find(r2b, "条款风险"), "首付 50% → 不报条款风险")

    print("\n例子 3：负数、零单价、重复项、单位不认识、面积缺失")
    rows3 = [
        mk(4, "防水", "㎡", -5, 100),
        mk(5, "保洁", "㎡", 90, 0),
        mk(6, "开关面板", "个", 40, 15),
        mk(7, "开关面板", "个", 40, 15),
        mk(8, "搬运费", "车", 2, 300),
        mk(9, "木门", "樘", 3, -800),
    ]
    r3 = analyze(rows3, D("90"))
    ok(len(find(r3, "数据错误", "数量是负数", "✘")) == 1, "数量 -5 → ✘ 数量是负数")
    ok(len(find(r3, "数据错误", "单价是 0", "✘")) == 1, "单价 0 → ✘ 单价是 0")
    ok(len(find(r3, "数据错误", "单价是负数", "✘")) == 1, "单价 -800 → ✘ 单价是负数")
    ok(len(find(r3, "重复项", "项目重复", "⚠")) == 1, "开关面板出现两次 → ⚠ 项目重复")
    ok(len(find(r3, "数据错误", "单位「车」不认识", "⚠")) == 1, "单位「车」→ ⚠ 不认识")
    ok(len(find(r3, "数据错误", "单价空着", "✘")) == 0, "单价 0 不算缺失")
    ok(r3["total"] == D("1800.00"), f"负数、零单价不计入总价：{r3['total']}（应 1800 = 面板 1200 + 搬运 600）")

    r3b = analyze([mk(4, "防水", "㎡", 20, 100)], None)
    ok(any("没找到面积" in t["what"] for t in find(r3b, "数据错误", None, "✘")),
       "面积缺失 → ✘ 没找到面积")
    r3c = analyze([mk(4, "防水", "㎡", 20, 100)], D("0"))
    ok(any("面积是 0" in t["what"] for t in find(r3c, "数据错误", None, "✘")),
       "面积 0 → ✘ 面积是 0")

    print("\n例子 4：分类占比")
    r4 = analyze([mk(4, "水电改造", "㎡", 90, 100), mk(5, "吊顶", "㎡", 10, 200),
                  mk(6, "墙面乳胶漆", "㎡", 225, 40)], D("90"))
    cats = {c["name"]: c for c in r4["cats"]}
    ok(cats["水电"]["amount"] == D("9000.00"), f"水电分类 9000（实际 {cats['水电']['amount']}）")
    ok(cats["木工"]["amount"] == D("2000.00"), f"吊顶归木工 2000（实际 {cats['木工']['amount']}）")
    ok(cats["油漆"]["amount"] == D("9000.00"), f"乳胶漆归油漆 9000（实际 {cats['油漆']['amount']}）")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：小计、平方单价、区间高低、漏项、乳胶漆面积、笼统报价、增项条款、"
          "品牌空白、首付比例、负数、零单价、重复项、单位、面积缺失、分类占比都对。")
    return 0


# ---------- 示例 ----------

SAMPLE_ROWS = [
    # (项目, 单位, 数量, 单价, 工艺说明, 品牌型号, 是否含辅材, 备注)
    ("水电改造", "㎡", 92, 165, "强弱电分离，2.5 平方线，PVC 阻燃管", "伟星管 / 远东线", "是", ""),
    ("防水", "㎡", 35, 95, "卫生间墙面刷 1.8 米高，闭水 48 小时", "东方雨虹", "是", ""),
    ("墙面乳胶漆", "㎡", 180, 42, "两遍腻子、一遍底漆、两遍面漆", "立邦 净味120", "是", "面积按实际涂刷算"),
    ("地砖铺贴", "㎡", 85, 260, "800×800 全瓷砖，含水泥砂浆", "马可波罗 800×800", "是", ""),
    ("吊顶", "㎡", 28, 210, "轻钢龙骨、双层石膏板", "可耐福石膏板", "是", ""),
    ("木门", "樘", 4, 1800, "实木复合门，含门套、五金", "TATA 实木复合", "是", ""),
    ("橱柜", "米", 4.2, 1600, "石英石台面、双饰面板、阻尼铰链", "欧派 双饰面", "是", ""),
    ("地面找平", "㎡", 85, 45, "水泥砂浆找平 3 公分", "海螺水泥", "是", ""),
    ("垃圾清运", "项", 1, 3500, "拆改垃圾、施工垃圾外运", "", "是", "按实结算，不含下楼费"),
    ("开关面板", "个", 45, 18, "五孔插座、单开双控", "", "是", ""),
    ("保洁", "㎡", 92, 12, "开荒保洁、玻璃门窗", "", "是", ""),
    ("地砖铺贴", "㎡", 5, 260, "厨房墙面补砖", "马可波罗 800×800", "是", "补砖"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out_dir).expanduser() if getattr(a, "out_dir", None) else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    f1 = hk.new_path(out_dir / "报价明细.xlsx")
    f2 = hk.new_path(out_dir / "户型信息.xlsx")

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "报价明细"
    ws["A1"] = "装修公司报价明细（示例，公司名、品牌、价格都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = "一行一个项目；数量、单价、单位必填。下面故意留了陷阱，跑 review 看核对表和陷阱清单。"
    head = ["项目", "单位", "数量", "单价", "工艺说明", "品牌型号", "是否含辅材", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([16, 7, 8, 10, 38, 22, 12, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("付款方式")
    ws2["A1"] = "合同付款节点（示例）"
    ws2["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["节点", "比例"], 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
    for i, (n, p) in enumerate([("首付（签约）", "65%"), ("水电验收", "25%"), ("竣工验收", "10%")], 4):
        ws2.cell(i, 1, n)
        ws2.cell(i, 2, p)
    ws2.column_dimensions["A"].width = 20
    ws2.column_dimensions["B"].width = 10

    ws3 = wb.create_sheet("说明")
    ws3["A1"] = "这份示例故意留了这些情况"
    ws3["A1"].font = Font(bold=True, size=12)
    lines = [
        "建筑面积 92 ㎡、三居、含厨房、两个卫生间（见 户型信息.xlsx）。",
        "单价偏高：地砖铺贴 260 元/㎡（常见 50–120）。",
        "数量偏少：乳胶漆 180 ㎡，低于 92 × 2.5 = 230 ㎡。",
        "按项笼统报价：垃圾清运 3500 元；备注还写了「按实结算、不含下楼费」。",
        "品牌型号空白：开关面板没写品牌。",
        "重复项目：地砖铺贴出现两次（第二次是补砖）。",
        "漏项：成品保护没写（防水、找平、垃圾清运、面板、保洁都有）。",
        "付款比例：首付 65%，超过 60%。",
        "跑 review 报价明细.xlsx 看三份表；负数、零单价等数据错误用 check 自检看。",
    ]
    for i, t in enumerate(lines, 3):
        ws3.cell(i, 1, t)
    ws3.column_dimensions["A"].width = 84

    wb.save(str(f1))

    wb2 = Workbook()
    wh = wb2.active
    wh.title = "户型信息"
    wh["A1"] = "户型信息（示例）"
    wh["A1"].font = Font(bold=True, size=12)
    for i, (k, v) in enumerate([("面积", 92), ("房型", "三居"), ("是否含厨房", "是"),
                                ("是否含两个卫生间", "是")], 3):
        wh.cell(i, 1, k).font = Font(bold=True)
        wh.cell(i, 2, v)
    wh.column_dimensions["A"].width = 20
    wh.column_dimensions["B"].width = 14
    wb2.save(str(f2))

    print(f"已存：{f1}（报价明细 12 行 + 付款方式 + 说明）")
    print(f"已存：{f2}（户型信息：92 ㎡、三居、含厨房、两个卫生间）")
    print("故意留的：地砖单价偏高、乳胶漆面积偏少、垃圾清运按项 3500、"
          "备注按实结算、开关面板没品牌、地砖重复、成品保护漏项、首付 65%。")
    print("\n接着跑：review 报价明细.xlsx　（默认在旁边找 户型信息.xlsx）")
    print("　　　　check 报价明细.xlsx　（同一份表，带体检输出）")
    print("　　　　check　（内置例子自检）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读写 Excel"
        except Exception:  # noqa: BLE001
            can, ok = "能 import，但写不了文件", False
        print(f"openpyxl {openpyxl.__version__}：{can}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import hk_route as _hk
        mod = Path(getattr(_hk, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(_hk, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    try:
        from decimal import Decimal as _D
        if _D("0.1") + _D("0.2") != _D("0.3"):
            ok = False
            print("Decimal 算得不对，Python 环境有问题")
    except Exception:  # noqa: BLE001
        ok = False
        print("标准库 decimal 用不了")
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="bi_keng.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("review", help="核对报价表，出核对表、陷阱清单、汇总三份 Excel")
    c.add_argument("file", help="报价明细.xlsx")
    c.add_argument("--sheet", help="报价在 Excel 的第几张表（默认找「报价明细」）")
    c.add_argument("--house", help="户型信息.xlsx（默认在报价表旁边找）")
    c.add_argument("--house-sheet", help="户型信息在第几张表")
    c.add_argument("--area", help="直接给建筑面积（㎡），不读户型信息文件时用")
    c.add_argument("--first-pay", help="首付比例 %%，比如 65；不给就读「付款方式」表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="带文件=体检并出表；不带=内置例子自检")
    c.add_argument("file", nargs="?", help="报价明细.xlsx；不写就跑内置例子")
    c.add_argument("--sheet", help="报价在 Excel 的第几张表")
    c.add_argument("--house", help="户型信息.xlsx（默认在报价表旁边找）")
    c.add_argument("--house-sheet", help="户型信息在第几张表")
    c.add_argument("--area", help="直接给建筑面积（㎡）")
    c.add_argument("--first-pay", help="首付比例 %%")
    c.add_argument("--out-dir", help="输出到哪个目录")

    c = s.add_parser("sample", help="造示例：报价明细.xlsx + 户型信息.xlsx，含 8 类陷阱")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    return hk.run(p, {"review": cmd_review, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
