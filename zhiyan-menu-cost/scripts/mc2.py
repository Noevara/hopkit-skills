"""菜品成本卡·毛利核算·定价测算：读原料单价表和菜品配方表，算每道菜的原料成本
（用量 × 单价 ×（1 + 损耗率））、单位换算（克/千克、毫升/升）、毛利率，按目标毛利率反推建议价
并按尾数规则取整；按原料汇总各菜备料量，标亏本菜，算原料涨价后的新成本和新建议价；
出成本卡 Excel 和成本卡打印版 Word。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import math
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

DFLT_TARGET = 60.0          # 目标毛利率（%）
DFLT_ROUND = "point8"
DISCLAIM = ("成本卡只算原料成本，不含人工、房租、水电、燃气、包装和平台抽成；目标毛利率和取整规则"
            "按门店自己的口径定，先用 check 把单位、用量、单价核一遍，再拿建议价去和实际采购价对。")

ROUND_DESC = {
    "point8": "向上取到 x.8（25 元就取 25.8）",
    "int": "向上取整到整元（25.3 取 26）",
    "half": "向上取到 0.5 元（25.3 取 25.5）",
    "jiao": "向上取到 0.1 元（25.33 取 25.4）",
    "none": "不取整，保留两位小数",
}

# ---------- 列名 ----------

PRICE_ALIAS = {
    "mat": ("原料", "食材", "原材料", "材料", "物料", "原料名称", "品项", "货品"),
    "unit": ("计价单位", "单位", "采购单位", "计量单位", "规格单位"),
    "up": ("单价", "进价", "采购单价", "成本价", "含税单价", "价格", "单价元"),
    "spec": ("采购规格", "规格", "包装规格", "包装", "采购包装", "规格型号"),
}
PRICE_NEED = ("mat", "up")
PRICE_NAME = {"mat": "原料", "unit": "单位", "up": "单价", "spec": "采购规格"}

RECIPE_ALIAS = {
    "dish": ("菜品", "菜名", "菜式", "产品", "品名", "商品", "菜点", "出品"),
    "mat": ("原料", "食材", "原材料", "材料", "物料", "原料名称", "品项"),
    "qty": ("用量", "单份用量", "净用量", "克数", "分量", "数量", "重量", "投料量"),
    "unit": ("用量单位", "单位", "计量单位"),
    "loss": ("损耗率", "损耗", "损耗比例", "出成损耗", "损耗百分比"),
    "sell": ("售价", "卖价", "销售价", "菜单价", "零售价", "定价", "价格", "售价元"),
}
RECIPE_NEED = ("dish", "qty")
RECIPE_NAME = {"dish": "菜品", "mat": "原料", "qty": "用量", "unit": "单位",
               "loss": "损耗率", "sell": "售价"}

EXCLUDE = ("合计", "小计", "总计", "备注", "说明", "序号", "编号")

# ---------- 单位 ----------

MASS = {"克": 1.0, "g": 1.0, "gram": 1.0, "千克": 1000.0, "公斤": 1000.0, "kg": 1000.0,
        "斤": 500.0, "两": 50.0, "吨": 1000000.0}
VOL = {"毫升": 1.0, "ml": 1.0, "升": 1000.0, "l": 1000.0, "公升": 1000.0, "cl": 10.0}
COUNT = ("个", "只", "份", "瓶", "包", "袋", "盒", "罐", "听", "串", "片", "张", "根", "条", "颗",
         "把", "碗", "杯", "位", "台", "件", "套", "枚", "支", "块")

CLASS_NAME = {"mass": "质量", "vol": "体积", "count": "计数"}
BASE_NAME = {"mass": "克", "vol": "毫升"}


def unit_info(raw):
    """返回 (类, 到基准单位的倍数, 规范名)；认不出返回 None"""
    s = str(raw or "").strip().lower().replace("　", "")
    if not s:
        return None
    s = re.sub(r"^(元|块|￥|¥)\s*[/每]\s*", "", s)
    s = re.sub(r"^每", "", s)
    s = s.replace("（", "(").replace("）", ")")
    s = re.sub(r"\(.*?\)", "", s).strip()
    if not s:
        return None
    if s in MASS:
        return ("mass", MASS[s], "千克" if MASS[s] == 1000.0 else ("克" if MASS[s] == 1.0 else s))
    if s in VOL:
        return ("vol", VOL[s], "升" if VOL[s] == 1000.0 else ("毫升" if VOL[s] == 1.0 else s))
    if s in COUNT:
        return ("count", 1.0, s)
    return None


def convert(qty, from_u, to_u):
    """把用量从配方单位换成计价单位：同类才换，跨类报错。返回 (值, 错误)"""
    a, b = unit_info(from_u), unit_info(to_u)
    if a is None:
        return None, f"配方单位「{from_u}」认不出（支持 克/千克/公斤/斤、毫升/升、个/只/份 等）"
    if b is None:
        return None, f"单价单位「{to_u}」认不出（支持 克/千克/公斤/斤、毫升/升、个/只/份 等）"
    if a[0] != b[0]:
        return None, (f"单位跨类：配方用「{from_u}」（{CLASS_NAME[a[0]]}），单价按「{to_u}」"
                      f"（{CLASS_NAME[b[0]]}）计，{CLASS_NAME[a[0]]}和{CLASS_NAME[b[0]]}之间没法换算")
    if a[0] == "count":
        if a[2] != b[2]:
            return None, f"单位对不上：配方用「{from_u}」，单价按「{to_u}」计，个数单位要一致"
        return float(qty), None
    return float(qty) * a[1] / b[1], None


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def mkey(s):
    return re.sub(r"[\s 　]+", "", str(s or "").strip().lower())


def detect_columns(headers, alias):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    order = list(alias)
    for role in order:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in alias[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(order):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h or any(t in h for t in EXCLUDE):
                continue
            hit = [a for a in alias[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def find_header(rows, alias):
    best = (-1, None, {})
    for i, r in enumerate(rows[:12]):
        cols = detect_columns(r, alias)
        score = len(cols)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def header_unit(raw_head, idx):
    """从「单价（元/千克）」这种表头里抠出计价单位；抠不出返回 None"""
    if idx is None:
        return None
    s = str(raw_head or "")
    m = re.search(r"[元块￥¥]\s*[/每]\s*([^\s)）。，,；;]+)", s)
    return m.group(1) if m else None


# ---------- 数字 ----------

def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定", "面议"):
        return None
    pct = s.endswith("%") or s.endswith("％")
    if pct:
        s = s[:-1]
    s = s.replace("元", "").replace("/千克", "").replace("/公斤", "").replace("/克", "")
    s = s.replace("/升", "").replace("/毫升", "").replace("/份", "").replace("/个", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s)
    if not m:
        return None
    x = float(s)
    if pct:
        x = x / 100.0
    return -x if neg else x


def to_ratio(v):
    """损耗率：0.05 和 5% 都算 5%；直接写 5 也按 5% 算（≥1 当百分数）"""
    if isinstance(v, str) and ("%" in v or "％" in v):
        x = to_num(v)
        return x
    x = to_num(v)
    if x is None:
        return None
    return x / 100.0 if x >= 1 else x


# ---------- 读表 ----------

def read_book(f):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        import csv
        import io
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [("CSV", [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        out = []
        for name in wb.sheetnames:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            out.append((name, rows[:20000]))
        return out
    finally:
        wb.close()


def pick_sheet(tables, alias, need, sheet=None):
    """从几张表里挑出符合这一类的那张"""
    best = None
    for name, rows in tables:
        if sheet and name != sheet:
            continue
        if not rows:
            continue
        hrow, cols = find_header(rows, alias)
        if hrow is None or not all(k in cols for k in need):
            continue
        score = len(cols) + 3 * sum(1 for k in need if k in cols)
        if best is None or score > best[0]:
            best = (score, name, rows, hrow, cols)
    if best is None:
        return None
    return best[1], best[2], best[3], best[4]


def load_prices(tables, sheet=None):
    got = pick_sheet(tables, PRICE_ALIAS, PRICE_NEED, sheet)
    if got is None:
        raise hk.UserError("没认出原料单价表：需要「原料」和「单价」两列（表头放在前几行，别合并单元格）")
    name, rows, hrow, cols = got
    head = rows[hrow] or []
    default_unit = header_unit(head[cols["up"]], cols["up"]) if "up" in cols else None
    prices, prob, dup = {}, [], {}
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        mat = str(g("mat") or "").strip()
        if not mat or mat in ("合计", "小计", "总计") or mat.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        unit_raw = str(g("unit") or "").strip() or (default_unit or "")
        up = to_num(g("up"))
        rec = {"mat": mat, "unit": unit_raw, "price": up,
               "spec": str(g("spec") or "").strip(), "row": i + 1}
        k = mkey(mat)
        if k in prices:
            dup.setdefault(k, [prices[k]["row"]]).append(i + 1)
            prob.append(("⚠", mat, i + 1, f"原料「{mat}」在单价表里出现两次（第 "
                          f"{'、'.join(str(r) for r in dup[k])} 行）",
                          "同一原料只留一行：按最近一次采购价填；两条都要的，在原料名里加区分（如「牛肉·冻」「牛肉·鲜」）"))
        prices[k] = rec
        if up is None:
            prob.append(("✘", mat, i + 1, f"原料「{mat}」单价空着或不是数字：{g('up')!r}",
                          "填每计价单位的价格（元/千克、元/升、元/个）；暂时不知道的填 0 并备注，别留空"))
        elif up <= 0:
            prob.append(("✘", mat, i + 1, f"原料「{mat}」单价 {up:g} 不是正数",
                          "填上实际采购单价；赠品、自产的也要按市价估一个，否则成本会偏低"))
        if not unit_raw:
            prob.append(("✘", mat, i + 1, f"原料「{mat}」没写计价单位",
                          "单位写上 千克/克、升/毫升 或 个/只/份；配方里的单位要和它对得上"))
        elif unit_info(unit_raw) is None:
            prob.append(("✘", mat, i + 1, f"原料「{mat}」的计价单位「{unit_raw}」认不出",
                          "改成 千克、克、斤、升、毫升、个、只、份、罐 这些常见单位"))
    if not prices:
        raise hk.UserError("原料单价表里一行都没读到：检查是不是从表头下面就开始空着")
    return prices, prob, name, cols


def load_recipes(tables, sheet=None):
    got = pick_sheet(tables, RECIPE_ALIAS, RECIPE_NEED, sheet)
    if got is None:
        raise hk.UserError("没认出菜品配方表：需要「菜品」和「用量」两列（可选 原料、单位、损耗率、售价）")
    name, rows, hrow, cols = got
    if "mat" not in cols:
        raise hk.UserError("配方表里没认出「原料」列：表头写成 原料 / 食材 / 原材料")
    recs = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        dish = str(g("dish") or "").strip()
        mat = str(g("mat") or "").strip()
        if (dish in ("合计", "小计", "总计") or dish.startswith("合计")) or not dish and not mat:
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {
            "row": i + 1, "dish": dish, "mat": mat,
            "qty_raw": g("qty"), "unit": str(g("unit") or "").strip(),
            "loss_raw": g("loss"), "sell_raw": g("sell"),
            "qty": to_num(g("qty")), "loss": to_ratio(g("loss")) if "loss" in cols else 0.0,
            "sell": to_num(g("sell")),
        }
        if rec["loss"] is None:
            rec["loss"] = 0.0
        recs.append(rec)
    if not recs:
        raise hk.UserError("配方表里一行都没读到：检查是不是从表头下面就开始空着")
    return recs, name, cols


# ---------- 算 ----------

def round_price(x, mode):
    if x is None:
        return None
    x = max(float(x), 0.0)
    if mode == "int":
        return float(math.ceil(x - 1e-9))
    if mode == "half":
        return round(math.ceil(x * 2 - 1e-9) / 2, 2)
    if mode == "jiao":
        return round(math.ceil(x * 10 - 1e-9) / 10, 2)
    if mode == "none":
        return round(x, 2)
    return round(math.ceil(x - 0.8 - 1e-9) + 0.8, 2)


def suggest(cost, target):
    """按目标毛利率反推保底售价：成本 ÷（1 − 目标毛利率）"""
    if cost is None or target >= 100:
        return None
    return cost / (1 - target / 100.0)


def build(recs, prices, target, mode, rise):
    dishes, order = {}, []
    for r in recs:
        d = r["dish"]
        if d not in dishes:
            dishes[d] = {"dish": d, "rows": [], "sell": None, "sell_src": None, "sell_multi": None}
            order.append(d)
        dishes[d]["rows"].append(r)
        if r["sell"] is not None:
            if dishes[d]["sell"] is None:
                dishes[d]["sell"] = r["sell"]
                dishes[d]["sell_src"] = r["row"]
            elif abs(dishes[d]["sell"] - r["sell"]) > 1e-9 and dishes[d].get("sell_multi") is None:
                dishes[d]["sell_multi"] = r["row"]

    out = []
    for d in order:
        it = dishes[d]
        cost = 0.0
        cost_rise = 0.0
        complete = True
        for r in it["rows"]:
            p = prices.get(mkey(r["mat"]))
            r["price"] = p["price"] if p else None
            r["punit"] = p["unit"] if p else ""
            r["spec"] = p["spec"] if p else ""
            r["err"] = ""
            r["errk"] = ""
            r["qty_conv"] = None
            r["cost"] = None
            r["cost_rise"] = None
            if p is None:
                r["err"] = f"单价表里没有「{r['mat']}」"
                r["errk"] = "nomat"
                complete = False
                continue
            if r["qty"] is None:
                r["err"] = f"用量不是数字：{r['qty_raw']!r}"
                r["errk"] = "qty"
                complete = False
                continue
            if r["qty"] <= 0:
                r["err"] = f"用量是 {r['qty']:g}，要大于 0"
                r["errk"] = "qty"
                complete = False
                continue
            if not r["unit"]:
                r["err"] = "配方没写用量单位"
                r["errk"] = "nounit"
                complete = False
                continue
            v, err = convert(r["qty"], r["unit"], p["unit"])
            if err:
                r["err"] = err
                r["errk"] = "convert"
                complete = False
                continue
            if p["price"] is None:
                r["err"] = f"「{r['mat']}」单价空着"
                r["errk"] = "noprice"
                complete = False
                continue
            r["qty_conv"] = v
            r["cost"] = v * p["price"] * (1 + r["loss"])
            r["cost_rise"] = r["cost"] * (1 + rise / 100.0)
            cost += r["cost"]
            cost_rise += r["cost_rise"]

        it["cost"] = cost if (complete or any(r["cost"] is not None for r in it["rows"])) else None
        it["cost_rise"] = cost_rise if it["cost"] is not None else None
        it["complete"] = complete
        it["sell"] = it["sell"]
        it["margin"] = ((it["sell"] - cost) / it["sell"]) if (it["sell"] and it["cost"] is not None
                                                              and it["sell"] != 0) else None
        it["margin_rise"] = ((it["sell"] - cost_rise) / it["sell"]) if (it["sell"] and
                                                                       it["cost_rise"] is not None
                                                                       and it["sell"] != 0) else None
        it["sug_raw"] = suggest(it["cost"], target)
        it["sug"] = round_price(it["sug_raw"], mode)
        it["sug_rise_raw"] = suggest(it["cost_rise"], target)
        it["sug_rise"] = round_price(it["sug_rise_raw"], mode)
        if not it["complete"]:
            st = "成本不完整"
        elif it["sell"] is None:
            st = "无售价"
        elif it["margin"] is not None and it["margin"] < 0:
            st = "亏本"
        elif it["margin"] is not None and it["margin"] * 100 < target:
            st = "低于目标毛利"
        else:
            st = "达标"
        it["state"] = st
        for r in it["rows"]:
            r["share"] = (r["cost"] / cost) if (r["cost"] is not None and cost) else None
        out.append(it)
    return out


def aggregate(dishes):
    agg = {}
    order = []
    for it in dishes:
        for r in it["rows"]:
            k = mkey(r["mat"])
            if k not in agg:
                agg[k] = {"mat": r["mat"], "unit": r["punit"] or r["unit"], "net": 0.0,
                          "gross": 0.0, "money": 0.0, "dishes": [], "ok": True}
                order.append(k)
            a = agg[k]
            if r["qty_conv"] is None:
                a["ok"] = False
            else:
                a["net"] += r["qty_conv"]
                a["gross"] += r["qty_conv"] * (1 + r["loss"])
            if r["cost"] is not None:
                a["money"] += r["cost"]
            if it["dish"] not in a["dishes"]:
                a["dishes"].append(it["dish"])
    total = sum(a["money"] for a in agg.values())
    rows = []
    for k in order:
        a = agg[k]
        a["share"] = (a["money"] / total) if total else None
        rows.append(a)
    rows.sort(key=lambda a: (-a["money"], a["mat"]))
    return rows, total


def validate(dishes, prices, prob0):
    prob = list(prob0)

    def add(lv, what_row, what, fix):
        prob.append((lv, what_row[0], what_row[1], what, fix))

    seen = {}
    for it in dishes:
        d = it["dish"]
        if it["sell_multi"]:
            prob.append(("⚠", d, it["sell_multi"],
                         f"菜品「{d}」有几个不一样的售价（第 {it['sell_src']} 行 {it['sell']:g}，"
                         f"第 {it['sell_multi']} 行不一样）",
                         "一道菜一个售价：配方表里的售价列只填一行，或者统一改成一样的"))
        sold = it["sell"]
        for r in it["rows"]:
            tag = (d, r["row"])
            if not r["mat"]:
                add("✘", tag, f"菜品「{d}」有一行没写原料", "每一行写一个原料：菜名 + 原料 + 用量 + 单位")
                continue
            key = (mkey(d), mkey(r["mat"]))
            seen.setdefault(key, []).append(r["row"])
            if not r["unit"]:
                add("✘", tag, f"「{d}」的「{r['mat']}」没写用量单位",
                    f"写上 克/千克 或 毫升/升（单价按「{r['punit'] or '—'}」计），否则算不出成本")
            elif r["unit"].startswith("元"):
                add("⚠", tag, f"「{r['mat']}」的单位写成「{r['unit']}」，像是价格不是单位",
                    "用量单位写 克/千克/毫升/升/个，元/千克 只出现在单价表")
            if r["qty"] is None:
                add("✘", tag, f"「{d}」的「{r['mat']}」用量不是数字：{r['qty_raw']!r}",
                    "用量只填数字，单位另起一列；不要写「适量」「两勺」")
            elif r["qty"] <= 0:
                add("✘", tag, f"「{d}」的「{r['mat']}」用量是 {r['qty']:g}",
                    "用量要大于 0；这道菜不用这个原料就把整行删掉")
            if r["loss_raw"] not in (None, "") and to_ratio(r["loss_raw"]) is None:
                add("✘", tag, f"「{r['mat']}」损耗率认不出：{r['loss_raw']!r}",
                    "损耗率写 0.05 或 5%；不损耗的写 0 或留空")
            elif r["loss"] is not None and r["loss"] < 0:
                add("✘", tag, f"「{r['mat']}」损耗率是负数（{r['loss'] * 100:g}%）",
                    "损耗率只能是 0 到 100%：不可能越用越多")
            elif r["loss"] is not None and r["loss"] > 1:
                add("✘", tag, f"「{r['mat']}」损耗率 {r['loss'] * 100:g}% 超过 100%",
                    "损耗率按 0–100% 填：超过一半就要怀疑是不是写成了小数位错")
            elif r["loss"] is not None and r["loss"] > 0.30:
                add("⚠", tag, f"「{r['mat']}」损耗率 {r['loss'] * 100:g}%，偏高",
                    "确认是不是把出成率写成了损耗率；损耗高的话成本会被放大")
            if r["err"] and r["errk"] not in ("qty", "nounit"):
                kind = r["errk"]
                if kind == "nomat":
                    fix = (f"在单价表里补上「{r['mat']}」这一行（单位、单价、采购规格）；"
                           "自产或赠送的也按市价估一个，否则这道菜的成本会偏低")
                elif kind == "noprice":
                    fix = f"单价表里「{r['mat']}」的单价是空的：补上每计价单位的价格"
                else:
                    fix = ("按提示改单位：同类单位（克↔千克↔斤、毫升↔升）能自动换算，"
                           "克和毫升之间、个和克之间不能换，要先把单价表改成同一类单位")
                add("✘", tag, f"「{d}」的「{r['mat']}」：{r['err']}", fix)
        if sold is None:
            prob.append(("⚠", d, it["rows"][0]["row"],
                         f"菜品「{d}」没填售价",
                         "售价填在配方表的「售价」列（同一道菜填一行就够）；"
                         "不填就算不出毛利率，只能得到按目标毛利率的建议价"))
        elif it["cost"] is not None and it["margin"] is not None and it["margin"] < 0:
            prob.append(("✘", d, it["rows"][0]["row"],
                         f"菜品「{d}」售价 {sold:g} 低于原料成本 {it['cost']:.2f}"
                         f"（毛利 {it['margin'] * 100:.1f}%）",
                         f"要么提价：按目标毛利率建议 {it['sug']:g}；要么减料或换原料："
                         "把成本压到售价的 40% 以内"))
    for (dk, mk), rows in seen.items():
        if len(rows) > 1:
            nm = next(r["mat"] for it in dishes for r in it["rows"]
                      if mkey(it["dish"]) == dk and mkey(r["mat"]) == mk)
            dn = next(it["dish"] for it in dishes if mkey(it["dish"]) == dk)
            prob.append(("✘", dn, rows[0],
                         f"「{dn}」里同一原料「{nm}」出现 {len(rows)} 行（第 "
                         f"{'、'.join(str(x) for x in rows)} 行）",
                         "同一道菜的同一原料合成一行、用量相加；分两次投料也要写在一起，"
                         "否则按原料备料时会重复算"))
    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order.get(p[0], 3), p[2] if isinstance(p[2], int) else 0))
    return prob


# ---------- 打印 ----------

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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,]+(?:\.\d+)?%?",
                                                                       str(v)) is not None))
                       for i, v in enumerate(r)))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def pct(x):
    return "—" if x is None else f"{x * 100:.1f}%"


def qty_s(x):
    if x is None:
        return "—"
    return f"{x:,.4f}".rstrip("0").rstrip(".") if x < 10 else f"{x:,.3f}".rstrip("0").rstrip(".")


# ---------- Excel ----------

def write_xlsx(out, dishes, agg, total_money, prob, target, mode, rise, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    grey = PatternFill("solid", fgColor="EDEDED")
    wb = Workbook()

    # 一、成本总表
    ws = wb.active
    ws.title = "成本总表"
    ws["A1"] = "菜品成本卡（原料成本口径）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"共 {len(dishes)} 道菜、原料 {len(agg)} 种；目标毛利率 {target:g}%，取整规则：{ROUND_DESC[mode]}",
        f"原料成本合计 {money(total_money)}（按各菜配方各算一份，不乘销量）",
        "亏本 " + str(sum(1 for d in dishes if d["state"] == "亏本"))
        + f"、低于目标毛利 {sum(1 for d in dishes if d['state'] == '低于目标毛利')}"
        + f"、达标 {sum(1 for d in dishes if d['state'] == '达标')}"
        + f"、无售价 {sum(1 for d in dishes if d['state'] == '无售价')}"
        + f"、成本不完整 {sum(1 for d in dishes if d['state'] == '成本不完整')}",
        "毛利率 =（售价 − 原料成本）÷ 售价；只含原料，不含人工、房租、水电和平台抽成",
    ]
    if rise:
        lines.append(f"原料统一涨价 {rise:g}% 后的新成本和新建议价见「调价建议」页右侧几列")
    lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "菜品", "售价", "原料成本", "单份毛利", "毛利率", "目标毛利率", "建议售价",
            "建议价−现价", "状态", "原料项数", "提示"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    for j, w in enumerate([5, 18, 9, 10, 10, 9, 10, 10, 11, 13, 8, 42], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for r, d in enumerate(dishes, hrow + 1):
        gap = (d["sug"] - d["sell"]) if (d["sug"] is not None and d["sell"] is not None) else None
        tips = []
        if d["state"] == "成本不完整":
            bad = "、".join(f"{x['mat']}（{x['err']}）" for x in d["rows"] if x["cost"] is None)
            tips.append("成本只算了能算的行，缺：" + bad)
        if d["sell_multi"]:
            tips.append("售价填了几个不一样的值，按第一个算")
        if d["state"] == "亏本":
            tips.append("亏本：售价低于原料成本，马上调价或换料")
        if d["margin"] is None and d["sell"] is None:
            tips.append("没填售价：毛利率算不了，只有建议价")
        vals = [r - hrow, d["dish"], d["sell"], d["cost"],
                (d["sell"] - d["cost"]) if (d["sell"] is not None and d["cost"] is not None) else None,
                d["margin"], target / 100.0, d["sug"], gap, d["state"], len(d["rows"]), "；".join(tips)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (3, 4, 5, 8, 9):
                c.number_format = "#,##0.00"
            elif j in (6, 7):
                c.number_format = "0.0%"
            elif j == 11:
                c.number_format = "0"
        if d["state"] == "亏本":
            for j in (3, 6, 10):
                ws.cell(r, j).fill = red
        elif d["state"] == "低于目标毛利":
            for j in (6, 10):
                ws.cell(r, j).fill = yellow
        elif d["state"] == "成本不完整":
            for j in (4, 10):
                ws.cell(r, j).fill = grey

    # 二、配方明细
    ws2 = wb.create_sheet("配方明细")
    head = ["菜品", "原料", "用量", "单位", "换算后用量", "计价单位", "原料单价", "损耗率",
            "成本金额", "占本菜成本", "采购规格", "提示"]
    for j, h in enumerate(head, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws2.freeze_panes = "C2"
    for j, w in enumerate([18, 14, 9, 7, 11, 9, 10, 8, 11, 11, 16, 40], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    r = 2
    for d in dishes:
        for x in d["rows"]:
            vals = [d["dish"], x["mat"], x["qty"], x["unit"], x["qty_conv"], x["punit"],
                    x["price"], x["loss"], x["cost"], x["share"], x["spec"], x["err"]]
            for j, v in enumerate(vals, 1):
                c = ws2.cell(r, j, v)
                if j == 5:
                    c.number_format = "0.####"
                elif j in (7, 9):
                    c.number_format = "#,##0.00"
                elif j == 8:
                    c.number_format = "0.0%"
                elif j == 10:
                    c.number_format = "0.0%"
            if x["cost"] is None:
                for j in (5, 9, 10, 12):
                    ws2.cell(r, j).fill = red
            r += 1
        vals = [f"{d['dish']} 小计", "", "", "", "", "", "", "", d["cost"], 1.0 if d["cost"] else None,
                "", f"建议售价 {d['sug']:g}" if d["sug"] is not None else ""]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(r, j, v)
            c.font = Font(bold=True)
            if j == 9:
                c.number_format = "#,##0.00"
            if j == 10:
                c.number_format = "0.0%"
        r += 1

    # 三、原料汇总
    ws3 = wb.create_sheet("原料汇总")
    ws3["A1"] = "按原料汇总：一次备料要做多少（各菜用量加总，含损耗）"
    ws3["A1"].font = Font(bold=True, size=12)
    head = ["序号", "原料", "计价单位", "菜品数", "净用量合计", "损耗后备料量", "金额", "金额占比",
            "用在哪些菜"]
    for j, h in enumerate(head, 1):
        c = ws3.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws3.freeze_panes = "C3"
    for j, w in enumerate([5, 16, 10, 8, 12, 13, 11, 9, 46], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    for i, a in enumerate(agg, 3):
        vals = [i - 2, a["mat"], a["unit"], len(a["dishes"]),
                a["net"] if a["ok"] else "—", a["gross"] if a["ok"] else "—",
                a["money"], a["share"], "、".join(a["dishes"])]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(i, j, v)
            if j in (5, 6):
                c.number_format = "0.####"
            elif j == 7:
                c.number_format = "#,##0.00"
            elif j == 8:
                c.number_format = "0.0%"
    r = 3 + len(agg)
    ws3.cell(r, 2, "合计").font = Font(bold=True)
    c = ws3.cell(r, 7, total_money)
    c.font = Font(bold=True)
    c.number_format = "#,##0.00"
    ws3.cell(r, 8, 1.0).number_format = "0.0%"

    # 四、调价建议
    ws4 = wb.create_sheet("调价建议")
    head = ["菜品", "现售价", "原料成本", "现毛利额", "现毛利率", "目标毛利率", "建议售价",
            "建议价−现价", "调价幅度", "按建议价的毛利率", "状态"]
    if rise:
        head += [f"涨价{rise:g}%后成本", "涨价后毛利额（按现价）", "涨价后毛利率（按现价）",
                 "涨价后建议售价", "涨价后建议价−现价"]
    for j, h in enumerate(head, 1):
        c = ws4.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws4.freeze_panes = "B2"
    for j, w in enumerate([18, 9, 10, 10, 9, 10, 10, 11, 9, 14, 13, 12, 16, 16, 14, 16], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w
    rows = sorted(dishes, key=lambda d: (-(d["margin"] if d["margin"] is not None else 9),
                                         d["dish"]))
    for r, d in enumerate(rows, 2):
        gap = (d["sug"] - d["sell"]) if (d["sug"] is not None and d["sell"] is not None) else None
        vals = [d["dish"], d["sell"], d["cost"],
                (d["sell"] - d["cost"]) if (d["sell"] is not None and d["cost"] is not None) else None,
                d["margin"], target / 100.0, d["sug"], gap,
                (gap / d["sell"]) if (gap is not None and d["sell"]) else None,
                (1 - d["cost"] / d["sug"]) if (d["cost"] is not None and d["sug"]) else None,
                d["state"]]
        if rise:
            vals += [d["cost_rise"],
                     (d["sell"] - d["cost_rise"]) if (d["sell"] is not None and
                                                      d["cost_rise"] is not None) else None,
                     d["margin_rise"], d["sug_rise"],
                     (d["sug_rise"] - d["sell"]) if (d["sug_rise"] is not None and
                                                     d["sell"] is not None) else None]
        for j, v in enumerate(vals, 1):
            c = ws4.cell(r, j, v)
            if j in (2, 3, 4, 7, 8, 12, 13, 15, 16):
                c.number_format = "#,##0.00"
            elif j in (5, 6, 10, 14):
                c.number_format = "0.0%"
            elif j == 9:
                c.number_format = "+0.0%;-0.0%"
        if d["state"] == "亏本":
            for j in (5, 11):
                ws4.cell(r, j).fill = red
    # 口径
    r = len(rows) + 3
    notes = [
        f"建议售价 = 原料成本 ÷（1 − 目标毛利率 {target:g}%），再按「{ROUND_DESC[mode]}」向上取整，"
        "是保底价：低于它就做不到目标毛利。",
        "现价高于建议价，说明这道菜有降价空间或者毛利很厚；现价低于建议价，说明没达到目标毛利。",
        "毛利额和毛利率只按原料成本算：人工、房租、水电、燃气、包装、平台抽成都没算进去。",
    ]
    if rise:
        notes.append(f"涨价列按全部原料统一涨 {rise:g}% 算；只涨一两种的，把单价表改掉重新跑更准。")
    ws4.cell(r, 1, "口径").font = Font(bold=True)
    for i, t in enumerate(notes, r + 1):
        ws4.cell(i, 1, "· " + t)
    wb.save(str(out))


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.0)
        sec.left_margin = sec.right_margin = Cm(2.0)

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
        f.line_spacing = 1.32
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=8, after=4)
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
        self.p(after=2)
        return t

    def new_page(self):
        self.d.add_page_break()

    def save(self, out):
        self.d.save(str(out))


def write_docx(out, dishes, agg, target, mode, rise, src):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    d = Doc()
    d.p("菜品成本卡", 22, "黑体", True, center=True, after=2)
    d.p(f"目标毛利率 {target:g}%　｜　取整规则：{ROUND_DESC[mode]}　｜　来源：{src}",
        9.5, color=(110, 110, 110), center=True, after=10)

    loss = [x for x in dishes if x["state"] == "亏本"]
    low = [x for x in dishes if x["state"] == "低于目标毛利"]
    bad = [x for x in dishes if x["state"] == "成本不完整"]
    d.p(f"共 {len(dishes)} 道菜、原料 {len(agg)} 种。亏本 {len(loss)} 道、低于目标毛利 {len(low)} 道、"
        f"成本不完整 {len(bad)} 道。", after=3)
    if loss:
        d.p("亏本菜：" + "、".join(f"{x['dish']}（成本 {x['cost']:.2f}，售价 {x['sell']:g}）" for x in loss),
            10.5, "宋体", True, after=3)
    if low:
        d.p("没到目标毛利：" + "、".join(f"{x['dish']}（{x['margin'] * 100:.1f}%）" for x in low)
            + f"；按 {target:g}% 应卖到建议价。", 10.5, after=3)
    if bad:
        d.p("成本算不全（缺单价或单位对不上）：" + "、".join(x["dish"] for x in bad)
            + "，先跑 check 改数据。", 10.5, after=3)

    for i, it in enumerate(dishes):
        if i:
            d.new_page()
        d.h(f"{it['dish']}", 15)
        line = []
        line.append(f"原料成本 {money(it['cost'])} 元/份")
        if it["sell"] is not None:
            line.append(f"售价 {it['sell']:g} 元")
            line.append(f"毛利 {money(it['sell'] - it['cost']) if it['cost'] is not None else '—'} 元")
            line.append(f"毛利率 {pct(it['margin'])}")
        else:
            line.append("售价未填，毛利率算不了")
        if it["sug"] is not None:
            line.append(f"建议售价 {it['sug']:g} 元（{target:g}% 毛利）")
        d.p("　｜　".join(line), 10.5, "宋体", True, after=4)
        if rise and it["cost_rise"] is not None:
            d.p(f"原料涨 {rise:g}% 后：成本 {money(it['cost_rise'])} 元，"
                f"按现售价毛利率 {pct(it['margin_rise'])}，建议售价 {it['sug_rise']:g} 元。",
                9.5, color=(150, 60, 30), after=4)
        rows = []
        for x in it["rows"]:
            rows.append([x["mat"], x["unit"], qty_s(x["qty"]),
                         (f"{x['price']:g}/{x['punit']}" if x["price"] is not None else "缺单价"),
                         pct(x["loss"]), money(x["cost"]),
                         (pct(x["share"]) if x["share"] is not None else "—"),
                         x["err"]])
        d.table(["原料", "单位", "用量", "单价", "损耗率", "成本", "占比", "备注"], rows,
                [3.4, 1.5, 1.9, 2.6, 1.5, 2.3, 1.4, 4.0], 8.5)
        d.p(f"小计：原料成本 {money(it['cost'])} 元/份" +
            (f"；按 {target:g}% 目标毛利，建议售价 {it['sug']:g} 元。" if it["sug"] is not None else "。"),
            10, "黑体", after=2)
        if it["state"] == "亏本":
            d.p("注意：售价低于原料成本，这份菜越卖越亏。", 10, "黑体", True, color=(180, 30, 30))

    d.new_page()
    d.h("一、怎么算的", 13)
    for t in [
        "原料成本 = 用量（换成计价单位后）× 单价 ×（1 + 损耗率）。损耗率 5% 就是多用 5% 的量。",
        "单位换算只做同类：克↔千克↔斤↔两、毫升↔升；克和毫升、个和克之间不换算，"
        "跨类的配方要先把单价表改成同一类单位。",
        f"毛利率 =（售价 − 原料成本）÷ 售价。",
        f"建议售价 = 原料成本 ÷（1 − 目标毛利率），再按「{ROUND_DESC[mode]}」向上取整："
        "是保底价，低于它就做不到目标毛利。",
        "原料汇总里的备料量 = Σ 各菜用量 ×（1 + 损耗率）：一次把当天所有菜备齐要买多少。",
    ]:
        d.p("· " + t)
    d.h("二、没算的", 13)
    for t in [
        "人工、房租、水电、燃气、包装、外卖平台抽成、税费都没算进去；算综合毛利要把这些摊进去。",
        "出成率、切配损耗、边角料利用没单独建模：有净料成本的，直接按净料单价填。",
        "销量、菜单结构、价格弹性不在这里算：建议价只管毛利率，卖不卖得动要看客流。",
        "涨价测算按全部原料统一比例算；只涨一两种原料的，改单价表重新跑更准。",
    ]:
        d.p("· " + t)
    d.h("三、建议动作", 13)
    acts = []
    if loss:
        acts.append(f"{len(loss)} 道亏本菜：先提价到建议售价，或者换料、减量、改小份；"
                    "亏本菜不上菜单，除非是引流品且算过整体账。")
    if low:
        acts.append(f"{len(low)} 道菜没到 {target:g}% 毛利：按建议售价调价，或者把用量降下来。")
    if bad:
        acts.append("成本算不全的菜：先补单价、统一单位，再谈定价。")
    acts.append("每月按最新采购价重跑一次：肉价波动大的月份，建议售价会跟着变。")
    acts.append("调价前核一下周边同品类的价格带，别只看毛利率。")
    for i, t in enumerate(acts, 1):
        d.p(f"{i}. {t}", 10.5, after=3)
    d.h("四、口径", 13)
    d.p("成本卡只算原料成本；目标毛利率、取整规则按门店自己的口径定。", 9.5, color=(120, 120, 120))
    d.p()
    d.hint(DISCLAIM)
    d.save(out)


# ---------- 命令 ----------

def load(a):
    paths = [x for x in ([a.price, a.recipe] if (a.price or a.recipe) else []) if x]
    paths += list(a.files or [])
    paths = list(dict.fromkeys(paths))
    if not paths:
        raise hk.UserError("给文件：成本 cost 成本测算.xlsx（一个工作簿里放单价表和配方表两张），"
                           "或 cost 单价表.xlsx 配方表.xlsx")
    files = [hk.need_file(p, ".xlsx", ".xlsm", ".csv", ".xls") for p in paths]
    tables_all = []
    for f in files:
        for name, rows in read_book(f):
            tables_all.append((f.name, name, rows))
    flat = [(f"{fn}·{sn}" if len(tables_all) > 1 else sn, rows) for fn, sn, rows in tables_all]
    prices, prob0, pname, pcols = load_prices(flat, a.price_sheet)
    recs, rname, rcols = load_recipes(flat, a.recipe_sheet)
    dishes = build(recs, prices, a.target, a.round, a.rise)
    prob = validate(dishes, prices, prob0)
    agg, total = aggregate(dishes)
    return files, prices, pname, pcols, recs, rname, rcols, dishes, agg, total, prob


def check_target(v):
    t = float(v)
    if t > 1:
        t = t
    else:
        t = t * 100
    if not (0 < t < 100):
        raise hk.UserError("--target 是目标毛利率，写 60 表示 60%（也可以写 0.6），要在 0 到 100 之间")
    return t


def cmd_cost(a):
    a.target = check_target(a.target)
    if a.rise < 0 or a.rise > 500:
        raise hk.UserError("--rise 是原料涨价百分比，写 10 表示涨 10%，范围 0–500")
    files, prices, pname, pcols, recs, rname, rcols, dishes, agg, total, prob = load(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "菜品成本卡.xlsx")
    doc = hk.new_path(out_dir / "成本卡打印版.docx")
    src = "＋".join(f.name for f in files)
    meta = []
    from datetime import date
    meta.append(f"数据来源：{src}（单价表「{pname}」、配方表「{rname}」），{date.today().isoformat()} 算的；"
                "采购价变了要重新跑。")

    write_xlsx(xls, dishes, agg, total, prob, a.target, a.round, a.rise, meta)
    write_docx(doc, dishes, agg, a.target, a.round, a.rise, src)

    print(f"读表：{src}")
    print(f"  单价表「{pname}」：{len(prices)} 种原料　配方表「{rname}」：{len(recs)} 行、{len(dishes)} 道菜")
    print(f"目标毛利率 {a.target:g}%　取整：{ROUND_DESC[a.round]}"
          + (f"　涨价测算：全部原料 +{a.rise:g}%" if a.rise else ""))

    print("\n一、成本卡（每道菜一份的原料成本）")
    rows = []
    for d in dishes:
        c = money(d["cost"]) + ("*" if d["state"] == "成本不完整" else "")
        rows.append([d["dish"], d["sell"], c, d["margin"], d["sug"], d["state"]])
    print_table(["菜品", "售价", "原料成本", "毛利率", "建议售价", "状态"],
                [[r[0], "—" if r[1] is None else f"{r[1]:g}", r[2], pct(r[3]),
                  "—" if r[4] is None else f"{r[4]:g}", r[5]] for r in rows])
    if any(d["state"] == "成本不完整" for d in dishes):
        print("  带 * 的成本只算了能算的行：缺单价或单位对不上的，先跑 check 补齐")

    loss = [d for d in dishes if d["state"] == "亏本"]
    print(f"\n二、亏本菜（毛利 < 0）：{len(loss)} 道")
    if loss:
        for d in loss:
            print(f"  · {d['dish']}：成本 {money(d['cost'])}，售价 {d['sell']:g}，"
                  f"毛利 {money(d['sell'] - d['cost'])}（{pct(d['margin'])}），按目标毛利应卖 {d['sug']:g}")
    else:
        print("  没有。")

    if a.rise:
        print(f"\n三、原料涨 {a.rise:g}% 之后")
        rr = sorted([d for d in dishes if d["cost_rise"] is not None],
                    key=lambda x: (-(x["margin_rise"] if x["margin_rise"] is not None else 9)))
        print_table(["菜品", "现售价", "新成本", "新毛利率", "原建议价", "新建议价", "要涨"],
                    [[d["dish"], f"{d['sell']:g}" if d["sell"] is not None else "—",
                      money(d["cost_rise"]), pct(d["margin_rise"]),
                      "—" if d["sug"] is None else f"{d['sug']:g}",
                      "—" if d["sug_rise"] is None else f"{d['sug_rise']:g}",
                      ("+" + f"{(d['sug_rise'] - d['sug']) / d['sug'] * 100:.1f}%")
                      if (d["sug"] and d["sug_rise"] and d["sug"] > 0) else "—"]
                     for d in rr])
        hurt = [d for d in rr if d["margin_rise"] is not None and d["margin_rise"] * 100 < a.target]
        print(f"  涨完掉到目标毛利以下的：{len(hurt)} 道" + ("：" + "、".join(d["dish"] for d in hurt)
                                                      if hurt else ""))

    top = agg[:6]
    print(f"\n四、原料金额（合计 {money(total)}，前 {len(top)} 名）")
    print_table(["原料", "计价单位", "金额", "占比", "菜品数"],
                [[x["mat"], x["unit"], money(x["money"]), pct(x["share"]), len(x["dishes"])] for x in top])

    bad = [p for p in prob if p[0] == "✘"]
    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条"
          + ("（先跑 check 看怎么改）" if bad else ""))
    for p in prob[:5]:
        print(f"  {p[0]} {p[1]}（第 {p[2]} 行）：{p[3]}")

    print("\n已生成：")
    print(f"  {xls}")
    print("    4 张表：成本总表（售价/成本/毛利/建议价/状态）、配方明细（逐行换算和成本）、"
          "原料汇总（一次备料要多少）、调价建议（现价和建议价对比）")
    print(f"  {doc}")
    print("    成本卡打印版：一道菜一页，带配方表、小计和建议售价，可直接打出来放厨房")
    print("\n只算原料成本，人工、房租、水电、平台抽成没算进去；建议价是保底价，不是最终定价。")
    return 0


def cmd_check(a):
    a.target = check_target(a.target)
    files, prices, pname, pcols, recs, rname, rcols, dishes, agg, total, prob = load(a)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"成本数据检查：{'＋'.join(f.name for f in files)}")
    print(f"单价表「{pname}」{len(prices)} 种原料　配方表「{rname}」{len(recs)} 行、{len(dishes)} 道菜")
    print("认清：" + "、".join(PRICE_NAME[k] for k in PRICE_ALIAS if k in pcols)
          + "　｜　" + "、".join(RECIPE_NAME[k] for k in RECIPE_ALIAS if k in rcols))
    for role in ("unit",):
        if role not in pcols:
            print("  ⚠ 单价表没有单位列：按表头里的「元/千克」猜的，每个原料最好单独写单位")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, nm, rn, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {nm}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话成本会算错、算不出")
    print()
    dump(warn, "⚠", "留意：数据缺口，影响毛利率的判断")
    print()
    dump(info, "·", "看情况：提醒一下，不算错")
    print(f"\n合计：{len(bad)} 条 ✘，{len(warn)} 条 ⚠，{len(info)} 条 ·")
    if bad:
        print("先把 ✘ 改掉再跑 cost；单位跨类、用量为 0、售价低于成本的，成本卡会不可信。")
    else:
        print("✘ 没有；可以跑 cost 出成本卡和打印版。")
    return 0


# ---------- 示例 ----------

SAMPLE_PRICE = [
    ("五花肉", "千克", 38.0, "整块 5 千克/件"),
    ("牛肉", "千克", 76.0, "冷冻牛柳 2.5 千克/件"),
    ("青椒", "千克", 8.0, "散装"),
    ("土豆", "千克", 4.5, "10 千克/袋"),
    ("大米", "千克", 6.0, "25 千克/袋"),
    ("鸡蛋", "千克", 11.0, "30 斤/箱"),
    ("食用油", "升", 12.0, "5 升/桶"),
    ("生抽", "升", 9.0, "1.9 升/瓶"),
    ("牛奶", "千克", 7.0, "1 升/盒，按千克算"),
    ("面粉", "千克", 5.0, "25 千克/袋"),
    ("白砂糖", "千克", 6.8, "1 千克/袋"),
    ("洋葱", "千克", 6.0, "散装"),
    ("番茄", "千克", 7.0, "散装"),
    ("生菜", "千克", 10.0, "散装"),
    ("可乐", "罐", 3.2, "330 毫升 × 24 罐/箱"),
]

SAMPLE_RECIPE = [
    ("青椒炒肉", "五花肉", 150, "克", 0.05, 28.0),
    ("青椒炒肉", "青椒", 100, "克", 0.10, None),
    ("青椒炒肉", "食用油", 15, "毫升", 0, None),
    ("青椒炒肉", "生抽", 8, "毫升", 0, None),
    ("黑椒牛柳", "牛肉", 180, "克", 0.08, 42.0),
    ("黑椒牛柳", "洋葱", 60, "克", 0.12, None),
    ("黑椒牛柳", "食用油", 15, "毫升", 0, None),
    ("黑椒牛柳", "生抽", 10, "毫升", 0, None),
    ("蛋炒饭", "大米", 150, "克", 0, 18.0),
    ("蛋炒饭", "鸡蛋", 60, "克", 0.03, None),
    ("蛋炒饭", "食用油", 12, "毫升", 0, None),
    ("蛋炒饭", "生抽", 5, "毫升", 0, None),
    ("番茄牛腩", "牛肉", 200, "克", 0.08, 15.0),
    ("番茄牛腩", "番茄", 150, "克", 0.10, None),
    ("番茄牛腩", "食用油", 10, "毫升", 0, None),
    ("土豆丝", "土豆", 200, "克", 0.15, 12.0),
    ("土豆丝", "土豆", 50, "克", 0.15, None),
    ("土豆丝", "青椒", 30, "克", 0.10, None),
    ("土豆丝", "食用油", 10, "毫升", 0, None),
    ("牛奶布丁", "牛奶", 200, "克", 0, 10.0),
    ("牛奶布丁", "白砂糖", 40, "克", 0, None),
    ("牛奶布丁", "面粉", 30, "克", 0.02, None),
    ("冰可乐", "可乐", 1, "罐", 0, 8.0),
    ("奶昔", "牛奶", 150, "毫升", 0, 12.0),
    ("奶昔", "白砂糖", 20, "克", 0, None),
    ("奶昔", "香草精", 2, "毫升", 0, None),
    ("清炒时蔬", "生菜", 0, "克", 0.10, 14.0),
    ("清炒时蔬", "食用油", 10, "毫升", 0, None),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "成本测算.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "成本测算.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    fill = PatternFill("solid", fgColor="DCE6F1")
    ws = wb.active
    ws.title = "原料单价"
    ws["A1"] = "原料单价表（示例，价格是编的，按最近一次采购价填）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["原料", "单位", "单价", "采购规格"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE_PRICE, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 3:
                c.number_format = "#,##0.00"
    for j, w in enumerate([14, 10, 10, 24], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("菜品配方")
    ws2["A1"] = "菜品配方表（示例：一道菜几行，售价只在第一行填）"
    ws2["A1"].font = Font(bold=True, size=12)
    head = ["菜品", "原料", "用量", "单位", "损耗率", "售价"]
    for j, h in enumerate(head, 1):
        c = ws2.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE_RECIPE, 3):
        for j, v in enumerate(row, 1):
            c = ws2.cell(i, j, v)
            if j == 5:
                c.number_format = "0%"
            elif j == 6:
                c.number_format = "#,##0.00"
    for j, w in enumerate([14, 12, 9, 8, 9, 9], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A3"
    wb.save(str(out))

    print(f"已存：{out}")
    print(f"两张表：原料单价 {len(SAMPLE_PRICE)} 种、菜品配方 {len(SAMPLE_RECIPE)} 行"
          f"（{len({r[0] for r in SAMPLE_RECIPE})} 道菜）。故意留了 5 处问题：")
    print("  1. 土豆丝：土豆分两行写（200 克 + 50 克），同一菜同一原料重复")
    print("  2. 奶昔：牛奶用量写成「毫升」，单价表按「千克」计，单位跨类")
    print("  3. 奶昔：香草精在单价表里没有")
    print("  4. 番茄牛腩：售价 15，原料成本约 17.7，亏本菜")
    print("  5. 清炒时蔬：生菜用量写成 0")
    print("\n青椒炒肉、黑椒牛柳、蛋炒饭、牛奶布丁、冰可乐是干净的，可以直接手算核对。")
    print("接着跑：check 成本测算.xlsx　和　cost 成本测算.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读单价表和配方表、能写成本卡 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写成本卡打印版 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    # 开发时 hk_route.py 在 _common 里，打包后在 scripts/ 里；按本技能目录找 routes.json
    local = Path(__file__).resolve().parent.parent / "references" / "routes.json"
    if local.exists():
        hk.ROOT = local.parent.parent
    p = argparse.ArgumentParser(prog="mc2.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    for name, helptext in (("cost", "出成本卡 Excel 和成本卡打印版 Word"),
                           ("check", "查数据：单位、用量、单价、重复行、售价低于成本")):
        c = s.add_parser(name, help=helptext)
        c.add_argument("files", nargs="*",
                       help="一个工作簿里放两张表，或者分别给单价表和配方表")
        c.add_argument("--price", help="原料单价表文件")
        c.add_argument("--recipe", help="菜品配方表文件")
        c.add_argument("--price-sheet", help="单价表在第几张工作表")
        c.add_argument("--recipe-sheet", help="配方表在第几张工作表")
        c.add_argument("--target", default=str(DFLT_TARGET),
                       help="目标毛利率，默认 60（也可以写 0.6）")
        c.add_argument("--round", default=DFLT_ROUND, choices=list(ROUND_DESC),
                       help="建议价的尾数取整规则，默认 point8（取到 x.8）")
        c.add_argument("--rise", type=float, default=0,
                       help="原料涨价百分比，如 10 表示全部原料涨 10%%")
        c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("sample", help="造一份示例成本测算表，故意留 5 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"cost": cmd_cost, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
