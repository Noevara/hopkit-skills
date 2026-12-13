"""跨境店铺商品资料巡检：读商品导出表（商品ID、标题、类目、价格、库存、图片数、属性填写数、
属性应填数、变体数、重量kg、状态），按平台规则核对标题字数上下限、标题关键词堆砌、图片数不足、
属性缺失、价格为 0 或过高过低（按类目中位数比）、库存为负、变体数 0、重量缺失、商品ID重复、
状态不在枚举；按类目汇总商品数、问题商品数、平均价格、平均图片数。
出巡检表（每条商品带问题标记）和待修清单（按问题类型分组）两份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("巡检按平台公开的商品规范比对，规则会变，以卖家后台当时的提示为准；"
            "价格异常按同类目商品的中位数比，不是平台的实际限价。")

Q2 = Decimal("0.01")
HUNDRED = Decimal("100")

# 平台默认规则：(平台名, 标题最少字, 标题最多字, 图片至少几张)
PLATFORMS = {
    "shopee": ("Shopee", 20, 120, 3),
    "amazon": ("Amazon", 1, 200, 3),
    "tiktok": ("TikTok Shop", 1, 255, 3),
}
PLATFORM_NOTE = {
    "shopee": "标题 20–120 字，主图至少 3 张",
    "amazon": "标题不超过 200 字，主图至少 3 张",
    "tiktok": "标题不超过 255 字，主图至少 3 张",
}

# ---------- 表头 ----------

PROD_ALIASES = {
    "id": ("商品id", "商品编号", "商品编码", "产品id", "宝贝id", "skuid", "itemid", "sku"),
    "title": ("标题", "商品标题", "产品标题", "商品名称", "名称", "宝贝标题"),
    "cat": ("类目", "商品类目", "类目名称", "分类", "品类", "一级类目", "category"),
    "price": ("价格", "售价", "商品价格", "销售价", "单价", "零售价"),
    "stock": ("库存", "库存数", "库存数量", "可售库存", "剩余库存"),
    "images": ("图片数", "图片数量", "主图数", "主图数量", "图片"),
    "attrs": ("属性填写数", "已填属性数", "属性已填", "填写属性数", "属性填写"),
    "need": ("属性应填数", "应填属性数", "属性总数", "属性应填", "必填属性数"),
    "variants": ("变体数", "变体数量", "规格数", "sku数", "规格数量"),
    "weight": ("重量kg", "重量", "毛重", "商品重量", "重量（kg）", "毛重kg"),
    "status": ("状态", "商品状态", "上下架状态", "售卖状态", "上架状态"),
}
PROD_ORDER = ["id", "title", "cat", "price", "stock", "images", "attrs", "need",
              "variants", "weight", "status"]
PROD_NAME = {"id": "商品ID", "title": "标题", "cat": "类目", "price": "价格", "stock": "库存",
             "images": "图片数", "attrs": "属性填写数", "need": "属性应填数",
             "variants": "变体数", "weight": "重量kg", "status": "状态"}

STATUS_OK = {"在售": ("在售", "上架", "已上架", "销售中", "售卖中", "在卖", "active", "online"),
             "下架": ("下架", "已下架", "停售", "下架中", "暂停销售", "offline", "inactive"),
             "待审": ("待审", "待审核", "审核中", "待审核中", "待发布", "pending", "review")}
STATUS_LIST = ["在售", "下架", "待审"]

# 英文里不算堆砌的功能词
STOP_EN = {"the", "and", "for", "with", "from", "your", "this", "that", "of", "to", "in",
           "on", "by", "or", "an", "a", "is", "are", "it", "at", "as", "be", "we", "you"}

# 问题类型：键 → (级别, 名称, 怎么改)
RULES = {
    "id_empty": ("✘", "商品ID为空", "补上商品ID：重复检查、待修清单都靠它对应到后台的商品"),
    "id_dup": ("⚠", "商品ID重复", "同一商品导出两次了：留一行，或者确认是不是同一个 ID 的两个变体"),
    "title_empty": ("✘", "标题为空", "补一个能说清品名和卖点的主标题，别只写型号"),
    "title_short": ("⚠", "标题过短", "标题加上核心词、规格、适用场景；太短搜不到"),
    "title_long": ("✘", "标题过长", "平台会截断或直接拒收：删掉重复词和无关修饰"),
    "title_stuff": ("⚠", "标题堆砌", "同一个词最多出现两次：换成同义词或把无关的关键词删掉"),
    "img_lack": ("⚠", "图片不足", "补主图：白底主图、场景图、细节图、尺寸图都要有"),
    "attr_lack": ("⚠", "属性缺失", "把没填的属性补全：类目筛选和搜索都靠属性"),
    "price_empty": ("⚠", "价格为空", "填上价格：没有价格的商品上不了架"),
    "price_zero": ("✘", "价格为 0", "0 元会被平台判为异常低价或直接下架，填真实售价"),
    "price_low": ("⚠", "价格过低", "核对是不是漏了小数点或填了成本价；比同类目低太多会被判异常"),
    "price_high": ("⚠", "价格过高", "核对是不是填了整箱价或多了个 0；比同类目高太多没人下单"),
    "stock_neg": ("✘", "库存为负", "库存不能为负：卖超了就补货或改成 0 后下架"),
    "variant_none": ("⚠", "变体数为 0", "有颜色、尺码、规格的就建变体；没有变体的商品转化会差"),
    "weight_missing": ("⚠", "重量缺失", "填上重量（kg）：跨境运费按重量算，缺了算不出运费"),
    "status_bad": ("✘", "状态不认识", "只能填 在售 / 下架 / 待审（也认 上架、停售、审核中）"),
    "cat_empty": ("·", "类目为空", "补上类目：按类目比价格、做汇总都要用"),
}
RULE_ORDER = ["id_empty", "id_dup", "title_empty", "title_short", "title_long", "title_stuff",
              "img_lack", "attr_lack", "price_empty", "price_zero", "price_low", "price_high",
              "stock_neg", "variant_none", "weight_missing", "status_bad", "cat_empty"]
LV_RANK = {"✘": 0, "⚠": 1, "·": 2}


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def _na(aliases):
    return {k: [norm(a) for a in v] for k, v in aliases.items()}


# ---------- 读文件 ----------

def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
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
        if sheet:
            if sheet not in wb.sheetnames:
                raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(wb.sheetnames)}")
            names = [sheet]
        else:
            names = list(wb.sheetnames)
        out = []
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


# ---------- 数字 ----------

def parse_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip().replace(",", "").replace("，", "")
    if not s:
        return None
    s = s.replace("¥", "").replace("￥", "").replace("元", "").strip()
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(kg|KG|Kg|g|克|千克|公斤)", s)
    if m:
        x = Decimal(m.group(1))
        return (x / Decimal("1000")).quantize(Decimal("0.0001")) if m.group(2) in ("g", "克") else x
    try:
        return Decimal(s)
    except InvalidOperation:
        return None


def d2(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Q2, rounding=ROUND_HALF_UP)


def div(a, b):
    if b is None or b == 0:
        return None
    return (Decimal(a) / Decimal(b)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def median(vals):
    v = sorted(vals)
    n = len(v)
    if n == 0:
        return None
    if n % 2:
        return v[n // 2]
    return (v[n // 2 - 1] + v[n // 2]) / Decimal(2)


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def pct(x):
    return "—" if x is None else f"{float(x) * 100:.1f}%"


# ---------- 表头识别 ----------

def detect_columns(headers, aliases, order):
    hs = [norm(h) for h in headers]
    na = _na(aliases)
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in na[role]:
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
            hit = [a for a in na[role] if a and a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def score_prod(cols):
    if "id" not in cols and "title" not in cols:
        return -1
    if "title" not in cols:
        return -1
    return (len(cols) + (2 if "id" in cols else 0) + (2 if "price" in cols else 0)
            + (2 if "stock" in cols else 0) + (2 if "status" in cols else 0))


def find_prod_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, PROD_ALIASES, PROD_ORDER)
        sc = score_prod(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


def pick_status(raw):
    t = norm(raw)
    if not t:
        return None
    for canon in STATUS_LIST:
        if t == norm(canon) or t in [norm(x) for x in STATUS_OK[canon]]:
            return canon
    return None


# ---------- 解析 ----------

def parse_products(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        title = str(g("title") or "").strip()
        pid = str(g("id") or "").strip()
        if not pid and not title:
            continue
        if pid.startswith(("合计", "小计", "总计")) or title.startswith(("合计", "小计", "总计")):
            continue
        out.append({
            "row": i + 1,
            "id": pid,
            "title": title,
            "cat": str(g("cat") or "").strip(),
            "price_raw": str(g("price") if g("price") is not None else "").strip(),
            "price": parse_num(g("price")),
            "stock_raw": str(g("stock") if g("stock") is not None else "").strip(),
            "stock": parse_num(g("stock")),
            "images": parse_num(g("images")),
            "attrs": parse_num(g("attrs")),
            "need": parse_num(g("need")),
            "variants": parse_num(g("variants")),
            "weight_raw": str(g("weight") if g("weight") is not None else "").strip(),
            "weight": parse_num(g("weight")),
            "status_raw": str(g("status") or "").strip(),
            "status": pick_status(g("status")),
        })
    return out


# ---------- 堆砌 ----------

def title_tokens(t):
    toks = []
    low = t.lower()
    for w in re.findall(r"[a-z][a-z0-9]*", low):
        if len(w) >= 2 and w not in STOP_EN:
            toks.append(w)
    for run in re.findall(r"[一-鿿]+", low):
        for n in (2, 3, 4):
            if len(run) >= n:
                toks.extend(run[i:i + n] for i in range(len(run) - n + 1))
    return toks


def find_stuffing(title):
    """同一个词出现 ≥3 次算堆砌；只留最长的那个词，免得「无线」「无线充电」一起报。"""
    toks = title_tokens(title)
    cnt = {}
    for w in toks:
        cnt[w] = cnt.get(w, 0) + 1
    hits = [(w, c) for w, c in cnt.items() if c >= 3]
    hits.sort(key=lambda x: (-len(x[0]), -x[1], x[0]))
    keep = []
    for w, c in hits:
        if any(w != k and w in k for k, _ in keep):
            continue
        keep.append((w, c))
    keep.sort(key=lambda x: (-x[1], -len(x[0])))
    return keep[:3]


# ---------- 计算 ----------

def analyze(products, r):
    prices = {}
    for p in products:
        if p["cat"] and p["price"] is not None:
            prices.setdefault(p["cat"], []).append(p["price"])
    med = {c: median(v) for c, v in prices.items()}

    seen = {}
    rows = []
    for p in products:
        e = dict(p)
        e["issues"] = []

        def add(key, text):
            lv, name, _fix = RULES[key]
            e["issues"].append({"key": key, "lv": lv, "name": name, "text": text})

        if not e["id"]:
            add("id_empty", "商品ID为空")
        elif e["id"] in seen:
            add("id_dup", f"和第 {seen[e['id']]} 行的商品ID相同")
        else:
            seen[e["id"]] = e["row"]

        tl = len(e["title"])
        if tl == 0:
            add("title_empty", "标题为空")
        elif tl < r["min_title"]:
            add("title_short", f"标题 {tl} 字，少于 {r['min_title']} 字")
        elif tl > r["max_title"]:
            add("title_long", f"标题 {tl} 字，超过 {r['max_title']} 字")
        if e["title"]:
            st = find_stuffing(e["title"])
            if st:
                add("title_stuff", "重复 " + "、".join(f"「{w}」{c} 次" for w, c in st))

        img = int(e["images"]) if e["images"] is not None else 0
        if img < r["min_images"]:
            add("img_lack", f"图片 {img} 张，少于 {r['min_images']} 张")

        if e["attrs"] is not None and e["need"] is not None and e["need"] > 0:
            if e["attrs"] < e["need"]:
                add("attr_lack", f"属性只填了 {int(e['attrs'])}/{int(e['need'])} 项")

        m = med.get(e["cat"])
        if e["price"] is None:
            add("price_empty", f"价格为空：{e['price_raw'] or '（空）'}")
        elif e["price"] == 0:
            add("price_zero", "价格为 0")
        elif m is not None and m > 0:
            low = m * r["low_ratio"]
            high = m * r["high_ratio"]
            if e["price"] < low:
                add("price_low", f"价格 {money(e['price'])}，低于类目「{e['cat']}」中位数 "
                                 f"{money(m)} 的 {float(r['low_ratio']) * 100:.0f}%（{money(low)}）")
            elif e["price"] > high:
                add("price_high", f"价格 {money(e['price'])}，高于类目「{e['cat']}」中位数 "
                                  f"{money(m)} 的 {float(r['high_ratio']):.0f} 倍（{money(high)}）")

        if e["stock"] is not None and e["stock"] < 0:
            add("stock_neg", f"库存为负：{e['stock']}")
        if e["variants"] is not None and e["variants"] == 0:
            add("variant_none", "变体数为 0")
        if e["weight"] is None or e["weight"] <= 0:
            add("weight_missing", f"重量没填或为 0：{e['weight_raw'] or '（空）'}")
        if e["status"] is None:
            add("status_bad", f"状态不认识：{e['status_raw'] or '（空）'}")
        if not e["cat"]:
            add("cat_empty", "类目为空")

        e["lv"] = min((i["lv"] for i in e["issues"]), key=lambda x: LV_RANK[x], default="")
        e["n"] = len(e["issues"])
        rows.append(e)

    by_cat = {}
    for e in rows:
        a = by_cat.setdefault(e["cat"] or "未填类目",
                              {"n": 0, "bad": 0, "price": Decimal(0), "pn": 0,
                               "img": Decimal(0), "in": 0})
        a["n"] += 1
        if e["issues"]:
            a["bad"] += 1
        if e["price"] is not None:
            a["price"] += e["price"]
            a["pn"] += 1
        if e["images"] is not None:
            a["img"] += e["images"]
            a["in"] += 1
    for a in by_cat.values():
        a["avg_price"] = d2(a["price"] / a["pn"]) if a["pn"] else None
        a["avg_img"] = (a["img"] / a["in"]).quantize(Decimal("0.1"), ROUND_HALF_UP) if a["in"] else None
        a["bad_rate"] = div(a["bad"], a["n"])

    by_type = {}
    for e in rows:
        for i in e["issues"]:
            by_type.setdefault(i["key"], []).append(e)

    return {"rows": rows, "by_cat": by_cat, "by_type": by_type, "median": med,
            "n": len(rows),
            "bad": sum(1 for e in rows if e["issues"]),
            "hard": sum(1 for e in rows if e["lv"] == "✘"),
            "warn": sum(1 for e in rows if e["lv"] == "⚠"),
            "issues": sum(e["n"] for e in rows)}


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"[-—\d,.%]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "blue": PatternFill("solid", fgColor="DDEBF7"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "Font": Font,
    }


def _head(ws, row, head, st):
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = st["Font"](bold=True)
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["box"]


def _widths(ws, widths):
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def _note_sheet(wb, title, notes):
    st = _styles()
    ws = wb.create_sheet(title)
    ws["A1"] = title
    ws["A1"].font = st["Font"](bold=True, size=12)
    for i, (k, v) in enumerate(notes, 3):
        ws.cell(i, 1, k).font = st["Font"](bold=True)
        ws.cell(i, 2, v)
        ws.cell(i, 1).border = st["box"]
        ws.cell(i, 2).border = st["box"]
        ws.cell(i, 2).alignment = st["wrap"]
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 84
    return ws


def build_inspect(out, res, meta):
    from openpyxl import Workbook
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "商品巡检"
    head = ["序号", "商品ID", "标题", "类目", "价格", "库存", "图片数", "属性（填/应填）",
            "变体数", "重量kg", "状态", "问题数", "最高级别", "问题明细"]
    ws.append([f"商品资料巡检（{meta['platform']}，商品 {res['n']} 个，"
               f"有问题 {res['bad']} 个）"])
    ws["A1"].font = st["Font"](bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, st)
    r0 = 4
    for i, e in enumerate(res["rows"], 1):
        attr = ""
        if e["attrs"] is not None or e["need"] is not None:
            attr = f"{e['attrs'] if e['attrs'] is not None else '—'}/" \
                   f"{e['need'] if e['need'] is not None else '—'}"
        ws.append([i, e["id"], e["title"], e["cat"],
                   None if e["price"] is None else float(e["price"]),
                   None if e["stock"] is None else float(e["stock"]),
                   None if e["images"] is None else int(e["images"]),
                   attr,
                   None if e["variants"] is None else int(e["variants"]),
                   None if e["weight"] is None else float(e["weight"]),
                   e["status"] or e["status_raw"] or "",
                   e["n"], e["lv"] or "—",
                   "；".join(i2["text"] for i2 in e["issues"])])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = st["box"]
        ws.cell(r, 5).number_format = "#,##0.00"
        if e["lv"] == "✘":
            fill = st["red"]
        elif e["lv"] == "⚠":
            fill = st["yellow"]
        elif e["lv"] == "·":
            fill = st["blue"]
        else:
            fill = None
        if fill:
            for j in (12, 13, 14):
                ws.cell(r, j).fill = fill
    tot = r0 + len(res["rows"])
    ws.cell(tot, 1, "合计").font = st["Font"](bold=True)
    ws.cell(tot, 2, f"{res['n']} 个").font = st["Font"](bold=True)
    ws.cell(tot, 12, res["issues"]).font = st["Font"](bold=True)
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = st["Font"](bold=True)
        ws.cell(tot, j).fill = st["green"]
        ws.cell(tot, j).border = st["box"]
    _widths(ws, [6, 16, 46, 12, 10, 9, 8, 13, 8, 9, 9, 8, 9, 56])
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("类目汇总")
    head2 = ["类目", "商品数", "问题商品数", "问题率", "平均价格", "平均图片数"]
    ws2.append(head2)
    _head(ws2, 1, head2, st)
    order = sorted(res["by_cat"].items(), key=lambda kv: (-kv[1]["n"], kv[0]))
    for i, (cat, a) in enumerate(order, 2):
        ws2.append([cat, a["n"], a["bad"],
                    None if a["bad_rate"] is None else float(a["bad_rate"]),
                    None if a["avg_price"] is None else float(a["avg_price"]),
                    None if a["avg_img"] is None else float(a["avg_img"])])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = st["box"]
        ws2.cell(i, 4).number_format = "0.0%"
        ws2.cell(i, 5).number_format = "#,##0.00"
    _widths(ws2, [20, 9, 11, 9, 12, 12])

    _note_sheet(wb, "口径说明", meta["notes"])
    wb.save(str(out))
    return res["n"]


def build_fix(out, res, meta):
    from openpyxl import Workbook
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "待修清单"
    head = ["问题类型", "级别", "商品ID", "标题", "类目", "说明", "怎么改"]
    ws.append(["待修清单（按问题类型分组，✘ 先修）"])
    ws["A1"].font = st["Font"](bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, st)
    r = 4
    for key in RULE_ORDER:
        items = res["by_type"].get(key)
        if not items:
            continue
        lv, name, fix = RULES[key]
        c = ws.cell(r, 1, f"【{name}】{len(items)} 个商品")
        c.font = st["Font"](bold=True)
        c.fill = st["blue"]
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = st["box"]
            ws.cell(r, j).fill = st["blue"]
        r += 1
        for e in items:
            detail = next((i["text"] for i in e["issues"] if i["key"] == key), "")
            ws.cell(r, 1, name)
            ws.cell(r, 2, lv)
            ws.cell(r, 3, e["id"])
            ws.cell(r, 4, e["title"])
            ws.cell(r, 5, e["cat"])
            ws.cell(r, 6, detail)
            ws.cell(r, 7, fix)
            for j in range(1, len(head) + 1):
                ws.cell(r, j).border = st["box"]
                ws.cell(r, j).alignment = st["wrap"]
            if lv == "✘":
                ws.cell(r, 2).fill = st["red"]
            elif lv == "⚠":
                ws.cell(r, 2).fill = st["yellow"]
            r += 1
    if r == 4:
        ws.cell(4, 1, "没发现问题。")
    _widths(ws, [14, 7, 16, 42, 12, 40, 40])
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("问题统计")
    head2 = ["问题类型", "级别", "涉及商品数", "占全部商品", "怎么改"]
    ws2.append(head2)
    _head(ws2, 1, head2, st)
    i = 2
    for key in RULE_ORDER:
        items = res["by_type"].get(key, [])
        if not items:
            continue
        lv, name, fix = RULES[key]
        ws2.cell(i, 1, name)
        ws2.cell(i, 2, lv)
        ws2.cell(i, 3, len(items))
        ws2.cell(i, 4, None if not res["n"] else float(div(len(items), res["n"])))
        ws2.cell(i, 5, fix)
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = st["box"]
            ws2.cell(i, j).alignment = st["wrap"]
        ws2.cell(i, 4).number_format = "0.0%"
        if lv == "✘":
            ws2.cell(i, 2).fill = st["red"]
        elif lv == "⚠":
            ws2.cell(i, 2).fill = st["yellow"]
        i += 1
    _widths(ws2, [16, 7, 11, 11, 56])

    _note_sheet(wb, "口径说明", meta["notes"])
    wb.save(str(out))
    return len(res["by_type"])


# ---------- 命令 ----------

def load_products(f, sheet=None):
    sheets = open_book(f, sheet)
    if sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_prod_header(rows)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("没找到商品表：表头里至少要有「标题」一列（最好还有商品ID、价格、库存、状态）")
        name, rows = best[1]
    hrow, cols, sc = find_prod_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到商品表头：至少要有「标题」，"
                           "表头放在前几行，别合并单元格")
    return name, rows, hrow, cols


def rules_from(a):
    plat = (a.platform or "shopee").strip().lower()
    if plat not in PLATFORMS:
        raise hk.UserError(f"--platform 只认 {' / '.join(PLATFORMS)}：{a.platform}")
    _name, tmin, tmax, imin = PLATFORMS[plat]
    if a.min_title is not None:
        tmin = a.min_title
    if a.max_title is not None:
        tmax = a.max_title
    if a.min_images is not None:
        imin = a.min_images
    low = Decimal(str(a.low_ratio))
    high = Decimal(str(a.high_ratio))
    if tmin < 0 or tmax <= 0 or tmin > tmax:
        raise hk.UserError(f"标题字数范围不对：最少 {tmin}、最多 {tmax}")
    if imin < 0:
        raise hk.UserError("--min-images 不能为负")
    if not (0 < low < 1):
        raise hk.UserError("--low-ratio 要写 0–1 之间的小数（比如 0.1 表示中位数的 10%）")
    if high <= 1:
        raise hk.UserError("--high-ratio 要大于 1（比如 10 表示中位数的 10 倍）")
    return {"platform": PLATFORMS[plat][0], "plat_key": plat, "min_title": tmin,
            "max_title": tmax, "min_images": imin, "low_ratio": low, "high_ratio": high}


def title_span(r):
    """标题字数范围怎么写好看：有下限的写 20–120 字，没下限的写 ≤200 字。"""
    if r["min_title"] > 1:
        return f"{r['min_title']}–{r['max_title']} 字"
    return f"≤{r['max_title']} 字"


def notes_for(r):
    return [
        ("平台规则", f"{r['platform']}：标题 {title_span(r)}"
                     f"（--min-title / --max-title 可改），主图至少 {r['min_images']} 张"),
        ("标题字数", "按字符数算，空格和一个汉字都算一个字符；--platform 只影响默认的上下限"),
        ("标题堆砌", "同一个词出现 3 次及以上；中文按 2–4 字的词组比，英文按单词比，"
                     "只报最长的那个词；the、and、for 这类功能词不算"),
        ("图片不足", f"图片数少于 {r['min_images']} 张；空着按 0 张算"),
        ("属性缺失", "属性填写数 < 属性应填数；应填数为 0 或空着的商品不查这一项"),
        ("价格异常", f"价格为 0 算 ✘；低于同类目中位数 {float(r['low_ratio']) * 100:.0f}% "
                     f"或高于 {float(r['high_ratio']):.0f} 倍算 ⚠；类目里只有 1 个商品时比不出来"),
        ("中位数", "按类目把价格从小到大排，取中间那个；偶数个取中间两个的平均；0 元的也参与计算"),
        ("库存为负", "库存不能为负；卖超了补货或改成 0 后下架"),
        ("变体数为 0", "只有颜色、尺码、规格的商品才需要变体；确实没有的忽略这条提醒"),
        ("重量缺失", "重量为空或 ≤0 都算缺失；跨境运费按重量算，缺了报不出运费"),
        ("状态枚举", "只认 在售 / 下架 / 待审（别名：上架、停售、审核中）"),
        ("不改数", "脚本不改用户的数，也不改后台；按巡检表和待修清单回后台改"),
    ]


def cmd_inspect(a):
    r = rules_from(a)
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheet, rows, hrow, cols = load_products(f, a.sheet)
    products = parse_products(rows, hrow, cols)
    if not products:
        raise hk.UserError(f"「{sheet}」里只有表头，没有商品；先跑 sample 看看表该怎么填")
    res = analyze(products, r)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls1 = hk.new_path(out_dir / "巡检表.xlsx")
    xls2 = hk.new_path(out_dir / "待修清单.xlsx")
    meta = {
        "platform": r["platform"],
        "note": (f"数据来源：{f.name}（工作表「{sheet}」）；平台 {r['platform']}，"
                 f"标题 {title_span(r)}，主图至少 {r['min_images']} 张；"
                 "价格异常按同类目中位数比。"),
        "notes": notes_for(r),
    }
    build_inspect(xls1, res, meta)
    build_fix(xls2, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(PROD_NAME[c] for c in PROD_ORDER if c in cols))
    print(f"平台规则：{r['platform']}　标题 {title_span(r)}　"
          f"主图至少 {r['min_images']} 张　价格按类目中位数 {float(r['low_ratio']) * 100:.0f}%–"
          f"{float(r['high_ratio']):.0f} 倍比")
    print(f"\n商品 {res['n']} 个，类目 {len(res['by_cat'])} 个；有问题 {res['bad']} 个"
          f"（✘ {res['hard']}、⚠ {res['warn']}），问题条目 {res['issues']} 条")

    print("\n按类目：")
    crows = []
    for cat, x in sorted(res["by_cat"].items(), key=lambda kv: (-kv[1]["n"], kv[0])):
        crows.append([cat[:14], str(x["n"]), str(x["bad"]), pct(x["bad_rate"]),
                      money(x["avg_price"]), "—" if x["avg_img"] is None else f"{x['avg_img']}"])
    print_table(["类目", "商品数", "问题商品", "问题率", "平均价格", "平均图片数"], crows)

    print("\n按问题类型：")
    prows = []
    for key in RULE_ORDER:
        items = res["by_type"].get(key)
        if not items:
            continue
        prows.append([RULES[key][1], RULES[key][0], str(len(items)),
                      pct(div(len(items), res["n"]))])
    print_table(["问题类型", "级别", "商品数", "占比"], prows)

    print("\n已生成：")
    print(f"  {xls1}\n    商品巡检（逐条问题标记）+ 类目汇总 + 口径说明")
    print(f"  {xls2}\n    待修清单（按问题类型分组）+ 问题统计")
    print("\n改过后台资料之后重新导出一份再跑，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    if not getattr(a, "file", None):
        return 0 if selftest() else 1
    try:
        r = rules_from(a)
        f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
        sheet, rows, hrow, cols = load_products(f, a.sheet)
        products = parse_products(rows, hrow, cols)
        res = analyze(products, r)
        print(f"商品检查：{f.name}（工作表「{sheet}」）　商品 {len(products)} 个")
        print("认出列：" + "、".join(PROD_NAME[c] for c in PROD_ORDER if c in cols))
        print(f"平台规则：{r['platform']}　标题 {title_span(r)}　"
              f"主图至少 {r['min_images']} 张")
        print()
        bad = [e for e in res["rows"] if e["lv"] == "✘"]
        warn = [e for e in res["rows"] if e["lv"] == "⚠"]
        info = [e for e in res["rows"] if e["lv"] == "·"]

        def dump(items, tag, head):
            if not items:
                print(f"{tag} {head}（0）")
                return
            print(f"{tag} {head}（{len(items)}）")
            for n, e in enumerate(items, 1):
                print(f"  {n}. {e['id'] or '（没写商品ID）'}（第 {e['row']} 行）　"
                      + "；".join(i["text"] for i in e["issues"]))
                key = next(i["key"] for i in e["issues"] if i["lv"] == tag)
                print(f"     怎么改：{RULES[key][2]}")

        dump(bad, "✘", "必须改：平台会拒收或下架")
        print()
        dump(warn, "⚠", "留意：能上架，但流量和转化会吃亏")
        if info:
            print()
            dump(info, "·", "看情况")
        print()
        if res["issues"] == 0:
            print("没发现问题。")
        print(f"合计：商品 {res['n']} 个，问题商品 {res['bad']} 个，✘ {res['hard']} 个、"
              f"⚠ {res['warn']} 个，问题条目 {res['issues']} 条")
        if res["hard"]:
            print("先把 ✘ 改掉（大概率会被平台拒收），再跑 inspect 出巡检表。")
        else:
            print("✘ 没有；可以跑 inspect 出巡检表和待修清单。")
    except hk.UserError as e:
        print(f"✘ 表读不了：{e}")
        return 2
    return 0


# ---------- 自检 ----------

def _prod(row, pid, title, cat="手机配件", price=100, stock=10, images=5, attrs=5,
          need=5, variants=2, weight=0.2, status="在售"):
    return {"row": row, "id": pid, "title": title, "cat": cat,
            "price_raw": "" if price is None else str(price),
            "price": None if price is None else Decimal(str(price)),
            "stock_raw": str(stock), "stock": None if stock is None else Decimal(str(stock)),
            "images": None if images is None else Decimal(str(images)),
            "attrs": None if attrs is None else Decimal(str(attrs)),
            "need": None if need is None else Decimal(str(need)),
            "variants": None if variants is None else Decimal(str(variants)),
            "weight_raw": "" if weight is None else str(weight),
            "weight": None if weight is None else Decimal(str(weight)),
            "status_raw": status, "status": pick_status(status)}


def _rules(plat="shopee", **kw):
    _n, tmin, tmax, imin = PLATFORMS[plat]
    return {"platform": PLATFORMS[plat][0], "plat_key": plat,
            "min_title": kw.get("min_title", tmin), "max_title": kw.get("max_title", tmax),
            "min_images": kw.get("min_images", imin),
            "low_ratio": Decimal(str(kw.get("low_ratio", "0.1"))),
            "high_ratio": Decimal(str(kw.get("high_ratio", "10")))}


def selftest():
    print("内置例子自检（跨境店铺商品资料巡检）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    LONG = "Protective Shockproof Clear Silicone Back Cover Case for Smartphone Daily Use Durable"
    TOO_LONG = LONG + " " + "Extra Compatible Accessory Bundle Kit" * 4

    print("\n例子 1：15 个商品，类目都是手机配件，价格 12 个 100、1 个 5、1 个 2000、1 个 0")
    prods = [
        _prod(4, "P01", "Wireless Earbuds Bluetooth 5.3 Charging Case for Android"),
        _prod(5, "P02", "Phone Case Clear Case Silicone Case"),
        _prod(6, "P03", "好壳"),
        _prod(7, "P04", LONG, price=100),
        _prod(8, "P05", LONG, price=5),
        _prod(9, "P06", LONG, price=2000),
        _prod(10, "P07", LONG, price=0),
        _prod(11, "P01", LONG),
        _prod(12, "P09", LONG, stock=-3),
        _prod(13, "P10", LONG, images=2),
        _prod(14, "P11", LONG, attrs=4, need=8),
        _prod(15, "P12", LONG, variants=0),
        _prod(16, "P13", LONG, weight=None),
        _prod(17, "P14", LONG, status="预售"),
        _prod(18, "P15", TOO_LONG),
    ]
    r = _rules()
    res = analyze(prods, r)
    ok(res["median"]["手机配件"] == Decimal("100"),
       f"类目中位数 = {res['median']['手机配件']}（应 100）")

    def keys_of(pid, rowno=None):
        for e in res["rows"]:
            if e["id"] == pid and (rowno is None or e["row"] == rowno):
                return [i["key"] for i in e["issues"]]
        return []

    ok(keys_of("P01", 4) == [], f"P01 一条问题都没有（实际 {keys_of('P01', 4)}）")
    ok("title_stuff" in keys_of("P02"), "P02「Case」出现 3 次 → 报标题堆砌")
    stuff = [i["text"] for e in res["rows"] if e["id"] == "P02" for i in e["issues"] if i["key"] == "title_stuff"]
    ok(bool(stuff) and "case" in stuff[0], f"堆砌提示里写明是哪个词：{stuff}")
    ok("title_short" in keys_of("P03"), "P03 标题「好壳」2 字 → 报标题过短")
    ok("price_low" in keys_of("P05"), "P05 价格 5，低于中位数 100 的 10%（10）→ 报价格过低")
    ok("price_high" in keys_of("P06"), "P06 价格 2000，高于中位数 100 的 10 倍（1000）→ 报价格过高")
    ok("price_zero" in keys_of("P07"), "P07 价格为 0 → 报价格为 0")
    ok("id_dup" in keys_of("P01", 11), "P07 和 P01 同 ID → 报商品ID重复，行号指到第 11 行")
    ok("stock_neg" in keys_of("P09"), "P09 库存 −3 → 报库存为负")
    ok("img_lack" in keys_of("P10"), "P10 图片 2 张 → 报图片不足（最少 3 张）")
    ok("attr_lack" in keys_of("P11"), "P11 属性 4/8 → 报属性缺失")
    ok("variant_none" in keys_of("P12"), "P12 变体数 0 → 报变体数为 0")
    ok("weight_missing" in keys_of("P13"), "P13 重量空 → 报重量缺失")
    ok("status_bad" in keys_of("P14"), "P14 状态「预售」→ 报状态不认识")
    ok("title_long" in keys_of("P15"), f"P15 标题 {len(TOO_LONG)} 字 → 报标题过长（上限 120）")
    ok(res["bad"] == 13, f"问题商品 13 个（15 个里 P01、P04 没问题，实际 {res['bad']}）")
    ok(res["hard"] == 4, f"✘ 4 个：价格 0、库存为负、状态不认识、标题过长（实际 {res['hard']}）")

    print("\n例子 2：按类目汇总")
    a = res["by_cat"]["手机配件"]
    ok(a["n"] == 15, f"手机配件 15 个（实际 {a['n']}）")
    ok(a["bad"] == 13, f"其中 13 个有问题（实际 {a['bad']}）")
    ok(a["avg_price"] == Decimal("213.67"),
       f"平均价格 = (100×12 + 5 + 2000 + 0) ÷ 15 = {a['avg_price']}（应 213.67）")
    ok(a["avg_img"] == Decimal("4.8"), f"平均图片数 = (5×14 + 2) ÷ 15 = {a['avg_img']}（应 4.8）")

    print("\n例子 3：换平台 / 改阈值")
    res_amz = analyze([_prod(4, "P03", "好壳")], _rules("amazon"))
    ok("title_short" not in [i["key"] for e in res_amz["rows"] for i in e["issues"]],
       "Amazon 默认没有标题下限，「好壳」不再报过短")
    res_tk = analyze([_prod(4, "P15", TOO_LONG)], _rules("tiktok"))
    tk_long = "title_long" in [i["key"] for e in res_tk["rows"] for i in e["issues"]]
    ok(tk_long == (len(TOO_LONG) > 255),
       f"TikTok 上限 255 字，{len(TOO_LONG)} 字的标题按 TikTok 规则{'报' if tk_long else '不报'}过长")
    res_img = analyze([_prod(4, "P10", LONG, images=4)], _rules(min_images=5))
    ok("img_lack" in [i["key"] for e in res_img["rows"] for i in e["issues"]],
       "--min-images 5 时，4 张图也报图片不足")
    res_min = analyze([_prod(4, "P02", "Phone Case Clear Case Silicone Case")], _rules(min_title=60))
    ok("title_short" in [i["key"] for e in res_min["rows"] for i in e["issues"]],
       "--min-title 60 时，33 字的标题报过短")

    print("\n例子 4：单类目只有一个商品时比不出价格高低")
    res_one = analyze([_prod(4, "X1", LONG, cat="唯一类目", price=8888)], _rules())
    ok("price_high" not in [i["key"] for e in res_one["rows"] for i in e["issues"]],
       "类目里只有 1 个商品，中位数就是它自己，不报价格异常")

    print("\n例子 5：状态别名")
    ok(pick_status("已上架") == "在售" and pick_status("停售") == "下架" and pick_status("审核中") == "待审",
       "已上架→在售、停售→下架、审核中→待审")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return False
    print("自检全部通过：中位数、标题过短/过长/堆砌、图片不足、属性缺失、价格 0/过低/过高、"
          "库存为负、ID 重复、重量缺失、状态枚举、换平台和改阈值都对。")
    return True


# ---------- 示例 ----------

SAMPLE_ROWS = [
    # (商品ID, 标题, 类目, 价格, 库存, 图片数, 属性填写, 属性应填, 变体数, 重量kg, 状态, 备注)
    ("SP1001", "Wireless Earbuds Bluetooth 5.3 In-Ear Stereo Headphones with Charging Case",
     "耳机", 25.9, 120, 5, 8, 8, 3, 0.15, "在售", ""),
    ("SP1002", "TWS Bluetooth Earbuds Waterproof Sport Headphones Touch Control",
     "耳机", 19.9, 80, 4, 7, 8, 2, 0.12, "在售", ""),
    ("SP1003", "Wired Earphone 3.5mm HiFi Bass In-Ear Headset with Mic",
     "耳机", 6.5, 200, 4, 8, 8, 1, 0.05, "在售", ""),
    ("SP1004", "Gaming Headset Over Ear Noise Cancelling RGB Light for PC Laptop",
     "耳机", 32.0, 40, 6, 8, 8, 2, 0.35, "在售", ""),
    ("SP1005", "Bone Conduction Headphones Open Ear Sport Wireless Earphone",
     "耳机", 45.0, 0, 3, 5, 8, 0, 0.18, "待审", "故意留问题：属性缺 3 项、变体 0、库存 0"),
    ("SP2001", "Silicone Phone Case Shockproof Clear Back Cover for iPhone 15",
     "手机壳", 3.2, 500, 5, 6, 6, 8, 0.03, "在售", ""),
    ("SP2002", "Leather Wallet Phone Case Flip Stand Cover with Card Holder",
     "手机壳", 5.8, 300, 5, 6, 6, 6, 0.05, "在售", ""),
    ("SP2003", "Phone Case Case Case Clear TPU Bumper Cover Shockproof",
     "手机壳", 4.5, 260, 4, 6, 6, 3, 0.04, "在售", "故意留问题：标题「Case」堆砌"),
    ("SP2004", "手机壳 透明 防摔 软壳 适用多机型",
     "手机壳", 2.9, 800, 5, 4, 6, 12, 0.03, "在售", "故意留问题：标题 17 字，过短"),
    ("SP2005", "Magnetic Phone Case Compatible with MagSafe Wireless Charging",
     "手机壳", 0, 150, 5, 6, 6, 4, 0.04, "在售", "故意留问题：价格为 0"),
    ("SP2006", "Phone Case for iPhone 15 Pro Max Clear Slim Protective Cover",
     "手机壳", 299.0, 90, 4, 6, 6, 4, 0.04, "在售", "故意留问题：价格远高于同类目"),
    ("SP3001", "15W Fast Wireless Charger Pad for iPhone Samsung Qi Certified",
     "充电器", 12.9, 400, 5, 7, 7, 2, 0.08, "在售", ""),
    ("SP3002", "65W USB C GaN Charger 3 Port PD Fast Adapter for Laptop Phone",
     "充电器", 21.5, 260, 5, 7, 7, 1, 0.12, "在售", ""),
    ("SP3003", "Car Charger Dual USB 36W Quick Charge 3.0 Adapter LED",
     "充电器", 7.8, 380, 3, 7, 7, 1, 0.06, "在售", ""),
    ("SP3004", "无线充电器",
     "充电器", 9.9, 120, 2, 3, 7, 0, 0.09, "在售",
     "故意留问题：标题 5 字、图片 2 张、属性缺 4 项、变体 0"),
    ("SP3005", "PD 20W Wall Charger Foldable Plug Type C Power Adapter",
     "充电器", 8.5, -20, 4, 7, 7, 1, 0.07, "在售", "故意留问题：库存为负"),
    ("SP4001", "Adjustable Phone Stand Foldable Desktop Holder for Tablet",
     "支架", 6.9, 300, 5, 5, 5, 3, 0.1, "在售", ""),
    ("SP4002", "Gooseneck Phone Holder Flexible Arm Clip Mount for Bed",
     "支架", 8.8, 220, 4, 5, 5, 2, 0.16, "在售", ""),
    ("SP4003", "Magnetic Car Mount Air Vent Phone Holder 360 Rotation",
     "支架", 7.5, 180, 4, 5, 5, 2, 0.11, "下架", ""),
    ("SP4004", "Laptop Stand Aluminum Alloy Adjustable Height Riser",
     "支架", 26.0, 60, 5, 4, 5, 1, 0.55, "在售", "故意留问题：属性缺 1 项"),
    ("SP5001", "USB C Cable 3A Fast Charging Nylon Braided 1m 2m 3m",
     "数据线", 3.5, 900, 5, 4, 4, 6, 0.04, "在售", ""),
    ("SP5002", "Lightning Cable MFi Certified 2m Fast Charge Sync Cord",
     "数据线", 4.2, 750, 4, 4, 4, 3, 0.05, "在售", ""),
    ("SP5003", "Micro USB Cable Android Charger Cord 1m Braided",
     "数据线", 2.8, 600, 4, 4, 4, 2, 0.04, "在售", ""),
    ("SP5004", "PD 100W USB C to USB C Cable E-Marker 5A 2m",
     "数据线", 9.9, 300, 5, 4, 4, 2, 0.06, "在售", ""),
    ("SP6001", "Portable Power Bank 10000mAh Slim External Battery Pack",
     "移动电源", 18.9, 150, 5, 6, 6, 2, 0.22, "在售", ""),
    ("SP6002", "Power Bank 20000mAh 22.5W Fast Charge LED Display",
     "移动电源", 29.9, 80, 4, 6, 6, 1, 0.38, "在售", ""),
    ("SP6003", "MagSafe Battery Pack Magnetic Wireless Power Bank 5000mAh",
     "移动电源", 24.5, 60, 5, 6, 6, 1, 0.18, "在售", ""),
    ("SP1001", "Wireless Earbuds Bluetooth 5.3 In-Ear Stereo Headphones with Charging Case",
     "耳机", 25.9, 120, 5, 8, 8, 3, 0.15, "在售", "故意留问题：和第一行同商品ID，重复导出"),
    ("SP7001", "Wireless Mouse 2.4G Silent Click Ergonomic for Office Home",
     "鼠标", 11.5, 140, 4, 5, 5, 1, None, "在售", "故意留问题：重量没填"),
    ("SP7002", "Bluetooth Mouse Rechargeable Multi-Device for Laptop Tablet",
     "鼠标", 13.9, 100, 5, 5, 5, 1, 0.09, "预售", "故意留问题：状态不认识（只认在售/下架/待审）"),
    ("SP7003", "Gaming Mouse Wired 7200 DPI RGB Backlight Programmable Buttons "
               "Ergonomic Design for PC Laptop Desktop Computer Gaming Setup with "
               "Adjustable Weight and Braided Cable Long Lasting Switches",
     "鼠标", 15.9, 70, 5, 5, 5, 1, 0.1, "在售", "故意留问题：标题超 120 字"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "商品导出.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "商品导出.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "商品导出"
    ws["A1"] = "商品导出（示例，商品ID、标题、价格都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["商品ID", "标题", "类目", "价格", "库存", "图片数", "属性填写数", "属性应填数",
            "变体数", "重量kg", "状态"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(r[:11], 1):
            ws.cell(i, j, v)
    for j, w in enumerate([12, 60, 11, 9, 8, 8, 12, 12, 8, 9, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        f"{len(SAMPLE_ROWS)} 个商品，6 个类目：耳机、手机壳、充电器、支架、数据线、移动电源、鼠标。",
        "标题堆砌：SP2003「Case」出现 3 次。",
        "标题过短：SP2004（18 字）、SP3004「无线充电器」（5 字）；标题过长：SP7003（186 字）。",
        "图片不足：SP3004 只有 2 张。属性缺失：SP1002、SP1005、SP2004、SP3004、SP4004。",
        "价格异常：SP2005 价格 0；SP2006 卖 299，远高于手机壳类目的中位数。",
        "库存为负：SP3005（−20）。变体数 0：SP1005、SP3004。重量缺失：SP7001。",
        "商品ID重复：最后几行又出现一次 SP1001。状态不认识：SP7002 写「预售」。",
        "接着跑：inspect 商品导出.xlsx　（默认按 Shopee 规则；也可以 --platform amazon / tiktok）",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 96

    wb.save(str(out))
    print(f"已存：{out}（商品 {len(SAMPLE_ROWS)} 个 + 说明）")
    print("故意留的：堆砌 1、标题过短 2、标题过长 1、图片不足 1、属性缺失 5、价格异常 2、"
          "库存为负 1、变体 0 两个、重量缺失 1、ID 重复 1、状态不认识 1。")
    print("\n接着跑：inspect 商品导出.xlsx")
    print("　　　　inspect 商品导出.xlsx --platform amazon（换平台规则）")
    print("　　　　check（内置例子自检）")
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
    p = argparse.ArgumentParser(prog="dianpu.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("inspect", help="巡检商品资料，出巡检表和待修清单两份 Excel")
    c.add_argument("file", help="商品导出表（xlsx/csv）")
    c.add_argument("--platform", default="shopee", help="平台规则：shopee / amazon / tiktok（默认 shopee）")
    c.add_argument("--min-title", type=int, help="标题最少几个字（覆盖平台默认）")
    c.add_argument("--max-title", type=int, help="标题最多几个字（覆盖平台默认）")
    c.add_argument("--min-images", type=int, help="主图至少几张（默认 3）")
    c.add_argument("--low-ratio", default="0.1", help="低于类目中位数的几成算过低（默认 0.1）")
    c.add_argument("--high-ratio", default="10", help="高于类目中位数的几倍算过高（默认 10）")
    c.add_argument("--sheet", help="商品表在 Excel 的第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件：内置小例子自检；带文件：体检商品表")
    c.add_argument("file", nargs="?", help="商品导出表（可省）")
    c.add_argument("--platform", default="shopee", help="平台规则：shopee / amazon / tiktok")
    c.add_argument("--min-title", type=int, help="标题最少几个字")
    c.add_argument("--max-title", type=int, help="标题最多几个字")
    c.add_argument("--min-images", type=int, help="主图至少几张")
    c.add_argument("--low-ratio", default="0.1", help="价格过低的倍数")
    c.add_argument("--high-ratio", default="10", help="价格过高的倍数")
    c.add_argument("--sheet", help="在第几张表")

    c = s.add_parser("sample", help="造示例：30 个商品的导出表，含 12 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"inspect": cmd_inspect, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
