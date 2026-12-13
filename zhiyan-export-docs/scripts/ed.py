"""外贸单证：读产品成本表和订单信息，在本机算 EXW / FOB / CIF 报价、退税后的实际成本和利润，
出报价单 Excel、形式发票（PI）Word、装箱单 Excel、利润测算 Excel。全部本机算，不联网、不调模型。

成本口径：出厂价为含 13% 增值税的人民币价；FOB = 出厂价 + 内陆运费 + 报关费 + 港杂费；
CIF = (FOB + 海运费) ÷ (1 − 1.1 × 保险费率)；退税额 = 出厂价 ÷ 1.13 × 退税率。
"""
from __future__ import annotations

import argparse
import csv
import io
import math
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

VAT = 0.13                    # 增值税口径：出厂价按含 13% 增值税理解
CAP_AMOUNT = 100000000.0      # 单个金额超过 1 亿，基本是单位写错了
CIF_GUARD = 1.0 / 1.1         # 1.1 × 保险费率 必须小于 1，CIF 才能反解
TERMS = ("EXW", "FOB", "CIF")
FEE_KEYS = ("inland", "customs", "port")
TOTAL_WORDS = ("合计", "小计", "总计", "总价", "总额", "共计", "total", "subtotal", "sum")

DISCLAIM = ("报价和利润都是测算：不含佣金、银行费用、汇率锁定成本和目的港费用；"
            "海运费、保险费率、汇率、退税率以实际单据和最新政策为准，正式报价前请复核。")

LABELS = {
    "name": "产品", "model": "型号", "qty": "数量", "price": "出厂价",
    "dims": "包装尺寸", "gross": "毛重", "net": "净重", "hs": "HS 编码",
    "target": "目标毛利率", "pcs_ctn": "每箱数量",
    "customer": "客户", "destination": "目的地", "term": "贸易术语",
    "rate": "汇率", "freight": "海运费", "insurance": "保险费率",
    "rebate": "退税税率", "inland": "内陆运费", "customs": "报关费", "port": "港杂费",
}

# 表头对照：同一行里按顺序匹配，先精确、再前缀；所以「每箱数量」必须排在「数量」前面。
PRODUCT_ALIAS = {
    "model": ["型号", "规格", "规格型号", "款号", "货号", "model", "modelno", "spec",
              "specification", "itemno", "sku", "partno"],
    "pcs_ctn": ["每箱数量", "装箱数", "每箱件数", "装箱数量", "每箱装数", "qtyctn", "pcsctn",
                "ctnqty", "unitspercarton", "pcspercarton"],
    "qty": ["数量", "订货数量", "订单数量", "件数", "qty", "quantity", "pcs", "units"],
    "price": ["出厂价", "单价", "出厂单价", "含税单价", "工厂价", "价格", "unitprice",
              "factoryprice", "exwprice", "price"],
    "gross": ["毛重kg", "毛重", "grossweight", "gw", "gross"],
    "net": ["净重kg", "净重", "netweight", "nw", "net"],
    "dims": ["包装尺寸", "箱规", "外箱尺寸", "纸箱尺寸", "单箱尺寸", "包装", "尺寸",
             "cartonsize", "dimensions", "measurement", "packing", "packingsize"],
    "hs": ["hs编码", "hscode", "htscode", "海关编码", "商品编码", "税则号列", "税则号", "hs"],
    "target": ["目标毛利率", "毛利率", "目标利润率", "利润率", "目标加成率", "加成率",
               "margin", "grossmargin", "targetmargin", "markup", "markuprate"],
    "name": ["产品名称", "产品", "品名", "商品名称", "商品", "货品", "货物名称", "名称",
             "productname", "product", "item", "description", "goods", "commodity"],
}

ORDER_ALIAS = {
    "customer": ["客户名称", "客户名", "客户", "买方名称", "买方", "收货人", "buyer",
                 "customer", "consignee", "importer"],
    "destination": ["目的口岸", "目的地", "目的港", "目的国", "到达港", "港口", "destination",
                    "portofdestination", "finaldestination", "delivery"],
    "term": ["贸易术语", "价格术语", "价格条件", "成交方式", "贸易方式", "术语", "tradeterm",
             "incoterms", "incoterm", "terms", "term"],
    "rate": ["美元汇率", "结算汇率", "结汇汇率", "汇率", "exchangerate", "currencyrate",
             "usdcny", "rate", "fx"],
    "freight": ["头程运费", "海运费", "海运", "运费", "oceanfreight", "seafreight", "freight", "shipping"],
    "insurance": ["保险费率", "保险率", "保险费", "保险", "insurancerate", "insurance"],
    "rebate": ["出口退税率", "退税税率", "退税率", "退税", "taxrebate", "exportrebate", "rebate"],
    "inland": ["内陆运输费", "内陆运费", "内陆费", "拖车费", "inlandfreight", "inland"],
    "customs": ["报关代理费", "报关费", "报关", "customsfee", "customs", "declaration"],
    "port": ["港口杂费", "港口费", "港杂费", "港杂", "portcharges", "portfee", "thc", "port"],
}

BAD_NUM = {"", "-", "—", "–", "/", "n/a", "na", "无", "未填"}
CUR_RE = re.compile(r"(?i)(rmb|cny|usd|eur|gbp|jpy|hkd|人民币|美元|美金|元|欧元|日元|港元|港币|￥|¥|\$|€|£)")


# ---------- 数字、费率、尺寸 ----------

def num(v, field="数字"):
    """容错取数：1,000 PCS、$1,234.50、12.5 元、1.2 万 都认；认不出就报错，不猜。"""
    if v is None:
        return None
    if isinstance(v, bool):
        raise hk.UserError(f"{field}「{v}」不是数字")
    if isinstance(v, (int, float)):
        x = float(v)
        if math.isnan(x) or math.isinf(x):
            raise hk.UserError(f"{field}不是有效数字")
        return x
    s0 = str(v).strip()
    if s0.lower() in BAD_NUM:
        return None
    wan = "万" in s0
    s = s0.replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    s = CUR_RE.sub("", s)
    m = re.search(r"[-+]?\d+(?:\.\d+)?", s)
    if not m:
        raise hk.UserError(f"{field}「{v}」认不出数字")
    x = float(m.group())
    return x * 10000 if wan else x


def rate_of(v, kind, field):
    """费率：0.2 / 20 / 20% 都按 20% 理解；保险费率小数值（0.003）也认。"""
    if v is None:
        return None
    raw = str(v).strip()
    if raw.lower() in BAD_NUM:
        return None
    has_pct = "%" in raw or "％" in raw
    x = num(v, field)
    if x is None:
        return None
    if x < 0:
        raise hk.UserError(f"{field}不能是负数（现在是 {raw}）")
    if has_pct:
        return x / 100.0
    if kind == "insurance":
        if x < 0.05:
            return x                      # 0.003 = 0.3%
        if x <= 100:
            return x / 100.0              # 0.3 = 0.3%，3 = 3%
        raise hk.UserError(f"{field}「{v}」太大：保险费率要写成 0.3% 或 0.003")
    if x <= 1:
        return x                          # 0.2 = 20%；1 会被当成 100%，下面会拦
    if x <= 100:
        return x / 100.0                  # 20 = 20%
    raise hk.UserError(f"{field}「{v}」太大：写 0.2 或 20% 表示 20%")


def qty_of(v, field="数量"):
    """数量 + 单位：1,000 PCS → (1000, 'PCS')。"""
    if v is None:
        return None, "PCS"
    x = num(v, field)
    if x is None:
        return None, "PCS"
    unit = "PCS"
    if isinstance(v, str):
        t = CUR_RE.sub("", v).replace(",", "").replace("，", "").strip()
        t = re.sub(r"[-+]?\d+(?:\.\d+)?", "", t).strip()
        t = t.replace("（", "").replace("）", "").strip()
        if t and re.fullmatch(r"[A-Za-z一-鿿/\.]+", t):
            unit = t.upper() if t.isascii() else t
    return x, unit


def dims_of(v, field="包装尺寸"):
    """包装尺寸 → 单箱体积（m³）。50×40×30cm → 0.06；500×400×300mm → 0.06。"""
    if v is None:
        return None
    s = str(v).strip()
    if not s or s.lower() in BAD_NUM:
        return None
    nums = re.findall(r"\d+(?:\.\d+)?", s.replace(",", ""))
    if len(nums) < 3:
        return None
    a, b, c = (float(x) for x in nums[:3])
    low = s.lower()
    if "mm" in low or "毫米" in low:
        k = 0.001
    elif "cm" in low or "厘米" in low:
        k = 0.01
    elif re.search(r"(?<![a-z])m(?![a-z])", low) or "米" in low:
        k = 1.0
    else:
        k = 0.01                          # 没写单位按厘米
    vol = a * k * b * k * c * k
    if vol <= 0 or vol > 10:              # 单箱超过 10 m³ 基本是单位写错
        return None
    return round(vol, 6)


def term_of(v):
    if v is None:
        return None
    s = str(v).upper()
    if "EXW" in s or "EX WORKS" in s or "工厂交货" in s:
        return "EXW"
    if "CIF" in s:
        return "CIF"
    if "FOB" in s:
        return "FOB"
    return None


def text_of(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


# ---------- 读表 ----------

def norm(s):
    t = str(s or "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    t = re.sub(r"[\s　_\-—–/\\|.,，。:：;；'\"“”‘’]+", "", t)
    return t.lower()


def key_of(cell, alias):
    c = norm(cell)
    if not c:
        return None
    for key, names in alias.items():
        for n in names:
            nn = norm(n)
            if nn and (c == nn or c.startswith(nn)):
                return key
    return None


def header_in(rows, alias, required):
    """在一张表里找表头：同一行里认出的字段最多的一行。"""
    best = None
    for i, row in enumerate(rows[:30]):
        cols = {}
        for j, cell in enumerate(row):
            k = key_of(cell, alias)
            if k and k not in cols:
                cols[k] = j
        if not cols:
            continue
        good = required.issubset(cols) if required else len(cols) >= 2
        if good and (best is None or len(cols) > best[2]):
            best = (i, cols, len(cols))
    return best


def read_grids(f):
    """读 .xlsx（每张表）或 .csv，返回 [(表名, 行列表)]。"""
    f = hk.need_file(f, ".xlsx", ".csv")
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
            text = raw.decode("utf-8", "replace")
        try:
            dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel
        rows = [list(r) for r in csv.reader(io.StringIO(text), dialect)]
        return [(f.stem, rows)]
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。支持 .xlsx 和 .csv")
    out = []
    try:
        for ws in wb.worksheets:
            out.append((ws.title, [list(r) for r in ws.iter_rows(values_only=True)]))
    finally:
        wb.close()
    return out


def read_products(f):
    grids = read_grids(f)
    cands = []
    for sheet, rows in grids:
        h = header_in(rows, PRODUCT_ALIAS, {"name", "qty", "price"})
        if h:
            cands.append((h[2], sheet, rows, h[0], h[1]))
    if not cands:
        loose = []
        for sheet, rows in grids:
            h = header_in(rows, PRODUCT_ALIAS, set())
            if h:
                loose.append((h[2], sheet, h[1]))
        if loose:
            _, sheet, cols = max(loose, key=lambda x: x[0])
            miss = [LABELS[k] for k in ("name", "qty", "price") if k not in cols]
            raise hk.UserError(
                f"{f.name} 的「{sheet}」表头里缺 {'、'.join(miss)}；"
                f"至少要有「产品」「数量」「出厂价」三列（英文 Product / Qty / Unit Price 也认）")
        raise hk.UserError(
            f"{f.name} 里没认出产品表：至少要有「产品」「数量」「出厂价」三列（英文 Product / Qty / Unit Price 也认）")

    _, sheet, rows, hrow, cols = max(cands, key=lambda x: x[0])
    out = []
    for ri in range(hrow + 1, len(rows)):
        row = rows[ri]

        def cell(key):
            j = cols.get(key)
            return row[j] if j is not None and j < len(row) else None

        if not any(v not in (None, "") for v in row):
            continue
        name = text_of(cell("name"))
        if name and any(w in name.lower() for w in TOTAL_WORDS):
            continue
        try:
            qty, unit = qty_of(cell("qty"), "数量")
            factory = num(cell("price"), "出厂价")
        except hk.UserError as e:
            raise hk.UserError(f"{f.name} 第 {ri + 1} 行：{e}")
        if qty is None and factory is None:
            continue
        try:
            pcs = num(cell("pcs_ctn"), "每箱数量")
            gross = num(cell("gross"), "毛重")
            net = num(cell("net"), "净重")
        except hk.UserError as e:
            raise hk.UserError(f"{f.name} 第 {ri + 1} 行：{e}")
        dims_text = text_of(cell("dims"))
        out.append({
            "row": ri + 1, "src": f.name, "name": name or f"第 {len(out) + 1} 款",
            "model": text_of(cell("model")), "qty": qty, "unit": unit, "factory": factory,
            "pcs_ctn": pcs, "dims_text": dims_text, "dims": dims_of(dims_text),
            "gross": gross, "net": net, "hs": text_of(cell("hs")),
            "target_raw": cell("target"),
        })
    if not out:
        raise hk.UserError(f"{f.name} 的表头认出来了，但下面没有产品数据行")
    return out, sheet


def read_order(f):
    grids = read_grids(f)
    for sheet, rows in grids:
        h = header_in(rows, ORDER_ALIAS, set())
        if not h:
            continue
        hrow, cols, _ = h
        for ri in range(hrow + 1, len(rows)):
            row = rows[ri]
            if any(v not in (None, "") for v in row):
                return {k: (row[j] if j < len(row) else None) for k, j in cols.items()}, f.name
    # 退一步：两列/单列的项目-值写法
    for sheet, rows in grids:
        out = {}
        for row in rows:
            keys = [key_of(c, ORDER_ALIAS) for c in row]
            if sum(1 for k in keys if k) >= 2:
                continue
            for j, cell in enumerate(row):
                if cell in (None, ""):
                    continue
                key, val = None, None
                m = re.match(r"^\s*([^:：]{1,24})[:：]\s*(.+?)\s*$", str(cell))
                if m:
                    key = key_of(m.group(1), ORDER_ALIAS)
                    val = m.group(2)
                if key is None:
                    key = key_of(cell, ORDER_ALIAS)
                    if key:
                        val = next((row[x] for x in range(j + 1, len(row))
                                    if row[x] not in (None, "")), None)
                if key and key not in out and val not in (None, ""):
                    out[key] = val
        if len(out) >= 2:
            return out, f.name
    raise hk.UserError(
        f"{f.name} 里没认出订单信息：要有「客户」「目的地」「贸易术语」「汇率」「海运费」"
        f"「保险费率」「退税税率」这些字段（表头一行，或「字段 | 值」两列都行）")


def parse_order(raw, fname=""):
    o = {}
    for k, v in raw.items():
        try:
            if k == "rate":
                o[k] = num(v, "汇率")
            elif k in FEE_KEYS or k == "freight":
                o[k] = num(v, LABELS[k])
            elif k == "insurance":
                o[k] = rate_of(v, "insurance", "保险费率")
            elif k == "rebate":
                o[k] = rate_of(v, "rebate", "退税税率")
            elif k == "term":
                o["term_raw"] = text_of(v)
                o[k] = term_of(v)
            else:
                o[k] = text_of(v) or None
        except hk.UserError as e:
            raise hk.UserError(f"{fname}：{e}" if fname else str(e))
    return o


# ---------- 校验 ----------

def mode_of(v):
    s = str(v or "margin").strip().lower()
    if s in ("markup", "mark-up", "加成", "加成率", "加价率", "成本加成"):
        return "markup"
    if s in ("margin", "毛利率", "毛利率口径", "利润", "利润率"):
        return "margin"
    raise hk.UserError("--margin-mode 只能是 margin（毛利率口径）或 markup（加成率口径）")


def apply_cli(order, a, mode):
    o = dict(order or {})
    if a.customer is not None:
        o["customer"] = a.customer
    if a.destination is not None:
        o["destination"] = a.destination
    if a.term is not None:
        t = term_of(a.term)
        if not t:
            raise hk.UserError(f"贸易术语「{a.term}」认不出：填 FOB、CIF 或 EXW")
        o["term"] = t
        o["term_raw"] = a.term
    if a.rate is not None:
        o["rate"] = a.rate
    for k in ("freight",) + FEE_KEYS:
        v = getattr(a, k, None)
        if v is not None:
            o[k] = v
    if a.insurance is not None:
        o["insurance"] = rate_of(a.insurance, "insurance", "保险费率")
    if a.rebate is not None:
        o["rebate"] = rate_of(a.rebate, "rebate", "退税税率")
    return o


def prepare_products(products, mode, cli_margin):
    errs = []
    for p in products:
        p["notes"] = []
        if cli_margin is not None:
            p["target"] = cli_margin
            p["target_src"] = "命令行"
        elif p["target_raw"] is None or text_of(p["target_raw"]) == "":
            p["target"] = None
            p["target_src"] = ""
        else:
            try:
                p["target"] = rate_of(p["target_raw"], mode, "目标毛利率")
                p["target_src"] = "表"
            except hk.UserError as e:
                errs.append(f"第 {p['row']} 行（{p['name']}）：{e}")
                p["target"] = None
                p["target_src"] = ""
    return errs


def validate_product(p, mode):
    errs, warns = [], []
    qty, factory, target = p["qty"], p["factory"], p["target"]
    if qty is None:
        errs.append("缺数量")
    elif qty <= 0:
        errs.append(f"数量是 {qty:g}，算不出单件报价（要大于 0）")
    elif qty < 1:
        warns.append("数量小于 1，按小数算")
    if factory is None:
        errs.append("缺出厂价")
    elif factory < 0:
        errs.append(f"出厂价是负数（{factory:g}）")
    elif factory == 0:
        warns.append("出厂价是 0")
    if target is None:
        errs.append("缺目标毛利率（或加成率）：表里加「目标毛利率」列，或加 --margin 20%")
    elif target < 0:
        errs.append(f"目标毛利率是负数（{target * 100:.2f}%）")
    elif mode == "margin" and target >= 1:
        errs.append(f"目标毛利率 {target * 100:.2f}%：报价 = 成本 ÷ (1 − 毛利率)，100% 时分母为 0；"
                    f"改成 90% 以下，或改用 --margin-mode markup")
    elif mode == "markup" and target > 5:
        warns.append(f"加成率 {target * 100:.2f}% 偏高（报价是成本的 {1 + target:.1f} 倍），确认一下")
    elif 0 < target < 0.03:
        warns.append(f"目标毛利率只有 {target * 100:.2f}%，确认不是漏了费用")

    if p["pcs_ctn"] is None:
        warns.append("缺每箱数量，装箱单按每箱 1 件算")
    elif p["pcs_ctn"] <= 0:
        errs.append(f"每箱数量是 {p['pcs_ctn']:g}，要大于 0")
    if p["dims"] is None:
        warns.append("缺包装尺寸或认不出，体积按 0 计")
    if p["gross"] is None or p["net"] is None:
        warns.append("缺毛重/净重，重量按 0 计")
    elif p["net"] > p["gross"]:
        warns.append(f"净重 {p['net']:g} 大于毛重 {p['gross']:g}，确认一下")
    if not p["hs"]:
        warns.append("缺 HS 编码，PI 和装箱单里留空")
    if not p["model"]:
        warns.append("缺型号")
    p["notes"] = warns[:]
    return errs, warns


def validate_order(o, strict=True):
    errs, warns = [], []
    term = o.get("term")
    if not term:
        if o.get("term_raw"):
            errs.append(f"贸易术语「{o['term_raw']}」认不出，只能填 FOB、CIF 或 EXW")
        else:
            errs.append("缺贸易术语：在订单信息里填 FOB / CIF / EXW，或加 --term")
    rate = o.get("rate")
    if rate is None:
        errs.append("缺汇率：在订单信息里填「汇率」（1 美元 = 多少人民币），或加 --rate 7.15")
    elif rate <= 0:
        errs.append(f"汇率必须大于 0（现在是 {rate:g}）")
    elif not (3 <= rate <= 15):
        warns.append(f"汇率 1 USD = {rate:g} CNY 看起来不太对，确认不是「1 人民币 = 多少美元」")

    for k in FEE_KEYS + ("freight",):
        v = o.get(k)
        if v is not None and v < 0:
            errs.append(f"{LABELS[k]}不能是负数（{v:g}）")
        elif v is not None and v > CAP_AMOUNT:
            errs.append(f"{LABELS[k]} {v:,.0f} 超过 1 亿，像是单位写错了（万元要乘 10000）")

    ins = o.get("insurance")
    if ins is not None and ins >= CIF_GUARD:
        errs.append(f"保险费率 {ins * 100:.2f}% 太高：CIF = (FOB + 海运费) ÷ (1 − 1.1 × 费率)，"
                    f"费率要小于 {CIF_GUARD * 100:.2f}%")
    rebate = o.get("rebate")
    if rebate is not None and rebate > 0.2:
        warns.append(f"退税率 {rebate * 100:.2f}% 偏高，确认一下")
    if term == "CIF":
        if o.get("freight") is None:
            errs.append("CIF 报价缺海运费：在订单信息里填「海运费」，或加 --freight 6800")
        if o.get("insurance") is None:
            errs.append("CIF 报价缺保险费率：在订单信息里填「保险费率」，或加 --insurance 0.3%")
    else:
        if o.get("freight") is None:
            warns.append("没填海运费，CIF 成本不测算（本单按 %s 报价）" % (term or "所选术语"))
        if o.get("insurance") is None:
            warns.append("没填保险费率，CIF 成本不测算（本单按 %s 报价）" % (term or "所选术语"))
    if rebate is None:
        warns.append("没填退税税率，退税收益按 0 算（按 13% 增值税口径）")
    if all(o.get(k) is None for k in FEE_KEYS):
        warns.append("内陆运费、报关费、港杂费都没填，按 0 计（FOB 成本 = 出厂价）")
    if not o.get("customer"):
        warns.append("没填客户名，PI 里留空占位")
    if not o.get("destination"):
        warns.append("没填目的地，PI 和装箱单里留空占位")
    return errs, warns


# ---------- 算价 ----------

def quote_price(cost, target, mode):
    if cost is None:
        raise hk.UserError("缺成本，算不出报价")
    if target is None:
        raise hk.UserError("缺目标毛利率（或加成率）")
    if mode == "margin":
        if target >= 1:
            raise hk.UserError("目标毛利率 100%：分母为 0，算不出报价")
        return round(cost / (1.0 - target), 2)
    return round(cost * (1.0 + target), 2)


def cif_from(fob, freight, ins):
    """CIF = (FOB + 海运费) ÷ (1 − 1.1 × 保险费率)，等价于 CIF = FOB + 运费 + 保险。"""
    base = fob + freight
    return base / (1.0 - 1.1 * ins)


def evaluate(products, order, mode):
    term, rate = order["term"], order["rate"]
    total_qty = sum(p["qty"] for p in products)
    fees = {k: float(order.get(k) or 0.0) for k in FEE_KEYS}
    freight = order.get("freight")
    ins = order.get("insurance")
    rebate = order.get("rebate") or 0.0
    cif_ok = freight is not None and ins is not None and (1.0 - 1.1 * ins) > 1e-9

    # 订单级费用按数量平均分摊到每件：单件分摊 = 整单费用 ÷ 整单数量
    per_inland = fees["inland"] / total_qty
    per_customs = fees["customs"] / total_qty
    per_port = fees["port"] / total_qty
    per_freight = freight / total_qty if freight is not None else None

    for p in products:
        share = p["qty"] / total_qty
        p["share"] = share
        p["inland"] = round(per_inland, 4)
        p["customs"] = round(per_customs, 4)
        p["port"] = round(per_port, 4)
        p["exw_cost"] = round(p["factory"], 2)
        p["fob_cost"] = round(p["factory"] + p["inland"] + p["customs"] + p["port"], 2)
        if cif_ok:
            p["freight"] = round(per_freight, 4)
            base = p["fob_cost"] + p["freight"]
            p["cif_cost"] = round(cif_from(p["fob_cost"], p["freight"], ins), 2)
            p["insurance"] = round(p["cif_cost"] - base, 2)
        else:
            p["freight"] = None if per_freight is None else round(per_freight, 4)
            p["insurance"] = None
            p["cif_cost"] = None
        p["cost"] = p["exw_cost"] if term == "EXW" else (
            p["fob_cost"] if term == "FOB" else p["cif_cost"])
        p["price"] = quote_price(p["cost"], p["target"], mode)
        p["price_usd"] = round(p["price"] / rate, 2)
        p["cost_total"] = round(p["cost"] * p["qty"], 2)
        p["revenue"] = round(p["price"] * p["qty"], 2)
        p["revenue_usd"] = round(p["price_usd"] * p["qty"], 2)
        p["profit"] = round((p["price"] - p["cost"]) * p["qty"], 2)
        p["gross_margin"] = p["profit"] / p["revenue"] if p["revenue"] else 0.0
        p["rebate"] = round(p["factory"] / (1.0 + VAT) * rebate * p["qty"], 2)
        p["rebate_unit"] = round(p["rebate"] / p["qty"], 4) if p["qty"] else 0.0
        p["actual_cost"] = round(p["cost_total"] - p["rebate"], 2)
        p["actual_cost_unit"] = round(p["actual_cost"] / p["qty"], 4) if p["qty"] else 0.0
        p["actual_profit"] = round(p["profit"] + p["rebate"], 2)
        p["actual_margin"] = p["actual_profit"] / p["revenue"] if p["revenue"] else 0.0
        p["exw_price"] = quote_price(p["exw_cost"], p["target"], mode)
        p["fob_price"] = quote_price(p["fob_cost"], p["target"], mode)
        p["cif_price"] = quote_price(p["cif_cost"], p["target"], mode) if p["cif_cost"] is not None else None
        per = p["pcs_ctn"] or 1.0
        p["per_ctn"] = per
        p["cartons"] = math.ceil(p["qty"] / per) if p["qty"] else 0
        p["gross_total"] = round(p["cartons"] * p["gross"], 2) if p["gross"] is not None else None
        p["net_total"] = round(p["cartons"] * p["net"], 2) if p["net"] is not None else None
        p["volume_total"] = round(p["cartons"] * p["dims"], 4) if p["dims"] is not None else None

    tot = {
        "qty": sum(p["qty"] for p in products),
        "cost": round(sum(p["cost_total"] for p in products), 2),
        "revenue": round(sum(p["revenue"] for p in products), 2),
        "revenue_usd": round(sum(p["revenue_usd"] for p in products), 2),
        "profit": round(sum(p["profit"] for p in products), 2),
        "rebate": round(sum(p["rebate"] for p in products), 2),
        "actual_cost": round(sum(p["actual_cost"] for p in products), 2),
        "actual_profit": round(sum(p["actual_profit"] for p in products), 2),
        "cartons": sum(p["cartons"] for p in products),
        "gross": round(sum(p["gross_total"] or 0 for p in products), 2),
        "net": round(sum(p["net_total"] or 0 for p in products), 2),
        "volume": round(sum(p["volume_total"] or 0 for p in products), 4),
    }
    tot["gross_margin"] = tot["profit"] / tot["revenue"] if tot["revenue"] else 0.0
    tot["actual_margin"] = tot["actual_profit"] / tot["revenue"] if tot["revenue"] else 0.0
    return products, tot, cif_ok


# ---------- 输出小工具 ----------

def fmt(x, nd=2):
    if x is None:
        return "—"
    try:
        return f"{float(x):,.{nd}f}"
    except (TypeError, ValueError):
        return str(x)


def qfmt(x):
    if x is None:
        return "—"
    x = float(x)
    return f"{x:,.0f}" if x.is_integer() else f"{x:,.2f}"


def pct(x, nd=2):
    if x is None:
        return "—"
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


def pricing_text(p, mode):
    target = p["target"]
    if target is None:
        return "—"
    if mode == "margin":
        return f"毛利率 {pct(target)}：成本 ÷ (1 − {pct(target)})"
    return f"加成率 {pct(target)}：成本 × (1 + {pct(target)})"


# ---------- Excel ----------

def _title(ws, title, sub, ncol):
    from openpyxl.styles import Font
    ws["A1"] = title
    ws["A1"].font = Font(bold=True, size=14)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    if sub:
        ws["A2"] = sub
        ws["A2"].font = Font(size=9, color="787878")
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)


def _head(ws, row, cols, fill="DCE6F1", height=30):
    from openpyxl.styles import Alignment, Font, PatternFill
    for j, h in enumerate(cols, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = height


def _widths(ws, widths):
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def _note(ws, row, ncol, text, color="787878", bold=False):
    from openpyxl.styles import Alignment, Font
    c = ws.cell(row, 1, text)
    c.font = Font(size=9, color=color, bold=bold)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)


def _info(ws, row, label, value, ncol=6):
    from openpyxl.styles import Alignment, Font
    c = ws.cell(row, 1, label)
    c.font = Font(bold=True)
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=ncol)
    v = ws.cell(row, 2, value if value not in (None, "") else "—")
    v.alignment = Alignment(vertical="center")


def write_quotation(out, order, products, tot, mode, cif_ok, assumptions, src):
    from openpyxl import Workbook
    from openpyxl.styles import Font

    wb = Workbook()
    ws = wb.active
    ws.title = "报价单"
    ncol = 14
    _title(ws, "出口报价单 QUOTATION",
           f"数据来源：{src}；本机测算，不联网、不上传；币种：RMB / USD（1 USD = "
           f"{order['rate']:.4f} CNY）", ncol)
    term = order["term"]
    ins = order.get("insurance")
    reb = order.get("rebate")
    info = [
        ("客户 Customer", order.get("customer")),
        ("目的地 Destination", order.get("destination")),
        ("贸易术语 Trade Term", term),
        ("汇率 Exchange Rate", f"1 USD = {order['rate']:.4f} CNY"),
        ("定价口径 Pricing", ("目标毛利率：报价 = 成本 ÷ (1 − 毛利率)" if mode == "margin"
                              else "成本加成：报价 = 成本 × (1 + 加成率)")),
        ("内陆/报关/港杂", f"{fmt(order.get('inland') or 0)} / {fmt(order.get('customs') or 0)} / "
                          f"{fmt(order.get('port') or 0)} 元（按数量分摊）"),
        ("海运费 Ocean Freight", (f"{fmt(order.get('freight'))} 元（按数量分摊）"
                                  if order.get("freight") is not None else "未填，CIF 未测算")),
        ("保险费率 Insurance", (f"{pct(ins, 3)}（保险 = CIF × 110% × 费率）" if ins is not None
                                else "未填，CIF 未测算")),
        ("退税税率 Rebate", (f"{pct(reb)}（退税额 = 出厂价 ÷ 1.13 × 退税率）" if reb is not None
                             else "未填，退税收益按 0 计")),
    ]
    r = 4
    for k, v in info:
        _info(ws, r, k, v, 6)
        r += 1

    hrow = r + 1
    head = ["序号", "产品", "型号", "数量", "单位", "出厂价\nRMB", "FOB 成本\nRMB",
            "CIF 成本\nRMB", "报价单价\nRMB", "报价单价\nUSD", "金额\nRMB", "金额\nUSD",
            "毛利率", "HS 编码"]
    _head(ws, hrow, head, height=36)
    for i, p in enumerate(products, 1):
        row = hrow + i
        vals = [i, p["name"], p["model"], p["qty"], p["unit"], p["factory"], p["fob_cost"],
                p["cif_cost"] if p["cif_cost"] is not None else "—", p["price"], p["price_usd"],
                p["revenue"], p["revenue_usd"], p["gross_margin"], p["hs"] or "—"]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row, j, v)
            if j == 4:
                c.number_format = "#,##0.###"
            elif 6 <= j <= 12:
                c.number_format = "#,##0.00"
            elif j == 13:
                c.number_format = "0.00%"
    total_row = hrow + len(products) + 1
    for j, v in [(1, "合计"), (4, tot["qty"]), (11, tot["revenue"]), (12, tot["revenue_usd"])]:
        c = ws.cell(total_row, j, v)
        c.font = Font(bold=True)
        if j == 4:
            c.number_format = "#,##0.###"
        elif j >= 11:
            c.number_format = "#,##0.00"
    ws.cell(total_row, 1).font = Font(bold=True)
    ws.cell(total_row, 13, tot["gross_margin"]).number_format = "0.00%"
    ws.cell(total_row, 13).font = Font(bold=True)

    n = total_row + 2
    _note(ws, n, ncol, "说明：EXW 成本 = 出厂价；FOB 成本 = 出厂价 + 内陆运费/件 + 报关费/件 + 港杂费/件；"
                       "CIF 成本 = (FOB 成本 + 海运费/件) ÷ (1 − 1.1 × 保险费率)。", bold=True)
    n += 1
    _note(ws, n, ncol, "价格含 13% 增值税口径；退税收益在《利润测算.xlsx》里单列。报价有效期建议写 30 天，"
                       "以正式合同和实际单据为准。")
    n += 1
    _note(ws, n, ncol, DISCLAIM)
    _widths(ws, [6, 26, 16, 9, 7, 12, 12, 12, 12, 12, 14, 14, 10, 14])
    ws.freeze_panes = ws.cell(hrow + 1, 1)

    # 成本构成
    ws2 = wb.create_sheet("成本构成")
    _title(ws2, "成本构成（人民币/件）",
           "内陆运费、报关费、港杂费、海运费按数量分摊；保险按 CIF × 110% × 费率反解", 15)
    head2 = ["序号", "产品", "型号", "数量", "出厂价", "内陆运费/件", "报关费/件", "港杂费/件",
             "FOB 成本/件", "海运费/件", "保险费/件", "CIF 成本/件", "退税额/件", "实际成本/件", "目标"]
    _head(ws2, 4, head2, fill="E2EFDA")
    for i, p in enumerate(products, 1):
        row = 4 + i
        vals = [i, p["name"], p["model"], p["qty"], p["factory"], p["inland"], p["customs"],
                p["port"], p["fob_cost"],
                p["freight"] if p["freight"] is not None else "—",
                p["insurance"] if p["insurance"] is not None else "—",
                p["cif_cost"] if p["cif_cost"] is not None else "—",
                p["rebate_unit"], p["actual_cost_unit"], pricing_text(p, mode)]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(row, j, v)
            if j == 4:
                c.number_format = "#,##0.###"
            elif 5 <= j <= 13:
                c.number_format = "#,##0.00"
    _widths(ws2, [6, 24, 14, 9, 11, 12, 11, 11, 12, 12, 11, 12, 11, 14, 34])
    ws2.freeze_panes = "A5"

    # 口径与提醒
    ws3 = wb.create_sheet("口径与提醒")
    _title(ws3, "计算口径与提醒", None, 2)
    rows = [
        ("EXW 成本", "出厂价（工厂交货价，不含内陆运输、报关、港杂和海运费）。"),
        ("FOB 成本", "出厂价 + 内陆运费/件 + 报关费/件 + 港杂费/件。"),
        ("CIF 成本", "(FOB 成本 + 海运费/件) ÷ (1 − 1.1 × 保险费率)；"
                     "保险 = CIF × 110% × 保险费率，用公式反解，不用迭代。"),
        ("报价（毛利率口径）", "报价 = 成本 ÷ (1 − 目标毛利率)；毛利率 100% 时算不出，脚本会直接报错。"),
        ("报价（加成率口径）", "报价 = 成本 × (1 + 加成率)；同样数字下，实际毛利率会低于毛利率口径。"),
        ("退税额", "退税额/件 = 出厂价 ÷ 1.13 × 退税率（按 13% 增值税口径）；"
                   "实际成本 = 报价成本 − 退税额/件。"),
        ("金额换算", "金额 = 报价 × 数量；美元单价 = 人民币单价 ÷ 汇率（1 USD = 多少 CNY），"
                     "四舍五入到分；美元金额 = 美元单价 × 数量，和人民币金额 ÷ 汇率可能差几分钱。"),
        ("费用分摊", "订单级的费用按各款数量占比分摊到每件；要按重量或金额分摊，请把费用拆到每款再算。"),
        ("包装", "毛重/净重按每箱计；单箱体积由包装尺寸算出，默认厘米，写 mm 或 m 会自动换算。"),
        ("箱数", "箱数 = 数量 ÷ 每箱数量，向上取整；没填每箱数量时按每箱 1 件算。"),
    ]
    for i, (k, v) in enumerate(rows, 4):
        ws3.cell(i, 1, k).font = Font(bold=True)
        c = ws3.cell(i, 2, v)
        from openpyxl.styles import Alignment
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws3.row_dimensions[i].height = 30
    r = 4 + len(rows) + 1
    ws3.cell(r, 1, "本单提醒").font = Font(bold=True, size=11)
    if assumptions:
        for i, t in enumerate(assumptions, r + 1):
            c = ws3.cell(i, 1, "· " + t)
            from openpyxl.styles import Alignment
            c.alignment = Alignment(wrap_text=True, vertical="top")
            ws3.merge_cells(start_row=i, start_column=1, end_row=i, end_column=2)
            ws3.row_dimensions[i].height = 24
    else:
        ws3.cell(r + 1, 1, "· 没有缺项。")
    r = r + len(assumptions) + 2
    ws3.cell(r, 1, "免责").font = Font(bold=True, size=11)
    c = ws3.cell(r + 1, 1, DISCLAIM)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws3.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=2)
    _widths(ws3, [22, 96])
    wb.save(str(out))


def write_profit(out, order, products, tot, mode, src):
    from openpyxl import Workbook
    from openpyxl.styles import Font

    wb = Workbook()
    ws = wb.active
    ws.title = "利润测算"
    ncol = 16
    _title(ws, "出口利润测算 PROFIT SHEET",
           f"数据来源：{src}；本机测算，不联网、不上传；出口成本按 {order['term']} 口径；"
           f"1 USD = {order['rate']:.4f} CNY", ncol)
    head = ["序号", "产品", "型号", "数量", "报价单价\nRMB", "报价单价\nUSD", "销售收入\nRMB",
            "销售收入\nUSD", "出口成本\nRMB", "毛利\nRMB", "毛利率", "退税额\nRMB",
            "实际成本\nRMB", "实际毛利\nRMB", "实际毛利率", "备注"]
    _head(ws, 4, head, height=36)
    for i, p in enumerate(products, 1):
        row = 4 + i
        vals = [i, p["name"], p["model"], p["qty"], p["price"], p["price_usd"], p["revenue"],
                p["revenue_usd"], p["cost_total"], p["profit"], p["gross_margin"], p["rebate"],
                p["actual_cost"], p["actual_profit"], p["actual_margin"],
                "；".join(p["notes"]) or ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row, j, v)
            if j == 4:
                c.number_format = "#,##0.###"
            elif j in (5, 6, 7, 8, 9, 10, 12, 13, 14):
                c.number_format = "#,##0.00"
            elif j in (11, 15):
                c.number_format = "0.00%"
    trow = 4 + len(products) + 1
    vals = ["合计", "", "", tot["qty"], "", "", tot["revenue"], tot["revenue_usd"], tot["cost"],
            tot["profit"], tot["gross_margin"], tot["rebate"], tot["actual_cost"],
            tot["actual_profit"], tot["actual_margin"], ""]
    for j, v in enumerate(vals, 1):
        c = ws.cell(trow, j, v)
        c.font = Font(bold=True)
        if j == 4:
            c.number_format = "#,##0.###"
        elif j in (7, 8, 9, 10, 12, 13, 14):
            c.number_format = "#,##0.00"
        elif j in (11, 15):
            c.number_format = "0.00%"
    n = trow + 2
    _note(ws, n, ncol, f"订单总额：RMB {fmt(tot['revenue'])} / USD {fmt(tot['revenue_usd'])}；"
                       f"报价毛利 {fmt(tot['profit'])}（{pct(tot['gross_margin'])}），"
                       f"退税收益 {fmt(tot['rebate'])}，含退税实际毛利 {fmt(tot['actual_profit'])}"
                       f"（{pct(tot['actual_margin'])}）。", bold=True)
    n += 1
    _note(ws, n, ncol, "出口成本按所选贸易术语计，不含退税；实际成本 = 出口成本 − 退税额/件。"
                       "退税额 = 出厂价 ÷ 1.13 × 退税率。")
    n += 1
    _note(ws, n, ncol, DISCLAIM)
    _widths(ws, [6, 24, 14, 9, 11, 11, 13, 13, 13, 12, 9, 12, 13, 13, 10, 34])
    ws.freeze_panes = "A5"

    ws2 = wb.create_sheet("三种术语对比")
    _title(ws2, "EXW / FOB / CIF 报价对比（同一目标毛利或加成率）",
           "每款按同一口径分别算三种术语的成本和报价；CIF 缺海运费或保险费率时显示 —", 13)
    head2 = ["序号", "产品", "型号", "数量", "EXW 成本/件", "EXW 报价/件", "FOB 成本/件",
             "FOB 报价/件", "CIF 成本/件", "CIF 报价/件", "CIF 报价/件 USD", "实际成本/件\n（本单术语）", "备注"]
    _head(ws2, 4, head2, fill="E2EFDA")
    for i, p in enumerate(products, 1):
        row = 4 + i
        cifp = p["cif_price"]
        vals = [i, p["name"], p["model"], p["qty"], p["exw_cost"], p["exw_price"],
                p["fob_cost"], p["fob_price"],
                p["cif_cost"] if p["cif_cost"] is not None else "—",
                cifp if cifp is not None else "—",
                round(cifp / order["rate"], 2) if cifp is not None else "—",
                p["actual_cost_unit"], "；".join(p["notes"]) or ""]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(row, j, v)
            if j == 4:
                c.number_format = "#,##0.###"
            elif 5 <= j <= 12:
                c.number_format = "#,##0.00"
    _widths(ws2, [6, 24, 14, 9, 13, 13, 13, 13, 13, 13, 14, 14, 30])
    ws2.freeze_panes = "A5"
    wb.save(str(out))


def write_packing(out, order, products, tot, src, pi_no):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font

    wb = Workbook()
    ws = wb.active
    ws.title = "装箱单"
    ncol = 16
    _title(ws, "装箱单 PACKING LIST",
           f"数据来源：{src}；本机测算，不联网、不上传；毛重/净重按每箱计，尺寸默认厘米", ncol)
    info = [
        ("客户 Consignee", order.get("customer")),
        ("目的地 Destination", order.get("destination")),
        ("贸易术语 Trade Term", order["term"]),
        ("发票号 Invoice No.", pi_no),
        ("唛头 Shipping Marks", "________________"),
    ]
    for i, (k, v) in enumerate(info, 4):
        _info(ws, i, k, v, 6)
    hrow = 4 + len(info) + 1
    head = ["序号", "产品", "型号", "数量", "单位", "每箱数量", "箱数", "单箱尺寸",
            "单箱体积\nm³", "总体积\nm³", "单箱毛重\nkg", "总毛重\nkg", "单箱净重\nkg",
            "总净重\nkg", "HS 编码", "备注"]
    _head(ws, hrow, head, fill="FCE4D6", height=42)
    for i, p in enumerate(products, 1):
        row = hrow + i
        vals = [i, p["name"], p["model"], p["qty"], p["unit"], p["per_ctn"], p["cartons"],
                p["dims_text"] or "—", p["dims"] if p["dims"] is not None else "—",
                p["volume_total"] if p["volume_total"] is not None else "—",
                p["gross"] if p["gross"] is not None else "—",
                p["gross_total"] if p["gross_total"] is not None else "—",
                p["net"] if p["net"] is not None else "—",
                p["net_total"] if p["net_total"] is not None else "—",
                p["hs"] or "—", "；".join(p["notes"]) or ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row, j, v)
            if j == 4:
                c.number_format = "#,##0.###"
            elif j in (6, 7):
                c.number_format = "#,##0.###"
            elif j in (9, 10):
                c.number_format = "0.0000"
            elif j in (11, 12, 13, 14):
                c.number_format = "#,##0.00"
    trow = hrow + len(products) + 1
    vals = ["合计", "", "", tot["qty"], "", "", tot["cartons"], "", "", tot["volume"],
            "", tot["gross"], "", tot["net"], "", ""]
    for j, v in enumerate(vals, 1):
        c = ws.cell(trow, j, v)
        c.font = Font(bold=True)
        if j == 4:
            c.number_format = "#,##0.###"
        elif j == 7:
            c.number_format = "#,##0"
        elif j == 10:
            c.number_format = "0.0000"
        elif j in (12, 14):
            c.number_format = "#,##0.00"
    n = trow + 2
    _note(ws, n, ncol, "箱数 = 数量 ÷ 每箱数量，向上取整；没填每箱数量时按每箱 1 件算。"
                       "单箱毛重/净重按每箱计，尺寸默认厘米（写 mm 或 m 会自动换算成米）。", bold=True)
    n += 1
    _note(ws, n, ncol, "本装箱单为测算底稿，实际箱数、毛净重以工厂装箱实测为准；"
                       "唛头、发票号、船名航次请在出运前补齐。")
    _widths(ws, [6, 22, 14, 9, 7, 10, 8, 16, 10, 10, 10, 10, 10, 10, 14, 26])
    ws.freeze_panes = ws.cell(hrow + 1, 1)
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
        return self.p(text, 8.5, color=(120, 120, 120))

    def h(self, text, size=12):
        q = self.p(text, size, "黑体", True, before=8, after=3)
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
        self.p(after=3)
        return t

    def save(self, out):
        self.d.save(str(out))


ONES = ["ZERO", "ONE", "TWO", "THREE", "FOUR", "FIVE", "SIX", "SEVEN", "EIGHT", "NINE",
        "TEN", "ELEVEN", "TWELVE", "THIRTEEN", "FOURTEEN", "FIFTEEN", "SIXTEEN",
        "SEVENTEEN", "EIGHTEEN", "NINETEEN"]
TENS = ["", "", "TWENTY", "THIRTY", "FORTY", "FIFTY", "SIXTY", "SEVENTY", "EIGHTY", "NINETY"]


def _w3(n):
    if n < 20:
        return ONES[n]
    if n < 100:
        t, r = divmod(n, 10)
        return TENS[t] + ("-" + ONES[r] if r else "")
    h, r = divmod(n, 100)
    return ONES[h] + " HUNDRED" + (" AND " + _w3(r) if r else "")


def int_words(n):
    if n == 0:
        return "ZERO"
    parts = []
    for div, name in ((10 ** 9, "BILLION"), (10 ** 6, "MILLION"), (1000, "THOUSAND")):
        if n >= div:
            parts.append(_w3(n // div) + " " + name)
            n %= div
    if n:
        parts.append(_w3(n))
    return " ".join(parts)


def usd_words(x):
    cents = int(round(float(x) * 100))
    dollars, c = divmod(cents, 100)
    s = "SAY TOTAL US DOLLARS " + int_words(dollars)
    if c:
        s += " AND CENTS " + int_words(c)
    return s + " ONLY"


def write_pi(out, order, products, tot, mode, pi_no):
    term = order["term"]
    d = Doc()
    d.p("形式发票", 20, "黑体", True, center=True, after=0)
    d.p("PROFORMA INVOICE", 16, "黑体", True, center=True, after=8)
    d.hint("本形式发票为报价和收款参考，不作税务发票使用；银行信息请填写实际收款账户。")

    meta = [
        ("Seller / Exporter 卖方", "____________________________"),
        ("Buyer / Consignee 买方", order.get("customer") or "____________________________"),
        ("Invoice No. 发票号", pi_no),
        ("Date 日期", "________________"),
        ("Trade Terms 贸易术语", term),
        ("Port of Loading 装运港", "China Main Port / ________"),
        ("Port of Destination 目的港", order.get("destination") or "________________"),
        ("Payment Terms 付款方式", "T/T 30% deposit, balance before shipment / ________"),
        ("Currency 币种", "USD"),
    ]
    d.table(None, [[k, v] for k, v in meta], [5.2, 11.0], 9.5)

    d.p("货物明细 / Description of Goods", 11, "黑体", True, before=4, after=3)
    head = ["No. 序号", "Description 品名", "Model 型号", "HS Code 编码", "Qty 数量",
            "Unit Price 单价 (USD)", "Amount 金额 (USD)"]
    rows = []
    for i, p in enumerate(products, 1):
        rows.append([str(i), p["name"], p["model"] or "—", p["hs"] or "—",
                     f"{qfmt(p['qty'])} {p['unit']}", fmt(p["price_usd"]), fmt(p["revenue_usd"])])
    rows.append(["TOTAL 合计", "", "", "", "", "", fmt(tot["revenue_usd"])])
    t = d.table(head, rows, [1.2, 4.2, 2.4, 2.2, 1.6, 2.3, 2.3], 8.5)
    total_idx = len(rows)
    t.cell(total_idx, 0).merge(t.cell(total_idx, 4))

    d.p(usd_words(tot["revenue_usd"]), 9.5, "黑体", True, before=4, after=2)
    units = {p["unit"] for p in products}
    unit_txt = f" {next(iter(units))}" if len(units) == 1 else ""
    d.p(f"报价口径 / Pricing basis: {'Gross margin 毛利率' if mode == 'margin' else 'Cost plus 成本加成'}；"
        f"数量合计 / Total quantity: {qfmt(tot['qty'])}{unit_txt}；"
        f"总箱数 / Total cartons: {tot['cartons']}。", 9)
    d.p("报价有效期 / Validity: 30 days from the date of this invoice. 本报价自开票日起 30 天内有效。", 9)

    d.h("Bank Information 银行信息（请填写实际收款账户）", 11)
    bank = [
        ("Beneficiary 收款人", "____________________________"),
        ("A/C No. 账号", "____________________________"),
        ("Bank Name 开户行", "____________________________"),
        ("Bank Address 银行地址", "____________________________"),
        ("SWIFT Code", "____________________________"),
    ]
    d.table(None, [[k, v] for k, v in bank], [5.2, 11.0], 9.5)

    d.h("Remarks 备注", 11)
    remarks = [
        "1. This Proforma Invoice is for the Buyer's reference only and is not a tax invoice. "
        "本形式发票仅供买方参考，不作税务发票使用。",
        "2. Payment: T/T 30% deposit upon order confirmation, balance before shipment. "
        "付款：下单付 30% 定金，发货前付清余款。",
        "3. Shipment: within ____ days after receipt of deposit. 交期：收到定金后 ____ 天内出运。",
        "4. All bank charges outside the Seller's bank are for the Buyer's account. "
        "卖方银行以外的银行费用由买方承担。",
        "5. Please quote our Invoice No. in all payments and correspondence. "
        "付款和往来函件请注明本发票号。",
    ]
    for r in remarks:
        d.p(r, 9, after=2)
    d.p()
    d.p("Seller (Authorized Signature) 卖方（签字盖章）：____________________", 10, after=18)
    d.p("Buyer (Authorized Signature) 买方（签字确认）：____________________", 10)
    d.save(out)


# ---------- 命令 ----------

def _load(a, need_order=True):
    files = [Path(x) for x in a.files]
    if len(files) > 2:
        raise hk.UserError("最多两个文件：产品表 [订单信息表]")
    if not files:
        raise hk.UserError("请给产品表：ed.py quote 订单产品示例.xlsx 订单信息示例.xlsx"
                           "（先跑 sample 造一份示例）")
    products, _sheet = read_products(files[0])
    src = files[0].name
    order, osrc = {}, ""
    if len(files) == 2:
        raw, osrc = read_order(files[1])
        order = parse_order(raw, osrc)
    mode = mode_of(a.margin_mode)
    order = apply_cli(order, a, mode)
    cli_margin = rate_of(a.margin, mode, "目标毛利率") if a.margin is not None else None
    errs = prepare_products(products, mode, cli_margin)
    if errs:
        raise hk.UserError("目标毛利率有 {} 处不对，先改：\n{}".format(len(errs), "\n".join("  · " + e for e in errs)))
    return files, products, src, order, osrc, mode, cli_margin


def cmd_quote(a):
    files, products, src, order, osrc, mode, _ = _load(a)
    order_errs, order_warns = validate_order(order)
    prod_errs, prod_warns = [], []
    for p in products:
        e, w = validate_product(p, mode)
        prod_errs.extend(f"第 {p['row']} 行（{p['name']}）：{x}" for x in e)
        prod_warns.extend(f"第 {p['row']} 行（{p['name']}）：{x}" for x in w)
    errs = order_errs + prod_errs
    if errs:
        raise hk.UserError("有 {} 处不能算，先改：\n{}".format(
            len(errs), "\n".join("  · " + e for e in errs)))

    products, tot, cif_ok = evaluate(products, order, mode)
    term, rate = order["term"], order["rate"]
    pi_no = a.pi_no or "________"

    print("外贸单证测算（本机算，不联网、不上传）\n")
    print("【订单】")
    print(f"  客户        {order.get('customer') or '（未填）'}")
    print(f"  目的地      {order.get('destination') or '（未填）'}")
    print(f"  贸易术语    {term}")
    print(f"  汇率        1 USD = {rate:.4f} CNY")
    print(f"  内陆/报关/港杂  {fmt(order.get('inland') or 0)} / {fmt(order.get('customs') or 0)} / "
          f"{fmt(order.get('port') or 0)} 元（按数量分摊）")
    print(f"  海运费      " + (fmt(order.get("freight")) + " 元（按数量分摊）"
                              if order.get("freight") is not None else "未填"))
    print(f"  保险费率    " + (pct(order.get("insurance"), 3) if order.get("insurance") is not None else "未填"))
    print(f"  退税率      " + (pct(order.get("rebate")) if order.get("rebate") is not None else "未填（按 0 计）"))
    print(f"  定价口径    " + ("目标毛利率：报价 = 成本 ÷ (1 − 毛利率)" if mode == "margin"
                              else "成本加成：报价 = 成本 × (1 + 加成率)"))

    print("\n【报价】")
    widths = [24, 15, 9, 13, 13, 13, 15, 9]
    head_row(["产品", "型号", "数量", "报价 RMB", "报价 USD", "成本 RMB", "金额 RMB", "毛利率"], widths)
    for p in products:
        row_out([p["name"], p["model"] or "—", qfmt(p["qty"]), fmt(p["price"]), fmt(p["price_usd"]),
                 fmt(p["cost"]), fmt(p["revenue"]), pct(p["gross_margin"])],
                widths, [0, 0, 1, 1, 1, 1, 1, 1])

    print("\n【合计】")
    print(f"  订单总额    RMB {fmt(tot['revenue'])}　/　USD {fmt(tot['revenue_usd'])}")
    print(f"  出口成本    RMB {fmt(tot['cost'])}")
    print(f"  报价毛利    RMB {fmt(tot['profit'])}（毛利率 {pct(tot['gross_margin'])}）")
    print(f"  退税收益    RMB {fmt(tot['rebate'])}")
    print(f"  实际毛利    RMB {fmt(tot['actual_profit'])}（含退税，实际毛利率 {pct(tot['actual_margin'])}）")
    print(f"  装箱合计    {fmt(tot['cartons'], 0)} 箱　/　毛重 {fmt(tot['gross'])} kg　/　"
          f"净重 {fmt(tot['net'])} kg　/　体积 {fmt(tot['volume'], 3)} m³")

    assumptions = []
    if cif_ok:
        assumptions.append(f"CIF 保险 = CIF × 110% × {pct(order.get('insurance'), 3)}，用公式反解。")
    else:
        assumptions.append("缺海运费或保险费率，CIF 成本和 CIF 报价没测算（表里显示 —）。")
    if order.get("rebate") is None:
        assumptions.append("没填退税税率，退税收益按 0 计；13% 增值税口径下退税额 = 出厂价 ÷ 1.13 × 退税率。")
    if all(order.get(k) is None for k in FEE_KEYS):
        assumptions.append("内陆运费、报关费、港杂费没填，按 0 计（FOB 成本 = 出厂价）。")
    for p in products:
        if p["notes"]:
            assumptions.append(f"{p['name']}：" + "；".join(p["notes"]) + "。")

    if order_warns or prod_warns:
        print("\n【提醒】")
        for w in order_warns + prod_warns:
            print(f"  ⚠ {w}")

    d = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_q = hk.new_path(d / "报价单.xlsx")
    out_p = hk.new_path(d / "形式发票.docx")
    out_l = hk.new_path(d / "装箱单.xlsx")
    out_f = hk.new_path(d / "利润测算.xlsx")
    write_quotation(out_q, order, products, tot, mode, cif_ok, assumptions, src)
    write_pi(out_p, order, products, tot, mode, pi_no)
    write_packing(out_l, order, products, tot, src, pi_no)
    write_profit(out_f, order, products, tot, mode, src)
    print(f"\n已存：{out_q}")
    print(f"已存：{out_p}")
    print(f"已存：{out_l}")
    print(f"已存：{out_f}")
    print(f"\n{DISCLAIM}")
    return 0


def cmd_check(a):
    if not a.files:
        return selftest()

    files, products, src, order, osrc, mode, cli_margin = _load(a)
    print(f"检查 {files[0].name}" + (f" + {files[1].name}" if len(files) == 2 else "") + "\n")

    bad = warn = 0
    print(f"【产品表】读到 {len(products)} 款（{src}）")
    for p in products:
        errs, warns = validate_product(p, mode)
        info = (f"数量 {qfmt(p['qty'])}，出厂价 {fmt(p['factory'])}，"
                f"目标 {pct(p['target']) if p['target'] is not None else '未填'}"
                f"（{p['target_src'] or '无'}）")
        if errs:
            bad += 1
            print(f"  ✘ 第 {p['row']} 行（{p['name']}）：{'；'.join(errs)}")
        elif warns:
            warn += len(warns)
            print(f"  ⚠ 第 {p['row']} 行（{p['name']}）：{info}；{'；'.join(warns)}")
        else:
            print(f"  ✔ 第 {p['row']} 行（{p['name']}）：{info}")

    if len(files) == 2 or any(getattr(a, k, None) is not None for k in
                              ("term", "rate", "freight", "insurance", "rebate")):
        oerrs, owarns = validate_order(order)
        print("\n【订单信息】")
        if oerrs:
            bad += len(oerrs)
            for e in oerrs:
                print(f"  ✘ {e}")
        elif owarns:
            warn += len(owarns)
            print(f"  ✔ 贸易术语 {order.get('term')}，汇率 1 USD = {fmt(order.get('rate'), 4)} CNY"
                  f"（有 {len(owarns)} 条提醒）")
            for w in owarns:
                print(f"    ⚠ {w}")
        else:
            print(f"  ✔ 贸易术语 {order.get('term')}，汇率 1 USD = {fmt(order.get('rate'), 4)} CNY，"
                  f"费用和费率齐全")
    else:
        print("\n【订单信息】没给")
        print("  ⚠ quote 还需要「汇率」和「贸易术语」：写在订单信息表里，或用 --rate / --term 传")

    print()
    if bad:
        print(f"结论：{bad} 处不能算，改完再 quote。" + (f"另有 {warn} 条提醒。" if warn else ""))
        return 2
    if not (len(files) == 2 or any(getattr(a, k, None) is not None for k in
                                   ("term", "rate", "freight", "insurance", "rebate"))):
        print("结论：产品表都能算；订单信息还没给，quote 前要补「汇率」和「贸易术语」。")
        return 0
    print("结论：都能算。" + (f"有 {warn} 条提醒，不挡报价，但建议核对。" if warn else ""))
    print("\n下一步：ed.py quote 产品表 [订单信息表]")
    return 0


SAMPLE_PRODUCTS = [
    # 产品, 型号, 数量, 出厂价, 每箱数量, 包装尺寸, 毛重/箱, 净重/箱, HS, 目标毛利率
    ("LED 台灯", "LT-200", 1000, 68.00, 20, "52×38×32", 11.5, 9.8, "9405.21", "22%"),
    ("不锈钢保温杯", "VB-500", "1,200 PCS", 32.00, 40, "55×42×36", 14.2, 12.5, "9617.00", "18%"),
    ("帆布购物袋", "TB-01", 3000, 9.50, 100, "60×40×35", 13.0, 12.2, "4202.92", "25%"),
    ("竹制收纳盒", "BB-30", 800, 41.00, 30, "48×35×30", 9.6, 8.4, "4420.90", "20%"),
]

SAMPLE_ORDER = [
    ("客户名", "Nordic Home AB"),
    ("目的地", "Hamburg, Germany"),
    ("贸易术语", "CIF"),
    ("汇率", 7.15),
    ("海运费（元）", 6800),
    ("保险费率", "0.3%"),
    ("退税税率", "13%"),
    ("内陆运费（元）", 1200),
    ("报关费（元）", 350),
    ("港杂费（元）", 800),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    d = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_p = hk.new_path(d / "订单产品示例.xlsx")
    out_o = hk.new_path(d / "订单信息示例.xlsx")

    wb = Workbook()
    ws = wb.active
    ws.title = "产品"
    ws["A1"] = "示例：产品成本和包装（数字是编的，只用来试 check / quote）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["产品", "型号", "数量", "出厂价（元）", "每箱数量", "包装尺寸（cm）",
            "毛重（kg/箱）", "净重（kg/箱）", "HS编码", "目标毛利率"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, row in enumerate(SAMPLE_PRODUCTS, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 4:
                c.number_format = "#,##0.00"
    for j, w in enumerate([20, 12, 12, 12, 10, 16, 12, 12, 12, 11], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("填表说明")
    for i, t in enumerate([
        "产品 / 型号：必填「产品」；型号可以空着，PI 里会显示 —。",
        "数量：写 1000 或 1,000 PCS 都行，单位会自动认出来（PCS / 件 / 套 / 台）。",
        "出厂价：人民币含税价（含 13% 增值税），不是美元价。",
        "每箱数量：装箱用。没填就按每箱 1 件算，箱子数会偏大。",
        "包装尺寸：单箱外尺寸，默认厘米；写 500×400×300mm 会自动换成米。",
        "毛重 / 净重：按每箱计（kg/箱），不是单件重量。",
        "HS 编码：可空；填了会带进 PI 和装箱单。",
        "目标毛利率：22% 或 0.22 都行；用加成率口径时加 --margin-mode markup。",
        "表头写「产品」「数量」「出厂价」就能认出，括号里的单位会自动忽略。",
    ], 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 90
    wb.save(str(out_p))

    wb2 = Workbook()
    ws3 = wb2.active
    ws3.title = "订单信息"
    ws3["A1"] = "示例：订单信息（汇率、运费、费率都要按实际改）"
    ws3["A1"].font = Font(bold=True, size=12)
    for j, (k, v) in enumerate(SAMPLE_ORDER, 1):
        c = ws3.cell(2, j, k)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E2EFDA")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws3.cell(3, j, v)
    for j, w in enumerate([12, 18, 12, 10, 13, 11, 11, 13, 12, 12], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ws4 = wb2.create_sheet("填表说明")
    for i, t in enumerate([
        "客户名：买方英文名，会写进 PI 的 Buyer / Consignee。",
        "目的地：目的港或目的国，写进 PI 和装箱单。",
        "贸易术语：FOB / CIF / EXW；CIF 必须有海运费和保险费率。",
        "汇率：1 美元 = 多少人民币，例如 7.15。",
        "海运费：整单人民币总额，脚本按各款数量占比分摊到每件。",
        "保险费率：0.3% 或 0.003 都行；保险 = CIF × 110% × 费率。",
        "退税税率：13% 或 0.13；退税额 = 出厂价 ÷ 1.13 × 退税率。",
        "内陆运费 / 报关费 / 港杂费：整单人民币总额，按数量分摊；不填按 0 计。",
        "也可以做成「字段 | 值」两列的竖表，脚本会自动认。",
    ], 1):
        ws4.cell(i, 1, t)
    ws4.column_dimensions["A"].width = 90
    wb2.save(str(out_o))

    print(f"已存：{out_p}")
    print(f"已存：{out_o}")
    print("\n4 款产品、1 张订单（CIF、汇率 7.15、退税 13%），故意放了 3 个点：")
    print("  · 保温杯数量写成 1,200 PCS（试容错）")
    print("  · 包装尺寸和毛净重都有（装箱单能算箱数、体积、总重）")
    print("  · 订单有内陆运费、报关、港杂（FOB 成本不只是出厂价）")
    print("\n接着跑：check 订单产品示例.xlsx 订单信息示例.xlsx")
    print("        quote 订单产品示例.xlsx 订单信息示例.xlsx")
    return 0


def selftest():
    bad = 0

    def ok(cond, label, got=""):
        nonlocal bad
        if cond:
            print(f"  ✔ {label}")
        else:
            print(f"  ✘ {label}：{got}")
            bad += 1

    print("内置算例自检（报价引擎）\n")
    ok(abs(quote_price(100, 0.2, "margin") - 125) < 0.01,
       "毛利率口径：成本 100、毛利率 20% → 报价 125")
    ok(abs(quote_price(100, 0, "margin") - 100) < 0.01,
       "毛利率 0 → 报价 = 成本")
    ok(abs(quote_price(100, 0.15, "markup") - 115) < 0.01,
       "加成率口径：成本 100、加成 15% → 报价 115")
    ok(abs(quote_price(115, 0.2, "margin") - 143.75) < 0.01,
       "FOB 成本 115、毛利率 20% → 143.75")
    try:
        quote_price(100, 1.0, "margin")
        ok(False, "毛利率 100% 应报错", "没有报错")
    except hk.UserError:
        ok(True, "毛利率 100% 报错（分母为 0）")

    cif = cif_from(115, 5, 0.003)
    ok(abs(cif - 120.3973005) < 0.001, "CIF = (115 + 5) ÷ (1 − 1.1 × 0.3%) = 120.3973", f"{cif:.6f}")
    ok(abs(cif * 1.1 * 0.003 - (cif - 120)) < 0.001, "保险 = CIF × 110% × 费率，加回去正好等于 CIF")
    try:
        from openpyxl import Workbook  # noqa: F401
    except ImportError:
        pass

    ok(abs(num("1,000 PCS") - 1000) < 1e-9, "数量「1,000 PCS」→ 1000")
    ok(abs(num("$1,234.50") - 1234.5) < 1e-9, "金额「$1,234.50」→ 1234.50")
    ok(abs(num("12.5万元") - 125000) < 1e-9, "「12.5万元」→ 125000")
    q, u = qty_of("1,000 PCS")
    ok(q == 1000 and u == "PCS", "数量和单位分开认（1,000 PCS）", f"{q}/{u}")
    ok(abs(dims_of("50×40×30cm") - 0.06) < 1e-9, "尺寸 50×40×30cm → 0.06 m³", f"{dims_of('50×40×30cm')}")
    ok(abs(dims_of("500×400×300mm") - 0.06) < 1e-9, "尺寸 500×400×300mm → 0.06 m³")
    ok(rate_of("0.3%", "insurance", "") == 0.003, "保险费率 0.3% → 0.003")
    ok(rate_of("13%", "rebate", "") == 0.13, "退税率 13% → 0.13")
    ok(rate_of("22", "margin", "") == 0.22, "毛利率 22 → 22%")
    ok(term_of("CIF Hamburg") == "CIF", "贸易术语「CIF Hamburg」→ CIF")
    ok(key_of("Unit Price (USD)", PRODUCT_ALIAS) == "price", "英文表头 Unit Price (USD) 认成出厂价")
    ok(key_of("每箱数量", PRODUCT_ALIAS) == "pcs_ctn", "「每箱数量」不会误认成数量")
    ok(key_of("出厂价（元）", PRODUCT_ALIAS) == "price", "中文表头带括号也能认（出厂价（元））")
    ok(math.ceil(1000 / 30) == 34, "箱数向上取整：1000 ÷ 30 → 34 箱")
    ok(abs(113 / 1.13 * 0.13 - 13) < 1e-9, "退税额：出厂价 113、税率 13% → 13 元")
    ok(abs(715 / 7.15 - 100) < 1e-9, "人民币 715 ÷ 汇率 7.15 → 100 美元")
    w = usd_words(1234.56)
    ok("ONE THOUSAND TWO HUNDRED AND THIRTY-FOUR" in w and "CENTS FIFTY-SIX" in w,
       "PI 金额大写：1234.56 美元", w)

    if bad:
        print(f"\n结论：{bad} 个算例不对，先别用。")
        return 2
    print("\n结论：引擎正常，可以 quote。")
    print(f"（{DISCLAIM}）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读产品表、订单表，能写报价单、装箱单、利润测算")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写形式发票（PI）")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("支持 .xlsx 和 .csv；中英文表头都能自动认；本机运行：不联网、不用 Key、不上传数据。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ed.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def add_order_args(c):
        c.add_argument("--term", help="贸易术语：FOB / CIF / EXW（覆盖订单信息表）")
        c.add_argument("--rate", type=float, help="汇率：1 美元 = 多少人民币（覆盖订单信息表）")
        c.add_argument("--freight", type=float, help="海运费总额（元，按数量分摊）")
        c.add_argument("--insurance", help="保险费率，如 0.3%% 或 0.003")
        c.add_argument("--rebate", help="出口退税率，如 13%% 或 0.13")
        c.add_argument("--inland", type=float, help="内陆运费总额（元，按数量分摊）")
        c.add_argument("--customs", type=float, help="报关费总额（元，按数量分摊）")
        c.add_argument("--port", type=float, help="港杂费总额（元，按数量分摊）")
        c.add_argument("--margin-mode", default="margin",
                       help="定价口径：margin（毛利率，默认）或 markup（加成率）")
        c.add_argument("--margin", help="目标毛利率/加成率，如 22%% 或 0.22（覆盖表里的值）")
        c.add_argument("--customer", help="客户名（覆盖订单信息表）")
        c.add_argument("--destination", help="目的地/目的港（覆盖订单信息表）")
        c.add_argument("--pi-no", help="PI 发票号（默认留空占位）")

    q = s.add_parser("quote", help="算 EXW/FOB/CIF 报价和利润，出报价单、PI、装箱单、利润测算")
    q.add_argument("files", nargs="*", help="产品表，可选再给订单信息表（.xlsx / .csv）")
    add_order_args(q)
    q.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")

    c = s.add_parser("check", help="分级检查产品表和订单信息；不带参数跑内置算例自检")
    c.add_argument("files", nargs="*", help="产品表，可选再给订单信息表")
    add_order_args(c)

    sm = s.add_parser("sample", help="造产品表和订单信息示例")
    sm.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    return hk.run(p, {"quote": cmd_quote, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
