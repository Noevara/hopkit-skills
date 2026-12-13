"""BOM 物料清单核对：读多层级 BOM（父项编码、子项编码、用量、损耗率、单位、单价）和库存表，
递归展开到末级，按「父项需求 × 用量 × (1 + 损耗)」逐层算毛需求、按库存算净需求和缺口，
查循环引用、父子用量异常、单位缺失、库存表缺编码、库存缺口、同名不同编码，
出《BOM展开表.xlsx》（展开明细、按物料汇总、缺料清单、成本汇总）和《问题清单.md》。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import math
import re
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

import hk_route as hk

DISCLAIM = ("展开只按 BOM 里的用量和损耗率算，不含工艺损耗之外的报废、不含替代料和批次；"
            "净需求按「毛需求 − 现有库存」算，没有考虑在途、已分配和在制，采购前请对一遍库存。")

HEAD_FILL = "DCE6F1"
WARN_FILL = "FFF2CC"
BAD_FILL = "F8CBAD"
OK_FILL = "E2EFDA"

MAX_DEPTH = 20
MAX_ROWS = 200000
DISCRETE_UNITS = ("个", "件", "只", "套", "台", "条", "根", "片", "块", "张", "把", "支",
                  "颗", "组", "盒", "箱", "包", "卷", "对", "双", "枚", "pcs", "pc", "set")

BOM_FIELDS = ["pcode", "pname", "ccode", "cname", "qty", "loss", "unit", "level", "price",
              "remark"]
BOM_CN = {"pcode": "父项编码", "pname": "父项名称", "ccode": "子项编码", "cname": "子项名称",
          "qty": "用量", "loss": "损耗率", "unit": "单位", "level": "层级", "price": "单价",
          "remark": "备注"}
BOM_ALIASES = {
    "pcode": ("父项编码", "父件编码", "父物料编码", "父项物料编码", "上级编码", "父编码", "父项"),
    "pname": ("父项名称", "父件名称", "父物料名称", "上级名称", "父项物料名称"),
    "ccode": ("子项编码", "子件编码", "子物料编码", "子项物料编码", "下级编码", "元件编码",
              "子编码", "子项"),
    "cname": ("子项名称", "子件名称", "子物料名称", "元件名称", "下级名称", "子项物料名称"),
    "qty": ("用量", "单位用量", "组成数量", "数量", "单耗", "用量(件)"),
    "loss": ("损耗率", "损耗", "损耗%", "损耗（%）", "报废率", "损耗系数", "不良率"),
    "unit": ("单位", "计量单位", "基本单位", "单位名称"),
    "level": ("层级", "层号", "BOM层级", "层级号", "层次", "级次"),
    "price": ("单价", "标准单价", "材料单价", "单位成本", "含税单价", "价格"),
    "remark": ("备注", "说明", "注释"),
}

STOCK_FIELDS = ["code", "name", "stock", "safe", "price", "remark"]
STOCK_CN = {"code": "物料编码", "name": "名称", "stock": "现有库存", "safe": "安全库存",
            "price": "单价", "remark": "备注"}
STOCK_ALIASES = {
    "code": ("物料编码", "库存编码", "存货编码", "物料号", "物料代码", "编码"),
    "name": ("物料名称", "存货名称", "名称", "品名"),
    "stock": ("现有库存", "库存数量", "现存量", "结存数量", "库存", "结存", "在库数量"),
    "safe": ("安全库存", "最低库存", "安全存量", "最低存量"),
    "price": ("单价", "存货单价", "加权平均单价", "单位成本", "价格"),
    "remark": ("备注", "说明"),
}

BOM_NEED = ("pcode", "ccode", "qty")
STOCK_NEED = ("code", "stock")

KINDS = [
    ("cycle", "✘", "循环引用"),
    ("blank", "✘", "编码或名称空着"),
    ("qty", "✘", "用量不是数字或 ≤0"),
    ("loss", "✘", "损耗率异常"),
    ("unit", "✘", "单位缺失"),
    ("no_stock", "✘", "BOM 里的编码库存表里没有"),
    ("dup_line", "⚠", "同一父项下重复登记同一个子项"),
    ("sibling", "⚠", "同一父项下用量异常"),
    ("same_name", "⚠", "同名不同编码"),
    ("multi_name", "⚠", "同一编码对应多个名称"),
    ("level", "⚠", "层级列和实际展开深度不一致"),
    ("stock_neg", "✘", "库存数量不是数字或 <0"),
    ("stock_dup", "⚠", "库存表编码重复"),
    ("safe", "⚠", "库存低于安全库存"),
    ("orphan", "⚠", "顶层项不止一个"),
]

EXCLUDE = ("合计", "小计", "总计", "汇总")
FW = str.maketrans("０１２３４５６７８９．／－：％　", "0123456789./-:% ")


# ---------- 通用小工具 ----------

def sval(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return f"{v:%Y-%m-%d}"
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def norm(s):
    t = str(s or "").replace("\n", "").replace("\r", "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　,，。、;；:：!！?？\"'“”‘’\-_/]", "", t).lower()


def name_key(s):
    return re.sub(r"\s+", "", str(s or "").replace("　", "")).lower()


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    k = max(0, n - dw(s))
    return (" " * k + s) if right else (s + " " * k)


def print_table(head, rows):
    if not rows:
        return
    widths = [max(dw(h), *(dw(str(r[i])) if i < len(r) else 0 for r in rows))
              for i, h in enumerate(head)]
    print("  ".join(pad(h, w) for h, w in zip(head, widths)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(r[i] if i < len(r) else "", w) for i, w in enumerate(widths)))


def num(x, nd=3):
    if x is None:
        return ""
    v = round(float(x), nd)
    if abs(v - round(v)) < 1e-9:
        return str(int(round(v)))
    return f"{v:.{nd}f}".rstrip("0").rstrip(".")


def money(x, nd=2):
    if x is None:
        return ""
    return f"{round(float(x), nd):,.{nd}f}"


def clip(s, n):
    s = str(s or "")
    return s if dw(s) <= n else s[:max(1, n - 1)] + "…"


def to_num(v):
    """返回 (数值, 是否认得出)。空着算认得出，值为 None。"""
    if v is None:
        return None, True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        return float(v), True
    s = str(v).strip().translate(FW)
    if not s:
        return None, True
    s = s.replace(",", "").replace("，", "")
    pct = s.endswith("%") or s.endswith("％")
    s = s.rstrip("%％").strip()
    try:
        f = float(s)
    except ValueError:
        return None, False
    return (f / 100.0 if pct else f), True


def ceil_qty(x, unit):
    u = str(unit or "").strip().lower()
    if u in DISCRETE_UNITS:
        return int(math.ceil(round(x, 6)))
    return round(x, 3)


# ---------- 读表 ----------

def read_book(f, sheet=None):
    if f.suffix.lower() == ".csv":
        return {"CSV": read_csv(f)}, ["CSV"]
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx、.xlsm、.csv")
    names = wb.sheetnames
    if sheet and sheet not in names:
        raise hk.UserError(f"{f.name} 里没有「{sheet}」这个工作表；现有：" + "、".join(names))
    data = {nm: [list(r) for r in wb[nm].iter_rows(values_only=True)] for nm in names}
    wb.close()
    return data, names


def read_csv(f):
    raw = f.read_bytes()
    text = None
    for enc in ("utf-8-sig", "gb18030", "utf-8"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            pass
    if text is None:
        text = raw.decode("utf-8", "replace")
    return [list(r) for r in csv.reader(io.StringIO(text))]


def match_headers(cells, order, aliases):
    found, used = {}, set()
    for j, raw in enumerate(cells):
        h = norm(raw)
        if not h:
            continue
        best, best_score = None, 0
        for field in order:
            for a in aliases[field]:
                a = norm(a)
                if not a:
                    continue
                if h == a:
                    score = 1000 + len(a)
                elif h.endswith(a):
                    score = 600 + len(a)
                elif h.startswith(a):
                    score = 400 + len(a)
                elif len(a) >= 2 and a in h:
                    score = 200 + len(a)
                else:
                    continue
                if score > best_score and field not in found:
                    best, best_score = field, score
        if best and best not in found and j not in used:
            found[best] = j
            used.add(j)
    return found


def detect_header(rows, order, aliases, need, extra=0):
    best = None
    for i, r in enumerate(rows[:15]):
        cols = match_headers(r, order, aliases)
        if not all(k in cols for k in need):
            continue
        score = len(cols) * 10 + extra
        if best is None or score > best[0]:
            best = (score, cols, i)
    return (best[2], best[1]) if best else None


def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


# ---------- 读入 BOM 和库存 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    data, names = read_book(f, getattr(a, "sheet", None))

    bom_sheet, bom_rows, bom_hit = None, None, None
    for nm in names:
        hit = detect_header(data[nm], BOM_FIELDS, BOM_ALIASES, BOM_NEED)
        if hit and (bom_hit is None or len(hit[1]) > len(bom_hit[1])):
            bom_sheet, bom_rows, bom_hit = nm, data[nm], hit
    if bom_hit is None:
        raise hk.UserError(
            f"{f.name} 里没认出 BOM 表头。至少要写「父项编码」「子项编码」「用量」三列，"
            f"建议再带「父项名称」「子项名称」「损耗率」「单位」「单价」；没有表可以先跑 sample。")

    stock_sheet, stock_rows, stock_hit = None, None, None
    if getattr(a, "stock", None):
        sf = hk.need_file(a.stock, ".xlsx", ".xlsm", ".csv")
        sdata, snames = read_book(sf, getattr(a, "stock_sheet", None))
        for nm in snames:
            hit = detect_header(sdata[nm], STOCK_FIELDS, STOCK_ALIASES, STOCK_NEED)
            if hit and (stock_hit is None or len(hit[1]) > len(stock_hit[1])):
                stock_sheet, stock_rows, stock_hit = nm, sdata[nm], hit
        if stock_hit is None:
            raise hk.UserError(f"{sf.name} 里没认出库存表头，至少要有「物料编码」「现有库存」两列")
    else:
        for nm in names:
            if nm == bom_sheet:
                continue
            hit = detect_header(data[nm], STOCK_FIELDS, STOCK_ALIASES, STOCK_NEED)
            if hit and (stock_hit is None or len(hit[1]) > len(stock_hit[1])):
                stock_sheet, stock_rows, stock_hit = nm, data[nm], hit

    hrow, cols = bom_hit
    lines = parse_bom(bom_rows, hrow, cols)
    if not lines:
        raise hk.UserError(f"{f.name} 的 BOM 表里表头下面一条都没读到。")
    stock, stock_bad = ({}, [])
    if stock_hit:
        stock, stock_bad = parse_stock(stock_rows, stock_hit[0], stock_hit[1])
    return {
        "file": f, "bom_sheet": bom_sheet, "bom_cols": cols, "bom_hrow": hrow,
        "lines": lines, "stock": stock, "stock_bad": stock_bad,
        "stock_sheet": stock_sheet or "（没有库存表）",
        "stock_cols": stock_hit[1] if stock_hit else {},
    }


def parse_bom(rows, hrow, cols):
    lines = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        if any(t in sval(cell(r, cols[k])) for t in EXCLUDE
               for k in ("pcode", "ccode") if k in cols):
            continue
        qty, qty_ok = to_num(cell(r, cols.get("qty")))
        loss, loss_ok = to_num(cell(r, cols.get("loss")))
        price, price_ok = to_num(cell(r, cols.get("price")))
        lv, lv_ok = to_num(cell(r, cols.get("level")))
        lines.append({
            "row": i + 1,
            "pcode": sval(cell(r, cols.get("pcode"))),
            "pname": sval(cell(r, cols.get("pname"))),
            "ccode": sval(cell(r, cols.get("ccode"))),
            "cname": sval(cell(r, cols.get("cname"))),
            "qty": qty, "qty_ok": qty_ok, "raw_qty": cell(r, cols.get("qty")),
            "loss": loss, "loss_ok": loss_ok, "raw_loss": cell(r, cols.get("loss")),
            "unit": sval(cell(r, cols.get("unit"))),
            "level": int(lv) if (lv is not None and lv_ok) else None,
            "raw_level": cell(r, cols.get("level")),
            "price": price, "price_ok": price_ok,
            "remark": sval(cell(r, cols.get("remark"))),
        })
    return lines


def parse_stock(rows, hrow, cols):
    stock, bad = {}, []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        code = sval(cell(r, cols.get("code")))
        if not code or any(t in code for t in EXCLUDE):
            continue
        q, ok = to_num(cell(r, cols.get("stock")))
        safe, safe_ok = to_num(cell(r, cols.get("safe")))
        price, price_ok = to_num(cell(r, cols.get("price")))
        rec = {"row": i + 1, "code": code, "name": sval(cell(r, cols.get("name"))),
               "stock": q, "stock_ok": ok, "raw_stock": cell(r, cols.get("stock")),
               "safe": safe, "safe_ok": safe_ok, "raw_safe": cell(r, cols.get("safe")),
               "price": price, "price_ok": price_ok,
               "remark": sval(cell(r, cols.get("remark")))}
        if code in stock:
            bad.append(rec)
            continue
        stock[code] = rec
    return stock, bad


# ---------- 图 ----------

def build_graph(lines):
    """返回 (父→子行, 编码→名称, 编码→单位, 编码→单价, 末级编码集, 顶层项列表)。"""
    children, names, units, prices = {}, {}, {}, {}
    for ln in lines:
        if ln["pcode"] and ln["ccode"]:
            children.setdefault(ln["pcode"], []).append(ln)
        if ln["pcode"] and ln["pname"]:
            names.setdefault(ln["pcode"], ln["pname"])
        if ln["ccode"]:
            if ln["cname"]:
                names.setdefault(ln["ccode"], ln["cname"])
            if ln["unit"]:
                units.setdefault(ln["ccode"], ln["unit"])
            if ln["price"] is not None:
                prices.setdefault(ln["ccode"], ln["price"])
    kids = set(children)
    all_child = {ln["ccode"] for ln in lines if ln["ccode"]}
    leaf = all_child - kids
    roots = []
    for ln in lines:
        if ln["pcode"] and ln["pcode"] not in all_child and ln["pcode"] not in roots:
            roots.append(ln["pcode"])
    return children, names, units, prices, leaf, roots


def find_cycles(lines):
    """在整张 BOM 图上找环（不依赖成品起点），返回一串环路径。"""
    adj = {}
    for ln in lines:
        if ln["pcode"] and ln["ccode"]:
            adj.setdefault(ln["pcode"], [])
            if ln["ccode"] not in adj[ln["pcode"]]:
                adj[ln["pcode"]].append(ln["ccode"])
    cycles, seen_cycles = [], set()
    state = {}          # 1 = 在栈上，2 = 走完了

    def dfs(node, stack):
        state[node] = 1
        for nxt in adj.get(node, []):
            if state.get(nxt) == 1:
                i = stack.index(nxt)
                cyc = stack[i:] + [nxt]
                key = frozenset(cyc)
                if key not in seen_cycles:
                    seen_cycles.add(key)
                    cycles.append(cyc)
            elif state.get(nxt, 0) == 0:
                dfs(nxt, stack + [nxt])
        state[node] = 2

    for n in list(adj):
        if state.get(n, 0) == 0:
            dfs(n, [n])
    return cycles


# ---------- 展开 ----------

def parse_demands(args, roots):
    out, bad = {}, []
    if not args:
        for r in roots:
            out[r] = 1.0
        return out, bad
    for chunk in args:
        for part in re.split(r"[,，;；\s]+", chunk):
            if not part:
                continue
            if "=" not in part and "：" not in part and ":" not in part:
                bad.append(part)
                continue
            k, v = re.split(r"[=：:]", part, maxsplit=1)
            q, ok = to_num(v)
            if not ok or q is None or q < 0:
                bad.append(part)
                continue
            out[k.strip()] = float(q)
    return out, bad


def explode(lines, demands):
    children = {}
    for ln in lines:
        if ln["pcode"] and ln["ccode"]:
            children.setdefault(ln["pcode"], []).append(ln)
    rows, agg = [], {}
    cycles_seen = []

    def walk(code, demand, depth, path, stack):
        if depth > MAX_DEPTH:
            raise hk.UserError(f"BOM 展开超过 {MAX_DEPTH} 层，可能数据有问题：{' > '.join(path)}")
        for ln in children.get(code, []):
            child = ln["ccode"]
            qty = ln["qty"] if (ln["qty_ok"] and ln["qty"] is not None) else 0.0
            loss = ln["loss"] if (ln["loss_ok"] and ln["loss"] is not None) else 0.0
            gross = demand * qty * (1 + loss)
            p = path + [child]
            rows.append({"level": depth, "path": " > ".join(p), "code": child,
                         "name": ln["cname"], "unit": ln["unit"], "qty": qty, "loss": loss,
                         "gross": gross, "pcode": code, "row": ln["row"],
                         "price": ln["price"], "leaf": child not in children})
            e = agg.setdefault(child, {"code": child, "name": ln["cname"], "unit": ln["unit"],
                                       "gross": 0.0, "leaf": child not in children,
                                       "min_level": depth, "price": ln["price"],
                                       "rows": []})
            e["gross"] += gross
            e["rows"].append(ln["row"])
            if child in stack:
                cycles_seen.append(stack[stack.index(child):] + [child])
                continue
            if len(rows) > MAX_ROWS:
                raise hk.UserError(f"展开行数超过 {MAX_ROWS} 行，BOM 可能有环或用量写成了大数，"
                                   f"先跑 check 看看")
            walk(child, gross, depth + 1, p, stack + [child])

    for root, q in demands.items():
        walk(root, q, 1, [root], [root])
    return rows, agg, cycles_seen


# ---------- 检查 ----------

def audit(ctx):
    lines, stock = ctx["lines"], ctx["stock"]
    issues = []

    def add(kind, ln, text, fix):
        issues.append({"kind": kind, "line": ln, "text": text, "fix": fix})

    names_by_code, codes_by_name = {}, {}
    pairs = [(ln["pcode"], ln["pname"]) for ln in lines] + \
            [(ln["ccode"], ln["cname"]) for ln in lines]
    pairs += [(r["code"], r["name"]) for r in stock.values()]
    for code, nm in pairs:
        if not code or not nm:
            continue
        names_by_code.setdefault(code, set()).add(nm)
        codes_by_name.setdefault(norm(nm), set()).add(code)

    # 空编码
    for ln in lines:
        if not ln["pcode"]:
            add("blank", ln, f"第 {ln['row']} 行父项编码空着（子项 {ln['ccode'] or '也空'}）",
                "补上父项编码；空父项这一行展不开，等于这条 BOM 丢了")
        if not ln["ccode"]:
            add("blank", ln, f"第 {ln['row']} 行子项编码空着（父项 {ln['pcode'] or '也空'}）",
                "补上子项编码；没有编码的物料采购和入库都对不上")

    # 用量
    for ln in lines:
        if not ln["qty_ok"]:
            add("qty", ln, f"第 {ln['row']} 行用量写的是「{clip(sval(ln['raw_qty']), 12)}」，不是数字",
                "改成数字（0.5、2、10 都行）；用量按「做 1 个父项要几个子项」填，别填总数量")
        elif ln["qty"] is not None and ln["qty"] <= 0:
            add("qty", ln, f"第 {ln['row']} 行用量是 {num(ln['qty'])}",
                "用量必须大于 0；不用的子项请从 BOM 里删掉，别用 0 或负数占位")

    # 损耗率
    for ln in lines:
        if not ln["loss_ok"]:
            add("loss", ln, f"第 {ln['row']} 行损耗率写的是「{clip(sval(ln['raw_loss']), 12)}」，认不出",
                "写成百分数（5%）或小数（0.05）；没有损耗就填 0 或留空")
        elif ln["loss"] is not None and (ln["loss"] < 0 or ln["loss"] > 1):
            add("loss", ln, f"第 {ln['row']} 行损耗率是 {num(ln['loss'], 4)}"
                f"（{num(ln['loss'] * 100, 2)}%）",
                "损耗率应在 0–100% 之间；填成 5 又带百分号的，改成 0.05 或 5%")

    # 单位
    for ln in lines:
        if ln["ccode"] and not ln["unit"]:
            add("unit", ln, f"第 {ln['row']} 行子项「{ln['ccode']} {clip(ln['cname'], 12)}」没有单位",
                "补上单位（个、件、千克、米…）；采购和领料按单位换算，没有单位容易多买少买")

    # 循环引用
    for cyc in find_cycles(lines):
        add("cycle", None, "循环引用：" + " → ".join(cyc),
            "BOM 不能自己用自己：把其中一条改到上一层，或者给其中一个换成别的编码；"
            "有环的 BOM 展不开，需求会算成无穷大")

    # 同一父项下重复子项
    seen = {}
    for ln in lines:
        if not (ln["pcode"] and ln["ccode"]):
            continue
        k = (ln["pcode"], ln["ccode"])
        seen.setdefault(k, []).append(ln)
    for (p, c), lst in seen.items():
        if len(lst) > 1:
            rows = "、".join(str(x["row"]) for x in lst)
            add("dup_line", lst[0],
                f"父项 {p} 下面子项 {c} 登记了 {len(lst)} 行（第 {rows} 行）",
                "同一父项下同一子项合并成一行，用量相加；两行会让需求算两遍")

    # 同一父项下用量异常
    for p, lst in children_of(lines).items():
        if len(lst) < 3:
            continue
        qs = sorted(x["qty"] for x in lst if x["qty"] and x["qty"] > 0)
        if len(qs) < 3:
            continue
        med = qs[len(qs) // 2]
        for ln in lst:
            if not ln["qty"] or ln["qty"] <= 0:
                continue
            if med > 0 and (ln["qty"] > med * 20 or ln["qty"] < med / 20):
                add("sibling", ln,
                    f"父项 {p} 下子项 {ln['ccode']} 用量 {num(ln['qty'])}，"
                    f"同层其他子项中位数 {num(med)}（共 {len(lst)} 个子项）",
                    "对一下是不是单位或小数点写错了（个写成千个、0.5 写成 500）；"
                    "确实是这么多，就在备注里写清为什么，免得下次又被改掉")

    # 同名不同编码
    for nm, codes in codes_by_name.items():
        if len(codes) > 1:
            cs = "、".join(sorted(codes)[:6])
            first = sorted(codes)[0]
            rep = sorted(names_by_code.get(first) or [nm])[0]
            add("same_name", None, f"「{clip(rep, 20)}」对应 {len(codes)} 个编码：{cs}",
                "同名不同编码会让需求分散到多个料号上，库存看着有、实际凑不齐；"
                "确认是不是新建料号时重复了，能并的并掉，不能并的在名称里加规格区分")
    for code, nms in names_by_code.items():
        if len(nms) > 1:
            add("multi_name", None, f"编码 {code} 有 {len(nms)} 个名称：{'、'.join(sorted(nms)[:4])}",
                "同一个编码只能有一个名称，统一成一个，不然按名称核对会漏")

    # 库存表里没有
    if stock:
        for ln in lines:
            if ln["ccode"] and ln["ccode"] not in stock:
                add("no_stock", ln, f"子项 {ln['ccode']}「{clip(ln['cname'], 12)}」在库存表里没有",
                    "库存表补上这个物料（现有库存填 0 也行）；不补的话缺料会按「库存 0」算，"
                    "采购清单可能多报")

    # 层级列
    lv = {}
    for ln in lines:
        if ln["level"] is not None and ln["pcode"] and ln["ccode"]:
            lv.setdefault(ln["row"], ln)
    if lv:
        children, _, _, _, leaf, roots = build_graph(lines)
        depth = {}

        def mark(code, d):
            if code in depth or d > MAX_DEPTH:
                return
            depth[code] = d
            for x in children.get(code, []):
                mark(x["ccode"], d + 1)

        for r in roots:
            mark(r, 0)
        for ln in lv.values():
            real = depth.get(ln["pcode"])
            if real is None:
                continue
            want = real + 1
            if ln["level"] != want:
                add("level", ln,
                    f"第 {ln['row']} 行层级写的是 {ln['level']}，按父子关系应在第 {want} 层"
                    f"（{ln['pcode']} 在第 {real} 层）",
                    "层级列和父子关系对不上，按父子展开的结果才算数；层级列建议直接留空让脚本算")

    # 库存数据
    for rec in ctx["stock_bad"]:
        add("stock_dup", None, f"库存表里编码 {rec['code']} 出现了不止一次",
            "合并成一行，现有库存相加；重复行会让库存被算成第一行的数")
    for code, rec in stock.items():
        if not rec["stock_ok"]:
            add("stock_neg", None,
                f"库存表 {code} 现有库存写的是「{clip(sval(rec['raw_stock']), 12)}」，不是数字",
                "改成数字；不知道就填 0，别写「若干」「待盘」")
        elif rec["stock"] is not None and rec["stock"] < 0:
            add("stock_neg", None, f"库存表 {code} 现有库存是 {num(rec['stock'])}",
                "负库存说明账实不符，先盘点再改；脚本按 0 算，会多算需求")
        if rec["safe_ok"] and rec["safe"] is not None and rec["safe"] < 0:
            add("safe", None, f"库存表 {code} 安全库存是负数 {num(rec['safe'])}",
                "安全库存不能为负，改成 0 或实际的警戒数量")
        elif (rec["safe"] is not None and rec["stock"] is not None
              and rec["safe"] > 0 and rec["stock"] < rec["safe"]):
            add("safe", None,
                f"库存表 {code} 现有 {num(rec['stock'])}，低于安全库存 {num(rec['safe'])}",
                "这个物料本来就是低库存状态，采购时一起补；缺料清单里已按净需求算")

    # 顶层项
    _, _, _, _, leaf, roots = build_graph(lines)
    if len(roots) > 1:
        add("orphan", None, f"顶层项有 {len(roots)} 个：{'、'.join(roots[:6])}",
            "顶层项是没被任何父项用到的物料，一般就是成品；有多个说明可能混进了别的产品，"
            "用 --demand 指定要生产哪个，不然每个都按 1 套算")

    return issues


def children_of(lines):
    out = {}
    for ln in lines:
        if ln["pcode"] and ln["ccode"]:
            out.setdefault(ln["pcode"], []).append(ln)
    return out


def kind_label(kind):
    return dict((k, s) for k, _, s in KINDS).get(kind, kind)


def kind_level(kind):
    return dict((k, lv) for k, lv, _ in KINDS).get(kind, "✘")


def issue_count(issues):
    return (sum(1 for i in issues if kind_level(i["kind"]) == "✘"),
            sum(1 for i in issues if kind_level(i["kind"]) == "⚠"))


def print_issues(issues, limit=8):
    for key, lv, lab in KINDS:
        items = [i for i in issues if i["kind"] == key]
        if not items:
            continue
        print(f"\n{lv} {lab}（{len(items)} 条）")
        for it in items[:limit]:
            print(f"  · {it['text']}")
            print(f"      → {it['fix']}")
        if len(items) > limit:
            print(f"  …另有 {len(items) - limit} 条，改完这几条重跑一遍")


# ---------- 需求汇总 ----------

def demand_table(rows, agg, stock):
    out = []
    for code, e in agg.items():
        rec = stock.get(code) or {}
        have = rec.get("stock") or 0.0
        safe = rec.get("safe")
        net = max(0.0, e["gross"] - have)
        price = rec.get("price") if rec.get("price") is not None else e.get("price")
        out.append({
            "code": code, "name": e["name"], "unit": e["unit"], "leaf": e["leaf"],
            "level": e["min_level"], "gross": e["gross"], "stock": have, "safe": safe,
            "net": net, "short": max(0.0, net),
            "buy": ceil_qty(net, e["unit"]) if net > 1e-9 else 0,
            "price": price,
            "cost": (e["gross"] * price) if price is not None else None,
            "buy_cost": (net * price) if price is not None else None,
            "low": bool(safe is not None and have < safe),
            "in_stock": bool(rec),
            "rows": e["rows"],
        })
    out.sort(key=lambda x: (not x["leaf"], -x["gross"], x["code"]))
    return out


# ---------- Excel ----------

def sheet_head(ws, head, widths, row=1):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[row].height = 28


def title(ws, text, span=8, size=14):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=size)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.row_dimensions[1].height = 26


def write_xlsx(out, ctx, rows, agg, dem):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()
    roots = "，".join(f"{k} × {num(v)}" for k, v in ctx["demands"].items())
    meta = (f"来源：{ctx['file'].name}（BOM 表「{ctx['bom_sheet']}」、库存表「{ctx['stock_sheet']}」）　"
            f"生产：{roots}")

    # --- 展开明细 ---
    ws = wb.active
    ws.title = "展开明细"
    title(ws, "BOM 展开明细（逐层展开到末级）", 12)
    ws["A2"] = meta
    ws["A2"].font = Font(size=10, color="555555")
    head = ["层级", "路径", "物料编码", "名称", "单位", "本层用量", "损耗率", "毛需求",
            "现有库存", "净需求", "缺口", "单价", "金额"]
    sheet_head(ws, head, [6, 40, 13, 20, 7, 10, 8, 11, 10, 10, 9, 9, 11], row=4)
    r = 5
    for e in rows:
        rec = ctx["stock"].get(e["code"]) or {}
        have = rec.get("stock") or 0.0
        net = max(0.0, e["gross"] - have)
        price = rec.get("price") if rec.get("price") is not None else e.get("price")
        vals = [e["level"], e["path"], e["code"], e["name"], e["unit"], e["qty"],
                f"{e['loss'] * 100:.1f}%" if e["loss"] else "0", round(e["gross"], 3),
                have, round(net, 3), round(net, 3), price,
                round(e["gross"] * price, 2) if price is not None else ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j in (6, 8, 9, 10, 11, 12, 13):
                c.alignment = Alignment(horizontal="right")
        if e["leaf"]:
            ws.cell(r, 4).font = Font(bold=True)
        if net > 1e-9:
            ws.cell(r, 11).fill = PatternFill("solid", fgColor=WARN_FILL)
        r += 1
    ws.freeze_panes = "C5"

    # --- 按物料汇总 ---
    ws = wb.create_sheet("按物料汇总")
    title(ws, "按物料汇总（毛需求 / 库存 / 净需求 / 建议采购）", 11)
    ws["A2"] = meta + "　净需求 = max(0, 毛需求 − 现有库存)"
    ws["A2"].font = Font(size=10, color="555555")
    head = ["物料编码", "名称", "单位", "末级", "出现层", "毛需求", "现有库存", "安全库存",
            "净需求", "缺口", "建议采购", "单价", "材料成本"]
    sheet_head(ws, head, [13, 22, 7, 6, 7, 11, 10, 9, 10, 9, 10, 9, 12], row=4)
    r = 5
    for e in dem:
        vals = [e["code"], e["name"], e["unit"], "是" if e["leaf"] else "", e["level"],
                round(e["gross"], 3), e["stock"], e["safe"], round(e["net"], 3),
                round(e["short"], 3), e["buy"], e["price"],
                round(e["cost"], 2) if e["cost"] is not None else ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j >= 5:
                c.alignment = Alignment(horizontal="right")
        if e["short"] > 1e-9:
            ws.cell(r, 9).fill = PatternFill("solid", fgColor=WARN_FILL)
        if e["low"]:
            ws.cell(r, 8).fill = PatternFill("solid", fgColor=BAD_FILL)
        r += 1
    ws.freeze_panes = "A5"

    # --- 缺料清单 ---
    ws = wb.create_sheet("缺料清单")
    title(ws, "缺料清单（净需求 > 0，按金额和缺口排）", 9)
    ws["A2"] = meta
    ws["A2"].font = Font(size=10, color="555555")
    head = ["序号", "物料编码", "名称", "单位", "毛需求", "现有库存", "缺口", "建议采购",
            "单价", "采购金额", "状态"]
    sheet_head(ws, head, [6, 13, 22, 7, 11, 10, 9, 10, 9, 11, 16], row=4)
    miss = [e for e in dem if e["short"] > 1e-9]
    miss.sort(key=lambda x: (-(x["buy_cost"] or 0), -x["short"], x["code"]))
    r = 5
    for i, e in enumerate(miss, 1):
        state = ["库存不足"]
        if not e["in_stock"]:
            state.append("库存表没有这个物料")
        if e["stock"] <= 0:
            state.append("零库存")
        if e["low"]:
            state.append("低于安全库存")
        vals = [i, e["code"], e["name"], e["unit"], round(e["gross"], 3), e["stock"],
                round(e["short"], 3), e["buy"], e["price"],
                round(e["buy_cost"], 2) if e["buy_cost"] is not None else "",
                "；".join(state)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j >= 5:
                c.alignment = Alignment(horizontal="right")
        r += 1
    if not miss:
        ws.cell(5, 1, "没有缺料，库存都够。")
    ws.freeze_panes = "A5"

    # --- 成本汇总 ---
    ws = wb.create_sheet("成本汇总")
    title(ws, "成本汇总（有单价列才算）", 8)
    priced = [e for e in dem if e["leaf"] and e["cost"] is not None]
    scope = "末级物料"
    if not priced:
        priced, scope = [e for e in dem if e["cost"] is not None], "全部物料（没有末级单价）"
    total = sum(e["cost"] for e in priced)
    buy_total = sum(e["buy_cost"] for e in priced)
    qty = sum(ctx["demands"].values()) or 1
    ws["A2"] = meta + f"　成本只算{scope}，中间件不重复计"
    ws["A2"].font = Font(size=10, color="555555")
    info = [["材料成本合计（按毛需求）", round(total, 2)],
            ["要采购的金额（按净需求）", round(buy_total, 2)],
            ["成品数量", num(qty)],
            ["单位成品材料成本", round(total / qty, 2) if qty else ""],
            ["有单价的物料", f"{len(priced)} / {len(dem)}"]]
    r = 4
    for k, v in info:
        ws.cell(r, 1, k).font = Font(bold=True)
        ws.cell(r, 2, v)
        ws.cell(r, 1).border = ws.cell(r, 2).border = border
        if isinstance(v, (int, float)):
            ws.cell(r, 2).number_format = "#,##0.00"
        r += 1
    r += 2
    ws.cell(r, 1, "按物料（金额从大到小）").font = Font(bold=True, size=12)
    r += 1
    head = ["物料编码", "名称", "单位", "毛需求", "单价", "材料成本", "占材料成本"]
    sheet_head(ws, head, [13, 24, 7, 11, 10, 13, 12], row=r)
    r += 1
    for e in sorted(priced, key=lambda x: -(x["cost"] or 0)):
        vals = [e["code"], e["name"], e["unit"], round(e["gross"], 3), e["price"],
                round(e["cost"], 2), f"{e['cost'] / total * 100:.1f}%" if total else ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j >= 4:
                c.alignment = Alignment(horizontal="right")
        r += 1
    if not priced:
        ws.cell(r, 1, "BOM 和库存表里都没有「单价」列，成本没法算。加一列单价再跑一次。")
    wb.save(str(out))


# ---------- 问题清单 ----------

def issues_md(ctx, issues, dem):
    a = [f"# BOM 问题清单", "",
         f"- 来源：{ctx['file'].name}（BOM 表「{ctx['bom_sheet']}」，库存表「{ctx['stock_sheet']}」）",
         f"- BOM 行数：{len(ctx['lines'])} 行　物料：{len(dem)} 个（末级 {sum(1 for e in dem if e['leaf'])} 个）",
         f"- 生产：" + "，".join(f"{k} × {num(v)}" for k, v in ctx["demands"].items()),
         f"- 问题：✘ {issue_count(issues)[0]} 条、⚠ {issue_count(issues)[1]} 条", ""]
    miss = [e for e in dem if e["short"] > 1e-9]
    if miss:
        a += ["## 缺料（按缺口排，前 10 项）", "",
              "| 物料编码 | 名称 | 单位 | 毛需求 | 现有 | 缺口 | 建议采购 |",
              "|---|---|---|---|---|---|---|"]
        for e in sorted(miss, key=lambda x: -x["short"])[:10]:
            a.append(f"| {e['code']} | {e['name']} | {e['unit']} | {num(e['gross'])} | "
                     f"{num(e['stock'])} | {num(e['short'])} | {e['buy']} |")
        a.append("")
    for key, lv, lab in KINDS:
        items = [i for i in issues if i["kind"] == key]
        if not items:
            continue
        a += [f"## {lab}（{len(items)} 条）", ""]
        for it in items[:30]:
            a.append(f"- {it['text']}")
            a.append(f"  - 怎么改：{it['fix']}")
        if len(items) > 30:
            a.append(f"- …另有 {len(items) - 30} 条")
        a.append("")
    if not issues:
        a += ["## 没发现问题", "", "- BOM 没有环，用量和单位都齐，库存表也对得上。", ""]
    a += ["## 口径", "",
          "- 毛需求：每层 = 父项需求 × 用量 × (1 + 损耗率)，逐层往下乘。",
          "- 净需求：max(0, 毛需求 − 现有库存)，同一个物料在多条路径上的需求先相加再减库存。",
          "- 展开按毛需求往下算，不拿库存顶上层组件；库存只用来算每个物料自己缺多少。",
          "- 建议采购：按单位向上取整（个、件、套这类），千克、米这类按 3 位小数。",
          "- 成本 = 毛需求 × 单价（库存表有单价就用库存的，没有用 BOM 里的）。",
          "", f"> {DISCLAIM}"]
    return "\n".join(a) + "\n"


# ---------- 命令 ----------

def context(a):
    ctx = load(a)
    children, names, units, prices, leaf, roots = build_graph(ctx["lines"])
    ctx.update({"children": children, "names": names, "units": units, "prices": prices,
                "leaf": leaf, "roots": roots})
    dem, bad = parse_demands(getattr(a, "demand", None), roots)
    if bad:
        raise hk.UserError("--demand 要写成「编码=数量」，例如 --demand FG-1000=10；认不出："
                           + "、".join(bad[:4]))
    if not dem:
        raise hk.UserError("没有找到顶层项（没有哪个物料是成品）：BOM 里可能成环了，先跑 check")
    for k in dem:
        if k not in children and k not in {ln["ccode"] for ln in ctx["lines"]}:
            raise hk.UserError(f"--demand 里的 {k} 在 BOM 里没有：要么编码写错了，"
                               f"要么这个物料还没进 BOM")
    ctx["demands"] = dem
    return ctx


def cmd_check(a):
    ctx = context(a)
    issues = audit(ctx)
    print(f"检查：{ctx['file'].name}　BOM 表「{ctx['bom_sheet']}」{len(ctx['lines'])} 行，"
          f"库存表「{ctx['stock_sheet']}」{len(ctx['stock'])} 个物料")
    print("认出 BOM 列：" + "、".join(BOM_CN[k] for k in BOM_FIELDS if k in ctx["bom_cols"]))
    if ctx["stock_cols"]:
        print("认出库存列：" + "、".join(STOCK_CN[k] for k in STOCK_FIELDS if k in ctx["stock_cols"]))
    else:
        print("没有库存表：净需求按库存 0 算（等于毛需求），缺口会偏大。")
    if "price" not in ctx["bom_cols"] and "price" not in ctx["stock_cols"]:
        print("提示：没有「单价」列，成本汇总算不了。")
    if not issues:
        print("\n没发现问题：没有环、用量和单位都齐、库存表对得上，可以直接 explode。")
    else:
        print_issues(issues)
    nbad, nwarn = issue_count(issues)
    print(f"\n汇总：BOM {len(ctx['lines'])} 行、物料 {len(ctx['names'])} 个；✘ {nbad} 条，⚠ {nwarn} 条")
    if nbad:
        print("先改 ✘ 的（环、用量、单位、库存编码）再展开，不然需求和缺料都是错的。")
    elif issues:
        print("只有提醒项，不影响展开；采购前顺手核一下用量异常那几条。")
    return 0


def cmd_explode(a):
    ctx = context(a)
    issues = audit(ctx)
    rows, agg, cycles = explode(ctx["lines"], ctx["demands"])
    dem = demand_table(rows, agg, ctx["stock"])
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(out_dir / "BOM展开表.xlsx")
    md = hk.new_path(out_dir / "问题清单.md")
    write_xlsx(xlsx, ctx, rows, agg, dem)
    md.write_text(issues_md(ctx, issues, dem), encoding="utf-8")

    qty = sum(ctx["demands"].values())
    print(f"读表：{ctx['file'].name}（BOM「{ctx['bom_sheet']}」{len(ctx['lines'])} 行、"
          f"库存「{ctx['stock_sheet']}」{len(ctx['stock'])} 个物料）")
    print("生产：" + "，".join(f"{k} × {num(v)}" for k, v in ctx["demands"].items())
          + f"　展开 {len(rows)} 行、{len(dem)} 个物料")
    leafs = [e for e in dem if e["leaf"]][:10]
    if leafs:
        print("\n末级物料（前 10 个）：")
        print_table(["编码", "名称", "单位", "毛需求", "库存", "净需求", "建议采购"],
                    [[e["code"], clip(e["name"], 16), e["unit"], num(e["gross"]), num(e["stock"]),
                      num(e["short"]), e["buy"]] for e in leafs])
    else:
        print("\n没有末级物料：BOM 可能全是中间件或者成环了，先跑 check。")
    miss = [e for e in dem if e["short"] > 1e-9]
    if miss:
        print(f"\n缺料 {len(miss)} 个，缺口最大的 5 个：")
        for e in sorted(miss, key=lambda x: -x["short"])[:5]:
            print(f"  · {e['code']} {clip(e['name'], 16)}：要 {num(e['gross'])}，库存 {num(e['stock'])}，"
                  f"缺 {num(e['short'])}{e['unit']}，建议采购 {e['buy']}")
    else:
        print("\n不缺料：净需求都是 0，库存够。")
    if cycles:
        print(f"\n✘ 展开时碰到循环引用 {len(cycles)} 处：" + "；".join(" → ".join(c) for c in cycles[:3]))
    priced = [e for e in dem if e["leaf"] and e["cost"] is not None]
    if not priced:
        priced = [e for e in dem if e["cost"] is not None]
    if priced:
        total = sum(e["cost"] for e in priced)
        print(f"\n材料成本（末级）：合计 {money(total)} 元，单位成品 "
              f"{money(total / qty if qty else 0)} 元（{len(priced)}/{len(dem)} 个物料有单价）")
    nbad, nwarn = issue_count(issues)
    if nbad or nwarn:
        print(f"数据问题：✘ {nbad} 条、⚠ {nwarn} 条（先跑 check 看怎么改，改完再展开一遍）")
    print("\n已生成：")
    print(f"  {xlsx}")
    print("    4 张表：展开明细（层级、路径、毛需求、净需求、缺口）、按物料汇总、缺料清单、成本汇总")
    print(f"  {md}（问题清单 + 缺料前 10 项 + 口径）")
    print("\n下一步：把「缺料清单」发给采购，数量按建议采购列下；用量异常那几条先跟工艺确认。")
    print("\n" + DISCLAIM)
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()

    bom = [
        # 父项编码, 父项名称, 子项编码, 子项名称, 用量, 损耗率, 单位, 层级, 单价, 备注
        ("FG-1000", "电动搬运车", "JB-01", "车架组件", 2, "5%", "套", 1, 180, ""),
        ("FG-1000", "电动搬运车", "JB-02", "电气组件", 1, "0%", "套", 1, 420, ""),
        ("FG-1000", "电动搬运车", "LJ-301", "内六角螺栓 M8×25", 8, "0%", "个", 1, 0.8, ""),
        ("FG-1000", "电动搬运车", "LJ-303", "包装箱", 5000, "0%", "个", 1, 6, "数量看着不对，留着试 check"),
        ("JB-01", "车架组件", "LJ-101", "立柱", 3, "5%", "个", 2, 26, ""),
        ("JB-01", "车架组件", "LJ-102", "底板", 1, "0%", "块", 2, 55, ""),
        ("JB-02", "电气组件", "LJ-201", "控制器", 1, "0%", "个", 5, 260, "层级写错了，按父子关系应在第 2 层"),
        ("JB-02", "电气组件", "LJ-202", "线束", 2, "0%", "", 2, 18, "单位空着"),
        ("CY-A", "转接件 A", "CY-B", "转接件 B", 1, "0%", "个", 1, 5, "A 用 B"),
        ("CY-B", "转接件 B", "CY-A", "转接件 A", 2, "0%", "个", 2, 5, "B 又用 A，成环"),
        ("JB-01", "车架组件", "LJ-401", "加强筋", 1, "0%", "根", 2, 9, "库存表里没有这个编码"),
    ]
    stock = [
        ("FG-1000", "电动搬运车", 3, 1, 0),
        ("JB-01", "车架组件", 12, 4, 180),
        ("JB-02", "电气组件", 20, 5, 420),
        ("LJ-101", "立柱", 4, 10, 26),
        ("LJ-102", "底板", 40, 10, 55),
        ("LJ-201", "控制器", 30, 5, 260),
        ("LJ-202", "线束", 60, 15, 18),
        ("LJ-301", "内六角螺栓 M8×25", 500, 200, 0.8),
        ("LJ-302", "内六角螺栓 M8×25", 80, 50, 0.85),
        ("LJ-303", "包装箱", 120, 30, 6),
        ("CY-A", "转接件 A", 10, 2, 5),
        ("CY-B", "转接件 B", 10, 2, 5),
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "BOM"
    ws["A1"] = "示例多层级 BOM（物料、数量都是编的，只用来试 check / explode）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["父项编码", "父项名称", "子项编码", "子项名称", "用量", "损耗率", "单位", "层级", "单价", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(bom, 3):
        for j, v in enumerate(row, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([12, 14, 12, 22, 7, 8, 6, 6, 8, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    ws = wb.create_sheet("库存")
    ws["A1"] = "示例库存表"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["物料编码", "名称", "现有库存", "安全库存", "单价"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(stock, 3):
        for j, v in enumerate(row, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([12, 24, 11, 11, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    xlsx = hk.new_path(out_dir / "BOM物料清单.xlsx")
    wb.save(str(xlsx))

    print(f"已存：{xlsx}（BOM 表 {len(bom)} 行、库存表 {len(stock)} 个物料）")
    print("三层结构（1 台 FG-1000）：")
    print("  FG-1000 → JB-01 车架组件 ×2（损耗 5%）→ LJ-101 立柱 ×3（损耗 5%）、LJ-102 底板 ×1")
    print("  FG-1000 → JB-02 电气组件 ×1 → LJ-201 控制器 ×1、LJ-202 线束 ×2")
    print("  末级毛需求可以手算：LJ-101 = 1 × 2 × 1.05 × 3 × 1.05 = 6.615")
    print("这份示例故意留了 6 处问题，用来试 check：")
    print("  · CY-A ↔ CY-B 互相引用（循环引用）")
    print("  · LJ-303 包装箱用量 5000，同层其他子项是 2、1、8（用量异常）")
    print("  · LJ-202 线束没有单位（单位缺失）")
    print("  · LJ-401 加强筋在 BOM 里，库存表里没有")
    print("  · LJ-301 / LJ-302 都叫「内六角螺栓 M8×25」（同名不同编码）")
    print("  · LJ-201 层级写 5，按父子关系应在第 2 层；LJ-101 库存 4 低于安全库存 10（库存缺口）")
    print("\n接着跑：check BOM物料清单.xlsx　→　explode BOM物料清单.xlsx --demand FG-1000=10")
    return 0


def cmd_doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        from openpyxl import Workbook
        Workbook()
        print(f"openpyxl {openpyxl.__version__}：能读 BOM 和库存表、能写展开表和缺料清单")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    except Exception as e:  # noqa: BLE001
        ok = False
        print(f"openpyxl 能 import 但写不了文件：{e}")
    try:
        import importlib
        m = importlib.import_module("hk_route")
        mod = Path(getattr(m, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(m, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    print("递归展开、环检测、取整都用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="bom.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = cmd_doctor

    c = s.add_parser("check", help="查 BOM 和库存：环、用量、损耗率、单位、库存缺编码、同名不同编码")
    c.add_argument("file", help="BOM 表（xlsx / csv），库存表可以是同一个文件里的另一张表")
    c.add_argument("--sheet", help="Excel 里指定 BOM 表是哪一张")
    c.add_argument("--stock", help="库存表单独放在另一个文件时用它")
    c.add_argument("--stock-sheet", help="库存表在另一个文件里时，指定哪一张")

    c = s.add_parser("explode", help="展开 BOM，出展开表 Excel、缺料清单、成本汇总和问题清单")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--stock")
    c.add_argument("--stock-sheet")
    c.add_argument("--demand", action="append",
                   help="要生产的成品和数量，写成 编码=数量，可以写多个；不给就按每个顶层项 1 套")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造一份三层 BOM 和库存表，故意留 6 处问题")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    return hk.run(p, {"check": cmd_check, "explode": cmd_explode, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
