"""拣货路径规划：读库位表（库位号、SKU、库存）和拣货明细（订单、SKU、库位、数量），按库位排序生成
拣货顺序（同巷道按纵向位置走，换巷道加巷道间距），算每个订单和合并批次的行走距离、拣货工作量，
比较合并相邻订单前后的距离和节省比例，提示同一 SKU 的多库位、指定库位库存不足、库位号格式不合规；
出拣货单 Excel（拣货单、订单汇总、合并对比、路径示意、异常清单）。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("拣货路径按「巷道-货架-层-位」的编号和简化距离模型算，不是实测走路距离：一个货位 1 米、"
            "换巷道 5 米都是假设值，实际行走受叉车通道、堆垛、逆向通行影响；库存以账面数为准，"
            "现场缺货以实盘为准。")

AISLE_GAP = 5.0     # 换巷道：巷道间距 5 米
SLOT_M = 1.0        # 每过一个货位 1 米

LOC_RE = re.compile(
    r"^\s*([A-Za-z]{1,3})\s*[-－—_]\s*(\d{1,2})\s*[-－—_]\s*(\d{1,2})\s*[-－—_]\s*(\d{1,2})\s*$"
)

LOC_ALIASES = {
    "loc": ("库位号", "库位编号", "库位", "货位号", "货位", "储位号", "储位", "货架位", "仓位"),
    "sku": ("sku", "物料编码", "商品编码", "产品编码", "物料编号", "商品编号", "货号", "物料", "商品", "产品"),
    "stock": ("库存", "库存数", "库存数量", "可用库存", "现有库存", "结存", "库存件数", "可拣数量"),
    "aisle": ("巷道", "通道", "区", "区域", "库区"),
    "rack": ("货架", "货架号", "排", "架"),
    "level": ("层", "层数", "层板", "层号"),
    "pos": ("位", "列", "格口", "位号"),
}
LOC_ORDER = ["loc", "sku", "stock", "aisle", "rack", "level", "pos"]

ORDER_ALIASES = {
    "order": ("订单", "订单号", "订单编号", "单号", "拣货单号", "波次", "批次", "出库单号"),
    "sku": ("sku", "物料编码", "商品编码", "产品编码", "物料编号", "货号", "物料", "商品", "产品"),
    "loc": ("拣货库位", "库位号", "库位", "货位号", "货位", "储位", "拣货位"),
    "qty": ("数量", "拣货数量", "需求数量", "出库数量", "件数", "应拣数量"),
    "note": ("备注", "说明"),
}
ORDER_ORDER = ["order", "sku", "loc", "qty", "note"]

ROLE_NAME = {"order": "订单", "sku": "SKU", "loc": "库位", "qty": "数量", "note": "备注"}


# ---------- 表头 ----------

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


def score_loc(cols):
    return (3 if "loc" in cols else 0) + (2 if "stock" in cols else 0) \
        + (1 if "sku" in cols else 0) + len(cols)


def score_order(cols):
    return (4 if "order" in cols else 0) + (3 if "loc" in cols else 0) \
        + (2 if "qty" in cols else 0) + (1 if "sku" in cols else 0) + len(cols)


def find_header(rows, kind):
    al = LOC_ALIASES if kind == "loc" else ORDER_ALIASES
    od = LOC_ORDER if kind == "loc" else ORDER_ORDER
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, al, od)
        sc = score_loc(cols) if kind == "loc" else score_order(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        import csv
        import io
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


# ---------- 数字和库位 ----------

def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    s = s.replace("件", "").replace("个", "").replace("箱", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def parse_loc(v):
    """巷道-货架-层-位 → 解析结果；不合规返回 (None, 原因)"""
    if v is None:
        return None, "库位是空的"
    t = str(v).strip().replace(" ", "").replace("　", "")
    m = LOC_RE.match(t)
    if not m:
        return None, f"「{t}」不是 巷道-货架-层-位 四段（例：A-01-02-03）"
    aisle = m.group(1).upper()
    rack, level, pos = int(m.group(2)), int(m.group(3)), int(m.group(4))
    if min(rack, level, pos) < 1:
        return None, f"「{t}」的货架/层/位是从 01 开始的，不能是 00"
    return {"raw": t, "aisle": aisle, "rack": rack, "level": level, "pos": pos,
            "id": f"{aisle}-{rack:02d}-{level:02d}-{pos:02d}"}, ""


def derive_bins(locations, override=None):
    """每个货架按多少个位算：默认取数据里出现过的最大位号（每架位数一样）"""
    if override:
        if override < 1:
            raise hk.UserError("--bins-per-rack 要大于 0")
        return int(override)
    return max([l["pos"] for l in locations], default=1)


def coord(loc, bins):
    """沿巷道的纵向位置（米）：同一货架的位依次排开，一个货位 1 米，换货架接着往后排"""
    return ((loc["rack"] - 1) * bins + loc["pos"]) * SLOT_M


def route(locs, bins, start_aisle="A"):
    """按巷道、纵向位置排序，算行走距离：同巷道 |坐标差|，换巷道 退回巷口 + 5 米 + 走进新巷道"""
    uniq = {}
    for l in locs:
        uniq[l["id"]] = l
    ordered = sorted(uniq.values(), key=lambda l: (l["aisle"], coord(l, bins), l["level"], l["pos"]))
    cur_aisle, cur = start_aisle, 0.0
    total, steps = 0.0, []
    for l in ordered:
        c = float(coord(l, bins))
        if l["aisle"] == cur_aisle:
            d = abs(c - cur)
            kind = "同巷道"
        else:
            d = cur + AISLE_GAP + c
            kind = "换巷道"
            cur_aisle = l["aisle"]
        total += d
        steps.append({"loc": l, "seg": d, "cum": total, "kind": kind})
        cur = c
    return ordered, steps, total


# ---------- 读表 ----------

def pick_sheets(sheets, sheet_name=None):
    loc_best, order_best = None, None
    for name, rows in sheets:
        if sheet_name and name != sheet_name:
            continue
        h1, c1 = find_header(rows, "order")
        if h1 is not None and "order" in c1 and "loc" in c1 and "qty" in c1:
            sc = score_order(c1)
            if order_best is None or sc > order_best[0]:
                order_best = (sc, name, rows, h1, c1)
        h2, c2 = find_header(rows, "loc")
        if h2 is not None and "loc" in c2:
            sc = score_loc(c2)
            if loc_best is None or sc > loc_best[0]:
                loc_best = (sc, name, rows, h2, c2)
    return loc_best, order_best


def read_master(rows, hrow, cols):
    out = {}
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        raw = g("loc")
        loc, why = parse_loc(raw)
        if loc is None:
            a, r, lv, p = g("aisle"), g("rack"), g("level"), g("pos")
            if all(x not in (None, "") for x in (a, r, lv, p)):
                loc, why = parse_loc(f"{a}-{int(to_num(r) or 0):02d}-{int(to_num(lv) or 0):02d}"
                                     f"-{int(to_num(p) or 0):02d}")
        if loc is None:
            continue
        out[loc["id"]] = {"loc": loc, "sku": str(g("sku") or "").strip(),
                          "stock": to_num(g("stock")), "row": i + 1}
    return out


def fill_missing_locs(lines, master):
    """拣货明细没写库位时，按库位表里这个 SKU 库存最多的位置补一个，并标出来"""
    by_sku = {}
    for lid, m in master.items():
        if m["sku"]:
            by_sku.setdefault(m["sku"], []).append((lid, m["loc"], m["stock"]))
    for ln in lines:
        if ln["loc"] is not None or not ln["sku"] or ln.get("loc_raw"):
            continue   # 写了但写错的库位不补，留给异常清单
        cands = by_sku.get(ln["sku"]) or []
        if not cands:
            continue
        cands.sort(key=lambda x: (-(x[2] or 0), x[0]))
        ln["loc"] = cands[0][1]
        ln["loc_raw"] = cands[0][0]
        ln["auto_loc"] = True
    return lines


def read_orders(rows, hrow, cols):
    lines = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        first = str(row[0] if row else "").strip()
        if first in ("合计", "小计", "总计") or first.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        order = str(g("order") or "").strip()
        if not order:
            continue
        raw_loc = g("loc")
        loc, why = parse_loc(raw_loc)
        qty = to_num(g("qty"))
        lines.append({"row": i + 1, "order": order, "sku": str(g("sku") or "").strip(),
                      "loc_raw": "" if raw_loc is None else str(raw_loc).strip(),
                      "loc": loc, "loc_why": why, "qty": qty,
                      "note": str(g("note") or "").strip()})
    return lines


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    loc_best, order_best = pick_sheets(sheets, getattr(a, "sheet", None))
    if order_best is None:
        raise hk.UserError("没认出拣货明细：表头至少要有 订单、库位、数量 三列，表头放在前几行，别合并单元格")
    _, sheet, rows, hrow, cols = order_best
    lines = read_orders(rows, hrow, cols)
    if not lines:
        raise hk.UserError("表头认出来了，但一行拣货明细也没读到：检查是不是从表头下面就开始空着")

    master, master_src = {}, ""
    if getattr(a, "locs", None):
        lf = hk.need_file(a.locs, ".xlsx", ".xlsm", ".csv", ".xls")
        lb, ob = pick_sheets(open_book(lf))
        if lb is None:
            raise hk.UserError("--locs 这个文件里没认出库位表：表头至少要有「库位号」")
        _, lname, lrows, lhrow, lcols = lb
        master = read_master(lrows, lhrow, lcols)
        master_src = f"{lf.name} · {lname}"
    else:
        lb, _ = pick_sheets(sheets, None)
        if lb is not None and lb[1] != sheet:
            _, lname, lrows, lhrow, lcols = lb
            master = read_master(lrows, lhrow, lcols)
            master_src = f"{f.name} · {lname}"
    if master:
        fill_missing_locs(lines, master)
    return f, sheet, cols, lines, master, master_src


# ---------- 计算 ----------

def stock_index(master):
    by_loc, by_sku = {}, {}
    for lid, m in master.items():
        if m["sku"]:
            by_loc[(lid, m["sku"])] = m["stock"]
            by_sku.setdefault(m["sku"], []).append((lid, m["stock"]))
    return by_loc, by_sku


def check_line(loc_id, sku, qty, by_loc, by_sku, master):
    """库存检查：返回 (级别, 问题, 怎么改) 或 (None, "", "")"""
    if not master:
        return None, "", ""
    key = (loc_id, sku)
    if key in by_loc:
        stock = by_loc[key]
        if stock is None:
            return "·", "库位表里这个库位的库存空着，没法核对", "补上库存数，或者按实盘拣"
        if qty is not None and qty > stock:
            others = [(lid, s) for lid, s in by_sku.get(sku, [])
                      if lid != loc_id and s is not None and s >= (qty or 0)]
            alt = "；".join(f"{lid}（库存 {s:g}）" for lid, s in others[:3])
            return ("⚠", f"指定库位 {loc_id} 库存 {stock:g}，不够 {qty:g}：需拆单或换库位",
                    (f"其它库位：{alt}（按这张单要的量看够不够）；不够就拆成两单，或者先补货"
                     if alt else f"{sku} 没有单个库位够 {qty:g}，需拆单（分几个库位拣）或先补货"))
        return None, "", ""
    if loc_id in master:
        have = master[loc_id]["sku"]
        return ("⚠", f"库位 {loc_id} 在库位表里放的是 {have or '（没写 SKU）'}，不是 {sku}",
                "核对库位号是不是写错了；按指定库位拣的话，先确认这个库位真的有这个 SKU")
    if sku in by_sku:
        return ("·", f"库位表里没有 {loc_id}，{sku} 在库位表里的位置是 "
                     + "、".join(lid for lid, _ in by_sku[sku][:3]),
                "库位号可能写错或库位表没更新；路径按库位号算，先核对再拣")
    return ("·", f"库位表里没有 {loc_id}，也没有 {sku} 的库存记录",
            "确认库位表是不是全；没有库存表也能排路径，只是查不了库存")


def group_orders(lines):
    groups, order = {}, []
    for ln in lines:
        if ln["order"] not in groups:
            groups[ln["order"]] = []
            order.append(ln["order"])
        groups[ln["order"]].append(ln)
    return [{"order": o, "lines": groups[o]} for o in order]


def make_batches(groups, merge_n):
    if merge_n in (1, None):
        return [[g] for g in groups]
    if merge_n == "all":
        return [groups] if groups else []
    return [groups[i:i + merge_n] for i in range(0, len(groups), merge_n)]


def batch_plan(batch, bins, start_aisle):
    locs = {}
    for g in batch:
        for ln in g["lines"]:
            if ln["loc"]:
                locs[ln["loc"]["id"]] = ln["loc"]
    ordered, steps, total = route(list(locs.values()), bins, start_aisle)
    return {"orders": [g["order"] for g in batch], "loc_steps": {s["loc"]["id"]: s for s in steps},
            "ordered": ordered, "total": total}


def plan_all(groups, merge_n, bins, start_aisle):
    batches = make_batches(groups, merge_n)
    out = []
    for b in batches:
        out.append(batch_plan(b, bins, start_aisle))
    return out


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def write_xlsx(out, groups, plans, compare, issues, bins, params, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")

    wb = Workbook()

    # 1. 拣货单
    ws = wb.active
    ws.title = "拣货单"
    ws["A1"] = "拣货单（按库位排序，按拣货顺序排）"
    ws["A1"].font = Font(bold=True, size=13)
    total_dist = sum(p["total"] for p in plans)
    loc_n = len({ln["loc"]["id"] for g in groups for ln in g["lines"] if ln["loc"]})
    lines_n = sum(len(g["lines"]) for g in groups)
    pieces = sum(ln["qty"] or 0 for g in groups for ln in g["lines"])
    lines_txt = [
        f"订单 {len(groups)} 个、明细 {lines_n} 行、货位 {loc_n} 个、件数 {pieces:,.0f}；"
        f"每架按 {bins} 个位算（一个货位 1 米，换巷道 {AISLE_GAP:g} 米）",
        f"本方案：{len(plans)} 批，合计行走 {total_dist:,.0f} 米"
        + ("（同一批次里一个货位只走一次）" if params["merge"] != 1 else ""),
        "入口：" + params["start_aisle"] + " 巷道口（纵向位置 0 米）；只算去程，不算拣完回打包台",
    ]
    if meta:
        lines_txt += list(meta)
    for i, t in enumerate(lines_txt, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines_txt) + 1
    head = ["批次", "订单", "行号", "库位", "SKU", "数量", "巷道", "纵向位置(米)",
            "本段距离(米)", "累计距离(米)", "状态/提示"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 4)
    for j, w in enumerate([6, 12, 6, 13, 12, 8, 7, 11, 11, 11, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    r = hrow + 1
    seq = 0
    for bi, p in enumerate(plans, 1):
        done = set()
        for o in p["orders"]:
            g = next(x for x in groups if x["order"] == o)
            ordered_lines = sorted(g["lines"], key=lambda ln: (
                0 if ln["loc"] and ln["loc"]["id"] in p["loc_steps"] else 1,
                p["loc_steps"][ln["loc"]["id"]]["cum"] if ln["loc"] and ln["loc"]["id"] in p["loc_steps"] else 0,
                ln["sku"]))
            for ln in ordered_lines:
                seq += 1
                st = p["loc_steps"].get(ln["loc"]["id"]) if ln["loc"] else None
                first = ln["loc"] and ln["loc"]["id"] not in done
                done.add(ln["loc"]["id"] if ln["loc"] else None)
                status = ""
                if not ln["loc"]:
                    status = "库位异常，没排入路径"
                else:
                    key = (o, ln["loc"]["id"], ln["sku"])
                    if key in params["short"]:
                        status = params["short"][key]
                vals = [bi, o, seq, ln["loc_raw"], ln["sku"], ln["qty"],
                        ln["loc"]["aisle"] if ln["loc"] else "",
                        coord(ln["loc"], bins) if ln["loc"] else None,
                        (st["seg"] if first and st else None),
                        (st["cum"] if st else None), status]
                for j, v in enumerate(vals, 1):
                    c = ws.cell(r, j, v)
                    if j in (6, 8, 9, 10):
                        c.number_format = "#,##0"
                    if j in (1, 2, 3, 7):
                        c.alignment = Alignment(horizontal="center")
                    if j == 11:
                        c.alignment = Alignment(wrap_text=True, vertical="top")
                if not ln["loc"]:
                    for j in range(1, len(head) + 1):
                        ws.cell(r, j).fill = grey
                elif status:
                    ws.cell(r, 11).fill = yellow
                r += 1

    # 2. 订单汇总
    sh = wb.create_sheet("订单汇总")
    head2 = ["订单", "行数", "SKU 数", "件数", "货位数", "行走距离(米)", "平均每件距离(米)", "状态"]
    for j, h in enumerate(head2, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate([12, 7, 7, 8, 8, 13, 15, 40], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    single = {p["orders"][0]: p for p in compare["single"]["plans"]}
    for i, g in enumerate(groups, 2):
        p = single.get(g["order"])
        n_loc = len({ln["loc"]["id"] for ln in g["lines"] if ln["loc"]})
        q = sum(ln["qty"] or 0 for ln in g["lines"])
        st = "有库位异常行" if any(not ln["loc"] for ln in g["lines"]) else ""
        if any((g["order"], ln["loc"]["id"] if ln["loc"] else "", ln["sku"]) in params["short"]
               for ln in g["lines"]):
            st = (st + "；" if st else "") + "有库存提示"
        vals = [g["order"], len(g["lines"]), len({ln["sku"] for ln in g["lines"]}), q, n_loc,
                p["total"] if p else None, (p["total"] / q) if p and q else None, st]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j == 6:
                c.number_format = "#,##0"
            elif j == 7:
                c.number_format = "0.00"
            else:
                c.number_format = "#,##0"
        if st:
            sh.cell(i, 8).fill = yellow

    # 3. 合并对比
    sh = wb.create_sheet("合并对比")
    head3 = ["方案", "订单数", "批次数", "合并前(米)", "合并后(米)", "节省(米)", "节省比例", "结论"]
    for j, h in enumerate(head3, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate([22, 8, 8, 12, 12, 10, 10, 42], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    base = compare["single"]["total"]
    for i, row in enumerate(compare["rows"], 2):
        for j, v in enumerate(row, 1):
            c = sh.cell(i, j, v)
            if j in (4, 5, 6):
                c.number_format = "#,##0"
            elif j == 7:
                c.number_format = "0.0%"
        if row[0] == compare["best"]:
            for j in (1, 8):
                sh.cell(i, j).fill = green
    if len(compare["rows"]) == 1:
        sh.cell(3, 1, "只有一种方案：订单太少，或者只有一个订单。")

    # 4. 路径示意
    sh = wb.create_sheet("路径示意")
    sh["A1"] = "路径示意（行是巷道-货架，列是位号；格子里是拣货顺序号，按订单分批）"
    sh["A1"].font = Font(bold=True, size=12)
    sh.cell(2, 1, f"每格 1 个货位 = 1 米；换巷道 {AISLE_GAP:g} 米。只标有拣货的货位，空格是没去。")
    row0 = 4
    for oi, g in enumerate(groups):
        sh.cell(row0 + oi, 1, f"{oi + 1} = {g['order']}")
    # 先画不合并的订单号，再画合并后的批次号
    def grid(title, row_at, plan_list, labels):
        sh.cell(row_at, 1, title).font = Font(bold=True)
        racks = sorted({(s["loc"]["aisle"], s["loc"]["rack"])
                        for p in plan_list for s in p["loc_steps"].values()})
        if not racks:
            sh.cell(row_at + 1, 1, "（没有可排的货位）")
            return row_at + 2
        top = row_at + 1
        sh.cell(top, 1, "巷道-货架")
        for j in range(2, 2 + bins):
            c = sh.cell(top, j, j - 1)
            c.font = Font(bold=True)
            c.alignment = Alignment(horizontal="center")
        for ri, (a, rk) in enumerate(racks):
            rr = top + 1 + ri
            sh.cell(rr, 1, f"{a}-{rk:02d}").font = Font(bold=True)
            for j in range(2, 2 + bins):
                cell = sh.cell(rr, j, "")
                cell.alignment = Alignment(horizontal="center")
                cell.fill = grey
        lookup = {}
        for pi, p in enumerate(plan_list, 1):
            for s in p["loc_steps"].values():
                lookup[(s["loc"]["aisle"], s["loc"]["rack"], s["loc"]["pos"])] = min(
                    lookup.get((s["loc"]["aisle"], s["loc"]["rack"], s["loc"]["pos"]), 99), pi)
        for (a, rk, pos), pi in lookup.items():
            ri = [i for i, x in enumerate(racks) if x == (a, rk)][0]
            cell = sh.cell(top + 1 + ri, 1 + pos, labels.get(pi, pi))
            cell.fill = green
            cell.alignment = Alignment(horizontal="center")
        return top + 1 + len(racks) + 1

    next_row = grid("不合并（数字是订单序号）", 4 + len(groups) + 1,
                    compare["single"]["plans"],
                    {i + 1: f"{i + 1}" for i in range(len(groups))})
    grid("当前方案（数字是批次序号）", next_row, plans, {i + 1: f"批{i + 1}" for i in range(len(plans))})

    # 5. 异常清单
    sh = wb.create_sheet("异常清单")
    head5 = ["级别", "行号", "订单", "SKU", "库位", "问题", "怎么改"]
    for j, h in enumerate(head5, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate([6, 6, 12, 12, 13, 52, 52], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    if issues:
        for i, (lv, rn, order, sku, loc, what, fix) in enumerate(issues, 2):
            for j, v in enumerate([lv, rn, order, sku, loc, what, fix], 1):
                c = sh.cell(i, j, v)
                c.alignment = Alignment(wrap_text=True, vertical="top")
            if lv == "⚠":
                for j in (1, 6):
                    sh.cell(i, j).fill = yellow
    else:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没有发现异常")

    wb.save(str(out))
    return len(wb.sheetnames)


# ---------- 校验 ----------

def validate(lines, master, by_loc, by_sku):
    issues, short, seen = [], {}, {}
    for ln in lines:
        if not ln["order"]:
            issues.append(("✘", ln["row"], "", ln["sku"], ln["loc_raw"], "缺订单号", "补上订单号"))
            continue
        if ln["qty"] is None:
            issues.append(("⚠", ln["row"], ln["order"], ln["sku"], ln["loc_raw"],
                           "数量没填或不是数字", "补上数量（只写数字）"))
        elif ln["qty"] <= 0:
            issues.append(("⚠", ln["row"], ln["order"], ln["sku"], ln["loc_raw"],
                           f"数量是 {ln['qty']:g}，不是正数", "核对数量"))
        if not ln["sku"]:
            issues.append(("⚠", ln["row"], ln["order"], "", ln["loc_raw"], "缺 SKU",
                           "补上 SKU：库存核对和换库位建议都要用"))
        if not ln["loc"]:
            issues.append(("✘", ln["row"], ln["order"], ln["sku"], ln["loc_raw"],
                           ln["loc_why"] + "，不参与排序", "改成 巷道-货架-层-位 四段，如 A-01-02-03；"
                           "或者按库位表里的编号核对"))
            continue
        if ln.get("auto_loc"):
            issues.append(("·", ln["row"], ln["order"], ln["sku"], ln["loc"]["id"],
                           f"没指定库位，按库位表里 {ln['sku']} 库存最多的 {ln['loc']['id']} 补",
                           "确认这个库位有货；要拣别的库位，就在拣货明细里把库位写上"))
        key = (ln["order"], ln["loc"]["id"], ln["sku"])
        seen[key] = seen.get(key, 0) + 1
        lv, what, fix = check_line(ln["loc"]["id"], ln["sku"], ln["qty"], by_loc, by_sku, master)
        if lv:
            issues.append((lv, ln["row"], ln["order"], ln["sku"], ln["loc"]["id"], what, fix))
            if what.startswith("指定库位"):
                short[(ln["order"], ln["loc"]["id"], ln["sku"])] = what
    for (o, lid, sku), n in seen.items():
        if n > 1:
            issues.append(("·", "", o, sku, lid,
                           f"同一订单有 {n} 行是同一个库位和 SKU", "合并成一行，或者确认是不是重复拣货"))
    order = {"✘": 0, "⚠": 1, "·": 2}
    issues.sort(key=lambda x: (order.get(x[0], 3), x[1]))
    return issues, short


def merge_lines(groups):
    """同一订单里，同一个库位 + SKU 的多行合并，避免重复算库存"""
    for g in groups:
        merged = {}
        for ln in g["lines"]:
            key = (ln["loc"]["id"] if ln["loc"] else "", ln["sku"])
            if key in merged:
                if ln["qty"] is not None:
                    merged[key]["qty"] = (merged[key]["qty"] or 0) + ln["qty"]
                merged[key]["rows"].append(ln["row"])
            else:
                merged[key] = dict(ln)
                merged[key]["rows"] = [ln["row"]]
        g["lines"] = list(merged.values())


# ---------- 命令 ----------

def cmd_route(a):
    f, sheet, cols, lines, master, master_src = load(a)
    bins = derive_bins([ln["loc"] for ln in lines if ln["loc"]]
                       + [m["loc"] for m in master.values()],
                       getattr(a, "bins_per_rack", None))
    start_aisle = (a.start_aisle or "A").strip().upper()
    merge_raw = getattr(a, "merge", None)
    if merge_raw is None:
        merge_n = 1
    elif str(merge_raw).lower() == "all":
        merge_n = "all"
    else:
        try:
            merge_n = int(merge_raw)
        except ValueError:
            raise hk.UserError("--merge 写 2、3 这样的整数，或者 all")
        if merge_n < 1:
            raise hk.UserError("--merge 至少是 1")
    groups = group_orders(lines)
    merge_lines(groups)
    by_loc, by_sku = stock_index(master)

    issues, short = validate([ln for g in groups for ln in g["lines"]], master, by_loc, by_sku)
    params = {"merge": merge_n, "start_aisle": start_aisle, "short": short}

    # 当前方案
    plans = plan_all(groups, merge_n, bins, start_aisle)
    # 对比方案：不合并 / 每 2 单 / 全部
    single = plan_all(groups, 1, bins, start_aisle)
    opts = [("逐个订单拣（不合并）", 1, single)]
    if len(groups) >= 2:
        opts.append(("每 2 单合并", 2, plan_all(groups, 2, bins, start_aisle)))
    if len(groups) >= 2:
        opts.append(("全部合并", "all", plan_all(groups, "all", bins, start_aisle)))
    if merge_n not in (1, 2, "all") and len(groups) >= merge_n:
        opts.append((f"每 {merge_n} 单合并", merge_n, plans))
    opts.sort(key=lambda x: -len(x[2]))   # 从批次数多到少：逐个 → 每 N 单 → 全部
    base_total = sum(p["total"] for p in single)

    rows, best_name, best_total = [], None, None
    totals = [(name, k, ps, sum(p["total"] for p in ps)) for name, k, ps in opts]
    best_total = min(t for _, _, _, t in totals) if totals else 0
    for name, k, ps, tot in totals:
        save = base_total - tot
        ratio = (save / base_total) if base_total else 0
        if len(totals) == 1 or name.startswith("逐个"):
            concl = "基准（一个订单一趟）" if len(totals) > 1 else "只有这一种方案"
        elif tot <= best_total + 1e-9:
            concl = f"最省：按这个方案排（省 {save:g} 米）"
        elif save > 0.5:
            concl = f"能省 {save:g} 米，但不是最省"
        else:
            concl = "反而更远：这批订单分布太散，别合"
        rows.append([name, len(groups), len(ps), base_total, tot, save, ratio, concl])
        if best_name is None or tot <= min(t for _, _, _, t in totals):
            best_name = name
    compare = {"single": {"plans": single, "total": base_total}, "rows": rows,
               "best": best_name}

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "拣货单.xlsx")
    meta = [f"数据来源：{f.name}（工作表「{sheet}」）"
            + (f"，库位表来自 {master_src}" if master_src else "，没有库位表（查不了库存）")
            + "；库位编号、货架、层、位都是简化模型，实际行走距离以现场为准。"]
    write_xlsx(xls, groups, plans, compare, issues, bins, params, meta)

    # ---- 控制台 ----
    total_dist = sum(p["total"] for p in plans)
    pieces = sum(ln["qty"] or 0 for g in groups for ln in g["lines"])
    loc_n = len({ln["loc"]["id"] for g in groups for ln in g["lines"] if ln["loc"]})
    print(f"读表：{f.name}（工作表「{sheet}」）　{len(groups)} 个订单、{len(lines)} 行明细")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ORDER_ORDER if r in cols))
    print(f"库位表：{master_src or '没有'}　货位 {loc_n} 个　每架 {bins} 个位　"
          f"入口：{start_aisle} 巷道口　换巷道 {AISLE_GAP:g} 米")
    print()
    print("一、拣货顺序（按巷道、纵向位置排；同巷道直着走，换巷道额外加距离）")
    show = plans[0] if plans else None
    if show:
        rows = []
        for i, loc in enumerate(show["ordered"][:12], 1):
            st = show["loc_steps"][loc["id"]]
            rows.append([i, loc["id"], f"{coord(loc, bins):g}", f"{st['seg']:g}",
                         f"{st['cum']:g}", st["kind"] if i > 1 else "出发"])
        print_table(["序", "库位", "纵向位置(米)", "本段(米)", "累计(米)", "段类型"], rows)
        if len(show["ordered"]) > 12:
            print(f"  （第一个批次还有 {len(show['ordered']) - 12} 个货位，见拣货单）")
        print(f"  第一个批次（{'、'.join(show['orders'])}）走 {show['total']:g} 米")
    else:
        print("  没有可排的货位。")

    print()
    print(f"二、按订单（{len(groups)} 单，不合并时合计 {base_total:g} 米，{pieces:g} 件）")
    rows = []
    for g in groups:
        p = next((x for x in single if x["orders"] == [g["order"]]), None)
        rows.append([g["order"], len(g["lines"]),
                     f"{sum(ln['qty'] or 0 for ln in g['lines']):g}",
                     len({ln["loc"]["id"] for ln in g["lines"] if ln["loc"]}),
                     f"{p['total']:g}" if p else "—",
                     "有异常" if any(not ln["loc"] for ln in g["lines"]) else ""])
    print_table(["订单", "行数", "件数", "货位", "距离(米)", "备注"], rows)

    print()
    print("三、合并相邻订单：合并前后行走距离")
    rows = [[r[0], r[2], f"{r[3]:g}", f"{r[4]:g}", f"{r[5]:+.0f}",
             f"{r[6] * 100:+.1f}%", r[7]] for r in compare["rows"]]
    print_table(["方案", "批次", "合并前(米)", "合并后(米)", "节省(米)", "节省比例", "结论"], rows)
    print(f"  建议：{best_name}（{best_total:g} 米）")

    bad = [x for x in issues if x[0] == "✘"]
    warn = [x for x in issues if x[0] == "⚠"]
    info = [x for x in issues if x[0] == "·"]
    print()
    print(f"数据检查：✘ {len(bad)} 条（库位号不合规，不参与排序）、⚠ {len(warn)} 条、· {len(info)} 条"
          + ("（跑 check <文件> 看每条怎么改）" if bad or warn else ""))
    print()
    print("已生成：")
    print(f"  {xls}")
    print("    5 张表：拣货单（批次、行号、库位、SKU、数量、本段/累计距离）、订单汇总、"
          "合并对比、路径示意、异常清单")
    print(f"\n距离模型：同一巷道按纵向位置差算，一个货位 {SLOT_M:g} 米；换巷道 = 退回巷口 + "
          f"{AISLE_GAP:g} 米 + 走进新巷道；层不计行走距离；只算去程。")
    return 0


def cmd_check(a):
    try:
        selftest(verbose=True)
    except AssertionError as e:
        print(f"\n✘ 自检没通过：{e}")
        print("脚本被改坏了：先恢复，再拿去排路径。")
        return 2
    if getattr(a, "file", None):
        print()
        f, sheet, cols, lines, master, master_src = load(a)
        bins = derive_bins([ln["loc"] for ln in lines if ln["loc"]]
                           + [m["loc"] for m in master.values()],
                           getattr(a, "bins_per_rack", None))
        groups = group_orders(lines)
        merge_lines(groups)
        by_loc, by_sku = stock_index(master)
        issues, _ = validate([ln for g in groups for ln in g["lines"]], master, by_loc, by_sku)
        print(f"数据检查：{f.name}（工作表「{sheet}」）　{len(groups)} 个订单、{len(lines)} 行明细"
              f"　每架 {bins} 个位")
        if not issues:
            print("  ✔ 没发现问题：可以跑 route 出拣货单。")
            return 0
        for i, (lv, rn, order, sku, loc, what, fix) in enumerate(issues, 1):
            print(f"  {i}. {lv} 第 {rn or '—'} 行（{order or '—'} / {sku or '—'} / {loc or '—'}）　{what}")
            print(f"     怎么改：{fix}")
        bad = [x for x in issues if x[0] == "✘"]
        print(f"\n合计 ✘ {len(bad)} 条、⚠ {len([x for x in issues if x[0] == '⚠'])} 条、"
              f"· {len([x for x in issues if x[0] == '·'])} 条")
        if bad:
            print("先把 ✘ 改掉（库位号不合规的不参与排序），再跑 route；不然路径是假的。")
        return 0
    return 0


# ---------- 自检 ----------

def selftest(verbose=True):
    n = 0

    def eq(got, want, what, tol=1e-9):
        nonlocal n
        n += 1
        ok = (abs(got - want) <= tol) if isinstance(want, float) and isinstance(got, (int, float)) \
            else got == want
        if not ok:
            raise AssertionError(f"{what}：算出 {got}，应该 {want}")
        if verbose:
            print(f"  ✔ {n:02d} {what} = {got if not isinstance(got, bool) else ('是' if got else '否')}")

    print("自检：用一组手算的库位验算解析、排序、行走距离、合并和库存提示\n")

    # 1) 库位解析
    loc, _ = parse_loc("A-01-02-03")
    eq((loc["aisle"], loc["rack"], loc["level"], loc["pos"]), ("A", 1, 2, 3), "解析 A-01-02-03")
    eq(loc["id"], "A-01-02-03", "规范写法")
    loc2, _ = parse_loc("a-1-2-3")
    eq(loc2["id"] if loc2 else None, "A-01-02-03", "一位数字也认，补成两位")
    eq(parse_loc("A-01-02")[0], None, "三段 A-01-02 判不合规")
    eq(parse_loc("A-01-02-X")[0], None, "末段不是数字判不合规")

    # 2) 示例：入口（A 巷道口）出发拣 A-01-01-01、A-01-02-01、A-02-01-01
    locs = [parse_loc(x)[0] for x in ("A-01-01-01", "A-01-02-01", "A-02-01-01")]
    bins = derive_bins(locs)                       # 数据里最大位号是 01 → 每架 1 个位
    eq(bins, 1, "每架位数按数据里的最大位号推")
    ordered, steps, total = route(locs, bins, "A")
    eq([s["id"] for s in ordered],
       ["A-01-01-01", "A-01-02-01", "A-02-01-01"], "按库位排序（层不影响顺序）")
    eq(total, 2.0, "示例路径距离：1 + 0 + 1 米")
    eq(coord(locs[2], bins), 2, "A-02-01-01 的纵向位置")

    # 3) 换巷道：A-01-01-05 → B-01-01-02（每架 12 个位）
    la = parse_loc("A-01-01-05")[0]
    lb = parse_loc("B-01-01-02")[0]
    _, _, t2 = route([la, lb], 12, "A")
    eq(t2, 17.0, "换巷道：走到 A 5 米 + 退回 5 米 + 5 米 + 走进 B 2 米")
    eq(coord(lb, 12), 2, "B-01-01-02 的纵向位置")
    eq(coord(parse_loc("A-02-01-01")[0], 12), 13, "每架 12 位时 A-02-01-01 在第 13 米")

    # 4) 合并相邻订单：两单各两个货位
    g1 = {"order": "P1", "lines": [
        {"order": "P1", "sku": "S1", "loc": parse_loc("A-01-01-01")[0], "qty": 1.0},
        {"order": "P1", "sku": "S2", "loc": parse_loc("A-02-02-11")[0], "qty": 1.0}]}
    g2 = {"order": "P2", "lines": [
        {"order": "P2", "sku": "S3", "loc": parse_loc("A-01-02-05")[0], "qty": 1.0},
        {"order": "P2", "sku": "S4", "loc": parse_loc("A-02-01-03")[0], "qty": 1.0}]}
    _, _, d1 = route([x["loc"] for x in g1["lines"]], 12, "A")
    _, _, d2 = route([x["loc"] for x in g2["lines"]], 12, "A")
    _, _, dm = route([x["loc"] for x in g1["lines"]] + [x["loc"] for x in g2["lines"]], 12, "A")
    eq(d1, 23.0, "P1 单独拣：1 + 22 米")
    eq(d2, 15.0, "P2 单独拣：5 + 10 米")
    eq(dm, 23.0, "两单合并：1 + 4 + 10 + 8 米")
    eq(d1 + d2 - dm, 15.0, "合并节省 38 − 23 米")
    eq(round((d1 + d2 - dm) / (d1 + d2), 4), 0.3947, "节省比例 15 ÷ 38")

    # 5) 库存提示：同一 SKU 两个库位，指定库位不够
    master = {"A-02-01-03": {"loc": parse_loc("A-02-01-03")[0], "sku": "SKU-1001", "stock": 8.0},
              "A-01-01-01": {"loc": parse_loc("A-01-01-01")[0], "sku": "SKU-1001", "stock": 20.0}}
    by_loc, by_sku = stock_index(master)
    lv, what, fix = check_line("A-02-01-03", "SKU-1001", 12, by_loc, by_sku, master)
    eq(lv, "⚠", "指定库位库存不足要提示")
    eq("需拆单或换库位" in what, True, "提示词里有「需拆单或换库位」")
    eq("A-01-01-01" in fix, True, "换库位建议列出另一个库位")
    lv2, _, _ = check_line("A-01-01-01", "SKU-1001", 12, by_loc, by_sku, master)
    eq(lv2, None, "库存够的时候不提示")

    # 6) 没写库位时按库存最多的位置补
    lines = [{"order": "P1", "sku": "SKU-1001", "loc": None, "loc_raw": "", "qty": 1.0}]
    fill_missing_locs(lines, master)
    eq(lines[0]["loc"]["id"], "A-01-01-01", "没写库位时补库存最多的位置")
    eq(lines[0].get("auto_loc"), True, "自动补的库位有标记")
    bad_line = [{"order": "P1", "sku": "SKU-1001", "loc": None, "loc_raw": "A-01-02", "qty": 1.0}]
    fill_missing_locs(bad_line, master)
    eq(bad_line[0]["loc"], None, "写了但写错的库位不自动补")

    # 7) 库位号不合规不参与排序：只有 1 个合规货位时，距离只算这一个
    bad_loc, why = parse_loc("A-01-02")
    eq(bad_loc, None, "不合规库位返回空")
    eq(bool(why), True, "不合规库位给出原因")
    _, _, t3 = route([parse_loc("A-01-01-03")[0]], 12, "A")
    eq(t3, 3.0, "只剩合规货位时按 3 米算")

    if verbose:
        print(f"\n自检通过：{n} 项，全部和手算一致。")
    return n


# ---------- 示例 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "拣货明细.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "拣货明细.xlsx"
    out = hk.new_path(out)

    master = [
        ("A-01-01-01", "SKU-1001", 20),
        ("A-01-02-05", "SKU-1002", 50),
        ("A-01-02-08", "SKU-1006", 15),
        ("A-02-01-03", "SKU-1001", 8),
        ("A-02-02-11", "SKU-1003", 30),
        ("B-01-01-02", "SKU-1004", 40),
        ("B-01-02-06", "SKU-1007", 12),
        ("B-02-01-08", "SKU-1002", 25),
        ("B-02-02-12", "SKU-1005", 60),
    ]
    orders = [
        ("PO-1001", "SKU-1001", "A-01-01-01", 5),
        ("PO-1001", "SKU-1003", "A-02-02-11", 6),
        ("PO-1002", "SKU-1002", "A-01-02-05", 10),
        ("PO-1002", "SKU-1001", "A-02-01-03", 8),
        ("PO-1003", "SKU-1004", "B-01-01-02", 3),
        ("PO-1003", "SKU-1005", "B-02-02-12", 4),
        ("PO-1004", "SKU-1007", "B-01-02-06", 6),
        ("PO-1004", "SKU-1002", "B-02-01-08", 5),
        # 故意留的问题
        ("PO-1005", "SKU-1001", "A-02-01-03", 12),   # 指定库位库存 8，不够 12
        ("PO-1005", "SKU-1006", "A-01-02", 3),       # 库位号少一段，不合规
        ("PO-1005", "SKU-1004", "B-02-03-04", 2),    # 库位表里没有这个库位
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "拣货明细"
    ws["A1"] = "示例拣货明细（订单、SKU、数量都是编的，只用来试 check / route）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["订单", "SKU", "库位", "数量", "备注"], 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(orders, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 4:
                c.number_format = "#,##0"
    for j, w in enumerate([12, 12, 14, 8, 24], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("库位表")
    for j, h in enumerate(["库位号", "SKU", "库存"], 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(master, 2):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if j == 3:
                c.number_format = "#,##0"
    for j, w in enumerate([14, 12, 10], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))

    print(f"已存：{out}（两张表：拣货明细 {len(orders)} 行、库位表 {len(master)} 个库位）")
    print("库位号是 巷道-货架-层-位：巷道 A、B，货架 01、02（两侧货架沿巷道依次编号），层 01–03，位 01–12。")
    print("故意留的问题：")
    print("  1. PO-1005 指定 A-02-01-03 拣 12 件，但那个库位只有 8 件 → 提示需拆单或换库位"
          "（A-01-01-01 还有 20 件）")
    print("  2. PO-1005 有一行库位写成 A-01-02（少一段）→ 列异常，不参与排序")
    print("  3. PO-1005 的 B-02-03-04 不在库位表里 → 能排路径，但库存查不了")
    print("\n接着跑：check 拣货明细.xlsx　和　route 拣货明细.xlsx")
    print("试合并：route 拣货明细.xlsx --merge 2　（每 2 个相邻订单合成一批）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读库位表和拣货明细、能写拣货单 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("路径示意是表格画的，不需要额外装包；本技能不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="pr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("route", help="出拣货单 Excel：拣货顺序、行走距离、合并对比、路径示意")
    c.add_argument("file")
    c.add_argument("--locs", help="库位表在另一个文件里时指定它（库位号、SKU、库存）")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--merge", nargs="?", const="all",
                   help="合并相邻订单：写 2 表示每 2 单一批，写 all 表示全部合并（默认不合并）")
    c.add_argument("--bins-per-rack", type=int, help="每个货架按多少个位算（默认取数据里的最大位号）")
    c.add_argument("--start-aisle", default="A", help="从哪个巷道口出发（默认 A）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="自检：内置手算例子断言路径距离；带文件时再查这个文件")
    c.add_argument("file", nargs="?")
    c.add_argument("--locs")
    c.add_argument("--sheet")
    c.add_argument("--bins-per-rack", type=int)
    c.add_argument("--start-aisle", default="A")
    c = s.add_parser("sample", help="造一份 11 行拣货明细 + 9 个库位的示例表（故意留 3 处问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"route": cmd_route, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
