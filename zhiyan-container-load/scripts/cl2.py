"""装箱与托盘方案：读货物表（品名、长、宽、高 cm、单重 kg、数量、可否叠放、朝向），
按 20GP / 40GP / 40HQ / 托盘 / 自定义容器算体积和重量装载率，分层贪心堆码，
出装载方案 Excel、装载示意 HTML（SVG 俯视和侧视）和箱型建议。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import math
import re
import sys
import itertools
import unicodedata
from pathlib import Path

import hk_route as hk

CONTAINERS = {
    "20GP": {"key": "20GP", "label": "20GP 小柜", "L": 589.0, "W": 235.0, "H": 239.0,
             "max_kg": 28000.0, "spec": 33.0},
    "40GP": {"key": "40GP", "label": "40GP 平柜", "L": 1203.0, "W": 235.0, "H": 239.0,
             "max_kg": 26000.0, "spec": 67.0},
    "40HQ": {"key": "40HQ", "label": "40HQ 高柜", "L": 1203.0, "W": 235.0, "H": 269.0,
             "max_kg": 26000.0, "spec": 76.0},
}
ORDER = ("20GP", "40GP", "40HQ")
PALLET = {"key": "PALLET", "label": "标准托盘 120×100×15cm", "L": 120.0, "W": 100.0, "H": 165.0,
          "max_kg": 1000.0, "spec": 1.8}
PALLET_BOARD = 15.0        # 托盘本身的高度
PALLET_CARGO_H = 150.0     # 托盘上码货的净高
PALLET_KG = 1000.0         # 单托限重
EPS = 1e-6

DISCLAIM = ("装箱方案按货物表里的尺寸和重量算，是排柜参考：实际装柜受包装变形、加固、叉车操作和"
            "海关查验影响，最终以现场装柜和船公司限重为准。")


ALIASES = {
    "name": ("品名", "名称", "货物名称", "产品", "货名", "品名规格", "商品名称", "物料名称", "货品"),
    "l": ("长", "长度", "外长", "长cm", "箱长", "长度cm", "外形长"),
    "w": ("宽", "宽度", "外宽", "宽cm", "箱宽", "宽度cm", "外形宽"),
    "h": ("高", "高度", "外高", "高cm", "箱高", "高度cm", "外形高"),
    "kg": ("单重", "单件重量", "重量", "单件毛重", "毛重", "单重kg", "kg", "单件重", "单箱重量"),
    "qty": ("数量", "件数", "箱数", "台数", "数量件", "件", "数量箱"),
    "stack": ("可否叠放", "可叠放", "能否叠放", "可叠", "堆码", "可否堆叠", "叠放", "堆叠", "可堆叠"),
    "orient": ("朝向", "可倒置", "是否可倒置", "摆放", "方向", "朝向限制", "倒置", "翻转"),
}

ROLE_ORDER = ["name", "l", "w", "h", "kg", "qty", "stack", "orient"]

ROLE_NAME = {
    "name": "品名", "l": "长", "w": "宽", "h": "高", "kg": "单重",
    "qty": "数量", "stack": "可否叠放", "orient": "朝向",
}

YES = ("是", "可", "可以", "能", "允许", "y", "yes", "1", "true", "可叠", "可叠放", "可堆", "可堆叠")
NO = ("否", "不", "不可", "不能", "不允许", "n", "no", "0", "false", "不可叠", "不可堆", "不可堆叠")
UPRIGHT = ("不可倒置", "不可倒", "不能倒置", "不能倒", "禁止倒置", "正放", "只能正放", "不可翻转", "竖放")
FREE = ("任意", "可倒置", "可倒", "都可以", "随便", "不限", "自由", "可翻转")


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in ROLE_ORDER:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in ALIASES[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(ROLE_ORDER):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            hit = [a for a in ALIASES[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def score_cols(cols):
    return (len(cols) + (5 if "name" in cols else 0) + (6 if "l" in cols else 0)
            + (6 if "w" in cols else 0) + (6 if "h" in cols else 0) + (4 if "kg" in cols else 0)
            + (4 if "qty" in cols else 0))


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        sc = score_cols(cols)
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


# ---------- 数字 ----------

def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    s = s.replace("cm", "").replace("CM", "").replace("厘米", "").replace("公分", "")
    s = s.replace("kg", "").replace("KG", "").replace("千克", "").replace("公斤", "")
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)", s)
    return float(m.group(1)) if m else None


def fmt(x, nd=1):
    return "—" if x is None else f"{x:,.{nd}f}"


def r3(x):
    return 0.0 if x is None else round(x, 3)


# ---------- 解析 ----------

def parse_flag(v, kind):
    t = norm(v)
    if not t:
        return None
    if kind == "stack":
        if any(t == y or y in t for y in YES):
            return True
        if any(t == n or n in t for n in NO):
            return False
        return "?"
    if any(u in t for u in UPRIGHT):
        return True
    if any(f in t for f in FREE):
        return False
    return "?"


def parse_cargo(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        texts = [str(v if v is not None else "").strip() for v in row]
        if not any(texts):
            continue
        if texts[0] in ("合计", "小计", "总计") or texts[0].startswith("合计"):
            continue
        rec = {"row": i + 1}
        rec["name"] = str(g("name") or "").strip()
        rec["l"] = to_num(g("l"))
        rec["w"] = to_num(g("w"))
        rec["h"] = to_num(g("h"))
        rec["kg"] = to_num(g("kg"))
        rec["qty"] = to_num(g("qty"))
        rec["stack_raw"] = str(g("stack") or "").strip()
        rec["orient_raw"] = str(g("orient") or "").strip()
        st = parse_flag(rec["stack_raw"], "stack")
        rec["stack"] = True if st is None else st
        od = parse_flag(rec["orient_raw"], "orient")
        rec["upright"] = False if od is None else od
        out.append(rec)
    return out


# ---------- 容器 ----------

def parse_container(spec):
    if not spec:
        return dict(CONTAINERS["20GP"])
    key = str(spec).strip().upper()
    if key in CONTAINERS:
        return dict(CONTAINERS[key])
    raw = str(spec).strip()
    parts = raw.split(",")
    dims = re.split(r"[xX×*]", parts[0])
    if len(dims) < 3:
        raise hk.UserError(f"--container 看不懂：{spec}；写 20GP / 40GP / 40HQ，或 600x235x239,28000")
    try:
        L, W, H = (float(x) for x in dims[:3])
    except ValueError:
        raise hk.UserError(f"--container 里的尺寸不是数字：{parts[0]}")
    max_kg = 26000.0
    if len(parts) > 1 and parts[1].strip():
        v = to_num(parts[1])
        if not v or v <= 0:
            raise hk.UserError(f"--container 里的限重不是正数：{parts[1]}")
        max_kg = v
    if min(L, W, H) <= 0:
        raise hk.UserError("--container 的长宽高都要大于 0")
    return {"key": "CUSTOM", "label": "自定义容器", "L": L, "W": W, "H": H,
            "max_kg": max_kg, "spec": r3(L * W * H / 1e6)}


def pallet_container(height=None, max_kg=None):
    c = dict(PALLET)
    h = float(height) if height else PALLET_CARGO_H
    if h <= 0:
        raise hk.UserError("--max-height 的码垛净高要大于 0")
    c["H"] = PALLET_BOARD + h
    c["spec"] = r3(c["L"] * c["W"] * h / 1e6)
    if max_kg:
        c["max_kg"] = float(max_kg)
    c["cargo_h"] = h
    return c


# ---------- 摆放方向 ----------

def orient(t):
    """返回 (高度, 底面长, 底面宽)。任意朝向的取最矮的一边朝上，不可倒置的高度固定。"""
    l, w, h = t["l"], t["w"], t["h"]
    if t["upright"]:
        return h, max(l, w), min(l, w)
    dims = sorted([l, w, h], reverse=True)
    return dims[2], dims[0], dims[1]


def fits_any(t, c):
    dims = [t["l"], t["w"], t["h"]]
    if t["upright"]:
        cands = [(dims[0], dims[1], dims[2]), (dims[1], dims[0], dims[2])]
    else:
        cands = list(itertools.permutations(dims))
    for a, b, h in cands:
        if (a <= c["L"] + EPS and b <= c["W"] + EPS and h <= c["H"] + EPS) or \
           (b <= c["L"] + EPS and a <= c["W"] + EPS and h <= c["H"] + EPS):
            return True
    return False


def layer_capacity(t, c):
    fz, fx, fy = orient(t)
    a = int(c["L"] // fx) * int(c["W"] // fy)
    b = int(c["L"] // fy) * int(c["W"] // fx)
    return max(a, b)


# ---------- 分层堆码 ----------

def _prune(rects):
    out = []
    for i, r in enumerate(rects):
        drop = False
        for j, q in enumerate(rects):
            if i == j:
                continue
            if (q[2] >= r[2] - EPS and q[3] >= r[3] - EPS and q[0] <= r[0] + EPS
                    and q[1] <= r[1] + EPS and (q[2] * q[3] > r[2] * r[3] + EPS or j < i)):
                drop = True
                break
        if not drop:
            out.append(r)
    return out


def pack_layer(items, L, W):
    """排一层：自由矩形贪心，先大件，长宽可转 90°。这一层被否掉时数量不变。"""
    rem = {t["idx"]: t["rem"] for t in items}
    free = [(0.0, 0.0, L, W)]
    placements = []
    order = sorted([t for t in items if rem[t["idx"]] > 0],
                   key=lambda t: (-t["vol"], -orient(t)[1] * orient(t)[2], t["name"]))
    for t in order:
        fz, fx, fy = orient(t)
        while rem[t["idx"]] > 0:
            best = None
            for fi, (X, Y, FW, FH) in enumerate(free):
                for a, b in ((fx, fy), (fy, fx)):
                    if a <= FW + EPS and b <= FH + EPS:
                        key = (round(FW * FH - a * b, 3), round(FH - b, 3), Y, X)
                        if best is None or key < best[0]:
                            best = (key, fi, a, b)
            if best is None:
                break
            _, fi, a, b = best
            X, Y, FW, FH = free.pop(fi)
            placements.append({"name": t["name"], "x": X, "y": Y, "dx": a, "dy": b, "z": fz,
                               "vol": t["vol"], "kg": t["kg_unit"], "item": t["idx"],
                               "upright": t["upright"]})
            rem[t["idx"]] -= 1
            if FW - a > EPS:
                free.append((X + a, Y, FW - a, b))
            if FH - b > EPS:
                free.append((X, Y + b, FW, FH - b))
            if len(free) > 1:
                free = _prune(free)
    if not placements:
        return None
    groups = {}
    for p in placements:
        k = (p["name"], p["dx"], p["dy"], p["z"])
        groups[k] = groups.get(k, 0) + 1
    units = [{"name": k[0], "dx": k[1], "dy": k[2], "z": k[3], "count": v}
             for k, v in sorted(groups.items(), key=lambda kv: (-kv[0][1] * kv[0][2], kv[0][0]))]
    return {
        "units": units,
        "placements": placements,
        "h": max(p["z"] for p in placements),
        "vol": sum(p["vol"] for p in placements),
        "kg": sum(p["kg"] for p in placements),
        "area": sum(p["dx"] * p["dy"] for p in placements),
        "count": len(placements),
        "rem_after": rem,
    }


def pack_one(cargo, c, base_h=0.0):
    L, W, H = c["L"], c["W"], c["H"]
    state = []
    for i, t in enumerate(cargo):
        d = dict(t)
        d["idx"] = i
        d["vol"] = (t["l"] * t["w"] * t["h"]) / 1e6
        d["kg_unit"] = t["kg"] or 0.0
        d["rem"] = int(t["qty"]) if t["qty"] else 0
        state.append(d)
    layers, used_h, reason = [], base_h, ""
    # 先码可叠放的，再把不可叠放的放到最上层（上面不再压货）；
    # 码可叠放的货时先给不可叠放的预留一层高度，免得到最后没地方放
    phases = [[t for t in state if t["stack"] is not False],
              [t for t in state if t["stack"] is False]]
    reserve = max([orient(t)[0] for t in phases[1] if t["rem"] > 0], default=0.0)
    for phase_no, phase in enumerate(phases):
        if not phase:
            continue
        while used_h < H - 0.5:
            layer = pack_layer(phase, L, W)
            if layer is None:
                break
            need = layer["h"] + (reserve if phase_no == 0 else 0)
            if used_h + need > H + EPS:
                reason = "层高超出容器" if phase_no else "给不可叠放的货预留一层"
                break
            for t in state:
                if t["idx"] in layer["rem_after"]:
                    t["rem"] = layer["rem_after"][t["idx"]]
            used_h += layer["h"]
            layer["cum_h"] = used_h
            layer["phase"] = phase_no
            layers.append(layer)
        if phase_no == 0 and any(t["rem"] > 0 for t in phases[1]) and not reason:
            reason = "给不可叠放的货预留一层"
    placed = {}
    for t in state:
        placed[t["name"]] = placed.get(t["name"], 0) + (int(t["qty"]) - t["rem"])
    remaining = {t["name"]: t["rem"] for t in state if t["rem"] > 0}
    rem_items = [t for t in state if t["rem"] > 0]
    return {
        "container": c,
        "layers": layers,
        "placed": placed,
        "remaining": remaining,
        "rem_items": rem_items,
        "rem_vol": sum(t["rem"] * t["vol"] for t in rem_items),
        "rem_kg": sum(t["rem"] * t["kg_unit"] for t in rem_items),
        "rem_qty": sum(t["rem"] for t in rem_items),
        "packed_vol": sum(l["vol"] for l in layers),
        "packed_kg": sum(l["kg"] for l in layers),
        "packed_qty": sum(l["count"] for l in layers),
        "height": used_h,
        "reason": reason,
    }


def palletize(cargo, c):
    rem = []
    for t in cargo:
        d = dict(t)
        d["qty"] = int(t["qty"]) if t["qty"] else 0
        rem.append(d)
    pallets = []
    while any(t["qty"] > 0 for t in rem) and len(pallets) < 100:
        plan = pack_one(rem, c, base_h=PALLET_BOARD)
        if plan["packed_qty"] == 0:
            break
        pallets.append(plan)
        for t in rem:
            t["qty"] = plan["remaining"].get(t["name"], 0)
            if t["qty"] < 0:
                t["qty"] = 0
        # 同名货物只保留没装的部分，下次只码剩下的
        rem = [dict(t, qty=plan["remaining"].get(t["name"], 0)) for t in rem
               if plan["remaining"].get(t["name"], 0) > 0]
    left = [t for t in rem if t["qty"] > 0]
    return pallets, left


# ---------- 统计 ----------

def totals(cargo):
    vol = sum((t["l"] or 0) * (t["w"] or 0) * (t["h"] or 0) / 1e6 * (t["qty"] or 0) for t in cargo)
    kg = sum((t["kg"] or 0) * (t["qty"] or 0) for t in cargo)
    qty = sum(int(t["qty"]) if t["qty"] else 0 for t in cargo)
    return vol, kg, qty


def rates(vol, kg, c):
    cvol = c["L"] * c["W"] * c["H"] / 1e6
    vr = vol / cvol if cvol else None
    wr = kg / c["max_kg"] if c["max_kg"] else None
    both = [x for x in (vr, wr) if x is not None]
    return cvol, vr, wr, (min(both) if both else None)


# ---------- 命令行输出 ----------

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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+%?", str(v)))))
                       for i, v in enumerate(r)))


def pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


# ---------- 箱型建议 ----------

def suggest(cargo, vol, kg):
    rows = []
    for key in ORDER:
        c = dict(CONTAINERS[key])
        plan = pack_one(cargo, c)
        cvol, vr, wr, both = rates(vol, kg, c)
        fit = (not plan["rem_qty"]) and kg <= c["max_kg"] and vol <= cvol
        rows.append({"key": key, "c": c, "plan": plan, "vr": vr, "wr": wr, "both": both,
                     "fit": fit, "cvol": cvol})
    return rows


def pick(rows):
    ok = [r for r in rows if r["fit"]]
    if ok:
        ok.sort(key=lambda r: r["cvol"])
        return ok[0], "装得下，选最小的柜"
    best = max(rows, key=lambda r: (r["plan"]["packed_qty"], -(r["both"] or 0)))
    return best, "都装不下整票"


# ---------- Excel ----------

def write_xlsx(out, src, cargo, c, plan, vol, kg, qty, sug, pallets=None, pallet_left=None,
               rates_override=None):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    title_font = Font(bold=True, size=13)

    def head_row(ws, r, head, widths):
        for j, h in enumerate(head, 1):
            cell = ws.cell(r, j, h)
            cell.font = Font(bold=True)
            cell.fill = head_fill
            cell.alignment = Alignment(horizontal="center", wrap_text=True)
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w

    cvol, vr, wr, both = rates(vol, kg, c)
    if rates_override:
        vr, wr, both = rates_override
    wb = Workbook()

    # ---- 汇总 ----
    ws = wb.active
    ws.title = "汇总"
    ws["A1"] = f"装载方案（{c['label']}）　来源：{src}"
    ws["A1"].font = title_font
    ws["A2"] = (f"货物 {len(cargo)} 种、{qty} 件，总体积 {fmt(vol, 2)} m³、总重 {fmt(kg, 0)} kg；"
                f"容器内尺寸 {fmt(c['L'], 0)}×{fmt(c['W'], 0)}×{fmt(c['H'], 0)} cm，"
                f"几何容积 {fmt(cvol, 2)} m³、限重 {fmt(c['max_kg'], 0)} kg。")
    ws["A2"].font = Font(size=9, color="666666")
    head_row(ws, 4, ["项目", "数值", "说明"], [22, 22, 64])
    if pallets is not None:
        rows = [
            ("托盘规格", "120×100×15 cm", f"码垛净高 {fmt(c.get('cargo_h', PALLET_CARGO_H), 0)} cm，单托限重 {fmt(c['max_kg'], 0)} kg"),
            ("用托盘数", f"{len(pallets)} 个", "按每托逐层码放到净高上限"),
            ("每托平均件数", fmt(plan["packed_qty"] / len(pallets), 1) if pallets else "—", "总件数 ÷ 托盘数"),
            ("单托平均体积", fmt(plan["packed_vol"] / len(pallets), 2) if pallets else "—", "m³"),
            ("装完件数", plan["packed_qty"], "已经码上托盘的件数"),
            ("剩余件数", len(pallet_left) and sum(t["qty"] for t in pallet_left) or 0,
             "托盘放不下的件数，要拆包或换大托盘"),
            ("体积装载率", pct(vr), "货物总体积 ÷ （托盘数 × 单托码垛容积）"),
            ("重量装载率", pct(wr), "货物总重 ÷ （托盘数 × 单托限重）"),
        ]
    else:
        rows = [
            ("货物种类", len(cargo), "货物表里有几行"),
            ("总件数", qty, "数量列求和"),
            ("总体积", f"{fmt(vol, 2)} m³", "长×宽×高÷1,000,000×数量"),
            ("总重量", f"{fmt(kg, 0)} kg", "单重×数量"),
            ("容器", c["label"], f"内尺寸 {fmt(c['L'], 0)}×{fmt(c['W'], 0)}×{fmt(c['H'], 0)} cm"),
            ("容积", f"{fmt(cvol, 2)} m³", f"按内尺寸算（标称 {fmt(c['spec'], 0)} m³）"),
            ("限重", f"{fmt(c['max_kg'], 0)} kg", "按箱型或自定义参数"),
            ("体积装载率", pct(vr), "总体积 ÷ 容器容积"),
            ("重量装载率", pct(wr), "总重量 ÷ 限重"),
            ("综合装载率", pct(both), "取体积和重量里小的那个（实际能装的瓶颈）"),
            ("码放层数", len(plan["layers"]), "分层堆码，层高取该层最高件"),
            ("码放高度", f"{fmt(plan['height'], 0)} cm", f"容器净高 {fmt(c['H'], 0)} cm"),
            ("码放件数", plan["packed_qty"], "已经排进柜的件数"),
            ("码放体积", f"{fmt(plan['packed_vol'], 2)} m³", "已排进柜的货物体积"),
            ("空间利用率", pct(plan["packed_vol"] / cvol if cvol else None), "码放体积 ÷ 容器容积"),
            ("剩余件数", plan["rem_qty"], "这一柜装不下的件数"),
            ("剩余体积", f"{fmt(plan['rem_vol'], 2)} m³", "剩余货物体积"),
            ("可行判断", "装得下" if (not plan["rem_qty"] and kg <= c["max_kg"] and vol <= cvol)
             else "装不下", "件数、体积、重量三项都满足才算装得下"),
        ]
    for i, (k, v, d) in enumerate(rows, 5):
        ws.cell(i, 1, k).font = Font(bold=True)
        ws.cell(i, 2, v)
        ws.cell(i, 3, d).font = Font(size=9, color="666666")
    tail = (f"算法：每层按底面积从大到小贪心排（长宽可旋转 90°），层高取该层最高件，逐层叠到超高为止；"
            f"填「否」的不可叠放货物只放在最上层，上面不再压货。任意朝向的货物取最矮的一边朝上，不可倒置的高度不变。")
    ws.cell(len(rows) + 6, 1, tail).font = Font(size=9, color="666666")
    ws.merge_cells(start_row=len(rows) + 6, start_column=1, end_row=len(rows) + 6, end_column=3)

    # ---- 每层清单 ----
    ws2 = wb.create_sheet("每层清单")
    ws2["A1"] = "每层货物清单（一层一行，同一层里同品名同摆法的合并计数）"
    ws2["A1"].font = title_font
    head2 = ["层号", "货物", "数量", "占位长(cm)", "占位宽(cm)", "高(cm)", "层高(cm)",
             "累计高度(cm)", "本层体积(m³)", "本层重量(kg)", "面积利用率"]
    if pallets is not None:
        head2 = ["托盘号"] + head2
    head_row(ws2, 3, head2, [8, 8, 20, 7, 10, 10, 7, 8, 10, 10, 10, 10][:len(head2)])
    r = 4
    floor = c["L"] * c["W"]
    if pallets is not None:
        for pi, pl in enumerate(pallets, 1):
            for li, layer in enumerate(pl["layers"], 1):
                for u in layer["units"]:
                    vals = [pi, li, u["name"], u["count"], u["dx"], u["dy"], u["z"], layer["h"],
                            layer["cum_h"], layer["vol"], layer["kg"],
                            layer["area"] / floor if floor else None]
                    for j, v in enumerate(vals, 1):
                        cell = ws2.cell(r, j, v)
                        if j in (5, 6, 7, 8, 9):
                            cell.number_format = "0.0"
                        elif j in (10, 11):
                            cell.number_format = "#,##0.00"
                        elif j == 12:
                            cell.number_format = "0%"
                    r += 1
        if pallet_left:
            ws2.cell(r + 1, 2, "剩余没装上托盘的：").font = Font(bold=True, color="C00000")
            rr = r + 2
            for t in pallet_left:
                ws2.cell(rr, 3, t["name"])
                ws2.cell(rr, 4, t["qty"])
                rr += 1
    else:
        for li, layer in enumerate(plan["layers"], 1):
            for u in layer["units"]:
                vals = [li, u["name"], u["count"], u["dx"], u["dy"], u["z"], layer["h"],
                        layer["cum_h"], layer["vol"], layer["kg"],
                        layer["area"] / floor if floor else None]
                for j, v in enumerate(vals, 1):
                    cell = ws2.cell(r, j, v)
                    if j in (4, 5, 6, 7, 8):
                        cell.number_format = "0.0"
                    elif j in (9, 10):
                        cell.number_format = "#,##0.00"
                    elif j == 11:
                        cell.number_format = "0%"
                r += 1
        if plan["rem_qty"]:
            ws2.cell(r + 1, 1, "剩余没装下的：").font = Font(bold=True, color="C00000")
            rr = r + 2
            for t in plan["rem_items"]:
                ws2.cell(rr, 1, "")
                ws2.cell(rr, 2, t["name"])
                ws2.cell(rr, 3, t["rem"])
                rr += 1
    ws2.freeze_panes = "C4"

    # ---- 箱型建议 ----
    ws3 = wb.create_sheet("箱型建议")
    ws3["A1"] = "箱型建议（同一票货按各箱型分别排一遍）"
    ws3["A1"].font = title_font
    best, why = pick(sug)
    if pallets is not None:
        head3 = ["箱型", "内尺寸(cm)", "容积(m³)", "每柜可放托盘", "需要柜数", "装得下", "建议"]
        head_row(ws3, 3, head3, [10, 16, 10, 13, 10, 8, 22])
        for i, s in enumerate(sug, 4):
            c2 = s["c"]
            if s is best:
                rec = "推荐" if s["fit"] else "最接近（仍装不下）"
            else:
                rec = "备选" if s["fit"] else "装不下"
            vals = [c2["key"], f"{fmt(c2['L'], 0)}×{fmt(c2['W'], 0)}×{fmt(c2['H'], 0)}",
                    fmt(s["cvol"], 1), s.get("pallets_per"), s.get("need") or "—",
                    "是" if s["fit"] else "否", rec]
            for j, v in enumerate(vals, 1):
                cell = ws3.cell(i, j, v)
                if j == 3:
                    cell.number_format = "0.0"
                elif j in (4, 5):
                    cell.number_format = "#,##0"
            ws3.cell(i, 6).fill = green if s["fit"] else red
            if s is best:
                ws3.cell(i, 7).fill = yellow
        ws3.cell(len(sug) + 5, 1,
                 f"结论：{len(pallets)} 个托盘；{why}，推荐 {best['c']['key']}。").font = Font(bold=True)
    else:
        head3 = ["箱型", "内尺寸(cm)", "容积(m³)", "限重(kg)", "体积装载率", "重量装载率", "综合装载率",
                 "可放层数", "码放件数", "剩余件数", "装得下", "建议"]
        head_row(ws3, 3, head3, [10, 16, 10, 10, 11, 11, 11, 9, 9, 9, 8, 22])
        for i, s in enumerate(sug, 4):
            c2 = s["c"]
            if s is best:
                rec = "推荐" if s["fit"] else "最接近（仍装不下整票）"
            else:
                rec = "备选" if s["fit"] else "装不下整票"
            vals = [c2["key"], f"{fmt(c2['L'], 0)}×{fmt(c2['W'], 0)}×{fmt(c2['H'], 0)}",
                    fmt(s["cvol"], 1), fmt(c2["max_kg"], 0), s["vr"], s["wr"], s["both"],
                    len(s["plan"]["layers"]), s["plan"]["packed_qty"], s["plan"]["rem_qty"],
                    "是" if s["fit"] else "否", rec]
            for j, v in enumerate(vals, 1):
                cell = ws3.cell(i, j, v)
                if j in (5, 6, 7):
                    cell.number_format = "0.0%"
                elif j == 3:
                    cell.number_format = "0.0"
                elif j == 4:
                    cell.number_format = "#,##0"
            if s["fit"]:
                ws3.cell(i, 11).fill = green
            else:
                ws3.cell(i, 11).fill = red
            if s is best:
                ws3.cell(i, 12).fill = yellow
    if pallets is None:
        ws3.cell(len(sug) + 5, 1, f"结论：{why}；推荐 {best['c']['key']}。").font = Font(bold=True)
    ws3.freeze_panes = "B4"

    wb.save(out)


# ---------- HTML 示意图 ----------

PALETTE = ["#4e79a7", "#f28e2b", "#59a14f", "#e15759", "#76b7b2", "#edc948",
           "#b07aa1", "#ff9da7", "#9c755f", "#bab0ac"]


def esc(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;"))


def top_svg(layer, c, color_of, W=860):
    L, Wd = c["L"], c["W"]
    s = 5  # 每 cm 画多少像素之外，用 viewBox 自适应
    parts = [f'<svg viewBox="0 0 {L:.0f} {Wd:.0f}" width="{W}" height="{W * Wd / L:.0f}" '
             f'preserveAspectRatio="xMidYMid meet" role="img">',
             f'<rect x="0" y="0" width="{L:.1f}" height="{Wd:.1f}" fill="#fbfbfb" stroke="#333" stroke-width="1.2"/>']
    for p in layer["placements"]:
        col = color_of.get(p["name"], "#999")
        parts.append(f'<rect x="{p["x"]:.1f}" y="{p["y"]:.1f}" width="{p["dx"]:.1f}" height="{p["dy"]:.1f}" '
                     f'fill="{col}" fill-opacity="0.72" stroke="#333" stroke-width="0.5"/>')
        fs = min(p["dx"] * 0.78 / max(len(p["name"]), 1), p["dy"] * 0.32, L * 0.022)
        if fs >= 3.5:
            parts.append(f'<text x="{p["x"] + p["dx"] / 2:.1f}" y="{p["y"] + p["dy"] / 2:.1f}" '
                         f'font-size="{fs:.1f}" text-anchor="middle" '
                         f'dominant-baseline="middle" fill="#111">{esc(p["name"])}</text>')
    parts.append("</svg>")
    return "".join(parts)


def side_svg(plan, c, W=860):
    L, H = c["L"], c["H"]
    parts = [f'<svg viewBox="0 0 {L:.0f} {H:.0f}" width="{W}" height="{W * H / L:.0f}" '
             f'preserveAspectRatio="xMidYMid meet" role="img">',
             f'<rect x="0" y="0" width="{L:.1f}" height="{H:.1f}" fill="#fbfbfb" stroke="#333" stroke-width="1.2"/>']
    base = 0.0
    if c["key"] == "PALLET":
        parts.append(f'<rect x="0" y="{H - PALLET_BOARD:.1f}" width="{L:.1f}" height="{PALLET_BOARD:.1f}" '
                     f'fill="#c9b18a" stroke="#333" stroke-width="0.6"/>')
        base = PALLET_BOARD
    for i, layer in enumerate(plan["layers"], 1):
        y = H - layer["cum_h"]
        parts.append(f'<rect x="0" y="{y:.1f}" width="{L:.1f}" height="{layer["h"]:.1f}" '
                     f'fill="{PALETTE[(i - 1) % len(PALETTE)]}" fill-opacity="0.55" stroke="#333" stroke-width="0.5"/>')
        label = f'第 {i} 层　{layer["h"]:.0f} cm'
        parts.append(f'<text x="{L * 0.02:.1f}" y="{y + layer["h"] / 2:.1f}" font-size="{min(H * 0.035, 14):.1f}" '
                     f'dominant-baseline="middle" fill="#111">{esc(label)}</text>')
    parts.append(f'<text x="{L * 0.98:.1f}" y="{H * 0.05:.1f}" font-size="{min(H * 0.03, 12):.1f}" '
                 f'text-anchor="end" fill="#666">总高 {plan["height"]:.0f} / {H:.0f} cm</text>')
    parts.append("</svg>")
    return "".join(parts)


def write_html(out, src, cargo, c, plan, vol, kg, qty, sug, best, pallets=None, rates_override=None):
    cvol, vr, wr, both = rates(vol, kg, c)
    if rates_override:
        vr, wr, both = rates_override
    color_of = {t["name"]: PALETTE[i % len(PALETTE)] for i, t in enumerate(cargo)}
    css = """
body{font-family:-apple-system,"PingFang SC","Microsoft YaHei",sans-serif;margin:0;padding:24px;color:#222;background:#fff}
h1{font-size:20px;margin:0 0 6px}
h2{font-size:15px;margin:26px 0 8px;border-left:4px solid #4e79a7;padding-left:8px}
.meta{color:#666;font-size:12px;margin:0 0 4px}
table{border-collapse:collapse;font-size:12px;margin:8px 0}
th,td{border:1px solid #ccc;padding:4px 10px;text-align:left}
th{background:#eef2f7}
figure{margin:0 0 18px}
figcaption{font-size:12px;color:#555;margin-bottom:4px}
.legend{display:flex;flex-wrap:wrap;gap:14px;font-size:12px;margin:8px 0}
.legend i{display:inline-block;width:12px;height:12px;margin-right:5px;vertical-align:-2px;border:1px solid #333}
.note{font-size:11px;color:#777;margin-top:18px;line-height:1.6}
"""
    h = [f"<!DOCTYPE html><html lang=\"zh-CN\"><head><meta charset=\"utf-8\">"
         f"<title>装载示意 - {esc(src)}</title><style>{css}</style></head><body>",
         "<h1>装载示意图</h1>",
         f"<p class=\"meta\">来源：{esc(src)}　容器：{esc(c['label'])}　"
         f"内尺寸 {fmt(c['L'], 0)}×{fmt(c['W'], 0)}×{fmt(c['H'], 0)} cm　"
         f"容积 {fmt(cvol, 2)} m³　限重 {fmt(c['max_kg'], 0)} kg</p>",
         f"<p class=\"meta\">货物 {len(cargo)} 种、{qty} 件，总体积 {fmt(vol, 2)} m³、总重 {fmt(kg, 0)} kg；"
         f"体积装载率 {pct(vr)}，重量装载率 {pct(wr)}，综合 {pct(both)}</p>"]
    h.append("<div class=\"legend\">")
    for t in cargo:
        h.append(f"<span><i style=\"background:{color_of[t['name']]}\"></i>{esc(t['name'])}</span>")
    h.append("</div>")

    if pallets is not None:
        h.append(f"<h2>托盘码垛（共 {len(pallets)} 托，下面画第 1 托）</h2>")
        if pallets:
            pl = pallets[0]
            h.append(f"<p class=\"meta\">第 1 托：{len(pl['layers'])} 层，码放 {pl['packed_qty']} 件，"
                     f"高度 {fmt(pl['height'], 0)} cm；托盘本身 15 cm 已在侧视图中画出。</p>")
            h.append("<div>")
            for i, layer in enumerate(pl["layers"], 1):
                h.append(f"<figure><figcaption>第 {i} 层俯视（层高 {fmt(layer['h'], 0)} cm，"
                         f"累计 {fmt(layer['cum_h'], 0)} cm）</figcaption>{top_svg(layer, c, color_of)}</figure>")
            h.append(f"<figure><figcaption>侧视（托盘 15 cm + 货物 {fmt(plan['height'] - PALLET_BOARD, 0)} cm）"
                     f"</figcaption>{side_svg(plan, c)}</figure>")
            h.append("</div>")
        h.append("<h2>箱型建议</h2>")
        h.append("<table><tr><th>箱型</th><th>体积装载率</th><th>重量装载率</th>"
                 "<th>每柜可放托盘</th><th>建议</th></tr>")
        for s in sug:
            h.append(f"<tr><td>{esc(s['key'])}</td><td>{pct(s['vr'])}</td><td>{pct(s['wr'])}</td>"
                     f"<td>{s.get('pallets_per', '—')}</td>"
                     f"<td>{'推荐' if s is best else ''}</td></tr>")
        h.append("</table>")
    else:
        h.append("<h2>俯视图（按层，从上往下看）</h2>")
        if not plan["layers"]:
            h.append("<p>这一柜一件也排不进去，检查单件尺寸和容器尺寸。</p>")
        for i, layer in enumerate(plan["layers"], 1):
            h.append(f"<figure><figcaption>第 {i} 层（层高 {fmt(layer['h'], 0)} cm，累计 {fmt(layer['cum_h'], 0)} cm，"
                     f"{layer['count']} 件，本层面积利用率 {pct(layer['area'] / (c['L'] * c['W']))}）</figcaption>"
                     f"{top_svg(layer, c, color_of)}</figure>")
        h.append("<h2>侧视图（沿柜长方向看）</h2>")
        h.append(f"<figure><figcaption>逐层堆码，总高 {fmt(plan['height'], 0)} cm / 容器净高 {fmt(c['H'], 0)} cm"
                 f"</figcaption>{side_svg(plan, c)}</figure>")
        if plan["rem_qty"]:
            names = "、".join(f"{t['name']} {t['rem']} 件" for t in plan["rem_items"])
            h.append(f"<p class=\"meta\">没排进去的：{esc(names)}，剩余体积 {fmt(plan['rem_vol'], 2)} m³。</p>")
        h.append("<h2>箱型建议</h2>")
        h.append("<table><tr><th>箱型</th><th>容积(m³)</th><th>体积装载率</th><th>重量装载率</th>"
                 "<th>可放层数</th><th>码放件数</th><th>剩余件数</th><th>建议</th></tr>")
        for s in sug:
            h.append(f"<tr><td>{esc(s['key'])}</td><td>{fmt(s['cvol'], 1)}</td><td>{pct(s['vr'])}</td>"
                     f"<td>{pct(s['wr'])}</td><td>{len(s['plan']['layers'])}</td>"
                     f"<td>{s['plan']['packed_qty']}</td><td>{s['plan']['rem_qty']}</td>"
                     f"<td>{'推荐' if s is best else ('备选' if s['fit'] else '装不下整票')}</td></tr>")
        h.append("</table>")
    h.append("<p class=\"note\">示意图按货物表尺寸按比例绘制，只表示排布关系，不表示包装外观；"
             "实际装柜要留加固和开门空间。页面在本机生成，没有任何外部链接。</p>")
    h.append("</body></html>")
    Path(out).write_text("\n".join(h), encoding="utf-8")


# ---------- 子命令 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    books = open_book(f, getattr(a, "sheet", None))
    best = None
    for name, rows in books:
        hrow, cols = find_header(rows)
        if hrow is None:
            continue
        sc = score_cols(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    if best is None:
        raise hk.UserError("这个文件里没找到表头：第一行写品名、长、宽、高、单重、数量、可否叠放、朝向")
    _, sheet, rows, hrow, cols = best
    if "l" not in cols or "w" not in cols or "h" not in cols:
        raise hk.UserError("没认出尺寸列：表头要有「长」「宽」「高」（单位 cm）")
    cargo = parse_cargo(rows, hrow, cols)
    if not cargo:
        raise hk.UserError("表头下面没有货物行")
    return f, sheet, cols, cargo


def check_rows(cargo, cols, c):
    prob = []

    def add(lv, where, what, fix):
        prob.append((lv, where, what, fix))

    for role in ("name", "l", "w", "h", "kg", "qty"):
        if role not in cols:
            lv = "✘" if role in ("l", "w", "h", "qty") else "⚠"
            add(lv, "表头", f"没认出「{ROLE_NAME[role]}」这一列", f"表头加一列「{ROLE_NAME[role]}」")

    seen = {}
    for t in cargo:
        tag = t["name"] or f"第 {t['row']} 行"
        for key, label in (("l", "长"), ("w", "宽"), ("h", "高")):
            v = t[key]
            if v is None:
                add("✘", tag, f"{label}没填", "填厘米数，比如 120")
            elif v <= 0:
                add("✘", tag, f"{label}是 {fmt(v)}，不是正数", "改成大于 0 的厘米数")
        if t["kg"] is None:
            add("✘", tag, "单重没填", "填单件毛重（kg）")
        elif t["kg"] <= 0:
            add("✘", tag, f"单重是 {fmt(t['kg'])}，不是正数", "改成大于 0 的 kg 数")
        if t["qty"] is None:
            add("✘", tag, "数量没填", "填件数")
        elif t["qty"] <= 0:
            add("✘", tag, f"数量是 {fmt(t['qty'], 0)}，不是正数", "改成大于 0 的整数")
        if not t["name"]:
            add("⚠", tag, "品名空着", "填品名，装载清单和示意图都靠它区分货物")
        elif t["name"] in seen:
            add("⚠", tag, f"品名重复：第 {seen[t['name']]} 行也叫「{t['name']}」",
                "同名不同规格的加型号或箱号区分，不然统计会合并")
        else:
            seen[t["name"]] = t["row"]
        if t["stack_raw"] and t["stack"] == "?":
            add("⚠", tag, f"可否叠放写的是「{t['stack_raw']}」", "写「是」或「否」")
        if t["orient_raw"] and t["upright"] == "?":
            add("⚠", tag, f"朝向写的是「{t['orient_raw']}」", "写「任意」或「不可倒置」")
        good = all(t[k] is not None and t[k] > 0 for k in ("l", "w", "h", "kg", "qty"))
        if good:
            if not fits_any(t, c):
                fz, fx, fy = orient(t)
                add("✘", tag,
                    f"单件 {fmt(t['l'], 0)}×{fmt(t['w'], 0)}×{fmt(t['h'], 0)} cm 超出 "
                    f"{c['label']}（{fmt(c['L'], 0)}×{fmt(c['W'], 0)}×{fmt(c['H'], 0)}）",
                    "换大柜、拆件或斜放；超过柜长的长料只能走开顶柜或散货")
            if t["stack"] is False:
                cap = layer_capacity(t, c)
                if cap and t["qty"] > cap:
                    add("⚠", tag,
                        f"标了不可叠放，但 {fmt(t['qty'], 0)} 件超过单层能放的 {cap} 件，实际必须往上叠",
                        "确认能否叠放；不能叠就分柜，或者把「可否叠放」改成「是」并做加固")
    vol, kg, qty = totals(cargo)
    cvol = c["L"] * c["W"] * c["H"] / 1e6
    if vol > cvol + EPS:
        add("⚠", "整体", f"总体积 {fmt(vol, 2)} m³ 超过 {c['label']} 的 {fmt(cvol, 2)} m³",
            "换大柜或分两柜；体积装不下时再怎么排也装不完")
    if kg > c["max_kg"] + EPS:
        add("⚠", "整体", f"总重 {fmt(kg, 0)} kg 超过限重 {fmt(c['max_kg'], 0)} kg",
            "分柜，或按船公司偏重箱限重重新算")
    return prob


def cmd_load(a):
    f, sheet, cols, cargo = load(a)
    if getattr(a, "pallet", False):
        c = pallet_container(getattr(a, "max_height", None), getattr(a, "max_kg", None))
    else:
        c = parse_container(getattr(a, "container", None))
    vol, kg, qty = totals(cargo)
    cvol, vr, wr, both = rates(vol, kg, c)
    outdir = Path(a.out_dir).expanduser() if getattr(a, "out_dir", None) else Path(".")

    over = None
    if getattr(a, "pallet", False):
        pallets, left = palletize(cargo, c)
        plan = pallets[0] if pallets else pack_one(cargo, c, base_h=PALLET_BOARD)
        agg = {"packed_qty": sum(p["packed_qty"] for p in pallets),
               "packed_vol": sum(p["packed_vol"] for p in pallets),
               "rem_qty": sum(t["qty"] for t in left),
               "rem_vol": sum((t["l"] or 0) * (t["w"] or 0) * (t["h"] or 0) / 1e6 * t["qty"] for t in left),
               "layers": plan["layers"], "height": plan["height"]}
        plan = agg
        n = max(len(pallets), 1)
        usable = c["L"] * c["W"] * (c["H"] - PALLET_BOARD) / 1e6
        vr = vol / (n * usable) if usable else None
        wr = kg / (n * c["max_kg"]) if c["max_kg"] else None
        both = min([x for x in (vr, wr) if x is not None]) if (vr or wr) else None
        over = (vr, wr, both)
        sug = pallet_suggest(cargo, len(pallets))
    else:
        plan = pack_one(cargo, c)
        sug = suggest(cargo, vol, kg)
    best, why = pick(sug)

    xlsx = hk.new_path(outdir / "装载方案.xlsx")
    html = hk.new_path(outdir / "装载示意.html")
    if getattr(a, "pallet", False):
        write_xlsx(xlsx, f.name, cargo, c, plan, vol, kg, qty, sug, pallets=pallets, pallet_left=left,
                   rates_override=over)
    else:
        write_xlsx(xlsx, f.name, cargo, c, plan, vol, kg, qty, sug)
    write_html(html, f.name, cargo, c, plan, vol, kg, qty, sug, best,
               pallets=pallets if getattr(a, "pallet", False) else None, rates_override=over)

    print(f"装载方案：{f.name}（工作表「{sheet}」）　容器：{c['label']}")
    print(f"  内尺寸 {fmt(c['L'], 0)}×{fmt(c['W'], 0)}×{fmt(c['H'], 0)} cm，"
          f"容积 {fmt(cvol, 2)} m³，限重 {fmt(c['max_kg'], 0)} kg")
    print(f"读出 {len(cargo)} 种货物、{qty} 件，总体积 {fmt(vol, 2)} m³，总重 {fmt(kg, 0)} kg")
    if over:
        print(f"体积装载率 {pct(vr)}，重量装载率 {pct(wr)}，综合装载率 {pct(both)}（按 {len(pallets)} 个托盘算）")
    else:
        print(f"体积装载率 {pct(vr)}，重量装载率 {pct(wr)}，综合装载率 {pct(both)}（取小的那个）")
    if getattr(a, "pallet", False):
        print(f"托盘：{len(pallets)} 个，每托码 {fmt(plan['packed_qty'] / max(len(pallets), 1), 1)} 件，"
              f"码放高度 {fmt(plan['height'], 0)} cm（含托盘 15 cm）")
        if left:
            print(f"剩余放不上托盘的：{sum(t['qty'] for t in left)} 件，"
                  f"{fmt(plan['rem_vol'], 2)} m³")
    else:
        print(f"分层堆码：{len(plan['layers'])} 层，码放 {plan['packed_qty']} 件，"
              f"高度 {fmt(plan['height'], 0)} cm，码放体积 {fmt(plan['packed_vol'], 2)} m³"
              f"（空间利用率 {pct(plan['packed_vol'] / cvol if cvol else None)}）")
        if plan["rem_qty"]:
            print(f"剩余：{len(plan['rem_items'])} 种 {plan['rem_qty']} 件，{fmt(plan['rem_vol'], 2)} m³")
        print()
        print("按层：")
        print_table(["层", "件数", "层高", "累计高度", "体积", "重量"],
                    [[i, l["count"], fmt(l["h"], 0), fmt(l["cum_h"], 0), fmt(l["vol"], 2), fmt(l["kg"], 0)]
                     for i, l in enumerate(plan["layers"], 1)])
    print()
    print("箱型建议：")
    if getattr(a, "pallet", False):
        print_table(["箱型", "容积", "每柜可放托盘", "需要柜数", "结论"],
                    [[s["c"]["key"], fmt(s["cvol"], 1), s.get("pallets_per"),
                      s.get("need") or "—",
                      "推荐" if s is best else ("备选" if s["fit"] else "装不下")]
                     for s in sug])
    else:
        print_table(["箱型", "容积", "体积率", "重量率", "层数", "码放", "剩余", "结论"],
                    [[s["c"]["key"], fmt(s["cvol"], 1), pct(s["vr"]), pct(s["wr"]),
                      len(s["plan"]["layers"]), s["plan"]["packed_qty"], s["plan"]["rem_qty"],
                      "推荐" if s is best else ("备选" if s["fit"] else "装不下")]
                     for s in sug])
    print(f"结论：{why}，推荐 {best['c']['key']}。")
    print()
    print("文件：")
    print(f"  {xlsx}（汇总、每层清单、箱型建议）")
    print(f"  {html}（俯视图、侧视图、箱型建议，纯本地 SVG）")
    return 0


def pallet_suggest(cargo, pallets):
    rows = []
    for key in ORDER:
        c = dict(CONTAINERS[key])
        fake = [{"name": "整托", "l": 120.0, "w": 100.0, "h": 165.0, "kg": 1000.0,
                 "qty": 400 if key == "20GP" else 600, "stack": True, "upright": True,
                 "row": 0}]
        plan = pack_one(fake, c)
        per = plan["packed_qty"]
        cvol = c["L"] * c["W"] * c["H"] / 1e6
        need = math.ceil(pallets / per) if per else None
        rows.append({"key": key, "c": c, "cvol": cvol, "vr": None, "wr": None, "both": None,
                     "plan": plan, "fit": per >= pallets, "pallets_per": per, "need": need})
    return rows


def cmd_check(a):
    f, sheet, cols, cargo = load(a)
    c = parse_container(getattr(a, "container", None))
    prob = check_rows(cargo, cols, c)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    vol, kg, qty = totals(cargo)
    cvol, vr, wr, both = rates(vol, kg, c)

    print(f"货物数据检查：{f.name}（工作表「{sheet}」）　{len(cargo)} 种货物　容器 {c['label']}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    print(f"总体积 {fmt(vol, 2)} m³（容器 {fmt(cvol, 2)} m³），总重 {fmt(kg, 0)} kg"
          f"（限重 {fmt(c['max_kg'], 0)} kg）")
    print()

    def dump(rows, tag, head):
        if not rows:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(rows)}）")
        for i, (lv, where, what, fix) in enumerate(rows, 1):
            print(f"  {i}. {where}　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话尺寸、重量和装载率都是错的")
    print()
    dump(warn, "⚠", "留意：可能装不下或者和填的规则矛盾")
    print()
    print(f"合计：{len(cargo)} 种货物，✘ {len(bad)} 条，⚠ {len(warn)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 load；拿脏数据排柜会得出错误的箱型建议。")
    else:
        print("✘ 没有；可以跑 load 出装载方案和示意图。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head = ["品名", "长", "宽", "高", "单重", "数量", "可否叠放", "朝向"]
    rows = [
        ["木箱A", 120, 100, 55, 85, 8, "是", "任意"],
        ["纸箱B", 60, 40, 40, 12, 120, "是", "任意"],
        ["托盘货C", 100, 80, 60, 200, 6, "是", "不可倒置"],
        ["设备D", 240, 120, 50, 480, 2, "是", "不可倒置"],
        ["配件E", 40, 30, 20, 3, 200, "是", "任意"],
        ["精密件H", 200, 150, 30, 180, 4, "否", "任意"],        # 不可叠放，但 4 件超过单层能放的 3 件
        ["长料G", 600, 15, 15, 30, 10, "是", "任意"],          # 600cm 超出 20GP 长度
        ["数据1", 0, 50, 50, 20, 5, "是", "任意"],             # 尺寸非正
        ["数据2", 80, 60, 50, -5, 10, "是", "任意"],           # 重量非正
        ["数据3", 80, 60, 50, 10, 0, "是", "任意"],            # 数量非正
    ]
    wb = Workbook()
    ws = wb.active
    ws.title = "货物"
    ws["A1"] = "装箱货物表（示例，尺寸单位 cm，重量单位 kg，数字是编的）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = ("一行一种货物；长、宽、高是单件外包装尺寸（cm），单重是单件毛重（kg）。"
                "可否叠放填 是/否，朝向填 任意/不可倒置。表里故意留了 5 处问题，跑 check 能查出来。")
    ws["A2"].font = Font(size=9, color="666666")
    fill = PatternFill("solid", fgColor="DCE6F1")
    for j, h in enumerate(head, 1):
        cell = ws.cell(4, j, h)
        cell.font = Font(bold=True)
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, r in enumerate(rows, 5):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([16, 10, 10, 10, 10, 10, 12, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B5"

    out = Path(a.out).expanduser() if a.out else Path(".")
    if out.suffix.lower() == ".xlsx":
        target = hk.new_path(out)
    else:
        target = hk.new_path(out / "货物清单.xlsx")
    wb.save(target)
    print(f"示例：{target}（{len(rows)} 种货物，尺寸按厘米、重量按千克）")
    print("故意留的问题：数据1 长为 0、数据2 单重 -5、数据3 数量 0、长料G 长 600cm 超出 20GP、"
          "精密件H 标了不可叠放但 4 件超过单层能放的 3 件。")
    print("先跑 check，再跑 load。")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读货物表、能写装载方案 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("装载示意 HTML 是手写的 SVG，只用标准库，不需要额外装包；本技能不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cl2.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("load", help="出装载方案 Excel 和装载示意 HTML")
    c.add_argument("file")
    c.add_argument("--container", help="20GP / 40GP / 40HQ，或 长x宽x高,限重（cm、kg）")
    c.add_argument("--pallet", action="store_true", help="按 120×100×15cm 托盘码垛")
    c.add_argument("--max-height", dest="max_height", help="托盘码垛净高（cm，默认 150）")
    c.add_argument("--max-kg", dest="max_kg", help="单托限重（kg，默认 1000）")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查货物表：尺寸/重量/数量、单件超尺寸、总体积总重超限")
    c.add_argument("file")
    c.add_argument("--container", help="按哪个容器查（默认 20GP）")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="造一份 10 种货物的示例表，故意留 5 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"load": cmd_load, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
