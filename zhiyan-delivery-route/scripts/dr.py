"""配送路线规划：读订单（客户、需求重量/体积、时间窗）、车辆（载重、容积、数量）和距离矩阵
（缺的按客户坐标的直线距离 ×1.3 估算），按容量分车、按里程最小排顺序，算每车装载率、里程、
到达时间，标超载、时间窗冲突和无法覆盖的点；出配送路线 Excel（路线表、车辆汇总、里程汇总、
装车单、问题清单）。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import itertools
import math
import re
import sys
import unicodedata
from datetime import date, datetime, time as dtime, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("路线是按表里的需求、车辆和距离算的：真实路况、限行、装卸条件、司机工时都要另外考虑；"
            "估算的距离要换成实测里程再定油耗和时效。")

FACTOR = 1.3            # 缺距离时：直线距离 × 1.3
MAX_PERM = 8            # 每车不超过这么多点时枚举最优顺序
DEFAULT_SPEED = 40.0    # km/h
DEFAULT_SERVICE = 20.0  # 每个客户停留分钟
DEFAULT_START = "08:00"
DEFAULT_DEPOT = "仓库"

# ---------- 表头 ----------

ORD_ALIASES = {
    "cust": ("客户", "客户名称", "收货单位", "收货点", "门店", "客户简称",
             "送货点", "收货客户", "点", "单位"),
    "code": ("客户编号", "客户代码", "客户编码", "编号", "编码", "代码", "客户号"),
    "weight": ("重量", "需求重量", "吨", "重量吨", "货重", "需求吨位", "重量t", "发货重量",
               "订单重量", "需求重量吨"),
    "volume": ("体积", "需求体积", "方数", "立方", "立方数", "体积方", "发货体积",
               "需求体积m3", "体积m3"),
    "win": ("时间窗", "到货时间窗", "收货时间", "时间窗口", "送达时间", "允许到货时间"),
    "w_start": ("时间窗起", "时间窗开始", "最早到达", "可到时间起", "到货开始", "窗口开始",
                "最早到货", "开始时间"),
    "w_end": ("时间窗止", "时间窗结束", "最晚到达", "到货截止", "窗口结束", "最晚到货",
              "截止时间", "结束时间"),
    "service": ("服务分钟", "服务时长", "卸货分钟", "卸货时长", "停留分钟", "作业分钟",
                "卸货时间"),
    "x": ("坐标x", "x坐标", "坐标xkm", "横坐标", "经度x"),
    "y": ("坐标y", "y坐标", "坐标ykm", "纵坐标", "纬度y"),
    "note": ("备注", "说明", "联系人", "电话"),
}
ORD_ORDER = ["cust", "code", "weight", "volume", "win", "w_start", "w_end", "service", "x", "y", "note"]

VEH_ALIASES = {
    "plate": ("车牌", "车牌号", "车辆", "车号", "车型", "车辆编号", "车次", "车辆名称"),
    "cap_w": ("载重", "载重吨", "额定载重", "最大载重", "吨位", "核准载重", "限重"),
    "cap_v": ("容积", "车厢容积", "方数", "容积m3", "体积", "车厢体积", "限容"),
    "qty": ("数量", "台数", "可用数量", "车数", "辆数"),
}
VEH_ORDER = ["plate", "cap_w", "cap_v", "qty"]

MAT_ALIASES = {
    "frm": ("起点", "出发", "从", "起点名称", "起始点", "起"),
    "to": ("终点", "到达", "到", "终点名称", "目的点", "至"),
    "dist": ("距离", "距离km", "里程", "公里", "距离公里", "km", "行驶距离"),
    "dur": ("时长", "时长分钟", "时间分钟", "行驶分钟", "耗时", "分钟", "行驶时间"),
}
MAT_ORDER = ["frm", "to", "dist", "dur"]


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def clean_text(v):
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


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


def find_sheet(sheets, aliases, order, required):
    best = (-1, None, None, None)
    for name, rows in sheets:
        for i, r in enumerate(rows[:20]):
            cols = detect_columns(r, aliases, order)
            got = [x for x in required if x in cols]
            sc = (len(cols) + 3 * len(got)) if got else 0
            if sc > best[0]:
                best = (sc, name, i, cols)
    if best[1] is None or not all(x in best[3] for x in required):
        return None
    return best[1], dict(sheets)[best[1]], best[2], best[3]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet / --order-sheet 之类的参数")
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


# ---------- 数字和时刻 ----------

def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = unicodedata.normalize("NFKC", str(v)).replace(",", "").replace("，", "")
    m = re.search(r"[-+]?\d+(?:\.\d+)?", s)
    return float(m.group()) if m else None


def parse_hm(v):
    """时刻 → 当天第几分钟；认 08:00 / 8点 / 8 / Excel 时间"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.hour * 60 + v.minute
    if isinstance(v, dtime):
        return v.hour * 60 + v.minute
    if isinstance(v, (int, float)):
        f = float(v)
        if 0 <= f < 1:
            return int(round(f * 1440)) % 1440
        if 0 <= f <= 24:
            return int(round(f * 60))
        return None
    s = unicodedata.normalize("NFKC", str(v)).strip()
    if not s:
        return None
    m = re.match(r"^(\d{1,2})[:：时点]?(\d{1,2})?分?$", s)
    if m:
        h, mi = int(m.group(1)), int(m.group(2) or 0)
        if 0 <= h <= 24 and 0 <= mi < 60:
            return h * 60 + mi
    return None


def split_window(v):
    """把「08:00-10:00」拆成两个时刻"""
    s = unicodedata.normalize("NFKC", str(v or "")).strip()
    parts = re.split(r"\s*(?:-|~|～|—|至|到)\s*", s)
    if len(parts) == 2:
        return parse_hm(parts[0]), parse_hm(parts[1])
    return None, None


def fmt_hm(m):
    if m is None:
        return ""
    m = int(round(m))
    day = m // 1440
    m = m % 1440
    s = f"{m // 60:02d}:{m % 60:02d}"
    return (f"次日{s}" if day == 1 else f"+{day}天{s}") if day else s


def fmt_win(a, b):
    if a is None and b is None:
        return ""
    return f"{fmt_hm(a)}–{fmt_hm(b)}"


def fmt_num(x, nd=2):
    if x is None:
        return ""
    s = f"{x:,.{nd}f}"
    return s.rstrip("0").rstrip(".") if "." in s else s


def pct(x):
    return "" if x is None else f"{x:.0%}"


# ---------- 读数据 ----------

def parse_orders(rows, hrow, cols):
    out = []
    for i, r in enumerate(rows[hrow + 1:], start=hrow + 2):
        def g(k):
            j = cols.get(k)
            return r[j] if (j is not None and j < len(r)) else None

        cust = clean_text(g("cust"))
        w, v = to_num(g("weight")), to_num(g("volume"))
        svc = to_num(g("service"))
        if not cust and w is None and v is None:
            continue
        ws_, we_ = parse_hm(g("w_start")), parse_hm(g("w_end"))
        if (ws_ is None and we_ is None) and g("win") is not None:
            ws_, we_ = split_window(g("win"))
        out.append({
            "idx": len(out), "row": i, "cust": cust, "code": clean_text(g("code")),
            "weight": 0.0 if w is None else w, "w_raw": w,
            "volume": 0.0 if v is None else v, "v_raw": v,
            "win_start": ws_, "win_end": we_,
            "service": DEFAULT_SERVICE if svc is None else svc,
            "x": to_num(g("x")), "y": to_num(g("y")),
            "note": clean_text(g("note")),
        })
    return out


def parse_vehicles(rows, hrow, cols):
    out = []
    for r in rows[hrow + 1:]:
        def g(k):
            j = cols.get(k)
            return r[j] if (j is not None and j < len(r)) else None

        plate = clean_text(g("plate"))
        cw, cv = to_num(g("cap_w")), to_num(g("cap_v"))
        if not plate and cw is None and cv is None:
            continue
        qty = to_num(g("qty"))
        out.append({"plate": plate or f"车{len(out) + 1}", "cap_w": cw or 0.0,
                    "cap_v": cv or 0.0, "qty": int(qty) if qty and qty > 0 else 1})
    return out


def parse_matrix(rows, hrow, cols):
    mat, dur = {}, {}
    for r in rows[hrow + 1:]:
        def g(k):
            j = cols.get(k)
            return r[j] if (j is not None and j < len(r)) else None

        a, b = clean_text(g("frm")), clean_text(g("to"))
        d = to_num(g("dist"))
        if not a or not b or d is None:
            continue
        mat[(a, b)] = d
        t = to_num(g("dur"))
        if t is not None:
            dur[(a, b)] = t
    return mat, dur


# ---------- 距离 ----------

class Dist:
    def __init__(self, matrix, durations, coords, factor=FACTOR):
        self.m, self.t, self.c, self.f = matrix, durations, coords, factor
        self.cache = {}

    def get(self, a, b):
        if a == b:
            return 0.0, "同点"
        key = (a, b)
        if key in self.cache:
            return self.cache[key]
        if key in self.m:
            res = (float(self.m[key]), "矩阵")
        elif (b, a) in self.m:
            res = (float(self.m[(b, a)]), "矩阵")
        elif a in self.c and b in self.c:
            (x1, y1), (x2, y2) = self.c[a], self.c[b]
            res = (round(math.hypot(x1 - x2, y1 - y2) * self.f, 2), "估算")
        else:
            res = (0.0, "缺失")
        self.cache[key] = res
        return res

    def km(self, a, b):
        return self.get(a, b)[0]

    def minutes(self, a, b, speed):
        key = (a, b)
        if key in self.t:
            return float(self.t[key]), "矩阵"
        if (b, a) in self.t:
            return float(self.t[(b, a)]), "矩阵"
        km, src = self.get(a, b)
        return (km / speed * 60.0 if speed else 0.0), ("估算" if src == "估算" else "按速度算")


def route_cost(seq, D, depot):
    pts = [depot] + list(seq) + [depot]
    return sum(D.km(pts[i], pts[i + 1]) for i in range(len(pts) - 1))


def best_order(stops, D, depot, limit=MAX_PERM):
    """stops 按表格里的先后排好；并列时取客户顺序靠前的那条。

    返回 (顺序, 里程, 并列条数, 其它并列顺序)
    """
    n = len(stops)
    if n == 0:
        return [], 0.0, 1, []
    if n > limit:
        return _heuristic(stops, D, depot)
    best, best_cost, ties = None, None, 0
    alts = []
    for perm in itertools.permutations(range(n)):
        seq = [stops[i] for i in perm]
        c = route_cost(seq, D, depot)
        if best_cost is None or c < best_cost - 1e-9:
            best, best_cost, ties, alts = seq, c, 1, []
        elif abs(c - best_cost) <= 1e-9:
            ties += 1
            if len(alts) < 3:
                alts.append(seq)
    return best, best_cost, ties, alts


def _heuristic(stops, D, depot, limit=MAX_PERM):
    """点多时：最近邻起步 + 2-opt 改进，结果标明是启发式"""
    left = list(range(len(stops)))
    seq, cur = [], depot
    while left:
        k = min(left, key=lambda i: (D.km(cur, stops[i]), i))
        seq.append(stops[k])
        left.remove(k)
        cur = stops[k]
    best = route_cost(seq, D, depot)
    improved = True
    while improved:
        improved = False
        for i in range(len(seq) - 1):
            for j in range(i + 1, len(seq)):
                cand = seq[:i] + seq[i:j + 1][::-1] + seq[j + 1:]
                c = route_cost(cand, D, depot)
                if c < best - 1e-9:
                    seq, best, improved = cand, c, True
                    break
            if improved:
                break
    return seq, best, 1, []


# ---------- 分车 ----------

def expand_vehicles(rows):
    out = []
    for v in rows:
        for _ in range(v["qty"]):
            out.append({"no": len(out) + 1, "plate": v["plate"],
                        "cap_w": v["cap_w"], "cap_v": v["cap_v"]})
    return out


def pack(orders, vehicles, mode="fill"):
    """按容量分车：fill 先装满一车（先大后小），balance 在同几台车里尽量均摊。

    返回 (每车订单, 装不下的)
    """
    if mode == "balance":
        used, _ = pack(orders, vehicles, "fill")
        vehicles = vehicles[:max(1, len(used))]
    slots = [{"v": v, "orders": [], "w": 0.0, "vol": 0.0} for v in vehicles]
    unassigned = []
    order = sorted(orders, key=lambda o: (-o["weight"], -o["volume"], o["idx"]))
    for o in order:
        fits = [s for s in slots if s["w"] + o["weight"] <= s["v"]["cap_w"] + 1e-9
                and s["vol"] + o["volume"] <= s["v"]["cap_v"] + 1e-9]
        if not fits:
            big = [v for v in vehicles
                   if o["weight"] > v["cap_w"] + 1e-9 or o["volume"] > v["cap_v"] + 1e-9]
            why = ("单车装不下（需求超过任何一台车的载重或容积）" if big
                   else "车辆不够（可用车辆装满后还有货）")
            unassigned.append((o, why))
            continue
        if mode == "balance":
            s = min(fits, key=lambda s: (s["w"], s["v"]["no"]))
        else:
            s = fits[0]
        s["orders"].append(o)
        s["w"] += o["weight"]
        s["vol"] += o["volume"]
    for s in slots:
        s["orders"].sort(key=lambda o: o["idx"])
    return [s for s in slots if s["orders"]], unassigned


# ---------- 排顺序和算时间 ----------

def simulate(stops, D, depot, start_min, speed, issues):
    """按顺序算到达、等待、离开；返回每一站的明细和回程"""
    cur, t, total_km, drive = depot, start_min, 0.0, 0.0
    stops_out = []
    for k, o in enumerate(stops, 1):
        km, src = D.get(cur, o["cust"])
        mins, msrc = D.minutes(cur, o["cust"], speed)
        if src == "缺失":
            issues.append(("距离缺失", o["cust"],
                           f"「{cur}」到「{o['cust']}」没有距离，也没有坐标可估，按 0 算",
                           "在距离矩阵里补这一对，或给两个点填坐标"))
        arrive = t + mins
        wait = 0.0
        if o["win_start"] is not None and arrive < o["win_start"]:
            wait = o["win_start"] - arrive
        start = arrive + wait
        leave = start + o["service"]
        late = 0.0
        if o["win_end"] is not None and arrive > o["win_end"] + 1e-9:
            late = arrive - o["win_end"]
            issues.append(("时间窗冲突", o["cust"],
                           f"要求 {fmt_hm(o['win_end'])} 前到，实际 {fmt_hm(arrive)} 才到，晚 {int(round(late))} 分钟",
                           "把这一单排到更前面、换车，或和客户改时间窗"))
        stops_out.append({"o": o, "seq": k, "from": cur, "km": km, "km_src": src,
                          "travel": mins, "travel_src": msrc, "arrive": arrive,
                          "wait": wait, "start": start, "leave": leave, "late": late})
        total_km += km
        drive += mins
        t = leave
        cur = o["cust"]
    back_km, back_src = D.get(cur, depot)
    back_mins, _ = D.minutes(cur, depot, speed)
    if back_src == "缺失":
        issues.append(("距离缺失", cur, f"「{cur}」回「{depot}」没有距离，按 0 算",
                       "在距离矩阵里补这一对"))
    return {"stops": stops_out, "km": total_km + back_km, "out_km": total_km,
            "back_km": back_km, "back_src": back_src, "drive": drive + back_mins,
            "return": t + back_mins, "service": sum(o["service"] for o in stops),
            "start": start_min}


def plan(orders, vehicles_rows, matrix, durations, coords, depot, opts):
    issues = []
    vehicles = expand_vehicles(vehicles_rows)
    if not vehicles:
        raise hk.UserError("车辆表里没有可用车辆")
    total_w = sum(o["weight"] for o in orders)
    total_v = sum(o["volume"] for o in orders)
    fleet_w = sum(v["cap_w"] for v in vehicles)
    fleet_v = sum(v["cap_v"] for v in vehicles)
    if total_w > fleet_w + 1e-9 or total_v > fleet_v + 1e-9:
        issues.append(("车辆不足", "合计需求",
                       f"需求 {fmt_num(total_w)} 吨 / {fmt_num(total_v)} m³，"
                       f"车队只有 {fmt_num(fleet_w)} 吨 / {fmt_num(fleet_v)} m³",
                       "加车、拆单或改配送批次"))
    D = Dist(matrix, durations, coords)
    slots, unassigned = pack(orders, vehicles, opts["split"])
    for s in slots:
        if s["w"] > s["v"]["cap_w"] + 1e-9 or s["vol"] > s["v"]["cap_v"] + 1e-9:
            issues.append(("超载", s["v"]["plate"],
                           f"装了 {fmt_num(s['w'])} 吨 / {fmt_num(s['vol'])} m³，"
                           f"超过额定 {fmt_num(s['v']['cap_w'])} 吨 / {fmt_num(s['v']['cap_v'])} m³",
                           "减货或换车；正常分车不会超载，这条说明数据被改过"))
    for o, why in unassigned:
        issues.append(("无法覆盖", o["cust"],
                       f"{why}：{fmt_num(o['weight'])} 吨 / {fmt_num(o['volume'])} m³",
                       "拆单分两次送，或换大车"))

    runs = []
    for s in slots:
        order, km, ties, alts = best_order([o["cust"] for o in s["orders"]], D, depot)
        by_name = {o["cust"]: o for o in s["orders"]}
        stops = [by_name[c] for c in order]
        if ties > 1:
            issues.append(("路线并列", s["v"]["plate"],
                           f"有 {ties} 条路线里程都是 {fmt_num(km)} km，取了客户顺序靠前的 "
                           f"{'→'.join(order)}" + ("；另一条 " + "→".join(alts[0]) if alts else ""),
                           "并列时按客户顺序取一条，实际可按时段、装卸条件再定"))
        r = simulate(stops, D, depot, opts["start"], opts["speed"], issues)
        r.update({"v": s["v"], "orders": stops, "km": r["km"], "ties": ties})
        r["rate_w"] = s["w"] / s["v"]["cap_w"] if s["v"]["cap_w"] else None
        r["rate_v"] = s["vol"] / s["v"]["cap_v"] if s["v"]["cap_v"] else None
        r["load_w"], r["load_v"] = s["w"], s["vol"]
        r["n"] = len(stops)
        r["late"] = sum(1 for x in r["stops"] if x["late"] > 0)
        runs.append(r)

    for o in orders:
        if o["w_raw"] is None or o["v_raw"] is None:
            issues.append(("需求没填全", o["cust"], "重量或体积空着，按 0 计",
                           "把重量、体积填上，不然分车和装载率都不准"))
        if o["win_end"] is None and o["win_start"] is not None:
            issues.append(("时间窗不完整", o["cust"], "只填了开始，没填截止",
                           "补上最晚到达时间，不然不会查晚到"))

    summary = {"vehicles": len(vehicles), "used": len(runs), "total_w": total_w,
               "total_v": total_v, "fleet_w": fleet_w, "fleet_v": fleet_v,
               "km": sum(r["km"] for r in runs), "drive": sum(r["drive"] for r in runs),
               "service": sum(r["service"] for r in runs),
               "estim": sum(1 for r in runs for x in r["stops"] if x["km_src"] == "估算")
               + sum(1 for r in runs if r["back_src"] == "估算"),
               "missing": sum(1 for r in runs for x in r["stops"] if x["km_src"] == "缺失"),
               "late": sum(r["late"] for r in runs),
               "unassigned": len(unassigned)}
    return {"runs": runs, "issues": issues, "summary": summary,
            "unassigned": unassigned, "D": D}


# ---------- 输出 ----------

def write_book(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    bold = Font(bold=True)
    hf = PatternFill("solid", fgColor="DCE6F1")
    bad = PatternFill("solid", fgColor="F8CBAD")
    warn = PatternFill("solid", fgColor="FFE699")

    def head(ws, heads, widths):
        for j, h in enumerate(heads, 1):
            c = ws.cell(1, j, h)
            c.font, c.fill = bold, hf
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A2"

    ws = wb.active
    ws.title = "路线表"
    head(ws, ["车次", "车牌", "顺序", "客户", "重量(吨)", "体积(m³)", "时间窗",
              "到达", "等待(分)", "开始服务", "离开", "是否晚到", "晚到(分)",
              "段里程(km)", "累计里程(km)", "里程来源", "备注"],
         [6, 14, 6, 16, 10, 10, 13, 8, 9, 10, 8, 9, 9, 11, 12, 10, 20])
    r = 2
    for run in res["runs"]:
        acc = 0.0
        acc += run["stops"][0]["km"] if run["stops"] else 0
        for k, s in enumerate(run["stops"]):
            cell = [run["v"]["no"], run["v"]["plate"], s["seq"], s["o"]["cust"],
                    round(s["o"]["weight"], 3), round(s["o"]["volume"], 3),
                    fmt_win(s["o"]["win_start"], s["o"]["win_end"]),
                    fmt_hm(s["arrive"]), int(round(s["wait"])) if s["wait"] else "",
                    fmt_hm(s["start"]), fmt_hm(s["leave"]),
                    "晚到" if s["late"] > 0 else "",
                    int(round(s["late"])) if s["late"] else "",
                    fmt_num(s["km"]), fmt_num(acc), s["km_src"], s["o"]["note"]]
            for j, v in enumerate(cell, 1):
                c = ws.cell(r, j, v)
                if s["late"] > 0 and j in (12, 13):
                    c.fill = bad
            acc += (run["stops"][k + 1]["km"] if k + 1 < len(run["stops"]) else run["back_km"])
            r += 1
        cell = [run["v"]["no"], run["v"]["plate"], "回", f"→{meta['depot']}", "", "", "",
                fmt_hm(run["return"]), "", "", "", "", "",
                fmt_num(run["back_km"]), fmt_num(run["km"]), run["back_src"], "回程"]
        for j, v in enumerate(cell, 1):
            ws.cell(r, j, v)
        r += 1

    ws = wb.create_sheet("车辆汇总")
    head(ws, ["车次", "车牌", "额定载重(吨)", "额定容积(m³)", "客户数", "装货重量(吨)",
              "装货体积(m³)", "载重利用率", "容积利用率", "行驶里程(km)", "行驶时长(分)",
              "服务时长(分)", "出发", "返回", "晚到点"],
         [6, 14, 12, 13, 8, 12, 12, 11, 11, 13, 12, 13, 8, 8, 8])
    for i, run in enumerate(res["runs"], 2):
        vals = [run["v"]["no"], run["v"]["plate"], run["v"]["cap_w"], run["v"]["cap_v"],
                run["n"], round(run["load_w"], 3), round(run["load_v"], 3),
                pct(run["rate_w"]), pct(run["rate_v"]), fmt_num(run["km"]),
                int(round(run["drive"])), int(round(run["service"])),
                fmt_hm(run["start"]), fmt_hm(run["return"]), run["late"] or ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 15 and run["late"]:
                c.fill = warn
    s = res["summary"]
    i = len(res["runs"]) + 2
    vals = ["合计", f"{s['used']}/{s['vehicles']} 台", "", "", sum(r["n"] for r in res["runs"]),
            round(s["total_w"], 3), round(s["total_v"], 3), "", "",
            fmt_num(s["km"]), int(round(s["drive"])), int(round(s["service"])), "", "", s["late"] or ""]
    for j, v in enumerate(vals, 1):
        ws.cell(i, j, v).font = bold

    ws = wb.create_sheet("里程汇总")
    head(ws, ["车次", "车牌", "客户顺序", "配送里程(km)", "回程(km)", "合计(km)",
              "行驶时长(分)", "估算段", "矩阵缺失段"],
         [6, 14, 34, 13, 10, 11, 12, 9, 11])
    for i, run in enumerate(res["runs"], 2):
        vals = [run["v"]["no"], run["v"]["plate"], "→".join(o["cust"] for o in run["orders"]),
                fmt_num(run["out_km"]), fmt_num(run["back_km"]), fmt_num(run["km"]),
                int(round(run["drive"])),
                sum(1 for x in run["stops"] if x["km_src"] == "估算") + (1 if run["back_src"] == "估算" else 0),
                sum(1 for x in run["stops"] if x["km_src"] == "缺失")]
        for j, v in enumerate(vals, 1):
            ws.cell(i, j, v)
    i = len(res["runs"]) + 2
    vals = ["合计", "", "", "", "", fmt_num(s["km"]), int(round(s["drive"])), s["estim"], s["missing"]]
    for j, v in enumerate(vals, 1):
        ws.cell(i, j, v).font = bold

    ws = wb.create_sheet("装车单")
    head(ws, ["车次", "车牌", "装车顺序", "客户", "重量(吨)", "体积(m³)", "时间窗", "备注"],
         [6, 14, 9, 16, 10, 10, 13, 24])
    r = 2
    for run in res["runs"]:
        n = len(run["stops"])
        for k, s in enumerate(reversed(run["stops"]), 1):
            vals = [run["v"]["no"], run["v"]["plate"], f"第 {k} 个装", s["o"]["cust"],
                    round(s["o"]["weight"], 3), round(s["o"]["volume"], 3),
                    fmt_win(s["o"]["win_start"], s["o"]["win_end"]),
                    "后送先装：第 " + str(n - k + 1) + " 个送" + ("　" + s["o"]["note"] if s["o"]["note"] else "")]
            for j, v in enumerate(vals, 1):
                ws.cell(r, j, v)
            r += 1
    if r == 2:
        ws.cell(2, 1, "没有可排的订单")

    ws = wb.create_sheet("问题清单")
    head(ws, ["序号", "类型", "对象", "说明", "怎么改"], [6, 12, 18, 56, 40])
    r = 2
    for n, (kind, obj, detail, fix) in enumerate(res["issues"], 1):
        vals = [n, kind, obj, detail, fix]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (4, 5):
                c.alignment = Alignment(wrap_text=True, vertical="top")
            if j == 2:
                c.fill = bad if kind in ("无法覆盖", "车辆不足") else warn
        r += 1
    if r == 2:
        ws.cell(2, 1, "没有发现问题")

    ws = wb.create_sheet("说明")
    lines = [
        ["配送路线规划", ""],
        ["订单文件", meta["file"]],
        ["车辆文件", meta["vehicle_file"]],
        ["距离矩阵", meta["matrix_desc"]],
        ["仓库", meta["depot"]],
        ["出发时间 / 车速 / 停留", f"{fmt_hm(meta['start'])}　{meta['speed']:g} km/h　"
                                f"每点 {meta['service']:g} 分钟"],
        ["分车方式", "先装满一车（fill）" if meta["split"] == "fill" else "尽量均摊（balance）"],
        ["排顺序", f"每车不超过 {MAX_PERM} 个点时枚举所有顺序取里程最短；超过时用最近邻 + 2-opt"],
        ["并列", "里程相同时取客户在订单表里靠前的那条，并在问题清单注明并列"],
        ["缺距离", f"矩阵里没有的按坐标直线距离 × {FACTOR} 估算，来源列写「估算」"],
        ["装载率", "载重利用率 = 装货重量 ÷ 额定载重；容积利用率 = 装货体积 ÷ 额定容积"],
        ["生成时间", meta["now"]],
        ["免责", DISCLAIM],
    ]
    for i, (a, b) in enumerate(lines, 1):
        ws.cell(i, 1, a).font = Font(bold=(i == 1))
        ws.cell(i, 2, b)
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 90

    f = hk.new_path(out)
    wb.save(str(f))
    return f


# ---------- 命令 ----------

def load(a):
    of = hk.need_file(a.file, ".xlsx", ".xls", ".csv")
    sheets = open_book(of, a.sheet)
    got = find_sheet(sheets, ORD_ALIASES, ORD_ORDER, ("cust",))
    if not got:
        raise hk.UserError("没认出订单表：至少要有一列「客户」，重量和体积也建议填上")
    oname, orows, ohrow, ocols = got
    orders = parse_orders(orows, ohrow, ocols)
    if not orders:
        raise hk.UserError(f"「{oname}」里除了表头没有数据行")

    vf = of
    if a.vehicles:
        vf = hk.need_file(a.vehicles, ".xlsx", ".xls", ".csv")
        vsheets = open_book(vf, a.vehicle_sheet)
    else:
        vsheets = [s for s in sheets if s[0] != oname]
    got2 = find_sheet(vsheets, VEH_ALIASES, VEH_ORDER, ("cap_w", "cap_v"))
    if not got2:
        raise hk.UserError("没认出车辆表：要有一列车辆（车牌）和「载重」「容积」两列")
    _, vrows, vhrow, vcols = got2
    vehicles = parse_vehicles(vrows, vhrow, vcols)
    if not vehicles:
        raise hk.UserError("车辆表里没有车")

    msheets = [s for s in sheets if s[0] != oname]
    if a.matrix:
        mf = hk.need_file(a.matrix, ".xlsx", ".xls", ".csv")
        msheets = open_book(mf, a.matrix_sheet)
    matrix, durations = {}, {}
    got3 = find_sheet(msheets, MAT_ALIASES, MAT_ORDER, ("frm", "to", "dist"))
    matrix_desc = "没有距离矩阵，全部按坐标估算"
    if got3:
        _, mrows, mhrow, mcols = got3
        matrix, durations = parse_matrix(mrows, mhrow, mcols)
        matrix_desc = f"「{got3[0]}」{len(matrix)} 条" + (f"，含时长 {len(durations)} 条" if durations else "")
    elif not any(o["x"] is not None for o in orders):
        raise hk.UserError("既没有距离矩阵，订单表里也没有坐标：加一个「距离矩阵」表，或给客户填坐标")

    alias = {o["code"]: o["cust"] for o in orders if o["code"]}
    if alias:
        matrix = {(alias.get(a, a), alias.get(b, b)): v for (a, b), v in matrix.items()}
        durations = {(alias.get(a, a), alias.get(b, b)): v for (a, b), v in durations.items()}

    coords = {o["cust"]: (o["x"], o["y"]) for o in orders
              if o["x"] is not None and o["y"] is not None}
    gotc = find_sheet([x for x in sheets if x[0] != oname], ORD_ALIASES, ORD_ORDER,
                      ("cust", "x", "y"))
    if gotc:
        _, crows, chrow, ccols = gotc
        for row in crows[chrow + 1:]:
            def g(k, _r=row):
                j = ccols.get(k)
                return _r[j] if (j is not None and j < len(_r)) else None
            who = clean_text(g("cust"))
            cx, cy = to_num(g("x")), to_num(g("y"))
            if who and cx is not None and cy is not None:
                coords[alias.get(who, who)] = (cx, cy)
    if a.depot_x is not None and a.depot_y is not None:
        coords[a.depot] = (a.depot_x, a.depot_y)
    opts = {"split": a.split, "start": parse_hm(a.start), "speed": a.speed,
            "service": a.service}
    if opts["start"] is None:
        raise hk.UserError(f"出发时间「{a.start}」认不出，写成 08:00 这种")
    if opts["speed"] <= 0:
        raise hk.UserError("车速要大于 0")
    return {"orders": orders, "vehicles": vehicles, "matrix": matrix,
            "durations": durations, "coords": coords, "depot": a.depot,
            "opts": opts, "file": of, "vfile": vf, "matrix_desc": matrix_desc}


def cmd_plan(a):
    d = load(a)
    res = plan(d["orders"], d["vehicles"], d["matrix"], d["durations"], d["coords"],
               d["depot"], d["opts"])
    s = res["summary"]
    print(f"订单：{d['file'].name}　{len(d['orders'])} 单，需求合计 "
          f"{fmt_num(s['total_w'])} 吨 / {fmt_num(s['total_v'])} m³")
    print(f"车辆：{d['vfile'].name}　可用 {s['vehicles']} 台，总载重 {fmt_num(s['fleet_w'])} 吨、"
          f"总容积 {fmt_num(s['fleet_v'])} m³；用了 {s['used']} 台")
    print(f"距离：{d['matrix_desc']}；矩阵里没有的按坐标直线距离 × {FACTOR} 估算")
    print(f"出发 {fmt_hm(d['opts']['start'])}，平均 {d['opts']['speed']:g} km/h，每点停 "
          f"{d['opts']['service']:g} 分钟")
    print("\n一、路线")
    for run in res["runs"]:
        print(f"  第 {run['v']['no']} 车 {run['v']['plate']}："
              f"{d['depot']} → {' → '.join(o['cust'] for o in run['orders'])} → {d['depot']}")
        print(f"      装载 {fmt_num(run['load_w'])}/{fmt_num(run['v']['cap_w'])} 吨（{pct(run['rate_w'])}）、"
              f"{fmt_num(run['load_v'])}/{fmt_num(run['v']['cap_v'])} m³（{pct(run['rate_v'])}）；"
              f"里程 {fmt_num(run['km'])} km，{fmt_hm(run['start'])} 出发、{fmt_hm(run['return'])} 回仓")
        for x in run["stops"]:
            tail = ""
            if x["wait"]:
                tail += f"，等 {int(round(x['wait']))} 分"
            if x["late"] > 0:
                tail += f"，晚到 {int(round(x['late']))} 分（要求 {fmt_hm(x['o']['win_end'])} 前）"
            src = "" if x["km_src"] == "矩阵" else f"，里程{x['km_src']}"
            print(f"        {x['seq']}. {x['o']['cust']}　到 {fmt_hm(x['arrive'])}，"
                  f"服务到 {fmt_hm(x['leave'])}{tail}{src}")
    print(f"\n二、合计")
    print(f"  总里程 {fmt_num(s['km'])} km（其中估算 {s['estim']} 段），"
          f"行驶 {int(round(s['drive']))} 分钟，装卸 {int(round(s['service']))} 分钟")
    print(f"  载重平均利用率 {pct(s['total_w'] / s['fleet_w']) if s['fleet_w'] else ''}；"
          f"晚到 {s['late']} 个点；装不下 {s['unassigned']} 单")
    print("\n三、问题")
    if res["issues"]:
        for kind, obj, detail, _ in res["issues"][:15]:
            print(f"  {kind}：{obj}　{detail}")
        if len(res["issues"]) > 15:
            print(f"  …… 另外 {len(res['issues']) - 15} 条见输出「问题清单」")
    else:
        print("  没有：都装得下、时间窗都能赶上、距离都齐。")
    out = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    if out.suffix.lower() in (".xlsx", ".xls"):
        out = out.parent
    f = write_book(out / "配送路线.xlsx", res,
                   {"file": d["file"].name, "vehicle_file": d["vfile"].name,
                    "matrix_desc": d["matrix_desc"], "depot": d["depot"],
                    "start": d["opts"]["start"], "speed": d["opts"]["speed"],
                    "service": d["opts"]["service"], "split": d["opts"]["split"],
                    "now": datetime.now().strftime("%Y-%m-%d %H:%M")})
    print(f"\n四、结果：{f.name}（路线表、车辆汇总、里程汇总、装车单、问题清单、说明）")
    print(f"  {DISCLAIM}")
    return 0


def cmd_check(a):
    if not a.file:
        print("不带文件：用内置小例子自检分车、排顺序、装车和时间窗\n")
        return selftest()
    d = load(a)
    res = plan(d["orders"], d["vehicles"], d["matrix"], d["durations"], d["coords"],
               d["depot"], d["opts"])
    print(f"数据检查：{d['file'].name}　{len(d['orders'])} 单　{d['matrix_desc']}")
    if not res["issues"]:
        print("没有发现问题：装得下、时间窗不冲突、距离都有。可以跑 plan。")
        return 0
    for n, (kind, obj, detail, fix) in enumerate(res["issues"], 1):
        print(f"  {n}. {kind}　{obj}\n     {detail}\n     怎么改：{fix}")
    return 0


def selftest():
    cases = []

    def eq(name, got, want, tol=0.001):
        ok = (abs(got - want) <= tol) if isinstance(want, (int, float)) and not isinstance(want, bool) else got == want
        cases.append(ok)
        show = f"{got:,.2f}" if isinstance(got, float) else str(got)
        print(f"  {'✔' if ok else '✘'} {name}：得到 {show}，应为 {want}")

    print("算例 1：1 车 10 吨 / 20 m³，3 个客户 4/3/3 吨、6/5/5 m³（总 10 吨 16 m³）")
    M = {("仓库", "A"): 10, ("仓库", "B"): 20, ("仓库", "C"): 15,
         ("A", "B"): 8, ("A", "C"): 12, ("B", "C"): 6}
    D = Dist(M, {}, {})
    order, km, ties, alts = best_order(["A", "B", "C"], D, "仓库")
    eq("六条顺序里最短", km, 39)
    eq("顺序", "→".join(order), "A→B→C")
    eq("并列条数", ties, 2)
    eq("并列的另一条", "→".join(alts[0]), "C→B→A")
    eq("仓库-A-B-C-仓库", route_cost(["A", "B", "C"], D, "仓库"), 39)
    eq("仓库-B-A-C-仓库", route_cost(["B", "A", "C"], D, "仓库"), 55)
    eq("仓库-A-C-B-仓库", route_cost(["A", "C", "B"], D, "仓库"), 48)
    eq("仓库-B-C-A-仓库", route_cost(["B", "C", "A"], D, "仓库"), 48)
    eq("仓库-C-A-B-仓库", route_cost(["C", "A", "B"], D, "仓库"), 55)
    eq("仓库-C-B-A-仓库", route_cost(["C", "B", "A"], D, "仓库"), 39)

    print("算例 2：一车装得下就不拆车，装载率按载重和容积各算一遍")
    os_ = [mk("A", 4, 6), mk("B", 3, 5), mk("C", 3, 5)]
    vs = expand_vehicles([{"plate": "车1", "cap_w": 10, "cap_v": 20, "qty": 1}])
    slots, un = pack(os_, vs)
    eq("用 1 台车", len(slots), 1)
    eq("装不下 0 单", len(un), 0)
    eq("载重利用率", slots[0]["w"] / 10, 1.0)
    eq("容积利用率", slots[0]["vol"] / 20, 0.8)
    eq("载重利用率显示", pct(1.0), "100%")
    eq("容积利用率显示", pct(0.8), "80%")

    print("算例 3：总需求 12 吨 → 必须拆 2 车，装载率按载重列出来")
    os_2 = os_ + [mk("D", 2, 3)]
    vs2 = expand_vehicles([{"plate": "车1", "cap_w": 10, "cap_v": 20, "qty": 2}])
    slots, un = pack(os_2, vs2)
    eq("fill：用 2 台车", len(slots), 2)
    eq("fill：第 1 车 10 吨", slots[0]["w"], 10)
    eq("fill：第 2 车 2 吨", slots[1]["w"], 2)
    eq("fill：载重 100% / 20%", [pct(s["w"] / 10) for s in slots], ["100%", "20%"])
    slots2, _ = pack(os_2, vs2, "balance")
    eq("balance：两台车都用", len(slots2), 2)
    eq("balance：6 吨 / 6 吨", [s["w"] for s in slots2], [6, 6])
    eq("两种分法都不超载", all(s["w"] <= s["v"]["cap_w"] + 1e-9 and s["vol"] <= s["v"]["cap_v"] + 1e-9
                        for s in slots + slots2), True)
    eq("balance：载重 60% / 60%", [pct(s["w"] / 10) for s in slots2], ["60%", "60%"])

    print("算例 4：单车装不下 → 无法覆盖")
    big = [mk("大客户", 12, 4)]
    slots3, un3 = pack(big, vs)
    eq("分不出去", len(slots3), 0)
    eq("原因", un3[0][1], "单车装不下（需求超过任何一台车的载重或容积）")

    print("算例 5：时间窗——到 B 要求 9:00 前，路线 10:30 才到")
    M2 = {("仓库", "A"): 60, ("A", "B"): 40, ("B", "仓库"): 50, ("仓库", "B"): 80, ("A", "仓库"): 70}
    D2 = Dist(M2, {}, {})
    os_3 = [mk("A", 1, 1, 0, 12 * 60), mk("B", 1, 1, 8 * 60, 9 * 60)]
    order2, km2, _, _ = best_order(["A", "B"], D2, "仓库")
    eq("顺序 A→B（150 km 比 190 km 短）", "→".join(order2), "A→B")
    eq("里程", km2, 150)
    issues = []
    r = simulate([os_3[0], os_3[1]], D2, "仓库", 8 * 60, 40, issues)
    eq("到 A 的时间", fmt_hm(r["stops"][0]["arrive"]), "09:30")
    eq("到 B 的时间", fmt_hm(r["stops"][1]["arrive"]), "10:30")
    eq("晚到 90 分钟", r["stops"][1]["late"], 90)
    eq("标了时间窗冲突", sum(1 for k, *_ in issues if k == "时间窗冲突"), 1)
    eq("回仓时间", fmt_hm(r["return"]), "11:45")

    print("算例 6：距离矩阵缺这一对，按坐标直线距离 × 1.3 估算，并标明是估算")
    D3 = Dist({}, {}, {"D": (-6, 4), "E": (-9, -3)})
    km3, src = D3.get("D", "E")
    eq("D→E 估算", km3, 9.9)
    eq("来源", src, "估算")
    eq("回程反向也能用", D3.get("E", "D")[0], 9.9)
    eq("没坐标也没矩阵 → 缺失", Dist({}, {}, {}).get("X", "Y")[1], "缺失")
    D4 = Dist({}, {}, {"P": (0, 0), "Q": (3, 4)})
    eq("3-4-5 直角三角形：5 × 1.3", D4.get("P", "Q")[0], 6.5)

    print("算例 7：等待、装车单后送先装、时刻认法")
    eq("8:00 认成 480", parse_hm("8:00"), 480)
    eq("8点认成 480", parse_hm("8点"), 480)
    eq("08:00-09:00 拆窗口", split_window("08:00-09:00"), (480, 540))
    eq("123 分钟显示成次日 02:03", fmt_hm(24 * 60 + 123), "次日02:03")
    eq("90 分钟显示", fmt_hm(90), "01:30")
    early = [mk("A", 1, 1, 10 * 60, 12 * 60)]
    r2 = simulate(early, D2, "仓库", 8 * 60, 40, [])
    eq("8:00 出发、60 km、40 km/h → 9:30 到，等 30 分钟", int(round(r2["stops"][0]["wait"])), 30)
    eq("开始服务 10:00", fmt_hm(r2["stops"][0]["start"]), "10:00")

    print("算例 8：按客户顺序并列取靠前的那条，换顺序输入结果跟着变")
    o2, k2, t2, a2 = best_order(["C", "B", "A"], D, "仓库")
    eq("输入顺序 C,B,A：仍取 39 km", k2, 39)
    eq("并列时取输入里靠前的（C→B→A）", "→".join(o2), "C→B→A")
    eq("并列条数", t2, 2)

    ok = all(cases)
    print(f"\n{sum(cases)}/{len(cases)} 项通过。" + ("结论：规划引擎正常。" if ok else "结论：有算错的，先别用。"))
    return 0 if ok else 2


def mk(cust, w, v, ws_=None, we_=None):
    return {"idx": 0, "row": 0, "cust": cust, "code": "", "weight": float(w), "w_raw": float(w),
            "volume": float(v), "v_raw": float(v), "win_start": ws_, "win_end": we_,
            "service": 0.0, "x": None, "y": None, "note": ""}


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "配送订单示例.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "配送订单示例.xlsx"
    out = hk.new_path(out)
    bold, hf = Font(bold=True), PatternFill("solid", fgColor="DCE6F1")

    wb = Workbook()
    ws = wb.active
    ws.title = "订单"
    heads = ["客户编号", "客户", "需求重量", "体积", "时间窗起", "时间窗止", "服务分钟",
             "坐标X", "坐标Y", "备注"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(1, j, h)
        c.font, c.fill = bold, hf
    rows = [
        ("A", "A 便利店", 4, 6, "08:00", "12:00", 20, 5, 2, "常温"),
        ("B", "B 商超", 3, 5, "08:00", "08:30", 20, 8, 6, "早市，要赶在开门前"),
        ("C", "C 门店", 3, 5, "09:00", "17:00", 20, 3, 9, ""),
        ("D", "D 客户", 2, 3, "10:00", "11:00", 20, -6, 4, "只能上午卸货"),
        ("E", "E 客户", 1, 2, "13:00", "17:00", 20, -9, -3, "没进矩阵，按坐标估"),
    ]
    for i, r in enumerate(rows, 2):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([10, 16, 12, 8, 11, 11, 10, 9, 9, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("车辆")
    heads = ["车牌", "载重", "容积", "数量"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(1, j, h)
        c.font, c.fill = bold, hf
    for i, r in enumerate([("沪A·D1001", 10, 20, 1), ("沪A·D1002", 8, 18, 1)], 2):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([16, 9, 9, 8], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws = wb.create_sheet("距离矩阵")
    heads = ["起点", "终点", "距离", "时长"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(1, j, h)
        c.font, c.fill = bold, hf
    mat = [
        ("仓库", "A", 10, 20), ("仓库", "B", 20, 34), ("仓库", "C", 15, 26),
        ("仓库", "D", 25, 40), ("A", "B", 8, 14), ("A", "C", 12, 22),
        ("B", "C", 6, 12), ("A", "D", 14, 24), ("C", "D", 9, 16),
    ]
    for i, r in enumerate(mat, 2):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([12, 12, 9, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    note = len(mat) + 3
    ws.cell(note, 1, "E 客户没在矩阵里，会按坐标直线距离 × 1.3 估算（来源列写「估算」）")

    ws = wb.create_sheet("客户坐标")
    heads = ["客户", "坐标X", "坐标Y"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(1, j, h)
        c.font, c.fill = bold, hf
    for i, r in enumerate([("仓库", 0, 0), ("A", 5, 2), ("B", 8, 6), ("C", 3, 9),
                           ("D", -6, 4), ("E", -9, -3)], 2):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([12, 9, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    print(f"造好了：{out.name}")
    print("  订单：5 单，合计 13 吨 / 21 m³；车辆：2 台（10 吨 20 m³、8 吨 18 m³）")
    print("  距离矩阵：9 条（双向通用）；E 没进矩阵，按坐标估算")
    print("  故意留了：B 的时间窗 08:00–08:30（会晚到）、E 只有坐标")
    print("接着跑：plan 配送订单示例.xlsx")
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
    print("只读用户指定的 Excel/CSV，CSV 用标准库，Excel 用 openpyxl；不用 numpy/pandas。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="dr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("plan", help="规划配送路线，出配送路线 Excel")
    c.add_argument("file", help="订单文件（xlsx/csv，车辆和距离矩阵可以放在同一个文件里）")
    c.add_argument("--vehicles", help="车辆表在单独的文件里时指定")
    c.add_argument("--matrix", help="距离矩阵在单独的文件里时指定")
    c.add_argument("--sheet", help="订单在第几张表")
    c.add_argument("--vehicle-sheet", help="车辆表名")
    c.add_argument("--matrix-sheet", help="距离矩阵表名")
    c.add_argument("--depot", default=DEFAULT_DEPOT, help=f"仓库名称，默认「{DEFAULT_DEPOT}」")
    c.add_argument("--depot-x", type=float, help="仓库坐标 X（公里）")
    c.add_argument("--depot-y", type=float, help="仓库坐标 Y（公里）")
    c.add_argument("--start", default=DEFAULT_START, help="几点从仓库出发，默认 08:00")
    c.add_argument("--speed", type=float, default=DEFAULT_SPEED, help="平均车速 km/h，默认 40")
    c.add_argument("--service", type=float, default=DEFAULT_SERVICE,
                   help="每个客户停留分钟，默认 20（订单里有服务分钟就用订单的）")
    c.add_argument("--split", choices=["fill", "balance"], default="fill",
                   help="分车方式：fill 先装满一车（默认），balance 尽量均摊")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件自检；带文件看分车和路线问题")
    c.add_argument("file", nargs="?", help="订单文件（可选）")
    c.add_argument("--vehicles")
    c.add_argument("--matrix")
    c.add_argument("--sheet")
    c.add_argument("--vehicle-sheet")
    c.add_argument("--matrix-sheet")
    c.add_argument("--depot", default=DEFAULT_DEPOT)
    c.add_argument("--depot-x", type=float)
    c.add_argument("--depot-y", type=float)
    c.add_argument("--start", default=DEFAULT_START)
    c.add_argument("--speed", type=float, default=DEFAULT_SPEED)
    c.add_argument("--service", type=float, default=DEFAULT_SERVICE)
    c.add_argument("--split", choices=["fill", "balance"], default="fill")

    c = s.add_parser("sample", help="造示例：配送订单示例.xlsx（订单、车辆、距离矩阵）")
    c.add_argument("--out", help="存到哪个文件或目录（默认当前目录）")
    return hk.run(p, {"plan": cmd_plan, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
