"""停车场台账：读车位表（编号、区域、类型 固定/临停、状态、绑定车牌）、停车记录（车牌、入场、
出场、类型、缴费）和月租名单（车牌、车位、起止、月租、缴费状态），按单价、封顶、免费时长算临停
费用，算月租应收/已收/欠费，算车位占用率，查超时未出场、月租车牌按临停收费、同一车牌同一时段
两条记录；出台账 Excel（明细、收费汇总、车位占用、月租台账、空置固定位、异常清单）。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import math
import re
import sys
import unicodedata
from datetime import date, datetime, time, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

PRICE = 5.0          # 临停单价，元/小时
CAP = 30.0           # 日封顶，元
FREE = 15            # 免费时长，分钟
RENT = 300.0         # 月租默认，元/月
OVER_H = 24          # 无出场时间超过多少小时算超时未出场

EXCEL_EPOCH = datetime(1899, 12, 30)
DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
TIME_RE = re.compile(r"(?<!\d)(?P<H>\d{1,2})\s*[:：时点]\s*(?P<M>\d{1,2})(?:\s*[:：分]\s*(?P<S>\d{1,2}))?")

# ---------- 表头 ----------

SPOT_ALIASES = {
    "no": ("车位编号", "车位号", "车位", "泊位号", "编号", "车位代码"),
    "area": ("区域", "分区", "片区", "楼层", "区"),
    "type": ("车位类型", "类型", "性质", "使用类型"),
    "status": ("车位状态", "使用状态", "当前状态", "状态"),
    "plate": ("绑定车牌", "占用车牌", "车牌号", "车牌", "使用车牌"),
    "owner": ("使用人", "车主", "租户", "使用单位", "单位"),
}
SPOT_ORDER = ["no", "area", "type", "status", "plate", "owner"]

REC_ALIASES = {
    "plate": ("车牌号", "车牌", "车号", "号牌", "车辆"),
    "in": ("入场时间", "进场时间", "驶入时间", "进入时间", "开始时间", "入场", "进场"),
    "out": ("出场时间", "离场时间", "驶出时间", "离开时间", "结束时间", "出场", "离场"),
    "type": ("停车类型", "计费类型", "车辆类型", "收费类型", "类型"),
    "spot": ("车位编号", "车位号", "车位", "泊位"),
    "fee": ("缴费金额", "实缴金额", "已缴金额", "实收金额", "收费金额", "金额", "实缴", "已缴"),
    "pay": ("缴费状态", "支付状态", "是否缴费", "缴费"),
    "note": ("备注", "说明", "情况"),
}
REC_ORDER = ["plate", "in", "out", "type", "spot", "fee", "pay", "note"]

MON_ALIASES = {
    "plate": ("车牌号", "车牌", "车号", "号牌"),
    "spot": ("车位编号", "车位号", "车位", "泊位"),
    "start": ("起始日", "开始日期", "起始日期", "起租日", "开始日", "租期开始"),
    "end": ("截止日", "结束日期", "截止日期", "到期日", "租期结束", "结束日"),
    "rent": ("月租金额", "月租金", "月租费", "月租", "租金", "应收金额"),
    "status": ("缴费状态", "缴费情况", "是否缴费", "状态"),
    "paid": ("已缴金额", "已收金额", "实收金额", "已缴", "已收"),
    "name": ("车主", "姓名", "使用人", "租户", "联系人"),
}
MON_ORDER = ["plate", "spot", "name", "start", "end", "rent", "status", "paid"]

KIND_ALIASES = {"spot": SPOT_ALIASES, "rec": REC_ALIASES, "mon": MON_ALIASES}
KIND_ORDER = {"spot": SPOT_ORDER, "rec": REC_ORDER, "mon": MON_ORDER}
KIND_NAME = {"spot": "车位表", "rec": "停车记录", "mon": "月租名单"}
KIND_W = {
    "spot": {"no": 5, "type": 3, "status": 2, "area": 2, "plate": 2, "owner": 1},
    "rec": {"plate": 5, "in": 5, "out": 3, "fee": 2, "type": 2, "spot": 2},
    "mon": {"plate": 4, "rent": 4, "start": 2, "end": 2, "status": 1, "paid": 2},
}

ROLE_NAME = {
    "spot": {"no": "车位编号", "area": "区域", "type": "类型", "status": "状态",
             "plate": "绑定车牌", "owner": "使用人"},
    "rec": {"plate": "车牌", "in": "入场时间", "out": "出场时间", "type": "类型",
            "spot": "车位", "fee": "缴费金额", "pay": "缴费状态", "note": "备注"},
    "mon": {"plate": "车牌", "spot": "车位", "name": "车主", "start": "起始日",
            "end": "截止日", "rent": "月租", "status": "缴费状态", "paid": "已缴金额"},
}

OCC_W = ("占用", "已占", "使用中", "在用", "已用", "已分配", "已租", "已售", "已停")
FREE_W = ("空闲", "空置", "未分配", "可用", "闲置", "待分配", "待租")
REPAIR_W = ("维修", "施工", "改造", "停用", "封闭")

MON_WORDS = ("月租", "包月", "固定", "内部", "职工", "业主", "长租", "年租", "租用")
TEMP_WORDS = ("临停", "临时", "访客", "计时", "按次", "短停", "外来")

PAID_W = ("已缴", "已交", "已收", "结清", "已付", "缴清")
UNPAID_W = ("未缴", "未交", "欠缴", "欠费", "待缴", "未付")
PART_W = ("部分", "分期", "少缴")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def norm_plate(s):
    s = unicodedata.normalize("NFKC", str(s or "")).upper()
    return re.sub(r"[\s·.．•_—\-－]+", "", s)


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


def find_header(rows, aliases, order):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = len(cols) + (3 if "no" in cols or "plate" in cols else 0)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def kind_ok(kind, cols):
    if kind == "spot":
        return "no" in cols and ("type" in cols or "status" in cols or "plate" in cols)
    if kind == "rec":
        return "plate" in cols and "in" in cols
    return ("plate" in cols and ("rent" in cols or "start" in cols or "end" in cols)
            and "in" not in cols)


def kind_score(kind, cols):
    w = KIND_W[kind]
    return sum(w.get(r, 0) for r in cols) + 0.5 * len(cols)


def read_sheets(f, sheet=None):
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


def pick_kinds(sheets, want):
    """每种表挑一个最像的工作表，一张表只给一种用"""
    best, used, cands = {}, set(), {}
    for kind in ("spot", "rec", "mon"):
        if kind not in want:
            continue
        lst = []
        for name, rows in sheets:
            hrow, cols = find_header(rows, KIND_ALIASES[kind], KIND_ORDER[kind])
            if hrow is None or not kind_ok(kind, cols):
                continue
            lst.append((kind_score(kind, cols), name, rows, hrow, cols))
        lst.sort(key=lambda x: -x[0])
        cands[kind] = lst
    for kind in ("rec", "mon", "spot"):
        for sc, name, rows, hrow, cols in cands.get(kind, []):
            if name in used:
                continue
            best[kind] = (name, rows, hrow, cols)
            used.add(name)
            break
    return best


# ---------- 日期和数字 ----------

def parse_dt(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime.combine(v, time(0, 0))
    if isinstance(v, (int, float)):
        x = float(v)
        if 1e11 <= x < 1e12:            # 202612051000
            s = str(int(x))
            try:
                return datetime(int(s[:4]), int(s[4:6]), int(s[6:8]), int(s[8:10]), int(s[10:12]))
            except ValueError:
                return None
        if 20000 <= x <= 80000:         # Excel 日期序列（带小数就是时间）
            return EXCEL_EPOCH + timedelta(days=x)
        return None
    s = str(v).strip()
    dm = DATE_RE.search(s)
    if not dm:
        return None
    try:
        if dm.group("y4"):
            y, m, d = int(dm.group("y4")), int(dm.group("m4")), int(dm.group("d4"))
        else:
            y, m, d = int(dm.group("y8")), int(dm.group("m8")), int(dm.group("d8"))
        day = date(y, m, d)
    except ValueError:
        return None
    tm = TIME_RE.search(s[dm.end():])
    if not tm:
        return datetime.combine(day, time(0, 0))
    hh, mi, ss = int(tm.group("H")), int(tm.group("M")), int(tm.group("S") or 0)
    if not (0 <= hh <= 23 and 0 <= mi <= 59 and 0 <= ss <= 59):
        return None
    return datetime.combine(day, time(hh, mi, ss))


def parse_date(v):
    d = parse_dt(v)
    return d.date() if d else None


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace("%", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    for u in ("元", "小时", "分钟", "h", "min"):
        s = s.replace(u, "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)", s)
    if not m:
        return None
    x = float(m.group(1))
    return -x if neg else x


def q2(x):
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def fmt_dt(d):
    return "" if d is None else d.strftime("%Y-%m-%d %H:%M")


def cap_txt(opts):
    return f"日封顶 {opts['cap']:g} 元" if opts["cap"] else "不封顶"


def fmt_dur(minutes):
    if minutes is None:
        return ""
    h, m = divmod(int(minutes), 60)
    return f"{h} 小时 {m} 分" if h else f"{m} 分"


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.%]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- 解析 ----------

def parse_spots(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        no = str(g("no") or "").strip()
        if no in ("合计", "小计", "总计"):
            continue
        out.append({"row": i + 1, "no": no, "area": str(g("area") or "").strip(),
                    "type": str(g("type") or "").strip(),
                    "status": str(g("status") or "").strip(),
                    "plate": str(g("plate") or "").strip(),
                    "owner": str(g("owner") or "").strip()})
    return out


def parse_recs(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        plate = str(g("plate") or "").strip()
        if plate in ("合计", "小计", "总计"):
            continue
        rec = {"row": i + 1, "plate": plate, "spot": str(g("spot") or "").strip(),
               "type_raw": str(g("type") or "").strip(),
               "note": str(g("note") or "").strip(), "bad": []}
        for role in ("in", "out"):
            v = g(role)
            rec[role] = parse_dt(v)
            raw = str(v if v is not None else "").strip()
            if raw and rec[role] is None:
                rec["bad"].append((role, raw))
        rec["fee_paid"] = to_num(g("fee"))
        rec["pay_raw"] = str(g("pay") or "").strip()
        out.append(rec)
    return out


def parse_mon(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        plate = str(g("plate") or "").strip()
        if plate in ("合计", "小计", "总计"):
            continue
        rec = {"row": i + 1, "plate": plate, "spot": str(g("spot") or "").strip(),
               "name": str(g("name") or "").strip(),
               "status_raw": str(g("status") or "").strip(), "bad": []}
        for role in ("start", "end"):
            v = g(role)
            rec[role] = parse_date(v)
            raw = str(v if v is not None else "").strip()
            if raw and rec[role] is None:
                rec["bad"].append((role, raw))
        rec["rent"] = to_num(g("rent"))
        rec["paid"] = to_num(g("paid"))
        rec["status_kind"] = pay_kind(rec["status_raw"])
        out.append(rec)
    return out


def pay_kind(txt):
    t = norm(txt)
    if not t:
        return ""
    for k, al in (("part", PART_W), ("unpaid", UNPAID_W), ("paid", PAID_W)):
        if any(a in t for a in al):
            return k
    return "?"


def rec_type(txt):
    t = norm(txt)
    if not t:
        return ""
    if any(w in t for w in MON_WORDS):
        return "month"
    if any(w in t for w in TEMP_WORDS):
        return "temp"
    return "?"


def spot_type(txt):
    t = norm(txt)
    if "固定" in t or "专用" in t or "长租" in t:
        return "fixed"
    if "临停" in t or "临时" in t or "访客" in t or "公共" in t or "流动" in t:
        return "temp"
    return "other"


def status_kind(txt, plate=""):
    t = norm(txt)
    if t:
        for k, al in (("repair", REPAIR_W), ("occ", OCC_W), ("free", FREE_W)):
            if any(a in t for a in al):
                return k
        return "?"
    return "occ" if plate else "free"


# ---------- 计算 ----------

def park_fee(minutes, price=PRICE, cap=CAP, free=FREE):
    """临停费用：免费时长内 0 元；超出后不足 1 小时按 1 小时；按占用天数 × 日封顶封顶"""
    if minutes is None or minutes <= 0:
        return 0.0
    if minutes <= free:
        return 0.0
    hours = math.ceil(minutes / 60.0)
    if cap and cap > 0:
        days = math.ceil(hours / 24.0)
        fee = min(hours * price, days * cap)
    else:
        fee = hours * price
    return q2(fee)


def occupancy(spots):
    total = len(spots)
    occ = fix = temp = other = repair = 0
    free_fixed = []
    for s in spots:
        tk = spot_type(s["type"])
        s["tk"] = tk
        kind = status_kind(s["status"], s["plate"])
        if kind == "?":
            kind = "occ" if s["plate"] else "free"
        if kind == "free" and s["plate"]:
            kind = "occ"
        s["kind"] = kind
        if tk == "fixed":
            fix += 1
        elif tk == "temp":
            temp += 1
        else:
            other += 1
        if kind == "repair":
            repair += 1
        elif kind == "occ":
            occ += 1
        if tk == "fixed" and kind != "occ":
            free_fixed.append(s)
    return {"total": total, "fixed": fix, "temp": temp, "other": other, "occ": occ,
            "repair": repair, "free": total - occ - repair,
            "rate": (occ / total) if total else None, "free_fixed": free_fixed}


def monthly_sum(leases, opts, base):
    rows, due_s, paid_s, unpaid_n, paid_n = [], 0.0, 0.0, 0, 0
    for L in leases:
        due = L["rent"] if L["rent"] is not None else opts["rent"]
        if L["paid"] is not None:
            paid = L["paid"]
        elif L["status_kind"] == "paid":
            paid = due
        elif opts.get("no_pay_col"):
            paid = due
        else:
            paid = 0.0
        owed = q2(max(due - paid, 0))
        over = q2(max(paid - due, 0))
        if L["start"] and L["end"] and base < L["start"]:
            period = "未开始"
        elif L["end"] and base > L["end"]:
            period = "已到期"
        else:
            period = "在租"
        L.update({"due": q2(due), "paid": q2(paid), "owed": owed, "over": over, "period": period})
        due_s += due
        paid_s += paid
        if owed > 0:
            unpaid_n += 1
        else:
            paid_n += 1
        rows.append(L)
    return {"rows": rows, "due": q2(due_s), "paid": q2(paid_s),
            "owed": q2(max(due_s - paid_s, 0)), "unpaid_n": unpaid_n, "paid_n": paid_n,
            "n": len(leases)}


def lease_for(leases_by_plate, plate_n, day):
    for L in leases_by_plate.get(plate_n, []):
        if L["start"] and day < L["start"]:
            continue
        if L["end"] and day > L["end"]:
            continue
        return L
    return None


def analyze(spots_in, recs_in, leases_in, opts, base):
    probs = []
    far = datetime.combine(base + timedelta(days=3650), time(0, 0))
    end_of_day = datetime.combine(base, time(23, 59))

    def add(lv, who, row, what, fix, amt=None):
        probs.append((lv, who, row, what, fix, amt))

    # ---- 车位表：去重 ----
    spots, seen_no = [], {}
    for s in spots_in:
        if not s["no"]:
            add("✘", "（没写车位号）", s["row"], "车位表有一行没写车位编号",
                "一个车位一行，补上编号；没有编号的没法算占用率", None)
            continue
        if s["no"] in seen_no:
            add("✘", s["no"], s["row"], f"车位编号「{s['no']}」重复（第 {seen_no[s['no']]} 行也有）",
                "一个车位一行，重复的删掉或改成正确编号；重复的只算一次，占用率才不会虚高", None)
            continue
        seen_no[s["no"]] = s["row"]
        spots.append(s)
    occ = occupancy(spots)

    for s in spots:
        if s["status"] and status_kind(s["status"]) == "?" and not s["plate"]:
            add("⚠", s["no"], s["row"], f"车位状态「{s['status']}」认不出",
                "状态写：占用 / 空闲 / 维修（或留空，按有没有绑定车牌判断）", None)
        if s["status"] and status_kind(s["status"]) == "free" and s["plate"]:
            add("⚠", s["no"], s["row"], f"状态写「{s['status']}」，却绑着车牌 {s['plate']}",
                "有车牌就算占用：把状态改成占用，或把车牌清空", None)
        if s["tk"] == "other":
            add("·", s["no"], s["row"], f"车位类型「{s['type'] or '空'}」不是固定也不是临停",
                "类型写「固定」或「临停」；不写的按「其他」算，只计入总数", None)

    # ---- 月租名单 ----
    leases_by_plate = {}
    seen_lease = {}
    for L in leases_in:
        for role, raw in L["bad"]:
            add("✘", L["plate"] or "（没写车牌）", L["row"],
                f"「{ROLE_NAME['mon'][role]}」认不出日期：{raw}",
                "改成 2026-12-01 这样（或 Excel 日期格式、2026年12月1日、20261201）", None)
        if not L["plate"]:
            add("✘", "（没写车牌）", L["row"], "月租名单没写车牌",
                "补上车牌：和停车记录对车牌全靠它，没有车牌算不出谁该免费", None)
            continue
        if L["start"] and L["end"] and L["end"] < L["start"]:
            add("✘", L["plate"], L["row"],
                f"月租截止日 {fmt_d(L['end'])} 早于起始日 {fmt_d(L['start'])}",
                "日期倒挂了：多半是年份写错，改对之后租期和免停才算得准", None)
        key = (norm_plate(L["plate"]), L["start"], L["end"])
        if key in seen_lease:
            add("⚠", L["plate"], L["row"],
                f"同一车牌同一租期登记了两次（第 {seen_lease[key]} 行也有）",
                "一个月租只留一行；重复的会让月租应收多算一份", L["rent"])
        else:
            seen_lease[key] = L["row"]
        leases_by_plate.setdefault(norm_plate(L["plate"]), []).append(L)
    mon = monthly_sum(leases_in, opts, base)

    # ---- 停车记录 ----
    recs = []
    for r in recs_in:
        r["plate_n"] = norm_plate(r["plate"])
        r["type_kind"] = rec_type(r["type_raw"])
        day = (r["in"] or datetime.combine(base, time(0, 0))).date()
        lease = lease_for(leases_by_plate, r["plate_n"], day) if r["plate_n"] else None
        if r["type_kind"] == "":
            r["type_kind"] = "month" if lease else "temp"
            r["type_inferred"] = True
        elif r["type_kind"] == "?":
            r["type_kind"] = "temp"
        r["kind"] = r["type_kind"]
        r["lease"] = lease
        r["flags"] = []
        r["minutes"] = None
        r["due"] = None
        r["paid"] = None
        r["owed"] = None
        r["over"] = None
        r["estimate"] = None
        r["paid_inferred"] = False
        r["state"] = ""

        if not r["plate"]:
            add("✘", "（没写车牌）", r["row"], "停车记录没写车牌", "补上车牌，不然对不上月租名单、也查不出重复记录", None)
        for role, raw in r["bad"]:
            add("✘", r["plate"] or "（没写车牌）", r["row"],
                f"「{ROLE_NAME['rec'][role]}」认不出日期时间：{raw}",
                "写成 2026-12-05 10:00 这样（或 Excel 日期时间格式）；只有日期没有时间的按 00:00 算", None)
        if r["type_raw"] and rec_type(r["type_raw"]) == "?":
            add("⚠", r["plate"], r["row"], f"停车类型「{r['type_raw']}」认不出，按临停算",
                "类型写：临停 / 月租（固定、内部、职工也认）；月租车不该按小时收费", None)
        if r["in"] is None:
            r["state"] = "日期认不出"
            recs.append(r)
            continue

        if r["out"] is not None and r["out"] < r["in"]:
            r["minutes"] = None
            r["due"] = None
            r["state"] = "时间倒挂"
            add("✘", r["plate"], r["row"],
                f"出场时间 {fmt_dt(r['out'])} 早于入场时间 {fmt_dt(r['in'])}",
                "出场不可能早于入场：确认是不是日期写错；这一条不计费，改对再跑", None)
        elif r["out"] is not None:
            secs = (r["out"] - r["in"]).total_seconds()
            r["minutes"] = int(math.ceil(secs / 60.0)) if secs > 0 else 0
            r["due"] = park_fee(r["minutes"], opts["price"], opts["cap"], opts["free"]) \
                if r["kind"] == "temp" else 0.0
            r["state"] = "免费" if (r["kind"] == "temp" and r["due"] == 0) else "已结算"
        else:
            secs = max((end_of_day - r["in"]).total_seconds(), 0)
            r["minutes"] = int(math.ceil(secs / 60.0))
            r["due"] = None
            r["state"] = "在停"
            r["estimate"] = park_fee(r["minutes"], opts["price"], opts["cap"], opts["free"]) \
                if r["kind"] == "temp" else 0.0
            hours = r["minutes"] / 60.0
            if hours >= OVER_H:
                r["state"] = "超时未出场"
                add("✘", r["plate"], r["row"],
                    f"超时未出场：入场 {fmt_dt(r['in'])}，到现在 {hours:.0f} 小时还没出场（超过 {OVER_H} 小时）",
                    "先到场确认车还在不在：在场就补录缴费，不在就是漏录出场——这条不结清，占用率和收费都对不上",
                    r.get("estimate"))

        # 月租车牌按临停收费
        if r["kind"] == "temp" and lease is not None:
            r["flags"].append("月租车按临停计费")
            add("✘", r["plate"], r["row"],
                f"车牌在月租名单里（{fmt_d(lease['start'])} 至 {fmt_d(lease['end'])}），却按临停计费"
                + (f" {money(r['due'])} 元" if r["due"] else ""),
                "月租车应按 0 元放行：确认是误收还是第二辆车；误收的把钱退掉或冲抵下月月租",
                r["due"])
        if r["kind"] == "month" and r["fee_paid"] and r["fee_paid"] > 0:
            r["flags"].append("月租车又收了临停费")
            add("⚠", r["plate"], r["row"], f"类型是月租，却又收了 {money(r['fee_paid'])} 元",
                "核对是不是访客临停；是月租车的退款或改类型", r["fee_paid"])

        # 缴费
        if r["out"] is not None and r["due"] is not None:
            paid = r["fee_paid"]
            if paid is None:
                if not opts["has_fee"] and not opts["has_pay"]:
                    paid = r["due"]
                    r["paid_inferred"] = True
                elif opts["has_pay"] and pay_kind(r["pay_raw"]) == "paid":
                    paid = r["due"]
                else:
                    paid = 0.0
            r["paid"] = q2(paid)
            r["owed"] = q2(max(r["due"] - paid, 0))
            r["over"] = q2(max(paid - r["due"], 0))
            if r["paid_inferred"]:
                r["flags"].append("没有实缴列，按应收=实收")
            elif r["owed"] > 0:
                r["flags"].append(f"欠费 {money(r['owed'])}")
                add("⚠", r["plate"], r["row"],
                    f"应收 {money(r['due'])} 元，实缴 {money(r['paid'])} 元，差 {money(r['owed'])} 元",
                    "核对是漏收、抹零还是按次卡结算；差的补收或改实缴数", r["owed"])
            elif r["over"] > 0:
                add("⚠", r["plate"], r["row"],
                    f"实缴 {money(r['paid'])} 元，比应收 {money(r['due'])} 元多 {money(r['over'])} 元",
                    "核对是不是多收、含了押金或跨天的钱", r["over"])
        recs.append(r)

    # 同一车牌同一时段两条记录
    by_plate = {}
    for r in recs:
        if r["plate_n"] and r["in"]:
            by_plate.setdefault(r["plate_n"], []).append(r)
    for p, lst in by_plate.items():
        lst.sort(key=lambda x: x["in"])
        for a, b in zip(lst, lst[1:]):
            a_out = a["out"] or far
            if b["in"] < a_out:
                for x in (a, b):
                    if not any("同一时段" in f for f in x["flags"]):
                        x["flags"].append("同一时段重复记录")
                add("✘", a["plate"], b["row"],
                    f"车牌 {a['plate']} 同一时段有两条记录（第 {a['row']} 行 "
                    f"{fmt_dt(a['in'])} 至 {fmt_dt(a['out']) if a['out'] else '未出场'}，第 {b['row']} 行 "
                    f"{fmt_dt(b['in'])} 至 {fmt_dt(b['out']) if b['out'] else '未出场'}）",
                    "一辆车同一时间只能停一个位：确认是不是录重了、换车没换车牌，重复的删掉一条再算钱",
                    None)

    # ---- 汇总 ----
    closed = [r for r in recs if r["kind"] == "temp" and r["out"] is not None and r["due"] is not None]
    open_ = [r for r in recs if r["kind"] == "temp" and r["out"] is None and r["in"]]
    mon_recs = [r for r in recs if r["kind"] == "month"]
    sums = {
        "temp_n": len(closed),
        "temp_due": q2(sum(r["due"] or 0 for r in closed)),
        "temp_paid": q2(sum(r["paid"] or 0 for r in closed)),
        "temp_owed": q2(sum(r["owed"] or 0 for r in closed)),
        "free_n": sum(1 for r in closed if (r["due"] or 0) == 0),
        "open_n": len(open_),
        "open_est": q2(sum(r.get("estimate") or 0 for r in open_)),
        "open_over": sum(1 for r in open_ if r["state"] == "超时未出场"),
        "month_rec_n": len(mon_recs),
    }
    sums["total_in"] = q2(sums["temp_paid"] + mon["paid"])

    order = {"✘": 0, "⚠": 1, "·": 2}
    probs.sort(key=lambda p: (order[p[0]], p[2]))
    return {"spots": spots, "occ": occ, "recs": recs, "leases": mon["rows"], "mon": mon,
            "sums": sums, "probs": probs, "opts": opts, "base": base}


# ---------- Excel ----------

HEAD_FILL = "DCE6F1"
RED = "FFC7CE"
YELLOW = "FFEB9C"
GREEN = "E2EFDA"
GREY = "EDEDED"


def _head(sh, row, head, widths, h1=None):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    if h1:
        c = sh.cell(row, 1, h1)
        c.font = Font(bold=True, size=13)
    for j, h in enumerate(head, 1):
        c = sh.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        sh.column_dimensions[get_column_letter(j)].width = w


def write_xlsx(out, res, opts, base, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    occ, mon, sums = res["occ"], res["mon"], res["sums"]
    recs, leases = res["recs"], res["leases"]

    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    lines = [
        f"单价 {opts['price']:g} 元/小时　不足 1 小时按 1 小时　{cap_txt(opts)}　"
        f"免费 {opts['free']:g} 分钟　基准日 {base.isoformat()}",
        f"临停已结算 {sums['temp_n']} 笔（免费 {sums['free_n']} 笔）：应收 {money(sums['temp_due'])} 元，"
        f"实收 {money(sums['temp_paid'])} 元，欠 {money(sums['temp_owed'])} 元",
        f"在停 {sums['open_n']} 辆（超 24 小时 {sums['open_over']} 辆），按基准日 23:59 估算 {money(sums['open_est'])} 元",
        f"月租 {mon['n']} 位：应收 {money(mon['due'])} 元，已收 {money(mon['paid'])} 元，"
        f"欠 {money(mon['owed'])} 元（{mon['unpaid_n']} 位）",
        f"车位 {occ['total']} 个：已占 {occ['occ']}，占用率 "
        + (f"{occ['rate'] * 100:.0f}%" if occ["rate"] is not None else "—")
        + f"；空置固定位 {len(occ['free_fixed'])} 个",
    ]
    lines += list(meta)
    for i, t in enumerate(lines, 1):
        ws.cell(i, 1, t)
    hrow = len(lines) + 2
    head = ["序号", "车牌", "车位", "类型", "入场时间", "出场时间", "时长", "计费小时",
            "应收(元)", "实缴(元)", "欠费(元)", "判定", "备注"]
    _head(ws, hrow, head, [6, 14, 10, 9, 17, 17, 12, 9, 10, 10, 10, 13, 30])
    ws.freeze_panes = ws.cell(hrow + 1, 3)

    for k, r in enumerate(recs, hrow + 1):
        hours = None
        if r["minutes"] is not None:
            hours = 0 if r["state"] == "免费" else math.ceil(r["minutes"] / 60.0)
        vals = [k - hrow, r["plate"], r["spot"], "月租" if r["kind"] == "month" else "临停",
                r["in"], r["out"], fmt_dur(r["minutes"]), hours,
                r["due"] if r["due"] is not None else (r.get("estimate") if r["state"] in ("在停", "超时未出场") else None),
                r["paid"], r["owed"], r["state"], "；".join(r["flags"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(k, j, v)
            if j in (5, 6):
                c.number_format = "yyyy-mm-dd hh:mm"
            elif j in (9, 10, 11):
                c.number_format = "#,##0.00"
        if r["state"] == "超时未出场":
            for j in (5, 12):
                ws.cell(k, j).fill = PatternFill("solid", fgColor=RED)
        elif r["owed"]:
            ws.cell(k, 11).fill = PatternFill("solid", fgColor=YELLOW)
        if any("月租车按临停" in f for f in r["flags"]):
            ws.cell(k, 12).fill = PatternFill("solid", fgColor=RED)
        if r["kind"] == "month":
            for j in range(1, len(head) + 1):
                ws.cell(k, j).fill = PatternFill("solid", fgColor=GREEN)

    # 收费汇总
    sh = wb.create_sheet("收费汇总")
    sh["A1"] = "收费汇总"
    sh["A1"].font = Font(bold=True, size=13)
    sh["A2"] = (f"口径：临停按单价 {opts['price']:g} 元/小时，不足 1 小时按 1 小时，"
                f"{cap_txt(opts)}，免费 {opts['free']:g} 分钟")
    sh["A4"] = "一、按收费项目"
    sh["A4"].font = Font(bold=True)
    _head(sh, 5, ["项目", "笔数", "应收(元)", "实收(元)", "欠费(元)"], [26, 8, 12, 12, 12])
    items = [
        ["临停·已结算", sums["temp_n"], sums["temp_due"], sums["temp_paid"], sums["temp_owed"]],
        ["临停·在停（预估，未结账）", sums["open_n"], sums["open_est"], None, None],
        ["月租", mon["n"], mon["due"], mon["paid"], mon["owed"]],
        ["合计", sums["temp_n"] + mon["n"], q2(sums["temp_due"] + mon["due"]),
         q2(sums["temp_paid"] + mon["paid"]), q2(sums["temp_owed"] + mon["owed"])],
    ]
    for i, row in enumerate(items, 6):
        for j, v in enumerate(row, 1):
            c = sh.cell(i, j, v)
            if j in (3, 4, 5):
                c.number_format = "#,##0.00"
        if row[0] == "合计":
            for j in range(1, 6):
                sh.cell(i, j).font = Font(bold=True)

    row0 = 6 + len(items) + 2
    sh.cell(row0, 1, "二、按日期（临停按入场日期归集）").font = Font(bold=True)
    _head(sh, row0 + 1, ["日期", "临停笔数", "临停应收", "临停实收", "临停欠费",
                         "月租车进场", "当日实收合计"],
          [12, 10, 12, 12, 12, 12, 13])
    by_day = {}
    for r in recs:
        if not r["in"]:
            continue
        d = r["in"].date()
        v = by_day.setdefault(d, {"n": 0, "due": 0.0, "paid": 0.0, "owed": 0.0, "mon": 0})
        if r["kind"] == "month":
            v["mon"] += 1
        elif r["due"] is not None:
            v["n"] += 1
            v["due"] += r["due"] or 0
            v["paid"] += r["paid"] or 0
            v["owed"] += r["owed"] or 0
    rr = row0 + 2
    for d in sorted(by_day):
        v = by_day[d]
        vals = [d, v["n"], q2(v["due"]), q2(v["paid"]), q2(v["owed"]), v["mon"], q2(v["paid"])]
        for j, x in enumerate(vals, 1):
            c = sh.cell(rr, j, x)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            elif j >= 3:
                c.number_format = "#,##0.00"
        rr += 1
    if not by_day:
        sh.cell(rr, 1, "—")

    # 车位占用
    sh = wb.create_sheet("车位占用")
    sh["A1"] = "车位占用（占用率 = 已占车位 ÷ 总车位）"
    sh["A1"].font = Font(bold=True, size=13)
    sh["A2"] = (f"总车位 {occ['total']}（固定 {occ['fixed']}、临停 {occ['temp']}、其他 {occ['other']}），"
                f"已占 {occ['occ']}，维修 {occ['repair']}，空置 {occ['free']}")
    _head(sh, 4, ["区域", "总车位", "固定", "临停", "其他", "已占", "空置", "维修",
                  "空置固定位", "占用率"], [14, 9, 8, 8, 8, 8, 8, 8, 11, 9])
    areas, order_ = {}, []
    for s in res["spots"]:
        a = s["area"] or "（没写区域）"
        if a not in areas:
            areas[a] = {"total": 0, "fixed": 0, "temp": 0, "other": 0, "occ": 0, "repair": 0,
                        "free_fixed": 0}
            order_.append(a)
        v = areas[a]
        v["total"] += 1
        v[s["tk"]] += 1
        if s["kind"] == "occ":
            v["occ"] += 1
        elif s["kind"] == "repair":
            v["repair"] += 1
        if s["tk"] == "fixed" and s["kind"] != "occ":
            v["free_fixed"] += 1
    ri = 5
    for a in order_:
        v = areas[a]
        vals = [a, v["total"], v["fixed"], v["temp"], v["other"], v["occ"],
                v["total"] - v["occ"] - v["repair"], v["repair"], v["free_fixed"],
                (v["occ"] / v["total"]) if v["total"] else None]
        for j, x in enumerate(vals, 1):
            c = sh.cell(ri, j, x)
            if j == 10:
                c.number_format = "0%"
        ri += 1
    vals = ["合计", occ["total"], occ["fixed"], occ["temp"], occ["other"], occ["occ"],
            occ["free"], occ["repair"], len(occ["free_fixed"]), occ["rate"]]
    for j, x in enumerate(vals, 1):
        c = sh.cell(ri, j, x)
        c.font = Font(bold=True)
        if j == 10:
            c.number_format = "0%"

    # 月租台账
    sh = wb.create_sheet("月租台账")
    sh["A1"] = "月租台账"
    sh["A1"].font = Font(bold=True, size=13)
    sh["A2"] = (f"{mon['n']} 位：应收 {money(mon['due'])} 元，已收 {money(mon['paid'])} 元，"
                f"欠 {money(mon['owed'])} 元（{mon['unpaid_n']} 位欠费）")
    _head(sh, 4, ["车牌", "车位", "车主", "起始日", "截止日", "月租(元)", "缴费状态",
                  "应收(元)", "已收(元)", "欠费(元)", "租期"], [14, 10, 10, 12, 12, 10, 10, 10, 10, 10, 9])
    ri = 5
    for L in leases:
        vals = [L["plate"], L["spot"], L["name"], L["start"], L["end"], L["rent"],
                L["status_raw"] or ("已缴" if L["owed"] == 0 else "未缴"),
                L["due"], L["paid"], L["owed"], L["period"]]
        for j, x in enumerate(vals, 1):
            c = sh.cell(ri, j, x)
            if j in (4, 5):
                c.number_format = "yyyy-mm-dd"
            elif j in (6, 8, 9, 10):
                c.number_format = "#,##0.00"
        if L["owed"] > 0:
            sh.cell(ri, 10).fill = PatternFill("solid", fgColor=YELLOW)
        if L["period"] != "在租":
            for j in range(1, 12):
                sh.cell(ri, j).fill = PatternFill("solid", fgColor=GREY)
        ri += 1
    if not leases:
        sh.cell(5, 1, "—")
        sh.cell(5, 2, "没有月租名单")

    # 空置固定位
    sh = wb.create_sheet("空置固定位")
    sh["A1"] = f"空置固定位（{len(occ['free_fixed'])} 个）"
    sh["A1"].font = Font(bold=True, size=13)
    sh["A2"] = "固定车位却没绑车牌、状态也不是占用：要么该分配出去，要么从固定改成临停"
    _head(sh, 4, ["车位号", "区域", "状态", "使用人", "说明"], [12, 12, 12, 14, 40])
    ri = 5
    for s in occ["free_fixed"]:
        note = "状态写维修/停用，先别分配" if s["kind"] == "repair" else "可以分配给下一个排队的人"
        vals = [s["no"], s["area"], s["status"] or "空闲", s["owner"], note]
        for j, x in enumerate(vals, 1):
            sh.cell(ri, j, x)
        ri += 1
    if not occ["free_fixed"]:
        sh.cell(5, 1, "—")
        sh.cell(5, 2, "没有空置的固定车位")

    # 异常清单
    sh = wb.create_sheet("异常清单")
    sh["A1"] = "异常清单"
    sh["A1"].font = Font(bold=True, size=13)
    sh["A2"] = "✘ 必须改（钱和占用率会算错）；⚠ 要核对；· 提前知道"
    _head(sh, 4, ["等级", "对象", "行号", "问题", "怎么改", "涉及金额(元)"], [6, 16, 7, 52, 46, 12])
    ri = 5
    for lv, who, rn, what, fix, amt in res["probs"]:
        vals = [lv, who, rn, what, fix, amt]
        for j, x in enumerate(vals, 1):
            c = sh.cell(ri, j, x)
            if j == 6:
                c.number_format = "#,##0.00"
        if lv == "✘":
            sh.cell(ri, 1).fill = PatternFill("solid", fgColor=RED)
        elif lv == "⚠":
            sh.cell(ri, 1).fill = PatternFill("solid", fgColor=YELLOW)
        ri += 1
    if ri == 5:
        sh.cell(5, 1, "—")
        sh.cell(5, 2, "没有发现异常")

    wb.save(str(out))


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
        return d
    return date.today()


def opts_from(a):
    def num(name, default, label):
        v = getattr(a, name, None)
        if v is None:
            return default
        if v < 0:
            raise hk.UserError(f"{label}不能是负数")
        return float(v)

    return {"price": num("price", PRICE, "单价"), "cap": num("cap", CAP, "日封顶"),
            "free": num("free", FREE, "免费时长"), "rent": num("rent", RENT, "月租")}


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = read_sheets(f, None)
    want = {"spot", "rec", "mon"}

    # 指定了 --sheet：只在指定的那张表里找停车记录
    rec_fixed = None
    if getattr(a, "sheet", None):
        names = [n for n, _ in sheets]
        if a.sheet not in names:
            raise hk.UserError(f"没有叫「{a.sheet}」的表；这个文件里有：{'、'.join(names)}")
        rows = dict(sheets)[a.sheet]
        hrow, cols = find_header(rows, REC_ALIASES, REC_ORDER)
        if hrow is None or not kind_ok("rec", cols):
            raise hk.UserError(f"「{a.sheet}」这张表不像停车记录：表头至少要有 车牌 和 入场时间")
        rec_fixed = (a.sheet, rows, hrow, cols)
        sheets = [(n, r) for n, r in sheets if n != a.sheet]

    got = pick_kinds(sheets, want)
    if rec_fixed:
        got["rec"] = rec_fixed
    if "rec" not in got:
        raise hk.UserError("没认出停车记录：表头至少要有 车牌 和 入场时间 两列，表头放在前几行，别合并单元格")

    spots, recs, leases = [], [], []
    if "spot" in got:
        name, rows, hrow, cols = got["spot"]
        spots = parse_spots(rows, hrow, cols)
    if "mon" in got:
        name, rows, hrow, cols = got["mon"]
        leases = parse_mon(rows, hrow, cols)
    name, rows, hrow, cols = got["rec"]
    recs = parse_recs(rows, hrow, cols)
    if not recs:
        raise hk.UserError("停车记录的表头认出来了，但一条记录也没读到：检查是不是从表头下面就开始空着")

    # 单独的文件
    if getattr(a, "spots", None):
        sf = hk.need_file(a.spots, ".xlsx", ".xlsm", ".csv", ".xls")
        sg = pick_kinds(read_sheets(sf, None), {"spot"})
        if "spot" not in sg:
            raise hk.UserError("--spots 这个文件里没认出兵位表：表头要有 车位编号 和 类型/状态")
        nm, rws, hr, cl = sg["spot"]
        spots = parse_spots(rws, hr, cl)
        got["spot"] = (f"{sf.name} · {nm}", rws, hr, cl)
    if getattr(a, "monthly", None):
        mf = hk.need_file(a.monthly, ".xlsx", ".xlsm", ".csv", ".xls")
        mg = pick_kinds(read_sheets(mf, None), {"mon"})
        if "mon" not in mg:
            raise hk.UserError("--monthly 这个文件里没认出月租名单：表头要有 车牌 和 月租/起始日")
        nm, rws, hr, cl = mg["mon"]
        leases = parse_mon(rws, hr, cl)
        got["mon"] = (f"{mf.name} · {nm}", rws, hr, cl)

    opts = opts_from(a)
    opts["has_fee"] = "fee" in cols
    opts["has_pay"] = "pay" in cols
    if "mon" in got:
        _, _, _, mcols = got["mon"]
        opts["no_pay_col"] = not ("paid" in mcols or "status" in mcols)
    else:
        opts["no_pay_col"] = True

    base = base_date(a)
    res = analyze(spots, recs, leases, opts, base)
    res["got"] = got
    res["cols"] = cols
    return f, res


def cmd_park(a):
    f, res = load(a)
    out_dir = Path(a.out_dir).expanduser() if getattr(a, "out_dir", None) else Path.cwd()
    xls = hk.new_path(out_dir / "停车场台账.xlsx")
    opts, occ, mon, sums, base = res["opts"], res["occ"], res["mon"], res["sums"], res["base"]
    got = res["got"]

    srcs = [f"{KIND_NAME[k]}「{got[k][0]}」" for k in ("spot", "rec", "mon") if k in got]
    meta = [f"数据来源：{f.name}（{'、'.join(srcs)}）；按 {base.isoformat()} 算，表改过之后要重新跑。"]
    if "spot" not in got:
        meta.append("没有车位表：占用率和空置固定位算不出来，只有收费和异常。")
    if "mon" not in got:
        meta.append("没有月租名单：月租应收和「月租车按临停计费」查不了。")
    write_xlsx(xls, res, opts, base, meta)

    bad = [p for p in res["probs"] if p[0] == "✘"]
    warn = [p for p in res["probs"] if p[0] == "⚠"]
    info = [p for p in res["probs"] if p[0] == "·"]

    cnt = {"spot": f"{len(res['spots'])} 个车位", "rec": f"{len(res['recs'])} 条",
           "mon": f"{len(res['leases'])} 位"}
    print(f"读表：{f.name}　" + "、".join(
        f"{KIND_NAME[k]}「{got[k][0]}」（{cnt[k]}）" for k in ("spot", "rec", "mon") if k in got))
    print(f"基准日 {base.isoformat()}　认出停车记录 {len(res['cols'])} 列："
          + "、".join(ROLE_NAME["rec"][r] for r in REC_ORDER if r in res["cols"]))

    print(f"\n一、车位与占用：总 {occ['total']} 个（固定 {occ['fixed']}、临停 {occ['temp']}"
          + (f"、其他 {occ['other']}" if occ["other"] else "") + f"），已占 {occ['occ']}，维修 {occ['repair']}，"
          + ("占用率 " + f"{occ['rate'] * 100:.0f}%" if occ["rate"] is not None else "占用率算不出来（没有车位表）"))
    if occ["free_fixed"]:
        names = "、".join(s["no"] for s in occ["free_fixed"][:8])
        print(f"    空置固定位 {len(occ['free_fixed'])} 个：{names}"
              + ("…" if len(occ["free_fixed"]) > 8 else "") + "（见「空置固定位」表）")
    if "spot" in got and sums["open_n"] and occ["temp"] and sums["open_n"] > occ["temp"]:
        print(f"    ⚠ 在停 {sums['open_n']} 辆，比临停车位 {occ['temp']} 个还多：车位表跟上面对不上，先核一下")

    print(f"\n二、临停收费（单价 {opts['price']:g} 元/小时，不足 1 小时按 1 小时，"
          f"{cap_txt(opts)}，免费 {opts['free']:g} 分钟）")
    print(f"    已结算 {sums['temp_n']} 笔（其中免费 {sums['free_n']} 笔）：应收 {money(sums['temp_due'])} 元，"
          f"实收 {money(sums['temp_paid'])} 元，欠 {money(sums['temp_owed'])} 元")
    print(f"    在停 {sums['open_n']} 辆，按基准日 23:59 估 {money(sums['open_est'])} 元"
          + (f"；其中超 {OVER_H} 小时 {sums['open_over']} 辆，先去确认车还在不在" if sums["open_over"] else ""))

    print(f"\n三、月租：{mon['n']} 位 × {opts['rent']:g} 元 = {money(mon['due'])} 元；"
          f"已收 {money(mon['paid'])} 元（{mon['paid_n']} 位），欠 {money(mon['owed'])} 元（{mon['unpaid_n']} 位）")
    if mon["unpaid_n"]:
        owe = sorted([L for L in res["leases"] if L["owed"] > 0], key=lambda x: -x["owed"])
        print("    欠费：" + "、".join(f"{L['plate']}（{L['spot'] or '—'}）{money(L['owed'])} 元"
                                      for L in owe[:6]) + ("…" if len(owe) > 6 else ""))

    print(f"\n四、异常：✘ {len(bad)} 条、⚠ {len(warn)} 条、· {len(info)} 条")
    show = (bad + warn)[:8]
    if show:
        for lv, who, rn, what, fix, amt in show:
            print(f"  {lv} {who}（第 {rn} 行）{what}")
    elif not info:
        print("  没有发现异常。")

    print("\n已生成：")
    print(f"  {xls}")
    print("    6 张表：明细（一条记录一行，超时未出场和月租车按临停收费标红）、收费汇总、"
          "车位占用、月租台账、空置固定位、异常清单")
    print("\n口径：临停费用 = 分钟数向上取整到小时 × 单价，跨天按「占用天数 × 日封顶」封顶（不封顶时只按小时）；"
          "免费时长内 0 元；在停的记录算到基准日 23:59，只估不收。")
    return 0


def cmd_check(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    _, res = load(a)
    bad = [p for p in res["probs"] if p[0] == "✘"]
    warn = [p for p in res["probs"] if p[0] == "⚠"]
    info = [p for p in res["probs"] if p[0] == "·"]
    got = res["got"]

    print(f"停车场数据检查：{f.name}　基准日 {res['base'].isoformat()}")
    print("读到的表：" + "、".join(f"{KIND_NAME[k]}「{got[k][0]}」" for k in ("spot", "rec", "mon") if k in got))
    if "spot" not in got:
        print("  ⚠ 没有车位表：占用率算不出来（表头要有 车位编号 和 类型/状态）")
    if "mon" not in got:
        print("  ⚠ 没有月租名单：月租应收、月租车按临停计费都查不了")
    print()

    def dump(items, tag, head):
        if not items:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items)}）")
        for i, (lv, who, rn, what, fix, amt) in enumerate(items, 1):
            print(f"  {i}. {who}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话费用、占用率和月租都会算错")
    print()
    dump(warn, "⚠", "留意：钱和记录对不上，先核再收")
    print()
    dump(info, "·", "看情况：车位类型、空置位")
    print(f"\n合计：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")

    ok, lines = selftest()
    print(f"\n内置自检：{sum(1 for x in lines if x[0])}/{len(lines)} 通过")
    for good, text in lines:
        if not good:
            print(f"  ✘ {text}")
    if bad or not ok:
        print("先把 ✘ 和自检失败处理掉，再跑 park；不然收费和占用率不可信。")
        return 2
    print("✘ 没有，自检全过；可以跑 park 出台账。")
    return 0


# ---------- 内置自检 ----------

def _spot(no, area, typ, status, plate="", row=0):
    return {"row": row, "no": no, "area": area, "type": typ, "status": status,
            "plate": plate, "owner": ""}


def _rec(plate, tin, tout, typ="临停", spot="", fee=None, row=0):
    return {"row": row, "plate": plate, "spot": spot, "type_raw": typ, "note": "",
            "in": tin, "out": tout, "fee_paid": fee, "pay_raw": "", "bad": []}


def _lease(plate, spot, start, end, rent=300.0, status="已缴", paid=None, row=0):
    return {"row": row, "plate": plate, "spot": spot, "name": "", "start": start, "end": end,
            "rent": rent, "paid": paid, "status_raw": status, "status_kind": pay_kind(status),
            "bad": []}


def _opts(**kw):
    o = {"price": PRICE, "cap": CAP, "free": FREE, "rent": RENT, "has_fee": True,
         "has_pay": True, "no_pay_col": False}
    o.update(kw)
    return o


def _k(fn):
    try:
        return fn(), None
    except Exception as e:  # noqa: BLE001
        return None, f"{type(e).__name__}: {e}"


def selftest():
    out = []

    def chk(name, got, want):
        ok = got == want
        out.append((ok, f"{name}：得到 {got!r}，应为 {want!r}"))
        return ok

    base = date(2026, 12, 6)

    def at(day, hh, mm=0):
        return datetime.combine(base + timedelta(days=day), time(hh, mm))

    # 一、临停计费（单价 5 元/小时、日封顶 30 元、免费 15 分钟）
    chk("入场 10:00 出场 12:10 → 2 小时 10 分按 3 小时 = 15 元", park_fee(130), 15.0)
    chk("入场 10:00 出场 10:10 → 10 分钟免费 = 0 元", park_fee(10), 0.0)
    chk("入场 08:00 出场 20:00 → 12 小时 60 元封顶 = 30 元", park_fee(720), 30.0)
    chk("整 15 分钟仍免费", park_fee(15), 0.0)
    chk("16 分钟按 1 小时 = 5 元", park_fee(16), 5.0)
    chk("25 小时 = 2 天封顶 60 元", park_fee(25 * 60), 60.0)

    # 二、月租：10 位 × 300 = 3000，已收 8 位 = 2400，欠 600
    ls = [_lease(f"京A·3100{i}", f"A-0{i}", date(2026, 12, 1), date(2026, 12, 31),
                 status=("已缴" if i <= 8 else "未缴")) for i in range(1, 11)]
    mon = monthly_sum(ls, _opts(), base)
    chk("月租 10 位 × 300 元 = 3000 元", mon["due"], 3000.0)
    chk("已收 8 位 = 2400 元", mon["paid"], 2400.0)
    chk("欠 2 位 = 600 元", mon["owed"], 600.0)

    # 三、占用率：100 个车位、固定 70 已分配、临停 30 占 20 → 90%
    spots = ([_spot(f"A-{i:02d}", "A 区", "固定", "占用", f"京A·2{i:04d}") for i in range(1, 71)]
             + [_spot(f"C-{i:02d}", "C 区", "临停", "占用" if i <= 20 else "空闲") for i in range(1, 31)])
    occ = occupancy(spots)
    chk("100 个车位已占 90 个", occ["occ"], 90)
    chk("占用率 90%", round(occ["rate"], 4), 0.9)
    chk("固定 70、临停 30", (occ["fixed"], occ["temp"]), (70, 30))
    chk("固定位没有空置的", len(occ["free_fixed"]), 0)

    # 四、固定位未分配 → 单列
    spots2 = [_spot("A-01", "A 区", "固定", "占用", "京A·20001"),
              _spot("A-02", "A 区", "固定", "空闲"),
              _spot("C-01", "C 区", "临停", "空闲")]
    chk("固定未分配进空置清单", [s["no"] for s in occupancy(spots2)["free_fixed"]], ["A-02"])

    # 五、超时未出场：无出场且超过 24 小时
    r = analyze(spots2, [_rec("京B·10001", at(-3, 8), None)], [], _opts(), base)
    chk("入场 3 天没出场 → 标超时未出场", any("超时未出场" in p[3] for p in r["probs"]), True)
    chk("超时未出场判定写在记录上",
        [x["state"] for x in r["recs"]], ["超时未出场"])
    r0 = analyze(spots2, [_rec("京B·10002", at(0, 9), None)], [], _opts(), base)
    chk("当天入场未出场不算超时", r0["recs"][0]["state"], "在停")

    # 六、月租车牌按临停收费
    lease = [_lease("京A·31001", "A-01", date(2026, 12, 1), date(2026, 12, 31))]
    r = analyze(spots2, [_rec("京A·31001", at(0, 9), at(0, 11), "临停", "C-01")], lease, _opts(), base)
    chk("月租车按临停 2 小时收费 10 元", r["recs"][0]["due"], 10.0)
    chk("月租车牌按临停 → 报 ✘", any(p[0] == "✘" and "月租名单" in p[3] for p in r["probs"]), True)

    # 七、同一车牌同一时段两条记录
    r = analyze(spots2, [_rec("京B·10003", at(0, 9), at(0, 12), "临停", "C-01", 15),
                         _rec("京B·10003", at(0, 11), at(0, 13), "临停", "C-02", 10)],
                [], _opts(), base)
    chk("同一车牌时段重叠 → 报 ✘", any(p[0] == "✘" and "同一时段" in p[3] for p in r["probs"]), True)
    r = analyze(spots2, [_rec("京B·10004", at(0, 9), at(0, 10), "临停", "C-01"),
                         _rec("京B·10004", at(0, 10), at(0, 12), "临停", "C-02")], [], _opts(), base)
    chk("接续的两条记录不算重复", any("同一时段" in p[3] for p in r["probs"]), False)

    # 八、出场早于入场
    r = analyze(spots2, [_rec("京B·10005", at(0, 14), at(0, 13), "临停", "C-01")], [], _opts(), base)
    chk("出场早于入场 → 报 ✘", any(p[0] == "✘" and "早于入场" in p[3] for p in r["probs"]), True)
    chk("时间倒挂的记录不计费", r["recs"][0]["due"], None)

    # 九、车位号重复只算一次
    dup = spots2 + [_spot("A-01", "A 区", "固定", "占用", "京A·20001")]
    r = analyze(dup, [_rec("京B·10006", at(0, 9), at(0, 10), "临停", "C-01")], [], _opts(), base)
    chk("车位号重复只算一个车位", r["occ"]["total"], 3)
    chk("车位号重复有提示", any("重复" in p[3] and "车位编号" in p[3] for p in r["probs"]), True)

    # 十、月租截止早于起始
    r = analyze(spots2, [_rec("京B·10007", at(0, 9), at(0, 10), "临停", "C-01")],
                [_lease("京A·31002", "A-01", date(2026, 12, 31), date(2026, 12, 1))], _opts(), base)
    chk("月租日期倒挂 → 报 ✘", any(p[0] == "✘" and "早于起始日" in p[3] for p in r["probs"]), True)

    return all(x[0] for x in out), out


def cmd_selftest(a):
    ok, lines = selftest()
    print("停车场台账内置自检（用代码里的小例子逐项断言，不读文件）")
    for good, text in lines:
        print(("  ✔ " if good else "  ✘ ") + text)
    print(f"\n{sum(1 for x in lines if x[0])}/{len(lines)} 通过")
    return 0 if ok else 2


# ---------- 示例数据 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    base = base_date(a)

    def at(day, hh, mm=0):
        return datetime.combine(base + timedelta(days=day), time(hh, mm))

    tenants = [("京A·31001", "张建华", "A-01"), ("京A·31002", "李秀兰", "A-02"),
               ("京A·31003", "王建国", "A-03"), ("京A·31004", "刘桂芳", "A-04"),
               ("京A·31005", "陈志强", "A-05"), ("京A·31006", "杨淑珍", "A-06"),
               ("京A·31007", "赵德明", "A-07"), ("京A·31008", "黄丽华", "A-08"),
               ("京A·31009", "周国平", "A-09"), ("京A·31010", "吴美玲", "A-10")]

    spots = []
    for i in range(1, 25):
        spots.append((f"A-{i:02d}", "A 区", "固定", "", ""))
    for i in range(1, 21):
        spots.append((f"B-{i:02d}", "B 区", "固定", "", ""))
    for i in range(1, 17):
        spots.append((f"C-{i:02d}", "C 区", "临停", "", ""))

    spot_rows = []
    for no, area, typ, _, _ in spots:
        spot_rows.append([no, area, typ, "", ""])
    # 月租 10 位占 A-01～A-10
    for plate, name, no in tenants:
        for r in spot_rows:
            if r[0] == no:
                r[2] = "固定"
                r[3] = "占用"
                r[4] = f"{name}（{plate}）"
    # 单位内部车 32 台占 A-11～A-24、B-01～B-18
    inner = [f"A-{i:02d}" for i in range(11, 25)] + [f"B-{i:02d}" for i in range(1, 19)]
    for k, no in enumerate(inner, 1):
        for r in spot_rows:
            if r[0] == no:
                r[2] = "固定"
                r[3] = "占用"
                r[4] = f"单位内部（京A·2{k:04d}）"
    # 临停区 C-01～C-12 占用
    for i in range(1, 13):
        for r in spot_rows:
            if r[0] == f"C-{i:02d}":
                r[3] = "占用"
    for i in range(13, 17):
        for r in spot_rows:
            if r[0] == f"C-{i:02d}":
                r[3] = "空闲"
    # 故意：车位号重复一行（A-24 又出现一次）
    spot_rows.append(["A-24", "A 区", "固定", "占用", "单位内部（京A·2024）"])

    # 停车记录：车牌、车位、类型、入场、出场、实缴
    recs = [
        ("京B·10201", "C-01", "临停", at(0, 10, 0), at(0, 12, 10), 15),   # 2 小时 10 分 → 15 元
        ("京B·10202", "C-02", "临停", at(0, 10, 0), at(0, 10, 10), 0),    # 免费
        ("京B·10203", "C-03", "临停", at(0, 8, 0), at(0, 20, 0), 30),     # 12 小时 → 封顶 30
        ("京B·10204", "C-04", "临停", at(-1, 9, 0), at(-1, 11, 30), 15),
        ("京B·10205", "C-05", "临停", at(-1, 14, 0), at(-1, 16, 45), 15),
        ("京B·10206", "C-06", "临停", at(-1, 19, 0), at(-1, 21, 20), 10),  # 应收 15 实缴 10 → 欠 5
        ("京B·10207", "C-07", "临停", at(-2, 7, 30), at(-2, 8, 10), 5),
        ("京B·10208", "C-08", "临停", at(-2, 12, 0), at(-2, 18, 30), 30),
        ("京B·10209", "C-09", "临停", at(-3, 9, 5), at(-3, 9, 15), 0),
        ("京B·10210", "C-10", "临停", at(-3, 13, 0), at(-3, 14, 0), 5),
        ("京B·10211", "C-11", "临停", at(-4, 8, 0), at(-4, 9, 20), 10),
        ("京B·10212", "C-12", "临停", at(-4, 18, 0), at(-4, 20, 30), 15),
        ("京B·10213", "C-13", "临停", at(-5, 10, 0), at(-5, 11, 0), 5),
        ("京B·10214", "C-14", "临停", at(-5, 15, 0), at(-5, 17, 0), 10),
        ("京B·10215", "C-15", "临停", at(-6, 9, 0), at(-6, 9, 40), 5),
        ("京B·10216", "C-16", "临停", at(-6, 11, 0), at(-6, 15, 0), 20),
        ("京B·10217", "C-01", "临停", at(-7, 8, 0), at(-7, 12, 0), 20),
        ("京B·10218", "C-02", "临停", at(-7, 17, 30), at(-7, 22, 0), 25),
        # 故意：月租车牌按临停计费
        ("京A·31003", "C-05", "临停", at(-7, 9, 0), at(-7, 10, 0), 5),
        # 故意：同一车牌同一时段两条记录
        ("京B·10221", "C-06", "临停", at(-8, 10, 0), at(-8, 12, 0), 10),
        ("京B·10221", "C-07", "临停", at(-8, 11, 0), at(-8, 13, 0), 10),
        # 故意：出场早于入场
        ("京B·10222", "C-08", "临停", at(-2, 14, 0), at(-2, 13, 0), 5),
        # 月租车正常进出（0 元）
        ("京A·31001", "A-01", "月租", at(0, 8, 20), at(0, 9, 5), 0),
        ("京A·31005", "A-05", "月租", at(-1, 18, 0), at(-1, 18, 40), 0),
        ("京A·31009", "A-09", "月租", at(-2, 7, 50), at(-2, 19, 10), 0),
        # 在停：C-01～C-12 上还停着的车（C-12 那辆停了两天多 → 超时未出场）
        ("京C·20001", "C-01", "临停", at(0, 8, 30), None, None),
        ("京C·20002", "C-02", "临停", at(0, 9, 15), None, None),
        ("京C·20003", "C-03", "临停", at(0, 10, 5), None, None),
        ("京C·20004", "C-04", "临停", at(0, 10, 40), None, None),
        ("京C·20005", "C-05", "临停", at(0, 11, 20), None, None),
        ("京C·20006", "C-06", "临停", at(0, 12, 10), None, None),
        ("京C·20007", "C-07", "临停", at(0, 13, 0), None, None),
        ("京C·20008", "C-08", "临停", at(0, 13, 45), None, None),
        ("京C·20009", "C-09", "临停", at(0, 14, 30), None, None),
        ("京C·20010", "C-10", "临停", at(0, 15, 10), None, None),
        ("京C·20011", "C-11", "临停", at(0, 15, 50), None, None),
        ("京C·20012", "C-12", "临停", at(-3, 8, 0), None, None),          # 超 24 小时
    ]

    lease_rows = []
    for i, (plate, name, no) in enumerate(tenants, 1):
        lease_rows.append([plate, no, name, base - timedelta(days=35), base + timedelta(days=25),
                           300, "已缴" if i <= 8 else "未缴", 300 if i <= 8 else 0])

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "停车场数据.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "停车场数据.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="DCE6F1")

    def sheet(title, h1, head, rows, widths, fmts=None, date_cols=()):
        sh = wb.create_sheet(title) if wb.sheetnames != ["Sheet"] else wb.active
        sh.title = title
        c = sh.cell(1, 1, h1)
        c.font = Font(bold=True, size=12)
        for j, h in enumerate(head, 1):
            c = sh.cell(2, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center")
        for i, r in enumerate(rows, 3):
            for j, v in enumerate(r, 1):
                c = sh.cell(i, j, v)
                if j in date_cols:
                    c.number_format = "yyyy-mm-dd" if isinstance(v, date) and not isinstance(v, datetime) \
                        else "yyyy-mm-dd hh:mm"
                elif fmts and j in fmts:
                    c.number_format = fmts[j]
        for j, w in enumerate(widths, 1):
            sh.column_dimensions[get_column_letter(j)].width = w
        return sh

    sheet("车位表", "示例车位表（60 个车位：A 区 24 固定、B 区 20 固定、C 区 16 临停；车牌是编的）",
          ["车位编号", "区域", "类型", "状态", "绑定车牌/使用人"],
          spot_rows, [12, 8, 8, 10, 28])

    sheet("停车记录", "示例停车记录（时间都按基准日前后编的，车牌是示例号牌）",
          ["车牌", "车位", "类型", "入场时间", "出场时间", "实缴金额"],
          [list(r) for r in recs], [14, 8, 8, 17, 17, 10], fmts={6: "#,##0.00"},
          date_cols=(4, 5))

    sheet("月租名单", "示例月租名单（10 位 × 300 元/月，8 位已缴、2 位未缴）",
          ["车牌", "车位", "车主", "起始日", "截止日", "月租", "缴费状态", "已缴金额"],
          [list(r) for r in lease_rows], [14, 8, 10, 12, 12, 8, 10, 10],
          fmts={6: "#,##0.00", 8: "#,##0.00"}, date_cols=(4, 5))

    wb.save(str(out))

    print(f"已存：{out}（三张表：车位表、停车记录、月租名单）")
    print(f"60 个车位（固定 44、临停 16）；停车记录 {len(recs)} 条；月租 10 位 × 300 元。")
    print("这份示例故意留了 6 处问题，用来试 check 能不能找出来：")
    print("  1. 京C·20012 入场 3 天了还没出场（超时未出场）")
    print("  2. 京A·31003 在月租名单里，却按临停收了 5 元")
    print("  3. 京B·10221 同一时段有两条记录（10:00–12:00 和 11:00–13:00）")
    print("  4. 京B·10222 出场时间早于入场时间")
    print("  5. 京B·10206 应收 15 元、实缴 10 元（欠 5 元）")
    print("  6. 车位表里 A-24 写了一行重复的（车位编号重复，只算一次）")
    print("\n另：京B·10201 停 2 小时 10 分收 15 元、京B·10202 停 10 分钟免费、"
          "京B·10203 停 12 小时封顶 30 元，都能在明细里对上。")
    print("\n接着跑：park 停车场数据.xlsx　和　check 停车场数据.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读车位表/停车记录/月租名单，能写台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("本技能不需要 Word、不需要联网。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="pl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("park", help="出停车场台账 Excel（明细、收费汇总、车位占用、月租、异常）")
    c.add_argument("file")
    c.add_argument("--sheet", help="停车记录在哪张工作表（默认整个工作簿自动认）")
    c.add_argument("--spots", help="车位表在另一个文件里时指定它")
    c.add_argument("--monthly", help="月租名单在另一个文件里时指定它")
    c.add_argument("--price", type=float, help="临停单价，元/小时（默认 5）")
    c.add_argument("--cap", type=float, help="日封顶，元（默认 30，填 0 表示不封顶）")
    c.add_argument("--free", type=float, help="免费时长，分钟（默认 15）")
    c.add_argument("--rent", type=float, help="月租默认金额，元/月（默认 300）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天），试数据时用")
    c = s.add_parser("check", help="查停车场数据 + 跑内置自检")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--spots")
    c.add_argument("--monthly")
    c.add_argument("--price", type=float)
    c.add_argument("--cap", type=float)
    c.add_argument("--free", type=float)
    c.add_argument("--rent", type=float)
    c.add_argument("--today", help="按哪天算（默认今天）")
    c = s.add_parser("selftest", help="只跑内置自检，不读文件")
    c = s.add_parser("sample", help="造一份示例停车场台账（60 个车位、36 条记录，故意留问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天算（默认今天）")
    return hk.run(p, {"park": cmd_park, "check": cmd_check, "selftest": cmd_selftest,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
