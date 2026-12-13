"""物流时效分析：读运单记录（运单号、发货时间、揽收时间、中转时间、签收时间、出发地、目的地、
承运商、服务类型），算揽收时长、运输时长、全程时长，按承运商、线路、服务类型算均值、中位数、
P90（最近秩法）和超时率，标超时慢单和停滞单；出物流时效分析 Excel（明细、按承运商、按线路、
按服务类型、异常清单）。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import math
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("时效只按表里这四个时间点算：发货时间、揽收时间、中转时间、签收时间，谁填错一格，"
            "时长就跟着错；承运商对时效的承诺以合同为准，这里只做统计和提醒。")

SLA_H = 48.0        # 全程超时阈值（小时）
STAGNANT_H = 72.0   # 没签收、在途超过这么多小时就算停滞单

ALIASES = {
    "no": ("运单号", "运单编号", "单号", "快递单号", "物流单号", "运单", "订单号", "流水号"),
    "ship": ("发货时间", "发货日期", "出库时间", "出库日期", "交寄时间", "寄出时间", "发运时间",
             "发货", "下单时间"),
    "pickup": ("揽收时间", "揽收日期", "揽件时间", "揽收", "快递揽收时间", "揽收时间点",
               "已揽收时间", "揽件日期"),
    "mid": ("中转时间", "中转日期", "中转扫描时间", "分拨时间", "到中转时间", "中转", "到站时间",
            "转运时间"),
    "sign": ("签收时间", "签收日期", "签收", "送达时间", "已签收时间", "签收时间点", "妥投时间",
             "收货时间"),
    "from": ("出发地", "发货地", "始发地", "起运地", "发货仓", "始发城市", "发出地"),
    "to": ("目的地", "收货地", "到达地", "目的城市", "收货城市", "终到地", "到达城市"),
    "carrier": ("承运商", "快递公司", "物流公司", "承运公司", "快递", "承运单位", "物流商"),
    "service": ("服务类型", "服务", "产品类型", "时效类型", "运输方式", "服务产品", "渠道"),
    "note": ("备注", "说明"),
}

ROLE_ORDER = ["no", "ship", "pickup", "mid", "sign", "from", "to", "carrier", "service", "note"]

ROLE_NAME = {
    "no": "运单号", "ship": "发货时间", "pickup": "揽收时间", "mid": "中转时间", "sign": "签收时间",
    "from": "出发地", "to": "目的地", "carrier": "承运商", "service": "服务类型", "note": "备注",
}

DT_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"(?:\s*[T ]?\s*(?P<H>\d{1,2})\s*[:：时]\s*(?P<M>\d{1,2})(?:\s*[:：分]\s*(?P<S>\d{1,2}))?\s*秒?)?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?:[ T]?(?P<H8>\d{2})(?P<M8>\d{2})(?P<S8>\d{2})?)?(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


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


def score(cols):
    return len(cols) + (4 if "no" in cols else 0) + (4 if "ship" in cols else 0) \
        + (3 if "sign" in cols else 0) + (2 if "carrier" in cols else 0)


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, ALIASES, ROLE_ORDER)
        sc = score(cols)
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


# ---------- 时间 ----------

def parse_dt(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day)
    if isinstance(v, (int, float)):
        x = float(v)
        if x >= 1e12:          # 毫秒时间戳
            return datetime.fromtimestamp(x / 1000)
        if x >= 1e9:           # 秒时间戳
            return datetime.fromtimestamp(x)
        if 20000 <= x <= 80000:
            return datetime(1899, 12, 30) + timedelta(days=x)
        return None
    s = str(v).strip()
    if not s:
        return None
    m = DT_RE.search(s)
    if not m:
        return None
    try:
        if m.group("y4"):
            hh = int(m.group("H") or 0)
            mm = int(m.group("M") or 0)
            ss = int(m.group("S") or 0)
            return datetime(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")), hh, mm, ss)
        hh = int(m.group("H8") or 0)
        mm = int(m.group("M8") or 0)
        ss = int(m.group("S8") or 0)
        return datetime(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")), hh, mm, ss)
    except ValueError:
        return None


def fmt_dt(d):
    return "" if d is None else d.strftime("%Y-%m-%d %H:%M")


def hours(a, b):
    """b − a 的小时数，保留两位（差额不足 1 分钟按 0.02 小时算出来就是 0.02，不四舍五入成 0）"""
    if a is None or b is None:
        return None
    return round((b - a).total_seconds() / 3600.0, 2)


def hfmt(x):
    if x is None:
        return "—"
    if abs(x - round(x)) < 1e-9:
        return f"{x:.0f}"
    return f"{x:.2f}"


# ---------- 统计 ----------

def stats_of(vals):
    """均值、中位数、P90。P90 用最近秩法：排序后取第 ceil(0.9 × n) 个（1 起数）"""
    s = sorted(vals)
    n = len(s)
    if not n:
        return {"n": 0, "mean": None, "median": None, "p90": None, "min": None, "max": None}
    med = s[n // 2] if n % 2 else (s[n // 2 - 1] + s[n // 2]) / 2
    k = max(1, math.ceil(0.9 * n))
    return {"n": n, "mean": sum(s) / n, "median": med, "p90": s[k - 1],
            "min": s[0], "max": s[-1], "p90_k": k}


def pct(a, b):
    return None if not b else a / b


# ---------- 解析和计算 ----------

def parse_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            if j is None or j >= len(row):
                return None
            v = row[j]
            return None if (isinstance(v, str) and not v.strip()) else v

        no = g("no")
        raw = {r: g(r) for r in ("ship", "pickup", "mid", "sign")}
        if no is None and all(raw[r] is None for r in raw):
            continue
        out.append({
            "row": i + 1, "no": str(no).strip() if no is not None else "",
            "ship": parse_dt(raw["ship"]), "pickup": parse_dt(raw["pickup"]),
            "mid": parse_dt(raw["mid"]), "sign": parse_dt(raw["sign"]),
            "ship_raw": raw["ship"], "pickup_raw": raw["pickup"],
            "mid_raw": raw["mid"], "sign_raw": raw["sign"],
            "from": str(g("from") or "").strip(), "to": str(g("to") or "").strip(),
            "carrier": str(g("carrier") or "").strip(),
            "service": str(g("service") or "").strip(),
            "note": str(g("note") or "").strip(),
        })
    return out


def build(recs, now, sla=SLA_H, stagnant=STAGNANT_H):
    probs, items, dropped = [], [], []
    seen = {}

    def add(lv, no, rn, what, fix):
        probs.append((lv, no, rn, what, fix))

    for r in recs:
        no, rn = r["no"], r["row"]
        if not no:
            add("✘", "（没写运单号）", rn, "运单号空着，这一行算不进统计", "填上运单号；一单一行")
            dropped.append(r)
            continue
        if no in seen:
            add("✘", no, rn, f"运单号重复：第 {seen[no]} 行已经有一模一样的单号，这一行不计入统计",
                "确认是重复录入就删掉；真有两段运输就换个单号（加 -1、-2 后缀）")
            dropped.append(r)
            continue
        seen[no] = rn

        bad = False
        for k, name in (("ship", "发货时间"), ("pickup", "揽收时间"), ("mid", "中转时间"), ("sign", "签收时间")):
            raw = r[k + "_raw"]
            if raw is not None and str(raw).strip() and r[k] is None:
                add("✘", no, rn, f"{name}「{raw}」认不出是时间",
                    "写成 2026-03-01 09:00 这样，带日期和时分；只写「3月1日」认不出来")
                bad = True
        if r["ship"] is None:
            add("✘", no, rn, "缺发货时间：所有时长都算不出来", "按出库单或物流平台记的发货时间补上")
            bad = True
        if r["sign"] is not None and r["ship"] is not None and r["sign"] < r["ship"]:
            add("✘", no, rn, f"签收时间 {fmt_dt(r['sign'])} 早于发货时间 {fmt_dt(r['ship'])}",
                "多半是年份或日期填错；核对物流平台的签收记录，改对之前这单不进统计")
            bad = True
        if r["pickup"] is not None and r["ship"] is not None and r["pickup"] < r["ship"]:
            add("✘", no, rn, f"揽收时间 {fmt_dt(r['pickup'])} 早于发货时间 {fmt_dt(r['ship'])}",
                "核对发货时间和揽收扫描时间，别把「下单时间」当成发货时间")
            bad = True
        if r["sign"] is not None and r["pickup"] is not None and r["sign"] < r["pickup"]:
            add("✘", no, rn, f"签收时间 {fmt_dt(r['sign'])} 早于揽收时间 {fmt_dt(r['pickup'])}",
                "核对两个时间点；改对之前这单的运输时长是负的，不能算")
            bad = True
        if r["sign"] is not None and r["pickup"] is None:
            add("⚠", no, rn, "已签收但没填揽收时间", "补上揽收时间，才能分开看揽收和运输各用了多久")
        if r["mid"] is not None and r["pickup"] is not None and r["mid"] < r["pickup"]:
            add("⚠", no, rn, f"中转时间 {fmt_dt(r['mid'])} 早于揽收时间", "核对中转扫描时间；这一单的中转时长不算")
        if r["mid"] is not None and r["sign"] is not None and r["mid"] > r["sign"]:
            add("⚠", no, rn, f"中转时间 {fmt_dt(r['mid'])} 晚于签收时间", "核对中转扫描时间；这一单的中转时长不算")
        if not r["carrier"]:
            add("⚠", no, rn, "没写承运商", "填上快递/物流公司，否则按承运商对比时这单会落到「（没写承运商）」")
        if bad:
            dropped.append(r)
            continue

        total_h = hours(r["ship"], r["sign"])
        pickup_h = hours(r["ship"], r["pickup"])
        transit_h = hours(r["pickup"], r["sign"])
        pre_mid = post_mid = None
        if r["mid"] and r["pickup"] and r["mid"] >= r["pickup"]:
            pre_mid = hours(r["pickup"], r["mid"])
        if r["mid"] and r["sign"] and r["mid"] <= r["sign"]:
            post_mid = hours(r["mid"], r["sign"])

        if r["sign"] is not None:
            state = "已签收"
            flying = None
        else:
            flying = hours(r["ship"], now)
            state = "停滞" if (flying is not None and flying > stagnant) else "在途"
        late = total_h is not None and total_h > sla

        items.append({
            "no": no, "ship": r["ship"], "pickup": r["pickup"], "mid": r["mid"], "sign": r["sign"],
            "from": r["from"], "to": r["to"], "carrier": r["carrier"] or "（没写承运商）",
            "service": r["service"] or "（没写服务类型）", "note": r["note"], "row": rn,
            "pickup_h": pickup_h, "transit_h": transit_h, "total_h": total_h,
            "pre_mid": pre_mid, "post_mid": post_mid, "state": state, "flying": flying,
            "late": late, "flags": [],
        })

    for d in items:
        f = []
        if d["late"]:
            f.append(f"全程 {hfmt(d['total_h'])} 小时，超 {hfmt(sla)} 小时阈值")
        if d["state"] == "停滞":
            f.append(f"已发出 {hfmt(d['flying'])} 小时还没签收")
        if d["state"] == "在途":
            f.append(f"在途 {hfmt(d['flying'])} 小时（未超停滞阈值）")
        if d["sign"] is not None and d["pickup"] is None:
            f.append("缺揽收时间")
        d["flags"] = f

    order = {"✘": 0, "⚠": 1, "·": 2}
    probs.sort(key=lambda p: (order[p[0]], p[2]))
    return items, dropped, probs


def analyze(items):
    signed = [d for d in items if d["state"] == "已签收"]
    vals = [d["total_h"] for d in signed if d["total_h"] is not None]
    st = stats_of(vals)
    st["late"] = sum(1 for d in signed if d["late"])
    st["late_rate"] = pct(st["late"], st["n"])
    st["stagnant"] = sum(1 for d in items if d["state"] == "停滞")
    st["flying"] = sum(1 for d in items if d["state"] == "在途")
    st["signed"] = len(signed)
    pick = [d["pickup_h"] for d in signed if d["pickup_h"] is not None]
    tr = [d["transit_h"] for d in signed if d["transit_h"] is not None]
    st["pickup_mean"] = (sum(pick) / len(pick)) if pick else None
    st["transit_mean"] = (sum(tr) / len(tr)) if tr else None
    return st


def group(items, key):
    out = {}
    for d in items:
        out.setdefault(d[key], []).append(d)
    return out


def group_table(items, key):
    rows = []
    for name, rs in group(items, key).items():
        signed = [d for d in rs if d["state"] == "已签收" and d["total_h"] is not None]
        s = stats_of([d["total_h"] for d in signed])
        late = sum(1 for d in signed if d["late"])
        rows.append({
            "name": name, "n": len(rs), "signed": s["n"], "mean": s["mean"], "median": s["median"],
            "p90": s["p90"], "late": late, "late_rate": pct(late, s["n"]),
            "stagnant": sum(1 for d in rs if d["state"] == "停滞"),
            "flying": sum(1 for d in rs if d["state"] == "在途"),
        })
    rows.sort(key=lambda r: (-r["late_rate"] if r["late_rate"] is not None else 1,
                             r["p90"] if r["p90"] is not None else 1e9))
    return rows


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

HEAD_FILL = "DCE6F1"
RED = "FFC7CE"
YELLOW = "FFEB9C"
GREEN = "E2EFDA"


def write_book(out, items, probs, st, meta, sla, stagnant):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor=HEAD_FILL)
    red = PatternFill("solid", fgColor=RED)
    yellow = PatternFill("solid", fgColor=YELLOW)
    green = PatternFill("solid", fgColor=GREEN)

    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    ws["A1"] = "物流时效分析"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"共 {len(items)} 单：已签收 {st['signed']}、停滞 {st['stagnant']}、在途 {st['flying']}；"
        f"承运商 {len({d['carrier'] for d in items})} 个、线路 {len({(d['from'], d['to']) for d in items})} 条",
        (f"全程时长：均值 {hfmt(st['mean'])} 小时、中位数 {hfmt(st['median'])} 小时、"
         f"P90 {hfmt(st['p90'])} 小时（最近秩法，已签收 {st['n']} 单）" if st["n"]
         else "还没有已签收的单，时长统计算不出来"),
        (f"超时阈值 {hfmt(sla)} 小时：超时 {st['late']} 单，超时率 {st['late_rate'] * 100:.1f}%；"
         f"停滞线 {hfmt(stagnant)} 小时（没签收且发出超过这么久）"),
        (f"拆开看：揽收平均 {hfmt(st['pickup_mean'])} 小时、运输平均 {hfmt(st['transit_mean'])} 小时"
         if st["n"] else "拆开看：还没有可拆的已签收单"),
    ]
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    if meta:
        for i, t in enumerate(meta, 2 + len(lines)):
            ws.cell(i, 1, t)

    hrow = 2 + len(lines) + len(meta) + 1
    head = ["序号", "运单号", "承运商", "服务类型", "出发地", "目的地", "发货时间", "揽收时间",
            "中转时间", "签收时间", "揽收时长(h)", "中转前(h)", "中转后(h)", "运输时长(h)",
            "全程时长(h)", "状态", "超时", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    for j, w in enumerate([5, 16, 12, 11, 9, 9, 17, 17, 17, 17, 10, 9, 9, 10, 10, 8, 6, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    def dt_cell(c):
        c.number_format = "yyyy-mm-dd hh:mm"

    order = {"停滞": 0, "已签收": 1, "在途": 2}
    for r, d in enumerate(sorted(items, key=lambda x: (order.get(x["state"], 3),
                                                      -(x["total_h"] or x["flying"] or 0))), hrow + 1):
        vals = [r - hrow, d["no"], d["carrier"], d["service"], d["from"], d["to"],
                d["ship"], d["pickup"], d["mid"], d["sign"],
                d["pickup_h"], d["pre_mid"], d["post_mid"], d["transit_h"], d["total_h"],
                d["state"], "超时" if d["late"] else ("—" if d["state"] != "已签收" else "未超"),
                "；".join(d["flags"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (7, 8, 9, 10):
                dt_cell(c)
            elif j in (11, 12, 13, 14, 15):
                c.number_format = "0.00"
            if j in (1, 16, 17):
                c.alignment = Alignment(horizontal="center")
        if d["state"] == "停滞":
            for j in (15, 16):
                ws.cell(r, j).fill = red
        elif d["late"]:
            for j in (15, 17):
                ws.cell(r, j).fill = red
        elif d["state"] == "已签收":
            ws.cell(r, 17).fill = green

    def sheet(title, head, rows, widths, h_col=(), pct_c=(), num_c=(), red_col=()):
        sh = wb.create_sheet(title)
        for j, h in enumerate(head, 1):
            c = sh.cell(1, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        sh.freeze_panes = "B2"
        for j, w in enumerate(widths, 1):
            sh.column_dimensions[get_column_letter(j)].width = w
        for r, vals in enumerate(rows, 2):
            for j, v in enumerate(vals, 1):
                c = sh.cell(r, j, v)
                if j in pct_c:
                    c.number_format = "0.0%"
                elif j in num_c:
                    c.number_format = "0.00"
                if j in h_col:
                    c.alignment = Alignment(horizontal="center")
                if j in red_col and r == 2:
                    c.fill = red
        return sh

    head_c = ["承运商", "运单数", "已签收", "均值(h)", "中位数(h)", "P90(h)", "超时单数", "超时率",
              "停滞单数", "在途", "揽收均值(h)", "运输均值(h)"]
    rows_c = []
    for g in group_table(items, "carrier"):
        rs = [d for d in items if d["carrier"] == g["name"] and d["state"] == "已签收"]
        pick = [d["pickup_h"] for d in rs if d["pickup_h"] is not None]
        tr = [d["transit_h"] for d in rs if d["transit_h"] is not None]
        rows_c.append([g["name"], g["n"], g["signed"], g["mean"], g["median"], g["p90"],
                       g["late"], g["late_rate"], g["stagnant"], g["flying"],
                       (sum(pick) / len(pick)) if pick else None,
                       (sum(tr) / len(tr)) if tr else None])
    sheet("按承运商", head_c, rows_c, [16, 8, 8, 9, 10, 8, 9, 8, 9, 7, 11, 11],
          h_col=(2, 3, 7, 8, 9, 10), pct_c=(8,), num_c=(4, 5, 6, 11, 12))

    def route_rows():
        rows = []
        for g in group_table(items, "route"):
            rows.append([g["name"], g["n"], g["signed"], g["mean"], g["median"], g["p90"],
                         g["late"], g["late_rate"], g["stagnant"], g["flying"]])
        return rows

    for d in items:
        d["route"] = f"{d['from'] or '?'} → {d['to'] or '?'}"
    head_r = ["线路", "运单数", "已签收", "均值(h)", "中位数(h)", "P90(h)", "超时单数", "超时率",
              "停滞单数", "在途"]
    sheet("按线路", head_r, route_rows(), [22, 8, 8, 9, 10, 8, 9, 8, 9, 7],
          h_col=(2, 3, 7, 8, 9, 10), pct_c=(8,), num_c=(4, 5, 6))

    head_s = ["服务类型", "运单数", "已签收", "均值(h)", "中位数(h)", "P90(h)", "超时单数", "超时率",
              "停滞单数", "在途"]
    rows_s = []
    for g in group_table(items, "service"):
        rows_s.append([g["name"], g["n"], g["signed"], g["mean"], g["median"], g["p90"],
                       g["late"], g["late_rate"], g["stagnant"], g["flying"]])
    sheet("按服务类型", head_s, rows_s, [16, 8, 8, 9, 10, 8, 9, 8, 9, 7],
          h_col=(2, 3, 7, 8, 9, 10), pct_c=(8,), num_c=(4, 5, 6))

    # 异常清单
    sh = wb.create_sheet("异常清单")
    head_x = ["序号", "运单号", "承运商", "线路", "服务类型", "类型", "全程时长(h)", "在途(h)",
              "当前节点", "说明", "建议"]
    for j, h in enumerate(head_x, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "C2"
    for j, w in enumerate([5, 16, 12, 18, 11, 10, 11, 9, 9, 30, 34], 1):
        sh.column_dimensions[get_column_letter(j)].width = w

    r = 2
    late_rows = sorted([d for d in items if d["late"]], key=lambda d: -(d["total_h"] or 0))
    for d in late_rows:
        node = "签收" if d["sign"] else ("中转" if d["mid"] else ("揽收" if d["pickup"] else "发货"))
        vals = [r - 1, d["no"], d["carrier"], d["route"], d["service"], "超时慢单",
                d["total_h"], None, node,
                f"全程 {hfmt(d['total_h'])} 小时，超 {hfmt(sla)} 小时阈值",
                "对着线路看是揽收慢还是运输慢；同样的单反复超，跟承运商谈时效条款或换渠道"]
        for j, v in enumerate(vals, 1):
            c = sh.cell(r, j, v)
            if j in (7, 8):
                c.number_format = "0.00"
            if j == 6:
                c.fill = red
        r += 1
    stag = sorted([d for d in items if d["state"] == "停滞"], key=lambda d: -(d["flying"] or 0))
    for d in stag:
        node = "中转" if d["mid"] else ("揽收" if d["pickup"] else "发货")
        vals = [r - 1, d["no"], d["carrier"], d["route"], d["service"], "停滞单",
                None, d["flying"], node,
                f"发出 {hfmt(d['flying'])} 小时还没签收，超过停滞线 {hfmt(stagnant)} 小时",
                "今天查物流轨迹：卡在中转就催分拨，疑丢件就报查件、同时通知收货方"]
        for j, v in enumerate(vals, 1):
            c = sh.cell(r, j, v)
            if j in (7, 8):
                c.number_format = "0.00"
            if j == 6:
                c.fill = yellow
        r += 1
    for lv, no, rn, what, fix in probs:
        vals = [r - 1, no, "", "", "", f"数据问题 {lv}", None, None, "", f"第 {rn} 行：{what}", fix]
        for j, v in enumerate(vals, 1):
            c = sh.cell(r, j, v)
            if j == 6:
                c.fill = red if lv == "✘" else yellow
        r += 1
    if r == 2:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没有超时、停滞和数据问题")

    wb.save(str(out))
    return st


# ---------- 命令 ----------

def base_now(a):
    if getattr(a, "now", None):
        d = parse_dt(a.now)
        if d is None:
            raise hk.UserError("--now 要写成 2026-12-05 18:00 这样")
        return d
    return datetime.now().replace(second=0, microsecond=0)


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows)
        if hrow is None:
            continue
        sc = score(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    if best is None:
        raise hk.UserError("没认出运单表：表头至少要有 运单号 和 发货时间，表头放在前几行，别合并单元格")
    _, sheet, rows, hrow, cols = best
    for need in ("no", "ship"):
        if need not in cols:
            raise hk.UserError(f"没认出「{ROLE_NAME[need]}」列：表头写成 {ROLE_NAME[need]} / "
                               + " / ".join(ALIASES[need][:2]))
    if "sign" not in cols and "pickup" not in cols:
        raise hk.UserError("既没有「签收时间」也没有「揽收时间」：至少要有签收时间才能算时长")
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表头认出来了，但一行运单也没读到：检查是不是从表头下面就开始空着")

    now = base_now(a)
    sla = float(a.sla) if getattr(a, "sla", None) is not None else SLA_H
    stag = float(a.stagnant) if getattr(a, "stagnant", None) is not None else STAGNANT_H
    if sla <= 0:
        raise hk.UserError("--sla 要是正数（小时）")
    if stag <= 0:
        raise hk.UserError("--stagnant 要是正数（小时）")
    items, dropped, probs = build(recs, now, sla, stag)
    return f, sheet, cols, recs, items, dropped, probs, now, sla, stag


def cmd_analyze(a):
    f, sheet, cols, recs, items, dropped, probs, now, sla, stag = load(a)
    if not items:
        for lv, no, rn, what, fix in probs:
            if lv == "✘":
                print(f"  {lv} {no}（第 {rn} 行）{what}：{fix}")
        raise hk.UserError("一单有效的都没有：把上面这些 ✘ 改掉再来")
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "物流时效分析.xlsx")

    st = analyze(items)
    meta = [f"数据来源：{f.name}（工作表「{sheet}」）；按 {now.strftime('%Y-%m-%d %H:%M')} 看，"
            f"超时阈值 {hfmt(sla)} 小时、停滞线 {hfmt(stag)} 小时；表改过之后要重新跑。"]
    write_book(xls, items, probs, st, meta, sla, stag)

    bad = [p for p in probs if p[0] == "✘"]
    warn = [p for p in probs if p[0] == "⚠"]
    late = [d for d in items if d["late"]]
    stag_rows = [d for d in items if d["state"] == "停滞"]

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(recs)} 行，有效 {len(items)} 单"
          + (f"，剔除 {len(dropped)} 行" if dropped else ""))
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))

    print(f"\n一、总览（按 {now.strftime('%Y-%m-%d %H:%M')} 看）")
    print(f"  已签收 {st['signed']} 单、停滞 {st['stagnant']} 单、在途 {st['flying']} 单")
    if st["n"]:
        print(f"  全程时长：均值 {hfmt(st['mean'])} 小时、中位数 {hfmt(st['median'])} 小时、"
              f"P90 {hfmt(st['p90'])} 小时（最近秩法，第 {st['p90_k']} 个）")
        print(f"  拆开看：揽收平均 {hfmt(st['pickup_mean'])} 小时、运输平均 {hfmt(st['transit_mean'])} 小时")
    else:
        print("  还没有已签收的单，时长统计算不出来")
    print(f"  超时（> {hfmt(sla)} 小时）{st['late']} 单"
          + (f"，超时率 {st['late_rate'] * 100:.1f}%" if st["n"] else ""))

    print("\n二、按承运商（按超时率从高到低）")
    rows = []
    for g in group_table(items, "carrier"):
        rows.append([g["name"][:14], g["signed"],
                     hfmt(g["mean"]), hfmt(g["median"]), hfmt(g["p90"]),
                     f"{g['late_rate'] * 100:.0f}%" if g["late_rate"] is not None else "—",
                     g["stagnant"]])
    if rows:
        print_table(["承运商", "已签收", "均值", "中位数", "P90", "超时率", "停滞"], rows)
    else:
        print("  （没有可比较的承运商）")

    print("\n三、按线路（超时最多的前 10 条）")
    rows = []
    for g in group_table(items, "route")[:10]:
        rows.append([g["name"][:16], g["signed"], hfmt(g["mean"]), hfmt(g["median"]), hfmt(g["p90"]),
                     f"{g['late_rate'] * 100:.0f}%" if g["late_rate"] is not None else "—"])
    if rows:
        print_table(["线路", "已签收", "均值", "中位数", "P90", "超时率"], rows)
    else:
        print("  （没有可比较的线路）")

    print(f"\n四、异常（超时慢单 {len(late)}、停滞单 {len(stag_rows)}）")
    for d in sorted(late, key=lambda x: -(x["total_h"] or 0))[:8]:
        print(f"  超时　{d['no']}｜{d['carrier'][:10]}｜{d['route']}｜全程 {hfmt(d['total_h'])} 小时")
    for d in sorted(stag_rows, key=lambda x: -(x["flying"] or 0))[:8]:
        print(f"  停滞　{d['no']}｜{d['carrier'][:10]}｜{d['route']}｜已发出 {hfmt(d['flying'])} 小时未签收")
    if not late and not stag_rows:
        print("  没有超时和停滞的单。")

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条" + ("（跑 check 看口径）" if bad else ""))
    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：明细、按承运商、按线路、按服务类型、异常清单")
    print("\n时长 = 后一个时间点 − 前一个时间点，单位小时；P90 用最近秩法（排序后取第 ceil(0.9×n) 个）。")
    return 0


def cmd_check(a):  # noqa: ARG001
    """内置小例子自检，不读文件"""
    print("物流时效自检：用内置小例子核对时长、P90、停滞和数据校验，不读你的文件\n")
    n_ok = n_bad = 0

    def ok(name, got, want):
        nonlocal n_ok, n_bad
        good = (got == want)
        if isinstance(want, float) and isinstance(got, float):
            good = abs(got - want) < 0.01
        if good:
            n_ok += 1
            print(f"  ✔ {name}：{got}")
        else:
            n_bad += 1
            print(f"  ✘ {name}：算出来是 {got}，应该是 {want}")

    def mk(no, ship, pickup, mid, sign, carrier="甲快递", service="标准", row=2):
        return {"row": row, "no": no, "ship": parse_dt(ship), "pickup": parse_dt(pickup),
                "mid": parse_dt(mid), "sign": parse_dt(sign),
                "ship_raw": ship, "pickup_raw": pickup, "mid_raw": mid, "sign_raw": sign,
                "from": "上海", "to": "杭州", "carrier": carrier, "service": service, "note": ""}

    # 一单：发货 3/1 09:00、揽收 3/1 11:00、签收 3/2 15:00
    r1 = [mk("A1", "2026-03-01 09:00", "2026-03-01 11:00", "", "2026-03-02 15:00")]
    it, _, _ = build(r1, datetime(2026, 3, 5, 0, 0), 48, 72)
    d = it[0]
    ok("揽收时长 = 11:00 − 09:00", d["pickup_h"], 2.0)
    ok("运输时长 = 次日 15:00 − 当日 11:00", d["transit_h"], 28.0)
    ok("全程时长 = 次日 15:00 − 前日 09:00", d["total_h"], 30.0)
    ok("30 小时 < 48 小时阈值：不判超时（late 为 False）", d["late"], False)
    ok("状态", d["state"], "已签收")

    # 另一单全程 60 小时 → 超时
    r2 = [mk("B1", "2026-03-01 08:00", "2026-03-01 09:00", "", "2026-03-03 20:00")]
    it2, _, _ = build(r2, datetime(2026, 3, 5, 0, 0), 48, 72)
    ok("全程 60 小时", it2[0]["total_h"], 60.0)
    ok("60 小时 > 48 小时，标超时慢单", it2[0]["late"], True)
    ok("超时备注里写了阈值", "超时" in "".join(it2[0]["flags"]) or "阈值" in "".join(it2[0]["flags"]), True)

    # 中转：揽收 11:00 → 中转 3/2 03:00 → 签收 15:00
    r3 = [mk("C1", "2026-03-01 09:00", "2026-03-01 11:00", "2026-03-02 03:00", "2026-03-02 15:00")]
    it3, _, _ = build(r3, datetime(2026, 3, 5, 0, 0), 48, 72)
    ok("中转前时长 = 3/2 03:00 − 3/1 11:00", it3[0]["pre_mid"], 16.0)
    ok("中转后时长 = 3/2 15:00 − 3/2 03:00", it3[0]["post_mid"], 12.0)

    # P90：承运商甲 5 单 [10,20,30,40,100]
    s = stats_of([10, 20, 30, 40, 100])
    ok("甲 5 单均值", s["mean"], 40.0)
    ok("甲 5 单中位数", s["median"], 30.0)
    ok("甲 5 单 P90（最近秩法取第 ceil(0.9×5)=5 个）", s["p90"], 100)
    ok("P90 的秩", s.get("p90_k"), 5)
    ok("2 单 [10,60] 的 P90（第 ceil(1.8)=2 个）", stats_of([10, 60])["p90"], 60)
    ok("1 单 [7] 的 P90", stats_of([7])["p90"], 7)
    ok("4 单 [10,20,30,40] 的 P90（第 ceil(3.6)=4 个）", stats_of([10, 20, 30, 40])["p90"], 40)
    ok("中位数偶数个 [10,20,30,40] 取中间两个的平均", stats_of([10, 20, 30, 40])["median"], 25.0)

    # 停滞：没签收，发出 100 小时 > 72 小时
    r4 = [mk("D1", "2026-03-01 08:00", "2026-03-01 10:00", "", "")]
    it4, _, _ = build(r4, datetime(2026, 3, 5, 12, 0), 48, 72)
    ok("停滞：状态", it4[0]["state"], "停滞")
    ok("停滞：在途 100 小时", it4[0]["flying"], 100.0)
    ok("停滞单不参与时长统计", stats_of([x["total_h"] for x in it4 if x["total_h"] is not None])["n"], 0)
    ok("停滞不被当成超时慢单", it4[0]["late"], False)

    # 在途但没超过 72 小时
    it5, _, _ = build(r4, datetime(2026, 3, 3, 12, 0), 48, 72)
    ok("发出 52 小时：状态是「在途」不是停滞", it5[0]["state"], "在途")

    # 签收早于发货 → ✘
    r6 = [mk("E1", "2026-03-02 09:00", "2026-03-02 10:00", "", "2026-03-01 15:00")]
    it6, drop6, pr6 = build(r6, datetime(2026, 3, 5, 12, 0), 48, 72)
    ok("签收早于发货：不进统计", len(it6), 0)
    ok("签收早于发货：报 ✘",
       sum(1 for p in pr6 if p[0] == "✘" and "签收时间" in p[3] and "早于发货" in p[3]), 1)
    ok("签收早于发货：行被剔除", len(drop6), 1)

    # 重复运单号只算一次
    r7 = [mk("F1", "2026-03-01 09:00", "2026-03-01 11:00", "", "2026-03-02 15:00"),
          mk("F1", "2026-03-01 09:00", "2026-03-01 11:00", "", "2026-03-02 15:00", row=3)]
    it7, _, pr7 = build(r7, datetime(2026, 3, 5, 12, 0), 48, 72)
    ok("重复运单号只算一次", len(it7), 1)
    ok("重复运单号被标 ✘", sum(1 for p in pr7 if "重复" in p[3]), 1)

    # 按承运商汇总：甲 5 单 [10,20,30,40,100]，乙 1 单 60
    r8 = []
    for i, h in enumerate([10, 20, 30, 40, 100], 1):
        r8.append(mk(f"G{i}", "2026-03-01 00:00", "2026-03-01 01:00", "",
                     f"2026-03-0{1 + h // 24} {h % 24:02d}:00", carrier="甲物流", row=i + 1))
    it8, _, _ = build(r8, datetime(2026, 3, 20), 48, 72)
    g = [x for x in group_table(it8, "carrier") if x["name"] == "甲物流"][0]
    ok("按承运商：甲物流单数", g["signed"], 5)
    ok("按承运商：甲物流均值", g["mean"], 40.0)
    ok("按承运商：甲物流中位数", g["median"], 30.0)
    ok("按承运商：甲物流 P90", g["p90"], 100.0)
    ok("按承运商：甲物流超时率（5 单里只有 100 小时那单超 48）", round(g["late_rate"], 4), 0.2)

    print(f"\n合计 {n_ok + n_bad} 项，通过 {n_ok}，失败 {n_bad}")
    if n_bad:
        print("有算错的地方，先别拿它出报表。")
        return 2
    print("算法自检通过。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    now = base_now(a)

    def t(h):
        return (now + timedelta(hours=h)).replace(second=0, microsecond=0)

    # 运单号, 发货, 揽收, 中转, 签收, 出发地, 目的地, 承运商, 服务
    rows = [
        ("LT-1001", t(-300), t(-298), t(-276), t(-270), "上海", "杭州", "顺捷物流", "标准"),
        ("LT-1002", t(-290), t(-288), t(-264), t(-260), "上海", "南京", "顺捷物流", "标准"),
        ("LT-1003", t(-285), t(-283), t(-258), t(-252), "上海", "北京", "顺捷物流", "标准"),
        ("LT-1004", t(-280), t(-278), t(-256), t(-250), "上海", "广州", "顺捷物流", "标准"),
        ("LT-1005", t(-275), t(-273), t(-250), t(-240), "上海", "成都", "顺捷物流", "标准"),
        ("LT-1006", t(-268), t(-266), t(-244), t(-240), "北京", "上海", "捷达速运", "标准"),
        ("LT-1007", t(-260), t(-258), t(-238), t(-232), "北京", "杭州", "捷达速运", "标准"),
        ("LT-1008", t(-255), t(-253), t(-232), t(-228), "北京", "南京", "捷达速运", "标准"),
        ("LT-1009", t(-250), t(-248), t(-230), t(-226), "广州", "上海", "捷达速运", "标准"),
        ("LT-1010", t(-245), t(-243), t(-226), t(-220), "广州", "北京", "捷达速运", "标准"),
        ("LT-1011", t(-240), t(-239), t(-218), t(-215), "上海", "杭州", "云通货运", "次日达"),
        ("LT-1012", t(-236), t(-235), t(-214), t(-212), "上海", "南京", "云通货运", "次日达"),
        ("LT-1013", t(-232), t(-231), t(-210), t(-206), "北京", "上海", "云通货运", "次日达"),
        ("LT-1014", t(-228), t(-227), t(-208), t(-203), "广州", "杭州", "云通货运", "次日达"),
        ("LT-1015", t(-224), t(-223), t(-202), t(-198), "杭州", "北京", "云通货运", "次日达"),
        ("LT-1016", t(-220), t(-218), t(-200), t(-196), "上海", "成都", "安能快运", "经济"),
        ("LT-1017", t(-216), t(-214), t(-200), t(-195), "上海", "重庆", "安能快运", "经济"),
        ("LT-1018", t(-212), t(-210), t(-196), t(-190), "南京", "广州", "安能快运", "经济"),
        ("LT-1019", t(-208), t(-206), t(-195), t(-188), "杭州", "成都", "安能快运", "经济"),
        ("LT-1020", t(-204), t(-202), t(-192), t(-186), "北京", "广州", "安能快运", "经济"),
        # 超时：全程 60 小时以上
        ("LT-1021", t(-150), t(-148), t(-118), t(-90), "上海", "乌鲁木齐", "安能快运", "经济"),
        ("LT-1022", t(-140), t(-136), t(-110), t(-78), "广州", "沈阳", "顺捷物流", "标准"),
        # 停滞：发出 100 小时还没签收
        ("LT-1023", t(-100), t(-98), t(-70), None, "上海", "拉萨", "捷达速运", "标准"),
        # 缺揽收时间，但已签收
        ("LT-1024", t(-160), None, None, t(-140), "南京", "上海", "云通货运", "标准"),
        # 故意留的问题
        ("LT-1025", t(-50), t(-48), None, t(-60), "杭州", "南京", "捷达速运", "标准"),
        ("LT-1019", t(-208), t(-206), t(-195), t(-188), "杭州", "成都", "安能快运", "经济"),
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "运单记录.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "运单记录.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "运单"
    ws["A1"] = "示例运单记录（单号、承运商、时间都是编的，只用来试 check / analyze）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["运单号", "发货时间", "揽收时间", "中转时间", "签收时间", "出发地", "目的地",
            "承运商", "服务类型", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(r + ("",), 1):
            c = ws.cell(i, j, v)
            if j in (2, 3, 4, 5):
                c.number_format = "yyyy-mm-dd hh:mm"
    for j, w in enumerate([14, 17, 17, 17, 17, 10, 10, 12, 10, 18], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    wb.save(str(out))

    print(f"已存：{out}")
    print(f"这份示例有 {len(rows)} 行运单，故意留了 4 处问题：")
    print("  1. LT-1025：签收时间早于发货时间（数据错，会被剔除并报 ✘）")
    print("  2. LT-1023：发出 100 小时还没签收，超过停滞线 72 小时 → 停滞单，不进时长统计")
    print("  3. LT-1024：已签收但没填揽收时间 → 能算全程，揽收和运输时长算不出来")
    print("  4. LT-1019 出现两次（运单号重复，只算第一次）")
    print("  另：LT-1021（60 小时）、LT-1022（62 小时）超过 48 小时阈值，会进异常清单。")
    print("\n接着跑：check　和　analyze 运单记录.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读运单表、能写时效分析 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("时长、均值、中位数、P90 都用标准库算，不需要别的包；本技能不写 Word。")
    print("本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="lt.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("analyze", help="出物流时效分析 Excel（明细、按承运商、按线路、按服务、异常）")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里哪张是运单表")
    c.add_argument("--sla", type=float, help=f"全程超时阈值（小时，默认 {SLA_H:g}）")
    c.add_argument("--stagnant", type=float, help=f"停滞线（小时，默认 {STAGNANT_H:g}）")
    c.add_argument("--now", help="按哪个时间点看在途/停滞（默认现在）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="自检：用内置小例子核对时长、P90、停滞和数据校验")
    c = s.add_parser("sample", help="造一份示例运单表，故意留 4 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--now", help="按哪个时间点造数据（默认现在）")
    return hk.run(p, {"analyze": cmd_analyze, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
