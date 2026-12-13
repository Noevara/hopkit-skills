"""项目挣值分析（EVM）：读任务表（WBS、任务名、计划开始、计划结束、预算 BAC、实际开始、实际结束、
完成比例、实际成本 AC），按基准日算 PV / EV / AC、SV / CV、SPI / CPI、EAC / ETC / VAC / TCPI，
按工作包和项目汇总，生成按周的 S 曲线，列出进度和成本预警；出挣值分析 Excel 和项目简报 Word。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

SPI_ALERT = 0.95      # SPI 低于这个就算进度落后
CPI_ALERT = 0.95      # CPI 低于这个就算成本超支
DEV_ALERT = 0.10      # 进度偏差、成本偏差超过 ±10% 报一次
EARLY_START_DAYS = 7  # 实际开始比计划开始早多少天算异常

DISCLAIM = ("挣值分析只按表里的计划、完成比例和实际成本算：完成比例由项目经理填报，实际成本以财务或"
            "费用台账为准，EAC 是按下现在的 SPI / CPI 继续干的预测，不是承诺。")


ALIASES = {
    "wbs": ("wbs", "wbs编码", "wbs编号", "wbs号", "编码", "任务编码", "工作包", "工作包编码",
            "工作分解", "任务号", "编号", "分项编码"),
    "name": ("任务名", "任务名称", "任务", "名称", "工序", "工序名称", "活动", "活动名称",
             "工作内容", "子任务", "工作任务"),
    "ps": ("计划开始", "计划开始日期", "计划开始日", "计划开始时间", "计划起始", "计划开工",
           "开始日期", "开始时间", "计划起"),
    "pe": ("计划结束", "计划结束日期", "计划完成", "计划完成日期", "计划完工", "计划结束日",
           "计划结束时间", "结束日期", "结束时间", "计划完成时间"),
    "bac": ("bac", "预算", "预算成本", "预算金额", "计划成本", "计划金额", "总预算", "预算bac",
            "预算总额", "合同额"),
    "asz": ("实际开始", "实际开始日期", "实际开始日", "实际开始时间", "实际开工", "实际起始", "开工日期"),
    "ae": ("实际结束", "实际结束日期", "实际结束日", "实际完成", "实际完成日期", "实际完工",
           "实际结束时间", "完工日期"),
    "pct": ("完成比例", "完成百分比", "完成比例%", "完成率", "完成进度", "实际完成比例",
            "已完比例", "已完成比例", "进度", "百分比", "完成程度"),
    "ac": ("ac", "实际成本", "实际成本ac", "实际费用", "实际支出", "已发生成本", "已发生费用",
           "实际花费", "实际消耗", "累计成本"),
}

ROLE_ORDER = ["wbs", "name", "ps", "pe", "bac", "asz", "ae", "pct", "ac"]

ROLE_NAME = {
    "wbs": "WBS", "name": "任务名", "ps": "计划开始", "pe": "计划结束", "bac": "预算 BAC",
    "asz": "实际开始", "ae": "实际结束", "pct": "完成比例", "ac": "实际成本 AC",
}

DATE_FIELDS = {"ps": "计划开始", "pe": "计划结束", "asz": "实际开始", "ae": "实际结束"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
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
    return (len(cols) + (4 if "wbs" in cols else 0) + (4 if "name" in cols else 0)
            + (4 if "bac" in cols else 0) + (3 if "ps" in cols else 0) + (3 if "pe" in cols else 0)
            + (2 if "pct" in cols else 0) + (2 if "ac" in cols else 0))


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


# ---------- 日期和数字 ----------

def parse_date(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        x = int(v)
        if 19000101 <= x <= 21001231:
            try:
                return date(x // 10000, x // 100 % 100, x % 100)
            except ValueError:
                return None
        if 20000 <= x <= 80000:
            return EXCEL_EPOCH + timedelta(days=x)
        return None
    s = str(v).strip()
    m = DATE_RE.search(s)
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        if m.group("y8"):
            return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None
    return None


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace("%", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    s = s.replace("元", "").replace("万元", "万")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def fmt_d(d):
    return "—" if d is None else d.isoformat()


def money(x):
    if x is None:
        return "—"
    return f"{x:,.0f}"


def pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def ratio(x, nd=2):
    return "—" if x is None else f"{x:.{nd}f}"


# ---------- 解析 ----------

def parse_tasks(rows, hrow, cols):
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
        rec = {"row": i + 1, "bad": []}
        rec["wbs"] = str(g("wbs") or "").strip()
        rec["name"] = str(g("name") or "").strip()
        for role, label in DATE_FIELDS.items():
            v = g(role)
            rec[role] = parse_date(v)
            raw = str(v if v is not None else "").strip()
            if raw and rec[role] is None and v not in (None, ""):
                if not isinstance(v, (datetime, date)):
                    rec["bad"].append((role, raw))
        rec["bac"] = to_num(g("bac"))
        raw_pct = to_num(g("pct"))
        rec["pct_raw"] = raw_pct
        if raw_pct is None:
            rec["pct"] = None
        else:
            rec["pct"] = raw_pct / 100.0 if abs(raw_pct) > 1.5 else raw_pct
        rec["ac"] = to_num(g("ac"))
        if rec["pct"] is None and rec["ae"] is not None:
            rec["pct"] = 1.0
            rec["pct_filled"] = True
        out.append(rec)
    return out


# ---------- 计算 ----------

def planned_ratio(t, d):
    ps, pe = t["ps"], t["pe"]
    if ps is None or pe is None:
        return None
    if d <= ps:
        return 0.0
    if d >= pe:
        return 1.0
    span = (pe - ps).days
    if span <= 0:
        return 1.0
    return (d - ps).days / span


def task_compute(t, today):
    bac = t["bac"] or 0.0
    pr = planned_ratio(t, today)
    t["pl_pct"] = pr
    t["pv"] = None if pr is None else pr * bac
    t["ev"] = None if t["pct"] is None else t["pct"] * bac
    pv = t["pv"] or 0.0
    ev = t["ev"] or 0.0
    ac = t["ac"]
    t["sv"] = ev - pv if t["pv"] is not None else None
    t["cv"] = (ev - ac) if ac is not None else None
    t["spi"] = (ev / pv) if pv > 0 else None
    t["cpi"] = (ev / ac) if (ac is not None and ac > 0) else None
    t["sv_pct"] = (t["sv"] / pv) if (t["sv"] is not None and pv > 0) else None
    t["cv_pct"] = (t["cv"] / ev) if (t["cv"] is not None and ev > 0) else None
    if t["cpi"]:
        t["eac"] = bac / t["cpi"]
    elif ac is not None:
        t["eac"] = ac + (bac - ev)
    else:
        t["eac"] = None
    t["etc"] = (t["eac"] - ac) if (t["eac"] is not None and ac is not None) else None
    t["vac"] = (bac - t["eac"]) if t["eac"] is not None else None
    denom = bac - (ac or 0.0)
    t["tcpi"] = ((bac - ev) / denom) if (ac is not None and abs(denom) > 1e-9) else None
    # 状态
    if t["pct"] is None:
        t["state"] = "未填报"
    elif t["pct"] >= 1:
        t["state"] = "已完成"
    elif t["pct"] <= 0:
        t["state"] = "未开始" if (t["asz"] is None or t["asz"] > today) else "已开工未报进度"
    else:
        t["state"] = "进行中"
    if t["state"] != "已完成" and t["pe"] is not None and today > t["pe"]:
        t["late"] = (today - t["pe"]).days
    else:
        t["late"] = None
    return t


def wp_of(wbs):
    s = str(wbs or "").strip()
    if not s:
        return "未填"
    if "." in s:
        return s.split(".")[0]
    return s[:2]


def agg(ts):
    bac = sum(t["bac"] or 0 for t in ts)
    pv = sum(t["pv"] for t in ts if t["pv"] is not None)
    ev = sum(t["ev"] for t in ts if t["ev"] is not None)
    acs = [t["ac"] for t in ts if t["ac"] is not None]
    ac = sum(acs)
    miss_ac = sum(1 for t in ts if t["ac"] is None)
    miss_pv = sum(1 for t in ts if t["pv"] is None)
    sv = ev - pv
    cv = ev - ac
    spi = (ev / pv) if pv > 0 else None
    cpi = (ev / ac) if ac > 0 else None
    if cpi:
        eac = bac / cpi
    else:
        eac = ac + (bac - ev) if ac else None
    etc = (eac - ac) if eac is not None else None
    vac = (bac - eac) if eac is not None else None
    denom = bac - ac
    tcpi = ((bac - ev) / denom) if abs(denom) > 1e-9 else None
    return {"n": len(ts), "bac": bac, "pv": pv, "ev": ev, "ac": ac, "sv": sv, "cv": cv,
            "spi": spi, "cpi": cpi, "eac": eac, "etc": etc, "vac": vac, "tcpi": tcpi,
            "sv_pct": (sv / pv) if pv > 0 else None,
            "cv_pct": (cv / ev) if ev > 0 else None,
            "miss_ac": miss_ac, "miss_pv": miss_pv}


# ---------- 预警 ----------

ALERT_RULE = {
    "进度滞后": ("高", "SPI 低于 0.95：花的钱和排的工没换成相应的完成量。查关键路径上的卡点，必要时加人或砍范围。"),
    "成本超支": ("高", "CPI 低于 0.95：同样的工作量花了更多的钱。查变更、返工和人工单价，别再按原预算往下花。"),
    "进度偏差超 10%": ("中", "SV/PV 落后计划超过 10%：进度和计划脱节。把落后任务单列，重排剩余工期的先后顺序。"),
    "成本偏差超 10%": ("中", "CV/EV 落后超过 10%：成本偏离完成量。核对已发生但没入账的费用，再决定要不要动用预备费。"),
    "完成比例超 100%": ("中", "完成比例写着超过 100%：数据有误或没走变更。改正比例，超出部分按变更单补预算。"),
    "完成比例是负数": ("高", "完成比例是负数：这一行的 PV、EV 和偏差全是错的，先改数据再看结论。"),
    "已完成未填 AC": ("中", "任务已经 100% 完成但实际成本空着：EV 有、AC 没有，CPI 和 EAC 会算歪。补上这笔实际成本。"),
}


def build_alerts(items):
    out = []
    for t in items:
        if not t["wbs"] and not t["name"]:
            continue
        hits = []
        ok_pct = t["pct"] is not None and 0.0 <= t["pct"] <= 1.0 + 1e-9
        if ok_pct and not t.get("pct_filled"):
            if t["spi"] is not None and t["spi"] < SPI_ALERT:
                hits.append(("进度滞后", f"SPI {t['spi']:.2f}，低于 {SPI_ALERT}；PV {money(t['pv'])}，EV {money(t['ev'])}"))
            if t["cpi"] is not None and t["cpi"] < CPI_ALERT:
                hits.append(("成本超支", f"CPI {t['cpi']:.2f}，低于 {CPI_ALERT}；EV {money(t['ev'])}，AC {money(t['ac'])}"))
            if t["sv_pct"] is not None and t["sv_pct"] < -DEV_ALERT:
                hits.append(("进度偏差超 10%", f"SV {money(t['sv'])}，SV/PV {pct(t['sv_pct'])}，落后超过 10%"))
            if t["cv_pct"] is not None and t["cv_pct"] < -DEV_ALERT:
                hits.append(("成本偏差超 10%", f"CV {money(t['cv'])}，CV/EV {pct(t['cv_pct'])}，落后超过 10%"))
        if t["pct"] is not None and t["pct"] > 1.0 + 1e-9:
            hits.append(("完成比例超 100%", f"完成比例 {pct(t['pct'])}，超过 100%"))
        if t["pct"] is not None and t["pct"] < -1e-9:
            hits.append(("完成比例是负数", f"完成比例 {pct(t['pct'])}，EV 和各项偏差都算错"))
        if t["pct"] is not None and t["pct"] >= 1.0 - 1e-9 and t["ac"] is None:
            hits.append(("已完成未填 AC", "完成比例 100%，但实际成本 AC 空着"))
        for kind, detail in hits:
            lv, advice = ALERT_RULE[kind]
            if kind in ("进度滞后", "成本超支"):
                v = t["spi"] if kind == "进度滞后" else t["cpi"]
                lv = "高" if (v is not None and v < 0.90) else "中"
            impact = abs((t["bac"] or 0) * max(abs(t["sv_pct"] or 0), abs(t["cv_pct"] or 0)))
            if impact == 0:
                impact = abs(t["bac"] or 0) * 0.01
            out.append({"lv": lv, "wbs": t["wbs"], "name": t["name"], "kind": kind,
                        "detail": detail, "advice": advice, "impact": impact, "row": t["row"]})
    out.sort(key=lambda a: (0 if a["lv"] == "高" else 1, -a["impact"]))
    return out


# ---------- S 曲线 ----------

def accrue(t, final, w, today):
    if final is None:
        return 0.0
    s = t["asz"] or t["ps"]
    if s is None:
        return 0.0
    e = t["ae"] or today
    if e < s:
        e = s
    if w < s:
        return 0.0
    if w >= e or e == s:
        return float(final)
    return float(final) * (w - s).days / (e - s).days


def week_series(items, today):
    starts = [t["ps"] for t in items if t["ps"]]
    if not starts:
        return []
    ends = [t["pe"] for t in items if t["pe"]]
    lo = min(starts)
    hi = max(ends + [today])
    cur = lo - timedelta(days=lo.weekday())
    rows, k = [], 0
    while cur <= hi:
        w = cur + timedelta(days=6)
        pv = sum((planned_ratio(t, w) or 0) * (t["bac"] or 0) for t in items)
        ev = sum(accrue(t, t["ev"], w, today) for t in items)
        ac = sum(accrue(t, t["ac"], w, today) for t in items)
        base = sum(t["bac"] or 0 for t in items)
        rows.append({"no": k + 1, "week": w, "pv": pv, "ev": ev, "ac": ac,
                     "pv_pct": (pv / base) if base else None,
                     "ev_pct": (ev / base) if base else None})
        cur += timedelta(days=7)
        k += 1
    return rows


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


# ---------- Excel ----------

def write_xlsx(out, proj, today, src, items, total, wps, alerts, weeks):
    from openpyxl import Workbook
    from openpyxl.chart import LineChart, Reference
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    grey = PatternFill("solid", fgColor="EDEDED")
    title_font = Font(bold=True, size=13)

    def head_row(ws, r, head, widths):
        for j, h in enumerate(head, 1):
            c = ws.cell(r, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w

    wb = Workbook()

    # ---- 任务明细 ----
    ws = wb.active
    ws.title = "任务明细"
    ws["A1"] = f"挣值分析·任务明细（项目：{proj}　基准日 {today.isoformat()}　来源：{src}）"
    ws["A1"].font = title_font
    head = ["序号", "WBS", "任务名", "计划开始", "计划结束", "预算 BAC", "实际开始", "实际结束",
            "完成比例", "实际成本 AC", "计划完成比例", "PV", "EV", "SV", "CV", "SPI", "CPI",
            "EAC", "ETC", "VAC", "TCPI", "状态", "预警"]
    widths = [5, 9, 24, 11, 11, 12, 11, 11, 10, 12, 12, 12, 12, 12, 12, 8, 8, 12, 12, 12, 8, 12, 30]
    head_row(ws, 3, head, widths)
    ws.freeze_panes = "D4"
    kinds = {(a["row"], a["kind"]) for a in alerts}
    rows = sorted(items, key=lambda t: (t["wbs"] or "zzz", t["row"]))
    for r, t in enumerate(rows, 4):
        kinds_here = [a["kind"] for a in alerts if a["row"] == t["row"]]
        vals = [r - 3, t["wbs"], t["name"], t["ps"], t["pe"], t["bac"], t["asz"], t["ae"],
                t["pct"], t["ac"], t["pl_pct"], t["pv"], t["ev"], t["sv"], t["cv"],
                t["spi"], t["cpi"], t["eac"], t["etc"], t["vac"], t["tcpi"],
                t["state"] + (f"（超期 {t['late']} 天）" if t["late"] else ""),
                "；".join(dict.fromkeys(kinds_here))]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (4, 5, 7, 8):
                c.number_format = "yyyy-mm-dd"
            elif j in (6, 10, 12, 13, 14, 15, 18, 19, 20):
                c.number_format = "#,##0"
            elif j in (9, 11):
                c.number_format = "0%"
            elif j in (16, 17, 21):
                c.number_format = "0.00"
            if j in (1, 9, 11, 16, 17, 22):
                c.alignment = Alignment(horizontal="center")
        if t["pct"] is not None and t["pct"] > 1:
            ws.cell(r, 9).fill = red
        if t["ac"] is None:
            ws.cell(r, 10).fill = yellow
        if t["late"]:
            ws.cell(r, 22).fill = red
        if t["spi"] is not None and t["spi"] < SPI_ALERT:
            ws.cell(r, 16).fill = red
        if t["cpi"] is not None and t["cpi"] < CPI_ALERT:
            ws.cell(r, 17).fill = red
        if any(k == "进度偏差超 10%" for k in kinds_here):
            ws.cell(r, 14).fill = yellow
        if any(k == "成本偏差超 10%" for k in kinds_here):
            ws.cell(r, 15).fill = yellow
    note = ws.cell(len(rows) + 6, 1,
                   "说明：计划完成比例按工期线性算；PV = 计划完成比例 × BAC，EV = 完成比例 × BAC；"
                   "SPI = EV / PV，CPI = EV / AC；EAC = BAC / CPI（CPI 为 0 时按 AC + (BAC − EV)），"
                   "ETC = EAC − AC，VAC = BAC − EAC，TCPI = (BAC − EV) / (BAC − AC)。")
    note.font = Font(size=9, color="666666")
    ws.merge_cells(start_row=len(rows) + 6, start_column=1, end_row=len(rows) + 6, end_column=14)

    # ---- 项目汇总 ----
    ws2 = wb.create_sheet("项目汇总")
    ws2["A1"] = f"挣值分析·项目汇总（{proj}　基准日 {today.isoformat()}）"
    ws2["A1"].font = title_font
    ws2["A2"] = (f"任务 {total['n']} 个、工作包 {len(wps)} 个；预算 BAC 合计 {money(total['bac'])}，"
                 f"PV {money(total['pv'])}、EV {money(total['ev'])}、AC {money(total['ac'])}。"
                 f"按 SPI 和 CPI 双指标判断：{'进度落后' if (total['spi'] or 1) < 1 else '进度正常或超前'}、"
                 f"{'成本超支' if (total['cpi'] or 1) < 1 else '成本正常或节约'}。")
    ws2["A2"].font = Font(size=9, color="666666")
    head_row(ws2, 4, ["指标", "数值", "怎么读"], [16, 16, 66])
    kpi = [
        ("预算 BAC", total["bac"], "批准的总预算，后面所有指标的基准"),
        ("PV 计划价值", total["pv"], "到基准日按计划应该完成多少（计划完成比例 × BAC）"),
        ("EV 挣值", total["ev"], "到基准日实际完成多少（完成比例 × BAC）"),
        ("AC 实际成本", total["ac"], "到基准日实际花掉多少"),
        ("SV 进度偏差", total["sv"], "EV − PV，负数是落后"),
        ("CV 成本偏差", total["cv"], "EV − AC，负数是超支"),
        ("SPI 进度绩效", total["spi"], "EV / PV，小于 1 是落后，0.95 以下预警"),
        ("CPI 成本绩效", total["cpi"], "EV / AC，小于 1 是超支，0.95 以下预警"),
        ("EAC 完工估算", total["eac"], "BAC / CPI，照现在这个效率干完要花多少"),
        ("ETC 完工尚需", total["etc"], "EAC − AC，还要再花多少"),
        ("VAC 完工偏差", total["vac"], "BAC − EAC，负数表示预计超预算"),
        ("TCPI 完工绩效", total["tcpi"], "(BAC − EV) / (BAC − AC)，剩下每一块钱要干出多少活"),
    ]
    for i, (k, v, d) in enumerate(kpi, 5):
        ws2.cell(i, 1, k).font = Font(bold=True)
        c = ws2.cell(i, 2, round(v, 2) if isinstance(v, float) else v)
        c.number_format = "0.00" if k.startswith(("SPI", "CPI", "TCPI")) else "#,##0"
        ws2.cell(i, 3, d).font = Font(size=9, color="666666")
    r0 = 5 + len(kpi) + 2
    ws2.cell(r0, 1, "按工作包（WBS 前两位，分级编码取第一级）").font = Font(bold=True, size=11)
    head_row(ws2, r0 + 1,
             ["工作包", "任务数", "BAC", "PV", "EV", "AC", "SV", "CV", "SPI", "CPI", "EAC", "占总预算"],
             [10, 8, 13, 13, 13, 13, 13, 13, 8, 8, 13, 10])
    for i, w in enumerate(wps, r0 + 2):
        vals = [w["wp"], w["n"], w["bac"], w["pv"], w["ev"], w["ac"], w["sv"], w["cv"],
                w["spi"], w["cpi"], w["eac"], (w["bac"] / total["bac"]) if total["bac"] else None]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i, j, round(v, 2) if isinstance(v, float) and j in (9, 10) else v)
            if j in (3, 4, 5, 6, 7, 8, 11):
                c.number_format = "#,##0"
            elif j in (9, 10):
                c.number_format = "0.00"
            elif j == 12:
                c.number_format = "0%"
    ws2.freeze_panes = "B6"

    # ---- S 曲线 ----
    ws3 = wb.create_sheet("S曲线")
    ws3["A1"] = "挣值分析·S 曲线数据（按周；PV 按计划线性铺开，EV / AC 按实际起止线性分摊到基准日）"
    ws3["A1"].font = title_font
    head_row(ws3, 3, ["周序", "周末（截至）", "PV", "EV", "AC", "PV 占 BAC", "EV 占 BAC"],
             [7, 14, 14, 14, 14, 11, 11])
    for i, w in enumerate(weeks, 4):
        vals = [w["no"], w["week"], round(w["pv"], 2), round(w["ev"], 2), round(w["ac"], 2),
                w["pv_pct"], w["ev_pct"]]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(i, j, v)
            if j == 2:
                c.number_format = "yyyy-mm-dd"
            elif j in (3, 4, 5):
                c.number_format = "#,##0"
            elif j in (6, 7):
                c.number_format = "0%"
    if weeks:
        ch = LineChart()
        ch.title = "S 曲线：PV / EV / AC"
        ch.y_axis.title = "累计金额"
        ch.x_axis.title = "周末"
        ch.height, ch.width = 10, 24
        n = len(weeks)
        ch.add_data(Reference(ws3, min_col=3, max_col=5, min_row=3, max_row=n + 3), titles_from_data=True)
        ch.set_categories(Reference(ws3, min_col=2, min_row=4, max_row=n + 3))
        ch.y_axis.delete = False
        ch.x_axis.delete = False
        ws3.add_chart(ch, "I3")
    ws3.freeze_panes = "C4"

    # ---- 预警清单 ----
    ws4 = wb.create_sheet("预警清单")
    ws4["A1"] = f"挣值分析·预警清单（{len(alerts)} 条）"
    ws4["A1"].font = title_font
    ws4["A2"] = "排序：先按等级（高在前），同一等级按影响金额从大到小。"
    ws4["A2"].font = Font(size=9, color="666666")
    head_row(ws4, 4, ["序号", "等级", "WBS", "任务", "预警类型", "说明", "建议"],
             [5, 7, 9, 24, 16, 44, 60])
    for i, a in enumerate(alerts, 5):
        vals = [i - 4, a["lv"], a["wbs"], a["name"], a["kind"], a["detail"], a["advice"]]
        for j, v in enumerate(vals, 1):
            c = ws4.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=j in (6, 7))
        if a["lv"] == "高":
            for j in (2, 5):
                ws4.cell(i, j).fill = red
        else:
            for j in (2, 5):
                ws4.cell(i, j).fill = yellow
    if not alerts:
        ws4.cell(5, 1, "没有触发预警的任务。")
    ws4.freeze_panes = "A5"

    wb.save(out)


# ---------- Word ----------

def write_docx(out, proj, today, src, total, wps, alerts, weeks):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor

    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(11)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")

    def para(text="", bold=False, size=11, center=False, color=None, label=None, font="宋体"):
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.35
        p.paragraph_format.space_after = Pt(5)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.JUSTIFY
        if label:
            r = p.add_run(label)
            r.bold = True
            r.font.size = Pt(size)
            r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r = p.add_run(text)
        r.bold = bold
        r.font.size = Pt(size)
        if color:
            r.font.color.rgb = RGBColor(*color)
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        return p

    def heading(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(text)
        r.bold = True
        r.font.size = Pt(13)
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "黑体")
        return p

    def table(head, rows, widths=None):
        t = doc.add_table(rows=1, cols=len(head))
        t.style = "Table Grid"
        for i, h in enumerate(head):
            cell = t.rows[0].cells[i]
            cell.text = ""
            r = cell.paragraphs[0].add_run(h)
            r.bold = True
            r.font.size = Pt(10)
            r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "黑体")
        for row in rows:
            cells = t.add_row().cells
            for i, v in enumerate(row):
                cells[i].text = ""
                r = cells[i].paragraphs[0].add_run("" if v is None else str(v))
                r.font.size = Pt(10)
                r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
        return t

    para("项目挣值分析简报", bold=True, size=18, center=True, font="黑体")
    para(f"项目：{proj}　基准日：{today.isoformat()}　数据来源：{src}", size=10, center=True,
         color=(0x66, 0x66, 0x66))
    para("")

    heading("一、总体状态")
    spi, cpi = total["spi"], total["cpi"]
    if spi is None or cpi is None:
        judge = "任务还没开工或数据不足，PV / AC 为 0，绩效指标算不出来。先补齐实际成本和计划日期再分析。"
    elif spi >= 1 and cpi >= 1:
        judge = "进度和成本都在计划之内，保持现在的节奏。"
    elif spi >= 1 and cpi < 1:
        judge = "进度正常或超前，但成本超支，钱花得比活干得快，重点查成本和变更。"
    elif spi < 1 and cpi >= 1:
        judge = "成本控制得住，但进度落后，重点查关键路径上的卡点。"
    else:
        judge = "进度落后且成本超支，是最需要马上处理的情况，先看下面的预警清单。"
    para(judge)
    table(["指标", "数值", "怎么读"], [
        ["预算 BAC", money(total["bac"]), "批准的总预算"],
        ["PV 计划价值", money(total["pv"]), "到基准日按计划应该完成的价值"],
        ["EV 挣值", money(total["ev"]), "到基准日实际完成的价值"],
        ["AC 实际成本", money(total["ac"]), "到基准日实际花掉的钱"],
        ["SV 进度偏差", f"{money(total['sv'])}（{pct(total['sv_pct'])}）" if total["sv_pct"] is not None
         else money(total["sv"]), "EV − PV，负数是落后"],
        ["CV 成本偏差", f"{money(total['cv'])}（{pct(total['cv_pct'])}）" if total["cv_pct"] is not None
         else money(total["cv"]), "EV − AC，负数是超支"],
        ["SPI 进度绩效", ratio(spi), "EV / PV，小于 1 落后，0.95 以下预警"],
        ["CPI 成本绩效", ratio(cpi), "EV / AC，小于 1 超支，0.95 以下预警"],
    ], None)

    heading("二、偏差原因（待填）")
    para("下表按影响金额列出最需要说明的任务。原因和措施由项目经理在例会上补全；"
         "填不出来的，说明这个偏差还没有人真正查过。", size=10, color=(0x66, 0x66, 0x66))
    top = alerts[:8]
    if top:
        table(["任务", "预警类型", "具体情况", "原因（待填）", "措施（待填）", "责任人（待填）"],
              [[f"{a['wbs']} {a['name']}".strip(), a["kind"], a["detail"], "", "", ""] for a in top])
    else:
        para("没有触发预警的任务，这一节可以不填。")

    heading("三、预测完工成本")
    para(f"按现在的成本效率（CPI {ratio(cpi)}）推算，完工估算 EAC 为 {money(total['eac'])}，"
         f"还要再花 ETC {money(total['etc'])}，相对预算 {money(total['bac'])} 的偏差 VAC 是 {money(total['vac'])}。"
         if total["eac"] is not None else "实际成本数据不足，完工估算算不出来。")
    if total["tcpi"] is not None:
        tcpi = total["tcpi"]
        if tcpi > 1.1:
            para(f"TCPI 为 {tcpi:.2f}：要在剩余预算内完工，剩下的钱每一块都得干出 {tcpi:.2f} 块的活，"
                 "不调预算或砍范围基本做不到。")
        elif tcpi > 1:
            para(f"TCPI 为 {tcpi:.2f}：剩余工作要稍微提效才能在预算内完工，还有回旋余地。")
        else:
            para(f"TCPI 为 {tcpi:.2f}：按现在的预算，剩余工作不需要额外提效。")
    table(["指标", "数值", "说明"], [
        ["EAC 完工估算", money(total["eac"]), "BAC / CPI，照现在的效率干完的总成本"],
        ["ETC 完工尚需", money(total["etc"]), "EAC − AC，从现在起还要花多少"],
        ["VAC 完工偏差", money(total["vac"]), "BAC − EAC，负数是预计超预算"],
        ["TCPI 完工绩效", ratio(total["tcpi"]), "(BAC − EV) / (BAC − AC)，剩余资金的使用效率要求"],
    ])

    heading("四、建议")
    sug = []
    if total["spi"] is not None and total["spi"] < SPI_ALERT:
        sug.append(f"进度 SPI 为 {total['spi']:.2f}，落后约 {abs(1 - total['spi']) * 100:.0f}%。"
                   "把关键路径上的任务单列出来，逐条定恢复措施和新的完成日；范围能砍的先砍。")
    if total["cpi"] is not None and total["cpi"] < CPI_ALERT:
        sug.append(f"成本 CPI 为 {total['cpi']:.2f}，同样的活多花了约 {(1 / total['cpi'] - 1) * 100:.0f}%。"
                   "查变更单、返工和加班费，确认已发生未入账的费用有没有漏。")
    if total["vac"] is not None and total["vac"] < 0:
        sug.append(f"预计超预算 {money(abs(total['vac']))}，提前走预算调整或预备费申请，别等到年底才发现。")
    if any(a["kind"] == "已完成未填 AC" for a in alerts):
        sug.append("有任务完成比例 100% 却没填实际成本，先把 AC 补齐，否则 CPI 和 EAC 都会被高估。")
    if any(a["kind"] == "完成比例超 100%" for a in alerts):
        sug.append("完成比例超过 100% 的任务要先改正数据；确实是范围增加的，补变更单和预算。")
    if not sug:
        sug.append("各项指标在阈值之内，按周继续跟踪即可。")
    sug.append("下一周期只做三件事：补全 AC、更新完成比例、把 SPI/CPI 低于 0.95 的任务逐条过一遍。")
    for s in sug:
        p = doc.add_paragraph(style="List Bullet")
        r = p.add_run(s)
        r.font.size = Pt(11)
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")

    para("")
    para(DISCLAIM, size=9, color=(0x66, 0x66, 0x66))
    doc.save(out)


# ---------- 读取 ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError(f"--today 认不出这个日期：{a.today}；写成 2026-12-05")
        return d
    return date.today()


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
        raise hk.UserError("这个文件里没找到表头：第一行写列名（WBS、任务名、计划开始、计划结束、预算、完成比例、实际成本）")
    _, sheet, rows, hrow, cols = best
    if not {"wbs", "name"} & set(cols):
        raise hk.UserError("没认出任务列：表头要有 WBS 或任务名，还要有计划开始、计划结束、预算")
    items = parse_tasks(rows, hrow, cols)
    if not items:
        raise hk.UserError("表头下面没有数据行")
    today = base_date(a)
    for t in items:
        task_compute(t, today)
    return f, sheet, cols, items, today


def check_rows(items, cols, today):
    prob = []

    def add(lv, where, what, fix):
        prob.append((lv, where, what, fix))

    for role in ("wbs", "name", "ps", "pe", "bac", "pct", "ac"):
        if role not in cols:
            lv = "✘" if role in ("ps", "pe", "bac") else "⚠"
            add(lv, "表头", f"没认出「{ROLE_NAME[role]}」这一列", f"表头加一列「{ROLE_NAME[role]}」，写法参照示例表")

    seen = {}
    for t in items:
        tag = t["wbs"] or f"第 {t['row']} 行"
        for role, raw in t["bad"]:
            add("✘", tag, f"{DATE_FIELDS[role]}「{raw}」认不出日期",
                "写成 2026-12-05、2026/12/5、2026年12月5日 或 20261205")
        if t["pct"] is not None and t["pct"] > 1.0 + 1e-9:
            add("⚠", tag, f"完成比例 {pct(t['pct'])}，超过 100%",
                "改成实际比例；确实是范围增加，补变更单并把增加的预算加进 BAC")
        if t["pct"] is not None and t["pct"] < -1e-9:
            add("✘", tag, f"完成比例 {pct(t['pct'])}，是负数", "改成 0 到 100% 之间的数")
        if t["pct"] is None and not t.get("pct_filled"):
            add("⚠", tag, "完成比例没填", "填 0–100 的数（写 60、60% 或 0.6 都认）")
        if t.get("pct_filled"):
            add("⚠", tag, "完成比例没填但填了实际结束日", "按 100% 算了；补上完成比例更准")
        if t["ac"] is None:
            add("⚠", tag, "实际成本 AC 空着", "没花钱就填 0；填了自己记的累计实际成本，别留空")
        if t["bac"] is None:
            add("✘", tag, "预算 BAC 没填", "填这个任务的批准预算")
        elif t["bac"] <= 0:
            add("✘", tag, f"预算 BAC 是 {money(t['bac'])}", "改成大于 0 的数，0 预算会让 SPI 和 CPI 失真")
        if t["ps"] and t["pe"] and t["pe"] < t["ps"]:
            add("✘", tag, f"计划结束 {fmt_d(t['pe'])} 早于计划开始 {fmt_d(t['ps'])}",
                "两个日期填反了，对调过来；工期为 0 的任务在挣值里没法按进度铺开")
        if t["asz"] and t["ps"] and (t["ps"] - t["asz"]).days > EARLY_START_DAYS:
            add("⚠", tag, f"实际开始 {fmt_d(t['asz'])} 比计划开始 {fmt_d(t['ps'])} 早 {(t['ps'] - t['asz']).days} 天",
                "确认是不是提前开工；提前开工的话计划开始日要改过来，不然 PV 会少算")
        if t["asz"] and t["ae"] and t["ae"] < t["asz"]:
            add("✘", tag, f"实际结束 {fmt_d(t['ae'])} 早于实际开始 {fmt_d(t['asz'])}", "两个日期填反了，对调")
        if t["wbs"]:
            seen.setdefault(t["wbs"], []).append(t["row"])
    for wbs, rows in seen.items():
        if len(rows) > 1:
            add("⚠", wbs, f"WBS 重复：第 {'、'.join(str(r) for r in rows)} 行都是「{wbs}」",
                "每个任务一个唯一编码；拆分的任务用 2.1.1、2.1.2 这样的子编码")
    starts = [t["ps"] for t in items if t["ps"]]
    if starts and today < min(starts):
        add("⚠", "整体", f"基准日 {today.isoformat()} 早于所有任务的计划开始（最早 {fmt_d(min(starts))}）",
            "基准日之后才有活，PV 全是 0；开工后再分析，或用 --today 指定一个分析日")
    return prob


# ---------- 子命令 ----------

def cmd_analyze(a):
    f, sheet, cols, items, today = load(a)
    proj = getattr(a, "project", None) or f.stem
    total = agg(items)
    groups = {}
    for t in items:
        groups.setdefault(wp_of(t["wbs"]), []).append(t)
    wps = []
    for k in sorted(groups):
        g = agg(groups[k])
        g["wp"] = k
        wps.append(g)
    alerts = build_alerts(items)
    weeks = week_series(items, today)

    outdir = Path(a.out_dir).expanduser() if getattr(a, "out_dir", None) else Path(".")
    xlsx = hk.new_path(outdir / "挣值分析.xlsx")
    docx = hk.new_path(outdir / "项目简报.docx")
    write_xlsx(xlsx, proj, today, f.name, items, total, wps, alerts, weeks)
    write_docx(docx, proj, today, f.name, total, wps, alerts, weeks)

    hi = sum(1 for x in alerts if x["lv"] == "高")
    mid = len(alerts) - hi
    print(f"挣值分析：{f.name}（工作表「{sheet}」）　项目：{proj}　基准日 {today.isoformat()}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    print(f"读出 {len(items)} 个任务、{len(wps)} 个工作包，预算 BAC 合计 {money(total['bac'])}")
    if total["miss_ac"]:
        print(f"  注意：{total['miss_ac']} 个任务没填 AC，汇总时按 0 算，CPI 会偏高")
    if total["miss_pv"]:
        print(f"  注意：{total['miss_pv']} 个任务缺计划日期，PV 算不出来，没进汇总")
    print()

    print("一、项目总体")
    print(f"  PV {money(total['pv'])}　EV {money(total['ev'])}　AC {money(total['ac'])}")
    print(f"  SV {money(total['sv'])}（{pct(total['sv_pct'])}）　CV {money(total['cv'])}（{pct(total['cv_pct'])}）")
    print(f"  SPI {ratio(total['spi'])}　CPI {ratio(total['cpi'])}")
    print(f"  EAC {money(total['eac'])}　ETC {money(total['etc'])}　VAC {money(total['vac'])}　TCPI {ratio(total['tcpi'])}")
    if total["spi"] is not None and total["cpi"] is not None:
        if total["spi"] < 1:
            w1 = f"落后 {(1 - total['spi']) * 100:.1f}%"
        else:
            w1 = f"超前 {(total['spi'] - 1) * 100:.1f}%"
        if total["cpi"] < 1:
            w2 = f"超支 {(1 / total['cpi'] - 1) * 100:.1f}%"
        else:
            w2 = f"节约 {(1 - 1 / total['cpi']) * 100:.1f}%"
        print(f"  判定：进度{w1}（SPI {total['spi']:.2f}），成本{w2}（CPI {total['cpi']:.2f}）")
    print()

    print("二、按工作包")
    print_table(["工作包", "任务", "BAC", "PV", "EV", "AC", "SPI", "CPI"],
                [[w["wp"], w["n"], money(w["bac"]), money(w["pv"]), money(w["ev"]), money(w["ac"]),
                  ratio(w["spi"]), ratio(w["cpi"])] for w in wps])
    print()

    print(f"三、预警 {len(alerts)} 条（高 {hi}、中 {mid}）")
    for i, x in enumerate(alerts[:10], 1):
        print(f"  {i}. [{x['lv']}] {x['wbs']} {x['name']}：{x['kind']}")
        print(f"     {x['detail']}")
    if len(alerts) > 10:
        print(f"  …… 其余 {len(alerts) - 10} 条见 Excel 的「预警清单」")
    if not alerts:
        print("  没有触发预警的任务。")
    print()
    print("文件：")
    print(f"  {xlsx}（任务明细、项目汇总、S 曲线、预警清单）")
    print(f"  {docx}（总体状态、偏差原因待填、完工预测、建议）")
    print(f"S 曲线 {len(weeks)} 个周点，Excel 里已经画好折线图。")
    print("下一步：把预警清单里「高」的先过一遍，偏差原因填进 Word 简报。")
    return 0


def cmd_check(a):
    f, sheet, cols, items, today = load(a)
    prob = check_rows(items, cols, today)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]

    print(f"挣值数据检查：{f.name}（工作表「{sheet}」）　{len(items)} 个任务　基准日 {today.isoformat()}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    print()

    def dump(rows, tag, head):
        if not rows:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(rows)}）")
        for i, (lv, where, what, fix) in enumerate(rows, 1):
            print(f"  {i}. {where}　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话 PV、EV、CPI 和完工预测都会算歪")
    print()
    dump(warn, "⚠", "留意：数据不完整或对不上")
    print()
    print(f"合计：{len(items)} 个任务，✘ {len(bad)} 条，⚠ {len(warn)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 analyze；不然预警清单和 EAC 都不可信。")
    else:
        print("✘ 没有；可以跑 analyze 出挣值分析表和项目简报。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)

    def d(n):
        return today + timedelta(days=int(n))

    head = ["WBS", "任务名", "计划开始", "计划结束", "预算 BAC", "实际开始", "实际结束",
            "完成比例", "实际成本 AC"]
    rows = [
        ["1.1", "需求调研", d(-70), d(-55), 80000, d(-70), d(-56), 100, 76000],
        ["1.2", "需求评审", d(-55), d(-45), 40000, d(-54), d(-44), 100, 42000],
        ["1.3", "方案设计", d(-45), d(-25), 120000, d(-44), d(-26), 100, 130000],
        ["1.4", "设计确认", d(-25), d(-15), 50000, d(-25), d(-18), 120, 58000],       # 完成比例超 100%
        ["2.1", "接口开发", d(-30), d(-5), 150000, d(-28), None, 85, 140000],
        ["2.2", "前端开发", d(-30), d(-3), 180000, d(-25), None, -5, 60000],          # 完成比例是负数
        ["2.3", "后端联调", d(-10), d(10), 90000, d(-10), None, 100, None],           # 100% 但 AC 空
        ["3.1", "单元测试", d(10), d(5), 60000, None, None, 0, 0],                    # 计划结束早于开始
        ["3.2", "集成测试", d(5), d(25), 70000, d(-15), None, 30, 25000],             # 实际开始早于计划 20 天
        ["4.1", "上线准备", d(25), d(35), 50000, None, None, 0, 0],
        ["4.1", "用户培训", d(35), d(45), 30000, None, None, 0, 0],                   # WBS 重复
        ["4.2", "验收交付", d(45), d(55), 40000, None, None, 0, 0],
    ]
    wb = Workbook()
    ws = wb.active
    ws.title = "项目任务"
    ws["A1"] = "项目挣值分析任务表（示例，数字是编的）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = "一行一个任务；计划开始、计划结束、预算 BAC、完成比例、实际成本 AC 是关键列。表格里故意留了 6 处问题，跑 check 能查出来。"
    ws["A2"].font = Font(size=9, color="666666")
    fill = PatternFill("solid", fgColor="DCE6F1")
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, r in enumerate(rows, 5):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (3, 4, 6, 7) and isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
            elif j in (5, 9):
                c.number_format = "#,##0"
            elif j == 8:
                c.number_format = "0"
    for j, w in enumerate([9, 16, 12, 12, 12, 12, 12, 12, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C5"

    out = Path(a.out).expanduser() if a.out else Path(".")
    if out.suffix.lower() == ".xlsx":
        target = hk.new_path(out)
    else:
        target = hk.new_path(out / "挣值任务表.xlsx")
    wb.save(target)
    print(f"示例：{target}（{len(rows)} 个任务，按基准日 {today.isoformat()} 往前排）")
    print("故意留的问题：1.4 完成比例 120%、2.2 完成比例 -5%、2.3 完成 100% 但 AC 空、"
          "3.1 计划结束早于计划开始、3.2 实际开始比计划早 20 天、4.1 重复。")
    print("先跑 check，再跑 analyze。")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读任务表、能写挣值分析 Excel（含 S 曲线图）")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写项目简报 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ev.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("analyze", help="出挣值分析 Excel 和项目简报 Word")
    c.add_argument("file")
    c.add_argument("--today", help="基准日（默认今天），试数据时用")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--project", help="项目名称（默认用文件名）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查任务表：完成比例越界、AC 为空、日期倒挂、WBS 重复")
    c.add_argument("file")
    c.add_argument("--today", help="基准日（默认今天）")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="造一份 12 个任务的示例表，故意留 6 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天排示例日期（默认今天）")
    return hk.run(p, {"analyze": cmd_analyze, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
