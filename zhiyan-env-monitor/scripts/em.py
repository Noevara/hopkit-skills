"""环保监测数据核查：读监测记录（日期、排口、指标、实测值、限值、单位、监测方式），按月算均值、
最大值、最小值、超标次数和超标天数，按排口和指标对比限值，标月均超标、连续超标、数据缺失、
异常跳变；出核查 Excel（明细、按排口指标、超标清单、月报）和月度监测报告。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from collections import Counter
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("核查只按表里的实测值和限值算：限值以排污许可证、地方标准和环评批复为准，"
            "超标是否成立由监测机构和生态环境部门认定，本表只做核算提醒。")

JUMP = 0.50      # 相邻两次监测变化超过 50% 判异常跳变
RUN_GAP = 3      # 两次超标相隔不超过 3 天算连续超标


# ---------- 表头 ----------

ALIASES = {
    "date": ("日期", "监测日期", "采样日期", "监测时间", "采样时间", "时间", "检测日期", "监测日"),
    "port": ("排口", "排放口", "监测点", "点位", "排放口编号", "排口编号", "监测点位", "点位名称",
             "监测位置", "取样点"),
    "item": ("指标", "监测指标", "污染物", "项目", "监测项目", "污染因子", "因子", "参数", "检测项目"),
    "value": ("实测值", "监测值", "浓度", "实测浓度", "检测值", "测得值", "数值", "排放浓度",
              "监测结果", "日均值", "实测浓度值"),
    "limit": ("限值", "标准限值", "排放限值", "标准值", "许可限值", "控制值", "最高允许排放浓度",
              "限值浓度"),
    "unit": ("单位", "计量单位", "浓度单位"),
    "mode": ("监测方式", "方式", "类型", "监测类型", "数据来源", "监测类别", "监测性质"),
    "hours": ("超标时长", "时长", "持续时长", "小时数", "超标小时"),
    "note": ("备注", "说明", "备注说明"),
}

ROLE_ORDER = ["date", "port", "item", "value", "limit", "unit", "mode", "hours", "note"]

ROLE_NAME = {
    "date": "日期", "port": "排口", "item": "指标", "value": "实测值", "limit": "限值",
    "unit": "单位", "mode": "监测方式", "hours": "超标时长", "note": "备注",
}

ONLINE = ("在线", "自动", "连续", "CEMS", "在线监测", "自动监测", "在线设备")
MANUAL = ("手工", "人工", "手工监测", "送检", "委托", "实验室", "监测站", "第三方")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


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
    return len(cols) + (4 if "date" in cols else 0) + (4 if "value" in cols else 0) \
        + (3 if "item" in cols else 0) + (3 if "port" in cols else 0)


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
                out.append((name, rows[:30000]))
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
    s = str(v).strip().replace(",", "").replace("，", "").replace("%", "")
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定", "未检出",
                      "低于检出限", "ND", "nd"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千|mg/l|μg/l|ug/l|mg/m3|db)?", s.lower())
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def n2(x, nd=2):
    if x is None:
        return "—"
    s = f"{x:,.{nd}f}"
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return s


def pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def mode_of(v):
    t = norm(v)
    if not t:
        return ""
    if any(k.lower() in t for k in ONLINE):
        return "在线"
    if any(k.lower() in t for k in MANUAL):
        return "手工"
    return "?"


# ---------- 解析 ----------

def parse_records(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "bad": []}
        raw_port = str(g("port") or "").strip()
        raw_item = str(g("item") or "").strip()
        if raw_port in ("合计", "小计", "总计") or raw_item in ("合计", "小计", "总计"):
            continue
        rec["port"] = raw_port
        rec["item"] = raw_item
        rec["note"] = str(g("note") or "").strip()
        rec["mode_raw"] = str(g("mode") or "").strip()
        rec["mode"] = mode_of(rec["mode_raw"])
        rec["unit"] = str(g("unit") or "").strip()

        v = g("date")
        rec["date"] = parse_date(v)
        raw_d = str(v if v is not None else "").strip()
        if raw_d and rec["date"] is None:
            rec["bad"].append(("date", raw_d))
        rec["ym"] = rec["date"].strftime("%Y-%m") if rec["date"] else ""

        v = g("value")
        rec["val"] = to_num(v)
        raw_v = str(v if v is not None else "").strip()
        rec["val_raw"] = raw_v
        if rec["val"] is None and raw_v:
            rec["bad"].append(("value", raw_v))
        rec["limit"] = to_num(g("limit"))
        rec["hours"] = to_num(g("hours"))
        out.append(rec)
    return out


# ---------- 计算 ----------

def consecutive_runs(pairs):
    """pairs: [(日期, 是否超标)]，按日期合并（同一天有一次超标就算超标），
    相邻两次相隔不超过 RUN_GAP 天且都超标算连续，返回 [(起, 止, 次数)]"""
    per = {}
    for d, ex in pairs:
        if d is None:
            continue
        per[d] = per.get(d, False) or bool(ex)
    runs, start, last, length = [], None, None, 0
    for d in sorted(per):
        if per[d]:
            if length and (d - last).days <= RUN_GAP:
                length += 1
            else:
                if length:
                    runs.append((start, last, length))
                start, length = d, 1
            last = d
        else:
            if length:
                runs.append((start, last, length))
            start = last = None
            length = 0
    if length:
        runs.append((start, last, length))
    return runs


def summarize(recs, expect_days=None, limits=None):
    limits = limits or {}
    groups = {}
    for r in recs:
        if r["date"] is None:
            continue
        groups.setdefault((r["ym"], r["port"], r["item"]), []).append(r)

    out = []
    for (ym, port, item), rs in groups.items():
        rs = sorted(rs, key=lambda r: (r["date"], r["row"]))
        valid = [r for r in rs if r["val"] is not None]

        lv = limits.get(norm(item))
        cand = [r["limit"] for r in rs if r["limit"] is not None]
        if lv is None and cand:
            lv = Counter(cand).most_common(1)[0][0]

        prev = None
        for r in valid:
            if prev is not None and prev["val"] not in (None, 0):
                r["chg"] = (r["val"] - prev["val"]) / abs(prev["val"])
            else:
                r["chg"] = None
            prev = r

        dates_all = sorted({r["date"] for r in rs})
        dates_valid = sorted({r["date"] for r in valid})
        expect = expect_days or len(dates_all)
        complete = (len(dates_valid) / expect) if expect else None
        vals = [r["val"] for r in valid]
        mean = sum(vals) / len(vals) if vals else None
        mx = max(valid, key=lambda r: r["val"]) if valid else None
        mn = min(valid, key=lambda r: r["val"]) if valid else None
        exc = [r for r in valid if lv is not None and r["val"] > lv]
        exc_dates = sorted({r["date"] for r in exc})
        exc_rate = (len(exc_dates) / len(dates_valid)) if dates_valid else None
        hrs = [r["hours"] for r in exc if r["hours"] is not None]
        runs = consecutive_runs([(r["date"], (r["val"] > lv) if lv is not None else False)
                                 for r in valid])
        max_run = max([x[2] for x in runs], default=0)
        jumps = []
        prev = None
        for r in valid:
            if prev is not None and prev["val"] not in (None, 0):
                ch = (r["val"] - prev["val"]) / abs(prev["val"])
                if abs(ch) > JUMP:
                    jumps.append({"prev": prev["val"], "cur": r["val"], "chg": ch,
                                  "date": r["date"], "prev_date": prev["date"]})
            prev = r

        flags = []
        if lv is None:
            flags.append("没限值")
        if lv is not None and mean is not None and mean > lv:
            flags.append("月均超标")
        if max_run >= 2:
            flags.append("连续超标")
        if complete is not None and complete < 0.999:
            flags.append("数据缺失")
        if jumps:
            flags.append("异常跳变")
        if lv is not None and exc and "月均超标" not in flags:
            flags.append("有超标")

        out.append({
            "ym": ym, "port": port, "item": item, "unit": rs[0]["unit"],
            "unit_bad": len({r["unit"] for r in rs if r["unit"]}) > 1,
            "limit": lv, "limit_bad": len(set(cand)) > 1,
            "records": rs, "valid": valid, "n": len(rs), "n_valid": len(valid),
            "n_days": len(dates_valid),
            "expect": expect, "complete": complete,
            "dates_all": dates_all, "dates_valid": dates_valid,
            "mean": mean, "max": mx["val"] if mx else None, "max_date": mx["date"] if mx else None,
            "min": mn["val"] if mn else None, "min_date": mn["date"] if mn else None,
            "exc": exc, "exc_days": len(exc_dates), "exc_rate": exc_rate,
            "exc_hours": sum(hrs) if hrs else None,
            "runs": runs, "max_run": max_run, "jumps": jumps, "flags": flags,
        })
    out.sort(key=lambda g: (g["ym"], g["port"], g["item"]))
    return out


def validate(recs, groups):
    prob = []

    def add(lv, r, what, fix):
        prob.append((lv, f"{r['port'] or '（没写排口）'}·{r['item'] or '（没写指标）'}", r["row"],
                     what, fix))

    seen = {}
    for r in recs:
        if r["date"] and r["port"] and r["item"]:
            seen.setdefault((r["port"], r["item"], r["date"]), []).append(r)

    for r in recs:
        for role, raw in r["bad"]:
            if role == "date":
                add("✘", r, f"日期认不出：{raw}",
                    "改成 2026-03-05 这样（或 Excel 日期格式、2026年3月5日、20260305）；"
                    "只写「3月5号」认不出，要带年份")
            else:
                add("✘", r, f"实测值「{raw}」不是数字",
                    "只填数字（可带单位如 0.5mg/L）；确实没测出来的，这一格留空，别写「未检出」"
                    "——留空会计入应测没测，写文字会算成认不出")
        if not r["port"]:
            add("✘", r, "缺排口", "每一行都要有排口：按排口汇总、超标清单都靠它")
        if not r["item"]:
            add("✘", r, "缺指标", "每一行都要有指标：COD、氨氮、颗粒物、噪声……写法全表统一")
        if r["val"] is not None and r["val"] < 0:
            add("⚠", r, f"实测值是负数 {n2(r['val'])}", "浓度不可能是负的：核对是不是抄错或公式带错了符号")
        if not r["mode_raw"]:
            add("·", r, "没填监测方式", "填「在线」或「手工」：月报里要分开说在线数据和手工数据")
        elif r["mode"] == "?":
            add("⚠", r, f"监测方式「{r['mode_raw']}」认不出", "只认「在线」和「手工」两种，其他的归到这两类里")
        if r["date"] and r["port"] and r["item"]:
            same = seen.get((r["port"], r["item"], r["date"]), [])
            if len(same) > 1 and same[0] is r:
                rows = "、".join(str(x["row"]) for x in same)
                add("⚠", r, f"同一天同一指标重复监测（第 {rows} 行）",
                    "在线的多次读数保留没问题；手工监测重复填的，删掉一条，否则均值和超标次数会重复算")

    for g in groups:
        if g["limit"] is None:
            add("⚠", {"port": g["port"], "item": g["item"], "row": g["records"][0]["row"]},
                "这一组没有限值", "在「限值」列补上，或者运行时加 --limit 指标=数值；"
                "没有限值就判不了超标，只能看趋势")
        if g["limit_bad"]:
            add("⚠", {"port": g["port"], "item": g["item"], "row": g["records"][0]["row"]},
                "同一组的限值前后不一样", "同一排口同一指标限值要一致；标准变过的，按新标准重跑一遍")
        if g["unit_bad"]:
            add("⚠", {"port": g["port"], "item": g["item"], "row": g["records"][0]["row"]},
                f"同一组的单位不统一（{'、'.join(sorted({r['unit'] for r in g['records'] if r['unit']}))}）",
                "统一成一种单位再跑：mg/L 和 μg/L 混在一起，均值和限值都对不上")
        if g["complete"] is not None and g["complete"] < 0.999:
            add("⚠", {"port": g["port"], "item": g["item"], "row": g["records"][0]["row"]},
                f"数据缺失：有效 {len(g['dates_valid'])} 天 / 应测 {g['expect']} 天，"
                f"完整率 {pct(g['complete'])}",
                "补上缺的那几天；确实是停排、停产没测的，在备注里写明，月报里要说明原因")
        if g["max_run"] >= 2:
            add("·", {"port": g["port"], "item": g["item"], "row": g["records"][0]["row"]},
                f"连续超标 {g['max_run']} 次", "连续超标要查工艺和治理设施，按排污许可证要求报告")
        if g["jumps"]:
            add("·", {"port": g["port"], "item": g["item"], "row": g["records"][0]["row"]},
                f"异常跳变 {len(g['jumps'])} 次", "先确认不是在线设备故障、标定或采样问题；"
                "设备正常的，按数据标记规则向平台说明")

    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[2]))
    return prob


# ---------- 打印 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    if not rows:
        return
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.%]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def write_xlsx(out, groups, recs, today, meta, expect_days):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")

    exc_all = [r for g in groups for r in g["exc"]]
    jump_n = sum(len(g["jumps"]) for g in groups)
    miss_n = sum(1 for g in groups if g["complete"] is not None and g["complete"] < 0.999)
    mean_bad = sum(1 for g in groups if "月均超标" in g["flags"])
    run_bad = sum(1 for g in groups if "连续超标" in g["flags"])
    ports = sorted({g["port"] for g in groups if g["port"]})
    items = sorted({g["item"] for g in groups if g["item"]})
    days = sorted({r["date"] for r in recs if r["date"]})

    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    ws["A1"] = f"环保监测数据核查（{today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"共 {len(recs)} 条记录：排口 {len(ports)} 个、指标 {len(items)} 个"
        + (f"，期间 {days[0].isoformat()} ~ {days[-1].isoformat()}" if days else ""),
        f"有效监测 {sum(g['n_valid'] for g in groups)} 次；超标 {len(exc_all)} 次、"
        f"涉及 {len({r['date'] for r in exc_all})} 天",
        f"判定：月均超标 {mean_bad} 组、连续超标 {run_bad} 组、数据缺失 {miss_n} 组、异常跳变 {jump_n} 处",
        "限值以排污许可证、地方标准和环评批复为准；本表只做核算提醒，超标是否成立由监测机构和生态环境部门认定。",
    ]
    if expect_days:
        lines.append(f"应测天数按 --days {expect_days} 算（每组每月），完整率 = 有效天数 ÷ 应测天数。")
    if meta:
        lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1

    head = ["序号", "日期", "月份", "排口", "指标", "实测值", "限值", "单位", "是否超标",
            "超标幅度", "较上次变化", "监测方式", "备注", "问题"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    for j, w in enumerate([5, 11, 8, 15, 10, 9, 8, 8, 8, 9, 10, 9, 20, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    idx = {}
    for g in groups:
        for r in g["valid"]:
            idx[(g["port"], g["item"], r["row"])] = g
    rows_all = sorted([r for r in recs if r["date"]], key=lambda r: (r["date"], r["port"], r["item"]))
    rows_nodate = [r for r in recs if not r["date"]]
    for n, r in enumerate(rows_all + rows_nodate, 1):
        g = idx.get((r["port"], r["item"], r["row"]))
        lv = g["limit"] if g else None
        over = "超标" if (lv is not None and r["val"] is not None and r["val"] > lv) else ""
        amp = (r["val"] - lv) / lv if (over and lv) else None
        probs = []
        for role, raw in r["bad"]:
            probs.append(f"日期认不出：{raw}" if role == "date" else f"实测值「{raw}」不是数")
        if r["val"] is None and not r["val_raw"]:
            probs.append("实测值空着（算缺测）")
        if g and r.get("chg") is not None and abs(r["chg"]) > JUMP:
            probs.append("异常跳变")
        vals = [r["date"], r["ym"], r["port"], r["item"], r["val"], lv, r["unit"], over,
                amp, r.get("chg"), r["mode_raw"] or r["mode"], r["note"],
                "；".join(probs) or ""]
        vals = [n] + vals
        for j, v in enumerate(vals, 1):
            c = ws.cell(hrow + n, j, v)
            if j == 2:
                c.number_format = "yyyy-mm-dd"
            elif j in (6, 7):
                c.number_format = "0.####"
            elif j in (10, 11):
                c.number_format = "0.0%"
            if j in (1, 8, 9):
                c.alignment = Alignment(horizontal="center")
        if over:
            for j in (6, 7, 9):
                ws.cell(hrow + n, j).fill = red
        elif r["val"] is None:
            for j in (6, 9):
                ws.cell(hrow + n, j).fill = yellow

    # 按排口指标
    sh = wb.create_sheet("按排口指标")
    head2 = ["月份", "排口", "指标", "单位", "限值", "监测次数", "有效天数", "应测天数", "数据完整率",
             "均值", "最大值", "最大值日期", "最小值", "最小值日期", "超标次数", "超标天数", "超标率",
             "超标时长(小时)", "连续超标", "异常跳变", "判定"]
    for j, h in enumerate(head2, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "D2"
    for j, w in enumerate([8, 15, 10, 8, 8, 9, 9, 9, 11, 9, 9, 11, 9, 11, 9, 9, 8, 12, 10, 10, 26], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    for i, g in enumerate(groups, 2):
        vals = [g["ym"], g["port"], g["item"], g["unit"], g["limit"], g["n"], g["n_days"],
                g["expect"], g["complete"], g["mean"], g["max"], g["max_date"], g["min"],
                g["min_date"], len(g["exc"]), g["exc_days"], g["exc_rate"], g["exc_hours"],
                g["max_run"] if g["max_run"] >= 2 else 0, len(g["jumps"]),
                "；".join(g["flags"]) or "正常"]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j in (12, 14):
                c.number_format = "yyyy-mm-dd"
            elif j in (5, 10, 11, 13):
                c.number_format = "0.###"
            elif j in (9, 17):
                c.number_format = "0.0%"
            elif j in (6, 7, 8, 15, 16, 18, 19, 20):
                c.alignment = Alignment(horizontal="center")
        if "月均超标" in g["flags"]:
            for j in (5, 10, 15, 16):
                sh.cell(i, j).fill = red
        elif "有超标" in g["flags"]:
            for j in (15, 16):
                sh.cell(i, j).fill = yellow
        if "数据缺失" in g["flags"]:
            sh.cell(i, 9).fill = yellow

    # 超标清单
    sh = wb.create_sheet("超标清单")
    head3 = ["序号", "日期", "排口", "指标", "实测值", "限值", "单位", "超标幅度", "监测方式", "建议"]
    for j, h in enumerate(head3, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "C2"
    for j, w in enumerate([5, 11, 15, 10, 9, 8, 8, 10, 9, 40], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    for i, r in enumerate(sorted(exc_all, key=lambda r: (r["date"], r["port"])), 2):
        g = idx.get((r["port"], r["item"], r["row"]))
        lv = g["limit"] if g else None
        amp = (r["val"] - lv) / lv if lv else None
        run = next((x for x in (g["runs"] if g else []) if x[0] <= r["date"] <= x[1]), None)
        adv = "连续超标期间：查治理设施运行记录，按排污许可证要求报告" if (run and run[2] >= 2) \
            else "单次超标：先复核采样和在线设备，再查当班工况"
        vals = [i - 1, r["date"], r["port"], r["item"], r["val"], lv, r["unit"], amp,
                r["mode_raw"] or r["mode"], adv]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j == 2:
                c.number_format = "yyyy-mm-dd"
            elif j in (5, 6):
                c.number_format = "0.####"
            elif j == 8:
                c.number_format = "0.0%"
        for j in (5, 6, 8):
            sh.cell(i, j).fill = red
    if not exc_all:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没有超标记录")

    # 月报
    sh = wb.create_sheet("月报")
    sh.column_dimensions["A"].width = 110
    row = 1
    for ym in sorted({g["ym"] for g in groups}):
        gs = [g for g in groups if g["ym"] == ym]
        ex = [r for g in gs for r in g["exc"]]
        sh.cell(row, 1, f"【{ym}】").font = Font(bold=True, size=12)
        row += 1
        for t in [
            f"监测记录 {sum(g['n'] for g in gs)} 条，有效 {sum(g['n_valid'] for g in gs)} 次；"
            f"排口 {len({g['port'] for g in gs})} 个、指标 {len({g['item'] for g in gs})} 个",
            f"超标 {len(ex)} 次、涉及 {len({r['date'] for r in ex})} 天；"
            f"月均超标 {sum(1 for g in gs if '月均超标' in g['flags'])} 组，"
            f"连续超标 {sum(1 for g in gs if '连续超标' in g['flags'])} 组，"
            f"数据缺失 {sum(1 for g in gs if '数据缺失' in g['flags'])} 组，"
            f"异常跳变 {sum(len(g['jumps']) for g in gs)} 处",
            "限值以排污许可证和地方标准为准；超标要按排污许可证的台账和报告要求处理。",
        ]:
            sh.cell(row, 1, t)
            row += 1
        row += 1
        for g in gs:
            if g["flags"]:
                sh.cell(row, 1, f"· {g['port']} {g['item']}：{'、'.join(g['flags'])}"
                                 + (f"（均值 {n2(g['mean'])}，限值 {n2(g['limit'])}）"
                                    if g["limit"] is not None else ""))
                row += 1
        row += 1

    wb.save(str(out))
    return {"exc": len(exc_all), "mean_bad": mean_bad, "run_bad": run_bad,
            "miss": miss_n, "jump": jump_n}


def write_md(out, groups, recs, today):
    days = sorted({r["date"] for r in recs if r["date"]})
    exc_all = [r for g in groups for r in g["exc"]]
    lines = [f"# 环保监测月报（{today.isoformat()}）", ""]
    lines.append(f"- 监测记录 {len(recs)} 条"
                 + (f"，期间 {days[0].isoformat()} ~ {days[-1].isoformat()}" if days else ""))
    lines.append(f"- 排口 {len({g['port'] for g in groups})} 个，指标 {len({g['item'] for g in groups})} 个")
    lines.append(f"- 超标 {len(exc_all)} 次、涉及 {len({r['date'] for r in exc_all})} 天")
    lines.append(f"- 月均超标 {sum(1 for g in groups if '月均超标' in g['flags'])} 组，"
                 f"连续超标 {sum(1 for g in groups if '连续超标' in g['flags'])} 组，"
                 f"数据缺失 {sum(1 for g in groups if '数据缺失' in g['flags'])} 组，"
                 f"异常跳变 {sum(len(g['jumps']) for g in groups)} 处")
    lines.append("")
    for ym in sorted({g["ym"] for g in groups}):
        gs = [g for g in groups if g["ym"] == ym]
        lines += [f"## {ym}", "",
                  "| 排口 | 指标 | 限值 | 均值 | 最大 | 最小 | 有效/应测 | 超标天数 | 超标率 | 判定 |",
                  "|---|---|---|---|---|---|---|---|---|---|"]
        for g in gs:
            lines.append(f"| {g['port']} | {g['item']} | {n2(g['limit'])} | {n2(g['mean'])} | "
                         f"{n2(g['max'])} | {n2(g['min'])} | {g['n_days']}/{g['expect']} | "
                         f"{g['exc_days']} | {pct(g['exc_rate'])} | {'、'.join(g['flags']) or '正常'} |")
        lines.append("")
    if exc_all:
        lines += ["## 超标记录", "", "| 日期 | 排口 | 指标 | 实测 | 限值 | 单位 | 超标幅度 |",
                  "|---|---|---|---|---|---|---|"]
        for r in sorted(exc_all, key=lambda r: (r["date"], r["port"])):
            g = next((g for g in groups if g["port"] == r["port"] and g["item"] == r["item"]
                      and g["ym"] == r["ym"]), None)
            lv = g["limit"] if g else None
            amp = (r["val"] - lv) / lv if lv else None
            lines.append(f"| {r['date'].isoformat()} | {r['port']} | {r['item']} | {n2(r['val'])} | "
                         f"{n2(lv)} | {r['unit']} | {pct(amp)} |")
        lines.append("")
    notes = []
    for g in groups:
        if g["max_run"] >= 2:
            runs = "、".join(f"{a.isoformat()[:10]}~{b.isoformat()[:10]}（{n} 次）"
                            for a, b, n in g["runs"] if n >= 2)
            notes.append(f"- {g['port']} {g['item']} 连续超标：{runs}")
        if g["complete"] is not None and g["complete"] < 0.999:
            notes.append(f"- {g['port']} {g['item']} 数据缺失：有效 {g['n_days']} 天 / "
                         f"应测 {g['expect']} 天，完整率 {pct(g['complete'])}")
        for j in g["jumps"]:
            notes.append(f"- {g['port']} {g['item']} {j['date'].isoformat()} 异常跳变："
                         f"{n2(j['prev'])} → {n2(j['cur'])}（{pct(j['chg'])}）")
    if notes:
        lines += ["## 需要处理", ""] + notes + [""]
    lines += ["---", "", DISCLAIM, ""]
    out.write_text("\n".join(lines), encoding="utf-8")


# ---------- 命令 ----------

def parse_limits(items):
    out = {}
    for s in items or []:
        m = re.fullmatch(r"\s*([^=＝]+)\s*[=＝]\s*([0-9.]+)\s*", str(s))
        if not m:
            raise hk.UserError(f"--limit 要写成 指标=数值，例如 --limit COD=500，收到的是「{s}」")
        out[norm(m.group(1))] = float(m.group(2))
    return out


def pick_sheet(sheets):
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows)
        if hrow is None:
            continue
        sc = score_cols(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    best = pick_sheet(sheets)
    if best is None:
        raise hk.UserError("没认出监测记录：表头至少要有 日期 和 实测值 两列，表头放在前几行，别合并单元格")
    _, sheet, rows, hrow, cols = best
    for role in ("date", "value"):
        if role not in cols:
            raise hk.UserError(f"没认出「{ROLE_NAME[role]}」列：表头写成 {ROLE_NAME[role]} / "
                               + " / ".join(ALIASES[role][:3]))
    recs = parse_records(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表头认出来了，但一条记录也没读到：检查是不是从表头下面就开始空着")
    limits = parse_limits(getattr(a, "limit", None))
    days = getattr(a, "days", None)
    if days is not None and days <= 0:
        raise hk.UserError("--days 要写正整数（每组每月的应测天数，比如 31）")
    groups = summarize(recs, days, limits)
    prob = validate(recs, groups)
    today = date.today()
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
        today = d
    return f, sheet, cols, recs, groups, prob, today


def cmd_audit(a):
    f, sheet, cols, recs, groups, prob, today = load(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "环保监测核查.xlsx")
    md = hk.new_path(out_dir / "环保监测月报.md")

    meta = [f"数据来源：{f.name}（工作表「{sheet}」）；表改过之后要重新跑。"]
    st = write_xlsx(xls, groups, recs, today, meta, getattr(a, "days", None))
    write_md(md, groups, recs, today)

    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    days = sorted({r["date"] for r in recs if r["date"]})
    print(f"读表：{f.name}（工作表「{sheet}」）　{len(recs)} 条记录")
    if days:
        print(f"期间 {days[0].isoformat()} ~ {days[-1].isoformat()}　"
              f"排口 {len({g['port'] for g in groups})} 个　指标 {len({g['item'] for g in groups})} 个")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))

    print(f"\n一、按排口和指标（按月）　超标 {st['exc']} 次、月均超标 {st['mean_bad']} 组、"
          f"连续超标 {st['run_bad']} 组")
    rows = [[g["ym"], g["port"][:12], g["item"][:8], n2(g["limit"]),
             f"{g['n_days']}/{g['expect']}", pct(g["complete"]), n2(g["mean"]),
             n2(g["max"]), n2(g["min"]), g["exc_days"], pct(g["exc_rate"]),
             "、".join(g["flags"]) or "正常"] for g in groups]
    print_table(["月份", "排口", "指标", "限值", "有效/应测", "完整率", "均值", "最大", "最小",
                 "超标天", "超标率", "判定"], rows)

    exc_all = [r for g in groups for r in g["exc"]]
    print(f"\n二、超标清单（{len(exc_all)} 条）")
    rows = []
    for r in sorted(exc_all, key=lambda r: (r["date"], r["port"]))[:15]:
        g = next(g for g in groups if g["port"] == r["port"] and g["item"] == r["item"]
                 and g["ym"] == r["ym"])
        amp = (r["val"] - g["limit"]) / g["limit"] if g["limit"] else None
        rows.append([fmt_d(r["date"]), r["port"][:12], r["item"][:8], n2(r["val"]),
                     n2(g["limit"]), r["unit"], pct(amp)])
    if rows:
        print_table(["日期", "排口", "指标", "实测", "限值", "单位", "超标幅度"], rows)
        if len(exc_all) > 15:
            print(f"  （还有 {len(exc_all) - 15} 条，见「超标清单」）")
    else:
        print("  没有超标记录。")

    print("\n三、异常提示")
    any_note = False
    for g in groups:
        if g["max_run"] >= 2:
            runs = "、".join(f"{a.isoformat()}~{b.isoformat()}" for a, b, n in g["runs"] if n >= 2)
            print(f"  · 连续超标：{g['port']} {g['item']}（{runs}）")
            any_note = True
        if g["complete"] is not None and g["complete"] < 0.999:
            print(f"  · 数据缺失：{g['port']} {g['item']} 有效 {g['n_days']} 天 / "
                  f"应测 {g['expect']} 天，完整率 {pct(g['complete'])}")
            any_note = True
        for j in g["jumps"]:
            print(f"  · 异常跳变：{g['port']} {g['item']} {j['date'].isoformat()} "
                  f"{n2(j['prev'])} → {n2(j['cur'])}（{pct(j['chg'])}）")
            any_note = True
    if not any_note:
        print("  没有连续超标、数据缺失和异常跳变。")

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条" + ("（先跑 check 看怎么改）" if bad else ""))
    print("\n已生成：")
    print(f"  {xls}")
    print("    4 张表：明细（一条记录一行，超标标红、缺测标黄）、按排口指标（按月汇总）、"
          "超标清单、月报")
    print(f"  {md}")
    print(f"\n{DISCLAIM}")
    return 0


def cmd_check(a):
    if not getattr(a, "file", None):
        return self_test()
    f, sheet, cols, recs, groups, prob, today = load(a)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]
    print(f"监测数据检查：{f.name}（工作表「{sheet}」）　{len(recs)} 条记录")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    print()

    def dump(items, tag, head):
        if not items:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items)}）")
        for i, (lv, who, rn, what, fix) in enumerate(items, 1):
            print(f"  {i}. {who}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话均值、超标率和月报都会算错")
    print()
    dump(warn, "⚠", "留意：缺测、单位不统一、重复监测")
    print()
    dump(info, "·", "看情况：超标和跳变，先确认再报")
    print(f"\n合计：{len(recs)} 条记录，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 audit；不然超标清单和月报都不可信。")
        return 2
    print("✘ 没有；可以跑 audit 出核查表和月报。")
    return 0


# ---------- 自检 ----------

def _mk(port, item, day, val, limit=500.0, unit="mg/L", mode="手工", row=None):
    return {"port": port, "item": item, "date": day, "ym": day.strftime("%Y-%m") if day else "",
            "val": val, "limit": limit, "unit": unit, "mode": mode, "mode_raw": mode,
            "hours": None, "note": "", "row": row or 0, "bad": [], "val_raw": ""}


def self_test():
    bad = 0

    def chk(cond, msg):
        nonlocal bad
        if not cond:
            print(f"  ✘ {msg}")
            bad += 1

    def eq(got, want, msg, tol=1e-9):
        nonlocal bad
        if got is None or want is None:
            chk((got is None) and (want is None), f"{msg}：算得 {got}，应为 {want}")
        elif abs(got - want) > tol:
            chk(False, f"{msg}：算得 {got}，应为 {want}")

    # 1. 手算算例：COD 限值 500，4 天 [480, 620, 510, 450]，第 5 天缺测
    d0 = date(2026, 3, 1)
    recs = [
        _mk("一号排口", "COD", d0, 480, row=2),
        _mk("一号排口", "COD", d0 + timedelta(days=1), 620, row=3),
        _mk("一号排口", "COD", d0 + timedelta(days=2), 510, row=4),
        _mk("一号排口", "COD", d0 + timedelta(days=3), 450, row=5),
        _mk("一号排口", "COD", d0 + timedelta(days=4), None, row=6),
    ]
    g = summarize(recs)[0]
    eq(g["mean"], 515, "日均值（480+620+510+450）÷4")
    eq(g["max"], 620, "最大值")
    eq(g["min"], 450, "最小值")
    chk(g["exc_days"] == 2, f"超标天数应为 2，算得 {g['exc_days']}")
    eq(g["exc_rate"], 0.5, "超标率 2÷4")
    eq(g["complete"], 0.8, "数据完整率 4÷5")
    chk("月均超标" in g["flags"], "均值 515 > 500，应标「月均超标」")
    chk("连续超标" in g["flags"], "620、510 相邻两天，应标「连续超标」")
    chk(g["max_run"] == 2, f"连续超标应为 2 次，算得 {g['max_run']}")
    chk("数据缺失" in g["flags"], "缺一天，应标「数据缺失」")
    chk("异常跳变" not in g["flags"], "这 4 个数变化都不到 50%，不该标异常跳变")

    # 2. 跳变：> 50% 才算，正好 50% 不算
    j1 = summarize([_mk("二号排口", "氨氮", d0, 100.0), _mk("二号排口", "氨氮", d0 + timedelta(days=1), 151.0)])[0]
    chk(len(j1["jumps"]) == 1, f"100 → 151 变化 51%，应算 1 处跳变，算得 {len(j1['jumps'])}")
    j2 = summarize([_mk("二号排口", "氨氮", d0, 100.0), _mk("二号排口", "氨氮", d0 + timedelta(days=1), 150.0)])[0]
    chk(len(j2["jumps"]) == 0, "100 → 150 正好 50%，不算跳变")

    # 3. 限值边界：等于限值不算超标
    j3 = summarize([_mk("三号排口", "COD", d0, 500.0), _mk("三号排口", "COD", d0 + timedelta(days=1), 500.1)])[0]
    chk(j3["exc_days"] == 1, f"等于限值不算超标，只有 500.1 超标，算得 {j3['exc_days']} 天")

    # 4. 连续超标分段：[510, 520, 480, 530, 540]
    vals = [510.0, 520.0, 480.0, 530.0, 540.0]
    j4 = summarize([_mk("四号排口", "COD", d0 + timedelta(days=i), v)
                    for i, v in enumerate(vals)])[0]
    chk(j4["max_run"] == 2, f"最长连续应是 2 次，算得 {j4['max_run']}")
    chk(len([r for r in j4["runs"] if r[2] >= 2]) == 2, f"应有 2 段连续超标，算得 {len(j4['runs'])} 段")
    chk(j4["exc_days"] == 4, f"超标 4 天，算得 {j4['exc_days']}")

    # 5. 分组：两个排口互不影响
    mix = [_mk("甲排口", "COD", d0, 480.0), _mk("乙排口", "COD", d0, 620.0)]
    gs = summarize(mix)
    chk(len(gs) == 2, f"两个排口应分成 2 组，算得 {len(gs)} 组")
    chk(all(g["exc_days"] <= 1 for g in gs), "两组不应混在一起算超标")

    # 6. 应测天数用 --days 覆盖：5 天记录、按 10 天算，完整率 50%
    g6 = summarize(recs, expect_days=10)[0]
    eq(g6["complete"], 0.4, "--days 10、有效 4 天，完整率 4÷10")

    # 7. 日期和数字
    chk(parse_date("2026-03-05") == date(2026, 3, 5), "日期 2026-03-05 认不出")
    chk(parse_date("2026年3月5日") == date(2026, 3, 5), "日期 2026年3月5日 认不出")
    chk(parse_date("20260305") == date(2026, 3, 5), "日期 20260305 认不出")
    chk(parse_date("3月5号") is None, "「3月5号」不该认出年份")
    chk(to_num("0.5mg/L") == 0.5, "0.5mg/L 应读成 0.5")
    chk(to_num("未检出") is None, "「未检出」不是数字")
    chk(to_num("1,200") == 1200, "1,200 应读成 1200")

    if bad:
        print(f"结论：{bad} 项对不上，先别用。")
        return 2
    print("  ✔ 手算算例（均值 515、最大 620、最小 450、超标 2 天 50%、完整率 80%、连续超标 2 次）")
    print("  ✔ 跳变阈值（151 算、150 不算）、限值边界（等于限值不算超标）、连续超标分段")
    print("  ✔ 分组隔离、--days 覆盖应测天数、日期和数字识别")
    print("结论：引擎正常，可以 audit。")
    return 0


# ---------- 示例 ----------

SAMPLE_PORTS = [
    # 排口, 指标, 限值, 单位, 基准值, 波动
    ("废水总排口", "COD", 500, "mg/L", 470, 18),
    ("废水总排口", "氨氮", 45, "mg/L", 32, 3),
    ("废水总排口", "悬浮物", 400, "mg/L", 120, 10),
    ("车间排口", "COD", 500, "mg/L", 460, 20),
    ("车间排口", "氨氮", 45, "mg/L", 30, 2),
    ("锅炉烟囱", "颗粒物", 20, "mg/m3", 17, 1.2),
    ("锅炉烟囱", "二氧化硫", 50, "mg/m3", 38, 3),
    ("锅炉烟囱", "氮氧化物", 150, "mg/m3", 120, 8),
    ("厂界东", "噪声", 65, "dB(A)", 58, 2),
]


def sample_rows():
    start = date(2026, 3, 1)
    rows = []
    for i, (port, item, limit, unit, base, wave) in enumerate(SAMPLE_PORTS):
        for day in range(15):
            v = round(base + wave * (((day * 7 + i * 3) % 11) - 5) / 5, 1)
            if port == "废水总排口" and item == "COD":
                # 故意：03-08 缺测（值留空）、03-06 和 03-07 连续超标
                if day == 7:
                    v = None
                elif day == 5:
                    v = 620
                elif day == 6:
                    v = 510
            if port == "锅炉烟囱" and item == "颗粒物" and day == 8:
                v = 45        # 故意：18 → 45，跳变 +150%，且超标
            if port == "厂界东" and item == "噪声" and day == 3:
                v = 68        # 超标
            rows.append({"date": start + timedelta(days=day), "port": port, "item": item,
                         "value": v, "limit": limit, "unit": unit})
    # 故意：车间排口 COD 03-05 重复监测
    rows.append({"date": start + timedelta(days=4), "port": "车间排口", "item": "COD",
                 "value": 476, "limit": 500, "unit": "mg/L"})
    # 故意：氨氮 有一条单位写成 μg/L
    unit_row = next(r for r in rows if r["port"] == "废水总排口" and r["item"] == "氨氮")
    unit_row["unit"] = "μg/L"
    # 故意：锅炉烟囱 二氧化硫 03-10 日期写成「3月10号」
    for r in rows:
        if r["port"] == "锅炉烟囱" and r["item"] == "二氧化硫" \
                and r["date"] == start + timedelta(days=9):
            r["date"] = "3月10号"
    return rows


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if getattr(a, "out", None) else Path.cwd() / "监测记录.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "监测记录.xlsx"
    out = hk.new_path(out)

    rows = sample_rows()
    wb = Workbook()
    ws = wb.active
    ws.title = "监测记录"
    ws["A1"] = "示例监测记录（数据是编的，只用来试 check / audit）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["日期", "排口", "指标", "实测值", "限值", "单位", "监测方式", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(rows, 3):
        vals = [row["date"], row["port"], row["item"], row["value"], row["limit"],
                row["unit"], "手工", ""]
        for j, x in enumerate(vals, 1):
            c = ws.cell(i, j, x)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            elif j in (4, 5):
                c.number_format = "0.###"
    for j, w in enumerate([12, 14, 10, 9, 8, 9, 10, 16], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B3"

    wb.save(str(out))
    print(f"已存：{out}（{len(rows)} 条记录，4 个排口、9 组排口指标、2026-03-01 至 03-15）")
    print("故意留的问题，用来试 check 能不能找出来：")
    print("  1. 废水总排口 COD 03-08 实测值空着 → 数据缺失（有效 14 天 / 应测 15 天）")
    print("  2. 废水总排口 COD 03-06 = 620、03-07 = 510，都超 500 → 连续超标")
    print("  3. 锅炉烟囱 颗粒物 03-09 = 45（限值 20，上一次 18）→ 异常跳变（上去一次、回来一次）+ 超标")
    print("  4. 车间排口 COD 03-05 两条记录 → 重复监测")
    print("  5. 氨氮 有一条单位写成 μg/L → 单位不统一")
    print("  6. 锅炉烟囱 二氧化硫 03-10 日期写成「3月10号」→ 日期认不出")
    print("  7. 厂界东 噪声 03-04 = 68，超 65 → 超标")
    print("\n接着跑：check 监测记录.xlsx　和　audit 监测记录.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读监测记录、能写核查 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("月报是 Markdown 文本，只用标准库，不需要额外装包；本技能不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="em.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("audit", help="出监测核查 Excel 和月度监测报告")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--days", type=int, help="每组每月应测天数（默认按表里出现的天数）")
    c.add_argument("--limit", action="append", help="给没写限值的指标补限值，如 --limit COD=500，可写多次")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="报告日期（默认今天）")
    c = s.add_parser("check", help="不带文件：用已知算例自检；带文件：查监测记录的数据问题")
    c.add_argument("file", nargs="?")
    c.add_argument("--sheet")
    c.add_argument("--days", type=int)
    c.add_argument("--limit", action="append")
    c = s.add_parser("sample", help="造一份 136 行监测记录的示例表，故意留 7 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"audit": cmd_audit, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
