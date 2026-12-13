"""采购单位画像：读采购记录 / 中标公告表（.xlsx 或 .csv），自动认列（采购单位、项目名称、
公告日期、预算金额、中标金额、中标供应商、品类、采购方式），按采购单位算近 N 年的采购次数、
年度金额、品类结构、采购方式分布、预算执行率、供应商集中度（CR3）、复购间隔和季节性，
出「采购画像.xlsx」（单位总览 / 年度趋势 / 品类结构 / 供应商 / 采购明细）和
「跟进建议.docx」（画像结论、机会清单、下次采购窗口预测、口径）。全部本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import statistics
import sys
from collections import Counter
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DEFAULT_YEARS = 3
MAX_YEARS = 10
MAX_AMOUNT = 1e12

# 表头别名：自动认列用，越具体的写在前面
ALIAS = {
    "unit": ("采购单位名称", "采购单位", "采购人名称", "采购人", "招标人名称", "招标人",
             "购买单位", "用户单位", "业主单位", "甲方", "单位名称"),
    "project": ("采购项目名称", "项目名称", "标项名称", "采购项目", "项目", "标的名称"),
    "date": ("中标公告日期", "中标日期", "成交日期", "公告日期", "发布日期", "公告时间",
             "发布时间", "开标日期", "日期"),
    "budget": ("采购预算", "项目预算", "预算金额", "预算价", "预算", "最高限价", "控制价"),
    "won": ("中标（成交）金额", "中标(成交)金额", "中标成交金额", "中标金额", "成交金额",
            "中标价", "成交价", "合同金额", "中标/成交金额"),
    "supplier": ("中标供应商", "成交供应商", "中标单位", "中标人", "成交人", "供应商名称", "供应商"),
    "category": ("采购品目", "货物类别", "服务类别", "采购类别", "品目", "品类", "类别", "分类"),
    "method": ("采购方式", "招标方式", "采购组织形式", "采购类型", "方式"),
}

METHODS = ("公开招标", "竞争性磋商", "竞争性谈判", "单一来源", "邀请招标", "询价",
           "框架协议", "网上竞价", "定点采购", "直接采购")


# ---------- 读表 ----------

def norm_head(s):
    t = str(s or "").replace("　", " ").strip()
    return re.sub(r"[\s：:]+", "", t)


def head_bare(s):
    """去掉括号里的单位说明：「预算金额（元）」→「预算金额」。"""
    return re.sub(r"[（(][^）)]*[）)]", "", norm_head(s))


def column_scale(header):
    """表头写了万元就按万元乘 10000，千元乘 1000，默认元。"""
    t = norm_head(header)
    if "万元" in t or "万圆" in t:
        return 10000.0
    if "千元" in t:
        return 1000.0
    return 1.0


def find_header(rows):
    loose = None
    for i, row in enumerate(rows[:12]):
        cells = [head_bare(c) for c in row]
        hit = {}
        for key, names in ALIAS.items():
            best = (0, None)
            for j, c in enumerate(cells):
                if not c:
                    continue
                sc = 0
                if c in names:
                    sc = 3
                else:
                    for n in names:
                        if len(n) >= 3 and c.startswith(n):
                            sc = max(sc, 2)
                        elif len(n) >= 4 and n in c:
                            sc = max(sc, 1)
                if sc > best[0]:
                    best = (sc, j)
            if best[1] is not None:
                hit[key] = best[1]
        if "unit" in hit and "date" in hit and len(hit) >= 3:
            return i, hit
        if loose is None and len(hit) >= 3:
            loose = (i, hit)
        elif loose is None and len(hit) >= 2:
            loose = (i, hit)
    return loose or (None, {})


def missing_header(f):
    return hk.UserError(
        f"{f.name} 里没认出表头。至少要有一列「采购单位」（或 采购人 / 招标人）、"
        "一列「公告日期」（或 发布日期 / 中标日期），再加 项目名称、预算金额、中标金额、"
        "中标供应商、品类、采购方式 里的任意一列。括号里的「（元）」「（万元）」会自动忽略。")


def read_any(f):
    if f.suffix.lower() == ".csv":
        rows = [list(r) for r in csv.reader(io.StringIO(hk.read_text(f)))]
        hi, cols = find_header(rows)
        if hi is None:
            raise missing_header(f)
        return rows, hi, cols
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx 和 .csv")
    try:
        for ws in wb.worksheets:
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            hi, cols = find_header(rows)
            if hi is not None:
                return rows, hi, cols
    finally:
        wb.close()
    raise missing_header(f)


def need_cols(cols, fname):
    miss = []
    if "unit" not in cols:
        miss.append("采购单位（或 采购人 / 招标人）")
    if "date" not in cols:
        miss.append("公告日期（或 发布日期 / 中标日期）")
    if "budget" not in cols and "won" not in cols:
        miss.append("预算金额 或 中标金额")
    if miss:
        raise hk.UserError(f"{fname} 缺列：" + "；".join(miss) +
                           "。表头写全就能认出来，括号里的单位会自动忽略。")


def to_amount(v, scale=1.0):
    """金额转成元；认不出的返回 None。"""
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v) * scale
    s = str(v).replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    s = s.replace("¥", "").replace("￥", "").strip()
    if s in ("", "-", "—", "–", "/", "无", "None", "null", "nan"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    if s.endswith("万元") or s.endswith("万圆"):
        val = float(s[:-2]) * 10000.0
    elif s.endswith("万"):
        val = float(s[:-1]) * 10000.0
    else:
        if s.endswith("元"):
            s = s[:-1]
        val = float(s) * scale
    return -val if neg else val


def parse_date(v):
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and 20000 <= v <= 60000:
        return date(1899, 12, 30) + timedelta(days=int(v))
    s = str(v).strip()
    if not s:
        return None
    m = re.search(r"(20\d{2})\D{0,3}(\d{1,2})\D{0,3}(\d{1,2})", s)
    if not m:
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def method_name(s):
    t = head_bare(s)
    if not t:
        return "未填"
    for k in METHODS:
        if k in t:
            return k
    return t


def build_records(rows, hi, cols):
    scales = {k: column_scale(rows[hi][j]) for k, j in cols.items()}
    out = []
    for ri in range(hi + 1, len(rows)):
        row = rows[ri]
        if not any(v not in (None, "") and str(v).strip() != "" for v in row):
            continue

        def cell(k):
            j = cols.get(k)
            return row[j] if j is not None and j < len(row) else None

        unit = str(cell("unit") or "").strip()
        project = str(cell("project") or "").strip()
        if not unit and project in ("", "合计", "总计", "小计"):
            continue
        rec = {"row": ri + 1, "unit": unit, "project": project, "bad": []}
        raw_date = cell("date")
        rec["date"] = parse_date(raw_date)
        if rec["date"] is None and raw_date not in (None, ""):
            rec["bad"].append("公告日期认不出")
        for key in ("budget", "won"):
            raw = cell(key)
            try:
                rec[key] = to_amount(raw, scales.get(key, 1.0))
            except (TypeError, ValueError):
                rec[key] = None
                rec["bad"].append(("预算金额" if key == "budget" else "中标金额") + "认不出")
            if rec[key] is not None and abs(rec[key]) > MAX_AMOUNT:
                rec[key] = None
                rec["bad"].append("金额大得离谱，疑似单位写错")
        rec["supplier"] = str(cell("supplier") or "").strip()
        rec["category"] = str(cell("category") or "").strip()
        rec["method"] = method_name(cell("method"))
        out.append(rec)
    return out, scales


# ---------- 口径与格式化 ----------

def wan(v):
    return (v or 0.0) / 10000.0


def money(v):
    return f"{wan(v):,.2f}"


def pct(v):
    return "—" if v is None else f"{v * 100:.1f}%"


def dstr(d):
    return "—" if not d else d.strftime("%Y-%m-%d")


def mstr(d):
    return "—" if not d else d.strftime("%Y-%m")


def gaps_of(dates):
    ds = sorted(set(d for d in dates if d))
    return [(b - a).days for a, b in zip(ds, ds[1:])]


def median_gap(dates):
    g = gaps_of(dates)
    return int(round(statistics.median(g))) if g else None


def cat_stats(rows, top=5):
    agg = {}
    for r in rows:
        k = r["category"] or "未分类"
        d = agg.setdefault(k, {"name": k, "n": 0, "won": 0.0, "budget": 0.0,
                               "budget_n": 0, "pair_budget": 0.0, "pair_won": 0.0,
                               "sups": Counter(), "sup_won": {}, "dates": [],
                               "methods": Counter()})
        d["n"] += 1
        d["won"] += r["won"] or 0.0
        if r["budget"] is not None:
            d["budget"] += r["budget"]
            d["budget_n"] += 1
        if r["budget"] is not None and r["won"] is not None:
            d["pair_budget"] += r["budget"]
            d["pair_won"] += r["won"]
        if r["supplier"]:
            d["sups"][r["supplier"]] += 1
            d["sup_won"][r["supplier"]] = d["sup_won"].get(r["supplier"], 0.0) + (r["won"] or 0.0)
        if r["date"]:
            d["dates"].append(r["date"])
        d["methods"][r["method"]] += 1
    total_won = sum(d["won"] for d in agg.values())
    total_n = sum(d["n"] for d in agg.values())
    use_won = total_won > 0
    for d in agg.values():
        d["n_sup"] = len(d["sups"])
        d["exec"] = (d["pair_won"] / d["pair_budget"]) if d["pair_budget"] > 0 else None
        d["gap_med"] = median_gap(d["dates"])
        d["last"] = max(d["dates"]) if d["dates"] else None
        d["first"] = min(d["dates"]) if d["dates"] else None
        d["method_main"] = d["methods"].most_common(1)[0][0] if d["methods"] else "—"
        d["switches"] = 0
        d["last_sup"] = "—"
        if len(d["dates"]) >= 2:
            ordered = sorted([r for r in rows if (r["category"] or "未分类") == d["name"] and r["date"]],
                             key=lambda x: x["date"])
            d["switches"] = sum(1 for a, b in zip(ordered, ordered[1:])
                                if (a["supplier"] or "") != (b["supplier"] or ""))
            d["last_sup"] = ordered[-1]["supplier"] or "—"
        if d["n"] == 0:
            d["share"] = 0.0
        else:
            d["share"] = (d["won"] / total_won) if use_won and total_won else d["n"] / max(total_n, 1)
        if d["won"] > 0 and d["sup_won"]:
            d["top_sup"] = max(d["sup_won"], key=d["sup_won"].get)
            d["top_share"] = d["sup_won"][d["top_sup"]] / d["won"]
        elif d["sups"]:
            d["top_sup"] = d["sups"].most_common(1)[0][0]
            d["top_share"] = d["sups"][d["top_sup"]] / sum(d["sups"].values())
        else:
            d["top_sup"], d["top_share"] = "—", 0.0
    ordered = sorted(agg.values(), key=lambda x: (x["won"] if use_won else x["n"]), reverse=True)
    head = [d for d in ordered if d["name"] != "其他"][:top]
    rest = [d for d in ordered if d not in head]
    if rest:
        other = {"name": "其他", "n": sum(d["n"] for d in rest), "won": sum(d["won"] for d in rest),
                 "budget": sum(d["budget"] for d in rest), "budget_n": sum(d["budget_n"] for d in rest),
                 "pair_budget": sum(d["pair_budget"] for d in rest),
                 "pair_won": sum(d["pair_won"] for d in rest),
                 "sups": Counter(), "sup_won": {}, "dates": [], "methods": Counter()}
        for d in rest:
            other["sups"].update(d["sups"])
            for k2, v2 in d["sup_won"].items():
                other["sup_won"][k2] = other["sup_won"].get(k2, 0.0) + v2
            other["dates"] += d["dates"]
            other["methods"].update(d["methods"])
        other["n_sup"] = len(other["sups"])
        other["exec"] = (other["pair_won"] / other["pair_budget"]) if other["pair_budget"] > 0 else None
        other["gap_med"] = median_gap(other["dates"])
        other["last"] = max(other["dates"]) if other["dates"] else None
        other["first"] = min(other["dates"]) if other["dates"] else None
        other["method_main"] = "—"
        other["switches"] = 0
        other["last_sup"] = "—"
        other["share"] = (other["won"] / total_won) if use_won and total_won else other["n"] / max(total_n, 1)
        other["top_sup"] = "—"
        other["top_share"] = 0.0
        head.append(other)
    return head


def sup_stats(rows):
    agg = {}
    for r in rows:
        k = r["supplier"] or "未填供应商"
        d = agg.setdefault(k, {"name": k, "n": 0, "won": 0.0, "dates": [], "cats": Counter()})
        d["n"] += 1
        d["won"] += r["won"] or 0.0
        if r["date"]:
            d["dates"].append(r["date"])
        if r["category"]:
            d["cats"][r["category"]] += 1
    total_won = sum(d["won"] for d in agg.values())
    total_n = sum(d["n"] for d in agg.values())
    use_won = total_won > 0
    for d in agg.values():
        d["share"] = (d["won"] / total_won) if use_won and total_won else d["n"] / max(total_n, 1)
        d["first"] = min(d["dates"]) if d["dates"] else None
        d["last"] = max(d["dates"]) if d["dates"] else None
        d["gap_med"] = median_gap(d["dates"])
        d["cat_main"] = d["cats"].most_common(1)[0][0] if d["cats"] else "—"
    return sorted(agg.values(), key=lambda x: (x["won"] if use_won else x["n"]), reverse=True)


def unit_block(name, rows, years):
    dates = sorted(r["date"] for r in rows if r["date"])
    budget = sum(r["budget"] for r in rows if r["budget"] is not None)
    won = sum(r["won"] for r in rows if r["won"] is not None)
    pair = [(r["budget"], r["won"]) for r in rows
            if r["budget"] is not None and r["won"] is not None]
    pair_budget = sum(b for b, _ in pair)
    pair_won = sum(w for _, w in pair)
    n = len(rows)
    gap = median_gap(dates)
    cats = cat_stats(rows)
    sups = sup_stats(rows)
    cr3 = sum(s["share"] for s in sups[:3])
    months = Counter(d.month for d in dates)
    return {
        "name": name, "rows": rows, "n": n, "budget": budget, "won": won,
        "won_n": sum(1 for r in rows if r["won"] is not None),
        "exec": (pair_won / pair_budget) if pair_budget > 0 else None,
        "avg": (won / n) if n else 0.0,
        "per_year": n / years if years else 0.0,
        "gap_med": gap, "last": dates[-1] if dates else None, "first": dates[0] if dates else None,
        "next": (dates[-1] + timedelta(days=gap)) if (dates and gap) else None,
        "cats": cats, "sups": sups, "cr3": cr3, "months": months,
        "methods": Counter(r["method"] for r in rows),
    }


def clean_records(recs):
    """负金额按空值算（这一行仍是一次采购），完全重复行剔掉。
    返回 (可用记录, 剔除清单, 按空值处理的清单)。"""
    good, dropped, adjusted, seen = [], [], [], {}
    for r in recs:
        neg = False
        for k in ("budget", "won"):
            if r[k] is not None and r[k] < 0:
                r[k] = None
                neg = True
        if neg:
            r["bad"].append("金额为负，已按空值算")
            adjusted.append((r["row"], "金额为负，按空值算，仍保留这一次采购"))
        key = (r["unit"], r["project"], r["date"], r["budget"], r["won"])
        if r["project"] and key in seen:
            dropped.append((r["row"], f"和第 {seen[key]} 行完全重复"))
            continue
        if r["project"]:
            seen[key] = r["row"]
        good.append(r)
    return good, dropped, adjusted


def analyze(recs, years, unit=None):
    dated = [r for r in recs if r["date"]]
    if not dated:
        raise hk.UserError("表里没有一行能认出公告日期，算不了采购规律。先跑 check 看日期列哪里有问题。")
    names = sorted({r["unit"] for r in dated if r["unit"]})
    if unit:
        exact = [n for n in names if n == unit]
        if exact:
            unit = exact[0]
        else:
            hit = [n for n in names if unit in n]
            if len(hit) == 1:
                unit = hit[0]
            else:
                raise hk.UserError(f"表里没有「{unit}」这个采购单位。表里的是：" +
                                   ("、".join(names[:8]) + ("…" if len(names) > 8 else "")))
        dated = [r for r in dated if r["unit"] == unit]
    latest = max(r["date"] for r in dated)
    start = date(latest.year - years + 1, 1, 1)
    end = date(latest.year, 12, 31)
    win = [r for r in dated if start <= r["date"] <= end]
    if not win:
        raise hk.UserError(f"近 {years} 年里没有采购记录（{start:%Y-%m} 至 {end:%Y-%m}）。换个 --years 再试。")
    groups = {}
    for r in win:
        if r["unit"]:
            groups.setdefault(r["unit"], []).append(r)
    blocks = [unit_block(k, v, years) for k, v in groups.items()]
    blocks.sort(key=lambda b: b["won"], reverse=True)
    return {"blocks": blocks, "latest": latest, "start": start, "end": end, "win": win,
            "win_n": len(win), "unit": unit}


# ---------- 机会 ----------

def opportunities(blocks, latest=None):
    ops = []
    for b in blocks:
        for c in b["cats"]:
            if c["name"] in ("其他", "未分类"):
                continue
            if c["n"] >= 2 and c["n_sup"] >= 2:
                lvl = "高" if c["switches"] >= 2 else "中"
                ops.append({
                    "level": lvl, "type": "换供频繁",
                    "obj": f"{b['name']}｜{c['name']}",
                    "why": f"{c['n']} 次采购换了 {c['switches']} 次供应商，"
                           f"最近一次由 {c['last_sup']} 中标（最大份额 {pct(c['top_share'])}）",
                    "action": "下次公告前把这家现有供应商和报价区间摸一遍，报价里算上替换成本",
                    "sort": (0 if lvl == "高" else 1, 0, c["last"] or date.max),
                })
            if c["budget_n"] >= 2 and c["exec"] is not None and c["exec"] < 0.85:
                ops.append({
                    "level": "中", "type": "预算执行偏低",
                    "obj": f"{b['name']}｜{c['name']}",
                    "why": f"预算 {money(c['budget'])} 万元，中标 {money(c['won'])} 万元，"
                           f"执行率只有 {pct(c['exec'])}（低于 85%）",
                    "action": "预算有余量，别只报最低价，报能补足预算的完整方案",
                    "sort": (1, 1, c["last"] or date.max),
                })
            if c["n"] >= 2 and c["gap_med"] and 45 <= c["gap_med"] <= 730:
                nxt = c["last"] + timedelta(days=c["gap_med"])
                stale = bool(latest) and nxt + timedelta(days=90) < latest
                why = (f"近 {c['n']} 次间隔中位数 {c['gap_med']} 天，最近一次 {dstr(c['last'])}，"
                       f"按规律预计 {mstr(nxt)} 前后")
                if stale:
                    why += "，之后表里没有新记录，可能已续约或漏登"
                ops.append({
                    "level": "中" if stale else "高", "type": "采购窗口",
                    "obj": f"{b['name']}｜{c['name']}",
                    "why": why,
                    "action": ("先确认这一单是续约了、换人了还是漏登，再决定要不要跟"
                               if stale else "提前 30–45 天联系采购人，把资质、案例、报价单准备好"),
                    "sort": (2 if stale else 0, 2, nxt),
                })
    uniq, seen = [], set()
    for o in sorted(ops, key=lambda x: x["sort"]):
        k = (o["type"], o["obj"])
        if k in seen:
            continue
        seen.add(k)
        uniq.append(o)
    return uniq


# ---------- Excel ----------

def _title(ws, text, sub, ncols):
    from openpyxl.styles import Alignment, Font
    c = ws.cell(1, 1, text)
    c.font = Font(bold=True, size=14)
    c.alignment = Alignment(vertical="center")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(ncols, 1))
    s = ws.cell(2, 1, sub)
    s.font = Font(size=9, color="787878")
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max(ncols, 1))
    ws.row_dimensions[1].height = 24


def _head(ws, r, headers, widths, fill="DCE6F1"):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h)
        c.font = Font(bold=True, size=10)
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for j, wd in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = wd
    ws.row_dimensions[r].height = 32
    return r + 1


def _row(ws, r, values, fmts=None, bold=False):
    from openpyxl.styles import Alignment, Font
    for j, v in enumerate(values, 1):
        c = ws.cell(r, j, v)
        c.font = Font(size=10, bold=bold)
        c.alignment = Alignment(vertical="center", wrap_text=isinstance(v, str) and len(v) > 16)
        if fmts and j - 1 < len(fmts) and fmts[j - 1] and isinstance(v, (int, float)):
            c.number_format = fmts[j - 1]
    return r + 1


def _num_or_dash(ws, r, j):
    from openpyxl.styles import Alignment
    c = ws.cell(r, j)
    if c.value is None:
        c.value = "—"
        c.alignment = Alignment(horizontal="right", vertical="center")


CATS_FMT = [None, None, "0", "#,##0.00", "0.0%", "0", None, "0.0%", "0", "yyyy-mm-dd"]


def profile_excel(out, res, years, scale_note, fname, used_n):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    wb = Workbook()
    blocks = res["blocks"]
    sub = (f"数据来自 {fname}：读入 {used_n} 条，近 {years} 年 {res['win_n']} 条、"
           f"{len(blocks)} 个采购单位、{res['start']:%Y-%m} 至 {res['end']:%Y-%m}"
           f"｜{scale_note}｜本机计算，数据不上传")
    if all(b["won_n"] == 0 for b in blocks):
        sub += "｜表里没有中标金额，金额列记 —，供应商份额按次数算"

    # 1 单位总览
    ws = wb.active
    ws.title = "单位总览"
    _title(ws, "采购单位总览", sub, 14)
    head = ["采购单位", f"近{years}年采购次数", "年均次数", "中标金额合计（万元）",
            "年均金额（万元）", "平均单笔（万元）", "预算合计（万元）", "预算执行率",
            "CR3 集中度", "主要供应商", "采购间隔中位数（天）", "最近一次采购",
            "预计下次窗口", "主要品类"]
    widths = [30, 12, 10, 16, 14, 14, 14, 11, 11, 26, 14, 13, 13, 30]
    r = _head(ws, 4, head, widths)
    fmts = [None, "0", "0.0", "#,##0.00", "#,##0.00", "#,##0.00", "#,##0.00",
            "0.0%", "0.0%", None, "0", "yyyy-mm-dd", None, None]
    for b in blocks:
        top_cats = "、".join(f"{c['name']}（{c['n']}）" for c in b["cats"][:3] if c["name"] != "其他")
        has_won = b["won_n"] > 0
        vals = [b["name"], b["n"], b["per_year"],
                round(wan(b["won"]), 2) if has_won else "—",
                round(wan(b["won"]) / years, 2) if (years and has_won) else "—",
                round(wan(b["avg"]), 2) if has_won else "—",
                round(wan(b["budget"]), 2),
                b["exec"], b["cr3"], b["sups"][0]["name"] if b["sups"] else "—",
                b["gap_med"], b["last"], mstr(b["next"]) if b["next"] else "—",
                top_cats or "—"]
        r = _row(ws, r, vals, fmts)
        for j in (5, 6, 7, 8, 11):
            _num_or_dash(ws, r - 1, j)
    r += 1
    ws.cell(r, 1, "采购方式分布").font = Font(bold=True, size=11)
    r += 1
    r = _head(ws, r, ["采购单位", "采购方式", "次数", "占比"], [30, 16, 8, 10], "E2EFDA")
    for b in blocks:
        total = sum(b["methods"].values()) or 1
        for m, c in b["methods"].most_common():
            r = _row(ws, r, [b["name"], m, c, c / total], [None, None, "0", "0.0%"])
    ws.freeze_panes = "A5"

    # 2 年度趋势
    ws2 = wb.create_sheet("年度趋势")
    _title(ws2, "年度趋势与月度分布", sub, 16)
    r2 = _head(ws2, 4, ["采购单位", "年度", "采购次数", "中标金额（万元）",
                        "预算金额（万元）", "预算执行率"],
               [30, 8, 10, 16, 16, 12])
    for b in blocks:
        by_year = {}
        for x in b["rows"]:
            y = x["date"].year if x["date"] else None
            if not y:
                continue
            d = by_year.setdefault(y, {"n": 0, "won": 0.0, "budget": 0.0,
                                       "pair_budget": 0.0, "pair_won": 0.0})
            d["n"] += 1
            d["won"] += x["won"] or 0.0
            if x["budget"] is not None:
                d["budget"] += x["budget"]
            if x["budget"] is not None and x["won"] is not None:
                d["pair_budget"] += x["budget"]
                d["pair_won"] += x["won"]
        for y in sorted(by_year):
            d = by_year[y]
            exec_v = (d["pair_won"] / d["pair_budget"]) if d["pair_budget"] > 0 else None
            r2 = _row(ws2, r2, [b["name"], y, d["n"], round(wan(d["won"]), 2),
                                round(wan(d["budget"]), 2), exec_v],
                      [None, "0", "0", "#,##0.00", "#,##0.00", "0.0%"])
            _num_or_dash(ws2, r2 - 1, 6)
        r2 += 1
    ws2.cell(r2, 1, "按月分布（季节性）").font = Font(bold=True, size=11)
    r2 += 1
    months = [f"{m}月" for m in range(1, 13)]
    r2 = _head(ws2, r2, ["采购单位"] + months + ["全年", "高峰月"],
               [30] + [6] * 12 + [8, 10], "FCE4D6")
    for b in blocks:
        cnts = [b["months"].get(m, 0) for m in range(1, 13)]
        peak = max(range(12), key=lambda i: cnts[i]) + 1 if sum(cnts) else 0
        r2 = _row(ws2, r2, [b["name"]] + cnts + [sum(cnts), f"{peak}月" if peak else "—"],
                  [None] + ["0"] * 12 + ["0", None])
    ws2.freeze_panes = "A5"

    # 3 品类结构
    ws3 = wb.create_sheet("品类结构")
    _title(ws3, "品类结构（每个单位 Top 5 + 其他）", sub, 10)
    r3 = _head(ws3, 4, ["采购单位", "品类", "采购次数", "中标金额（万元）", "金额占比",
                        "供应商数", "主要供应商", "主要供应商份额", "复购间隔中位数（天）", "最近一次"],
               [28, 20, 10, 16, 10, 9, 26, 14, 13, 13])
    for b in blocks:
        for c in b["cats"]:
            vals = [b["name"], c["name"], c["n"], round(wan(c["won"]), 2), c["share"],
                    c["n_sup"], c["top_sup"], c["top_share"], c["gap_med"], c["last"]]
            r3 = _row(ws3, r3, vals, CATS_FMT)
            for j in (4, 5, 8, 9):
                _num_or_dash(ws3, r3 - 1, j)
        r3 += 1
    ws3.freeze_panes = "A5"

    # 4 供应商
    ws4 = wb.create_sheet("供应商")
    _title(ws4, "供应商格局", sub, 9)
    r4 = _head(ws4, 4, ["采购单位", "供应商", "合作次数", "中标金额（万元）", "份额",
                        "首次合作", "最近合作", "合作间隔（天）", "主要品类"],
               [28, 32, 10, 16, 10, 13, 13, 13, 18])
    for b in blocks:
        for s in b["sups"][:12]:
            r4 = _row(ws4, r4, [b["name"], s["name"], s["n"], round(wan(s["won"]), 2),
                                s["share"], s["first"], s["last"], s["gap_med"], s["cat_main"]],
                      [None, None, "0", "#,##0.00", "0.0%", "yyyy-mm-dd", "yyyy-mm-dd", "0", None])
            _num_or_dash(ws4, r4 - 1, 8)
        if len(b["sups"]) > 12:
            r4 = _row(ws4, r4, [b["name"], f"（其余 {len(b['sups']) - 12} 家）", "", "", "", "", "", "", ""])
        r4 += 1
    ws4.freeze_panes = "A5"

    # 5 采购明细
    ws5 = wb.create_sheet("采购明细")
    _title(ws5, "采购明细（按单位和日期排）", sub, 11)
    r5 = _head(ws5, 4, ["采购单位", "项目名称", "公告日期", "年度", "品类", "采购方式",
                        "预算（万元）", "中标（万元）", "预算执行率", "中标供应商", "校验"],
               [26, 44, 12, 7, 14, 12, 13, 13, 11, 30, 16])
    for b in blocks:
        for x in sorted(b["rows"], key=lambda y: (y["date"] or date.max, y["row"])):
            exec_v = (x["won"] / x["budget"]) if (x["budget"] and x["won"] is not None) else None
            flag = "、".join(x["bad"]) if x["bad"] else ""
            r5 = _row(ws5, r5, [x["unit"], x["project"], x["date"],
                                x["date"].year if x["date"] else None, x["category"] or "未分类",
                                x["method"], round(wan(x["budget"]), 2) if x["budget"] is not None else None,
                                round(wan(x["won"]), 2) if x["won"] is not None else None,
                                exec_v, x["supplier"] or "—", flag],
                      [None, None, "yyyy-mm-dd", "0", None, None, "#,##0.00", "#,##0.00", "0.0%", None, None])
            for j in (7, 8, 9):
                _num_or_dash(ws5, r5 - 1, j)
    ws5.freeze_panes = "A5"

    wb.save(str(out))
    return out


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.4)

    def run(self, p, text, size=11, font="宋体", bold=False, color=None):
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

    def p(self, text="", size=11, font="宋体", bold=False, center=False, before=0, after=2, color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.4
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, row in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(row):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


def docx_build(out, res, ops, years, fname, used_n, dropped, adjusted, scale_note):
    blocks = res["blocks"]
    has_won = any(b["won_n"] for b in blocks)
    d = Doc()
    d.p("采购单位画像与跟进建议", 20, "黑体", True, center=True, after=2)
    d.p(f"{len(blocks)} 个采购单位　｜　近 {years} 年 {res['win_n']} 条采购记录　｜　"
        f"{res['start']:%Y-%m} 至 {res['end']:%Y-%m}　｜　本机计算，数据不上传", 9.5,
        color=(110, 110, 110), center=True, after=10)

    d.h("一、数据范围与口径")
    d.p(f"数据只来自 {fname}：读入 {used_n} 条记录，其中近 {years} 年（"
        f"{res['start']:%Y-%m} 至 {res['end']:%Y-%m}）{res['win_n']} 条进统计；"
        f"窗口以表里最近一条公告日期所在年份为终点往前推 {years} 年。{scale_note}", 10.5)
    if dropped:
        note = "；".join(f"第 {r} 行（{why}）" for r, why in dropped[:6])
        d.p(f"另有 {len(dropped)} 行没进统计：{note}。先按 check 的结果核对这几行。", 10.5)
    if adjusted:
        note = "；".join(f"第 {r} 行" for r, _ in adjusted[:6])
        d.p(f"{note} 的金额是负数，按空值处理：这一次采购照算次数，金额不进合计。", 10.5)
    d.p("金额都按「万元」看，保留两位小数；预算执行率 = 中标金额 ÷ 预算金额，只用两边都填了的行算。", 9.5, color=(110, 110, 110))

    d.h("二、单位总览")
    rows = []
    for b in blocks:
        rows.append([b["name"], str(b["n"]), f"{b['per_year']:.1f}",
                     f"{wan(b['won']):,.1f}" if b["won_n"] else "—", pct(b["exec"]), pct(b["cr3"]),
                     f"{b['gap_med']} 天" if b["gap_med"] else "—",
                     dstr(b["last"]), mstr(b["next"]) if b["next"] else "—"])
    d.table(["采购单位", "次数", "年均", "中标（万元）", "执行率", "CR3", "采购间隔", "最近一次", "下次窗口"],
            rows, [3.8, 1.1, 1.1, 2.1, 1.5, 1.3, 1.5, 2.1, 1.5])

    d.h("三、逐个单位画像")
    for i, b in enumerate(blocks, 1):
        d.p(f"{i}. {b['name']}", 12, "黑体", True, before=6, after=2)
        if b["won_n"]:
            d.p(f"近 {years} 年采购 {b['n']} 次，年均 {b['per_year']:.1f} 次；中标金额合计 "
                f"{money(b['won'])} 万元，平均单笔 {money(b['avg'])} 万元；预算执行率 {pct(b['exec'])}。", 10.5)
        else:
            d.p(f"近 {years} 年采购 {b['n']} 次，年均 {b['per_year']:.1f} 次；"
                "表里没有中标金额，这次只按次数和日期算，金额和预算执行率跳过。", 10.5)
        top = [c for c in b["cats"] if c["name"] != "其他"][:3]
        d.p("买什么：" + ("；".join(f"{c['name']} {c['n']} 次、占 {pct(c['share'])}" for c in top)
                          if top else "表里品类列空着，按项目名称自己归类一遍再画"), 10.5)
        if b["gap_med"]:
            d.p(f"多久买一次：全部品类合起来，采购间隔中位数 {b['gap_med']} 天"
                f"（约 {b['gap_med'] / 30.4:.1f} 个月有一次采购），最近一次 {dstr(b['last'])}，"
                f"按这个节奏下次在 {mstr(b['next'])} 前后；同一品类的复购间隔看下面的表。", 10.5)
        else:
            d.p("多久买一次：只有 1 次记录，看不出间隔；至少要有 2 次才能算采购节奏。", 10.5)
        if b["sups"]:
            head_s = b["sups"][0]
            d.p(f"谁在供：{len(b['sups'])} 家供应商，最大的是 {head_s['name']}（{pct(head_s['share'])}），"
                f"CR3 集中度 {pct(b['cr3'])}" +
                ("，属于高度集中，换供机会小、要打的是关系。" if b["cr3"] >= 0.7 else
                 "，竞争格局比较分散，有插进去的空间。" if b["cr3"] < 0.4 else "，集中度中等。"), 10.5)
        if sum(b["months"].values()):
            peak = b["months"].most_common(2)
            zero = [m for m in range(1, 13) if not b["months"].get(m)]
            tail = ("淡季在 " + "、".join(f"{m} 月" for m in zero) + "。") if len(zero) <= 4 \
                else f"其余 {len(zero)} 个月没有记录，全年分布比较散。"
            d.p("什么时候买：" + "、".join(f"{m} 月 {c} 次" for m, c in peak) +
                f"；全年 {sum(b['months'].values())} 次，" + tail, 10.5)
        mc = b["methods"].most_common(1)
        if mc:
            d.p(f"怎么买：以{mc[0][0]}为主（{mc[0][1]}/{sum(b['methods'].values())} 次）。", 10.5)
        d.table(["品类", "次数", "中标（万元）", "份额", "主要供应商", "复购间隔（天）"],
                [[c["name"], str(c["n"]), f"{wan(c['won']):,.1f}", pct(c["share"]),
                  c["top_sup"], str(c["gap_med"]) if c["gap_med"] else "—"] for c in b["cats"][:5]],
                [3.6, 1.4, 2.6, 1.8, 5.0, 1.8])

    d.h("四、机会清单")
    if not ops:
        d.p("按现有数据没找到明确机会：要么每个品类只有 1 次采购，要么供应商一直没换。"
            "再补两年的记录，规律才看得出来。", 10.5)
    else:
        d.table(["优先级", "类型", "对象", "依据", "建议动作"],
                [[o["level"], o["type"], o["obj"], o["why"], o["action"]] for o in ops[:12]],
                [1.4, 2.1, 4.2, 5.1, 3.4], size=8.5)
        if len(ops) > 12:
            d.p(f"另有 {len(ops) - 12} 条同类机会，见《采购画像.xlsx》。", 9, color=(120, 120, 120))

    d.h("五、跟进动作（按优先级）")
    actions = []
    hot = [o for o in ops if o["type"] == "采购窗口"]
    if hot:
        actions.append("先把窗口在 3 个月内的品类挑出来，本周内确认采购人和经办人还在不在原岗位。")
    if any(o["type"] == "换供频繁" for o in ops):
        actions.append("换供频繁的品类，整理一页「我们和现在这家差在哪」，别只发公司介绍。")
    if any(o["type"] == "预算执行偏低" for o in ops):
        actions.append("预算执行偏低的品类，报价往上留余量，把服务内容和验收标准写细。")
    actions.append("每个单位建一张跟进表：采购人、上一次中标供应商、中标价、下次窗口、谁在跟。")
    actions.append("表里没有的信息（联系人、评标办法、合同金额）不要猜，下次拜访时问清楚再补进表里。")
    for i, t in enumerate(actions[:5], 1):
        d.p(f"{i}. {t}", 10.5)

    d.h("六、口径与边界")
    for t in [
        "数据只来自这一张表，没有补数、没有猜数；表里没有的字段（合同金额、付款进度、评标过程、分包）不在画像里。",
        "金额单位按表头判断：表头写「万元」已换算成元再算，报表统一按万元显示；表头没写单位按元。",
        f"近 N 年口径：以表里最近一条公告日期所在年份为终点往前推 N 年，本次 N = {years}。",
        "采购窗口是按历史间隔中位数外推的，不是官方采购计划；正式计划以采购单位公告和预算批复为准。",
        "中标金额不等于合同结算金额，也不等于供应商实际到手；预算执行率据此算出来会偏高。",
        "预算执行率只用「预算金额」和「中标金额」都填了的行算；只填一边的行算次数、算金额，不进执行率。",
        "整列没有中标金额时，供应商份额和 CR3 按合作次数算，金额列记「—」。",
        "复购间隔、季节性都只反映这张表里的记录，漏登的记录会让间隔和金额失真。",
    ]:
        d.p("· " + t, 9.5)
    d.p("本技能不联网、不调模型、不上传数据；结论是给销售和售前做判断用的，不构成对具体项目的承诺。",
        9, color=(120, 120, 120), before=6)
    d.save(out)
    return out


# ---------- 命令 ----------

SAMPLE = [
    # (采购单位, 项目名称, 公告日期, 品类, 采购方式, 预算, 中标, 中标供应商)
    ("江城市第一人民医院", "2021年彩超设备采购项目（JC-2021-SB-01）", "2021-03-15", "医疗设备", "公开招标", 1800000, 1726000, "康泰医疗设备有限公司"),
    ("江城市第一人民医院", "2021年下半年医用耗材采购", "2021-07-08", "医疗耗材", "公开招标", 960000, 912000, "华瑞医疗器械有限公司"),
    ("江城市第一人民医院", "2021年HIS系统升级项目（JC-2021-XX-07）", "2021-11-02", "信息化系统", "竞争性磋商", 1250000, 1180000, "智联医疗信息有限公司"),
    ("江城市第一人民医院", "2022年院区物业服务采购", "2022-02-21", "后勤物业", "公开招标", 2400000, 2316000, "洁美物业管理有限公司"),
    ("江城市第一人民医院", "2022年DR设备采购项目（JC-2022-SB-09）", "2022-06-14", "医疗设备", "公开招标", 1500000, 1468000, "华瑞医疗器械有限公司"),
    ("江城市第一人民医院", "2022年检验试剂集中采购", "2022-09-27", "检验试剂", "公开招标", 780000, 742000, "康泰医疗设备有限公司"),
    ("江城市第一人民医院", "2023年医疗设备更新项目（JC-2023-SB-03）", "2022-12-18", "医疗设备", "公开招标", 3200000, 3060000, "康泰医疗设备有限公司"),
    ("江城市第一人民医院", "2023年电子病历系统改造（JC-2023-XX-05）", "2023-03-09", "信息化系统", "竞争性磋商", 860000, 806000, "智联医疗信息有限公司"),
    ("江城市第一人民医院", "2023年医用耗材采购", "2023-06-20", "医疗耗材", "公开招标", 1050000, 990000, "华瑞医疗器械有限公司"),
    ("江城市第一人民医院", "2023年手术室设备采购（JC-2023-SB-17）", "2023-10-11", "医疗设备", "公开招标", 2100000, 1985000, "智联医疗信息有限公司"),
    ("江城市第一人民医院", "2024年院区物业服务采购", "2024-01-16", "后勤物业", "公开招标", 2560000, 2480000, "洁美物业管理有限公司"),
    ("江城市第一人民医院", "2024年检验试剂采购", "2024-05-28", "检验试剂", "竞争性磋商", 820000, 795000, "康泰医疗设备有限公司"),
    ("江城市第一人民医院", "2024年彩超设备更新（JC-2024-SB-11）", "2024-09-05", "医疗设备", "公开招标", 1950000, -186000, "康泰医疗设备有限公司"),
    ("江城市第一人民医院", "2022年检验试剂集中采购", "2022-09-27", "检验试剂", "公开招标", 780000, 742000, "康泰医疗设备有限公司"),
    ("江城市教育局", "2021年秋季教材采购", "2021-04-12", "图书教材", "公开招标", 1300000, 1248000, "新华书店江城市分公司"),
    ("江城市教育局", "2021年多媒体教学设备采购（JY-2021-JX-02）", "2021-07-05", "教学设备", "公开招标", 2200000, 2135000, "育才教仪有限公司"),
    ("江城市教育局", "2022年学校食堂食材配送服务", "2022-01-10", "校园餐服务", "公开招标", 3600000, 3492000, "绿康餐饮管理有限公司"),
    ("江城市教育局", "2022年秋季教材采购", "2022-04-19", "图书教材", "公开招标", 1380000, 1316000, "明德图书有限公司"),
    ("江城市教育局", "2022年智慧校园平台建设（JY-2022-XX-04）", "2022-07-26", "信息化系统", "竞争性磋商", 2800000, 2650000, "智联教育科技有限公司"),
    ("江城市教育局", "2023年学校食堂食材配送服务", "2023-01-09", "校园餐服务", "公开招标", 3900000, 3760000, "绿康餐饮管理有限公司"),
    ("江城市教育局", "2023年秋季教材采购", "2023-04-24", "图书教材", "公开招标", 1420000, 1352000, "新华书店江城市分公司"),
    ("江城市教育局", "2023年理化生实验室设备（JY-2023-JX-06）", "2023-08-02", "教学设备", "公开招标", 1650000, 1588000, "育才教仪有限公司"),
    ("江城市教育局", "2023年校舍维修改造工程", "2023-11-21", "校舍维修", "竞争性磋商", 980000, 946000, "宏基建筑工程有限公司"),
    ("江城市教育局", "2024年秋季教材采购", "2024-04-09", "图书教材", "公开招标", 1460000, 1398000, "明德图书有限公司"),
    ("江城市教育局", "2024年校园网络改造（JY-2024-XX-08）", "2024-09-18", "信息化系统", "单一来源", 760000, 752000, "智联教育科技有限公司"),
    ("江城市交通运输局", "2021年城区道路改造工程（JT-2021-DL-01）", "2021-03-22", "道路工程", "公开招标", 8600000, 8320000, "路桥建设集团有限公司"),
    ("江城市交通运输局", "2021年公路养护服务采购", "2021-09-14", "养护服务", "公开招标", 2300000, 2218000, "通达养护工程有限公司"),
    ("江城市交通运输局", "2022年城区道路改造工程（JT-2022-DL-03）", "2022-03-08", "道路工程", "公开招标", 9200000, 8940000, "路桥建设集团有限公司"),
    ("江城市交通运输局", "2022年智能交通信号系统采购", "2022-08-16", "交通信号设备", "竞争性磋商", 3400000, 3260000, "安通智能交通有限公司"),
    ("江城市交通运输局", "2023年城区道路改造工程（JT-2023-DL-02）", "2023-03-15", "道路工程", "公开招标", 9800000, 9520000, "路桥建设集团有限公司"),
    ("江城市交通运输局", "2023年新能源公交车采购", "2023-07-04", "公交车辆", "公开招标", 12000000, 11640000, "中城客车制造有限公司"),
    ("江城市交通运输局", "2023年冬季公路养护服务", "2023-10-26", "养护服务", "公开招标", 1850000, 1780000, "通达养护工程有限公司"),
    ("江城市交通运输局", "2024年城区道路改造工程（JT-2024-DL-04）", "2024-03-11", "道路工程", "公开招标", 10500000, 10180000, "路桥建设集团有限公司"),
    ("江城市交通运输局", "2024年交通信号设备更新", "2024-08-20", "交通信号设备", "单一来源", 2600000, 2560000, "安通智能交通有限公司"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "采购记录示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "采购记录"
    ws["A1"] = "示例：35 条采购记录、3 个采购单位（数字是编的，只用来试 check / profile）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["采购单位", "项目名称", "公告日期", "品类", "采购方式",
            "预算金额（元）", "中标金额（元）", "中标供应商"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j in (6, 7):
                c.number_format = "#,##0"
    for j, wd in enumerate([26, 46, 13, 12, 12, 15, 15, 28], 1):
        ws.column_dimensions[get_column_letter(j)].width = wd
    ws.freeze_panes = "A3"
    ws2 = wb.create_sheet("填表说明")
    for i, t in enumerate([
        "采购单位：采购人 / 招标人名称，写全称，别用简称，同一个人有多个写法要统一。",
        "项目名称：带项目编号最好，check 会拿名称里的年份和公告日期对一下。",
        "公告日期：中标（成交）公告发布的日期，2023-05-06 / 2023/5/6 / 2023年5月6日 都认。",
        "预算金额 / 中标金额：表头写（元）或（万元）会自动换算；中标金额填成交价，不是合同结算价。",
        "品类：医疗设备、办公耗材、信息化系统这类，越统一越好，画像按品类算结构。",
        "采购方式：公开招标 / 竞争性磋商 / 单一来源 / 询价……写成什么样都能归到这几类。",
        "示例里故意留了 3 处问题：第 15 行金额为负、第 9 行日期早于项目编号年份、最后一行与第 8 行完全重复。",
    ], 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 100
    wb.save(str(out))
    print(f"已存：{out}")
    print("35 条记录、3 个采购单位（医院 / 教育局 / 交通运输局），故意留了 3 处问题：")
    print("  · 第 15 行：中标金额是负数")
    print("  · 第 9 行：公告日期 2022-12-18 早于项目名称里的 2023 年")
    print("  · 第 16 行：和第 8 行完全重复")
    print("\n接着跑：check 采购记录示例.xlsx　→　profile 采购记录示例.xlsx")
    return 0


def cmd_check(a):
    f = hk.need_file(a.file, ".xlsx", ".csv")
    rows, hi, cols = read_any(f)
    need_cols(cols, f.name)
    recs, scales = build_records(rows, hi, cols)
    if not recs:
        raise hk.UserError(f"{f.name} 只有表头，没有数据行。至少要有 1 条采购记录。")
    hard, warn, note = [], [], []
    seen, proj_seen = {}, {}
    units = set()
    for r in recs:
        rn = r["row"]
        if r["unit"]:
            units.add(r["unit"])
        else:
            hard.append((rn, "没有采购单位，这一行归不到哪个甲方"))
        if r["date"] is None:
            hard.append((rn, "公告日期空着或认不出（支持 2023-05-06、2023/5/6、2023年5月6日）"))
        else:
            m = re.search(r"(20\d{2})\s*年", r["project"])
            if m and r["date"].year < int(m.group(1)):
                hard.append((rn, f"公告日期 {dstr(r['date'])} 早于项目名称里的 {m.group(1)} 年，"
                                 "核对日期或项目编号"))
        for key, label in (("budget", "预算金额"), ("won", "中标金额")):
            v = r[key]
            if v is not None and v < 0:
                hard.append((rn, f"{label}是负数（{v:,.0f}），看是不是符号写反了"))
        key = (r["unit"], r["project"], r["date"], r["budget"], r["won"])
        is_dup = bool(r["project"]) and key in seen
        if is_dup:
            hard.append((rn, f"和第 {seen[key]} 行完全重复（同一项目、同一日期、同一金额），删一行"))
        elif r["project"]:
            seen[key] = rn
        if r["project"] and not is_dup:
            pk = (r["unit"], r["project"])
            if pk in proj_seen and proj_seen[pk] != rn:
                warn.append((rn, f"项目「{r['project'][:20]}」在第 {proj_seen[pk]} 行也出现过，"
                                 "确认是分包、流标重招还是重复登记"))
            else:
                proj_seen[pk] = rn
        if r["budget"] is None and r["won"] is None:
            warn.append((rn, "预算金额和中标金额都空着，这一行只算次数，不算钱"))
        elif r["budget"] is None:
            warn.append((rn, "预算金额空着，算不了预算执行率"))
        elif r["won"] is None:
            warn.append((rn, "中标金额空着，算不了预算执行率和供应商份额"))
        if r["won"] is not None and r["won"] == 0:
            warn.append((rn, "中标金额是 0，是免费、赠送还是没填？"))
        if r["won"] is not None and r["budget"] and r["won"] > r["budget"]:
            warn.append((rn, f"中标金额比预算高 {pct(r['won'] / r['budget'] - 1)}"
                             f"（执行率 {pct(r['won'] / r['budget'])}），是不是填成含税价或合同金额了"))
        if not r["supplier"]:
            warn.append((rn, "没有中标供应商，供应商格局会算不全"))
        if not r["category"]:
            warn.append((rn, "没有品类，品类结构里会落到「未分类」"))
        if r["method"] == "未填":
            note.append((rn, "采购方式空着，方式分布里记成「未填」"))
        for b in r["bad"]:
            if b == "公告日期认不出":
                continue
            warn.append((rn, b))
    dated = sorted(x["date"] for x in recs if x["date"])
    span = f"{dstr(dated[0])} 至 {dstr(dated[-1])}" if dated else "没有可用日期"
    scale_vals = {s for k, s in scales.items() if k in ("budget", "won")}
    if any(s != 1.0 for s in scale_vals):
        us = "万元" if 10000.0 in scale_vals else "千元"
        note.append((0, f"金额列按表头识别为 {us}，已换算成元来算，报表里统一按万元显示"))

    print(f"{f.name}：{len(recs)} 行、{len(units)} 个采购单位、{span}")
    print()
    if hard:
        print(f"✘ {len(hard)} 条硬伤（先改这些，profile 会剔掉或算错）：")
        for rn, msg in hard:
            print(f"   第 {rn} 行　{msg}")
    if warn:
        print(f"⚠ {len(warn)} 条要注意（不影响出表，但画像会偏）：")
        for rn, msg in warn:
            print(f"   第 {rn} 行　{msg}")
    if note:
        print(f"· {len(note)} 条提示：")
        for rn, msg in note[:20]:
            print(f"   第 {rn} 行　{msg}" if rn else f"   {msg}")
    if not hard and not warn:
        print("没发现问题：列齐、日期能认、金额没负数、没有重复行，可以直接跑 profile。")
    print()
    print(f"合计：{len(recs)} 行，✘ {len(hard)}、⚠ {len(warn)}、· {len(note)}")
    if hard:
        print("改完 ✘ 再跑一遍 check，通过了再 profile。")
    return 0


def cmd_profile(a):
    if a.years < 1 or a.years > MAX_YEARS:
        raise hk.UserError(f"--years 要在 1 到 {MAX_YEARS} 之间，现在是 {a.years}")
    f = hk.need_file(a.file, ".xlsx", ".csv")
    rows, hi, cols = read_any(f)
    need_cols(cols, f.name)
    recs, scales = build_records(rows, hi, cols)
    if not recs:
        raise hk.UserError(f"{f.name} 只有表头，没有数据行。至少要有 1 条采购记录。")
    good, dropped, adjusted = clean_records(recs)
    if not good:
        raise hk.UserError("剔掉重复行之后没有可用记录了，先跑 check 把数据修一下。")
    res = analyze(good, a.years, a.unit)
    ops = opportunities(res["blocks"], res["latest"])
    scale_vals = {s for k, s in scales.items() if k in ("budget", "won")}
    if 10000.0 in scale_vals:
        scale_note = "金额按表头识别为万元，已换算成元计算"
    elif 1000.0 in scale_vals:
        scale_note = "金额按表头识别为千元，已换算成元计算"
    else:
        scale_note = "金额按表头识别为元"

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(out_dir / "采购画像.xlsx")
    docx = hk.new_path(out_dir / "跟进建议.docx")
    profile_excel(xlsx, res, a.years, scale_note, f.name, len(good))
    docx_build(docx, res, ops, a.years, f.name, len(good), dropped, adjusted, scale_note)

    print(f"已存：{xlsx}")
    print(f"已存：{docx}")
    print(f"\n读入 {len(good)} 行，近 {a.years} 年窗口内 {res['win_n']} 行、"
          f"{len(res['blocks'])} 个单位（{res['start']:%Y-%m} 至 {res['end']:%Y-%m}）；{scale_note}")
    if dropped:
        print("剔除 " + str(len(dropped)) + " 行：" +
              "；".join(f"第 {r} 行 {why}" for r, why in dropped[:5]))
    if adjusted:
        print("按空值算 " + str(len(adjusted)) + " 行：" +
              "；".join(f"第 {r} 行 {why}" for r, why in adjusted[:5]))
    print("\n主要结论：")
    for b in res["blocks"]:
        if b["won_n"]:
            line = (f"  · {b['name']}：{b['n']} 次，中标 {money(b['won'])} 万元，"
                    f"执行率 {pct(b['exec'])}，CR3 {pct(b['cr3'])}")
        else:
            line = f"  · {b['name']}：{b['n']} 次，表里没有中标金额，只算次数和节奏"
        top = [c for c in b["cats"] if c["name"] != "其他"][:2]
        if top and top[0]["gap_med"]:
            line += f"，{top[0]['name']}约 {top[0]['gap_med']} 天一次"
        print(line)
    if ops:
        kinds = Counter(o["type"] for o in ops)
        print("\n机会 " + str(len(ops)) + " 条：" +
              "、".join(f"{k} {v}" for k, v in kinds.items()))
        for o in ops[:5]:
            print(f"  [{o['level']}] {o['type']}　{o['obj']}　{o['why']}")
    else:
        print("\n没找到明确机会：品类都只买过一次，或者供应商一直没换。补两年记录再看。")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读采购记录表、能写画像 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写跟进建议 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("能读 .xlsx 和 .csv；表头认 采购单位 / 项目名称 / 公告日期 / 预算金额 / 中标金额 / 供应商 / 品类 / 采购方式")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="bq.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.ROOT = Path(__file__).resolve().parent.parent  # 开发态和打包后都指到技能目录
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("profile", help="算采购画像，出 采购画像.xlsx 和 跟进建议.docx")
    c.add_argument("file", help="采购记录表（.xlsx 或 .csv）")
    c.add_argument("--years", type=int, default=DEFAULT_YEARS,
                   help=f"看最近几年（默认 {DEFAULT_YEARS}，1–{MAX_YEARS}）")
    c.add_argument("--unit", help="只看某一个采购单位（不给就全部并排）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")

    c = s.add_parser("check", help="查缺列、空值、负金额、日期异常、重复行")
    c.add_argument("file", help="采购记录表（.xlsx 或 .csv）")

    c = s.add_parser("sample", help="造一份 35 条、3 个单位的示例表")
    c.add_argument("--out", help="存到哪（默认当前目录 采购记录示例.xlsx）")

    return hk.run(p, {"profile": cmd_profile, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
