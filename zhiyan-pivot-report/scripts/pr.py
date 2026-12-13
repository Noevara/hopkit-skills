"""多维表格分析：读 Excel、CSV 明细表，自动分维度列（文本、日期）和度量列（数字），跳过编号列；
按 1–2 个维度做透视（sum / count / mean / share，占比按总计，两维走交叉表、空值填 0），再算
Top 10 / Bottom 10、按月或周的环比、集中度（CR3 / CR5 / 前 20%）、Z 分数异常（|z|≥2.5 的明细行）；
本机出 透视分析.xlsx（总览、透视、Top与Bottom、环比、异常五个 sheet）和 发现清单.docx
（5–8 条带数字依据和建议的发现）。
不联网、不调模型、不上传数据，只读用户指定的那个文件。"""
from __future__ import annotations

import argparse
import csv
import io
import math
import random
import re
import statistics
from datetime import date, datetime
from pathlib import Path

import hk_route as hk

AGGS = {"sum": "合计", "count": "行数", "mean": "均值", "share": "占比（%）"}
PERIODS = {"month": "月", "week": "周"}
MAX_CLASS = 50
Z_LIMIT = 2.5
TOP_N = 10
MAX_ANOM = 100

MEASURE_HINT = ("金额", "数量", "销量", "销售额", "收入", "费用", "成本", "单价", "价格", "利润",
                "毛利", "总额", "合计", "小计", "总量", "次数", "人数", "amt", "amount", "qty",
                "sales", "price", "cost", "total", "count", "sum")
DATE_HINT = ("日期", "月份", "年月", "时间", "账期", "期间", "季度", "年度", "year", "month",
             "date", "time", "period")
ID_HINT = ("序号", "编号", "编码", "号码", "单号", "工号", "id", "no", "code")
CUR_RE = re.compile(r"[¥￥$€£]")


# ---------------------------------------------------------------- 基础工具

def blank(v) -> bool:
    return v is None or (isinstance(v, str) and not v.strip())


def cell_text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def is_pct(v) -> bool:
    return isinstance(v, str) and v.strip().endswith(("%", "％"))


def parse_num(v):
    """把 1,234 / ¥1,234 / 12% / (300) 这类写法读成数字；读不出返回 None。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v) if math.isfinite(float(v)) else None
    if isinstance(v, str):
        s = v.strip()
        if not s:
            return None
        s = s.replace("%", "").replace("％", "")
        s = s.replace(",", "").replace("，", "").replace(" ", "").replace(" ", "")
        neg = s.startswith("(") and s.endswith(")")
        if neg:
            s = s[1:-1]
        s = CUR_RE.sub("", s)
        s = s.replace("+", "")
        if not re.fullmatch(r"-?\d*\.?\d+(?:[eE][-+]?\d+)?", s):
            return None
        try:
            x = float(s)
        except ValueError:
            return None
        return -x if neg else x
    return None


def looks_numeric_text(v) -> bool:
    if not isinstance(v, str):
        return False
    s = v.strip()
    if not s or parse_num(s) is not None:
        return False
    return bool(re.fullmatch(r"[¥￥$€£]?\s*-?\d[\d,，.]*\s*(元|万元|千元|块|%|％|个|件|台|箱|套|人|吨|次)?", s))


DATE_PATTERNS = [
    (re.compile(r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?$"), "d"),
    (re.compile(r"^(\d{4})[-/.年](\d{1,2})月?$"), "m"),
    (re.compile(r"^(\d{4})(\d{2})(\d{2})$"), "d2"),
    (re.compile(r"^(\d{4})(\d{2})$"), "m2"),
    (re.compile(r"^(\d{4})[-/. ]?[Qq第]?([1-4])季?$"), "q"),
    (re.compile(r"^(\d{4})年?$"), "y"),
]


def parse_date(v):
    """返回 ((年, 月, 日), 规范标签)；认不出返回 None。月为 0 表示只到年。"""
    if isinstance(v, datetime):
        return (v.year, v.month, v.day), f"{v.year:04d}-{v.month:02d}-{v.day:02d}"
    if isinstance(v, date):
        return (v.year, v.month, v.day), f"{v.year:04d}-{v.month:02d}-{v.day:02d}"
    if v is None or isinstance(v, (int, float)):
        return None
    s = str(v).strip().replace(" ", "")
    if not s:
        return None
    for rx, kind in DATE_PATTERNS:
        m = rx.match(s)
        if not m:
            continue
        g = m.groups()
        try:
            y = int(g[0])
        except (TypeError, ValueError):
            return None
        if not (1900 <= y <= 2200):
            continue
        if kind in ("d", "d2"):
            mo, d = int(g[1]), int(g[2])
            if not (1 <= mo <= 12 and 1 <= d <= 31):
                continue
            return (y, mo, d), f"{y:04d}-{mo:02d}-{d:02d}"
        if kind in ("m", "m2"):
            mo = int(g[1])
            if not (1 <= mo <= 12):
                continue
            return (y, mo, 0), f"{y:04d}-{mo:02d}"
        if kind == "q":
            q = int(g[1])
            if not (1 <= q <= 4):
                continue
            return (y, (q - 1) * 3 + 1, 0), f"{y:04d}-Q{q}"
        return (y, 0, 0), f"{y:04d}"
    return None


def fmt_num(v) -> str:
    if v is None or (isinstance(v, float) and not math.isfinite(v)):
        return "—"
    if abs(v - round(v)) < 1e-9:
        return f"{int(round(v)):,}"
    return f"{v:,.2f}"


def fmt_pct(x) -> str:
    return "—" if x is None else f"{x:.1f}%"


# ---------------------------------------------------------------- 读表

def _sheet_weight(ws) -> int:
    try:
        return int(ws.max_row or 0) * max(int(ws.max_column or 0), 1)
    except (TypeError, ValueError):
        return 0


def load_table(f: Path, sheet=None):
    sfx = f.suffix.lower()
    if sfx in (".xlsx", ".xlsm"):
        try:
            from openpyxl import load_workbook
        except ImportError:
            raise hk.UserError("没装 openpyxl。先装依赖：pip install -r requirements.txt")
        try:
            wb = load_workbook(f, data_only=True, read_only=True)
        except Exception as e:  # noqa: BLE001
            raise hk.UserError(f"打不开 {f.name}：可能不是真正的 Excel 文件，或者已经损坏"
                               f"（{type(e).__name__}）")
        try:
            if sheet:
                if sheet not in wb.sheetnames:
                    raise hk.UserError(f"没有「{sheet}」这张表。现有：{'、'.join(wb.sheetnames)}")
                name = sheet
            else:
                name = max(wb.sheetnames, key=lambda s: _sheet_weight(wb[s]))
            ws = wb[name]
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
        finally:
            wb.close()
    elif sfx == ".csv":
        rows = list(csv.reader(io.StringIO(hk.read_text(f))))
        name = f.name
    else:
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；.xls、.et 先用 Excel 另存为 .xlsx")
    return rows, name


def split_table(rows):
    """第 1 行就是表头（前面全空的行自动跳过）。返回 (表头, 数据行, 表头行号)。"""
    rows = [list(r) for r in rows]
    while rows and all(blank(c) for c in rows[-1]):
        rows.pop()
    while rows and all(blank(c) for c in rows[0]):
        rows.pop(0)
    if not rows:
        return [], [], 0
    width = max(len(r) for r in rows)
    heads = []
    for j in range(width):
        c = rows[0][j] if j < len(rows[0]) else None
        t = re.sub(r"\s+", " ", str(c)).strip() if not blank(c) else ""
        heads.append(t or f"列{j + 1}")
    data = []
    for r in rows[1:]:
        r = list(r) + [None] * (width - len(r))
        if all(blank(c) for c in r[:width]):
            continue
        data.append(r[:width])
    return heads, data, 0


def profile(heads, data):
    """分列：text / date / num / id（编号列不参与透视）。"""
    cols = []
    for i, h in enumerate(heads):
        vals = [r[i] for r in data if i < len(r) and not blank(r[i])]
        nums = [parse_num(v) for v in vals]
        num_ok = sum(1 for x in nums if x is not None)
        date_ok = sum(1 for v in vals if parse_date(v) is not None)
        pct_ok = sum(1 for v in vals if is_pct(v))
        near = sum(1 for v in vals if looks_numeric_text(v))
        distinct = len({cell_text(v).lower() for v in vals})
        kind = "text"
        if vals and date_ok >= max(2, 0.8 * len(vals)) and date_ok >= num_ok:
            kind = "date"
        elif vals and num_ok >= max(1, 0.6 * len(vals)):
            kind = "num"
        low = h.lower().replace(" ", "")
        if vals and any(k in low for k in ID_HINT) and distinct >= max(1, 0.9 * len(vals)):
            kind = "id"
        elif kind == "num" and len(vals) >= 3 and distinct == len(vals):
            ints = [x for x in nums if x is not None]
            consecutive = (len(ints) == len(vals) and all(float(x).is_integer() for x in ints)
                           and int(max(ints) - min(ints) + 1) == len(ints))
            if consecutive and not any(k in low for k in MEASURE_HINT):
                kind = "id"
        cols.append({
            "i": i, "name": h, "kind": kind, "n": len(vals),
            "num_ok": num_ok, "date_ok": date_ok, "pct_ok": pct_ok, "near": near,
            "distinct": distinct, "empty": len(data) - len(vals),
            "is_date": kind == "date",
            "pct": bool(nums) and pct_ok > 0 and pct_ok >= 0.5 * max(num_ok, 1),
            "rate": kind == "num" and any(k in h for k in ("率", "占比", "比例")),
            "sample": [cell_text(v)[:14] for v in vals[:3]],
        })
    return cols


def col_by_name(cols, name):
    for c in cols:
        if c["name"] == name:
            return c
    raise hk.UserError(f"表里没有「{name}」这一列。现有列：{'、'.join(c['name'] for c in cols)}")


def duplicate_heads(heads):
    return [h for h in dict.fromkeys(heads) if heads.count(h) > 1]


def read_frame(f: Path, sheet=None):
    raw, name = load_table(f, sheet)
    heads, data, _ = split_table(raw)
    if not heads:
        raise hk.UserError("没读到表头：第 1 行写列名，至少两列，比如 地区、品类、金额")
    cols = profile(heads, data)
    return heads, data, cols, name


# ---------------------------------------------------------------- 聚合与透视

def gstat(idxs, data, vi, agg):
    vals = []
    for i in idxs:
        x = parse_num(data[i][vi])
        if x is not None:
            vals.append(x)
    if agg == "count":
        return float(len(vals))
    if not vals:
        return 0.0
    s = math.fsum(vals)
    if agg == "mean":
        return s / len(vals)
    return s          # sum 和 share 都先算合计


def sort_keys(keys, totals, is_date_col):
    if is_date_col:
        return sorted(keys)
    return sorted(keys, key=lambda k: (-totals.get(k, 0.0), k))


def dim_labels(data, col, period):
    """维度取值：日期列按月（或按周）合并，其他列用原文。"""
    if col["is_date"]:
        out = []
        for r in data:
            p = period_of(r[col["i"]], period)
            out.append(p[1] if p else (cell_text(r[col["i"]]) or "（空）"))
        return out
    return [cell_text(r[col["i"]]) or "（空）" for r in data]


def cross_tab(data, k1, k2, vi, agg, d1_date=False, d2_date=False):
    """k1 是行维度的取值，k2 是列维度的取值（可为 None）。share 的格子是「占全表百分之几」。"""
    rows = list(dict.fromkeys(k1))
    cols = list(dict.fromkeys(k2)) if k2 is not None else []
    groups = {}
    for i in range(len(data)):
        key = (k1[i], k2[i] if k2 is not None else None)
        groups.setdefault(key, []).append(i)
    all_idx = list(range(len(data)))
    gsum = gstat(all_idx, data, vi, "sum") if agg == "share" else None

    def val(idxs):
        if agg == "share":
            return (gstat(idxs, data, vi, "sum") / gsum * 100) if gsum else 0.0
        return gstat(idxs, data, vi, agg)

    row_idx = {k: [] for k in rows}
    col_idx = {k: [] for k in cols}
    for i in all_idx:
        row_idx[k1[i]].append(i)
        if k2 is not None:
            col_idx[k2[i]].append(i)
    row_tot = {k: val(v) for k, v in row_idx.items()}
    col_tot = {k: val(v) for k, v in col_idx.items()}
    rows = sort_keys(rows, row_tot, d1_date)
    cols = sort_keys(cols, col_tot, d2_date)
    matrix = ([[val(groups.get((r, c), [])) for c in cols] for r in rows]
              if k2 is not None else None)
    grand = val(all_idx) if agg != "share" else (100.0 if gsum else 0.0)
    total_sum = gstat(all_idx, data, vi, "sum")
    row_sum = {k: gstat(v, data, vi, "sum") for k, v in row_idx.items()}
    return {"rows": rows, "cols": cols, "matrix": matrix, "row_tot": row_tot,
            "col_tot": col_tot, "grand": grand, "row_sum": row_sum,
            "total_sum": total_sum, "groups": groups, "k2": k2,
            "row_idx": row_idx, "col_idx": col_idx, "count": len(data)}


def concentration(row_sum, total_sum):
    ks = sorted(row_sum, key=lambda k: -row_sum[k])
    n = len(ks)
    if n == 0 or total_sum <= 0:
        return {"n": n, "cr3": None, "cr5": None, "k20": 0, "top20": None, "keys": ks}
    cr3 = math.fsum(row_sum[k] for k in ks[:3]) / total_sum * 100
    cr5 = math.fsum(row_sum[k] for k in ks[:5]) / total_sum * 100
    k20 = max(1, int(math.ceil(0.2 * n)))
    top20 = math.fsum(row_sum[k] for k in ks[:k20]) / total_sum * 100
    return {"n": n, "cr3": cr3, "cr5": cr5, "k20": k20, "top20": top20, "keys": ks}


def period_of(v, period):
    pd_ = parse_date(v)
    if pd_ is None:
        return None
    (y, m, d), _ = pd_
    if period == "month":
        if m == 0:
            return (y, 0, 0), f"{y:04d}"
        return (y, m, 0), f"{y:04d}-{m:02d}"
    if d == 0:
        return None
    try:
        iso = date(y, m, d).isocalendar()
    except ValueError:
        return None
    return (iso[0], iso[1], 0), f"{iso[0]:04d}-W{iso[1]:02d}"


def mom_stats(data, vi, di, period):
    buckets, bad = {}, 0
    for r in data:
        key = period_of(r[di], period)
        if key is None:
            bad += 1
            continue
        x = parse_num(r[vi])
        if x is None:
            continue
        k, lab = key
        if k not in buckets:
            buckets[k] = [lab, 0.0]
        buckets[k][1] += x
    out, prev = [], None
    for k in sorted(buckets):
        lab, v = buckets[k]
        chg = (v - prev) / prev * 100 if prev not in (None, 0) else None
        out.append({"label": lab, "v": v, "prev": prev,
                    "chg": chg, "diff": (v - prev) if prev is not None else None})
        prev = v
    return out, bad


def z_anomalies(data, vi, dims):
    vals = [(i, parse_num(data[i][vi])) for i in range(len(data))]
    vals = [(i, x) for i, x in vals if x is not None]
    if len(vals) < 3:
        return [], None, None
    xs = [x for _, x in vals]
    mean = math.fsum(xs) / len(xs)
    sd = statistics.pstdev(xs) if len(xs) > 1 else 0.0
    if sd <= 0:
        return [], mean, sd
    out = []
    for i, x in vals:
        z = (x - mean) / sd
        if abs(z) >= Z_LIMIT:
            out.append({"i": i, "v": x, "z": z,
                        "dims": "｜".join(cell_text(data[i][d]) or "（空）" for d in dims)})
    out.sort(key=lambda a: -abs(a["z"]))
    return out[:MAX_ANOM], mean, sd


# ---------------------------------------------------------------- 发现清单

def build_findings(ctx):
    F = []

    def add(title, basis, advice):
        F.append((title, basis, advice))

    n = ctx["n"]
    k = ctx["k"]
    mname = ctx["mname"]
    agg_cn = AGGS[ctx["agg"]]
    dim1, dim2 = ctx["dim1"], ctx["dim2"]
    total = ctx["total_sum"]
    pv = ctx["pv"]
    con = ctx["con"]
    ks = con["keys"]

    add("数据规模和口径",
        f"共 {n} 行明细、{len(ctx['dims'])} 个维度列、{len(ctx['meas'])} 个度量列；"
        f"按「{dim1}」分成 {k} 类，度量用「{mname}」，聚合是{agg_cn}。"
        f"全表「{mname}」总计 {fmt_num(total)}，平均每行 {fmt_num(ctx['row_mean'])}，"
        f"中位数 {fmt_num(ctx['median'])}。",
        "先确认一行代表什么（一笔订单、一天、一个客户），口径不对的话后面的占比和排名都会偏。")

    if k >= 2 and total > 0 and ks:
        top = ks[0]
        s1 = pv["row_sum"].get(top, 0.0)
        add("头部集中度",
            f"最大的一类是「{top}」，{fmt_num(s1)}，占全表 {fmt_pct(s1 / total * 100)}；"
            f"CR3 {fmt_pct(con['cr3'])}、CR5 {fmt_pct(con['cr5'])}；"
            f"前 20% 的类别（{con['k20']} 类）合计占 {fmt_pct(con['top20'])}。",
            ("集中度高，盯住头部两三类的波动比看整体均值有用；给头部单独定目标、库存和人力。"
             if (con["cr3"] or 0) >= 60 else
             "结构比较分散，别用整体均值代表任何一类，按分组分别定策略。"
             if (con["cr3"] or 0) <= 35 else
             "集中度中等，头部要守、长尾要看看有没有被忽略的小类。"))

    if k >= 6 and total > 0 and ks:
        top3, bot3 = ks[:3], ks[-3:][::-1]
        st = math.fsum(pv["row_sum"].get(x, 0.0) for x in top3)
        sb = math.fsum(pv["row_sum"].get(x, 0.0) for x in bot3)
        add("前三是谁、后三是谁",
            f"前三名 {'、'.join(top3)} 合计 {fmt_num(st)}，占 {fmt_pct(st / total * 100)}；"
            f"后三名 {'、'.join(bot3)} 合计 {fmt_num(sb)}，占 {fmt_pct(sb / total * 100)}。",
            "先分清后三名是暂时没做（缺货、没人跟）还是结构性做不起来：前者补资源，后者考虑合并或放弃。")

    if dim2 and pv["matrix"] and len(pv["cols"]) >= 2 and total > 0:
        best = None
        for ri, r in enumerate(pv["rows"]):
            for ci, c in enumerate(pv["cols"]):
                v = pv["matrix"][ri][ci]
                if best is None or v > best[0]:
                    best = (v, r, c)
        if best:
            v, r, c = best
            rs = pv["row_sum"].get(r, 0.0)
            cs = pv["col_sum"].get(c, 0.0)
            add("交叉表里最重的一格",
                f"「{r} × {c}」这一格是 {fmt_num(v)}，占全表 {fmt_pct(v / total * 100)}；"
                f"这一行合计占 {fmt_pct(rs / total * 100)}，这一列合计占 {fmt_pct(cs / total * 100)}。",
                "这个组合是整体数的主要来源，也是波动的主要来源；拆开看客户、价格、活动再下结论。")

    mom = ctx["mom"]
    if len(mom) >= 2:
        last, hi, lo = mom[-1], max(mom, key=lambda m: m["v"]), min(mom, key=lambda m: m["v"])
        if last["chg"] is None:
            chg_txt = "上期为 0，算不出环比"
        else:
            chg_txt = f"环比 {last['chg']:+.1f}%（变化 {fmt_num(last['diff'])}）"
        ratio = (hi["v"] / lo["v"]) if lo["v"] else None
        add("时间上的起伏",
            f"按{PERIODS[ctx['period']]}看共 {len(mom)} 期：最近一期「{last['label']}」"
            f"{fmt_num(last['v'])}，{chg_txt}；最高「{hi['label']}」{fmt_num(hi['v'])}，"
            f"最低「{lo['label']}」{fmt_num(lo['v'])}"
            + (f"，最高是最低的 {ratio:.1f} 倍。" if ratio else "。"),
            ("最近一期掉了，先查是不是少录了天数或订单，再看渠道和大客户。"
             if (last["chg"] or 0) <= -10 else
             "最近一期涨了，要说清涨在哪一类、哪个渠道；说不清的先当一次性因素。"
             if (last["chg"] or 0) >= 10 else
             "整体平稳，差别在结构上，去看透视表和 Top/Bottom。"))

    an = ctx["anom"]
    if an:
        s = math.fsum(a["v"] for a in an)
        top = an[0]
        add("离群的明细行",
            f"按「{mname}」算 Z 分数，|Z|≥{Z_LIMIT} 的明细 {len(an)} 行，合计 {fmt_num(s)}，"
            f"占全表 {fmt_pct(s / total * 100) if total else '—'}；最极端是第 {top['i'] + 2} 行"
            f"「{top['dims']}」，{fmt_num(top['v'])}，Z={top['z']:+.1f}。",
            "逐行核实：大单、退货冲销、同一单拆成几行、单位写错（元写成万元）。核实前别把这些行当正常业务看趋势。")

    if ctx["issues"]:
        add("数据质量要先处理",
            "；".join(ctx["issues"]) + "。",
            "空值会被跳过或当 0，重复行会让合计翻倍；先按 check 的提示改表，再重跑分析。")

    price = ctx["price"]
    if price:
        add("量和价要一起看",
            f"整体「{price['amt_name']}」{fmt_num(price['amt'])} ÷「{price['qty_name']}」"
            f"{fmt_num(price['qty'])} = 平均单价 {fmt_num(price['unit'])}；"
            f"按「{dim1}」看，「{price['hi']}」最高 {fmt_num(price['hi_u'])}，"
            f"「{price['lo']}」最低 {fmt_num(price['lo_u'])}，相差 {price['ratio']:.1f} 倍。",
            "单价高的组合看能不能复制，单价低但量大的组合看毛利；只按销售额排名会漏掉后者。")

    if k >= 6 and total > 0 and ks:
        small = [x for x in ks if pv["row_sum"].get(x, 0.0) / total < 0.01]
        half = ks[len(ks) // 2:]
        sh = math.fsum(pv["row_sum"].get(x, 0.0) for x in small)
        s_half = math.fsum(pv["row_sum"].get(x, 0.0) for x in half)
        add("长尾有多长",
            f"{k} 类里有 {len(small)} 类各自占比不到 1%，合计只占 {fmt_pct(sh / total * 100)}；"
            f"后一半（{len(half)} 类）合计占 {fmt_pct(s_half / total * 100)}。",
            "占比不到 1% 的类别单独管，管理成本会超过贡献；考虑并成「其他」或统一策略。")

    gap = ((abs(ctx["row_mean"] - ctx["median"]) / abs(ctx["median"]))
           if ctx["median"] else 0.0)
    pads = [
        ("数值分布",
         f"「{mname}」均值 {fmt_num(ctx['row_mean'])}，中位数 {fmt_num(ctx['median'])}，"
         f"最大 {fmt_num(ctx['vmax'])}，最小 {fmt_num(ctx['vmin'])}。",
         ("均值和中位数差得多，说明少数大行把均值拉高了；看数时两个一起给，别只报均值。"
          if gap > 0.2 else
          "均值和中位数接近，分布比较均匀；真要看差异，还是回到分组和明细行。")),
        ("最大的一行",
         f"最大一行在第 {ctx['max_row']} 行，{fmt_num(ctx['vmax'])}"
         + (f"，占全表 {fmt_pct(ctx['vmax'] / total * 100)}。" if total else "。"),
         "单行占比高，先确认它不是重复录入或把汇总行当明细混进来了。"),
        ("类别和行的分布",
         f"「{dim1}」{k} 类、{n} 行，平均每类 {n / k:.1f} 行。"
         if k else f"表里 {n} 行，没有可用的维度列。",
         "有的类别只有一两行，它的占比和均值都不稳；看趋势前先看这类有多少行撑着。"),
    ]
    if total <= 0:
        pads.append(("总计是 0 或负数",
                     f"全表「{mname}」总计 {fmt_num(total)}，占比和集中度算不出来，或者算出来没有意义。",
                     "先查是不是度量列选错、单位写错，或者退货冲销把合计冲成了 0 和负数；口径确认了再重跑。"))
    pads += [
        ("各类的行数",
         (f"「{dim1}」里行数最多的是「{ctx['cnt_hi'][0]}」，{ctx['cnt_hi'][1]} 行，"
          f"占全部 {n} 行的 {ctx['cnt_hi'][1] / n * 100:.1f}%；"
          f"最少的是「{ctx['cnt_lo'][0]}」，{ctx['cnt_lo'][1]} 行。")
         if k and n else f"表里 {n} 行。",
         "行数差得多说明样本不均，小样本那几类的占比和均值都不稳，别拿它当趋势。"),
    ]
    used = {x[0] for x in F}
    for t, b, a in pads:
        if len(F) >= 5:
            break
        if t not in used:
            add(t, b, a)
            used.add(t)
    return F[:8]


# ---------------------------------------------------------------- Word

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
        q = self.p(text, size, "黑体", True, before=12, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def save(self, out):
        self.d.save(str(out))


def write_docx(out, ctx):
    d = Doc()
    d.p(f"{ctx['title']} 透视分析发现清单", 19, "黑体", True, center=True, after=2)
    d.p(f"{ctx['n']} 行　｜　{ctx['by_txt']}　｜　度量：{ctx['mname']}（{AGGS[ctx['agg']]}）"
        f"　｜　来源：{ctx['source']}", 9.5, color=(110, 110, 110), center=True, after=10)
    d.p(f"下面 {len(ctx['findings'])} 条都是从这张表直接算出来的，每条写了数字依据和建议。"
        f"先核对数字口径，再拿去开会或改表。", 11, after=4)

    for i, (t, basis, advice) in enumerate(ctx["findings"], 1):
        d.h(f"发现 {i}｜{t}")
        q = d.p(after=2)
        d.run(q, "依据：", 11, "黑体", True)
        d.run(q, basis)
        q = d.p(after=2)
        d.run(q, "建议：", 11, "黑体", True)
        d.run(q, advice)

    d.h("口径和没算的")
    for t in ctx["notes"]:
        d.p("· " + t)
    d.p()
    d.hint("数都来自这张表，没有补数；口径以业务台账为准。")
    d.save(out)


# ---------------------------------------------------------------- Excel

def _style(ws, ncol, widths, header_row):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j in range(1, ncol + 1):
        c = ws.cell(row=header_row, column=j)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="EAF0FB")
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1).coordinate
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def _title(ws, text, ncol):
    from openpyxl.styles import Font
    ws.cell(row=1, column=1, value=text).font = Font(bold=True, size=13)
    if ncol > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)


def _num_fmt(ws, first_row, ncol, cols):
    for row in ws.iter_rows(min_row=first_row, min_col=1, max_col=ncol):
        for j in cols:
            if j <= len(row):
                row[j - 1].number_format = "#,##0.##"


def write_xlsx(out, ctx):
    from openpyxl import Workbook
    from openpyxl.styles import Font

    wb = Workbook()
    pv, con = ctx["pv"], ctx["con"]

    # 总览
    ws = wb.active
    ws.title = "总览"
    _title(ws, "透视分析总览", 2)
    rows = [
        ("来源文件", ctx["file"]),
        ("工作表", ctx["sheet"]),
        ("数据行数", ctx["n"]),
        ("列数", len(ctx["heads"])),
        ("维度列", "、".join(c["name"] for c in ctx["dims"])),
        ("度量列", "、".join(c["name"] for c in ctx["meas"])),
        ("编号列（跳过）", "、".join(c["name"] for c in ctx["ids"]) or "—"),
        ("分析维度", " × ".join(ctx["by"])),
        ("分析度量", ctx["mname"]),
        ("聚合方式", AGGS[ctx["agg"]]),
        ("类别数", ctx["k"]),
        ("总计", round(ctx["total_sum"], 6)),
        ("每行均值", round(ctx["row_mean"], 6)),
        ("中位数", round(ctx["median"], 6)),
        ("最大一行", f"第 {ctx['max_row']} 行，{fmt_num(ctx['vmax'])}"),
        ("最大类", (f"{con['keys'][0]}（{fmt_num(pv['row_sum'].get(con['keys'][0], 0.0))}，"
                    f"{fmt_pct(pv['row_sum'].get(con['keys'][0], 0.0) / ctx['total_sum'] * 100)}）"
                    if con["keys"] and ctx["total_sum"] else "—")),
        ("CR3", fmt_pct(con["cr3"])),
        ("CR5", fmt_pct(con["cr5"])),
        ("前 20% 类别占比", (f"{con['k20']} 类，{fmt_pct(con['top20'])}" if con["top20"] is not None else "—")),
        ("环比期内数", (f"{len(ctx['mom'])} 期（按{PERIODS[ctx['period']]}）"
                        if len(ctx["mom"]) else f"跳过：{ctx['mom_reason']}")),
        ("异常行数（|Z|≥2.5）", len(ctx["anom"])),
        ("异常涉及合计", round(math.fsum(a["v"] for a in ctx["anom"]), 6)),
        ("数据质量", "；".join(ctx["issues"]) or "没发现明显问题"),
        ("口径", "占比一律按全表合计算，分母是总计；交叉表空着的格子写 0。"),
        ("说明", "本机生成，不联网、不上传；表头里的单位（万元等）不会自动换算。"),
    ]
    for i, (a, b) in enumerate(rows, start=2):
        ws.cell(row=i, column=1, value=a).font = Font(bold=True)
        c = ws.cell(row=i, column=2, value=b)
        if isinstance(b, (int, float)):
            c.number_format = "#,##0.##"
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 62

    # 透视
    ws = wb.create_sheet("透视")
    if ctx["dim2"]:
        title = f"透视：{ctx['dim1']} × {ctx['dim2']}，{ctx['mname']} {AGGS[ctx['agg']]}"
        head = [ctx["dim1"]] + pv["cols"] + ["合计"]
        _title(ws, title, len(head))
        ws.append([])          # 占位到第 2 行
        for j, h in enumerate(head, 1):
            ws.cell(row=2, column=j, value=h)
        for ri, r in enumerate(pv["rows"], start=3):
            ws.cell(row=ri, column=1, value=r)
            for ci, c in enumerate(pv["cols"], start=2):
                ws.cell(row=ri, column=ci, value=round(pv["matrix"][ri - 3][ci - 2], 6))
            ws.cell(row=ri, column=len(head), value=round(pv["row_tot"].get(r, 0.0), 6))
        tr = len(pv["rows"]) + 3
        ws.cell(row=tr, column=1, value="合计")
        for ci, c in enumerate(pv["cols"], start=2):
            ws.cell(row=tr, column=ci, value=round(pv["col_tot"].get(c, 0.0), 6))
        ws.cell(row=tr, column=len(head), value=round(pv["grand"], 6))
        _style(ws, len(head), [18] + [14] * (len(head) - 1), 2)
        _num_fmt(ws, 3, len(head), list(range(2, len(head) + 1)))
        ws.cell(row=tr, column=1).font = Font(bold=True)
        ws.cell(row=tr, column=len(head)).font = Font(bold=True)
    else:
        head = [ctx["dim1"], f"{ctx['mname']}（{AGGS[ctx['agg']]}）", "占比（%）"]
        _title(ws, f"透视：按 {ctx['dim1']}，{ctx['mname']} {AGGS[ctx['agg']]}", len(head))
        ws.append([])
        for j, h in enumerate(head, 1):
            ws.cell(row=2, column=j, value=h)
        for ri, r in enumerate(pv["rows"], start=3):
            v = pv["row_tot"].get(r, 0.0)
            sh = (pv["row_sum"].get(r, 0.0) / ctx["total_sum"] * 100) if ctx["total_sum"] else 0.0
            ws.cell(row=ri, column=1, value=r)
            ws.cell(row=ri, column=2, value=round(v, 6))
            ws.cell(row=ri, column=3, value=round(sh, 4))
        tr = len(pv["rows"]) + 3
        ws.cell(row=tr, column=1, value="合计")
        ws.cell(row=tr, column=2, value=round(pv["grand"], 6))
        ws.cell(row=tr, column=3, value=100.0 if ctx["total_sum"] else 0.0)
        _style(ws, len(head), [20, 18, 12], 2)
        _num_fmt(ws, 3, len(head), [2, 3])
        for j in (1, 2, 3):
            ws.cell(row=tr, column=j).font = Font(bold=True)

    # Top / Bottom
    ws = wb.create_sheet("Top与Bottom")
    head = ["方向", "名次", ctx["dim1"], f"{ctx['mname']}（{AGGS[ctx['agg']]}）", "占比（%）", "累计占比（%）"]
    _title(ws, f"Top {TOP_N} / Bottom {TOP_N}：按 {ctx['dim1']}", len(head))
    ws.append([])
    for j, h in enumerate(head, 1):
        ws.cell(row=2, column=j, value=h)
    total = ctx["total_sum"]
    seq = []
    for i, key in enumerate(con["keys"][:TOP_N], 1):
        seq.append(("Top", i, key))
    for i, key in enumerate(con["keys"][-TOP_N:][::-1], 1):
        seq.append(("Bottom", i, key))
    acc = {"Top": 0.0, "Bottom": 0.0}
    r = 3
    for kind, rank, key in seq:
        v = pv["row_tot"].get(key, 0.0)
        sh = (pv["row_sum"].get(key, 0.0) / total * 100) if total else 0.0
        acc[kind] += sh
        for j, val in enumerate([kind, rank, key, round(v, 6), round(sh, 4), round(acc[kind], 4)], 1):
            ws.cell(row=r, column=j, value=val)
        r += 1
    if len(con["keys"]) <= 2 * TOP_N:
        ws.cell(row=r + 1, column=1, value="注")
        ws.cell(row=r + 1, column=2,
                value=f"类别只有 {len(con['keys'])} 个，不足 {2 * TOP_N} 个，"
                      "Top 和 Bottom 是同一批类别的正序和倒序，后几名请看 Bottom。")
    _style(ws, len(head), [9, 7, 20, 18, 11, 13], 2)
    _num_fmt(ws, 3, len(head), [4, 5, 6])

    # 环比
    ws = wb.create_sheet("环比")
    head = ["期间", "合计", "上期", "环比（%）", "变化额"]
    _title(ws, f"环比：按{PERIODS[ctx['period']]}，{ctx['mname']} 合计", len(head))
    ws.append([])
    for j, h in enumerate(head, 1):
        ws.cell(row=2, column=j, value=h)
    r = 3
    if ctx["mom"]:
        for m in ctx["mom"]:
            for j, val in enumerate([m["label"], round(m["v"], 6),
                                     (round(m["prev"], 6) if m["prev"] is not None else "—"),
                                     (round(m["chg"], 2) if m["chg"] is not None else "—"),
                                     (round(m["diff"], 6) if m["diff"] is not None else "—")], 1):
                ws.cell(row=r, column=j, value=val)
            r += 1
        note = (f"共 {len(ctx['mom'])} 期" +
                (f"，{ctx['mom_bad']} 行日期认不出已跳过" if ctx["mom_bad"] else "") +
                "。只列有数据的期，上期指上一个有数据的期；第一期的「环比」和「变化额」留「—」。")
    else:
        ws.cell(row=3, column=1, value="（跳过）")
        ws.cell(row=3, column=2, value=ctx["mom_reason"])
        note = ctx["mom_reason"]
    _style(ws, len(head), [14, 16, 16, 12, 16], 2)
    _num_fmt(ws, 3, len(head), [2, 3, 4, 5])
    ws.cell(row=r + 1, column=1, value=note).font = Font(size=9, color="666666")

    # 异常
    ws = wb.create_sheet("异常")
    dh = [c["name"] for c in ctx["dims"]]
    head = ["行号"] + dh + [ctx["mname"], "Z 分数", "方向"]
    _title(ws, f"Z 分数异常：|Z|≥{Z_LIMIT} 的明细行（按「{ctx['mname']}」算）", len(head))
    ws.append([])
    for j, h in enumerate(head, 1):
        ws.cell(row=2, column=j, value=h)
    r = 3
    if ctx["anom"]:
        for a in ctx["anom"]:
            row = data_row_vals(ctx["data"], a["i"], ctx["dims"])
            for j, val in enumerate([a["i"] + 2] + row + [round(a["v"], 6), round(a["z"], 2),
                                                          "偏高" if a["z"] > 0 else "偏低"], 1):
                ws.cell(row=r, column=j, value=val)
            r += 1
        note = (f"共 {len(ctx['anom'])} 行，最多列 {MAX_ANOM} 行；"
                f"均值 {fmt_num(ctx['z_mean'])}，标准差 {fmt_num(ctx['z_sd'])}。")
    else:
        ws.cell(row=3, column=1, value="（无）")
        ws.cell(row=3, column=2,
                value="没有 |Z|≥2.5 的明细行：数值分布比较均匀，或者标准差为 0（每行都差不多）。")
        note = "Z 分数=（单行值−均值）÷ 标准差。"
    _style(ws, len(head), [7] + [16] * len(dh) + [16, 10, 8], 2)
    _num_fmt(ws, 3, len(head), list(range(2 + len(dh), len(head) + 1)))
    ws.cell(row=r + 1, column=1, value=note).font = Font(size=9, color="666666")

    wb.save(out)


def data_row_vals(data, i, dims):
    out = []
    for c in dims:
        v = data[i][c["i"]]
        out.append(cell_text(v) if not blank(v) else "（空）")
    return out


# ---------------------------------------------------------------- 命令：sample

REGIONS = ["华东", "华南", "华北", "西南", "华中"]
CATS = ["手机", "笔记本", "配件", "家电"]
CHANNELS = ["直营", "电商", "分销", "团购"]
SELLERS = ["王磊", "李婷", "张伟", "陈静", "刘洋", "赵敏", "周涛", "孙悦"]
PRICE = {"手机": 3200, "笔记本": 6800, "配件": 260, "家电": 1800}
REGION_K = {"华东": 1.35, "华南": 1.15, "华北": 1.0, "西南": 0.82, "华中": 0.92}
SEASON = [0.82, 0.76, 0.95, 0.93, 1.0, 1.32, 0.98, 1.02, 1.1, 1.12, 1.42, 1.28]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "明细表.xlsx")
    rng = random.Random(20251204)
    rows = []
    qty_mid = {"手机": 18, "笔记本": 5, "配件": 70, "家电": 7}
    # 12 个月，每月 8–9 行，共 100 行；每月四个品类各占一遍，月份的起伏主要来自季节
    per_month = [8] * 8 + [9] * 4
    for mi, cnt in enumerate(per_month):
        m = mi + 1
        for j in range(cnt):
            cat = CATS[j % len(CATS)]
            reg = REGIONS[(mi + j) % len(REGIONS)]
            ch = CHANNELS[(mi * 2 + j) % len(CHANNELS)]
            seller = SELLERS[(mi + j * 3) % len(SELLERS)]
            qty = max(1, int(round(qty_mid[cat] * rng.uniform(0.85, 1.15) * REGION_K[reg]
                                   * (1.3 if ch == "电商" else 1.0))))
            unit = PRICE[cat] * rng.uniform(0.9, 1.12)
            amount = qty * unit * SEASON[mi]
            cost = amount * rng.uniform(0.62, 0.86)
            rows.append([date(2025, m, rng.randint(1, 27)), reg, cat, ch, seller,
                         qty, round(amount, 2), round(cost, 2)])
    # 故意留 3 个大单，让 Z 分数能挑出来（只放大数量，单价不变）
    for i in (12, 37, 65):
        rows[i][5] = int(rows[i][5] * 6)
        rows[i][6] = round(rows[i][6] * 6, 2)
        rows[i][7] = round(rows[i][7] * 6, 2)

    wb = Workbook()
    ws = wb.active
    ws.title = "明细表"
    heads = ["日期", "地区", "品类", "渠道", "销售员", "销量", "金额（元）", "成本（元）"]
    ws.append(heads)
    for r in rows:
        ws.append(r)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="EAF0FB")
        c.alignment = Alignment(horizontal="center")
    for row in ws.iter_rows(min_row=2, max_row=len(rows) + 1, min_col=1, max_col=1):
        for c in row:
            c.number_format = "yyyy-mm-dd"
    for row in ws.iter_rows(min_row=2, max_row=len(rows) + 1, min_col=7, max_col=8):
        for c in row:
            c.number_format = "#,##0.00"
    for j, w in enumerate([12, 9, 9, 9, 10, 8, 14, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"
    wb.save(out)
    print(f"已生成示例表：{out}")
    print(f"  {len(rows)} 行 × {len(heads)} 列：日期（2025-01-01 至 2025-12-27）、地区（{len(REGIONS)} 个）、"
          f"品类（{len(CATS)} 个）、渠道（{len(CHANNELS)} 个）、销售员（{len(SELLERS)} 人）、销量、金额、成本。")
    print(f"  表里埋了 3 个异常大的行，异常 sheet 应该能挑出来。")
    print(f"  接着跑：check {out.name}；analyze {out.name} --by 地区,品类")
    return 0


# ---------------------------------------------------------------- 命令：check

def cmd_check(a):
    f = hk.need_file(a.file)
    if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；.xls、.et 先用 Excel 另存为 .xlsx")
    heads, data, cols, sheet = read_frame(f, a.sheet)
    where = f"表「{sheet}」" if sheet != f.name else ""
    print(f"检查：{f.name}（{where}表头第 1 行，数据 {len(data)} 行 × {len(heads)} 列）")
    kind_cn = {"date": "日期", "num": "数字", "text": "文本", "id": "编号"}
    print("列一览：" + "　".join(
        f"{c['name']}（{kind_cn[c['kind']]} {c['distinct']} 类"
        f"{'，百分数' if c['pct'] else ''}）" for c in cols))
    dims = [c for c in cols if c["kind"] in ("date", "text")]
    meas = [c for c in cols if c["kind"] == "num"]
    if dims or meas:
        print(f"认出的度量：{'、'.join(c['name'] for c in meas) or '一个都没有'}；"
              f"维度：{'、'.join(c['name'] for c in dims) or '一个都没有'}")
    print()

    issues = []
    if not data:
        issues.append(("✘", "只有表头，没有数据行",
                       "第 2 行往下填明细；一行一条记录（比如一行一个「日期 × 地区 × 品类」）。"))
    if len(heads) < 2:
        issues.append(("✘", "只有一列",
                       "至少要一维一量：一个分组列（地区、品类、日期）加一个数字列（金额、数量）。"))
    dup = duplicate_heads(heads)
    if dup:
        issues.append(("✘", f"表头重复：{'、'.join(dup)}",
                       "两列同名，程序分不清用哪列。改成「金额（元）」「金额（万元）」这种不同的名字，或删掉多余的列。"))
    if not meas:
        issues.append(("✘", "一列数字都没认出来",
                       "至少要一列纯数字（金额、销量、人数）。把货币符号、千分位、中文单位去掉，"
                       "或者把单元格格式设成「数值」。"))
    if not dims:
        issues.append(("⚠", "没有能分组的维度列",
                       "至少要一列文本（地区、品类、渠道）或日期，才能做透视；否则只能按行号看。"))

    for c in cols:
        h = c["name"].lower().replace(" ", "")
        if c["kind"] == "text" and any(k in h for k in MEASURE_HINT) and c["n"] > 0:
            ex = "、".join(f"「{s}」" for s in c["sample"] if s)
            issues.append(("✘", f"「{c['name']}」看着是数字列，但认出来是文本（{c['n']} 行，如 {ex}）",
                           "这列会被当成分类，做不了度量。去掉「元」「万」「/箱」这类字，单位和货币符号写进表头，"
                           "单元格格式设成「数值」。"))
        if c["kind"] == "text" and c["distinct"] > MAX_CLASS:
            issues.append(("✘", f"「{c['name']}」有 {c['distinct']} 个不同取值，超过 {MAX_CLASS} 类",
                           "透视表按类一行，几十上百类会散成一片、也没法看占比。改法：把细分归到上一级"
                           "（SKU 归到品类、客户归到区域），或者换成类少的列再跑。"))
        elif c["kind"] == "text" and 8 < c["distinct"] <= MAX_CLASS:
            issues.append(("⚠", f"「{c['name']}」有 {c['distinct']} 类",
                           "透视表会很长；Top/Bottom 只取前 10，占比靠后的会看不到名字。"))
        if c["near"] and (c["kind"] == "num"
                          or c["near"] >= max(1, 0.3 * max(c["n"], 1))):
            ex = "、".join(f"「{s}」" for s in c["sample"] if s) or "—"
            issues.append(("⚠", f"「{c['name']}」有 {c['near']} 行像数字但读不出（如 {ex}）",
                           "能认的写法：1,234（千分位）、¥1,234（货币符号）、12%（百分比）、(300)（负数）；"
                           "「300元」「约500」「一万」这种读不出，这些行的数会被跳过，"
                           "改成纯数字、单位写进表头。"))
        if c["pct_ok"] and c["num_ok"] and not c["pct"]:
            issues.append(("⚠", f"「{c['name']}」里有百分比写法（{c['pct_ok']} 行）",
                           "百分比读成 12（不是 0.12），求和没有意义；这类列建议用 --agg mean。"))
        if c["empty"] and c["empty"] >= max(1, 0.3 * max(len(data), 1)):
            issues.append(("⚠", f"「{c['name']}」空着 {c['empty']} 行",
                           "空值不进 sum/count/mean，分组里合并成「（空）」；合计会比实际小，最好补齐或删行。"))
        if c["kind"] == "date" and c["date_ok"] < c["n"]:
            issues.append(("⚠", f"「{c['name']}」有 {c['n'] - c['date_ok']} 行日期认不出",
                           "认得的写法：2025-01、2025/1/5、2025年1月、202501、20250105、2025-Q1；"
                           "认不出的行会跳过，环比的一期可能就空了。"))
        elif c["kind"] == "text" and any(k in h for k in DATE_HINT) and c["n"] > 0:
            issues.append(("⚠", f"「{c['name']}」像日期列，但 {c['n'] - c['date_ok']} 行认不出",
                           "统一成 2025-01 或 2025/1/5 的写法。这列认不出日期，环比会跳过，"
                           "透视里也只能当普通分类。"))
        if c["kind"] == "num" and c["num_ok"] and any((parse_num(r[c["i"]]) or 0) < 0 for r in data):
            issues.append(("⚠", f"「{c['name']}」里有负数",
                           "负数多半是退货、冲销；合计是净额，占比会因此变化，知道是不是扣减过的再解读。"))

    # 完全重复的行
    seen, dup_rows = {}, 0
    for r in data:
        key = tuple(cell_text(v) for v in r)
        if key in seen:
            dup_rows += 1
        else:
            seen[key] = 1
    if dup_rows:
        issues.append(("⚠", f"有 {dup_rows} 行和前面的行完全一样",
                       "重复录一次，合计就翻一倍。确认是重复还是真有同一天同金额的两单，重复的删掉。"))

    if issues:
        for lv, what, how in issues:
            print(f"{lv} {what}")
            print(f"   → {how}")
    else:
        print("✔ 没发现明显问题。")
    print()

    if dims and meas:
        first = next((c for c in dims if c["kind"] == "text"), dims[0])
        by = first["name"]
        m = next((c["name"] for c in meas if "金额" in c["name"]), meas[0]["name"])
        periods = [c for c in dims if c["kind"] == "date"]
        print(f"会出来的东西：按「{by}」的透视（{first['distinct']} 类，度量「{m}」）、Top 10 / Bottom 10、"
              + (f"按月环比（用「{periods[0]['name']}」）" if periods else "环比（没有认得出的日期列，会跳过）")
              + "、Z 分数异常、5–8 条发现。")
        if periods and periods[0]["distinct"] > 31:
            print(f"注：「{periods[0]['name']}」有 {periods[0]['distinct']} 个不同日期，"
                  "透视时自动按月合并（加 --period week 按周），不用改表。")
        print(f"接着跑：analyze {f.name} --by {by}")
    else:
        print("列还不够做透视：至少要一个维度列和一个数字列，改完再跑 check。")
    return 0


# ---------------------------------------------------------------- 命令：analyze

def pick_measure(cols, meas, want=None):
    if want:
        c = col_by_name(cols, want)
        if c["kind"] != "num":
            raise hk.UserError(f"「{want}」不是数字列，不能当度量。数字列有："
                               f"{'、'.join(x['name'] for x in meas)}")
        return c
    for k in ("金额", "销售额", "收入", "营收", "销量", "数量"):
        for c in meas:
            if k in c["name"]:
                return c
    return meas[0]


def cmd_analyze(a):
    f = hk.need_file(a.file)
    if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；.xls、.et 先用 Excel 另存为 .xlsx")
    if a.agg not in AGGS:
        raise hk.UserError(f"--agg 只认 sum、count、mean、share，不认「{a.agg}」。"
                           "sum 求和、count 数行、mean 均值、share 占全表百分比。")
    if a.period not in PERIODS:
        raise hk.UserError(f"--period 只认 month 或 week，不认「{a.period}」；环比默认按月。")

    heads, data, cols, sheet = read_frame(f, a.sheet)
    dup = duplicate_heads(heads)
    if dup:
        raise hk.UserError(f"表头重复：{'、'.join(dup)}。两列同名分不清用哪列，"
                           "改成「金额（元）」「金额（万元）」这种不同的名字再跑。")
    if not data:
        raise hk.UserError("这张表只有表头，没有数据行；第 2 行往下填明细再跑。")
    dims = [c for c in cols if c["kind"] in ("date", "text")]
    meas = [c for c in cols if c["kind"] == "num"]
    ids = [c for c in cols if c["kind"] == "id"]
    if not meas:
        raise hk.UserError("一列数字都没认出来，做不了透视。至少要一列纯数字（金额、销量、人数）；"
                           "货币符号、千分位、中文单位先去掉。")
    if not dims:
        raise hk.UserError("没有能分组的维度列。至少要一列文本（地区、品类、渠道）或日期。")

    if a.by:
        by = [x.strip() for x in re.split(r"[,，]", a.by) if x.strip()]
    else:
        first = next((c for c in dims if c["kind"] == "text"), dims[0])
        by = [first["name"]]
    if not by:
        raise hk.UserError("--by 后面要写列名，比如 --by 地区 或 --by 地区,品类。")
    if len(by) > 2:
        raise hk.UserError(f"--by 最多写 2 个维度，你写了 {len(by)} 个。比如 --by 地区,品类。")
    if len(set(by)) < len(by):
        raise hk.UserError("--by 里有两个一样的列名，换一列。")
    dc = []
    for name in by:
        c = col_by_name(cols, name)
        if c["kind"] not in ("date", "text"):
            raise hk.UserError(f"「{name}」是{'数字' if c['kind'] == 'num' else '编号'}列，不能当维度；"
                               f"维度要文本或日期列，比如 地区、品类、月份。")
        dc.append(c)
    mc = pick_measure(cols, meas, a.measure)

    di = [c["i"] for c in dc]
    vi = mc["i"]
    k1 = dim_labels(data, dc[0], a.period)
    k2 = dim_labels(data, dc[1], a.period) if len(dc) > 1 else None
    pv = cross_tab(data, k1, k2, vi, a.agg,
                   dc[0]["is_date"], dc[1]["is_date"] if len(dc) > 1 else False)

    total_sum = pv["total_sum"]
    row_vals = [parse_num(r[vi]) for r in data]
    row_vals = [x for x in row_vals if x is not None]
    row_mean = math.fsum(row_vals) / len(row_vals) if row_vals else 0.0
    median = statistics.median(row_vals) if row_vals else 0.0
    vmax = max(row_vals) if row_vals else 0.0
    vmin = min(row_vals) if row_vals else 0.0
    max_row = (max(range(len(data)), key=lambda i: parse_num(data[i][vi]) if parse_num(data[i][vi]) is not None
                   else float("-inf")) + 2) if row_vals else 0

    con = concentration(pv["row_sum"], total_sum)
    counts = [(kk, len(v)) for kk, v in pv["row_idx"].items()]
    cnt_hi = max(counts, key=lambda x: (x[1], x[0])) if counts else ("—", 0)
    cnt_lo = min(counts, key=lambda x: (x[1], x[0])) if counts else ("—", 0)

    # 环比
    date_cols = [c for c in dims if c["kind"] == "date"]
    mom, mom_bad, mom_reason = [], 0, ""
    if not date_cols:
        mom_reason = "表里没有认得出的日期列，环比跳过"
    else:
        dcol = date_cols[0]
        mom, mom_bad = mom_stats(data, vi, dcol["i"], a.period)
        if len(mom) < 2:
            mom_reason = f"「{dcol['name']}」按{PERIODS[a.period]}只分出 {len(mom)} 期，算不了环比"
            mom = []
        elif mom_bad:
            mom_reason = f"「{dcol['name']}」有 {mom_bad} 行日期认不出，已跳过"

    anom, z_mean, z_sd = z_anomalies(data, vi, di)

    # 两个维度时补上列合计（发现清单要用）
    pv["col_sum"] = {k: gstat(v, data, vi, "sum") for k, v in pv["col_idx"].items()} if len(dc) > 1 else {}

    issues = []
    empty_cells = sum(c["empty"] for c in cols)
    if empty_cells:
        issues.append(f"空值 {empty_cells} 格")
    seen, dup_rows = set(), 0
    for r in data:
        key = tuple(cell_text(v) for v in r)
        if key in seen:
            dup_rows += 1
        else:
            seen.add(key)
    if dup_rows:
        issues.append(f"完全重复的行 {dup_rows} 行")
    near = sum(c["near"] for c in cols)
    if near:
        issues.append(f"像数字但读不出的 {near} 格")
    bad_dates = sum(c["n"] - c["date_ok"] for c in date_cols)
    if bad_dates:
        issues.append(f"日期认不出 {bad_dates} 行")

    price = None
    qty_col = next((c for c in meas if any(k in c["name"] for k in ("销量", "数量", "件数", "台数"))), None)
    amt_col = next((c for c in meas if any(k in c["name"] for k in ("金额", "销售额", "收入"))), None)
    if qty_col is not None and amt_col is not None and qty_col["i"] != amt_col["i"]:
        amt_i, qty_i = amt_col["i"], qty_col["i"]
        amt_total = gstat(range(len(data)), data, amt_i, "sum")
        qty_total = gstat(range(len(data)), data, qty_i, "sum")
        if amt_total > 0 and qty_total > 0:
            units = []
            for rk, idxs in pv["row_idx"].items():
                aa = gstat(idxs, data, amt_i, "sum")
                qq = gstat(idxs, data, qty_i, "sum")
                if qq > 0 and aa > 0:
                    units.append((aa / qq, rk))
            if len(units) >= 2:
                units.sort()
                lo_u, lo_k = units[0]
                hi_u, hi_k = units[-1]
                price = {"amt": amt_total, "qty": qty_total, "unit": amt_total / qty_total,
                         "amt_name": amt_col["name"], "qty_name": qty_col["name"],
                         "hi": hi_k, "hi_u": hi_u, "lo": lo_k, "lo_u": lo_u,
                         "ratio": hi_u / lo_u if lo_u else 0.0}

    ctx = {
        "file": f.name, "sheet": sheet, "heads": heads, "data": data,
        "dims": dims, "meas": meas, "ids": ids,
        "by": by, "dim1": dc[0]["name"], "dim2": dc[1]["name"] if len(dc) > 1 else None,
        "mname": mc["name"], "agg": a.agg, "n": len(data), "k": len(pv["rows"]),
        "pv": pv, "con": con, "total_sum": total_sum,
        "row_mean": row_mean, "median": median, "vmax": vmax, "vmin": vmin, "max_row": max_row,
        "mom": mom, "mom_bad": mom_bad, "mom_reason": mom_reason, "period": a.period,
        "anom": anom, "z_mean": z_mean, "z_sd": z_sd,
        "issues": issues, "price": price, "cnt_hi": cnt_hi, "cnt_lo": cnt_lo,
        "title": f.stem,
        "by_txt": " × ".join(by),
        "source": f.name,
    }

    ctx["notes"] = [
        f"透视按「{' × '.join(by)}」分组，聚合用 {a.agg}（{AGGS[a.agg]}）；占比一律按全表合计算，分母是总计。",
        "空值：分组里空的记成「（空）」；两维交叉表里没有数据的格子写 0；度量空着的行不进 sum/count/mean。",
        "日期维度在透视里按月合并（--period week 按周），同一个月的多天算一类。",
        "环比只按日期列有值的行算，日期认不出的行跳过；只列有数据的期，上期为 0 时不写百分比。",
        f"异常：Z 分数 =（单行值 − 均值）÷ 标准差（按总体标准差算，分母是行数），"
        f"只找 |Z|≥{Z_LIMIT} 的行，最多列 {MAX_ANOM} 行。",
        "没有算的：同比、毛利、预测、加权；表头里写「万元」不会自动换算，数还是原表里的数。",
    ]
    ctx["findings"] = build_findings(ctx)

    out_x = hk.new_path(Path.cwd() / "透视分析.xlsx")
    out_w = hk.new_path(Path.cwd() / "发现清单.docx")
    write_xlsx(out_x, ctx)
    write_docx(out_w, ctx)

    print(f"读到：{f.name}（表「{sheet}」，{len(data)} 行 × {len(heads)} 列）")
    print(f"认出：维度 {'、'.join(c['name'] for c in dims)}；度量 {'、'.join(c['name'] for c in meas)}"
          + (f"；跳过编号列 {'、'.join(c['name'] for c in ids)}" if ids else ""))
    if mc["pct"]:
        print(f"注意：「{mc['name']}」是百分数列，求和没有意义，建议加 --agg mean。")
    print(f"透视：按 {' × '.join(by)}，度量「{mc['name']}」{AGGS[a.agg]}，{len(pv['rows'])} 类"
          + (f" × {len(pv['cols'])} 列" if ctx["dim2"] else ""))
    if con["keys"] and total_sum:
        top = con["keys"][0]
        print(f"头部：最大是「{top}」，占 {fmt_pct(pv['row_sum'].get(top, 0) / total_sum * 100)}；"
              f"CR3 {fmt_pct(con['cr3'])}，前 20% 类别占 {fmt_pct(con['top20'])}")
    if mom:
        last = mom[-1]
        chg = "—" if last["chg"] is None else f"{last['chg']:+.1f}%"
        print(f"环比：按{PERIODS[a.period]} {len(mom)} 期，最近「{last['label']}」{fmt_num(last['v'])}，环比 {chg}")
    else:
        print(f"环比：跳过（{mom_reason}）")
    print(f"异常：|Z|≥{Z_LIMIT} 共 {len(anom)} 行"
          + (f"，合计 {fmt_num(math.fsum(x['v'] for x in anom))}" if anom else ""))
    print(f"发现：{len(ctx['findings'])} 条")
    print(f"输出：")
    print(f"  {out_x}")
    print(f"  {out_w}")
    return 0


# ---------------------------------------------------------------- doctor / main

def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    try:
        import openpyxl
        print(f"读表组件：openpyxl {openpyxl.__version__}（.xlsx / .xlsm）")
    except ImportError:
        ok = False
        print("读表组件：没装 openpyxl。装一下：pip install -r requirements.txt")
    try:
        import docx
        print(f"写 Word 组件：python-docx {getattr(docx, '__version__', '?')}")
    except ImportError:
        ok = False
        print("写 Word 组件：没装 python-docx。装一下：pip install -r requirements.txt")
    print("CSV：Python 自带，UTF-8、GBK 都能读。")
    print("本技能不联网、不用 Key、不调模型，表不上传。")
    print("结论：可以用。" if ok else "结论：先装依赖再用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="pr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="造一份 100 行示例明细表：日期、地区、品类、渠道、销售员、销量、金额、成本")
    c.add_argument("--out", help="输出文件，默认当前目录的 明细表.xlsx")
    c = s.add_parser("check", help="检查表头和数据：空表、无数字列、维度太多、日期认不出、表头重复、金额写法")
    c.add_argument("file")
    c.add_argument("--sheet")
    c = s.add_parser("analyze", help="做透视、Top/Bottom、环比、集中度、异常，出 透视分析.xlsx 和 发现清单.docx")
    c.add_argument("file")
    c.add_argument("--by", help="按哪一列或两列分组，如 --by 地区 或 --by 地区,品类")
    c.add_argument("--agg", default="sum", help="聚合方式：sum（默认）、count、mean、share")
    c.add_argument("--measure", help="用哪一列做度量，默认挑金额列")
    c.add_argument("--period", default="month", help="环比按月（month，默认）还是按周（week）")
    c.add_argument("--sheet")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "analyze": cmd_analyze}, argv)


if __name__ == "__main__":
    raise SystemExit(main())
