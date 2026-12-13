"""图表报告：读 Excel、CSV 里的表，自动分出维度列（文本/日期）和度量列（数字），按规则挑图型
（折线、柱状、环形、散点、分组柱），手写内联 SVG，出一份完全离线的单文件 HTML 报告（页头、
KPI 卡片、每张图一个区块、可折叠数据表、页脚），同时出 图表数据.xlsx（汇总表、图型清单）；
另查表头重复、数值列存成文本、维度太多、空表这些坑，每条说怎么改。
不联网、不调模型、不上传数据，只读用户指定的那个文件。"""
from __future__ import annotations

import argparse
import csv
import html as _html
import io
import math
import random
import re
import sys
from datetime import date, datetime
from pathlib import Path

import hk_route as hk

PALETTE = ["#3b6fd4", "#0f8b8d", "#d99a1e", "#c0504d", "#6c5ce7", "#4f9a53"]
GREY = "#9aa3ad"       # 「其他」永远用灰色，免得和真分类撞色
INK, MUTED, GRID, AXIS = "#1f2937", "#6b7280", "#e5e7eb", "#9ca3af"
CW, CH = 900, 384
MAX_TABLE = 300

MEASURE_HINT = ("金额", "数量", "销售额", "收入", "费用", "成本", "单价", "价格", "利润", "毛利",
                "总额", "合计", "小计", "总量", "次数", "人数", "金额", "amt", "amount", "qty",
                "sales", "price", "cost", "total", "count", "sum")
DATE_HINT = ("日期", "月份", "年月", "时间", "账期", "期间", "季度", "年度", "year", "month",
             "date", "time", "period")
ID_HINT = ("序号", "编号", "编码", "号码", "单号", "工号", "id", "no", "no.", "code", "序号列")


# ---------------------------------------------------------------- 基础工具

def esc(s) -> str:
    return _html.escape(str(s), quote=True)


def color_of(i: int, name: str = "") -> str:
    return GREY if str(name).startswith("其他") else PALETTE[i % 6]


def disp_w(s: str, fs: float = 12) -> float:
    return sum(fs * (1.0 if ord(ch) > 0x2E80 else 0.55) for ch in s)


def trunc(s, n: int = 10) -> str:
    """按显示宽度截断（中文算 2 格），超了加省略号；完整文字放在 <title> 里。"""
    s = "" if s is None else str(s)
    out, w = "", 0.0
    for ch in s:
        cw = 2 if ord(ch) > 0x2E80 else 1
        if w + cw > n:
            return out + "…"
        out += ch
        w += cw
    return s


def blank(v) -> bool:
    return v is None or (isinstance(v, str) and not v.strip())


def cell_text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return parse_date(v)[1] if parse_date(v) else ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def fmt_num(v) -> str:
    if v is None:
        return "—"
    if not isinstance(v, (int, float)) or not math.isfinite(v):
        return "—"
    a = abs(v)
    if a >= 1000 and abs(v - round(v)) < 1e-6:
        s = f"{v:,.0f}"
    elif a >= 1:
        s = f"{v:,.2f}"
    elif a == 0:
        s = "0"
    else:
        s = f"{v:.4g}"
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return s


def fmt_val(v, pct=False) -> str:
    return fmt_num(v) + ("%" if pct else "")


def fmt_tick(v) -> str:
    a = abs(v)
    if a >= 1e8:
        return f"{v / 1e8:g}亿"
    if a >= 1e4:
        return f"{v / 1e4:g}万"
    return fmt_num(v)


def tick_fmt(ticks):
    """同一根轴上单位统一：都上万就全部写成「万」，别一半 2万 一半 5,000。"""
    mx = max((abs(t) for t in ticks), default=0)
    if mx >= 1e8:
        div, suf = 1e8, "亿"
    elif mx >= 1e4:
        div, suf = 1e4, "万"
    else:
        div, suf = 1.0, ""

    def f(v):
        if abs(v) < 1e-12:
            return "0"
        if div == 1.0:
            return fmt_num(v)
        s = f"{v / div:.2f}".rstrip("0").rstrip(".")
        return (s or "0") + suf
    return f


def nice_ticks(lo, hi, want: int = 5):
    if hi <= lo:
        hi = lo + 1.0
    span = hi - lo
    raw = span / want
    mag = 10 ** math.floor(math.log10(raw)) if raw > 0 else 1
    step = mag
    for m in (1, 2, 2.5, 5, 10):
        if raw <= m * mag + 1e-12:
            step = m * mag
            break
    start = math.floor(lo / step + 1e-9) * step
    end = math.ceil(hi / step - 1e-9) * step
    n = int(round((end - start) / step)) + 1
    while n > 10:
        step *= 2
        start = math.floor(lo / step + 1e-9) * step
        end = math.ceil(hi / step - 1e-9) * step
        n = int(round((end - start) / step)) + 1
    return [round(start + i * step, 10) for i in range(n)]


def value_scale(values, zero: bool = True):
    vs = [v for v in values if isinstance(v, (int, float)) and math.isfinite(v)]
    if not vs:
        return 0.0, 1.0, [0, 1]
    lo, hi = min(vs), max(vs)
    if zero:
        lo = min(lo, 0.0)
        hi = max(hi, 0.0)
    if hi == lo:
        hi = lo + 1.0
    pad = (hi - lo) * 0.08
    lo -= pad if lo < 0 else 0
    hi += pad
    ticks = nice_ticks(lo, hi, 5)
    return ticks[0], ticks[-1], ticks


# ---------------------------------------------------------------- 解析

CUR_RE = re.compile(r"[¥￥$€£]|人民币|RMB|CNY|rmb|cny|元|块钱")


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
    """返回 ((年, 月, 日), 规范标签)；认不出返回 None。"""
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
        wb = load_workbook(f, data_only=True, read_only=True)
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
    """返回 (表头, 数据行, 表头行号从 0 起)。第 1 行是表头，前面有标题行会自动跳过。"""
    rows = [list(r) for r in rows]
    while rows and all(blank(c) for c in rows[-1]):
        rows.pop()
    if not rows:
        return [], [], 0
    width = max(len(r) for r in rows)
    hrow = None
    for i, r in enumerate(rows[:5]):
        ne = [c for c in r if not blank(c)]
        if len(ne) >= 2 and any(isinstance(c, str) for c in ne):
            hrow = i
            break
    if hrow is None:            # 只有一列的表，或者第一行就是表头
        for i, r in enumerate(rows[:5]):
            if any(not blank(c) for c in r):
                hrow = i
                break
    if hrow is None:
        return [], [], 0
    heads = []
    for j in range(width):
        c = rows[hrow][j] if j < len(rows[hrow]) else None
        t = re.sub(r"\s+", " ", str(c)).strip() if not blank(c) else ""
        heads.append(t or f"列{j + 1}")
    data = []
    for r in rows[hrow + 1:]:
        r = list(r) + [None] * (width - len(r))
        if all(blank(c) for c in r[:width]):
            continue
        data.append(r[:width])
    return heads, data, hrow


def dedupe_headers(heads):
    out, seen = [], {}
    for h in heads:
        if h in seen:
            seen[h] += 1
            out.append(f"{h}·{seen[h]}")
        else:
            seen[h] = 1
            out.append(h)
    return out


def profile(heads, data):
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
        if kind == "num" and len(vals) >= 3 and distinct == len(vals) and any(k in low for k in ID_HINT):
            kind = "id"     # 序号、编号这种一行一个的，不拿来画图
        cols.append({
            "i": i, "name": h, "kind": kind, "n": len(vals),
            "num_ok": num_ok, "date_ok": date_ok, "pct_ok": pct_ok, "near": near,
            "distinct": distinct, "empty": len(data) - len(vals),
            "pct": bool(nums) and pct_ok > 0 and pct_ok >= 0.5 * num_ok,
            "rate": kind == "num" and any(k in h for k in ("率", "占比", "比例")),
            "sample": [cell_text(v)[:14] for v in vals[:3]],
        })
    return cols


def col_by_name(cols, name):
    for c in cols:
        if c["name"] == name:
            return c
    raise hk.UserError(f"表里没有「{name}」这一列。现有列：{'、'.join(c['name'] for c in cols)}")


# ---------------------------------------------------------------- 汇总

def _dim_value(col, raw):
    if col["kind"] == "date":
        return parse_date(raw)
    t = cell_text(raw)
    return (t, t) if t else None


def pivot(data, dim, val, group=None, mode="sum", top=None, merge_limit=1.0):
    """按维度聚合。返回 {cats, series, matrix, merged, dropped, n_raw, smerged}。

    top 之后的类别：合计占比不超过 merge_limit 就并成「其他」；超过就干脆不画——
    一个占七成的「其他」柱子会把前几名压成一条线，图上什么也看不出来。
    """
    acc = {}
    for r in data:
        dv = _dim_value(dim, r[dim["i"]] if dim["i"] < len(r) else None)
        if not dv:
            continue
        v = parse_num(r[val["i"]] if val["i"] < len(r) else None)
        if v is None:
            continue
        ser = "数值"
        if group:
            ser = cell_text(r[group["i"]] if group["i"] < len(r) else None) or "（空）"
        rec = acc.setdefault(dv[0], {"label": dv[1], "v": {}})
        s = rec["v"].setdefault(ser, [0.0, 0])
        s[0] += v
        s[1] += 1

    items = list(acc.items())
    if dim["kind"] == "date":
        items.sort(key=lambda kv: kv[0])
    else:
        items.sort(key=lambda kv: (-sum(s[0] for s in kv[1]["v"].values()), kv[1]["label"]))

    merged = dropped = 0
    if top and len(items) > top:
        head, tail = items[:top], items[top:]
        all_sum = sum(sum(s[0] for s in rec["v"].values()) for _, rec in items) or 1.0
        tail_sum = sum(sum(s[0] for s in rec["v"].values()) for _, rec in tail)
        if tail_sum / all_sum <= merge_limit:
            merged = len(tail)
            m = {"label": f"其他（{len(tail)} 类）", "v": {}}
            for _, rec in tail:
                for ser, (s, c) in rec["v"].items():
                    t = m["v"].setdefault(ser, [0.0, 0])
                    t[0] += s
                    t[1] += c
            items = head + [("~other", m)]
        else:
            dropped = len(tail)
            items = head

    series = []
    for _, rec in items:
        for ser in rec["v"]:
            if ser not in series:
                series.append(ser)
    series.sort(key=lambda s: -sum(rec["v"].get(s, [0.0, 0])[0] for _, rec in items))

    smerged = 0                      # 系列多于 6 个就把尾巴并成一条，颜色只有一套 6 色
    if len(series) > 6:
        extra = series[6:]
        smerged = len(extra)
        for _, rec in items:
            agg = rec["v"].setdefault("其他（合并）", [0.0, 0])
            for ser in extra:
                if ser in rec["v"]:
                    s, c = rec["v"].pop(ser)
                    agg[0] += s
                    agg[1] += c
        series = series[:6] + ["其他（合并）"]

    def value(rec, ser):
        s = rec["v"].get(ser)
        if not s:
            return 0.0
        return s[0] if mode == "sum" or not s[1] else s[0] / s[1]

    matrix = {ser: [value(rec, ser) for _, rec in items] for ser in series}
    return {"cats": [rec["label"] for _, rec in items], "series": series,
            "matrix": matrix, "merged": merged, "dropped": dropped,
            "n_raw": len(acc), "smerged": smerged}


# ---------------------------------------------------------------- SVG

def _legend(names, x=76, y=18, maxw=796):
    parts, row, cx = [], 0, x
    for i, nm in enumerate(names):
        label = trunc(nm, 18)
        tw = disp_w(label) + 26
        if cx + tw > x + maxw and cx > x:
            row += 1
            cx = x
        yy = y + row * 18
        parts.append(f'<rect x="{cx:.1f}" y="{yy - 9:.1f}" width="11" height="11" rx="2" '
                     f'fill="{color_of(i, nm)}"/>')
        parts.append(f'<text x="{cx + 17:.1f}" y="{yy:.1f}" font-size="12" fill="#4b5563">'
                     f'{esc(label)}<title>{esc(nm)}</title></text>')
        cx += tw
    return "".join(parts), row + 1


def _yaxis(plot, lo, hi, ticks, fmt=None):
    x0, y0, w, h = plot
    fmt = fmt or tick_fmt(ticks)
    out = []
    for t in ticks:
        y = y0 + h * (hi - t) / (hi - lo)
        stroke = "#cfd4dc" if abs(t) < 1e-12 and lo < 0 else GRID
        out.append(f'<line x1="{x0}" y1="{y:.1f}" x2="{x0 + w}" y2="{y:.1f}" stroke="{stroke}" '
                   f'stroke-width="1"/>')
        out.append(f'<text x="{x0 - 8}" y="{y + 4:.1f}" text-anchor="end" font-size="12" '
                   f'fill="{MUTED}">{esc(fmt(t))}</text>')
    out.append(f'<line x1="{x0}" y1="{y0}" x2="{x0}" y2="{y0 + h}" stroke="{AXIS}" stroke-width="1"/>')
    return "".join(out)


def _xlabels(plot, cats, step=1, fs=12):
    x0, y0, w, h = plot
    n = max(len(cats), 1)
    labels = [trunc(c, 12) for c in cats]
    widest = max((disp_w(l, fs) for l in labels), default=0) + 14
    fit = max(1, int(w // max(widest, 1)))      # 横轴放得下几个标签，超了就隔几个标一个
    if n > fit:
        step = max(step, math.ceil((n - 1) / max(fit - 1, 1)))
    placed = []                                     # [(左边, 右边, svg)]
    for i, c in enumerate(cats):
        if i % step and i != n - 1:
            continue
        cx = x0 + w * (i + 0.5) / n
        lw = disp_w(labels[i], fs)
        if i == n - 1 and cx + lw / 2 > x0 + w:     # 最后一个贴着右边，改成右对齐
            anchor, tx, left = "end", x0 + w, x0 + w - lw
        else:
            anchor, tx, left = "middle", cx, cx - lw / 2
        if placed and left < placed[-1][1] + 6:     # 和前一个挨太近，不留半截字
            if i == n - 1:                          # 最后那个是收尾日期，挤掉前一个也要标
                while placed and left < placed[-1][1] + 6:
                    placed.pop()
            else:
                continue
        placed.append((left, left + lw,
                       f'<text x="{tx:.1f}" y="{y0 + h + 19:.1f}" text-anchor="{anchor}" '
                       f'font-size="{fs}" fill="#374151">{esc(labels[i])}<title>{esc(c)}</title></text>'))
    return "".join(p[2] for p in placed)


def svg_bars(cats, series, matrix, mode, val_name, pct=False):
    legend_svg, lrows = (_legend(series) if len(series) > 1 else ("", 0))
    top = 22 + 18 * lrows
    plot = (76, top, CW - 76 - 28, CH - top - 64)
    x0, y0, w, h = plot
    if mode == "stacked":
        vals = [sum(matrix[s][i] for s in series) for i in range(len(cats))]
        vals += [0.0]
    else:
        vals = [v for s in series for v in matrix[s]] + [0.0]
    lo, hi, ticks = value_scale(vals)
    n = max(len(cats), 1)
    slot = w / n
    out = [f'<svg class="chart" viewBox="0 0 {CW} {CH}" role="img">']
    out.append(legend_svg)
    out.append(f'<text x="{x0}" y="{top - 8}" font-size="12" fill="{MUTED}">{esc(val_name)}'
               f'{"（%）" if pct else ""}</text>')
    out.append(_yaxis(plot, lo, hi, ticks))
    ymap = lambda v: y0 + h * (hi - v) / (hi - lo)  # noqa: E731
    base = ymap(0)

    if mode == "single":
        bw = min(slot * 0.62, 78)
        for i, c in enumerate(cats):
            v = matrix[series[0]][i]
            cx = x0 + slot * (i + 0.5)
            yt = ymap(v)
            ytop, bh = min(yt, base), abs(base - yt)
            out.append(f'<rect x="{cx - bw / 2:.1f}" y="{ytop:.1f}" width="{bw:.1f}" '
                       f'height="{max(bh, 0.6):.1f}" rx="3" fill="{PALETTE[0]}"/>')
            lab = fmt_val(v, pct)
            if disp_w(lab, 12) <= bw - 4:
                ly = yt - 7 if v >= 0 else yt + 15
                out.append(f'<text x="{cx:.1f}" y="{ly:.1f}" text-anchor="middle" font-size="12" '
                           f'fill="#374151" stroke="#ffffff" stroke-width="3" paint-order="stroke">'
                           f'{esc(lab)}</text>')
    elif mode == "grouped":
        k = max(len(series), 1)
        inner = slot * 0.78
        bw = inner / k
        for i, c in enumerate(cats):
            left = x0 + slot * i + (slot - inner) / 2
            for j, ser in enumerate(series):
                v = matrix[ser][i]
                yt = ymap(v)
                ytop, bh = min(yt, base), abs(base - yt)
                bx = left + bw * j + min(bw * 0.08, 1.5)
                out.append(f'<rect x="{bx:.1f}" y="{ytop:.1f}" width="{max(bw - min(bw * 0.16, 3), 1):.1f}" '
                           f'height="{max(bh, 0.6):.1f}" rx="2" fill="{color_of(j, ser)}"/>')
                lab = fmt_val(v, pct)
                if abs(v) > 1e-12 and disp_w(lab, 11) <= bw - 3:   # 柱太窄或数值为 0 就不标
                    ly = yt - 6 if v >= 0 else yt + 14
                    out.append(f'<text x="{bx + bw / 2:.1f}" y="{ly:.1f}" text-anchor="middle" '
                               f'font-size="11" fill="#4b5563" stroke="#ffffff" stroke-width="3" '
                               f'paint-order="stroke">{esc(lab)}</text>')
    else:  # stacked
        for i, c in enumerate(cats):
            cx = x0 + slot * (i + 0.5)
            bw = min(slot * 0.62, 78)
            up = down = 0.0
            for j, ser in enumerate(series):
                v = matrix[ser][i]
                if abs(v) < 1e-12:
                    continue
                y_a = ymap(up if v >= 0 else down)
                if v >= 0:
                    up += v
                else:
                    down += v
                y_b = ymap(up if v >= 0 else down)
                ytop, bh = min(y_a, y_b), abs(y_a - y_b)
                out.append(f'<rect x="{cx - bw / 2:.1f}" y="{ytop:.1f}" width="{bw:.1f}" '
                           f'height="{max(bh, 0.6):.1f}" fill="{color_of(j, ser)}"/>')
                if bh >= 18 and bw >= 34:
                    out.append(f'<text x="{cx:.1f}" y="{ytop + bh / 2 + 4:.1f}" text-anchor="middle" '
                               f'font-size="11" fill="#ffffff">{esc(fmt_val(v, pct))}</text>')
            total = sum(matrix[s][i] for s in series)
            out.append(f'<text x="{cx:.1f}" y="{ymap(max(up, 0)) - 7:.1f}" text-anchor="middle" '
                       f'font-size="12" font-weight="600" fill="#374151">{esc(fmt_val(total, pct))}</text>')

    out.append(_xlabels(plot, cats))
    out.append("</svg>")
    return "".join(out)


def svg_line(cats, series, matrix, val_name, pct=False):
    legend_svg, lrows = (_legend(series) if len(series) > 1 else ("", 0))
    top = 22 + 18 * lrows
    plot = (76, top, CW - 76 - 28, CH - top - 64)
    x0, y0, w, h = plot
    vals = [v for s in series for v in matrix[s]] + [0.0]
    lo, hi, ticks = value_scale(vals)
    n = max(len(cats), 1)
    out = [f'<svg class="chart" viewBox="0 0 {CW} {CH}" role="img">']
    out.append(legend_svg)
    out.append(f'<text x="{x0}" y="{top - 8}" font-size="12" fill="{MUTED}">{esc(val_name)}'
               f'{"（%）" if pct else ""}</text>')
    out.append(_yaxis(plot, lo, hi, ticks))
    ymap = lambda v: y0 + h * (hi - v) / (hi - lo)  # noqa: E731
    for j, ser in enumerate(series):
        col = color_of(j, ser)
        pts = [((x0 + w * (i + 0.5) / n), ymap(v)) for i, v in enumerate(matrix[ser])]
        if len(pts) > 1:
            d = " ".join(f"{px:.1f},{py:.1f}" for px, py in pts)
            out.append(f'<polyline points="{d}" fill="none" stroke="{col}" stroke-width="2.4" '
                       f'stroke-linejoin="round" stroke-linecap="round"/>')
        show_dots = len(pts) <= 36
        for i, (px, py) in enumerate(pts):
            if show_dots or i in (0, len(pts) - 1):
                out.append(f'<circle cx="{px:.1f}" cy="{py:.1f}" r="3.6" fill="#ffffff" '
                           f'stroke="{col}" stroke-width="2"/>')
        if pts and len(series) <= 2:
            px, py = pts[-1]
            v = matrix[ser][-1]
            out.append(f'<text x="{px - 6:.1f}" y="{py - 11:.1f}" text-anchor="end" font-size="12" '
                       f'font-weight="600" fill="{col}" stroke="#ffffff" stroke-width="3" '
                       f'paint-order="stroke">{esc(fmt_val(v, pct))}</text>')
    step = max(1, math.ceil(n / 12))
    out.append(_xlabels(plot, cats, step=step))
    out.append("</svg>")
    return "".join(out)


def svg_donut(items, val_name, pct=False):
    total = sum(v for _, v in items) or 1.0
    cx, cy, ro, ri = 268, 200, 118, 74
    out = [f'<svg class="chart" viewBox="0 0 {CW} {CH}" role="img">']
    if len(items) == 1:
        out.append(f'<circle cx="{cx}" cy="{cy}" r="{(ro + ri) / 2}" fill="none" '
                   f'stroke="{PALETTE[0]}" stroke-width="{ro - ri}"/>')
    else:
        a = -math.pi / 2
        for j, (label, v) in enumerate(items):
            share = v / total
            a1 = a + share * 2 * math.pi
            if share > 0:
                large = 1 if (a1 - a) > math.pi else 0
                x0, y0 = cx + ro * math.cos(a), cy + ro * math.sin(a)
                x1, y1 = cx + ro * math.cos(a1), cy + ro * math.sin(a1)
                x2, y2 = cx + ri * math.cos(a1), cy + ri * math.sin(a1)
                x3, y3 = cx + ri * math.cos(a), cy + ri * math.sin(a)
                out.append(f'<path d="M{x0:.2f},{y0:.2f} A{ro},{ro} 0 {large} 1 {x1:.2f},{y1:.2f} '
                           f'L{x2:.2f},{y2:.2f} A{ri},{ri} 0 {large} 0 {x3:.2f},{y3:.2f} Z" '
                           f'fill="{color_of(j, label)}"><title>{esc(label)}：{esc(fmt_val(v, pct))}'
                           f'（{share * 100:.1f}%）</title></path>')
            if share > 0.06:
                am = (a + a1) / 2
                lx, ly = cx + (ro + ri) / 2 * math.cos(am), cy + (ro + ri) / 2 * math.sin(am)
                out.append(f'<text x="{lx:.1f}" y="{ly + 4:.1f}" text-anchor="middle" font-size="12" '
                           f'font-weight="600" fill="#ffffff">{share * 100:.0f}%</text>')
            a = a1
    out.append(f'<text x="{cx}" y="{cy - 4}" text-anchor="middle" font-size="12" fill="{MUTED}">合计</text>')
    out.append(f'<text x="{cx}" y="{cy + 20}" text-anchor="middle" font-size="19" font-weight="600" '
               f'fill="{INK}">{esc(fmt_val(total if not pct else total, pct))}</text>')
    ly = cy - 18 * (len(items) - 1) / 2 - 4
    for j, (label, v) in enumerate(items):
        y = ly + j * 26
        out.append(f'<rect x="470" y="{y - 10:.1f}" width="12" height="12" rx="2" fill="{color_of(j, label)}"/>')
        out.append(f'<text x="490" y="{y:.1f}" font-size="13" fill="#374151">{esc(trunc(label, 16))}'
                   f'<title>{esc(label)}</title></text>')
        out.append(f'<text x="{CW - 28}" y="{y:.1f}" text-anchor="end" font-size="12" fill="{MUTED}">'
                   f'{esc(fmt_val(v, pct))} · {v / total * 100:.1f}%</text>')
    out.append("</svg>")
    return "".join(out)


def svg_scatter(points, x_name, y_name, labels=None, pct_x=False, pct_y=False):
    plot = (80, 34, CW - 80 - 30, CH - 34 - 68)
    x0, y0, w, h = plot
    xs = [p[0] for p in points]
    ys = [p[1] for p in points]
    xlo, xhi, xt = value_scale(xs, zero=False)
    ylo, yhi, yt = value_scale(ys, zero=False)
    tf, tfx = tick_fmt(yt), tick_fmt(xt)
    out = [f'<svg class="chart" viewBox="0 0 {CW} {CH}" role="img">']
    for t in yt:
        y = y0 + h * (yhi - t) / (yhi - ylo)
        out.append(f'<line x1="{x0}" y1="{y:.1f}" x2="{x0 + w}" y2="{y:.1f}" stroke="{GRID}"/>')
        out.append(f'<text x="{x0 - 8}" y="{y + 4:.1f}" text-anchor="end" font-size="12" '
                   f'fill="{MUTED}">{esc(tf(t))}</text>')
    for t in xt:
        x = x0 + w * (t - xlo) / (xhi - xlo)
        out.append(f'<line x1="{x:.1f}" y1="{y0}" x2="{x:.1f}" y2="{y0 + h}" stroke="{GRID}"/>')
        out.append(f'<text x="{x:.1f}" y="{y0 + h + 19:.1f}" text-anchor="middle" font-size="12" '
                   f'fill="{MUTED}">{esc(tfx(t))}</text>')
    out.append(f'<line x1="{x0}" y1="{y0}" x2="{x0}" y2="{y0 + h}" stroke="{AXIS}"/>')
    out.append(f'<line x1="{x0}" y1="{y0 + h}" x2="{x0 + w}" y2="{y0 + h}" stroke="{AXIS}"/>')
    px = lambda v: x0 + w * (v - xlo) / (xhi - xlo)  # noqa: E731
    py = lambda v: y0 + h * (yhi - v) / (yhi - ylo)  # noqa: E731
    placed = []
    for i, (xv, yv) in enumerate(points):
        pxx, pyy = px(xv), py(yv)
        s = f'<circle cx="{pxx:.1f}" cy="{pyy:.1f}" r="5" fill="{PALETTE[0]}" fill-opacity="0.55" ' \
            f'stroke="#ffffff" stroke-width="1"/>'
        if labels and i < len(labels) and len(points) <= 14 and \
                all(abs(pxx - a) > 24 or abs(pyy - b) > 18 for a, b in placed):
            placed.append((pxx, pyy))
            s += (f'<text x="{pxx + 8:.1f}" y="{pyy - 7:.1f}" font-size="11" fill="{MUTED}">'
                  f'{esc(trunc(labels[i], 10))}</text>')
        out.append(f'<g><title>{esc(labels[i] if labels and i < len(labels) else "")}'
                   f'  X {esc(fmt_val(xv, pct_x))}  Y {esc(fmt_val(yv, pct_y))}</title>{s}</g>')
    out.append(f'<text transform="translate(20,{y0 + h / 2:.1f}) rotate(-90)" text-anchor="middle" '
               f'font-size="12" fill="{MUTED}">{esc(y_name)}</text>')
    out.append(f'<text x="{x0 + w / 2:.1f}" y="{y0 + h + 42:.1f}" text-anchor="middle" font-size="12" '
               f'fill="{MUTED}">{esc(x_name)}</text>')
    out.append("</svg>")
    return "".join(out)


# ---------------------------------------------------------------- 组图

def pick_dim(texts, exclude=None, limit=None):
    cand = [c for c in texts if c is not exclude and c["distinct"] >= 2]
    if not cand:
        return None

    def score(c):
        d = c["distinct"]
        if limit and d > limit:
            return (3, d)
        if 2 <= d <= 8:
            return (0, abs(d - 5))
        if d <= 50:
            return (1, d)
        return (2, d)

    return sorted(cand, key=score)[0]


def chart_plan(data, cols, top, group_name=None):
    nums = [c for c in cols if c["kind"] == "num"]
    plain = [c for c in nums if not c["pct"]]
    main = plain[0] if plain else (nums[0] if nums else None)
    second = next((c for c in nums if c is not main and not c["pct"]), None) or \
        next((c for c in nums if c is not main), None)
    dates = [c for c in cols if c["kind"] == "date"]
    texts = [c for c in cols if c["kind"] == "text"]
    charts = []
    if not data or main is None:
        return charts, main, None, None, []

    rate = main["pct"] or main.get("rate")     # 比率、百分数只能取均值，加起来没意义
    mode = "mean" if rate else "sum"
    group = None
    if group_name:
        group = col_by_name(cols, group_name)
        if group["kind"] == "num":
            raise hk.UserError(f"「{group_name}」是数字列，分不了组；--group 后面写文本列"
                               f"（品类、渠道、城市）或日期列")
    bar_dim = pick_dim(texts)
    date_dim = dates[0] if dates else None

    # 1. 折线：有时间列
    if date_dim:
        p = pivot(data, date_dim, main, group=group if group is not date_dim else None,
                  mode=mode, top=None)   # 时间轴不合并，--top 只管分类轴
        if p["cats"]:
            charts.append({
                "kind": "line", "dim": date_dim["name"], "val": main["name"], "pct": main["pct"],
                "title": f"{main['name']}按{date_dim['name']}的变化",
                "note": f"按「{date_dim['name']}」{ '取均值' if mode == 'mean' else '求和'}，共 "
                        f"{len(p['cats'])} 个点" + (f"；{len(p['series'])} 条线" if len(p['series']) > 1 else ""),
                "svg": svg_line(p["cats"], p["series"], p["matrix"], main["name"],
                                pct=main["pct"]),
                "cats": p["cats"], "series": p["series"], "matrix": p["matrix"],
                "merged": p["merged"], "mode": "line",
            })

    # 2. 分组柱（给了 --group，或自动找一列 2–4 类的）
    g = group
    if g is None and bar_dim is not None:
        auto = pick_dim([c for c in texts if c is not bar_dim], exclude=bar_dim)
        if auto is not None and 2 <= auto["distinct"] <= 4:
            g = auto
    if g is not None:
        cands = [c for c in (bar_dim, date_dim) if c is not None and c is not g]
        dcol = cands[0] if cands else None
        if dcol is not None and dcol is not g:
            p = pivot(data, dcol, main, group=g, mode=mode,
                      top=None if dcol["kind"] == "date" else top, merge_limit=0.45)
            if p["cats"] and len(p["series"]) > 1:
                mode_s = "grouped" if len(p["cats"]) * len(p["series"]) <= 24 else "stacked"
                charts.append({
                    "kind": mode_s, "dim": dcol["name"], "val": main["name"], "pct": main["pct"],
                    "title": f"{main['name']}：{dcol['name']} × {g['name']}",
                    "note": ("分组柱状：每组一根柱，比同一类别里哪一组的数更大"
                             if mode_s == "grouped" else "堆叠柱状：一根柱看总量，颜色看构成"),
                    "svg": svg_bars(p["cats"], p["series"], p["matrix"], mode_s, main["name"],
                                    pct=main["pct"]),
                    "cats": p["cats"], "series": p["series"], "matrix": p["matrix"],
                    "merged": p["merged"], "dropped": p["dropped"], "mode": mode_s,
                })

    # 3. 柱状：分类 ≤8（多了就取前 top，其余合并）
    if bar_dim is not None:
        p = pivot(data, bar_dim, main, mode=mode, top=top or 8, merge_limit=0.45)
        if p["cats"]:
            note = f"按「{bar_dim['name']}」{'取均值' if mode == 'mean' else '求和'}，"
            note += f"共 {p['n_raw']} 类"
            if p["merged"]:
                note += f"，其余 {p['merged']} 类合并成「其他」"
            elif p["dropped"]:
                note += f"，图上只画前 {len(p['cats'])} 类，另外 {p['dropped']} 类合计占到四成以上，画进来会把前几名压没，所以没画"

            charts.append({
                "kind": "bar", "dim": bar_dim["name"], "val": main["name"], "pct": main["pct"],
                "title": f"{main['name']}按{bar_dim['name']}排名",
                "note": note,
                "svg": svg_bars(p["cats"], p["series"], p["matrix"], "single", main["name"],
                                pct=main["pct"]),
                "cats": p["cats"], "series": p["series"], "matrix": p["matrix"],
                "merged": p["merged"], "dropped": p["dropped"], "mode": "bar",
            })
    elif date_dim is None and main is not None:
        # 什么维度都没有：按行号画
        vals = [parse_num(r[main["i"]]) for r in data[:60]]
        pairs = [(f"第{i + 1}行", v) for i, v in enumerate(vals) if v is not None]
        if pairs:
            cats = [a for a, _ in pairs]
            matrix = {"数值": [b for _, b in pairs]}
            charts.append({
                "kind": "bar", "dim": "行号", "val": main["name"], "pct": main["pct"],
                "title": f"每行的{main['name']}",
                "note": "表里没有可当维度的文本或日期列，只能按行号画",
                "svg": svg_bars(cats, ["数值"], matrix, "single", main["name"], pct=main["pct"]),
                "cats": cats, "series": ["数值"], "matrix": matrix, "mode": "bar",
            })

    # 4. 环形：分类 ≤6 且占比有意义
    if not rate:
        donut_dim = pick_dim([c for c in texts if c is not bar_dim], limit=6)
        if donut_dim is None or donut_dim["distinct"] > 6:
            donut_dim = bar_dim
        if donut_dim is not None and 2 <= donut_dim["distinct"] <= 6:
            p = pivot(data, donut_dim, main, mode="sum", top=None)
            vals = p["matrix"].get(p["series"][0], []) if p["series"] else []
            if vals and all(v >= 0 for v in vals) and sum(vals) > 0 and len([v for v in vals if v > 0]) >= 2:
                mx = max(vals) / sum(vals)
                if mx <= 0.9:
                    items = list(zip(p["cats"], vals))
                    charts.append({
                        "kind": "donut", "dim": donut_dim["name"], "val": main["name"],
                        "pct": False,
                        "title": f"{main['name']}的{donut_dim['name']}构成",
                        "note": f"占比 = 各类{donut_dim['name']}的{main['name']} ÷ 合计；最大一类占 "
                                f"{mx * 100:.0f}%，看结构用它，看绝对量看上面的柱状图",
                        "svg": svg_donut(items, main["name"]),
                        "cats": [a for a, _ in items], "series": ["占比"],
                        "matrix": {"占比": vals}, "mode": "donut",
                    })

    # 5. 散点：两列数字
    if second is not None:
        pts, labels = [], []
        lab_col = texts[0] if texts else None
        for r in data:
            xv = parse_num(r[second["i"]] if second["i"] < len(r) else None)
            yv = parse_num(r[main["i"]] if main["i"] < len(r) else None)
            if xv is None or yv is None:
                continue
            pts.append((xv, yv))
            labels.append(cell_text(r[lab_col["i"]]) if lab_col and lab_col["i"] < len(r) else "")
        if len(pts) >= 5:
            n_all = len(pts)
            if n_all > 600:                       # 点太多就均匀抽，不然文件大、也糊成一片
                step = math.ceil(n_all / 600)
                pts, labels = pts[::step], labels[::step]
            note = f"{len(pts)} 个点，每点一行；点越靠右上，两个数都越大"
            if len(pts) < n_all:
                note = f"共 {n_all} 个点，图上均匀抽了 {len(pts)} 个（点太多会糊）；越靠右上两个数都越大"
            charts.append({
                "kind": "scatter", "dim": f"{second['name']}×{main['name']}",
                "val": main["name"], "pct": main["pct"],
                "title": f"{main['name']}与{second['name']}的关系",
                "note": note,
                "svg": svg_scatter(pts, second["name"], main["name"], labels,
                                   pct_x=second["pct"], pct_y=main["pct"]),
                "cats": [f"第{i + 1}点" for i in range(len(pts))], "series": ["散点"],
                "matrix": {"散点": [y for _, y in pts]}, "mode": "scatter",
                "points": pts, "labels": labels, "x_name": second["name"],
            })
    return charts[:5], main, bar_dim, date_dim, texts


# ---------------------------------------------------------------- HTML

CSS = """
:root{--ink:#1f2937;--muted:#6b7280;--line:#e5e7eb;--accent:#3b6fd4;--soft:#f8fafc}
*{box-sizing:border-box}
html{-webkit-text-size-adjust:100%}
body{margin:0;padding:34px 26px 56px;background:#fff;color:var(--ink);font-size:15px;line-height:1.65;
font-family:-apple-system,BlinkMacSystemFont,"PingFang SC","Hiragino Sans GB","Microsoft YaHei","Source Han Sans SC",sans-serif}
.wrap{max-width:1000px;margin:0 auto}
h1{font-size:26px;line-height:1.3;margin:0 0 8px;letter-spacing:-.01em}
.sub{color:var(--muted);font-size:13px;margin:0 0 26px}
.kpis{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:14px;margin:0 0 32px}
.kpi{border:1px solid var(--line);border-radius:10px;padding:14px 16px;background:var(--soft)}
.kpi .lab{font-size:12px;color:var(--muted);margin-bottom:6px}
.kpi .val{font-size:22px;font-weight:600;letter-spacing:-.02em;font-variant-numeric:tabular-nums;word-break:break-all}
.kpi .sub2{font-size:12px;color:#9ca3af;margin-top:4px}
.block{margin:0 0 36px}
.block h2{font-size:17px;margin:0 0 4px;display:flex;gap:9px;align-items:baseline}
.block h2 .no{color:#b6bcc6;font-size:13px;font-weight:500;font-variant-numeric:tabular-nums}
.note{color:var(--muted);font-size:13px;margin:0 0 10px}
svg.chart{width:100%;height:auto;display:block;border:1px solid var(--line);border-radius:10px;background:#fff;padding:6px}
details{border:1px solid var(--line);border-radius:10px;padding:10px 14px;background:#fff}
summary{cursor:pointer;font-size:14px;color:#374151;outline:none}
table{border-collapse:collapse;width:100%;font-size:13px;margin-top:12px}
th,td{border-bottom:1px solid #f0f1f3;padding:6px 9px;text-align:left;white-space:nowrap}
th{background:#f9fafb;font-weight:600;position:sticky;top:0}
td.num{text-align:right;font-variant-numeric:tabular-nums}
.scroll{overflow-x:auto;max-height:520px;overflow-y:auto}
footer{margin-top:44px;padding-top:14px;border-top:1px solid var(--line);color:#9ca3af;font-size:12px}
footer p{margin:4px 0}
@media (max-width:760px){.kpis{grid-template-columns:repeat(2,minmax(0,1fr))}body{padding:22px 16px 40px}}
@media print{
  @page{size:A4;margin:12mm}
  body{padding:0;font-size:11pt;line-height:1.5;max-width:none}
  .wrap{max-width:none}
  .kpis{break-inside:avoid;page-break-inside:avoid;grid-template-columns:repeat(4,1fr)}
  .block{break-inside:avoid;page-break-inside:avoid;margin-bottom:16px}
  svg.chart{border:none;padding:0}
  .kpi{background:#fff}
  footer{margin-top:18px}
  .screen-only{display:none}
}
"""


def build_html(*, title, source, meta, kpis, charts, heads, data, notes, pct_cols):
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    parts = [
        "<!DOCTYPE html>",
        '<html lang="zh-CN">',
        "<head>",
        '<meta charset="utf-8">',
        '<meta name="viewport" content="width=device-width, initial-scale=1">',
        f"<title>{esc(title)}</title>",
        f"<style>{CSS}</style>",
        "</head>",
        '<body><div class="wrap">',
        f'<h1>{esc(title)}</h1>',
        f'<p class="sub">来源：{esc(source)}　｜　{esc(meta)}　｜　生成于 {now}</p>',
        '<section class="kpis">',
    ]
    for k in kpis:
        parts.append(f'<div class="kpi"><div class="lab">{esc(k["label"])}</div>'
                     f'<div class="val">{esc(k["value"])}</div>'
                     f'<div class="sub2">{esc(k.get("sub", ""))}</div></div>')
    parts.append("</section>")

    for i, ch in enumerate(charts, 1):
        parts.append(f'<section class="block"><h2><span class="no">{i:02d}</span>{esc(ch["title"])}</h2>')
        parts.append(f'<p class="note">{esc(ch["note"])}</p>')
        parts.append(ch["svg"])
        parts.append("</section>")

    parts.append('<section class="block"><h2><span class="no">表</span>数据表</h2>')
    parts.append(f'<p class="note">原表的 {len(data)} 行 × {len(heads)} 列'
                 + (f"，只显示前 {MAX_TABLE} 行" if len(data) > MAX_TABLE else "") + "。</p>")
    parts.append(f'<details><summary>展开 / 收起：{len(data)} 行 × {len(heads)} 列</summary><div class="scroll"><table>')
    parts.append("<thead><tr>" + "".join(f"<th>{esc(h)}</th>" for h in heads) + "</tr></thead><tbody>")
    for r in data[:MAX_TABLE]:
        tds = []
        for j, v in enumerate(r):
            txt = cell_text(v)
            num = parse_num(v)
            if heads[j] in pct_cols and num is not None:
                tds.append(f'<td class="num">{esc(fmt_num(num))}%</td>')
            elif num is not None:
                tds.append(f'<td class="num">{esc(fmt_num(num))}</td>')
            else:
                tds.append(f"<td>{esc(txt)}</td>")
        parts.append("<tr>" + "".join(tds) + "</tr>")
    parts.append("</tbody></table></div></details></section>")

    if notes:
        parts.append('<section class="block"><h2><span class="no">注</span>看数之前</h2><ul>')
        for n in notes:
            parts.append(f"<li>{n}</li>")
        parts.append("</ul></section>")

    parts.append('<footer><p>本报告由本机生成：数据没有上传、没有联网、没有调用模型。图表是手写的内联 SVG，断网也能看。</p>'
                 '<p>数字只按原表算，没有补数；打印按 A4 排版，表格默认折叠，需要一起打印就点开。</p></footer>')
    parts.append("</div></body></html>")
    return "\n".join(parts)


# ---------------------------------------------------------------- xlsx

def write_xlsx(path: Path, charts, heads, data):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "汇总表"
    fill = PatternFill("solid", fgColor="EAF0FB")
    bold = Font(bold=True)

    def style(sheet, ncol, widths):
        for j in range(1, ncol + 1):
            c = sheet.cell(row=1, column=j)
            c.font = bold
            c.fill = fill
            c.alignment = Alignment(vertical="center")
        sheet.freeze_panes = "A2"
        for j, w in enumerate(widths, 1):
            sheet.column_dimensions[get_column_letter(j)].width = w

    ws.append(["图", "图型", "维度", "系列", "类别", "数值", "备注"])
    for i, ch in enumerate(charts, 1):
        if ch["mode"] == "scatter":
            for (x, y), lab in zip(ch["points"], ch["labels"]):
                ws.append([i, "散点", ch["dim"], "—", lab or "—", y, f"{ch['x_name']}={fmt_num(x)}"])
            continue
        for ser in ch["series"]:
            for cat, v in zip(ch["cats"], ch["matrix"][ser]):
                ws.append([i, KIND_NAME[ch["kind"]], ch["dim"], ser, cat,
                           round(v, 6) if isinstance(v, float) else v, ""])
    style(ws, 7, [6, 10, 16, 16, 22, 14, 18])
    for row in ws.iter_rows(min_row=2, min_col=6, max_col=6):
        for c in row:
            c.number_format = "#,##0.##"

    ws2 = wb.create_sheet("图型清单")
    ws2.append(["序号", "图型", "标题", "说明", "维度", "度量", "类别数", "数据点数"])
    for i, ch in enumerate(charts, 1):
        pts = len(ch["points"]) if ch["mode"] == "scatter" else \
            len(ch["cats"]) * max(len(ch["series"]), 1)
        ws2.append([i, KIND_NAME[ch["kind"]], ch["title"], ch["note"], ch["dim"], ch["val"],
                    len(ch["cats"]), pts])
    style(ws2, 8, [6, 10, 34, 56, 16, 12, 8, 10])

    ws3 = wb.create_sheet("原表")
    ws3.append(heads)
    for r in data[:5000]:
        ws3.append([parse_num(v) if parse_num(v) is not None else cell_text(v) for v in r])
    style(ws3, len(heads), [max(10, min(28, len(str(h)) * 2 + 4)) for h in heads])

    wb.save(path)


KIND_NAME = {"line": "折线", "bar": "柱状", "grouped": "分组柱状", "stacked": "堆叠柱状",
             "donut": "环形", "scatter": "散点"}


# ---------------------------------------------------------------- 命令：sample

MONTHS = [f"2025-{m:02d}" for m in range(1, 13)]
REGIONS = ["华东", "华南", "华北", "西南", "华中"]
CATS = ["手机", "笔记本", "配件", "家电"]
BASE = {"手机": 22.0, "笔记本": 16.0, "配件": 4.0, "家电": 11.0}   # 万元基准
SEASON = [0.82, 0.78, 0.95, 0.92, 1.0, 1.05, 0.98, 1.02, 1.1, 1.12, 1.45, 1.3]
REGION_K = {"华东": 1.35, "华南": 1.15, "华北": 1.0, "西南": 0.82, "华中": 0.9}


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "销售数据.xlsx")
    rng = random.Random(20251204)
    rows = []
    for i, m in enumerate(MONTHS):
        # 每个月 2 行，前 6 个月各多一行，共 30 行
        n = 3 if i < 6 else 2
        picked = rng.sample([(r, c) for r in REGIONS for c in CATS], n)
        picked.sort(key=lambda rc: REGIONS.index(rc[0]))
        for reg, cat in picked:
            base = BASE[cat] * REGION_K[reg] * SEASON[i]
            amount = round(base * rng.uniform(0.85, 1.15), 1)      # 万元
            qty = max(3, int(amount * 10000 / rng.uniform(1800, 4200)))
            rows.append([m, reg, cat, round(amount * 10000, 0), qty])

    wb = Workbook()
    ws = wb.active
    ws.title = "销售数据"
    heads = ["月份", "地区", "品类", "金额（元）", "数量"]
    ws.append(heads)
    for r in rows:
        ws.append(r)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="EAF0FB")
        c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([10, 10, 10, 16, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for row in ws.iter_rows(min_row=2, min_col=4, max_col=4):
        for c in row:
            c.number_format = "#,##0"
    ws.freeze_panes = "A2"
    wb.save(out)
    print(f"已生成示例表：{out}")
    print(f"  {len(rows)} 行 × {len(heads)} 列：月份（2025-01 至 2025-12）、地区（{len(REGIONS)} 个）、"
          f"品类（{len(CATS)} 个）、金额、数量。")
    print(f"  接着跑：report {out.name} --title \"月度销售报告\"")
    return 0


# ---------------------------------------------------------------- 命令：check

def cmd_check(a):
    f = hk.need_file(a.file)
    if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；.xls、.et 先用 Excel 另存为 .xlsx")
    raw, sheet = load_table(f, a.sheet)
    heads, data, hrow = split_table(raw)
    if not heads:
        raise hk.UserError("没找到表头：第 1 行写列名，至少两列，比如 月份、地区、品类、金额、数量")
    cols = profile(heads, data)
    dup = {h for h in heads if heads.count(h) > 1}

    where = f"表「{sheet}」" if sheet != f.name else ""
    print(f"检查：{f.name}（{where}表头第 {hrow + 1} 行，数据 {len(data)} 行 × {len(heads)} 列）")
    if hrow > 0:
        print(f"· 表头在第 {hrow + 1} 行，前面 {hrow} 行当作标题跳过了。")
    kind_cn = {"date": "日期", "num": "数字", "text": "文本", "id": "编号"}
    print("列一览：" + "　".join(
        f"{c['name']}（{kind_cn[c['kind']]} {c['distinct']} 类{'，百分数' if c['pct'] else ''}）"
        for c in cols))
    d_dims = [c for c in cols if c["kind"] == "date"]
    t_dims = [c for c in cols if c["kind"] == "text"]
    nums = [c for c in cols if c["kind"] == "num"]
    if nums:
        print(f"认出的度量：{'、'.join(c['name'] for c in nums)}；维度："
              + ("、".join(c["name"] for c in d_dims + t_dims) or "一个都没有"))
    print()

    issues = []
    if not data:
        issues.append(("✘", "只有表头，没有数据行",
                       "第 2 行往下填数据；一行一条记录（如一行一个「月份 × 地区 × 品类」）。"))
    if len(heads) < 2:
        issues.append(("✘", "只有一列",
                       "至少要一个维度列（文本或日期）和一个度量列（数字），否则画不出图。"))
    if dup:
        issues.append(("✘", f"表头重复：{'、'.join(sorted(dup))}",
                       "两列同名，程序分不清用哪列。给它们起不同的名字，比如「金额（元）」「金额（万元）」，"
                       "或者删掉多余的列。"))

    for c in cols:
        h = c["name"].lower().replace(" ", "")
        if c["kind"] == "text" and any(k in h for k in MEASURE_HINT) and c["n"] > 0:
            ex = "、".join(f"「{s}」" for s in c["sample"] if s)
            issues.append(("✘", f"「{c['name']}」看着是数字列，但认出来是文本（{c['n']} 行，如 {ex}）",
                           "这列会被当成分类而不是数值，画不了柱状图。改法：去掉「元」「万」「/箱」这类字，"
                           "只留数字（单位和货币符号写进表头）；把单元格格式设成「数值」；拿不准就在 Excel 里"
                           "看一下左上角有没有绿色小三角（那是「文本型数字」）。"))
        if c["near"] and c["near"] >= max(2, 0.5 * c["n"]) and c["kind"] == "text":
            issues.append(("⚠", f"「{c['name']}」有 {c['near']} 行像数字但带了字（如「{c['sample'][0]}」）",
                           "能认出的写法只有：1,234、¥1,234、12%、(300)。带「万元」「元/箱」「约」这种会读不出，"
                           "改成纯数字，单位写进表头。"))
        if c["kind"] in ("text", "date") and c["distinct"] > 50:
            issues.append(("✘", f"「{c['name']}」有 {c['distinct']} 个不同取值，超过 50 类",
                           "图上一根柱子一个类，几十上百类会挤成一团。改法：把细分归到上一级（SKU 归到品类、"
                           "客户归到区域）；或者先跑 report 加 --top 12 只画前 12 类；或者加 --group 分组看。"))
        elif c["kind"] == "text" and 8 < c["distinct"] <= 50:
            issues.append(("⚠", f"「{c['name']}」有 {c['distinct']} 类，超过 8 类",
                           "默认只画前 8 类，其余合并成「其他」；想多看几类就加 --top 15。"))
        if c["empty"] and c["empty"] >= max(1, 0.3 * max(len(data), 1)):
            issues.append(("⚠", f"「{c['name']}」空着 {c['empty']} 行",
                           "空行会被跳过，合计会比实际小。要么补齐，要么删掉这些行。"))
        if c["kind"] == "date" and c["date_ok"] < c["n"]:
            issues.append(("⚠", f"「{c['name']}」有 {c['n'] - c['date_ok']} 行日期认不出",
                           "认得的写法：2025-01、2025/1/5、2025年1月、202501、20250105、2025-Q1、2025。"
                           "认不出的行不会进折线图。"))
        elif c["kind"] == "text" and any(k in h for k in DATE_HINT) and c["n"] > 0:
            issues.append(("⚠", f"「{c['name']}」像日期列，但有 {c['n'] - c['date_ok']} 行认不出",
                           "统一成 2025-01 或 2025/1/5 这种写法；认不出的会被当成分类画柱状，不是折线。"))

    if not nums:
        issues.append(("✘", "一列数字都没认出来",
                       "至少要一列纯数字（金额、数量、人数、次数）。把货币符号、千分位、中文单位去掉，"
                       "或者再多一列数值列。"))
    else:
        neg = [c for c in nums if c["num_ok"] and any(
            (parse_num(r[c["i"]]) or 0) < 0 for r in data)]
        for c in neg:
            issues.append(("⚠", f"「{c['name']}」里有负数",
                           "负数多半是退款、冲销、退货。柱状图会往下画；合计是净额，要知道是不是扣减过的。"))
        if len(nums) == 1 and not d_dims and not t_dims:
            issues.append(("⚠", "只有数值列，没有维度列",
                           "图只能按行号画。加一列文本（地区、品类、产品）或日期，图才有意义。"))
        for c in nums:
            mixed = 0 < c["pct_ok"] < c["num_ok"]
            if mixed:
                issues.append(("⚠", f"「{c['name']}」有的带 % 有的不带（{c['pct_ok']}/{c['num_ok']} 行）",
                               "统一成一种写法，都带 % 或都写小数；现在按原数画，轴上的数会被放大 100 倍。"))

    seen = set()
    dups = 0
    for r in data:
        k = tuple(cell_text(v) for v in r)
        if k in seen:
            dups += 1
        seen.add(k)
    if dups:
        issues.append(("⚠", f"完全重复的行 {dups} 行",
                       "同一行导了两遍会让合计翻倍。核对后删掉重复行。"))
    if len(data) == 1:
        issues.append(("⚠", "只有 1 行数据", "1 行画不出趋势，最多是一个数。至少放几个月的数。"))
    if not d_dims:
        issues.append(("⚠", "没有日期列", "折线图要日期列。加一列「月份」（写 2025-01）就能看趋势。"))
    if not t_dims:
        issues.append(("⚠", "没有文本分类列", "柱状图、环形图要分类列（地区、品类、渠道）。"))

    for lv, title, fix in issues:
        print(f"{lv} {title}")
        print(f"   怎么补：{fix}\n")
    if not issues:
        print("✔ 没查出明显问题，可以直接 report。")
    else:
        n_bad = sum(1 for x in issues if x[0] == "✘")
        print(f"共 {len(issues)} 条：✘ {n_bad} 条必须先改，其余留意。")
        if n_bad:
            print("改完再跑：check 这张表 → 没有了 ✘ 再 report。")
        else:
            print(f"可以直接 report {f.name}，上面这些只影响图的细节。")

    if nums and (d_dims or t_dims) and not any(x[0] == "✘" for x in issues):
        try:
            plan_charts, _, _, _, _ = chart_plan(data, cols, None, None)
            if plan_charts:
                print("预计出图：" + "、".join(f"{KIND_NAME[ch['kind']]}（{ch['dim']}）"
                                               for ch in plan_charts) + "。")
        except hk.UserError:
            pass
    return 0


# ---------------------------------------------------------------- 命令：report

def cmd_report(a):
    f = hk.need_file(a.file)
    if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；.xls、.et 先用 Excel 另存为 .xlsx")
    if a.top is not None and a.top < 2:
        raise hk.UserError("--top 至少写 2；只想看前几个分类就给个 2 以上的数")
    raw, sheet = load_table(f, a.sheet)
    heads, data, hrow = split_table(raw)
    if not heads:
        raise hk.UserError("没找到表头：第 1 行写列名，至少两列，比如 月份、地区、品类、金额、数量")
    if not data:
        raise hk.UserError(f"{f.name} 里只有表头，没有数据行；第 2 行往下填数据再跑")
    heads2 = dedupe_headers(heads)
    cols = profile(heads2, data)
    nums = [c for c in cols if c["kind"] == "num"]
    if not nums:
        raise hk.UserError("一列数字都没认出来，画不了图。至少要一列纯数字（金额、数量、人数）；"
                           "带「元」「万」「约」的字先去掉，或者跑 check 看这一列该怎么改")
    if a.group:
        col_by_name(cols, a.group)

    charts, main, bar_dim, date_dim, texts = chart_plan(data, cols, a.top, a.group)
    if not charts:
        raise hk.UserError("这表既没有数值列也没有能当维度的列，出不了图；跑 check 看看列是怎么认的")

    title = a.title or f"{f.stem}图表报告"
    pct_cols = {c["name"] for c in cols if c["pct"]}
    dates = [c for c in cols if c["kind"] == "date"]
    span = ""
    if dates:
        ds = [parse_date(r[dates[0]["i"]]) for r in data if parse_date(r[dates[0]["i"]])]
        if ds:
            ds.sort(key=lambda x: x[0])
            span = f"{ds[0][1]} 至 {ds[-1][1]}"

    # KPI
    mv = [parse_num(r[main["i"]]) for r in data if main["i"] < len(r)]
    mv = [v for v in mv if v is not None]
    total = sum(mv) if mv else 0.0
    avg = total / len(mv) if mv else 0.0
    rate = main["pct"] or main.get("rate")
    mode_word = "均值" if rate else "合计"
    dim_for_max = bar_dim or date_dim
    kpis = [{
        "label": f"{main['name']}{mode_word}",
        "value": fmt_val(avg if rate else total, main["pct"]),
        "sub": f"{len(mv)} 个有效数 · {main['name']}",
    }]
    if rate:
        kpis.append({"label": "最大一行", "value": fmt_val(max(mv) if mv else 0, main["pct"]),
                     "sub": "比率列只做均值" if not main["pct"] else "百分数列只做均值"})
    else:
        kpis.append({"label": "每行均值", "value": fmt_val(avg), "sub": f"按 {len(mv)} 行平均"})
    if dim_for_max is not None:
        p = pivot(data, dim_for_max, main, mode="mean" if rate else "sum")
        if p["cats"]:
            vals = p["matrix"][p["series"][0]]
            k = max(range(len(vals)), key=lambda i: vals[i])
            kpis.append({"label": f"最高·{dim_for_max['name']}",
                         "value": fmt_val(vals[k], main["pct"]),
                         "sub": trunc(p["cats"][k], 14)})
    else:
        kpis.append({"label": "最大一行", "value": fmt_val(max(mv) if mv else 0, main["pct"]),
                     "sub": "没有分类列"})
    kpis.append({
        "label": "数据规模",
        "value": f"{len(data)} 行",
        "sub": f"{len(heads2)} 列" + (f" · {span}" if span else
                                      (f" · {bar_dim['distinct']} 类{bar_dim['name']}" if bar_dim else "")),
    })

    meta = f"{len(data)} 行 × {len(heads2)} 列"
    if hrow > 0:
        meta += f"（表头在第 {hrow + 1} 行）"

    notes = []
    chart_dims = {ch["dim"] for ch in charts}
    big = [c["name"] for c in cols if c["kind"] in ("text", "date") and c["distinct"] > 50]
    drawn = [n for n in big if n in chart_dims]
    if drawn:
        notes.append(f"「{'、'.join(drawn)}」类别太多，图上只画了前几类，其余合并成「其他」；"
                     f"要细看请先归到上一级分类。")
    skipped = [n for n in big if n not in chart_dims]
    if skipped:
        notes.append(f"「{'、'.join(skipped)}」超过 50 类，没画进图里；先归到上一级分类（或先加 --top），"
                     f"再跑一次。")
    if a.top and any(ch.get("merged") for ch in charts):
        notes.append(f"分类图按 --top {a.top} 只画前 {a.top} 类，其余合并成「其他」。")
    if rate:
        notes.append(f"「{main['name']}」是比率{'（百分数）' if main['pct'] else ''}列，图上和卡片里取的是均值，"
                     f"不是合计。")
    notes.append("数字只按原表算：空行被跳过，负数是净额里的扣减项。")
    notes.append("图表按规则自动挑的，觉得不合适就改表头、加 --group 分组，或者用 --top 调整类别数。")

    out_html = hk.new_path(Path.cwd() / "图表报告.html")
    out_html.write_text(build_html(title=title, source=f.name, meta=meta, kpis=kpis, charts=charts,
                                  heads=heads2, data=data, notes=notes, pct_cols=pct_cols),
                        encoding="utf-8")
    out_xlsx = hk.new_path(Path.cwd() / "图表数据.xlsx")
    write_xlsx(out_xlsx, charts, heads2, data)

    where = f"（表「{sheet}」，{len(data)} 行 × {len(heads2)} 列）" if sheet != f.name \
        else f"（{len(data)} 行 × {len(heads2)} 列）"
    print(f"读到：{f.name}{where}")
    print("维度：" + ("、".join(f"{c['name']}（{c['distinct']} 类）"
                               for c in cols if c["kind"] in ("text", "date")) or "无")
          + "；度量：" + "、".join(c["name"] for c in nums))
    print("出图：" + "、".join(f"{KIND_NAME[ch['kind']]}（{ch['dim']}）" for ch in charts))
    print(f"已生成：{out_html}（{out_html.stat().st_size / 1024:.0f} KB，离线单文件）")
    print(f"已生成：{out_xlsx}（汇总表、图型清单、原表）")
    print("打开方式：双击 HTML 用浏览器看；断网也能显示，图是内联 SVG。")
    return 0


# ---------------------------------------------------------------- doctor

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
    print("CSV：Python 自带，UTF-8、GBK 都能读。")
    print("出图：手写内联 SVG，不用浏览器库、不用网络，生成的 HTML 断网可看。")
    print("本技能不联网、不用 Key，表不上传。")
    print("结论：可以用。" if ok else "结论：先装 openpyxl 再用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="cr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="造一份示例销售表：30 行，含月份、地区、品类、金额、数量")
    c.add_argument("--out", help="输出文件，默认当前目录的 销售数据.xlsx")
    c = s.add_parser("check", help="检查表头和数据：重复表头、数值列是文本、空值、维度太多、空表")
    c.add_argument("file")
    c.add_argument("--sheet")
    c = s.add_parser("report", help="生成离线 HTML 图表报告和 图表数据.xlsx")
    c.add_argument("file")
    c.add_argument("--title", help="报告标题，默认用文件名")
    c.add_argument("--top", type=int, help="分类图只画前 N 类，其余合并成「其他」")
    c.add_argument("--group", help="按这一列分组，出分组柱状或堆叠")
    c.add_argument("--sheet")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "report": cmd_report}, argv)


if __name__ == "__main__":
    sys.exit(main())
