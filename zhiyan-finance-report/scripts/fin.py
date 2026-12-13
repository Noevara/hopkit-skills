"""财报分析：读利润表、资产负债表、现金流量表（Excel、CSV 或粘贴的文字），算利润率、负债率、周转天数等指标，出同比环比表和解读。本机运行，不联网。"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import re
import sys
from pathlib import Path

import hk_route as hk
from fin_rules import CB, FLOW, GROUP_CN, GROUPS, ITEMS, NAME_OF, RATIOS, clean_name

KINDS = (".xlsx", ".xlsm", ".xls", ".csv", ".txt", ".md")
NUM = re.compile(r"[（(]?\s*[-−–]?\s*\d[\d,，]*(?:\.\d+)?\s*[)）]?%?")
REL_NOW = re.compile(r"^(本期|本年|本月|本季|期末|本年累计|本期累计|本期金额|本期发生额|本年金额|本年累计金额|期末余额|期末数|期末金额|年末余额|年末数|本期数)$")
REL_PRE = re.compile(r"^(上期|上年|上月|上季|上年同期|年初|期初|上年年末|上期金额|上期发生额|上年金额|上年累计|上年同期金额|上年同期累计|上年累计金额|年初余额|年初数|期初余额|期初数|上年年末余额|上年末余额|上年年末数|上期数)$")
SKIP_HEAD = re.compile(r"行次|附注|注释|项目|科目|序号|编号")
CN_Q = {"一": 1, "二": 2, "三": 3, "四": 4}


class Period:
    def __init__(self, label, key, days, kind):
        self.label, self.key, self.days, self.kind = label, key, days, kind

    def __repr__(self):
        return self.label


def parse_period(h):
    """表头单元格 -> Period；不是期间就返回 None"""
    if isinstance(h, (dt.datetime, dt.date)):
        y, mo = h.year, h.month
        return Period(str(y), (y, 12, 0), 365, "year") if mo == 12 else Period(f"{y}年1-{mo}月", (y, mo, 0), mo * 365 / 12, "ytd")
    s = re.sub(r"\s+", "", str(h or ""))
    if not s or len(s) > 24 or SKIP_HEAD.search(s):
        return None
    if REL_NOW.match(s):
        return Period("本期", (9999, 0, 1), None, "rel")
    if REL_PRE.match(s):
        return Period("上期", (9999, 0, 0), None, "rel")
    m = re.match(r"^((?:19|20)\d{2})[-/.年](\d{1,2})[-/.月](\d{1,2})日?(?:余额|金额|数)?$", s)
    if m:
        y, mo = int(m[1]), int(m[2])
        return Period(str(y), (y, 12, 0), 365, "year") if mo == 12 else Period(f"{y}年1-{mo}月", (y, mo, 0), mo * 365 / 12, "ytd")
    m = re.match(r"^((?:19|20)\d{2})年?1[-至~—–]+(\d{1,2})月(?:累计|金额|数)?$", s)
    if m:
        y, mo = int(m[1]), int(m[2])
        return Period(str(y), (y, 12, 0), 365, "year") if mo == 12 else Period(f"{y}年1-{mo}月", (y, mo, 0), mo * 365 / 12, "ytd")
    m = re.match(r"^((?:19|20)\d{2})年?(?:第)?([一二三四1-4])季度?(?:金额|数)?$", s) or re.match(r"^((?:19|20)\d{2})[Qq]([1-4])$", s)
    if m:
        y, q = int(m[1]), CN_Q.get(m[2]) or int(m[2])
        return Period(f"{y}Q{q}", (y, q * 3, 0), 91.25, "quarter")
    m = re.match(r"^((?:19|20)\d{2})[-/.年](\d{1,2})月?(?:金额|数)?$", s)
    if m and 1 <= int(m[2]) <= 12:
        y, mo = int(m[1]), int(m[2])
        return Period(f"{y}-{mo:02d}", (y, mo, 0), 365 / 12, "month")
    m = re.match(r"^(?:FY)?((?:19|20)\d{2})(?:年度?|年报|年末|年年报|年全年|A|FY)?(?:金额|数|余额|期末余额|年末余额|发生额|累计)?$", s, re.I)
    if m:
        y = int(m[1])
        return Period(str(y), (y, 12, 0), 365, "year")
    return None


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "").replace("−", "-").replace("–", "-")
    if not s or s in ("-", "—", "--", "——", "/", "不适用", "N/A", "nan"):
        return None
    neg = s.startswith(("(", "（")) and s.endswith((")", "）"))
    s = s.strip("()（）")
    try:
        x = float(s.rstrip("%"))
    except ValueError:
        return None
    return -x if neg else x


def is_text(v):
    return isinstance(v, str) and v.strip() and to_num(v) is None and parse_period(v) is None


# ---------- 读文件 ----------

def read_rows(f):
    """-> [(表名, 行列表)]"""
    s = f.suffix.lower()
    if s in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
        out = [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]
        wb.close()
        return out
    if s == ".xls":
        import xlrd
        wb = xlrd.open_workbook(str(f))
        out = []
        for sh in wb.sheets():
            rows = []
            for r in range(sh.nrows):
                row = []
                for c in range(sh.ncols):
                    cell = sh.cell(r, c)
                    row.append(xlrd.xldate_as_datetime(cell.value, wb.datemode) if cell.ctype == 3 else cell.value)
                rows.append(row)
            out.append((sh.name, rows))
        return out
    text = hk.read_text(f)
    if s == ".csv":
        return [(f.stem, list(csv.reader(text.splitlines())))]
    return [(f.stem, text_rows(text))]


def text_rows(text):
    """粘贴的文字：每行「科目 数字 数字…」，表头行「项目 2024 2023」"""
    rows = []
    for ln in text.splitlines():
        ln = ln.strip().strip("|")
        if not ln or re.match(r"^[-|:\s]+$", ln):
            continue
        parts = [x.strip() for x in re.split(r"\t|\||\s{2,}", ln) if x.strip()]
        if len(parts) == 1:
            m = re.match(r"^(.*?[^\d\s,.()（）\-−])\s+([-−(（\d].*)$", ln)
            parts = [m[1]] + m[2].split() if m else parts
        heads = [parse_period(x) for x in parts]
        if sum(1 for h in heads if h) >= 1 and all(h or SKIP_HEAD.search(x) or not x for h, x in zip(heads, parts)):
            rows.append(parts if not heads[0] else ["项目"] + parts)
            continue
        if len(parts) == 1 and " " in ln:
            parts = ln.split()
        rows.append(parts)
    return rows


def unit_of(rows):
    for r in rows[:12]:
        for v in r:
            m = re.search(r"单位\s*[:：]?\s*(人民币)?\s*(亿元|万元|千元|元|美元|港元)", str(v or ""))
            if m:
                return m[2]
    return ""


def head_of(r):
    """表头行 -> {列: Period}；不是表头返回 None。一张表里可以有好几个表头（几张报表上下排着）"""
    ps = {c: parse_period(v) for c, v in enumerate(r)}
    ps = {c: p for c, p in ps.items() if p}
    if not ps:
        return None
    for c, v in enumerate(r):
        if c in ps or v in (None, ""):
            continue
        if not is_text(v) or NAME_OF.get(clean_name(v)):
            return None
    return ps


def parse_sheet(rows, names=None):
    """-> ({科目代号: {期间标签: 值}}, {标签: Period}, 提示)"""
    rows = [list(r) for r in rows if r and any(v not in (None, "") for v in r)]
    heads = [head_of(r) for r in rows]
    note = []
    if not any(heads):
        width = max(len(r) for r in rows) if rows else 0
        first = next((c for c in range(width) if sum(is_text(r[c]) for r in rows if c < len(r)) > len(rows) * 0.3), 0)
        cols = [c for c in range(first + 1, width) if sum(to_num(r[c]) is not None for r in rows if c < len(r)) > 0]
        labels = names or [f"第{i + 1}列" for i in range(len(cols))]
        pc = {}
        for i, c in enumerate(cols):
            lb = labels[i] if i < len(labels) else f"第{i + 1}列"
            pc[c] = parse_period(lb) or Period(lb, (0, 0, -i), None, "col")
        cur = pc
        if not names:
            note.append("没找到写着年份或「本期、上期」的表头，按列的顺序当第1列、第2列……；用 --periods 2024,2023 告诉我每列是哪一期")
    else:
        cur = next(h for h in heads if h)
    width = max(len(r) for r in rows) if rows else 0
    item_cols = [c for c in range(width) if sum(1 for r in rows if c < len(r) and is_text(r[c])) >= max(2, len(rows) * 0.2)]
    data, seen, used = {}, set(), {}
    for r, h in zip(rows, heads):
        if h:
            cur = h
            continue
        for c, v in enumerate(r):
            if not is_text(v):
                continue
            k = NAME_OF.get(clean_name(v))
            if not k or k in seen:
                continue
            nxt = min([x for x in item_cols if x > c] + [width])
            vals = {}
            for pc in sorted(cur):
                if c < pc < nxt and pc < len(r):
                    x = to_num(r[pc])
                    if x is not None:
                        vals[cur[pc].label] = x
                        used[cur[pc].label] = cur[pc]
            if vals:
                data[k] = vals
                seen.add(k)
    return data, used, note


def load(paths, names=None):
    data, periods, notes, unit, used = {}, {}, [], "", []
    for x in paths:
        f = hk.need_file(x, *KINDS)
        for title, rows in read_rows(f):
            d, ps, note = parse_sheet(rows, names)
            if not d:
                continue
            used.append(f"{f.name}" + (f"「{title}」" if title != f.stem else "") + f"：{len(d)} 个科目")
            unit = unit or unit_of(rows)
            notes += note
            for k, vals in d.items():
                data.setdefault(k, {})
                for lb, v in vals.items():
                    data[k].setdefault(lb, v)
            for lb, p in ps.items():
                if any(lb in vals for vals in d.values()):
                    periods.setdefault(lb, p)
    if not data:
        raise hk.UserError("没认出报表科目。表里要有「营业收入」「净利润」「资产总计」这类科目名，和写着年份或「本期、上期」的表头。"
                           "可以先跑 demo 看看示例表长什么样")
    order = sorted(periods.values(), key=lambda p: p.key)
    if {p.kind for p in order} & {"rel"} and len({p.kind for p in order}) > 1:
        notes.append("有的表写「本期、上期」，有的写年份，两种分开算的，对不上时把表头改成一样的")
    return data, order, sorted(set(notes)), unit, used


# ---------- 计算 ----------

class Book:
    def __init__(self, data, order):
        self.data, self.order = data, order
        self.by = {p.label: p for p in order}

    def get(self, k, p):
        return self.data.get(k, {}).get(p.label) if p else None

    def find(self, label):
        return self.by.get(label)

    def last_year(self, p):
        y = p.key[0]
        lb = {"year": str(y - 1), "ytd": f"{y - 1}年1-{p.key[1]}月", "quarter": f"{y - 1}Q{p.key[1] // 3}",
              "month": f"{y - 1}-{p.key[1]:02d}"}.get(p.kind)
        if p.kind == "rel":
            lb = "上期" if p.label == "本期" else None
        return self.find(lb) if lb else None

    def before(self, p):
        """上一期（同一种期间）：环比、算期初余额用"""
        xs = [q for q in self.order if q.kind == p.kind and q.key < p.key]
        return xs[-1] if xs else None

    def opening(self, p):
        """期初余额在哪一期：年、年初累计看上年末，季度、月看上一期，本期看上期"""
        if p.kind in ("year", "ytd"):
            return self.find(str(p.key[0] - 1))
        return self.before(p)

    def avg(self, k, p):
        v, o = self.get(k, p), self.get(k, self.opening(p))
        return (v + o) / 2 if v is not None and o is not None else v


def div(a, b):
    return a / b if a is not None and b not in (None, 0) else None


def ratios(bk, p):
    g, a = bk.get, bk.avg
    year = 365 / (p.days or 365)
    days = p.days or 365
    rev, cogs, np_ = g("rev", p), g("cogs", p), g("np", p)
    ly = bk.last_year(p)
    out = {
        "gm": div(None if rev is None or cogs is None else rev - cogs, rev),
        "opm": div(g("op", p), rev), "npm": div(np_, rev),
        "sellr": div(g("sell", p), rev), "adminr": div(g("admin", p), rev), "rdr": div(g("rd", p), rev), "finr": div(g("fin", p), rev),
        "roe": None if div(np_, a("eq", p)) is None or (a("eq", p) or 0) <= 0 else div(np_, a("eq", p)) * year,
        "roa": None if div(np_, a("ta", p)) is None else div(np_, a("ta", p)) * year,
        "dar": div(g("tl", p), g("ta", p)), "cr": div(g("ca", p), g("cl", p)),
        "qr": div(None if g("ca", p) is None or g("inv", p) is None else g("ca", p) - g("inv", p), g("cl", p)),
        "cashr": div(g("cash", p), g("cl", p)),
        "em": None if (a("eq", p) or 0) <= 0 else div(a("ta", p), a("eq", p)),
        "ard": None if div(a("ar", p), rev) is None else div(a("ar", p), rev) * days,
        "invd": None if div(a("inv", p), cogs) is None else div(a("inv", p), cogs) * days,
        "apd": None if div(a("ap", p), cogs) is None else div(a("ap", p), cogs) * days,
        "tat": None if div(rev, a("ta", p)) is None else div(rev, a("ta", p)) * year,
        "cfo_np": div(g("cfo", p), np_) if (np_ or 0) > 0 else None,
        "revg": growth(rev, g("rev", ly)), "npg": growth(np_, g("np", ly)),
    }
    if g("tl", p) is None and g("ta", p) is not None and g("eq", p) is not None:
        out["dar"] = div(g("ta", p) - g("eq", p), g("ta", p))
    return out


def growth(now, before):
    return now / before - 1 if now is not None and before not in (None, 0) and before > 0 else None


def changes(bk):
    """[(科目代号, 期间, 值, 同比增减, 同比, 环比增减, 环比)]"""
    out = []
    for k in ITEMS:
        if k not in bk.data:
            continue
        for p in bk.order:
            v = bk.get(k, p)
            if v is None:
                continue
            ly = bk.get(k, bk.last_year(p))
            pr = bk.get(k, bk.before(p)) if p.kind in ("month", "quarter") else None
            out.append((k, p, v, None if ly is None else v - ly, growth(v, ly), None if pr is None else v - pr, growth(v, pr)))
    return out


def flags(bk, R):
    """要留意的地方：[(说明)]，看最后一期"""
    ps = [p for p in bk.order if any(R[p.label].get(x) is not None for x in RATIOS)]
    if not ps:
        return []
    p = ps[-1]
    r, g = R[p.label], bk.get
    ly = bk.last_year(p)
    q = R[ly.label] if ly else {}
    out, L = [], p.label
    if r["dar"] is not None and r["dar"] > 0.7:
        out.append(f"{L} 资产负债率 {r['dar']:.0%}，超过七成，借钱比较多（银行、地产等行业本来就高）")
    if (g("eq", p) or 0) < 0:
        out.append(f"{L} 所有者权益是负数，资不抵债")
    if r["cr"] is not None and r["cr"] < 1:
        out.append(f"{L} 流动比率 {r['cr']:.2f}，低于 1：一年内要还的债比一年内能变现的资产多")
    elif r["qr"] is not None and r["qr"] < 0.8:
        out.append(f"{L} 速动比率 {r['qr']:.2f}：不算存货的话，短期还债有点紧")
    np_, cfo = g("np", p), g("cfo", p)
    if np_ is not None and np_ < 0:
        out.append(f"{L} 净利润是负的（亏损 {fmt(-np_)}）")
    if np_ and np_ > 0 and cfo is not None and cfo < 0:
        out.append(f"{L} 账面赚了钱，但经营现金流是负的：利润没变成现金，看应收账款和存货")
    elif r["cfo_np"] is not None and r["cfo_np"] < 0.8:
        out.append(f"{L} 经营现金流只有净利润的 {r['cfo_np']:.0%}，利润的含金量偏低")
    for k, name in (("ard", "应收账款周转天数"), ("invd", "存货周转天数")):
        if r[k] is not None and q.get(k) and r[k] > q[k] * 1.2 and r[k] - q[k] > 5:
            out.append(f"{name}从 {q[k]:.0f} 天变成 {r[k]:.0f} 天，{'回款' if k == 'ard' else '卖货'}变慢了")
    rg = r["revg"]
    if rg is not None:
        for k, name in (("ar", "应收账款"), ("inv", "存货")):
            xg = growth(g(k, p), g(k, ly)) if ly else None
            if xg is not None and xg > rg + 0.1 and xg > 0.1:
                out.append(f"{name}增长 {xg:.0%}，比营业收入（{rg:+.0%}）快得多")
        if rg < -0.1:
            out.append(f"营业收入比上年同期下降 {-rg:.0%}")
    lnp = g("np", ly) if ly else None
    if np_ is not None and np_ < 0 and (lnp or 0) > 0:
        out.append(f"净利润由盈转亏（上年同期 {fmt(lnp)}）")
    elif np_ is not None and np_ > 0 and lnp is not None and lnp < 0:
        out.append(f"净利润扭亏为盈（上年同期亏损 {fmt(-lnp)}）")
    elif r["npg"] is not None and r["npg"] < -0.2:
        out.append(f"净利润比上年同期下降 {-r['npg']:.0%}")
    if r["gm"] is not None and q.get("gm") is not None and r["gm"] < q["gm"] - 0.03:
        out.append(f"销售利润率从 {q['gm']:.1%} 降到 {r['gm']:.1%}：售价降了或者进货、生产花费涨了")
    for k in ("sellr", "adminr", "finr"):
        if r[k] is not None and q.get(k) is not None and r[k] > q[k] + 0.02:
            out.append(f"{RATIOS[k][0]}从 {q[k]:.1%} 升到 {r[k]:.1%}")
    if r["finr"] is not None and r["finr"] > 0.03:
        out.append(f"财务费用占收入 {r['finr']:.1%}，利息负担不轻")
    return out


def fmt(x):
    if x is None:
        return ""
    return f"{x:,.0f}" if abs(x) >= 100 else f"{x:,.2f}"


def show(k, v):
    if v is None:
        return "—"
    if RATIOS[k][4]:
        return f"{v:+.1%}" if k in ("revg", "npg") else f"{v:.1%}"
    return f"{v:.0f} 天" if k in ("ard", "invd", "apd") else f"{v:.2f}"


# ---------- 输出 ----------

DISCLAIM = ("指标按报表上的数算，门槛是常见的经验值，不同行业差别很大；这不是审计意见，也不是投资建议。"
            "表里的数以报表原文为准，先看「报表数据」页核对认得对不对。")


def missing_for(bk):
    need = {"rev": "利润率、费用率、周转", "np": "净利率、收益率", "ta": "负债率、收益率", "tl": "负债率",
            "ca": "流动比率、速动比率", "cl": "流动比率、速动比率", "cfo": "现金质量", "cogs": "销售利润率、存货周转", "eq": "净资产收益率"}
    return [(ITEMS[k][0], v) for k, v in need.items() if k not in bk.data]


def write_xlsx(path, bk, R, ch, unit, fl):
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    head, bold = PatternFill("solid", fgColor="E8F0FE"), Font(bold=True)
    ps = bk.order
    ws = wb.active
    ws.title = "指标"
    ws.append(["指标"] + [p.label for p in ps] + ["怎么算", "怎么看"])
    for c in ws[1]:
        c.fill, c.font = head, bold
    for grp in GROUPS:
        ks = [k for k, v in RATIOS.items() if v[1] == grp and any(R[p.label].get(k) is not None for p in ps)]
        if not ks:
            continue
        ws.append([GROUP_CN[grp]])
        ws.cell(ws.max_row, 1).font = bold
        for k in ks:
            name, _, how, look, is_pct = RATIOS[k]
            ws.append([name] + [R[p.label].get(k) for p in ps] + [how, look])
            for j in range(len(ps)):
                ws.cell(ws.max_row, j + 2).number_format = ("+0.0%;-0.0%" if k in ("revg", "npg") else "0.0%") if is_pct else ("0" if k.endswith("d") else "0.00")
    if fl:
        ws.append([])
        ws.append(["要留意"])
        ws.cell(ws.max_row, 1).font = bold
        for x in fl:
            ws.append([x])
    ws.append([])
    ws.append([DISCLAIM])
    ws.column_dimensions["A"].width = 20
    for j in range(len(ps)):
        ws.column_dimensions[ws.cell(1, j + 2).column_letter].width = 12
    ws.column_dimensions[ws.cell(1, len(ps) + 2).column_letter].width = 34
    ws.column_dimensions[ws.cell(1, len(ps) + 3).column_letter].width = 60
    ws.freeze_panes = "B2"

    w2 = wb.create_sheet("同比环比")
    u = f"（{unit}）" if unit else ""
    mom = any(x[5] is not None for x in ch)
    w2.append(["科目", "期间", f"金额{u}", "比上年同期增减", "同比"] + (["比上一期增减", "环比"] if mom else []))
    for c in w2[1]:
        c.fill, c.font = head, bold
    for k, p, v, yd, yg, md, mg in ch:
        w2.append([ITEMS[k][0], p.label, v, yd, yg] + ([md, mg] if mom else []))
        for j, f in ((3, "#,##0.00"), (4, "#,##0.00"), (5, "+0.0%;-0.0%"), (6, "#,##0.00"), (7, "+0.0%;-0.0%")):
            w2.cell(w2.max_row, j).number_format = f
    for col, wdt in zip("ABCDEFG", (22, 12, 16, 16, 10, 16, 10)):
        w2.column_dimensions[col].width = wdt
    w2.freeze_panes = "A2"
    w2.auto_filter.ref = f"A1:{'G' if mom else 'E'}{w2.max_row}"

    w3 = wb.create_sheet("报表数据")
    w3.append(["科目", "报表"] + [p.label for p in ps])
    for c in w3[1]:
        c.fill, c.font = head, bold
    for k, (cn, sheet, _) in ITEMS.items():
        if k in bk.data:
            w3.append([cn, sheet + "表"] + [bk.get(k, p) for p in ps])
            for j in range(len(ps)):
                w3.cell(w3.max_row, j + 3).number_format = "#,##0.00"
    w3.append([])
    w3.append([f"单位：{unit}" if unit else "单位：和原表一样"])
    w3.column_dimensions["A"].width = 24
    for j in range(len(ps)):
        w3.column_dimensions[w3.cell(1, j + 3).column_letter].width = 16

    if len(ps) >= 2:
        w4 = wb.create_sheet("走势图")
        w4.append(["期间", "营业收入", "净利润", "销售利润率", "净利率", "资产负债率"])
        for p in ps:
            r = R[p.label]
            w4.append([p.label, bk.get("rev", p), bk.get("np", p), r.get("gm"), r.get("npm"), r.get("dar")])
            for j in (4, 5, 6):
                w4.cell(w4.max_row, j).number_format = "0.0%"
        n = len(ps) + 1
        bc = BarChart()
        bc.title, bc.height, bc.width = f"营业收入和净利润{u}", 7.5, 16
        bc.add_data(Reference(w4, min_col=2, max_col=3, min_row=1, max_row=n), titles_from_data=True)
        bc.set_categories(Reference(w4, min_col=1, min_row=2, max_row=n))
        w4.add_chart(bc, "H2")
        lc = LineChart()
        lc.title, lc.height, lc.width = "利润率和负债率", 7.5, 16
        lc.add_data(Reference(w4, min_col=4, max_col=6, min_row=1, max_row=n), titles_from_data=True)
        lc.set_categories(Reference(w4, min_col=1, min_row=2, max_row=n))
        lc.y_axis.number_format = "0%"
        w4.add_chart(lc, "H18")
    for sh in wb.worksheets:
        for row in sh.iter_rows():
            for c in row:
                c.alignment = Alignment(vertical="top", wrap_text=c.column > 1 and isinstance(c.value, str) and len(c.value) > 30)
    wb.save(str(path))


def write_md(bk, R, unit, fl, used, notes):
    ps = bk.order
    if any(p.kind == "rel" for p in ps):
        notes = list(notes) + ["表头写的是「本期、上期」，周转天数、收益率按一年算；不是全年的数，用 --days 告诉我本期有多少天"]
    L = ["# 财报分析", "", f"- 读到：{'；'.join(used)}", f"- 期间：{'、'.join(p.label for p in ps)}" + (f"；单位：{unit}" if unit else ""), ""]
    if notes:
        L += ["## 先看这几条", ""] + [f"- {x}" for x in notes] + [""]
    L += ["## 要留意的地方", ""]
    L += [f"- {x}" for x in fl] if fl else ["- 按常见的门槛没看到特别要留意的（不代表没有问题，行业不同门槛不同）"]
    L.append("")
    show_ps = ps[-5:]
    for grp in GROUPS:
        ks = [k for k, v in RATIOS.items() if v[1] == grp and any(R[p.label].get(k) is not None for p in show_ps)]
        if not ks:
            continue
        L += [f"## {GROUP_CN[grp]}", "", "| 指标 | " + " | ".join(p.label for p in show_ps) + " | 怎么看 |",
              "|---|" + "---|" * len(show_ps) + "---|"]
        for k in ks:
            L.append(f"| {RATIOS[k][0]} | " + " | ".join(show(k, R[p.label].get(k)) for p in show_ps) + f" | {RATIOS[k][3]} |")
        L.append("")
    dp = [p for p in show_ps if all(R[p.label].get(x) is not None for x in ("npm", "tat", "em", "roe"))]
    if dp:
        L += ["## 杜邦拆解", "", "净资产收益率 ≈ 净利率 × 总资产周转率 × 权益乘数：看收益率的高低是靠利润厚、周转快，还是靠借钱多。", "",
              "| 期间 | 净利率 | × 总资产周转率 | × 权益乘数 | = 净资产收益率 |", "|---|---|---|---|---|"]
        for p in dp:
            r = R[p.label]
            L.append(f"| {p.label} | {r['npm']:.1%} | {r['tat']:.2f} | {r['em']:.2f} | {r['npm'] * r['tat'] * r['em']:.1%} |")
        L.append("")
    miss = missing_for(bk)
    if miss:
        L += ["## 没算的", ""] + [f"- 没找到「{a}」，{b}没算" for a, b in miss] + [""]
    L += ["---", "", DISCLAIM, ""]
    return "\n".join(L)


def cmd_analyze(a):
    names = [x.strip() for x in re_split(a.periods)] if a.periods else None
    data, order, notes, unit, used = load(a.files, names)
    if a.days:
        for p in order:
            if p.kind in ("rel", "col"):
                p.days = a.days
    unit = a.unit or unit
    bk = Book(data, order)
    R = {p.label: ratios(bk, p) for p in order}
    ch = changes(bk)
    fl = flags(bk, R)
    f0 = Path(a.files[0]).expanduser()
    d = Path(a.out).expanduser() if a.out else hk.new_path(f0.parent / f"财报分析-{f0.stem}")
    d.mkdir(parents=True, exist_ok=True)
    xl = hk.new_path(d / "财报分析.xlsx")
    write_xlsx(xl, bk, R, ch, unit, fl)
    md = write_md(bk, R, unit, fl, used, notes)
    mdp = hk.new_path(d / "解读.md")
    mdp.write_text(md, encoding="utf-8")
    print(md)
    print(f"表格：{xl}\n解读：{mdp}")


def re_split(s):
    return [x for x in re.split(r"[,，、\s]+", s) if x]


def cmd_items(a):
    for sheet in ("利润", "资产负债", "现金流量"):
        print(f"{sheet}表：")
        for k, (cn, sh, alias) in ITEMS.items():
            if sh == sheet:
                print(f"  {cn}：" + "、".join(alias))
    print("\n表头能认：2024、2024年度、2024-12-31、2024年1-9月、2024Q3、2024年第三季度、2024-06（月）、本期 / 上期、期末余额 / 年初余额")


def cmd_demo(a):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "利润表"
    ws.append(["利润表"])
    ws.append(["编制单位：示例公司", "", "", "单位：万元"])
    ws.append(["项目", "行次", "2024年度", "2023年度", "2022年度"])
    rows = [("一、营业收入", 12800, 11500, 10200), (f"减：营业{CB}", 8700, 7600, 6630), ("税金及附加", 96, 88, 80),
            ("销售费用", 1420, 1150, 980), ("管理费用", 860, 820, 790), ("研发费用", 510, 430, 360), ("财务费用", 230, 180, 150),
            ("二、营业利润", 990, 1240, 1220), ("三、利润总额", 1005, 1262, 1236), ("减：所得税费用", 160, 198, 190),
            ("四、净利润（净亏损以“－”号填列）", 845, 1064, 1046)]
    for i, r in enumerate(rows, 1):
        ws.append([r[0], i, *r[1:]])
    b = wb.create_sheet("资产负债表")
    b.append(["资产负债表", "", "", "", "", "单位：万元"])
    b.append(["资产", "2024年12月31日", "2023年12月31日", "负债和所有者权益", "2024年12月31日", "2023年12月31日"])
    left = [("货币资金", 1350, 1820), ("应收账款", 3260, 2350), ("存货", 2480, 1960), ("流动资产合计", 7600, 6560),
            ("固定资产", 3900, 3700), ("资产总计", 12650, 11380)]
    right = [("短期借款", 2100, 1500), ("应付账款", 1880, 1650), ("流动负债合计", 5320, 4310), ("长期借款", 1600, 1700),
             ("负债合计", 7100, 6200), ("所有者权益合计", 5550, 5180)]
    for l, r in zip(left, right):
        b.append([l[0], l[1], l[2], r[0], r[1], r[2]])
    c = wb.create_sheet("现金流量表")
    c.append(["项目", "2024年", "2023年", "2022年"])
    c.append(["经营活动产生的现金流量净额", 310, 980, 1120])
    c.append(["投资活动产生的现金流量净额", -620, -540, -480])
    c.append(["筹资活动产生的现金流量净额", -160, -210, -300])
    out = Path(a.out).expanduser() if a.out else Path.cwd() / "示例财报.xlsx"
    if out.is_dir():
        out = out / "示例财报.xlsx"
    elif out.suffix.lower() != ".xlsx":
        out = out.with_name(out.name + ".xlsx")
    out = hk.new_path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    print(f"示例表：{out}\n三张表（利润表、资产负债表、现金流量表），数是编的。用 analyze --in 这个文件 试一下。")


def main(argv=None):
    p = argparse.ArgumentParser(prog="fin.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    c = s.add_parser("analyze", help="读报表、算指标、出解读")
    c.add_argument("--in", dest="files", nargs="+", required=True)
    c.add_argument("--periods", help="表头没写期间时，按列的顺序给，例如 2024,2023")
    c.add_argument("--days", type=float, help="本期有多少天（表头写本期、上期又不是全年时用）")
    c.add_argument("--unit", help="单位，例如 万元")
    c.add_argument("--out")
    c = s.add_parser("items", help="能认的科目和表头")
    c = s.add_parser("demo", help="出一份示例报表")
    c.add_argument("--out")
    return hk.run(p, {"analyze": cmd_analyze, "items": cmd_items, "demo": cmd_demo}, argv)


if __name__ == "__main__":
    sys.exit(main())
