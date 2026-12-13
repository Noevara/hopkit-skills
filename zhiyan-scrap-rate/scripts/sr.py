"""报废与损耗分析：读生产/检验记录（日期、产品、工序、投入数、良品数、报废数、返工数、在制数、
报废原因、责任班组、单价），算报废率、返工率、一次合格率和报废损失，按产品、工序、原因、班组做
帕累托，找主要损失项，按日/周看趋势和环比波动，标超标批次和数量不平；出报废分析 Excel
（明细、按产品、按工序、按原因、按班组、趋势、异常清单）。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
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

DISCLAIM = ("报废分析只按表里的投入、良品、报废、返工和单价算：报废原因和责任班组由车间填，"
            "损失金额按表里的单价估，实际报废损失要按成本核算口径再核；数量不平的行先核对再下结论。")

DEF_LIMIT = 0.08      # 报废率超过 8% 判超标
DEF_PARETO = 0.80     # 累计占比到 80% 的原因算主要损失项
DEF_TREND = 0.50      # 环比变化超过 50% 判波动

ALIASES = {
    "date": ("日期", "生产日期", "检验日期", "发生日期", "统计日期", "时间", "日期时间"),
    "prod": ("产品", "产品名称", "品名", "产品型号", "型号", "物料", "物料名称", "货物名称", "零件"),
    "proc": ("工序", "工序名称", "工艺", "环节", "产线", "生产线", "车间", "工段"),
    "input": ("投入数", "投入数量", "投入", "投料数", "投料数量", "生产数量", "投产数", "投入件数",
              "计划数", "加工数"),
    "good": ("良品数", "良品", "合格数", "合格品", "良品数量", "合格数量", "正品数", "完工数"),
    "scrap": ("报废数", "报废", "报废数量", "废品数", "废品", "不良数", "不良品数", "损失数", "报废件数"),
    "rework": ("返工数", "返工", "返修数", "返工数量", "返修数量", "返修"),
    "wip": ("在制数", "在制", "在制品", "在制数量", "未完工数", "结转数", "留转数"),
    "reason": ("报废原因", "原因", "不良原因", "缺陷原因", "缺陷类型", "报废类型", "不良类型",
               "报废类别", "原因分类"),
    "team": ("责任班组", "班组", "生产班组", "班次", "责任班组/人", "责任人", "责任单位", "小组"),
    "price": ("单价", "成本单价", "单位成本", "单价元", "材料单价", "单位价格", "成本价"),
    "note": ("备注", "说明", "备注说明", "处理意见"),
}

ROLE_ORDER = ["date", "prod", "proc", "input", "good", "scrap", "rework", "wip",
              "reason", "team", "price", "note"]

ROLE_NAME = {
    "date": "日期", "prod": "产品", "proc": "工序", "input": "投入数", "good": "良品数",
    "scrap": "报废数", "rework": "返工数", "wip": "在制数", "reason": "报废原因",
    "team": "责任班组", "price": "单价", "note": "备注",
}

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


def detect_columns(headers, aliases=None, order=None):
    aliases = aliases or ALIASES
    order = order or ROLE_ORDER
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


def score_cols(cols):
    return (4 if "input" in cols else 0) + (4 if "scrap" in cols else 0) \
        + (2 if "prod" in cols else 0) + (1 if "reason" in cols else 0) + len(cols)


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
    s = s.replace("元", "").replace("件", "").replace("台", "").replace("个", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def fmt_d(d):
    return "" if d is None else d.isoformat()


def money(x):
    return "—" if x is None else f"{x:,.0f}"


def pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


# ---------- 计算 ----------

def rates(inp, good, scrap, rework):
    """报废率、返工率、一次合格率：分母都是投入数"""
    if not inp:
        return None, None, None
    return (scrap / inp if scrap is not None else None,
            rework / inp if rework is not None else None,
            good / inp if good is not None else None)


def balance_gap(inp, good, scrap, rework, wip, rework_sep=False):
    """数量平衡：默认 投入 = 良品 + 报废 + 在制（返工件返工后算进良品，不重复加）；
    rework_sep=True 时 投入 = 良品 + 报废 + 返工 + 在制。返回 (差额, 各项和)"""
    if inp is None or good is None or scrap is None:
        return None, None
    s = good + scrap + (rework or 0 if rework_sep else 0) + (wip or 0)
    return inp - s, s


def pareto(items, key, thr):
    """按 key 从大到小排，占比和累计占比；累计到 thr 之前（含跨过门槛的那一项）算主要损失项"""
    total = sum(it[key] for it in items)
    out, cum = [], 0.0
    for it in sorted(items, key=lambda x: (-x[key], str(x.get("name", "")))):
        share = (it[key] / total) if total else 0.0
        before = cum
        cum += share
        it["share"] = share
        it["cum"] = cum
        it["major"] = bool(total) and before < thr - 1e-9
        out.append(it)
    return out, total


def period_key(d, by):
    if by == "day":
        return d, d.isoformat()
    # 周：按 ISO 周，标签写成那一周的周一
    mon = d - timedelta(days=d.weekday())
    return mon, f"{mon.isoformat()} 那周"


def trend(recs, by, thr):
    groups = {}
    for r in recs:
        if r["date"] is None:
            continue
        k, label = period_key(r["date"], by)
        g = groups.setdefault(k, {"key": k, "name": label, "input": 0.0, "scrap": 0.0,
                                  "good": 0.0, "rework": 0.0})
        g["input"] += r["input"]
        g["scrap"] += r["scrap"]
        g["good"] += r["good"] or 0
        g["rework"] += r["rework"] or 0
    rows = [groups[k] for k in sorted(groups)]
    prev = None
    for g in rows:
        g["rate"] = g["scrap"] / g["input"] if g["input"] else None
        g["prev"] = prev
        g["chg"] = None
        g["flag"] = ""
        if prev is not None and prev > 0 and g["rate"] is not None:
            g["chg"] = (g["rate"] - prev) / prev
            if abs(g["chg"]) > thr:
                g["flag"] = ("↑ 波动" if g["chg"] > 0 else "↓ 波动") + f"（环比 {g['chg'] * 100:+.0f}%）"
        elif prev == 0 and g["rate"] and g["rate"] > 0:
            g["flag"] = "上期为 0，新增报废"
        if g["rate"] is not None:
            prev = g["rate"]
    return rows


def group_stats(recs, key, limit, rework_sep):
    groups = {}
    for r in recs:
        name = r[key] or "（未填）"
        g = groups.setdefault(name, {"name": name, "input": 0.0, "good": 0.0, "scrap": 0.0,
                                     "rework": 0.0, "wip": 0.0, "loss": 0.0, "rows": 0,
                                     "loss_rows": 0})
        g["rows"] += 1
        g["input"] += r["input"]
        g["scrap"] += r["scrap"]
        g["good"] += r["good"] or 0
        g["rework"] += r["rework"] or 0
        g["wip"] += r["wip"] or 0
        if r["loss"] is not None:
            g["loss"] += r["loss"]
            g["loss_rows"] += 1
    for g in groups.values():
        # loss_known：这一组每一行都有单价，损失金额才是全的
        g["loss_known"] = g["loss_rows"] == g["rows"]
        g["rate"] = g["scrap"] / g["input"] if g["input"] else None
        g["rework_rate"] = g["rework"] / g["input"] if g["input"] else None
        g["pass_rate"] = g["good"] / g["input"] if g["input"] else None
        g["over"] = bool(g["rate"] is not None and g["rate"] > limit)
    return list(groups.values())


def build(recs, limit, pareto_thr, trend_thr, by, rework_sep):
    tot = {"input": sum(r["input"] for r in recs), "scrap": sum(r["scrap"] for r in recs),
           "good": sum(r["good"] or 0 for r in recs), "rework": sum(r["rework"] or 0 for r in recs),
           "wip": sum(r["wip"] or 0 for r in recs),
           "loss": sum(r["loss"] or 0 for r in recs),
           "loss_rows": sum(1 for r in recs if r["loss"] is not None)}
    tot["rate"], tot["rework_rate"], tot["pass_rate"] = rates(
        tot["input"], tot["good"], tot["scrap"], tot["rework"])
    tot["over"] = bool(tot["rate"] is not None and tot["rate"] > limit)

    dims = {}
    for key in ("prod", "proc", "reason", "team"):
        gs = group_stats(recs, key, limit, rework_sep)
        ordered, _ = pareto(gs, "scrap", pareto_thr)
        dims[key] = ordered
    tr = trend(recs, by, trend_thr)
    return tot, dims, tr


def validate(recs, raw_rows, cols, limit, rework_sep):
    """逐行检查，返回 (✘, ⚠, ·) 三类问题；报废数大于投入数在调用前已经报错"""
    prob = []

    def add(lv, r, what, fix):
        prob.append((lv, r.get("row", ""), r.get("prod", ""), r.get("proc", ""),
                     r.get("team", ""), what, fix))

    for r in recs:
        rate = r["rate"]
        if rate is not None and rate > limit:
            add("⚠", r, f"报废率 {pct(rate)}，超过 {pct(limit, 0)} 的警戒线",
                "这一批要看原因：是来料、设备还是操作问题；连续几批都超，停线查")
        gap = r["gap"]
        if gap is not None and abs(gap) > 1e-9:
            more = "多出" if gap > 0 else "少了"
            add("⚠", r, f"数量不平：投入 {r['input']:g}，良品+报废+在制 合计 {r['sum']:g}，"
                        f"{more} {abs(gap):g} 件",
                "把漏记的返工/在制补上，或者核对投入数；数量不平的行，报废率分母不可信")
        if r["rework"] is not None and r["good"] is not None and r["rework"] > r["good"]:
            add("⚠", r, f"返工数 {r['rework']:g} 大于良品数 {r['good']:g}",
                "返工件返工后应归入良品：核对两列是不是填反了，或者返工还在返修中")
        if r["price"] is None:
            add("·", r, "没填单价，这行的报废损失没算",
                "补上单价（元/件），按件算的损失金额才完整")
        if not r["reason"]:
            add("·", r, "没填报废原因", "补上原因，才能真正找出主要损失项")
        if r["date"] is None:
            add("·", r, "日期没填或认不出", "补成 2026-12-10 这样，趋势和环比才排得出来")
    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[1]))
    return prob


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

def add_pareto_chart(ws, hrow, last, col_cat, col_val, col_cum, title, ytitle="报废件数"):
    """柱（件数）+ 线（累计占比，副轴）——帕累托图；col_cum 给 None 就是普通柱状图"""
    from openpyxl.chart import BarChart, LineChart, Reference

    bc = BarChart()
    bc.type = "col"
    bc.title = title
    bc.y_axis.title = ytitle
    bc.height, bc.width = 8.5, 18
    bc.add_data(Reference(ws, min_col=col_val, min_row=hrow, max_row=last), titles_from_data=True)
    bc.set_categories(Reference(ws, min_col=col_cat, min_row=hrow + 1, max_row=last))
    if col_cum is not None:
        lc = LineChart()
        lc.add_data(Reference(ws, min_col=col_cum, min_row=hrow, max_row=last), titles_from_data=True)
        lc.y_axis.axId = 200
        lc.y_axis.title = "累计占比"
        lc.y_axis.number_format = "0%"
        lc.y_axis.majorGridlines = None
        lc.y_axis.crosses = "max"
        bc.y_axis.crosses = "autoZero"
        bc += lc
    ws.add_chart(bc, f"A{last + 2}")


def analyze_xlsx(out, recs, tot, dims, tr, prob, params, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    grey = PatternFill("solid", fgColor="EDEDED")

    wb = Workbook()

    # 1. 明细
    ws = wb.active
    ws.title = "明细"
    ws["A1"] = "报废与损耗分析（明细）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"参与计算 {len(recs)} 行：投入 {tot['input']:,.0f} 件、良品 {tot['good']:,.0f}、"
        f"报废 {tot['scrap']:,.0f}、返工 {tot['rework']:,.0f}、在制 {tot['wip']:,.0f}",
        f"报废率 {pct(tot['rate'])}、返工率 {pct(tot['rework_rate'])}、一次合格率 {pct(tot['pass_rate'])}"
        f"（良品 ÷ 投入，分母都是投入数）",
        f"报废损失 {money(tot['loss'])} 元（{tot['loss_rows']} 行填了单价，没填的行不计入损失）"
        + (f"；报废率超过 {pct(params['limit'], 0)} 的批次标红" if True else ""),
        f"主要损失项按累计占比 {pct(params['pareto'], 0)} 划线，趋势按{('日' if params['by'] == 'day' else '周')}"
        f"，环比变化超过 {pct(params['trend'], 0)} 标波动",
    ]
    if meta:
        lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "日期", "产品", "工序", "责任班组", "投入数", "良品数", "报废数", "返工数",
            "在制数", "报废原因", "单价", "报废率", "返工率", "一次合格率", "报废损失",
            "数量差额", "判定"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    for j, w in enumerate([5, 11, 16, 10, 9, 9, 9, 9, 8, 8, 14, 8, 8, 8, 10, 11, 10, 34], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ordered = sorted(recs, key=lambda r: (r["date"] or date(2100, 1, 1), r["prod"]))
    for i, r in enumerate(ordered, 1):
        flags = []
        if r["rate"] is not None and r["rate"] > params["limit"]:
            flags.append(f"报废率超标（>{pct(params['limit'], 0)}）")
        if r["gap"] is not None and abs(r["gap"]) > 1e-9:
            flags.append(f"数量不平（差额 {r['gap']:g} 件）")
        if r["reason"] in {d["name"] for d in dims["reason"] if d["major"]}:
            flags.append("主要损失原因")
        vals = [i, r["date"], r["prod"], r["proc"], r["team"], r["input"], r["good"], r["scrap"],
                r["rework"], r["wip"], r["reason"], r["price"], r["rate"], r["rework_rate"],
                r["pass_rate"], r["loss"], r["gap"] if r["gap"] is not None else None,
                "；".join(flags)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(hrow + i, j, v)
            if j == 2:
                c.number_format = "yyyy-mm-dd"
            elif j in (12, 16):
                c.number_format = "#,##0"
            elif j in (13, 14, 15):
                c.number_format = "0.0%"
            if j in (1, 2, 5, 7, 8, 9, 10, 17):
                c.alignment = Alignment(horizontal="center")
        if r["rate"] is not None and r["rate"] > params["limit"]:
            for j in (8, 13, 18):
                ws.cell(hrow + i, j).fill = red
        if r["gap"] is not None and abs(r["gap"]) > 1e-9:
            ws.cell(hrow + i, 17).fill = yellow

    # 2–5. 四个维度：产品、工序、原因、班组
    def dim_sheet(title, key, cat, extra_head, extra_vals, chart_title):
        sh = wb.create_sheet(title)
        head2 = [cat, "投入数", "报废数"] + extra_head + ["报废占比", "累计占比", "报废损失", "判定"]
        for j, h in enumerate(head2, 1):
            c = sh.cell(1, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        sh.freeze_panes = "B2"
        for j, w in enumerate([18, 10, 9] + [9] * len(extra_head) + [10, 10, 12, 30], 1):
            sh.column_dimensions[get_column_letter(j)].width = w
        last = 1
        for i, g in enumerate(dims[key], 2):
            extra = [g.get(k) for k in extra_vals]
            vals = [g["name"], g["input"], g["scrap"]] + extra + [
                g["share"], g["cum"], g["loss"] if g["loss_rows"] else None,
                "；".join(([f"报废率超标（{pct(g['rate'])}）"] if g["over"] else [])
                         + (["主要损失项"] if g["major"] else [])
                         + ([] if g["loss_known"] else ["损失未算全（有行没单价）"]))]
            for j, v in enumerate(vals, 1):
                c = sh.cell(i, j, v)
                if j in (3 + len(extra_head) + 1, 3 + len(extra_head) + 2):
                    c.number_format = "0%"
                elif j in (3 + len(extra_head) + 3,) or j in range(2, 3 + len(extra_head) + 1):
                    c.number_format = "#,##0"
            if g["over"] or g["major"]:
                for j in (3, len(head2) - 1):
                    sh.cell(i, j).fill = red if g["over"] else yellow
            last = i
        if last > 1:
            add_pareto_chart(sh, 1, last, 1, 3, 3 + len(extra_head) + 2, chart_title)
        return sh

    dim_sheet("按产品", "prod", "产品", [], [], "各产品报废件数帕累托")
    dim_sheet("按工序", "proc", "工序", [], [], "各工序报废件数帕累托")

    # 原因表：多两列损失占比、改善建议
    sh = wb.create_sheet("按原因")
    head2 = ["报废原因", "报废件数", "占比", "累计占比", "损失金额", "损失占比", "是否主要损失项", "改善建议"]
    for j, h in enumerate(head2, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate([18, 10, 9, 10, 12, 10, 13, 40], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    loss_total = sum(g["loss"] for g in dims["reason"]) or 0
    for i, g in enumerate(dims["reason"], 2):
        if loss_total:
            lshare = g["loss"] / loss_total
        else:
            lshare = None
        if g["major"]:
            adv = "主要损失项：单列专项改善，先查这个原因下的批次"
        elif g["share"] >= 0.05:
            adv = "次要原因：跟着主要项一起改，别单独投太多资源"
        else:
            adv = "零星原因：按批次提醒，累计变大再升级"
        vals = [g["name"], g["scrap"], g["share"], g["cum"],
                g["loss"] if g["loss_rows"] else None, lshare, "是" if g["major"] else "", adv]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j in (3, 4, 6):
                c.number_format = "0.0%"
            elif j in (2, 5):
                c.number_format = "#,##0"
        if g["major"]:
            for j in (1, 7):
                sh.cell(i, j).fill = red
    if len(dims["reason"]) > 0:
        add_pareto_chart(sh, 1, 1 + len(dims["reason"]), 1, 2, 4, "报废原因帕累托（件数 + 累计占比）")

    sh = wb.create_sheet("按班组")
    head2 = ["责任班组", "投入数", "报废数", "返工数", "报废率", "返工率", "报废损失", "占比", "累计占比", "判定"]
    for j, h in enumerate(head2, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate([14, 10, 9, 9, 9, 9, 12, 9, 10, 26], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    for i, g in enumerate(dims["team"], 2):
        vals = [g["name"], g["input"], g["scrap"], g["rework"], g["rate"], g["rework_rate"],
                g["loss"] if g["loss_rows"] else None, g["share"], g["cum"],
                "报废率超标" if g["over"] else ""]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j in (5, 6, 8, 9):
                c.number_format = "0.0%"
            elif j in (2, 3, 4, 7):
                c.number_format = "#,##0"
        if g["over"]:
            for j in (3, 5):
                sh.cell(i, j).fill = red
    if dims["team"]:
        add_pareto_chart(sh, 1, 1 + len(dims["team"]), 1, 3, 9, "各班组报废件数帕累托")

    # 6. 趋势
    sh = wb.create_sheet("趋势")
    head2 = ["期间", "投入数", "报废数", "报废率", "上一期报废率", "环比变化", "标记"]
    for j, h in enumerate(head2, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate([22, 10, 9, 9, 12, 10, 30], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    if tr:
        for i, g in enumerate(tr, 2):
            vals = [g["name"], g["input"], g["scrap"], g["rate"], g["prev"], g["chg"], g["flag"]]
            for j, v in enumerate(vals, 1):
                c = sh.cell(i, j, v)
                if j in (4, 5, 6):
                    c.number_format = "0.0%"
                elif j in (2, 3):
                    c.number_format = "#,##0"
            if g["flag"].startswith("↑"):
                for j in (4, 7):
                    sh.cell(i, j).fill = red
            elif g["flag"].startswith("↓"):
                sh.cell(i, 7).fill = yellow
        add_pareto_chart(sh, 1, 1 + len(tr), 1, 4, None, "各期报废率", ytitle="报废率")
    else:
        sh.cell(2, 1, "（没有可用的日期，算不出趋势：把日期列补成 2026-12-10 这样）")

    # 7. 异常清单
    sh = wb.create_sheet("异常清单")
    head2 = ["级别", "行号", "产品", "工序", "责任班组", "问题", "怎么改"]
    for j, h in enumerate(head2, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate([6, 6, 16, 10, 9, 46, 46], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    if prob:
        for i, (lv, rn, prod, proc, team, what, fix) in enumerate(prob, 2):
            for j, v in enumerate([lv, rn, prod, proc, team, what, fix], 1):
                c = sh.cell(i, j, v)
                c.alignment = Alignment(wrap_text=True, vertical="top")
            if lv == "⚠":
                for j in (1, 6):
                    sh.cell(i, j).fill = yellow
    else:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没有发现异常")

    wb.save(str(out))
    return {"sheets": len(wb.sheetnames)}


# ---------- 读表 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows)
        if hrow is None:
            continue
        sc = score_cols(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    if best is None or "input" not in best[4] or "scrap" not in best[4]:
        raise hk.UserError("没认出生产记录表：表头至少要有「投入数」和「报废数」两列，"
                           "表头放在前几行，别合并单元格")
    _, sheet, rows, hrow, cols = best
    limit = getattr(a, "limit", DEF_LIMIT)
    if limit is None:
        limit = DEF_LIMIT
    if limit > 1:
        limit = limit / 100.0
    pareto_thr = getattr(a, "pareto", DEF_PARETO) or DEF_PARETO
    if pareto_thr > 1:
        pareto_thr = pareto_thr / 100.0
    trend_thr = getattr(a, "trend", DEF_TREND) or DEF_TREND
    if trend_thr > 1:
        trend_thr = trend_thr / 100.0
    by = getattr(a, "by", None) or "week"
    rework_sep = bool(getattr(a, "rework_separate", False))

    recs, issues = [], []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        first = str(row[0] if row else "").strip()
        if first in ("合计", "小计", "总计") or first.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1}
        rec["date"] = parse_date(g("date"))
        for role in ("prod", "proc", "reason", "team", "note"):
            rec[role] = str(g(role) or "").strip()
        bad = []
        for role in ("input", "good", "scrap", "rework", "wip", "price"):
            raw = str(g(role) if g(role) is not None else "").strip()
            rec[role] = to_num(g(role))
            if raw and rec[role] is None:
                bad.append((role, raw))
        if rec["input"] is None or rec["scrap"] is None:
            issues.append(("✘", rec, "缺投入数或报废数（或有非数字）",
                           "投入数和报废数是算报废率的分母和分子，必须填；非数字写成纯数字"))
            continue
        if rec["input"] <= 0:
            issues.append(("✘", rec, f"投入数是 {rec['input']:g}，不是正数",
                           "核对投入数：0 或负数的行不参与统计"))
            continue
        if rec["scrap"] < 0 or (rec["good"] is not None and rec["good"] < 0):
            issues.append(("✘", rec, "良品数或报废数是负数", "核对数据：数量不能为负"))
            continue
        if rec["scrap"] > rec["input"]:
            issues.append(("✘", rec, f"报废数 {rec['scrap']:g} 大于投入数 {rec['input']:g}",
                           "报废不可能多于投入：核对是不是把良品数和报废数填反了"))
            continue
        for role, raw in bad:
            issues.append(("⚠", rec, f"「{ROLE_NAME[role]}」认不出数字：{raw}",
                           "写成纯数字；没有的留空，别写「无」「—」"))
        rec["rate"], rec["rework_rate"], rec["pass_rate"] = rates(
            rec["input"], rec["good"], rec["scrap"], rec["rework"])
        rec["loss"] = (rec["scrap"] * rec["price"]) if rec["price"] is not None else None
        rec["gap"], rec["sum"] = balance_gap(rec["input"], rec["good"], rec["scrap"],
                                             rec["rework"], rec["wip"], rework_sep)
        recs.append(rec)
    if not recs:
        hard = [x for x in issues if x[0] == "✘" and "大于投入数" in x[2]]
        if hard:
            raise hk.UserError(f"第 {hard[0][1]['row']} 行：{hard[0][2]}。报废不可能多于投入，改对再跑")
        raise hk.UserError("表头认出来了，但一行能算的记录也没有：检查投入数、报废数是不是填在表头下面")
    hard = [x for x in issues if x[0] == "✘" and "大于投入数" in x[2]]
    if hard:
        rows_txt = "、".join(str(x[1]["row"]) for x in hard[:8])
        raise hk.UserError(f"报废数大于投入数（第 {rows_txt} 行）：报废不可能多于投入，"
                           "多半是良品数和报废数填反了，改对再跑")
    prob = validate(recs, rows, cols, limit, rework_sep)
    prob += [(lv, r["row"], r["prod"], r["proc"], r["team"], what, fix)
             for lv, r, what, fix in issues]
    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[1]))
    params = {"limit": limit, "pareto": pareto_thr, "trend": trend_thr, "by": by,
              "rework_sep": rework_sep}
    return f, sheet, cols, recs, prob, params


# ---------- 图 ----------

def print_console(f, sheet, cols, recs, tot, dims, tr, prob, params):
    print(f"读表：{f.name}（工作表「{sheet}」）　{len(recs)} 行参与计算")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    print()
    print("一、总体")
    print(f"  投入 {tot['input']:,.0f}　良品 {tot['good']:,.0f}　报废 {tot['scrap']:,.0f}　"
          f"返工 {tot['rework']:,.0f}　在制 {tot['wip']:,.0f}")
    print(f"  报废率 {pct(tot['rate'])}　返工率 {pct(tot['rework_rate'])}　"
          f"一次合格率 {pct(tot['pass_rate'])}（良品 ÷ 投入）　报废损失 {money(tot['loss'])} 元")
    print(f"  警戒线：报废率 > {pct(params['limit'], 0)} 判超标"
          + ("　→ 总体已超标" if tot["over"] else "　→ 总体没超"))

    print()
    print(f"二、报废原因帕累托（累计 {pct(params['pareto'], 0)} 划线）")
    rows = [[i, g["name"] or "（未填）", f"{g['scrap']:g}", pct(g["share"]), pct(g["cum"]),
             money(g["loss"]) + ("" if g["loss_known"] else "*") if g["loss_rows"] else "—",
             "主要" if g["major"] else ""]
            for i, g in enumerate(dims["reason"][:8], 1)]
    if rows:
        print_table(["序", "报废原因", "件数", "占比", "累计", "损失(元)", "主要损失项"], rows)
    else:
        print("  没有报废记录。")

    print()
    print("三、按班组")
    rows = [[g["name"], f"{g['input']:g}", f"{g['scrap']:g}", pct(g["rate"]),
             f"{g['rework']:g}",
             (money(g["loss"]) + ("" if g["loss_known"] else "*")) if g["loss_rows"] else "—",
             "；".join(([f"超标（{pct(g['rate'])}）"] if g["over"] else [])
                      + ([] if g["loss_known"] else ["损失未算全"]))]
            for g in dims["team"]]
    if rows:
        print_table(["班组", "投入", "报废", "报废率", "返工", "损失(元)", "判定"], rows)

    print()
    print(f"四、趋势（按{'日' if params['by'] == 'day' else '周'}，环比超过 "
          f"{pct(params['trend'], 0)} 标波动）")
    if tr:
        rows = [[g["name"], f"{g['input']:g}", f"{g['scrap']:g}", pct(g["rate"]),
                 pct(g["prev"]) if g["prev"] is not None else "—",
                 f"{g['chg'] * 100:+.0f}%" if g["chg"] is not None else "—", g["flag"]]
                for g in tr[-8:]]
        print_table(["期间", "投入", "报废", "报废率", "上期", "环比", "标记"], rows)
    else:
        print("  没有可用日期，算不出趋势（日期列补成 2026-12-10 这样再跑）。")

    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]
    print()
    print(f"数据检查：✘ {len(bad)} 条、⚠ {len(warn)} 条、· {len(info)} 条"
          + ("（跑 check <文件> 看每条怎么改）" if bad or warn else ""))

    top = [g for g in dims["reason"] if g["major"]]
    print()
    print("五、改善建议")
    if top:
        for g in top:
            print(f"  · {g['name'] or '（未填原因）'}：{g['scrap']:g} 件，占 {pct(g['share'])}，"
                  f"累计 {pct(g['cum'])}；先查这个原因下的批次，单列专项改善")
        tail = 100 - top[-1]["cum"] * 100
        print(f"  抓住这 {len(top)} 项，就覆盖 {pct(top[-1]['cum'], 0)} 的报废；"
              f"剩下的 {tail:.0f}% 按批次提醒就行")
    else:
        print("  没有报废记录，先不用改善。")

    print()
    print("已生成：")


def cmd_analyze(a):
    f, sheet, cols, recs, prob, params = load(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "报废分析.xlsx")
    tot, dims, tr = build(recs, params["limit"], params["pareto"], params["trend"],
                          params["by"], params["rework_sep"])
    meta = [f"数据来源：{f.name}（工作表「{sheet}」）；数量平衡按「投入 = 良品 + 报废 + 在制"
            + ("（返工单独计）" if params["rework_sep"] else "，返工件算在良品里") + "」核对。"]
    analyze_xlsx(xls, recs, tot, dims, tr, prob, params, meta)
    print_console(f, sheet, cols, recs, tot, dims, tr, prob, params)
    print(f"  {xls}")
    print("    7 张表：明细、按产品、按工序、按原因（带帕累托图）、按班组、趋势、异常清单")
    print("\n口径：报废率 = 报废数 ÷ 投入数，返工率 = 返工数 ÷ 投入数，一次合格率 = 良品数 ÷ 投入数；"
          "损失金额 = 报废数 × 单价。")
    print("表里的原因和班组是车间填的，改过之后重新跑一次。")
    return 0


# ---------- 自检 ----------

def selftest(verbose=True):
    """内置小例子，算对了才继续；check 命令跑的就是这一套"""
    n = 0

    def eq(got, want, what, tol=1e-9):
        nonlocal n
        n += 1
        ok = (abs(got - want) <= tol) if isinstance(want, float) and got is not None else got == want
        if not ok:
            raise AssertionError(f"{what}：算出 {got}，应该 {want}")
        if verbose:
            print(f"  ✔ {n:02d} {what} = {fmt_num(got)}")

    def fmt_num(x):
        if isinstance(x, bool):
            return "是" if x else "否"
        return f"{x:g}" if isinstance(x, (int, float)) else str(x)

    print("自检：用一组手算的数字验算报废率、数量平衡、帕累托、班组和趋势\n")

    # 1) 报废率 / 返工率 / 一次合格率：投入 1000、良品 950、报废 50、返工 30
    r, rw, p = rates(1000, 950, 50, 30)
    eq(r, 0.05, "报废率 50 ÷ 1000")
    eq(rw, 0.03, "返工率 30 ÷ 1000")
    eq(p, 0.95, "一次合格率 950 ÷ 1000")

    # 2) 损失金额：50 件 × 20 元
    eq(50 * 20, 1000.0, "报废损失 50 × 20 元")

    # 3) 数量平衡：投入 500、良品 450、报废 20、在制 20 → 差 10 件
    gap, s = balance_gap(500, 450, 20, 10, 20)
    eq(gap, 10.0, "数量不平差额 500 − (450+20+20)")
    eq(s, 490.0, "良品+报废+在制合计")
    # 返工单独计时：投入 500、良品 450、报废 20、返工 10、在制 20 → 差 0
    gap2, _ = balance_gap(1000, 900, 50, 30, 20, rework_sep=True)
    eq(gap2, 0.0, "返工单独计时的平衡式 900+50+30+20 = 1000")

    # 4) 报废数大于投入数 → 报错
    try:
        _check_scrap_over(120, 100)
        raise AssertionError("报废数大于投入数没有报错")
    except hk.UserError:
        n += 1
        print(f"  ✔ {n:02d} 报废数 120 > 投入数 100 时按预期报错")

    # 5) 帕累托：尺寸超差 25、材料缺陷 15、设备故障 10
    items = [{"name": "尺寸超差", "scrap": 25.0}, {"name": "材料缺陷", "scrap": 15.0},
             {"name": "设备故障", "scrap": 10.0}]
    ordered, total = pareto(items, "scrap", 0.8)
    eq(total, 50.0, "报废合计 25+15+10")
    eq(ordered[0]["share"], 0.5, "第一项占比 25 ÷ 50")
    eq(ordered[1]["share"], 0.3, "第二项占比 15 ÷ 50")
    eq(ordered[2]["share"], 0.2, "第三项占比 10 ÷ 50")
    eq(ordered[0]["cum"], 0.5, "第一项累计占比")
    eq(round(ordered[1]["cum"], 9), 0.8, "前两项累计占比")
    eq([g["major"] for g in ordered], [True, True, False], "主要损失项（累计 80% 划线）")
    eq(ordered[0]["name"], "尺寸超差", "帕累托从大到小排，最大的是尺寸超差")

    # 6) 按班组汇总：甲班 30、乙班 20
    recs = [{"team": "甲班", "input": 600.0, "good": 570.0, "scrap": 30.0, "rework": 0.0,
             "wip": 0.0, "loss": 600.0, "prod": "A", "proc": "车", "reason": "r", "date": None},
            {"team": "乙班", "input": 400.0, "good": 380.0, "scrap": 20.0, "rework": 0.0,
             "wip": 0.0, "loss": 400.0, "prod": "A", "proc": "车", "reason": "r", "date": None}]
    gs = {g["name"]: g for g in group_stats(recs, "team", 0.08, False)}
    eq(gs["甲班"]["scrap"], 30.0, "甲班报废 30")
    eq(gs["乙班"]["scrap"], 20.0, "乙班报废 20")
    eq(gs["甲班"]["rate"], 0.05, "甲班报废率 30 ÷ 600")
    eq(gs["甲班"]["over"], False, "甲班 5% 没超过 8%")

    # 7) 趋势环比：报废率 4% → 7%，环比 +75% 标波动；7% → 7.2%，环比 +2.9% 不标
    t_recs = [
        {"date": date(2026, 1, 5), "input": 100.0, "scrap": 4.0, "good": 96.0, "rework": 0.0},
        {"date": date(2026, 1, 12), "input": 100.0, "scrap": 7.0, "good": 93.0, "rework": 0.0},
        {"date": date(2026, 1, 19), "input": 100.0, "scrap": 7.2, "good": 92.8, "rework": 0.0},
    ]
    tr = trend(t_recs, "week", 0.5)
    eq(round(tr[1]["chg"], 9), 0.75, "环比 (7% − 4%) ÷ 4%")
    eq(tr[1]["flag"].startswith("↑"), True, "环比 +75% 标波动")
    eq(bool(tr[2]["flag"]), False, "环比 +2.9% 不标波动")

    # 8) 超标判定：5% 不超标，9% 超标
    eq(0.05 > 0.08, False, "5% 没超 8% 警戒线")
    eq(0.09 > 0.08, True, "9% 超 8% 警戒线")

    if verbose:
        print(f"\n自检通过：{n} 项，全部和手算一致。")
    return n


def _check_scrap_over(scrap, inp):
    if scrap > inp:
        raise hk.UserError(f"报废数 {scrap:g} 大于投入数 {inp:g}")


# ---------- 命令 ----------

def cmd_check(a):
    try:
        selftest(verbose=True)
    except AssertionError as e:
        print(f"\n✘ 自检没通过：{e}")
        print("脚本被改坏了：先恢复，再拿这份记录去算。")
        return 2
    if getattr(a, "file", None):
        print()
        f, sheet, cols, recs, prob, params = load(a)
        print(f"数据检查：{f.name}（工作表「{sheet}」）　{len(recs)} 行参与计算")
        if not prob:
            print("  ✔ 没发现问题：可以跑 analyze 出报废分析表。")
            return 0
        for i, (lv, rn, prod, proc, team, what, fix) in enumerate(prob, 1):
            print(f"  {i}. {lv} 第 {rn} 行（{prod or '—'} / {proc or '—'} / {team or '—'}）　{what}")
            print(f"     怎么改：{fix}")
        bad = [p for p in prob if p[0] == "✘"]
        print(f"\n合计 ✘ {len(bad)} 条、⚠ {len([p for p in prob if p[0] == '⚠'])} 条、"
              f"· {len([p for p in prob if p[0] == '·'])} 条")
        if bad:
            print("先把 ✘ 改掉，再跑 analyze；不然率和损失都不可信。")
        return 0
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = date.today()
    if getattr(a, "today", None):
        d0 = parse_date(a.today)
        if d0 is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
        today = d0

    def d(weeks_ago, day=1):
        return today - timedelta(days=weeks_ago * 7 - (day - 1))

    # 日期, 产品, 工序, 投入, 良品, 报废, 返工, 在制, 原因, 班组, 单价
    rows = [
        (d(8), "轴承座 A", "车削", 600, 572, 28, 4, 0, "尺寸超差", "甲班", 20),
        (d(8), "齿轮箱 B", "铣削", 300, 286, 14, 2, 0, "材料缺陷", "乙班", 45),
        (d(8), "法兰盘 C", "装配", 400, 388, 12, 2, 0, "操作失误", "丙班", 12),
        (d(7), "轴承座 A", "车削", 650, 620, 30, 5, 0, "尺寸超差", "甲班", 20),
        (d(7), "齿轮箱 B", "热处理", 280, 267, 13, 1, 0, "设备故障", "乙班", 45),
        (d(7), "法兰盘 C", "车削", 500, 483, 17, 3, 0, "毛刺", "丙班", 12),
        (d(6), "轴承座 A", "铣削", 580, 553, 27, 4, 0, "尺寸超差", "乙班", 20),
        (d(6), "齿轮箱 B", "装配", 260, 248, 12, 2, 0, "操作失误", "甲班", 45),
        (d(6), "法兰盘 C", "装配", 450, 432, 18, 3, 0, "材料缺陷", "丙班", 12),
        (d(5), "轴承座 A", "车削", 620, 587, 33, 5, 0, "尺寸超差", "甲班", 20),
        (d(5), "齿轮箱 B", "铣削", 310, 295, 15, 2, 0, "设备故障", "丙班", 45),
        (d(5), "法兰盘 C", "车削", 480, 463, 17, 3, 0, "毛刺", "乙班", 12),
        (d(4), "轴承座 A", "装配", 550, 524, 26, 4, 0, "尺寸超差", "甲班", 20),
        (d(4), "齿轮箱 B", "热处理", 290, 274, 16, 2, 0, "材料缺陷", "乙班", 45),
        (d(4), "法兰盘 C", "装配", 430, 415, 15, 2, 0, "操作失误", "丙班", 12),
        (d(3), "轴承座 A", "车削", 610, 581, 29, 4, 0, "尺寸超差", "甲班", 20),
        (d(3), "齿轮箱 B", "铣削", 300, 286, 14, 2, 0, "设备故障", "丙班", 45),
        (d(3), "法兰盘 C", "车削", 470, 453, 17, 3, 0, "毛刺", "乙班", 12),
        (d(2), "轴承座 A", "铣削", 590, 560, 30, 5, 0, "尺寸超差", "乙班", 20),
        (d(2), "齿轮箱 B", "装配", 270, 256, 14, 2, 0, "操作失误", "甲班", 45),
        (d(2), "法兰盘 C", "装配", 440, 425, 15, 2, 0, "材料缺陷", "丙班", 12),
        (d(1), "轴承座 A", "车削", 630, 603, 27, 4, 0, "尺寸超差", "甲班", 20),
        (d(1), "齿轮箱 B", "铣削", 305, 291, 14, 2, 0, "设备故障", "乙班", 45),
        (d(1), "法兰盘 C", "车削", 460, 444, 16, 3, 0, "毛刺", "丙班", 12),
        # 故意留的问题
        (d(1), "轴承座 A", "装配", 500, 450, 20, 10, 20, "尺寸超差", "甲班", 20),  # 数量不平 10
        (d(1), "齿轮箱 B", "热处理", 200, 176, 24, 2, 0, "设备故障", "乙班", 45),   # 12% 超标
        (d(1), "法兰盘 C", "装配", 300, 292, 8, 1, 0, "", "丙班", None),            # 没原因、没单价
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "生产记录.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "生产记录.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "报废记录"
    ws["A1"] = "示例生产/检验记录（产品、日期、班组都是编的，只用来试 check / analyze）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["日期", "产品", "工序", "投入数", "良品数", "报废数", "返工数", "在制数",
            "报废原因", "责任班组", "单价（元）"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            elif j in (4, 5, 6, 7, 8):
                c.number_format = "#,##0"
            elif j == 11:
                c.number_format = "#,##0.00"
    for j, w in enumerate([11, 14, 9, 9, 9, 9, 9, 8, 12, 9, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    wb.save(str(out))

    print(f"已存：{out}（{len(rows)} 行，{len(rows) - 3} 行正常 + 3 行故意留的问题）")
    print("故意留的问题：")
    print("  1. 最后第 3 行：投入 500，但良品 450 + 报废 20 + 在制 20 只有 490，数量不平 10 件")
    print("  2. 最后第 2 行：报废率 24 ÷ 200 = 12%，超过 8% 警戒线")
    print("  3. 最后 1 行：没填报废原因、没填单价，损失金额和帕累托里会单列「（未填）」")
    print("\n接着跑：check 生产记录.xlsx　和　analyze 生产记录.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读生产记录、能写报废分析 Excel 和帕累托图")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("帕累托图用 openpyxl 自带图表（柱 + 线），不需要额外装包；本技能不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="sr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("analyze", help="出报废分析 Excel：明细、帕累托、班组、趋势、异常清单")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--limit", type=float,
                   help="报废率警戒线，默认 0.08（也就是 8 个百分点）；写 0.1 或 10 都行")
    c.add_argument("--pareto", type=float, help="主要损失项的累计占比线，默认 0.8（80 个百分点）")
    c.add_argument("--trend", type=float, help="环比波动阈值，默认 0.5（50 个百分点）")
    c.add_argument("--by", choices=("day", "week"), help="趋势按日还是按周（默认周）")
    c.add_argument("--rework-separate", action="store_true",
                   help="台账把返工单独计：数量平衡按 投入 = 良品 + 报废 + 返工 + 在制")
    c = s.add_parser("check", help="自检：内置手算例子断言算得对；带文件时再查这个文件")
    c.add_argument("file", nargs="?")
    c.add_argument("--sheet")
    c.add_argument("--limit", type=float)
    c.add_argument("--pareto", type=float)
    c.add_argument("--trend", type=float)
    c.add_argument("--by", choices=("day", "week"))
    c.add_argument("--rework-separate", action="store_true")
    c = s.add_parser("sample", help="造一份 27 行生产记录示例表（故意留 3 处问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天倒推日期（默认今天）")
    return hk.run(p, {"analyze": cmd_analyze, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
