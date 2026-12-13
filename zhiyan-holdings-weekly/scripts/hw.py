"""持仓周报：把个人投资者的持仓表算成一份看得懂的周报——市值、成本、浮动盈亏、盈亏率、
本周涨跌、仓位占比、行业分布、集中度（前三大、HHI）、本周交易汇总（买入/卖出/换手），
按 6 条规则只提示不预测，出 Excel 多页和 Word 周报。全部本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("口径：市值、盈亏都按表里的「现价」算，不含手续费、印花税、分红和送转；本周对比用「上周价」，"
            "行业上周占比按本周数量 × 上周价估算，没考虑本周调仓。这里只整理数据、只做提示，"
            "不预测涨跌，不构成投资建议。")

P_IND = 0.40      # 单一行业占比上限
P_ONE = 0.25      # 单只占比上限
L_LOSS = -0.20    # 亏损提醒线
P_TURN = 0.30     # 本周换手上限
N_MIN, N_MAX = 5, 30
SHIFT_PP = 10.0   # 行业占比一周变化（百分点）
CAP = 1e9         # 单个数字超过 10 亿基本是单位写错了

ALIAS_HOLD = {
    "code": ("代码", "股票代码", "基金代码", "证券代码", "标的代码", "股票编号"),
    "name": ("名称", "股票名称", "基金名称", "证券名称", "标的名称"),
    "industry": ("行业", "板块", "所属行业", "行业板块", "所属板块"),
    "qty": ("持仓数量", "数量", "持股数", "持股数量", "份额", "持仓份额", "股数"),
    "cost": ("成本价", "成本", "成本单价", "持仓成本价", "持仓成本", "买入均价"),
    "price": ("现价", "最新价", "最新价格", "市价"),
    "prev": ("上周价", "上周价格", "上周收盘", "上周末价", "上周收盘价", "上周末收盘"),
    "mv": ("市值", "持仓市值", "参考市值"),
    "weight": ("仓位占比", "仓位", "占比", "权重"),
}

ALIAS_TRADE = {
    "date": ("交易日期", "日期", "成交日期", "时间"),
    "code": ("代码", "股票代码", "基金代码", "证券代码"),
    "name": ("名称", "股票名称", "基金名称", "证券名称"),
    "side": ("方向", "买卖", "交易方向", "类型", "操作", "业务名称"),
    "qty": ("数量", "成交数量", "成交股数", "份额"),
    "price": ("价格", "成交价", "成交价格", "委托价"),
    "amount": ("金额", "成交金额", "发生金额", "成交额"),
}


class BadNum(Exception):
    pass


# ---------- 数字和格式 ----------

def parse_num(v):
    """数字容错：1,200 / 1.2万 / 12.5万元 / 1.2亿 / ¥6.20 / 1.2万股 都能认。"""
    if v is None:
        return None
    if isinstance(v, bool):
        raise BadNum(str(v))
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    if s == "":
        return None
    s = s.replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    s = s.replace("¥", "").replace("￥", "").replace("$", "")
    s = re.sub(r"(元|股|份|手)$", "", s)
    if s.endswith("%"):
        raise BadNum(str(v))
    mult = 1.0
    if s.endswith("万"):
        mult, s = 1e4, s[:-1]
    elif s.endswith("亿"):
        mult, s = 1e8, s[:-1]
    if s.startswith("+"):
        s = s[1:]
    if s.startswith("−") or s.startswith("－"):
        s = "-" + s[1:]
    try:
        x = float(s)
    except ValueError:
        raise BadNum(str(v))
    return x * mult


def fmt(x, nd=0):
    try:
        if x is None:
            return "—"
        return f"{float(x):,.{nd}f}"
    except (TypeError, ValueError):
        return str(x)


def pct(x, nd=2):
    if x is None:
        return "—"
    return f"{x * 100:,.{nd}f}%"


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    gap = max(0, n - dw(s))
    return (" " * gap + s) if right else (s + " " * gap)


def head_row(cols, widths):
    print("  ".join(pad(c, w) for c, w in zip(cols, widths)))
    print("  ".join("-" * w for w in widths))


def row_out(cells, widths, rights):
    print("  ".join(pad(c, w, r) for c, w, r in zip(cells, widths, rights)))


def hhi(weights):
    """赫芬达尔指数：Σ 占比² × 10000，0–10000。"""
    return sum(w * w for w in weights) * 10000.0


def top_share(weights, n=3):
    return sum(sorted(weights, reverse=True)[:n])


def hhi_label(v):
    if v < 1500:
        return "分散"
    if v <= 2500:
        return "中等集中"
    return "集中"


def _norm_head(s):
    t = str(s or "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t)


def _text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _code(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _blank(v):
    return v is None or str(v).strip() == ""


def open_xlsx(p):
    f = hk.need_file(p)
    if f.suffix.lower() != ".xlsx":
        raise hk.UserError(f"{f.name} 不是 .xlsx：这个技能只读 Excel。用 Excel/WPS 打开后"
                           f"「另存为」.xlsx 再来；CSV 直接另存成 xlsx 就行。")
    return f


def _read_wb(f):
    from openpyxl import load_workbook
    try:
        return load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx")


# ---------- 读表 ----------

def _scan_header(wb, alias, ok):
    """在前 15 行里找工作表、表头行、列位置。ok(hit) 判断这一行算不算表头。"""
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(max_row=15, values_only=True)]
        for i, r in enumerate(rows):
            cells = [_norm_head(c) for c in r]
            hit = {}
            for key, names in alias.items():
                for j, c in enumerate(cells):
                    if c and (c in names or any(c.startswith(n) for n in names)):
                        hit.setdefault(key, j)
                        break
            if ok(hit):
                return ws, i, hit, cells
    return None


def read_holdings(f):
    """读持仓表，返回 (rows, meta)。每行带 fatal（不能算）和 notes（提醒）。"""
    wb = _read_wb(f)
    found = _scan_header(wb, ALIAS_HOLD,
                         lambda h: "code" in h and "qty" in h and ("price" in h or "mv" in h))
    if not found:
        ws = wb.worksheets[0]
        first = next(([_text(c) for c in r] for r in ws.iter_rows(max_row=6, values_only=True)
                      if any(not _blank(c) for c in r)), [])
        wb.close()
        raise hk.UserError(
            f"{f.name} 里没认出表头：至少要有一行同时包含「代码」「持仓数量」「现价」（或市值）。\n"
            f"现在读到的是：{' | '.join(x for x in first if x)}。\n"
            f"表头写「代码、名称、行业、持仓数量、成本价、现价、上周价」就行，括号里的单位会忽略。")
    ws, hrow, hit, cells = found

    rows = []
    for ri, r in enumerate(ws.iter_rows(min_row=hrow + 2, values_only=True), start=hrow + 2):
        if not any(not _blank(v) for v in r):
            continue

        def raw(k):
            j = hit.get(k)
            return r[j] if j is not None and j < len(r) else None

        bad = []

        def num(k, label):
            v = raw(k)
            try:
                return parse_num(v)
            except BadNum:
                bad.append(f"「{label}」写的是「{_text(v)}」，不是数字")
                return None

        code = _code(raw("code"))
        name = _text(raw("name"))
        industry = _text(raw("industry")) or "未分类"
        qty = num("qty", "持仓数量")
        cost = num("cost", "成本价")
        price = num("price", "现价")
        prev = num("prev", "上周价")
        mv_in = num("mv", "市值")

        fatal = list(bad)
        notes = []

        if not code:
            fatal.append("没有代码")
        if _blank(raw("qty")) and qty is None:
            fatal.append("没填持仓数量")
        if qty is not None and qty > CAP:
            fatal.append(f"持仓数量 {fmt(qty)} 超过 10 亿，像是单位写错")
        if price is None and mv_in is None and _blank(raw("price")):
            fatal.append("没有现价，也没有市值")
        if price is not None and price > CAP:
            fatal.append(f"现价 {fmt(price, 2)} 超过 10 亿，像是单位写错")
        if qty and qty > 0 and price is None and mv_in is not None:
            price = mv_in / qty

        if cost is not None and cost > CAP:
            fatal.append(f"成本价 {fmt(cost, 2)} 超过 10 亿，像是单位写错")
        if price is not None and price <= 0:
            fatal.append(f"现价 {fmt(price, 2)} 不是正数")
        if qty is not None and qty <= 0:
            fatal.append(f"持仓数量 {fmt(qty)} 不是正数")
        if cost is not None and cost < 0:
            fatal.append(f"成本价 {fmt(cost, 2)} 是负数")
        if cost is not None and price is not None and price > 0 and cost > price * 10:
            notes.append(f"成本价 {fmt(cost, 2)} 是现价 {fmt(price, 2)} 的 {cost / price:.1f} 倍，"
                         f"疑似小数点错（是不是 {fmt(cost / 10, 2)}？）")

        row = {
            "row": ri, "code": code, "name": name or code, "industry": industry,
            "qty": qty, "cost": cost, "price": price, "prev": prev,
            "mv_in": mv_in, "fatal": fatal, "notes": notes,
        }
        row["mv"] = price * qty if price is not None and qty is not None else None
        rows.append(row)

    wb.close()
    if not rows:
        raise hk.UserError(f"{f.name} 表头下面没有数据行：把持仓一行一行填上再来（可以先用 sample 看格式）")

    groups = {}
    for r in rows:
        if r["code"]:
            groups.setdefault(r["code"], []).append(r)
    for code, rs in groups.items():
        if len(rs) > 1:
            for r in rs:
                r["notes"].append(f"同一代码出现 {len(rs)} 行，report 会合并计算（数量相加、成本价按数量加权）")

    # 同一代码两行的现价/行业不一致时提醒
    for code, rs in groups.items():
        if len(rs) < 2:
            continue
        prices = {round(x["price"], 4) for x in rs if x["price"] is not None}
        if len(prices) > 1:
            for r in rs:
                r["notes"].append("同一代码几行的现价不一致，合并时按数量加权")
        inds = {x["industry"] for x in rs if x["industry"] and x["industry"] != "未分类"}
        if len(inds) > 1:
            for r in rs:
                r["notes"].append(f"同一代码几行的行业不一致（{'、'.join(sorted(inds))}），合并时按第一行")

    meta = {"weight_col": "weight" in hit, "industry_col": "industry" in hit,
            "cost_col": "cost" in hit, "prev_col": "prev" in hit, "headers": cells}
    return rows, meta


def read_trades(f):
    """读交易表，返回 (trades, notes)。方向认买入/卖出。"""
    wb = _read_wb(f)
    found = _scan_header(wb, ALIAS_TRADE,
                         lambda h: "side" in h and ("amount" in h or ("qty" in h and "price" in h)))
    if not found:
        ws = wb.worksheets[0]
        first = next(([_text(c) for c in r] for r in ws.iter_rows(max_row=6, values_only=True)
                      if any(not _blank(c) for c in r)), [])
        wb.close()
        raise hk.UserError(
            f"{f.name} 里没认出表头：至少要有一行同时包含「方向」和「金额」（或「数量」「价格」）。\n"
            f"现在读到的是：{' | '.join(x for x in first if x)}。")
    ws, hrow, hit, _ = found

    trades, notes = [], []
    for ri, r in enumerate(ws.iter_rows(min_row=hrow + 2, values_only=True), start=hrow + 2):
        if not any(not _blank(v) for v in r):
            continue

        def raw(k):
            j = hit.get(k)
            return r[j] if j is not None and j < len(r) else None

        side_raw = _text(raw("side"))
        if not side_raw:
            continue
        side = _side(side_raw)
        if side is None:
            notes.append(f"第 {ri} 行方向「{side_raw}」认不出来（只认买入/卖出），没算进汇总")
            continue
        try:
            qty = parse_num(raw("qty"))
            price = parse_num(raw("price"))
            amount = parse_num(raw("amount"))
        except BadNum as ex:
            notes.append(f"第 {ri} 行的「{ex}」不是数字，没算进汇总")
            continue
        if amount is None:
            amount = qty * price if qty is not None and price is not None else None
        if amount is None:
            notes.append(f"第 {ri} 行既没有金额，也没有数量和价格，没算进汇总")
            continue
        trades.append({
            "row": ri, "date": _text(raw("date")), "code": _code(raw("code")),
            "name": _text(raw("name")), "side": side, "qty": qty, "price": price,
            "amount": abs(amount),
        })
    wb.close()
    return trades, notes


def _side(s):
    t = str(s or "")
    if any(k in t for k in ("买入", "买", "申购", "认购", "转入")):
        return "买入"
    if any(k in t for k in ("卖出", "卖", "赎回", "转出")):
        return "卖出"
    return None


def _stem_key(stem):
    """持仓示例.xlsx 和 交易示例.xlsx 对得上；持仓.xlsx 和 交易.xlsx 也对得上。"""
    return re.sub(r"^(持仓|交易|成交|买卖|交割)[-_ ]*", "", str(stem))


# ---------- 计算 ----------

def _wavg(rs, key):
    pairs = [(r["qty"], r[key]) for r in rs if r[key] is not None and r["qty"]]
    if not pairs:
        return None
    tot = sum(q for q, _ in pairs)
    if tot <= 0:
        return pairs[0][1]
    return sum(q * v for q, v in pairs) / tot


def merge_holdings(rows):
    """同一代码多行合并：数量相加，成本价/现价/上周价按数量加权。"""
    groups = {}
    for r in rows:
        groups.setdefault(r["code"], []).append(r)
    out = []
    for code, rs in groups.items():
        if len(rs) == 1:
            h = dict(rs[0])
            h["merged"] = 1
            h["src_rows"] = [rs[0]["row"]]
        else:
            h = dict(rs[0])
            h["qty"] = sum(r["qty"] for r in rs)
            known_cost = [r for r in rs if r["cost"] is not None]
            h["cost"] = _wavg(known_cost, "cost") if known_cost else None
            h["price"] = _wavg([r for r in rs if r["price"] is not None], "price")
            h["prev"] = _wavg([r for r in rs if r["prev"] is not None], "prev")
            h["merged"] = len(rs)
            h["src_rows"] = [r["row"] for r in rs]
            if len(known_cost) < len(rs):
                h["notes"] = list(h.get("notes") or []) + ["合并的几行里有行没填成本价，成本按能算的行加权"]
        out.append(h)
    return out


def compute(h):
    h["price"] = h["price"] if h["price"] is not None else (
        h["mv_in"] / h["qty"] if h.get("mv_in") and h["qty"] else None)
    h["mv"] = round(h["price"] * h["qty"], 2) if h["price"] is not None else None
    h["cost_amt"] = round(h["cost"] * h["qty"], 2) if h["cost"] is not None else None
    h["pnl"] = round(h["mv"] - h["cost_amt"], 2) if h["cost_amt"] is not None else None
    h["pnl_rate"] = h["pnl"] / h["cost_amt"] if h["cost_amt"] else None
    h["prev_mv"] = round(h["prev"] * h["qty"], 2) if h["prev"] is not None else None
    h["week_rate"] = h["price"] / h["prev"] - 1 if h["prev"] else None
    h["week_pnl"] = round((h["price"] - h["prev"]) * h["qty"], 2) if h["prev"] is not None else None
    h["cost_suspect"] = any("疑似小数点错" in n for n in (h.get("notes") or []))


def industry_stats(hold):
    d = {}
    for h in hold:
        g = d.setdefault(h["industry"], {
            "name": h["industry"], "n": 0, "mv": 0.0, "mv_w": 0.0, "cost": 0.0,
            "cost_n": 0, "pnl": 0.0, "prev_mv": 0.0, "week_pnl": 0.0, "holdings": [],
        })
        g["n"] += 1
        g["holdings"].append(h)
        g["mv"] += h["mv"]
        if h["cost_amt"] is not None:
            g["cost"] += h["cost_amt"]
            g["pnl"] += h["pnl"]
            g["cost_n"] += 1
        if h["prev_mv"] is not None:
            g["mv_w"] += h["mv"]
            g["prev_mv"] += h["prev_mv"]
            g["week_pnl"] += h["week_pnl"]
    return list(d.values())


def rule_hints(hold, inds, total_mv, prev_total, turnover):
    """只提示不预测，返回 [(级别, 类型, 说明, 对象)]。"""
    out = []
    for g in inds:
        if g["share"] > P_IND:
            out.append(("提示", "行业集中",
                        f"{g['name']} 占 {pct(g['share'])}，超过单一行业 {int(P_IND * 100)}% 的上限："
                        f"集中度偏高，想想是否需要分散", g["name"]))
        if g["shift_pp"] is not None and abs(g["shift_pp"]) > SHIFT_PP:
            word = "升" if g["shift_pp"] > 0 else "降"
            out.append(("提示", "行业变化",
                        f"{g['name']} 占比{word}了 {abs(g['shift_pp']):.1f} 个百分点"
                        f"（上周 {pct(g['share_prev'])} → 本周 {pct(g['share'])}）："
                        f"确认是价格变动还是自己调仓", g["name"]))
    for h in sorted(hold, key=lambda x: x["weight"], reverse=True):
        if h["weight"] > P_ONE:
            out.append(("提示", "个股集中",
                        f"{h['name']}（{h['code']}）单只占 {pct(h['weight'])}，"
                        f"超过 {int(P_ONE * 100)}%：单票风险偏大", h["name"]))
    for h in sorted(hold, key=lambda x: (x["pnl_rate"] is None, x["pnl_rate"] or 0)):
        if h["pnl_rate"] is None or h.get("cost_suspect"):
            continue
        if h["pnl_rate"] <= L_LOSS:
            out.append(("提示", "亏损提醒",
                        f"{h['name']}（{h['code']}）浮亏 {pct(h['pnl_rate'])}，"
                        f"超过 {int(abs(L_LOSS) * 100)}%：复核买入逻辑，想清楚止损条件", h["name"]))
    if turnover is not None and total_mv > 0 and turnover > P_TURN:
        out.append(("提示", "换手偏高",
                    f"本周成交额是市值的 {pct(turnover)}，超过 {int(P_TURN * 100)}%："
                    f"交易偏频繁，先想清楚再下单", "本周交易"))
    n = len(hold)
    if n < N_MIN:
        out.append(("提示", "持仓过少", f"只有 {n} 只持仓（少于 {N_MIN} 只）：单只波动对整体影响大", "持仓"))
    elif n > N_MAX:
        out.append(("提示", "持仓过多", f"{n} 只持仓（多于 {N_MAX} 只）：很难跟得住，考虑精简", "持仓"))
    return out


def build(rows):
    """把读到的行算成周报上下文。"""
    fatal = [r for r in rows if r["fatal"]]
    good = [r for r in rows if not r["fatal"]]
    if not good:
        raise hk.UserError("这张表没有一行能算：先跑 check 看哪里不对，改完再 report")

    hold = merge_holdings(good)
    for h in hold:
        compute(h)
    total_mv = round(sum(h["mv"] for h in hold), 2)
    if total_mv <= 0:
        raise hk.UserError("总市值算出来是 0：检查现价和持仓数量是不是填错了")

    for h in hold:
        h["weight"] = h["mv"] / total_mv

    have_cost = [h for h in hold if h["cost_amt"] is not None]
    total_cost = round(sum(h["cost_amt"] for h in have_cost), 2)
    total_pnl = round(sum(h["pnl"] for h in have_cost), 2)
    pnl_rate = total_pnl / total_cost if total_cost else None

    have_prev = [h for h in hold if h["prev_mv"] is not None]
    prev_total = round(sum(h["prev_mv"] for h in have_prev), 2)
    week_mv = round(sum(h["mv"] for h in have_prev), 2)
    week_pnl = round(week_mv - prev_total, 2) if prev_total else None
    week_rate = week_pnl / prev_total if prev_total else None

    inds = industry_stats(hold)
    for g in inds:
        if not g["cost_n"]:
            g["cost"], g["pnl"] = None, None
        g["share"] = g["mv"] / total_mv
        g["pnl_rate"] = g["pnl"] / g["cost"] if g["cost"] else None
        g["share_prev"] = g["prev_mv"] / prev_total if prev_total else None
        g["shift_pp"] = (g["share"] - g["share_prev"]) * 100 if g["share_prev"] is not None else None
        g["week_rate"] = (g["mv_w"] - g["prev_mv"]) / g["prev_mv"] if g["prev_mv"] else None
    inds.sort(key=lambda g: g["mv"], reverse=True)

    hold.sort(key=lambda h: h["mv"], reverse=True)
    weights = [h["weight"] for h in hold]
    return {
        "rows": rows, "fatal": fatal, "hold": hold, "inds": inds,
        "total_mv": total_mv, "total_cost": total_cost, "total_pnl": total_pnl,
        "pnl_rate": pnl_rate, "cost_n": len(have_cost),
        "cost_disp": total_cost if have_cost else None,
        "pnl_disp": total_pnl if have_cost else None,
        "prev_total": prev_total if prev_total else None,
        "week_pnl": week_pnl, "week_rate": week_rate,
        "cr3": top_share(weights, 3), "hhi": hhi(weights),
        "same_prev_n": len(have_prev),
    }


# ---------- Excel ----------

def _style_head(ws, row, cols, fill="DCE6F1"):
    from openpyxl.styles import Alignment, Font, PatternFill
    for j, x in enumerate(cols, 1):
        c = ws.cell(row, j, x)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _put(ws, r, c, v, nf=None, bold=False, color=None, wrap=False, center=False):
    from openpyxl.styles import Alignment, Font
    cell = ws.cell(r, c, v)
    if nf:
        cell.number_format = nf
    if bold or color:
        cell.font = Font(bold=bold, color=color)
    if wrap or center:
        cell.alignment = Alignment(wrap_text=wrap, horizontal="center" if center else None,
                                   vertical="center")
    return cell


def write_report_xlsx(out, ctx, trades, tinfo):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "持仓总览"
    ws["A1"] = "持仓周报·持仓总览"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = (f"数据来源：{ctx['src']}｜按表里现价算，不含手续费和分红｜"
                f"本机生成，不联网、不上传")
    ws["A2"].font = Font(size=9, color="787878")
    head = ["代码", "名称", "行业", "数量", "成本价", "现价", "成本金额", "市值",
            "浮动盈亏", "盈亏率", "本周涨跌", "本周盈亏", "仓位占比", "标记"]
    _style_head(ws, 4, head)
    ws.row_dimensions[4].height = 28

    for i, h in enumerate(ctx["hold"], 5):
        marks = []
        if h.get("merged", 1) > 1:
            marks.append(f"合并{h['merged']}行")
        if h.get("cost_suspect"):
            marks.append("成本价疑似错")
        if h["weight"] > P_ONE:
            marks.append("单只>25%")
        if h["pnl_rate"] is not None and h["pnl_rate"] <= L_LOSS and not h.get("cost_suspect"):
            marks.append("亏损>20%")
        vals = [h["code"], h["name"], h["industry"], h["qty"], h["cost"], h["price"],
                h["cost_amt"], h["mv"], h["pnl"], h["pnl_rate"], h["week_rate"],
                h["week_pnl"], h["weight"], "；".join(marks)]
        for j, v in enumerate(vals, 1):
            nf = None
            if j == 4:
                nf = "#,##0"
            elif j in (5, 6, 7, 8, 9, 12):
                nf = "#,##0.00"
            elif j in (10, 11, 13):
                nf = "0.00%"
            _put(ws, i, j, v, nf, color="C00000" if j == 9 and v is not None and v < 0 else None)

    r = 5 + len(ctx["hold"])
    total_vals = ["合计", "", f"{len(ctx['inds'])} 个行业", "", "", "",
                  ctx["cost_disp"], ctx["total_mv"], ctx["pnl_disp"], ctx["pnl_rate"],
                  ctx["week_rate"], ctx["week_pnl"], 1.0, ""]
    for j, v in enumerate(total_vals, 1):
        nf = "#,##0.00" if j in (7, 8, 9, 12) else ("0.00%" if j in (10, 11, 13) else None)
        _put(ws, r, j, v, nf, bold=True)
        ws.cell(r, j).fill = PatternFill("solid", fgColor="EDEDED")

    note_r = r + 2
    notes = [DISCLAIM]
    if ctx["cost_n"] < len(ctx["hold"]):
        notes.append(f"有 {len(ctx['hold']) - ctx['cost_n']} 只没有成本价，没算进总成本和浮动盈亏。")
    if ctx["same_prev_n"] < len(ctx["hold"]):
        notes.append(f"有 {len(ctx['hold']) - ctx['same_prev_n']} 只没有上周价，没算进本周涨跌。")
    for n in notes:
        ws.cell(note_r, 1, n).font = Font(size=9, color="787878")
        ws.merge_cells(start_row=note_r, start_column=1, end_row=note_r, end_column=14)
        ws.cell(note_r, 1).alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[note_r].height = 30 if len(n) > 40 else 16
        note_r += 1

    for j, w in enumerate([10, 14, 12, 12, 11, 11, 14, 14, 13, 10, 10, 12, 10, 22], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"

    ws2 = wb.create_sheet("行业分布")
    ws2["A1"] = "行业分布（按市值）"
    ws2["A1"].font = Font(bold=True, size=13)
    ws2["A2"] = "上周占比按本周数量 × 上周价估算，没考虑本周调仓"
    ws2["A2"].font = Font(size=9, color="787878")
    h2 = ["行业", "只数", "市值", "占比", "成本", "浮动盈亏", "盈亏率", "本周涨跌",
          "上周占比", "占比变化(pp)", "标记"]
    _style_head(ws2, 4, h2)
    ws2.row_dimensions[4].height = 28
    for i, g in enumerate(ctx["inds"], 5):
        mark = "；".join(x for x in ["行业>40%" if g["share"] > P_IND else "",
                                     "变化>10pp" if g["shift_pp"] is not None
                                     and abs(g["shift_pp"]) > SHIFT_PP else ""] if x)
        vals = [g["name"], g["n"], g["mv"], g["share"], g["cost"], g["pnl"],
                g["pnl_rate"], g["week_rate"], g["share_prev"], g["shift_pp"], mark]
        for j, v in enumerate(vals, 1):
            nf = "#,##0" if j == 2 else ("#,##0.00" if j in (3, 5, 6) else
                                         ("0.00%" if j in (4, 7, 8, 9) else
                                          ("0.0" if j == 10 else None)))
            _put(ws2, i, j, v, nf)
    r2 = 5 + len(ctx["inds"])
    _put(ws2, r2, 1, "合计", bold=True)
    _put(ws2, r2, 2, len(ctx["hold"]), "#,##0", bold=True)
    _put(ws2, r2, 3, ctx["total_mv"], "#,##0.00", bold=True)
    _put(ws2, r2, 4, 1.0, "0.00%", bold=True)
    _put(ws2, r2, 5, ctx["cost_disp"], "#,##0.00", bold=True)
    _put(ws2, r2, 6, ctx["pnl_disp"], "#,##0.00", bold=True)
    _put(ws2, r2, 7, ctx["pnl_rate"], "0.00%", bold=True)
    _put(ws2, r2, 8, ctx["week_rate"], "0.00%", bold=True)
    _put(ws2, r2, 9, 1.0 if ctx["prev_total"] else None, "0.00%", bold=True)
    for j, w in enumerate([14, 8, 15, 10, 15, 14, 10, 10, 10, 14, 14], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A5"

    ws3 = wb.create_sheet("本周变动")
    ws3["A1"] = "本周变动"
    ws3["A1"].font = Font(bold=True, size=13)
    ws3["A2"] = "涨跌 = 现价 ÷ 上周价 − 1；本周盈亏 =（现价 − 上周价）× 数量"
    ws3["A2"].font = Font(size=9, color="787878")
    ws3["A3"] = (f"交易表：{tinfo['file'].name}" if tinfo["given"]
                 else "交易表：没提供，本周买卖和换手没算")
    ws3["A3"].font = Font(size=9, color="787878")

    r3 = 4
    ws3.cell(r3, 1, "一、个股本周涨跌（按涨跌幅排序）").font = Font(bold=True, size=11)
    r3 += 1
    h3 = ["代码", "名称", "行业", "上周价", "现价", "涨跌幅", "本周盈亏", "本周市值", "备注"]
    _style_head(ws3, r3, h3, "E2EFDA")
    r3 += 1
    ranked = sorted(ctx["hold"], key=lambda x: (x["week_rate"] is None, -(x["week_rate"] or 0)))
    for h in ranked:
        note = "；".join(h.get("notes") or [])
        vals = [h["code"], h["name"], h["industry"], h["prev"], h["price"], h["week_rate"],
                h["week_pnl"], h["mv"], note]
        for j, v in enumerate(vals, 1):
            nf = "#,##0.00" if j in (4, 5, 7, 8) else ("0.00%" if j == 6 else None)
            _put(ws3, r3, j, v, nf, wrap=j == 9)
        r3 += 1

    r3 += 1
    ws3.cell(r3, 1, "二、行业本周变化").font = Font(bold=True, size=11)
    r3 += 1
    h3b = ["行业", "上周市值", "本周市值", "变化", "涨跌幅", "占比变化(pp)"]
    _style_head(ws3, r3, h3b, "FFF2CC")
    r3 += 1
    for g in ctx["inds"]:
        vals = [g["name"], g["prev_mv"], g["mv_w"], (g["mv_w"] - g["prev_mv"]) if g["prev_mv"] else None,
                g["week_rate"], g["shift_pp"]]
        for j, v in enumerate(vals, 1):
            nf = "#,##0.00" if j in (2, 3, 4) else ("0.00%" if j == 5 else
                                                    ("0.0" if j == 6 else None))
            _put(ws3, r3, j, v, nf)
        r3 += 1

    r3 += 1
    ws3.cell(r3, 1, "三、本周交易汇总").font = Font(bold=True, size=11)
    r3 += 1
    _style_head(ws3, r3, ["项目", "笔数", "金额"], "FCE4D6")
    r3 += 1
    buy = [t for t in trades if t["side"] == "买入"]
    sell = [t for t in trades if t["side"] == "卖出"]
    buy_amt = sum(t["amount"] for t in buy)
    sell_amt = sum(t["amount"] for t in sell)
    for label, n, amt in (("买入", len(buy), buy_amt), ("卖出", len(sell), sell_amt),
                          ("合计", len(trades), buy_amt + sell_amt)):
        _put(ws3, r3, 1, label, bold=label == "合计")
        _put(ws3, r3, 2, n, "#,##0", bold=label == "合计")
        _put(ws3, r3, 3, amt, "#,##0.00", bold=label == "合计")
        r3 += 1
    turnover = (buy_amt + sell_amt) / ctx["total_mv"] if ctx["total_mv"] else None
    _put(ws3, r3, 1, "换手率（成交合计 ÷ 期末总市值）", bold=True)
    _put(ws3, r3, 3, turnover, "0.00%")
    r3 += 1
    if not tinfo["given"]:
        ws3.cell(r3, 1, tinfo.get("note") or "没提供交易表（--trades），本周买卖和换手没算。").font = \
            Font(size=9, color="C00000")
        r3 += 1

    if trades:
        r3 += 1
        ws3.cell(r3, 1, "交易明细").font = Font(bold=True, size=11)
        r3 += 1
        h3c = ["日期", "代码", "名称", "方向", "数量", "价格", "金额"]
        _style_head(ws3, r3, h3c, "DDEBF7")
        r3 += 1
        for t in trades:
            vals = [t["date"], t["code"], t["name"], t["side"], t["qty"], t["price"], t["amount"]]
            for j, v in enumerate(vals, 1):
                nf = "#,##0" if j == 5 else ("#,##0.00" if j in (6, 7) else None)
                _put(ws3, r3, j, v, nf)
            r3 += 1

    for j, w in enumerate([12, 14, 12, 11, 11, 11, 13, 14, 34], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    ws4 = wb.create_sheet("提示清单")
    ws4["A1"] = "提示清单（只提示，不预测）"
    ws4["A1"].font = Font(bold=True, size=13)
    ws4["A2"] = "规则只说明数据和结构上的情况，不代表买卖建议"
    ws4["A2"].font = Font(size=9, color="787878")
    _style_head(ws4, 3, ["序号", "级别", "类型", "说明"], "FCE4D6")
    r4 = 4
    for i, (level, kind, text) in enumerate(ctx["notes_all"], 1):
        _put(ws4, r4, 1, i, center=True)
        color = {"错误": "C00000", "提醒": "BF8F00", "提示": "1F4E79"}.get(level)
        _put(ws4, r4, 2, level, color=color, bold=True, center=True)
        _put(ws4, r4, 3, kind, center=True)
        _put(ws4, r4, 4, text, wrap=True)
        ws4.row_dimensions[r4].height = max(18, 16 * (len(text) // 55 + 1))
        r4 += 1
    if not ctx["notes_all"]:
        _put(ws4, r4, 1, "—", center=True)
        _put(ws4, r4, 2, "提示", center=True)
        _put(ws4, r4, 3, "无")
        _put(ws4, r4, 4, "本期没有触发提示规则。")
    for j, w in enumerate([6, 8, 12, 90], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w
    ws4.freeze_panes = "A4"

    wb.save(str(out))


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

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9.5):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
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


def next_week_items(ctx):
    rules = [(k, sub) for _, k, _, sub in ctx["rules"]]
    items = []
    if ctx["fatal"]:
        names = "、".join(f"{r['code'] or '（无代码）'} {r['name']}" for r in ctx["fatal"][:4])
        items.append(f"先把表改对：有 {len(ctx['fatal'])} 行没算进周报（{names}），改完再跑一遍 report。")
    suspects = [h for h in ctx["hold"] if h.get("cost_suspect")]
    if suspects:
        items.append("核对成本价：" + "、".join(f"{h['name']}（{fmt(h['cost'], 2)}）" for h in suspects)
                     + "明显偏离现价，像是小数点错了，先改表。")
    for kind, sub in rules:
        if kind == "行业集中":
            items.append(f"{sub} 已经超过 40%：按现在的总市值算，超出上限的部分是多少，想清楚要不要减、减哪只。")
        elif kind == "个股集中":
            items.append(f"{sub} 单只超过 25%：先停掉补仓，给它设一个减仓条件（价格或时间）。")
        elif kind == "亏损提醒":
            items.append(f"{sub} 浮亏超过 20%：把买入理由重写一遍，写不出来就设止损线。")
        elif kind == "换手偏高":
            items.append("本周换手偏高：下周先把买卖计划写下来（买什么、为什么、什么价），再下单。")
        elif kind == "行业变化":
            items.append(f"{sub} 占比一周变化超过 10 个百分点：分清是价格涨跌还是自己调仓带来的，别在涨完之后追。")
        elif kind == "持仓过少":
            items.append("持仓太集中：如果要加，优先加和现有行业不相关的。")
        elif kind == "持仓过多":
            items.append("持仓太散：把跟踪不过来的小仓位列出来，考虑合并。")
    if not ctx["tinfo"]["given"]:
        items.append("补一份本周交易表（日期、代码、方向、数量、价格），下次才能算换手和调仓。")
    items.append("下周末把新的「现价」填上，把本周的现价挪到「上周价」，再跑一次 report。")
    return items[:6]


def write_report_docx(out, ctx, trades, tinfo):
    d = Doc()
    d.p("持仓周报", 20, "黑体", True, center=True, after=2)
    d.p(f"{ctx['src']}｜持仓 {len(ctx['hold'])} 只｜本机生成，不联网、不上传", 9.5,
        color=(110, 110, 110), center=True, after=8)

    d.h("一、本周概览")
    turnover = ctx["turnover"]
    rows = [
        ["期末总市值", fmt(ctx["total_mv"]) + " 元"],
        ["总成本", (fmt(ctx["cost_disp"]) + " 元（有成本价的 %d 只）" % ctx["cost_n"])
         if ctx["cost_disp"] is not None else "—（表里没有成本价）"],
        ["浮动盈亏", f"{fmt(ctx['pnl_disp'])} 元（{pct(ctx['pnl_rate'])}）"
         if ctx["pnl_disp"] is not None else "—（表里没有成本价）"],
        ["本周盈亏变化", f"{fmt(ctx['week_pnl'])} 元（{pct(ctx['week_rate'])}）" if ctx["week_pnl"] is not None else "—（没有上周价）"],
        ["持仓只数 / 行业数", f"{len(ctx['hold'])} 只 / {len(ctx['inds'])} 个行业"],
        ["前三大占比", pct(ctx["cr3"])],
        ["集中度 HHI", f"{ctx['hhi']:,.0f}（{hhi_label(ctx['hhi'])}）"],
        ["本周买入 / 卖出", f"{fmt(ctx['buy_amt'])} / {fmt(ctx['sell_amt'])} 元" if tinfo["given"] else "—（没提供交易表）"],
        ["本周换手", pct(turnover) if turnover is not None else "—（没提供交易表）"],
    ]
    d.table(["项目", "数值"], rows, [6.4, 9.6], 10)
    if ctx["week_pnl"] is not None:
        d.p(f"本周组合从 {fmt(ctx['prev_total'])} 元变成 {fmt(ctx['total_mv'])} 元，"
            f"变化 {fmt(ctx['week_pnl'])} 元（{pct(ctx['week_rate'])}）；"
            f"总浮盈亏 {fmt(ctx['pnl_disp'])} 元（{pct(ctx['pnl_rate'])}）。", after=4)
    d.hint("市值 = 现价 × 数量；浮动盈亏 = 市值 − 成本；本周对比用上周价。")

    d.h("二、盈亏归因")
    d.p("按个股（浮动盈亏）：", 11, bold=True, after=3)
    gain = sorted([h for h in ctx["hold"] if h["pnl"] and h["pnl"] > 0],
                  key=lambda x: x["pnl"], reverse=True)[:5]
    loss = sorted([h for h in ctx["hold"] if h["pnl"] and h["pnl"] < 0],
                  key=lambda x: x["pnl"])[:5]
    rows = []
    for h in gain + loss:
        rows.append([h["code"], h["name"], h["industry"], fmt(h["pnl"]), pct(h["pnl_rate"]),
                     fmt(h["week_pnl"]), pct(h["weight"])])
    if rows:
        d.table(["代码", "名称", "行业", "浮动盈亏（元）", "盈亏率", "本周盈亏（元）", "仓位"],
                rows, [2.2, 3.0, 2.6, 3.2, 2.0, 3.2, 1.8], 9)
        d.hint("按浮动盈亏排序，盈利前 5 和亏损前 5；本周盈亏 =（现价 − 上周价）× 数量。")
    else:
        d.p("没有能算的盈亏数据（缺成本价）。")

    d.p("按行业：", 11, bold=True, before=6, after=3)
    rows = []
    for g in ctx["inds"]:
        rows.append([g["name"], str(g["n"]), fmt(g["mv"]), pct(g["share"]),
                     fmt(g["pnl"]), pct(g["pnl_rate"]), fmt(g["week_pnl"]),
                     f"{g['shift_pp']:+.1f}" if g["shift_pp"] is not None else "—"])
    d.table(["行业", "只数", "市值（元）", "占比", "浮动盈亏（元）", "盈亏率", "本周盈亏（元）", "占比变化(pp)"],
            rows, [2.8, 1.4, 3.4, 1.8, 3.4, 1.8, 3.2, 2.4], 9)
    d.hint("占比变化 = 本周行业占比 − 上周行业占比（按本周数量 × 上周价估算）。")

    d.h("三、提示")
    if ctx["notes_all"]:
        for level, kind, text in ctx["notes_all"]:
            color = {"错误": (176, 32, 32), "提醒": (146, 108, 0), "提示": None}.get(level)
            d.p(f"· [{level}·{kind}] {text}", 10, color=color, after=3)
    else:
        d.p("本期没有触发提示规则。")
    d.hint("提示只说明数据和结构上的情况，不预测涨跌，也不替你决定买卖。")

    d.h("四、下周关注清单")
    for i, item in enumerate(next_week_items(ctx), 1):
        d.p(f"{i}. {item}", 10.5, after=3)

    d.h("五、口径与免责")
    d.p(DISCLAIM, 9.5, color=(90, 90, 90))
    d.p("数据来自你提供的持仓表和交易表，按表里的数算，没有做外部核对；如果表里成本价、数量有误，"
        "结论也会跟着错。", 9.5, color=(90, 90, 90))
    d.save(out)


# ---------- 命令 ----------

def prepare(f, trades_path=None):
    rows, meta = read_holdings(f)
    ctx = build(rows)
    ctx["src"] = f.name
    ctx["meta"] = meta

    trades, tnotes = [], []
    tinfo = {"given": False, "auto": False, "file": None, "note": None}
    if trades_path:
        tf = open_xlsx(trades_path)
        trades, tnotes = read_trades(tf)
        tinfo.update(given=True, file=tf)
    else:
        cands = [p for p in f.parent.glob("交易*.xlsx") if p.resolve() != f.resolve()]
        match = [p for p in cands if _stem_key(p.stem) == _stem_key(f.stem)]
        if len(match) == 1:
            trades, tnotes = read_trades(match[0])
            tinfo.update(given=True, auto=True, file=match[0])
        elif len(match) > 1:
            tinfo["note"] = ("同目录有多份对得上的交易表（" + "、".join(p.name for p in match) +
                             "），不知道该用哪份：用 --trades 指定，本期先不算交易。")

    buy = [t for t in trades if t["side"] == "买入"]
    sell = [t for t in trades if t["side"] == "卖出"]
    ctx["buy_amt"] = sum(t["amount"] for t in buy)
    ctx["sell_amt"] = sum(t["amount"] for t in sell)
    ctx["turnover"] = ((ctx["buy_amt"] + ctx["sell_amt"]) / ctx["total_mv"]
                       if tinfo["given"] and ctx["total_mv"] else None)
    ctx["tinfo"] = tinfo

    data = []
    for r in rows:
        if r["fatal"]:
            data.append(("错误", "数据",
                         f"第 {r['row']} 行 {r['code'] or '（无代码）'} {r['name']}："
                         f"{'；'.join(r['fatal'])}，没算进周报"))
    seen = set()
    for r in rows:
        for n in r["notes"]:
            key = (r["code"], n)
            if key in seen:
                continue
            seen.add(key)
            data.append(("提醒", "数据", f"{r['code']} {r['name']}：{n}"))
    miss_cost = [h for h in ctx["hold"] if h["cost"] is None]
    if miss_cost:
        names = "、".join(h["name"] for h in miss_cost[:6]) + ("等" if len(miss_cost) > 6 else "")
        data.append(("提醒", "数据", f"{len(miss_cost)} 只没有成本价，浮动盈亏没算：{names}"))
    miss_prev = [h for h in ctx["hold"] if h["prev"] is None]
    if miss_prev:
        names = "、".join(h["name"] for h in miss_prev[:6]) + ("等" if len(miss_prev) > 6 else "")
        data.append(("提醒", "数据", f"{len(miss_prev)} 只没有上周价，本周涨跌和行业变化没算：{names}"))
    if not tinfo["given"]:
        data.append(("提醒", "数据", tinfo.get("note") or
                     "没提供交易表（--trades 交易示例.xlsx），本周买卖和换手没算"))
    if not meta.get("industry_col"):
        data.append(("提醒", "数据", "表里没有行业列，行业分布统一算作「未分类」；"
                                     "想按行业看，加一列「行业」再跑"))
    for n in tnotes:
        data.append(("提醒", "数据", n))

    ctx["rules"] = rule_hints(ctx["hold"], ctx["inds"], ctx["total_mv"],
                              ctx["prev_total"], ctx["turnover"])
    ctx["data_notes"] = data
    ctx["notes_all"] = data + [x[:3] for x in ctx["rules"]]
    return ctx, trades


def cmd_report(a):
    if not a.file:
        raise hk.UserError("请给持仓表：report 持仓表.xlsx（没有表就先跑 sample 造一份示例）")
    f = open_xlsx(a.file)
    ctx, trades = prepare(f, a.trades)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_x = hk.new_path(out_dir / "持仓周报.xlsx")
    out_d = hk.new_path(out_dir / "持仓周报.docx")

    write_report_xlsx(out_x, ctx, trades, ctx["tinfo"])
    write_report_docx(out_d, ctx, trades, ctx["tinfo"])

    print("持仓周报（本机算，不联网、不上传）\n")
    if ctx["tinfo"]["given"]:
        how = "同目录自动找到" if ctx["tinfo"]["auto"] else "--trades"
        print(f"交易表：{ctx['tinfo']['file'].name}（{how}）")
    else:
        print("交易表：没提供，本周买卖和换手没算")
    print("【概览】")
    if ctx["fatal"]:
        print(f"  有 {len(ctx['fatal'])} 行数据没算进来（跑 check 看是哪行）")
    print(f"  持仓 {len(ctx['hold'])} 只 / {len(ctx['inds'])} 个行业")
    print(f"  总市值 {fmt(ctx['total_mv'])} ｜ 总成本 {fmt(ctx['cost_disp'])} ｜ "
          f"浮动盈亏 {fmt(ctx['pnl_disp'])}（{pct(ctx['pnl_rate'])}）")
    if ctx["week_pnl"] is not None:
        print(f"  本周 {fmt(ctx['prev_total'])} → {fmt(ctx['total_mv'])}"
              f"（{'+' if ctx['week_pnl'] >= 0 else ''}{fmt(ctx['week_pnl'])}，"
              f"{pct(ctx['week_rate'])}）")
    else:
        print("  本周：没有上周价，涨跌没算")
    print(f"  前三大 {pct(ctx['cr3'])} ｜ HHI {ctx['hhi']:,.0f}（{hhi_label(ctx['hhi'])}）")
    if ctx["turnover"] is not None:
        print(f"  本周成交 {fmt(ctx['buy_amt'] + ctx['sell_amt'])}"
              f"（买 {fmt(ctx['buy_amt'])} / 卖 {fmt(ctx['sell_amt'])}），换手 {pct(ctx['turnover'])}")
    else:
        print("  本周成交：没给交易表，没算")

    print("\n【行业分布】")
    widths = [14, 6, 14, 9, 14, 12, 9]
    head_row(["行业", "只数", "市值", "占比", "浮动盈亏", "盈亏率", "变化"], widths)
    for g in ctx["inds"]:
        shift = f"{g['shift_pp']:+.1f}pp" if g["shift_pp"] is not None else "—"
        row_out([g["name"], str(g["n"]), fmt(g["mv"]), pct(g["share"]), fmt(g["pnl"]),
                 pct(g["pnl_rate"]), shift], widths, [0, 1, 1, 1, 1, 1, 1])

    print("\n【提示】")
    if not ctx["notes_all"]:
        print("  本期没有触发提示规则。")
    for level, kind, text in ctx["notes_all"]:
        mark = {"错误": "✘", "提醒": "⚠", "提示": "·"}[level]
        print(f"  {mark} [{kind}] {text}")

    print(f"\n已存：{out_x}")
    print(f"已存：{out_d}")
    print(f"（{DISCLAIM}）")
    return 0


def cmd_check(a):
    if not a.file:
        return self_test()

    f = open_xlsx(a.file)
    rows, _ = read_holdings(f)
    fatal = [r for r in rows if r["fatal"]]
    warn = [r for r in rows if not r["fatal"] and r["notes"]]
    print(f"检查 {f.name}：{len(rows)} 行，{len(rows) - len(fatal)} 行能算\n")
    for r in rows:
        head = f"第 {r['row']} 行 {r['code'] or '（无代码）'} {r['name']}"
        if r["fatal"]:
            print(f"  ✘ {head}：{'；'.join(r['fatal'])}")
        elif r["notes"]:
            print(f"  ⚠ {head}：{'；'.join(r['notes'])}")
        else:
            print(f"  ✔ {head}：数量 {fmt(r['qty'])}，成本价 {fmt(r['cost'], 2)}，"
                  f"现价 {fmt(r['price'], 2)}，市值 {fmt(r['mv'])}")
    print()
    if fatal:
        print(f"结论：{len(fatal)} 处要改（✘），{len(warn)} 行有提醒（⚠）。改完再 report；"
              f"不改也能 report，但 ✘ 那几行不会算进去。")
        return 2
    if warn:
        print(f"结论：没有不能算的，{len(warn)} 行有提醒（⚠）。可以直接 report。")
        return 0
    print("结论：全部能算。接着跑 report。")
    return 0


def self_test():
    bad = 0
    cases = [("1.2万", 12000), ("12.5万元", 125000), ("1,200股", 1200),
             ("1.2亿", 120000000), ("-1.2万", -12000), ("¥6.20", 6.2),
             ("+300", 300), ("", None)]
    for s, want in cases:
        got = parse_num(s)
        if (got is None) != (want is None) or (want is not None and abs(got - want) > 1e-9):
            print(f"  ✘ 单位换算「{s}」：算得 {got}，应为 {want}")
            bad += 1

    wcases = [([1.0], 10000), ([0.5, 0.5], 5000), ([0.25, 0.25, 0.25, 0.25], 2500)]
    for ws, want in wcases:
        if abs(hhi(ws) - want) > 0.5:
            print(f"  ✘ HHI {ws}：算得 {hhi(ws)}，应为 {want}")
            bad += 1
    if abs(top_share([0.4, 0.3, 0.2, 0.1]) - 0.9) > 1e-9:
        print("  ✘ 前三大占比算错")
        bad += 1

    hold = [
        {"code": "A", "name": "甲", "weight": 0.30, "pnl_rate": -0.25, "cost_suspect": False},
        {"code": "B", "name": "乙", "weight": 0.25, "pnl_rate": 0.10, "cost_suspect": False},
        {"code": "C", "name": "丙", "weight": 0.45, "pnl_rate": 0.05, "cost_suspect": False},
    ]
    inds = [{"name": "电子", "share": 0.55, "share_prev": 0.40, "shift_pp": 15.0},
            {"name": "银行", "share": 0.45, "share_prev": 0.60, "shift_pp": -15.0}]
    kinds = [k for _, k, _, _ in rule_hints(hold, inds, 1000.0, 1000.0, 0.35)]
    want = {"行业集中": 2, "行业变化": 2, "个股集中": 2, "亏损提醒": 1,
            "换手偏高": 1, "持仓过少": 1}
    for k, n in want.items():
        if kinds.count(k) != n:
            print(f"  ✘ 规则「{k}」应触发 {n} 次，实际 {kinds.count(k)} 次")
            bad += 1
    quiet = [k for _, k, _, _ in rule_hints(hold, [], 1000.0, None, None)]
    if "换手偏高" in quiet or "行业变化" in quiet:
        print("  ✘ 没有交易、没有上周数据时不该报换手/行业变化")
        bad += 1

    if bad:
        print(f"结论：{bad} 项不对，先别用。")
        return 2
    print("  ✔ 单位换算 8 个、HHI 3 个、前三大 1 个、规则 6 类，全部对得上")
    print("结论：引擎正常，可以 report。")
    return 0


SAMPLE_HOLD = [
    ("600519", "贵州茅台", "白酒", 1000, 1500, 1680, 1080, 16.9),
    ("000858", "五粮液", "白酒", 8000, 140, 128, 83, 13.7),
    ("600036", "招商银行", "银行", 30000, 32, 38, 37, 15.3),
    ("601398", "工商银行", "银行", 100000, 5.5, 6.2, 6.1, 8.3),
    ("300750", "宁德时代", "新能源", 3000, 210, 245, 238, 9.9),
    ("601012", "隆基绿能", "新能源", 10000, 45, 30, 31.5, 4.0),
    ("600276", "恒瑞医药", "医药", "1.2万", 45, 52, 50, 8.4),
    ("000333", "美的集团", "家电", 5000, 62, 70, 69, 4.7),
    ("000651", "格力电器", "家电", 2000, 760, 70, 69, 1.9),
    ("688981", "中芯国际", "半导体", -200, 60, 75, 74, -0.2),
    ("600519", "贵州茅台", "白酒", 500, 1620, 1680, 1080, 16.9),
]

SAMPLE_TRADE = [
    ("周一", "300750", "宁德时代", "买入", 2000, 240, 480000),
    ("周二", "601398", "工商银行", "卖出", 40000, 6.15, 246000),
    ("周二", "600276", "恒瑞医药", "买入", 3000, 51, 153000),
    ("周三", "600519", "贵州茅台", "卖出", 200, 1660, 332000),
    ("周三", "000858", "五粮液", "买入", 10000, 127, "127万"),
    ("周四", "600036", "招商银行", "买入", 5000, 37.5, 187500),
    ("周五", "601012", "隆基绿能", "卖出", 2000, 30, 60000),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    d = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_h = hk.new_path(d / "持仓示例.xlsx")
    out_t = hk.new_path(d / "交易示例.xlsx")

    wb = Workbook()
    ws = wb.active
    ws.title = "持仓"
    ws["A1"] = "示例：一份个人持仓（数字是编的，只用来试 check / report）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["代码", "名称", "行业", "持仓数量", "成本价", "现价", "上周价", "仓位占比（%）"]
    _style_head(ws, 2, head)
    for i, row in enumerate(SAMPLE_HOLD, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j in (4, 5, 6, 7):
                c.number_format = "#,##0"
            if j == 8:
                c.number_format = "0.0"
    for j, w in enumerate([10, 14, 10, 12, 10, 10, 10, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("填表说明")
    for i, t in enumerate([
        "代码、名称、行业：行业用来算行业分布，不填会归到「未分类」。",
        "持仓数量：股数/份额；写「1.2万」也行，会自动换算。",
        "成本价、现价、上周价：都是单价；上周价用来算本周涨跌和行业占比变化。",
        "仓位占比：只是给人看的，报告里会按「市值 ÷ 总市值」重算。",
        "表头写「代码、名称、行业、持仓数量、成本价、现价、上周价」就能认出来，括号里的单位会忽略。",
        "这份示例故意留了 3 处问题：格力电器成本价 760（现价 70，疑似小数点错）、"
        "中芯国际数量 -200、贵州茅台出现两行；恒瑞医药数量写的是「1.2万」。",
    ], 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 95
    wb.save(str(out_h))

    wb2 = Workbook()
    ws3 = wb2.active
    ws3.title = "交易"
    ws3["A1"] = "示例：本周买卖记录（数字是编的，用来算买入/卖出和换手）"
    ws3["A1"].font = Font(bold=True, size=12)
    head2 = ["交易日期", "代码", "名称", "方向", "数量", "价格", "金额"]
    _style_head(ws3, 2, head2)
    for i, row in enumerate(SAMPLE_TRADE, 3):
        for j, v in enumerate(row, 1):
            c = ws3.cell(i, j, v)
            if j in (5, 7):
                c.number_format = "#,##0"
            if j == 6:
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 10, 14, 8, 10, 10, 14], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ws3.freeze_panes = "A3"

    ws4 = wb2.create_sheet("填表说明")
    for i, t in enumerate([
        "方向：买入/买/申购 都算买入，卖出/卖/赎回 都算卖出。",
        "金额：没有金额列也行，按「数量 × 价格」算；写「127万」会自动换算。",
        "换手率 =（买入金额 + 卖出金额）÷ 期末总市值。",
        "交易表放在持仓表同一个文件夹、名字以「交易」开头，report 会自动带上；也可以用 --trades 指定。",
    ], 1):
        ws4.cell(i, 1, t)
    ws4.column_dimensions["A"].width = 90
    wb2.save(str(out_t))

    print(f"已存：{out_h}")
    print(f"已存：{out_t}")
    print("示例里故意放了 3 处问题，跑 check 能看到：")
    print("  · 格力电器 成本价 760，是现价 70 的 10.9 倍（疑似小数点错）")
    print("  · 中芯国际 持仓数量 -200（负数）")
    print("  · 贵州茅台 出现两行（同一代码）")
    print("另外：恒瑞医药数量写成「1.2万」、五粮液成交金额写成「127万」，用来试单位换算。")
    print("\n接着跑：check 持仓示例.xlsx　和　report 持仓示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读持仓表、能写周报 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写周报 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("本技能在本机运行：不联网、不用 Key、不上传持仓数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="hw.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("report", help="出持仓周报 Excel 和 Word（主命令）")
    c.add_argument("file", nargs="?", help="持仓表（.xlsx）")
    c.add_argument("--trades", help="本周交易表（.xlsx）；不给就自动找同目录的「交易*.xlsx」")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")

    c = s.add_parser("check", help="检查表和参数；不带文件时自检引擎")
    c.add_argument("file", nargs="?", help="持仓表（.xlsx）")

    c = s.add_parser("sample", help="造持仓和交易两份示例表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
