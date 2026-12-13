"""亚马逊广告报表诊断·ACOS 优化：读广告报表（Excel/CSV，中英文字段都认），
算 CTR、CVR、CPC、ACOS、ROAS、单均成本，按活动、广告组、关键词三层汇总，
按六条规则标出高花费零转化、ACOS 超目标、点击率/转化率错配、可放量的词，
出《广告诊断.xlsx》（总览、活动、词级、动作清单）和《优化清单.docx》。
全部本机算，不联网、不调模型、不上传数据。
"""
from __future__ import annotations

import argparse
import csv
import io
import math
import re
import random
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

# ---------------- 字段与别名 ----------------

FIELDS = ("campaign", "adgroup", "keyword", "match", "impressions", "clicks", "spend", "sales", "orders")
LABEL = {
    "campaign": "活动", "adgroup": "广告组", "keyword": "关键词", "match": "匹配方式",
    "impressions": "曝光", "clicks": "点击", "spend": "花费", "sales": "销售额", "orders": "订单",
}
NUMERIC = ("impressions", "clicks", "spend", "sales", "orders")

ALIAS = {
    "campaign": ("campaign", "campaignname", "campaigns", "adcampaign", "广告活动", "广告活动名称",
                 "活动名称", "推广活动", "活动"),
    "adgroup": ("adgroup", "adgroupname", "adgroups", "广告组", "广告组名称", "广告组名"),
    "keyword": ("keyword", "keywordtext", "targeting", "targetingexpression", "关键词", "关键词文本",
                "投放词", "投放关键词", "关键字"),
    "match": ("matchtype", "match", "matching", "匹配方式", "匹配类型", "匹配模式", "关键词匹配方式"),
    "impressions": ("impressions", "impression", "impr", "impressionscount", "曝光", "曝光量",
                    "曝光次数", "展现量", "展示次数", "展示量"),
    "clicks": ("clicks", "click", "clickscount", "点击", "点击量", "点击次数"),
    "spend": ("spend", "cost", "costs", "adspend", "总花费", "花费", "广告花费", "消耗", "支出",
              "成本", "广告费", "广告支出"),
    "sales": ("sales", "salesamount", "attributedsales", "attributedsalesamount", "revenue",
              "销售额", "销售金额", "广告销售额", "成交额", "广告收入", "销售额合计"),
    "orders": ("orders", "order", "purchases", "orderscount", "订单", "订单数", "订单量",
               "成交订单", "成交订单数", "购买量", "购买次数"),
}

# 这些列是比率/派生指标，不能当原始字段认（否则「单次点击成本」会被当成花费）
BLOCK = ("ctr", "clickthrough", "点击率", "cvr", "conversionrate", "转化率", "acos", "roas", "cpc",
         "costper", "cpa", "单次点击", "每次点击", "单次转化", "单次订单", "投入产出", "占比",
         "budget", "预算", " bidding", "竞价")

ALIAS_EXACT = {a: f for f, aliases in ALIAS.items() for a in aliases}

REQUIRED = ("clicks", "spend")
NICE = ("impressions", "sales", "orders", "campaign", "adgroup", "keyword")

DISCLAIM = ("判定和建议只按报表里的数字和固定规则给，不保证效果；否定或降价前先看搜索词报告，"
            "改完至少观察 7 天再动第二次，一次只改一个变量。")

# ---------------- 阈值默认 ----------------

TARGET_ACOS = 0.25      # 目标 ACOS
HIGH_SPEND_PCT = 20.0   # 花费前 20% 算高花费
MIN_CLICKS = 10         # 零转化至少要有 10 次点击
LOW_CTR = 0.003         # 点击率低于 0.3% 算低
ACOS_MULT = 1.5         # ACOS > 目标 ×1.5 算爆表
LOW_ACOS_MULT = 0.8     # ACOS ≤ 目标 ×0.8 算表现好
SCALING_ORDERS = 2      # 至少出 2 单才谈放量
LONGTAIL_WORDS = 4      # 关键词拆出 ≥4 个词算长尾


# ---------------- 数字、文本 ----------------

def fmt_money(x, cur="$", dash="—"):
    if x is None:
        return dash
    return f"{cur}{x:,.2f}"


def fmt_num(x, dash="—"):
    if x is None:
        return dash
    return f"{x:,.0f}"


def fmt_pct(x, nd=1, dash="—"):
    if x is None:
        return dash
    return f"{x * 100:.{nd}f}%"


def fmt_ratio(x, nd=2, dash="—"):
    if x is None:
        return dash
    return f"{x:.{nd}f}"


def safe_div(a, b):
    try:
        if b is None or b == 0:
            return None
        return a / b
    except (TypeError, ZeroDivisionError):
        return None


def parse_num(v):
    """把 12、'1,234.50'、'$1,234.50'、'¥ 3 200'、'1.2万' 都读成数字；读不出返回 None。"""
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
            return None
        return float(v)
    s = str(v).strip()
    if not s:
        return None
    s = unicodedata.normalize("NFKC", s)
    neg = s.startswith("(") and s.endswith(")")
    s = s.strip("()（）[]【】")
    s = re.sub(r"(?i)[a-z]{2,3}\$", "", s)          # US$、HK$ 这类
    s = re.sub(r"(?i)(rmb|cny|usd|eur|gbp|jpy|aud|cad)", "", s)
    s = s.replace("人民币", "").replace("美元", "").replace("美金", "").replace("元", "")
    s = re.sub(r"[¥￥$€£₩\s]", "", s)
    s = s.replace(",", "").replace("，", "").replace("'", "").replace("_", "")
    mult = 1.0
    if s.endswith("万"):
        mult, s = 10000.0, s[:-1]
    elif s.endswith("千"):
        mult, s = 1000.0, s[:-1]
    elif s[-1:] in ("k", "K"):
        mult, s = 1000.0, s[:-1]
    s = s.rstrip("%").strip()
    if not s or s in ("-", "—", "–"):
        return None
    try:
        n = float(s) * mult
    except ValueError:
        return None
    return -n if neg else n


def parse_rate(v, default=None, name="参数"):
    """0.25、'25%'、'25' 都认；大于 1.5 的按百分数处理。"""
    if v is None:
        return default
    s = str(v).strip()
    if not s:
        return default
    had_pct = s.endswith("%")
    n = parse_num(s)
    if n is None:
        raise hk.UserError(f"{name} 看不懂：{v}（写 0.25 或 25% 都行）")
    if had_pct or n > 1.5:
        n = n / 100.0
    if n < 0:
        raise hk.UserError(f"{name} 不能是负数：{v}")
    return n


def norm_header(s):
    s = str(s or "").strip().lower()
    s = unicodedata.normalize("NFKC", s)
    s = re.sub(r"[（(【\[][^）)】\]]*[）)】\]]", "", s)   # 去掉括号里的单位
    s = re.sub(r"[\s_\-—/／·:：*\.]+", "", s)
    return s


def blocked(n):
    return any(b.strip() in n for b in BLOCK if b.strip())


def map_headers(cells):
    """表头行 → {字段: 列号}；先精确匹配，再包含匹配。"""
    out = {}
    used = set()
    for j, v in enumerate(cells):
        n = norm_header(v)
        if not n or blocked(n):
            continue
        f = ALIAS_EXACT.get(n)
        if f and f not in out:
            out[f] = j
            used.add(j)
    for j, v in enumerate(cells):
        if j in used:
            continue
        n = norm_header(v)
        if not n or blocked(n):
            continue
        cand = []
        for f, aliases in ALIAS.items():
            if f in out:
                continue
            for a in aliases:
                if a and a in n:
                    cand.append((len(a), f))
        if cand:
            cand.sort(reverse=True)
            out[cand[0][1]] = j
    return out


def detect_header(table):
    best = None
    for i, row in enumerate(table[:15]):
        m = map_headers(row)
        if len(m) < 4:
            continue
        numeric_hit = sum(1 for f in ("impressions", "clicks", "spend", "sales", "orders") if f in m)
        if numeric_hit < 2:
            continue
        score = len(m) * 2 + numeric_hit
        if best is None or score > best[0]:
            best = (score, i, m)
    if best is None:
        return None
    return {"row": best[1], "map": best[2]}


def read_text_file(f):
    raw = f.read_bytes()
    for enc in ("utf-8-sig", "gb18030", "utf-16"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            pass
    return raw.decode("utf-8", "replace")


def load_table(f, sheet=None):
    """返回 (二维表, 表名)。.xlsx/.xlsm 读 Excel，.csv 读文本。"""
    suffix = f.suffix.lower()
    if sheet and suffix not in (".xlsx", ".xlsm"):
        raise hk.UserError("--sheet 只能用在 Excel 上，CSV 只有一张表，去掉这个参数")
    if suffix in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        try:
            wb = load_workbook(str(f), data_only=True, read_only=True)
        except hk.UserError:
            raise
        except Exception as e:  # noqa: BLE001
            raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：可能不是真的 .xlsx，"
                               f"或者文件损坏了；另存为 .xlsx / .csv 再试")
        try:
            if sheet and sheet in wb.sheetnames:
                ws = wb[sheet]
                return [list(r) for r in ws.iter_rows(values_only=True)], sheet
            if sheet and sheet not in wb.sheetnames:
                raise hk.UserError(f"表里没有「{sheet}」这张工作表，有：" + "、".join(wb.sheetnames))
            best = None
            for name in wb.sheetnames:
                vals = [list(r) for r in wb[name].iter_rows(values_only=True)]
                if not vals:
                    continue
                hd = detect_header(vals)
                sc = len(hd["map"]) if hd else 0
                if best is None or sc > best[0]:
                    best = (sc, name, vals)
            if best is None:
                raise hk.UserError("这个 Excel 是空的")
            return best[2], best[1]
        finally:
            wb.close()
    if suffix == ".xls":
        raise hk.UserError("老版 .xls 读不了，请在 Excel 里另存为 .xlsx 或 .csv 再跑")
    text = read_text_file(f)
    head = next((ln for ln in text.splitlines() if ln.strip()), "")
    delim = "\t" if head.count("\t") > head.count(",") else ","
    reader = csv.reader(io.StringIO(text), delimiter=delim)
    return [list(r) for r in reader], "CSV"


def parse_cell(v):
    """返回 (数值或 None, 状态)：ok / empty / text / bad。"""
    if v is None:
        return None, "empty"
    if isinstance(v, bool):
        return None, "bad"
    if isinstance(v, (int, float)):
        if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
            return None, "bad"
        return float(v), "ok"
    s = str(v).strip()
    if not s or s in ("-", "—", "–", "N/A", "NA", "n/a", "null", "None"):
        return None, "empty"
    n = parse_num(s)
    if n is None:
        return None, "bad"
    raw_clean = re.sub(r"[\s,，¥￥$€£]", "", unicodedata.normalize("NFKC", s))
    return n, ("ok" if raw_clean == s or s.replace(",", "") == raw_clean else "text")


def text_of(v, default=""):
    if v is None:
        return default
    s = str(v).strip()
    return s if s else default


def parse_rows(table, hd):
    """把数据行整理成 dict，记录每行的读表问题。"""
    mapping = hd["map"]
    rows, blanks, bad_cells = [], [], []
    for i in range(hd["row"] + 1, len(table)):
        raw = table[i]
        no = i + 1  # Excel 里看到的那一行
        vals, flags, stats = {}, [], {}
        if all(text_of(c) == "" for c in raw):
            blanks.append(no)
            continue
        for f in FIELDS:
            j = mapping.get(f)
            cells = raw[j] if (j is not None and j < len(raw)) else None
            if f in NUMERIC:
                n, st = parse_cell(cells)
                stats[f] = st
                if st == "bad":
                    flags.append(("✘", f"{LABEL[f]}「{text_of(cells)}」不是数字，按 0 算"))
                    bad_cells.append(no)
                elif st == "text":
                    flags.append(("⚠", f"{LABEL[f]}「{text_of(cells)}」是文本，已按 {fmt_money(n, '')} 读"))
                vals[f] = 0.0 if n is None else n
                if f in ("impressions", "clicks", "orders") and vals[f] is not None:
                    vals[f] = float(round(vals[f]))
            else:
                vals[f] = text_of(cells, "")
        if "sales" in mapping and stats.get("sales") == "empty" and (vals["spend"] > 0 or vals["orders"] > 0):
            flags.append(("⚠", "销售额是空的，ACOS 算不出来（按 0 算）"))
        if "spend" in mapping and stats.get("spend") == "empty" and vals["clicks"] > 0:
            flags.append(("⚠", "花费是空的，CPC、ACOS 会偏小"))
        if "impressions" in mapping and stats.get("impressions") == "empty" and vals["clicks"] > 0:
            flags.append(("⚠", "曝光是空的，CTR 算不出来"))
        vals["no"] = no
        vals["flags"] = flags
        rows.append(vals)
    return rows, blanks, bad_cells


# ---------------- 指标与聚合 ----------------

def metrics(d):
    imp, clicks, spend = d["impressions"], d["clicks"], d["spend"]
    sales, orders = d["sales"], d["orders"]
    return {
        "ctr": safe_div(clicks, imp),
        "cvr": safe_div(orders, clicks),
        "cpc": safe_div(spend, clicks),
        "acos": safe_div(spend, sales),
        "roas": safe_div(sales, spend),
        "cpa": safe_div(spend, orders),
    }


def empty_agg(label):
    return {"label": label, "impressions": 0.0, "clicks": 0.0, "spend": 0.0,
            "sales": 0.0, "orders": 0.0, "rows": 0, "sub": set()}


def add_to(agg, r):
    agg["impressions"] += r["impressions"]
    agg["clicks"] += r["clicks"]
    agg["spend"] += r["spend"]
    agg["sales"] += r["sales"]
    agg["orders"] += r["orders"]
    agg["rows"] += 1


def totals(rows):
    t = empty_agg("合计")
    for r in rows:
        add_to(t, r)
    return t


def group_by(rows, keyfn):
    out = {}
    order = []
    for r in rows:
        k = keyfn(r)
        if k not in out:
            out[k] = empty_agg(k if isinstance(k, str) else k[-1])
            order.append(k)
        add_to(out[k], r)
        if keyfn is not None:
            out[k]["sub"].add(r["no"])
    return [(out[k], k) for k in order]


def high_spend_cut(rows, pct):
    vals = sorted(r["spend"] for r in rows if r["spend"] > 0)
    if not vals:
        return 0.0
    idx = int(len(vals) * (1 - pct / 100.0))
    idx = max(0, min(len(vals) - 1, idx))
    return vals[idx]


def longtail(kw, n=LONGTAIL_WORDS):
    parts = [p for p in re.split(r"[\s\-_/]+", kw.strip()) if p]
    return len(parts) >= n


def fmt_cur(x, opt):
    return fmt_money(x, opt["cur"])


# ---------------- 判定与动作 ----------------

GROUP_NAME = {0: "先省钱", 1: "先省钱", 2: "调结构", 3: "后放量"}
GROUP_HINT = {
    "先省钱": "高花费零转化、ACOS 超目标，先止损，做完整体的花费就能降下来。",
    "调结构": "钱花得不算多，但点击和转化不匹配，改主图、标题、Listing 或价格。",
    "后放量": "表现达标，加预算、提价、拆单独广告组；最后做，别和止损动作混在一起。",
}


def target_of(r):
    if r["keyword"]:
        obj = r["keyword"] + (f"（{r['match']}）" if r["match"] else "")
        return "关键词", obj
    if r["adgroup"]:
        return "广告组", f"{r['campaign']} / {r['adgroup']}"
    return "活动", r["campaign"] or "（未填活动）"


def judge_row(r, opt, tm, tm_ctr, tm_cvr, spend_cut):
    """一条数据行最多给一个主建议，按优先级取。返回 action 或 None。"""
    m = metrics(r)
    clicks, orders, spend = r["clicks"], r["orders"], r["spend"]
    if spend <= 0 and clicks <= 0:
        return None
    level, obj = target_of(r)
    base = {"level": level, "obj": obj, "campaign": r["campaign"], "adgroup": r["adgroup"],
            "keyword": r["keyword"], "match": r["match"], "row_no": r["no"], "m": m,
            "impressions": r["impressions"], "clicks": clicks, "spend": spend,
            "sales": r["sales"], "orders": orders, "save": 0.0}

    zero = orders == 0 and clicks >= opt["min_clicks"]
    # ① 高花费零转化
    if zero and spend >= spend_cut and spend > 0:
        base.update(rule="①", prio="P0", group="先省钱", kind="否定/暂停",
                    save=round(spend, 2),
                    action=f"把「{r['keyword'] or obj}」加为否定精确匹配，或直接暂停这个关键词/广告组",
                    why=f"点击 {clicks:.0f} 次、花费 {fmt_cur(spend, opt)} 一单没出，属于花费前 {opt['spend_pct']:.0f}% 的词")
        return base

    acos = m["acos"]
    enough = clicks >= max(3, opt["min_clicks"] // 2)
    # ② ACOS 超目标（爆表 / 略超）
    if acos is not None and enough and acos > opt["target"] * opt["acos_mult"]:
        save = max(0.0, spend - opt["target"] * r["sales"])
        base.update(rule="②", prio="P1", group="先省钱", kind="降价/否定", save=round(save, 2),
                    action="竞价降 10–15%，或把该词否掉；同时确认匹配方式没有放太宽",
                    why=f"ACOS {fmt_pct(acos)}，是目标 {fmt_pct(opt['target'])} 的 {acos / opt['target']:.1f} 倍，"
                        f"按目标 ACOS 算多花了 {fmt_cur(save, opt)}")
        return base
    if acos is not None and enough and acos > opt["target"]:
        save = max(0.0, spend - opt["target"] * r["sales"])
        base.update(rule="②", prio="P2", group="先省钱", kind="小步降价", save=round(save, 2),
                    action="竞价降 5–10%，观察 7 天，别一次降到底",
                    why=f"ACOS {fmt_pct(acos)}，高于目标 {fmt_pct(opt['target'])}，超出部分约 {fmt_cur(save, opt)}")
        return base

    # ④ CTR 高、CVR 低
    if (m["ctr"] is not None and m["cvr"] is not None and clicks >= opt["min_clicks"]
            and tm_ctr and m["ctr"] >= tm_ctr * 1.5
            and m["cvr"] < max(tm_cvr * 0.5, 0.02)):
        base.update(rule="④", prio="P2", group="调结构", kind="查 Listing/价格",
                    action="查 Listing 五点描述、价格和优惠券、评论数、库存和配送时效",
                    why=f"点击率 {fmt_pct(m['ctr'])} 是整体的 1.5 倍以上，转化率只有 {fmt_pct(m['cvr'])}，"
                        f"人进来了没买，问题多半在详情页或价格")
        return base

    # ③ CTR 低、CVR 高
    if (m["ctr"] is not None and m["cvr"] is not None
            and m["ctr"] < opt["low_ctr"] and m["cvr"] >= max(tm_cvr * 1.2, 0.05)
            and orders >= 2):
        base.update(rule="③", prio="P2", group="调结构", kind="改主图/标题",
                    action="换主图（首图白底 + 场景图），标题前 60 个字符写清卖点和尺寸",
                    why=f"曝光 {fmt_num(r['impressions'])} 次只点进来 {clicks:.0f} 次（CTR {fmt_pct(m['ctr'])}），"
                        f"但转化率 {fmt_pct(m['cvr'])}，词是对的，是素材没吸引力")
        return base

    # ⑥ 长尾词表现好 → 单独建组
    if (r["keyword"] and longtail(r["keyword"], opt["longtail_words"]) and acos is not None
            and acos <= opt["target"] and orders >= opt["scaling_orders"]):
        base.update(rule="⑥", prio="P3", group="后放量", kind="单独建组",
                    action="从现广告组里拆出来单独建组（精准匹配），单独控预算和竞价",
                    why=f"长尾词 {orders:.0f} 单、ACOS {fmt_pct(acos)} 达标，和大词混在一个组里会被大词抢预算")
        return base

    # ⑤ ACOS 低且出单 → 加预算/提价
    if acos is not None and acos <= opt["target"] * opt["low_acos"] and orders >= opt["scaling_orders"]:
        base.update(rule="⑤", prio="P3", group="后放量", kind="加预算/提价",
                    action="竞价提 5–10%，或给所在活动加预算 20–30%",
                    why=f"ACOS {fmt_pct(acos)} 明显低于目标 {fmt_pct(opt['target'])}，出 {orders:.0f} 单，还有加价空间")
        return base
    return None


def verdict_of(agg, opt):
    m = metrics(agg)
    if agg["rows"] == 0:
        return "无数据"
    if agg["orders"] == 0 and agg["clicks"] >= opt["min_clicks"]:
        return "零转化"
    if m["acos"] is None:
        return "无销售额"
    if m["acos"] > opt["target"] * opt["acos_mult"]:
        return "ACOS 超高"
    if m["acos"] > opt["target"]:
        return "ACOS 超目标"
    if m["acos"] <= opt["target"] * opt["low_acos"] and agg["orders"] >= opt["scaling_orders"]:
        return "表现好，可放量"
    return "正常"


def build(rows, opt):
    total = totals(rows)
    tm = metrics(total)
    spend_cut = high_spend_cut(rows, opt["spend_pct"])
    tm_ctr = tm["ctr"] or 0.0
    tm_cvr = tm["cvr"] or 0.0

    actions = []
    for r in rows:
        a = judge_row(r, opt, tm, tm_ctr, tm_cvr, spend_cut)
        if a:
            actions.append(a)

    gorder = {"先省钱": 0, "调结构": 1, "后放量": 2}
    porder = {"P0": 0, "P1": 1, "P2": 2, "P3": 3}
    actions.sort(key=lambda a: (gorder[a["group"]], porder[a["prio"]], -a["save"], -a["spend"]))

    camps = sorted([(agg, k) for agg, k in group_by(rows, lambda r: r["campaign"] or "（未填活动）")],
                   key=lambda x: -x[0]["spend"])
    ags = sorted([(agg, k) for agg, k in group_by(
        rows, lambda r: (r["campaign"] or "（未填活动）", r["adgroup"] or "（未填广告组）"))],
        key=lambda x: -x[0]["spend"])
    kws = sorted([(agg, k) for agg, k in group_by(rows, lambda r: r["keyword"] or "（未填关键词）")],
                 key=lambda x: -x[0]["spend"])

    by_rule = {}
    for a in actions:
        by_rule[a["rule"]] = by_rule.get(a["rule"], 0) + 1
    save_total = sum(a["save"] for a in actions)

    return {"rows": rows, "total": total, "tm": tm, "spend_cut": spend_cut,
            "actions": actions, "camps": camps, "ags": ags, "kws": kws,
            "by_rule": by_rule, "save_total": save_total}


# ---------------- Excel 输出 ----------------

def _head(ws, row, heads, fill="DCE6F1", height=30):
    from openpyxl.styles import Alignment, Font, PatternFill
    for j, h in enumerate(heads, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = height


def _widths(ws, widths):
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def _title(ws, text, sub=None):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=13)
    if sub:
        ws["A2"] = sub
        ws["A2"].font = Font(size=9, color="787878")


def write_xlsx(out, res, opt, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    rows, total, tm = res["rows"], res["total"], res["tm"]
    actions, camps, ags, kws = res["actions"], res["camps"], res["ags"], res["kws"]
    cur = opt["cur"]
    wb = Workbook()

    # ---- 总览 ----
    ws = wb.active
    ws.title = "总览"
    _title(ws, "亚马逊广告诊断总览",
           f"来源 {meta['file']}｜读入 {len(rows)} 条数据行｜目标 ACOS {fmt_pct(opt['target'])}｜"
           f"本机计算，不联网、不上传")
    r = 4
    ws.cell(r, 1, "一、核心指标").font = Font(bold=True, size=12)
    r += 1
    _head(ws, r, ["指标", "数值", "怎么算", "怎么看"])
    kpi = [
        ("曝光", fmt_num(total["impressions"]), "报表里 Impressions 合计", "量级，判断预算够不够"),
        ("点击", fmt_num(total["clicks"]), "报表里 Clicks 合计", "有多少人真的点进来了"),
        ("花费", fmt_cur(total["spend"], opt), "报表里 Spend 合计", "广告费，含税口径按后台"),
        ("销售额", fmt_cur(total["sales"], opt), "报表里 Sales 合计", "广告归因销售额，不是店铺总销售"),
        ("订单", fmt_num(total["orders"]), "报表里 Orders 合计", "广告带来的订单数"),
        ("CTR 点击率", fmt_pct(tm["ctr"], 2), "点击 ÷ 曝光", "低于 0.3% 一般是主图或标题没吸引力"),
        ("CVR 转化率", fmt_pct(tm["cvr"], 2), "订单 ÷ 点击", "低于 5% 要看详情页、价格、评论"),
        ("CPC 单次点击成本", fmt_cur(tm["cpc"], opt), "花费 ÷ 点击", "和类目平均比，贵了先看大词"),
        ("ACOS", fmt_pct(tm["acos"]), "花费 ÷ 销售额", "越低越好；高于目标就是在贴钱"),
        ("ROAS", fmt_ratio(tm["roas"]), "销售额 ÷ 花费", "ACOS 的倒数，3 表示花 1 元带回 3 元"),
        ("单均成本", fmt_cur(tm["cpa"], opt), "花费 ÷ 订单", "出一单要花多少广告费"),
    ]
    for i, (k, v, f, note) in enumerate(kpi, r + 1):
        ws.cell(i, 1, k).font = Font(bold=True)
        ws.cell(i, 2, v)
        ws.cell(i, 3, f)
        c = ws.cell(i, 4, note)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    r = r + 1 + len(kpi)

    r += 1
    ws.cell(r, 1, "二、和目标比").font = Font(bold=True, size=12)
    r += 1
    _head(ws, r, ["项目", "数值", "说明"])
    goal_cap = opt["target"] * total["sales"]
    over = max(0.0, total["spend"] - goal_cap)
    diff = (tm["acos"] - opt["target"]) if tm["acos"] is not None else None
    cmp_rows = [
        ("目标 ACOS", fmt_pct(opt["target"]), "你自己设的目标，判定都用它"),
        ("实际 ACOS", fmt_pct(tm["acos"]), "全表合计算出来的"),
        ("差多少个点", (f"{diff * 100:+.1f} 个百分点" if diff is not None else "—"),
         "正数是超了，负数是低于目标"),
        ("按目标该花多少", fmt_cur(goal_cap, opt), "销售额 × 目标 ACOS"),
        ("实际花费", fmt_cur(total["spend"], opt), "报表合计"),
        ("超出目标的花费", fmt_cur(over, opt), "这次优化最直接能省下来的钱"),
    ]
    for i, (k, v, note) in enumerate(cmp_rows, r + 1):
        ws.cell(i, 1, k).font = Font(bold=True)
        ws.cell(i, 2, v)
        ws.cell(i, 3, note)
    r = r + 1 + len(cmp_rows)

    r += 1
    ws.cell(r, 1, "三、分了多少层").font = Font(bold=True, size=12)
    r += 1
    _head(ws, r, ["层级", "个数", "花费", "说明"])
    layers = [
        ("活动", len(camps), total["spend"], "见「活动」页"),
        ("广告组", len(ags), total["spend"], "见「活动」页下半部分"),
        ("关键词", len(kws), total["spend"], "见「词级」页"),
    ]
    for i, (k, n, s, note) in enumerate(layers, r + 1):
        ws.cell(i, 1, k)
        ws.cell(i, 2, n)
        ws.cell(i, 3, fmt_cur(s, opt))
        ws.cell(i, 4, note)
    r = r + 1 + len(layers)

    r += 1
    ws.cell(r, 1, "四、这次给的判定（阈值可调）").font = Font(bold=True, size=12)
    r += 1
    _head(ws, r, ["判定", "默认阈值", "怎么看"])
    rules = [
        ("高花费", f"花费排前 {opt['spend_pct']:.0f}%", f"现在的分界线是 {fmt_cur(res['spend_cut'], opt)}"),
        ("零转化", f"点击 ≥ {opt['min_clicks']} 且订单 = 0", "有点击没订单，钱在漏"),
        ("ACOS 超目标", f"> 目标 {fmt_pct(opt['target'])}", "利润率被广告吃掉"),
        ("ACOS 爆表", f"> 目标 × {opt['acos_mult']}", "典型在亏钱，必须降或否"),
        ("低 CTR", f"< {fmt_pct(opt['low_ctr'], 2)}", "曝光有、点的人少"),
        ("表现好", f"ACOS ≤ 目标 × {opt['low_acos']} 且订单 ≥ {opt['scaling_orders']}", "可以加价、加预算"),
    ]
    for i, (k, v, note) in enumerate(rules, r + 1):
        ws.cell(i, 1, k).font = Font(bold=True)
        ws.cell(i, 2, v)
        ws.cell(i, 3, note)
    r = r + 1 + len(rules)

    r += 1
    ws.cell(r, 1, "五、动作统计（按优先级）").font = Font(bold=True, size=12)
    r += 1
    _head(ws, r, ["优先级", "类型", "条数", "预计节省（" + cur + "）"])
    stat = []
    kinds = [("P0", "①", "高花费零转化"), ("P1", "②", "ACOS 爆表"),
             ("P2", "②", "ACOS 略超目标"), ("P2", "③", "CTR 低但 CVR 高"),
             ("P2", "④", "CTR 高但 CVR 低"), ("P3", "⑤", "ACOS 低且出单"),
             ("P3", "⑥", "长尾词表现好")]
    for prio, rule, name in kinds:
        hit = [a for a in actions if a["prio"] == prio and a["rule"] == rule]
        if not hit:
            continue
        stat.append([prio, name, len(hit), round(sum(a["save"] for a in hit), 2)])
    for i, row in enumerate(stat, r + 1):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 4:
                c.number_format = '"' + cur + '"#,##0.00'
    r = r + 1 + max(len(stat), 1)
    ws.cell(r + 1, 1, f"预计总节省：{fmt_cur(res['save_total'], opt)}").font = Font(bold=True, size=12)
    ws.cell(r + 2, 1, "这是按现有花费和目标 ACOS 估的，不是承诺；先做 P0/P1，改完观察 7 天再动 P2/P3。")
    ws.cell(r + 2, 1).font = Font(size=9, color="787878")
    _widths(ws, [22, 18, 34, 52])

    # ---- 活动 ----
    ws2 = wb.create_sheet("活动")
    _title(ws2, "按活动和广告组看", "按花费从高到低；判定用和总览同一套阈值")
    r = 4
    ws2.cell(r, 1, "一、活动").font = Font(bold=True, size=12)
    r += 1
    heads = ["活动", "曝光", "点击", "花费", "销售额", "订单", "CTR", "CVR", "CPC", "ACOS",
             "ROAS", "单均成本", "花费占比", "销售额占比", "判定"]
    _head(ws2, r, heads)
    start = r + 1
    for i, (agg, name) in enumerate(camps, start):
        m = metrics(agg)
        vals = [name, agg["impressions"], agg["clicks"], agg["spend"], agg["sales"], agg["orders"],
                fmt_pct(m["ctr"], 2), fmt_pct(m["cvr"], 2), fmt_cur(m["cpc"], opt),
                fmt_pct(m["acos"]), fmt_ratio(m["roas"]), fmt_cur(m["cpa"], opt),
                safe_div(agg["spend"], total["spend"]) or 0,
                safe_div(agg["sales"], total["sales"]) or 0, verdict_of(agg, opt)]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i, j, v)
            if j in (2, 3, 6):
                c.number_format = "#,##0"
            elif j in (4, 5):
                c.number_format = '"' + cur + '"#,##0.00'
            elif j in (13, 14):
                c.number_format = "0.0%"
            c.alignment = Alignment(vertical="top", wrap_text=(j == 1))
        vd = verdict_of(agg, opt)
        if vd in ("ACOS 超高", "零转化"):
            ws2.cell(i, 15).font = Font(color="C00000", bold=True)
        elif vd == "表现好，可放量":
            ws2.cell(i, 15).font = Font(color="1F7A1F", bold=True)
    r = start + len(camps) + 1

    ws2.cell(r, 1, "二、广告组（按花费降序）").font = Font(bold=True, size=12)
    r += 1
    heads2 = ["活动", "广告组", "曝光", "点击", "花费", "销售额", "订单", "CTR", "CVR", "CPC",
              "ACOS", "ROAS", "单均成本", "判定"]
    _head(ws2, r, heads2)
    start2 = r + 1
    for i, (agg, key) in enumerate(ags, start2):
        m = metrics(agg)
        camp, ag = key
        vals = [camp, ag, agg["impressions"], agg["clicks"], agg["spend"], agg["sales"], agg["orders"],
                fmt_pct(m["ctr"], 2), fmt_pct(m["cvr"], 2), fmt_cur(m["cpc"], opt),
                fmt_pct(m["acos"]), fmt_ratio(m["roas"]), fmt_cur(m["cpa"], opt), verdict_of(agg, opt)]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i, j, v)
            if j in (3, 4, 7):
                c.number_format = "#,##0"
            elif j in (5, 6):
                c.number_format = '"' + cur + '"#,##0.00'
            c.alignment = Alignment(vertical="top", wrap_text=j in (1, 2))
    _widths(ws2, [30, 26, 10, 9, 12, 12, 8, 8, 8, 10, 9, 8, 10, 16])
    ws2.freeze_panes = "A5"

    # ---- 词级 ----
    ws3 = wb.create_sheet("词级")
    _title(ws3, "按关键词看（同一关键词跨活动、跨匹配方式合并）",
           f"花费前 {opt['spend_pct']:.0f}% 的分界线是 {fmt_cur(res['spend_cut'], opt)}｜明细见下半部分")
    r = 4
    ws3.cell(r, 1, "一、关键词汇总").font = Font(bold=True, size=12)
    r += 1
    heads3 = ["关键词", "匹配方式", "活动数", "曝光", "点击", "花费", "销售额", "订单",
              "CTR", "CVR", "CPC", "ACOS", "ROAS", "单均成本", "判定"]
    _head(ws3, r, heads3)
    start3 = r + 1
    for i, (agg, name) in enumerate(kws, start3):
        m = metrics(agg)
        matches = sorted({r0["match"] for r0 in rows if (r0["keyword"] or "（未填关键词）") == name and r0["match"]})
        camps_n = len({r0["campaign"] for r0 in rows if (r0["keyword"] or "（未填关键词）") == name})
        vals = [name, "、".join(matches) if matches else "—", camps_n, agg["impressions"],
                agg["clicks"], agg["spend"], agg["sales"], agg["orders"],
                fmt_pct(m["ctr"], 2), fmt_pct(m["cvr"], 2), fmt_cur(m["cpc"], opt),
                fmt_pct(m["acos"]), fmt_ratio(m["roas"]), fmt_cur(m["cpa"], opt), verdict_of(agg, opt)]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(i, j, v)
            if j in (4, 5, 8):
                c.number_format = "#,##0"
            elif j in (6, 7):
                c.number_format = '"' + cur + '"#,##0.00'
            c.alignment = Alignment(vertical="top", wrap_text=j in (1, 2))
    r = start3 + len(kws) + 1

    ws3.cell(r, 1, "二、关键词明细（按花费前 40 行，带活动和广告组）").font = Font(bold=True, size=12)
    r += 1
    heads4 = ["活动", "广告组", "关键词", "匹配方式", "曝光", "点击", "花费", "销售额",
              "订单", "CTR", "CVR", "ACOS", "备注"]
    _head(ws3, r, heads4)
    start4 = r + 1
    detail = sorted(rows, key=lambda x: -x["spend"])[:40]
    for i, x in enumerate(detail, start4):
        m = metrics(x)
        note = "零转化" if (x["orders"] == 0 and x["clicks"] >= opt["min_clicks"]) else ""
        if x["spend"] >= res["spend_cut"] and x["spend"] > 0:
            note = (note + "；" if note else "") + f"花费前 {opt['spend_pct']:.0f}%"
        if m["acos"] is not None and m["acos"] > opt["target"] * opt["acos_mult"]:
            note = (note + "；" if note else "") + "ACOS 爆表"
        vals = [x["campaign"], x["adgroup"], x["keyword"], x["match"], x["impressions"], x["clicks"],
                x["spend"], x["sales"], x["orders"], fmt_pct(m["ctr"], 2), fmt_pct(m["cvr"], 2),
                fmt_pct(m["acos"]), note]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(i, j, v)
            if j in (5, 6, 9):
                c.number_format = "#,##0"
            elif j in (7, 8):
                c.number_format = '"' + cur + '"#,##0.00'
            c.alignment = Alignment(vertical="top", wrap_text=j in (1, 2, 3, 13))
    _widths(ws3, [30, 22, 9, 9, 11, 11, 8, 8, 8, 9, 8, 10, 24])
    ws3.freeze_panes = "A5"

    # ---- 动作清单 ----
    ws4 = wb.create_sheet("动作清单")
    _title(ws4, f"动作清单（{len(actions)} 条，按「先省钱 → 调结构 → 后放量」排序）",
           f"预计可省 {fmt_cur(res['save_total'], opt)}（按现有花费和目标 ACOS 估）｜"
           f"目标 ACOS {fmt_pct(opt['target'])}")
    heads5 = ["序号", "优先级", "分组", "类型", "动作", "层级", "对象", "活动", "广告组", "匹配方式",
              "曝光", "点击", "花费", "销售额", "订单", "CTR", "CVR", "CPC", "ACOS",
              "预计节省", "判定依据", "具体建议"]
    _head(ws4, 4, heads5, fill="FCE4D6")
    fill = {"P0": "FFC7CE", "P1": "FFE699", "P2": "DDEBF7", "P3": "E2EFDA"}
    for i, a in enumerate(actions, 5):
        m = a["m"]
        vals = [i - 4, a["prio"], a["group"], a["rule"], a["kind"], a["level"], a["obj"],
                a["campaign"], a["adgroup"], a["match"], a["impressions"], a["clicks"], a["spend"],
                a["sales"], a["orders"], fmt_pct(m["ctr"], 2), fmt_pct(m["cvr"], 2),
                fmt_cur(m["cpc"], opt), fmt_pct(m["acos"]), a["save"] if a["save"] else 0,
                a["why"], a["action"]]
        for j, v in enumerate(vals, 1):
            c = ws4.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=j in (7, 8, 22, 21))
            if j in (11, 12, 15):
                c.number_format = "#,##0"
            elif j in (13, 14, 20):
                c.number_format = '"' + cur + '"#,##0.00'
        pc = ws4.cell(i, 2)
        pc.fill = PatternFill("solid", fgColor=fill[a["prio"]])
        pc.font = Font(bold=True)
        ws4.cell(i, 1).alignment = Alignment(horizontal="center", vertical="top")
    _widths(ws4, [6, 8, 9, 6, 15, 8, 30, 26, 20, 10, 9, 8, 11, 11, 7, 8, 8, 10, 9, 12, 46, 48])
    ws4.freeze_panes = "A5"
    if not actions:
        ws4.cell(5, 6, "这次没抓到明显问题：要么数据太少，要么阈值设得宽。把 --target-acos 调高、"
                       "--min-clicks 调低再跑一次看看。").font = Font(color="C00000", bold=True)

    wb.save(str(out))


# ---------------- Word 输出 ----------------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.0)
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
        f.line_spacing = 1.35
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

    def table(self, head, rows, widths, size=9):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                if j >= len(widths):
                    continue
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


def now_text(a, opt):
    m = a["m"]
    bits = [f"曝光 {fmt_num(a['impressions'])}", f"点击 {fmt_num(a['clicks'])}",
            f"花费 {fmt_cur(a['spend'], opt)}", f"销售额 {fmt_cur(a['sales'], opt)}",
            f"订单 {fmt_num(a['orders'])}", f"CTR {fmt_pct(m['ctr'], 2)}",
            f"CVR {fmt_pct(m['cvr'], 2)}", f"ACOS {fmt_pct(m['acos'])}"]
    return "｜".join(bits)


def write_docx(out, res, opt, meta):
    d = Doc()
    total, tm, actions = res["total"], res["tm"], res["actions"]
    d.p("亚马逊广告优化清单", 20, "黑体", True, center=True, after=2)
    d.p(f"来源 {meta['file']}｜{len(res['rows'])} 条数据行｜目标 ACOS {fmt_pct(opt['target'])}｜"
        f"本机计算，不联网、不上传", 9.5, color=(110, 110, 110), center=True, after=10)

    d.h("一、结论速览")
    d.p(f"这次一共花了 {fmt_cur(total['spend'], opt)}，带回 {fmt_cur(total['sales'], opt)} 销售额、"
        f"{fmt_num(total['orders'])} 单，整体 ACOS {fmt_pct(tm['acos'])}、ROAS {fmt_ratio(tm['roas'])}、"
        f"单均成本 {fmt_cur(tm['cpa'], opt)}。", after=3)
    goal_cap = opt["target"] * total["sales"]
    over = max(0.0, total["spend"] - goal_cap)
    d.p(f"按目标 ACOS {fmt_pct(opt['target'])} 算，这些销售额花 {fmt_cur(goal_cap, opt)} 就够了，"
        f"实际多花了 {fmt_cur(over, opt)}。整张清单 {len(actions)} 条动作，"
        f"按现在的数估能省 {fmt_cur(res['save_total'], opt)}。", after=3)
    d.hint("估算是按现有花费和目标 ACOS 推的，不是承诺；执行后看 7 天的实际 ACOS 再决定下一步。")

    groups = (("先省钱", "二、先省钱：停掉明显在漏钱的"), ("调结构", "三、再调结构：钱不多但点击和转化不匹配"),
              ("后放量", "四、后放量：达标的加预算、提价、拆组"))
    for gname, title in groups:
        d.h(title)
        d.p(GROUP_HINT[gname], 9.5, color=(110, 110, 110), after=4)
        sub = [a for a in actions if a["group"] == gname]
        if not sub:
            d.p("这次没有这一类问题。", after=4)
            continue
        rows = []
        for i, a in enumerate(sub, 1):
            rows.append([str(i), a["prio"], a["obj"], now_text(a, opt),
                         f"{a['action']}。〔{a['why']}〕",
                         fmt_cur(a["save"], opt) if a["save"] else "—"])
        d.table(["#", "优先级", "对象", "现状数字", "建议动作（判定依据）", "预计节省"],
                rows, [0.8, 1.2, 3.0, 5.0, 4.8, 1.4], 8.5)

    d.h("五、执行顺序")
    d.p("1. 先做 P0：高花费零转化的词加否定精确匹配或暂停，当天就能止住花费。", after=2)
    d.p("2. 再做 P1：ACOS 爆表的降 10–15% 竞价，或换更窄的匹配方式；一次别改太多词。", after=2)
    d.p("3. 隔 7 天看数据，再动 P2：改主图、标题、Listing、价格这类要动手改页面的。", after=2)
    d.p("4. 最后做 P3：加预算、提价、拆单独广告组；加完盯 3 天 ACOS，涨过目标就收回。", after=2)
    d.p("5. 每次只改一个变量，改完记下日期和改动，否则分不清是哪个动作起的作用。", after=2)

    d.h("六、口径和注意")
    d.p("指标口径：CTR = 点击 ÷ 曝光；CVR = 订单 ÷ 点击；CPC = 花费 ÷ 点击；"
        "ACOS = 花费 ÷ 销售额；ROAS = 销售额 ÷ 花费；单均成本 = 花费 ÷ 订单。", after=2)
    d.p(f"判定阈值：目标 ACOS {fmt_pct(opt['target'])}；高花费 = 花费前 {opt['spend_pct']:.0f}%"
        f"（这次的分界线 {fmt_cur(res['spend_cut'], opt)}）；零转化 = 点击 ≥ {opt['min_clicks']} 且订单 = 0；"
        f"低 CTR < {fmt_pct(opt['low_ctr'], 2)}；ACOS 爆表 > 目标 × {opt['acos_mult']}；"
        f"表现好 ≤ 目标 × {opt['low_acos']} 且订单 ≥ {opt['scaling_orders']}。", after=2)
    d.hint(DISCLAIM)
    d.save(out)


# ---------------- 命令 ----------------

def make_opts(a):
    target = parse_rate(getattr(a, "target_acos", None), TARGET_ACOS, "--target-acos")
    if target is None:
        target = TARGET_ACOS
    if target <= 0 or target > 5:
        raise hk.UserError("--target-acos 请在 0–100% 之间，比如 0.25 或 25%")
    pct = getattr(a, "high_spend", None)
    if pct is None:
        pct = HIGH_SPEND_PCT
    else:
        try:
            pct = float(str(pct).rstrip("%"))
        except ValueError:
            raise hk.UserError(f"--high-spend 看不懂：{a.high_spend}（写 20 表示前 20%）")
    if not 0 < pct <= 100:
        raise hk.UserError("--high-spend 请在 0–100 之间")
    low_ctr = parse_rate(getattr(a, "low_ctr", None), LOW_CTR, "--low-ctr")
    mult = getattr(a, "acos_mult", None)
    try:
        mult = ACOS_MULT if mult is None else float(mult)
    except ValueError:
        raise hk.UserError(f"--acos-mult 看不懂：{a.acos_mult}")
    if mult <= 1:
        raise hk.UserError("--acos-mult 要大于 1，比如 1.5")
    min_clicks = getattr(a, "min_clicks", None)
    min_clicks = MIN_CLICKS if min_clicks is None else int(min_clicks)
    if min_clicks < 1:
        raise hk.UserError("--min-clicks 至少是 1")
    orders = getattr(a, "scaling_orders", None)
    orders = SCALING_ORDERS if orders is None else int(orders)
    words = getattr(a, "longtail_words", None)
    words = LONGTAIL_WORDS if words is None else int(words)
    cur = getattr(a, "currency", None) or "$"
    return {"target": target, "spend_pct": pct, "low_ctr": low_ctr, "acos_mult": mult,
            "min_clicks": min_clicks, "scaling_orders": orders, "longtail_words": words,
            "low_acos": LOW_ACOS_MULT, "cur": cur}


def cmd_analyze(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    opt = make_opts(a)
    table, sheet_name = load_table(f, a.sheet)
    hd = detect_header(table)
    if hd is None:
        raise hk.UserError("认不出表头：至少要有一行同时有「曝光/点击/花费/销售额/订单」里的两列，"
                           "且列名能认出来。先跑 check 看看哪列没认上。")
    missing = [f for f in REQUIRED if f not in hd["map"]]
    if missing:
        raise hk.UserError("缺列：" + "、".join(LABEL[m] for m in missing)
                           + "。这一列算不了，请从后台导出带这列的报表（关键词报告里有）")
    rows, blanks, _ = parse_rows(table, hd)
    if not rows:
        raise hk.UserError("表里没有数据行，只有表头或空行")
    res = build(rows, opt)
    meta = {"file": f.name, "sheet": sheet_name, "header_row": hd["row"] + 1,
            "missing": [LABEL[m] for m in NICE if m not in hd["map"]]}
    opt["meta"] = meta

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path(".")
    xl = hk.new_path(out_dir / "广告诊断.xlsx")
    dc = hk.new_path(out_dir / "优化清单.docx")
    write_xlsx(xl, res, opt, meta)
    write_docx(dc, res, opt, meta)

    total, tm = res["total"], res["tm"]
    print(f"读入 {f.name}（工作表「{sheet_name}」）：表头第 {meta['header_row']} 行，数据 {len(rows)} 行"
          + (f"，跳过整行空白 {len(blanks)} 行" if blanks else ""))
    if meta["missing"]:
        print("⚠ 没认出这些列：" + "、".join(meta["missing"])
              + "（这几层的汇总会写成「未填…」，相关指标显示「—」）")
    bad_rows = [r for r in rows if r["flags"]]
    if bad_rows:
        print(f"⚠ 有 {len(bad_rows)} 行数值要处理过（文本金额按数字读、读不出的按 0 算），"
              f"合计前请用 check 看一眼")
    print(f"合计：曝光 {fmt_num(total['impressions'])}｜点击 {fmt_num(total['clicks'])}｜"
          f"花费 {fmt_cur(total['spend'], opt)}｜销售额 {fmt_cur(total['sales'], opt)}｜"
          f"订单 {fmt_num(total['orders'])}")
    print(f"CTR {fmt_pct(tm['ctr'], 2)}｜CVR {fmt_pct(tm['cvr'], 2)}｜"
          f"CPC {fmt_cur(tm['cpc'], opt)}｜ACOS {fmt_pct(tm['acos'])}｜ROAS {fmt_ratio(tm['roas'])}｜"
          f"单均成本 {fmt_cur(tm['cpa'], opt)}")
    goal_cap = opt["target"] * total["sales"]
    print(f"目标 ACOS {fmt_pct(opt['target'])}：按目标该花 {fmt_cur(goal_cap, opt)}，"
          f"超出 {fmt_cur(max(0.0, total['spend'] - goal_cap), opt)}")
    cnt = {}
    for x in res["actions"]:
        cnt[x["prio"]] = cnt.get(x["prio"], 0) + 1
    print("动作：" + "｜".join(f"{k} {cnt.get(k, 0)} 条" for k in ("P0", "P1", "P2", "P3"))
          + f"，预计可省 {fmt_cur(res['save_total'], opt)}")
    print(f"已存：{xl}")
    print(f"已存：{dc}")
    print("下一步：先做 P0/P1 止损，P2 改页面，P3 放量；改完观察 7 天再跑一次。")
    return 0


def cmd_check(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    table, sheet_name = load_table(f, a.sheet)
    hd = detect_header(table)
    print(f"文件：{f.name}（工作表「{sheet_name}」）")
    if hd is None:
        print("✘ 认不出表头：前 15 行里没有一行能认出 4 列以上（曝光、点击、花费、销售额、订单、"
              "活动、广告组、关键词）。")
        print("   把表头改成一行、一列一个字段再跑；关键词报告的表头一般都能直接认。")
        return 2
    mapping = hd["map"]
    print(f"读入 {len(table)} 行 × {max(len(r) for r in table) if table else 0} 列（含表头），"
          f"表头在第 {hd['row'] + 1} 行")
    print("认出：" + "，".join(f"{LABEL[f]}←{text_of(table[hd['row']][j])}"
                              for f, j in sorted(mapping.items(), key=lambda x: x[1])))
    issues, hard = [], 0

    for f2 in REQUIRED:
        if f2 not in mapping:
            issues.append((0, "✘", f"缺「{LABEL[f2]}」列，没法算指标"))
            hard += 1
    if "impressions" not in mapping:
        issues.append((0, "⚠", "没有「曝光」列，CTR 算不了"))
    if "orders" not in mapping:
        issues.append((0, "⚠", "没有「订单」列，CVR 和放量类规则用不了"))
    if "sales" not in mapping:
        issues.append((0, "⚠", "没有「销售额」列，ACOS、ROAS 算不了"))
    for f2 in ("campaign", "adgroup", "keyword"):
        if f2 not in mapping:
            issues.append((0, "⚠", f"没有「{LABEL[f2]}」列，三层汇总里这一层会合成「未填{label_of(f2)}」"))

    rows, blanks, _ = parse_rows(table, hd)
    seen = {}
    for r in rows:
        no = r["no"]
        for level, msg in r["flags"]:
            issues.append((no, level, msg))
            if level == "✘":
                hard += 1
        for f2 in NUMERIC:
            if f2 in mapping and r.get(f2, 0) < 0:
                issues.append((no, "✘", f"{LABEL[f2]}是负数（{fmt_money(r[f2], '')}），核对一下导出口径"))
                hard += 1
        if "impressions" in mapping and "clicks" in mapping and r["clicks"] > r["impressions"] > 0:
            issues.append((no, "✘", f"点击 {fmt_num(r['clicks'])} 大于曝光 {fmt_num(r['impressions'])}，两列可能错位"))
            hard += 1
        if "orders" in mapping and "clicks" in mapping and r["orders"] > r["clicks"] > 0:
            issues.append((no, "⚠", f"订单 {fmt_num(r['orders'])} 大于点击 {fmt_num(r['clicks'])}，看看是不是多个 SKU 合在一起"))
        if "spend" in mapping and "clicks" in mapping and r["spend"] > 0 and r["clicks"] == 0:
            issues.append((no, "⚠", f"有花费 {fmt_cur(r['spend'], '$')} 但点击是 0，可能字段错位"))
        if ("orders" in mapping and "sales" in mapping and r["orders"] > 0 and r["sales"] == 0
                and not any("销售额是空的" in m for _, m in r["flags"])):
            issues.append((no, "⚠", "有订单但销售额是 0，核对一下是不是漏填了"))
        if "impressions" in mapping and r["impressions"] == 0 and (r["spend"] > 0 or r["clicks"] > 0):
            issues.append((no, "⚠", "曝光是 0，但有点击或花费，核对一下"))
        id_cols = [f for f in ("campaign", "adgroup", "keyword", "match") if f in mapping]
        key = tuple((r[f] or "").lower() for f in id_cols)
        if len(id_cols) >= 2 and all(key):
            seen.setdefault(key, []).append(no)
    for key, nos in seen.items():
        if len(nos) > 1:
            same = "+".join(LABEL[f] for f in id_cols)
            issues.append((nos[1], "⚠", f"和前面重复：第 {'、'.join(str(n) for n in nos[:-1])} 行是同一条"
                                        f"（{same}一样），会重复计入汇总"))

    if blanks:
        issues.append((blanks[0], "·", f"整行是空的，已跳过（共 {len(blanks)} 行：第 "
                                       + "、".join(str(n) for n in blanks[:6])
                                       + (" 等" if len(blanks) > 6 else "") + " 行）"))

    if issues:
        for no, level, msg in issues[:80]:
            prefix = f"第 {no} 行：" if no else ""
            print(f"{level} {prefix}{msg}")
        if len(issues) > 80:
            print(f"……还有 {len(issues) - 80} 条，先按上面这些改")
    n_bad = sum(1 for _, l, _ in issues if l == "✘")
    n_warn = sum(1 for _, l, _ in issues if l == "⚠")
    n_info = sum(1 for _, l, _ in issues if l == "·")
    print(f"合计：{len(rows)} 行数据，✘ {n_bad} 处，⚠ {n_warn} 处，· {n_info} 处")
    if n_bad:
        print("结论：有硬伤，先改上面标 ✘ 的再 analyze（不改也能跑，但那些行会按 0 算或跳过）。")
        return 2
    if n_warn:
        print("结论：能跑 analyze。⚠ 的部分会在报告里按 0 算或标出来，不影响出结果。")
    else:
        print("结论：表很干净，直接 analyze。")
    return 0


def label_of(f):
    return {"campaign": "活动", "adgroup": "广告组", "keyword": "关键词"}.get(f, LABEL[f])


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读广告报表、能写诊断表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写优化清单")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传广告数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


# ---------------- 示例数据 ----------------

PLAN = [
    ("SP-手动-核心词-水壶", "水壶-大词", [
        ("water bottle", "broad"), ("water bottle", "phrase"), ("water bottle", "exact"),
        ("sports water bottle", "exact"), ("gym water bottle", "broad"),
        ("large water bottle", "phrase"), ("bottle", "phrase"),
        ("water bottle with straw", "broad"), ("gallon water bottle", "exact"),
        ("portable water bottle", "phrase"),
    ]),
    ("SP-手动-核心词-水壶", "水壶-材质词", [
        ("insulated water bottle", "exact"), ("insulated water bottle", "broad"),
        ("stainless steel water bottle", "phrase"), ("bpa free water bottle", "phrase"),
        ("leak proof water bottle", "broad"), ("double wall water bottle", "exact"),
        ("vacuum insulated bottle", "phrase"), ("plastic water bottle", "broad"),
        ("glass water bottle", "exact"), ("eco friendly water bottle", "phrase"),
        ("silicone water bottle", "broad"), ("steel bottle", "exact"),
    ]),
    ("SP-手动-核心词-水壶", "水壶-竞品词", [
        ("hydro flask water bottle", "phrase"), ("yeti water bottle", "phrase"),
        ("owala water bottle", "exact"), ("stanley water bottle", "exact"),
        ("iron flask water bottle", "broad"), ("simple modern water bottle", "phrase"),
        ("thermoflask water bottle", "broad"), ("bottle brand comparison", "broad"),
    ]),
    ("SP-手动-长尾词-水壶", "水壶-长尾", [
        ("stainless steel water bottle 32 oz", "exact"),
        ("insulated water bottle with straw", "exact"),
        ("1 gallon water bottle", "exact"),
        ("water bottle with time marker", "broad"),
        ("double wall vacuum water bottle", "phrase"),
        ("32 oz insulated water bottle with lid", "exact"),
        ("water bottle for gym", "phrase"), ("water bottle for kids", "broad"),
        ("hiking water bottle", "exact"), ("travel water bottle", "broad"),
    ]),
    ("SP-手动-长尾词-水壶", "水壶-场景词", [
        ("kids water bottle", "phrase"), ("school water bottle", "exact"),
        ("office water bottle", "broad"), ("cycling water bottle", "phrase"),
        ("camping water bottle", "exact"), ("water bottle for school kids", "phrase"),
        ("sports gym bottle", "broad"), ("water bottle for running", "exact"),
        ("yoga water bottle", "broad"), ("beach water bottle", "phrase"),
        ("water bottle for travel", "exact"), ("water bottle 24 oz", "phrase"),
    ]),
    ("SP-自动-水壶", "自动-紧密", [
        ("close-match", "auto"), ("loose-match", "auto"),
        ("substitutes", "auto"), ("complements", "auto"),
    ]),
    ("SP-自动-水壶", "自动-宽泛", [
        ("close-match", "auto"), ("loose-match", "auto"),
    ]),
    ("SB-品牌-水壶", "品牌-水壶", [
        ("aquakit water bottle", "exact"), ("aquakit bottle", "phrase"),
        ("aquakit", "exact"), ("aquakit water bottle 32oz", "broad"),
        ("aquakit insulated bottle", "phrase"), ("aquakit official", "exact"),
    ]),
]

# 故意埋的问题：(关键词, 匹配方式) → 覆盖后的数字
PLANT = {
    ("water bottle", "broad"): (14200, 158, 236.40, 0.0, 0),
    ("gym water bottle", "broad"): (6100, 96, 104.35, 0.0, 0),
    ("sports water bottle", "exact"): (5200, 74, 88.80, 92.10, 3),
    ("gallon water bottle", "exact"): (3900, 52, 61.20, 64.80, 2),
    ("1 gallon water bottle", "exact"): (9000, 21, 25.20, 108.00, 4),
    ("bottle", "phrase"): (3000, 90, 44.10, 240.00, 3),
    ("insulated water bottle", "exact"): (8200, 126, 109.62, 560.00, 8),
    ("stainless steel water bottle 32 oz", "exact"): (2400, 36, 32.40, 171.00, 3),
    ("bpa free water bottle", "phrase"): (0, 0, 0.0, None, 0),
    ("leak proof water bottle", "broad"): (4600, 55, "$86.20", "1,024.80", 4),
    ("glass water bottle", "exact"): (2600, 38, 30.40, None, 1),
}


def sample_rows():
    rng = random.Random(98211)
    rows = []
    for camp, ag, kws in PLAN:
        for kw, match in kws:
            imp = rng.choice([900, 1300, 1800, 2400, 3100, 4200, 5600, 7200, 8800, 10500])
            ctr = rng.uniform(0.0035, 0.0155)
            clicks = max(1, round(imp * ctr))
            cpc = round(rng.uniform(0.42, 1.05), 2)
            spend = round(clicks * cpc, 2)
            price = round(rng.uniform(24.0, 33.0), 2)
            cvr = rng.uniform(0.03, 0.14)
            orders = int(clicks * cvr)
            if clicks >= 25 and orders == 0 and rng.random() < 0.25:
                orders = 1
            sales = round(orders * price, 2)
            if (kw, match) in PLANT:
                imp, clicks, spend, sales, orders = PLANT[(kw, match)]
            rows.append([camp, ag, kw, match, imp, clicks, spend, sales, orders])
    return rows


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = hk.new_path(Path(a.out).expanduser() if a.out else Path("广告报表.xlsx"))
    rows = sample_rows()
    if not 60 <= len(rows) <= 100:
        raise hk.UserError(f"示例行数 {len(rows)} 不在 60–100，先调整 PLAN")
    wb = Workbook()
    ws = wb.active
    ws.title = "广告报表"
    # 表头故意中英混排，用来试 check 能不能认
    head = ["Campaign", "广告组", "Keyword", "Match Type", "曝光", "点击", "Spend", "销售额", "订单"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 26
    for i, row in enumerate(rows, 2):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j in (5, 6, 9):
                c.number_format = "#,##0"
            elif j in (7, 8) and isinstance(v, (int, float)):
                c.number_format = '"$"#,##0.00'
            elif j in (7, 8) and isinstance(v, str):
                c.number_format = "@"
    widths = [26, 16, 40, 11, 10, 9, 12, 12, 8]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"
    wb.save(str(out))
    print(f"已存：{out}（{len(rows)} 行 × {len(head)} 列）")
    print("表头故意中英混排：Campaign / 广告组 / Keyword / Match Type / 曝光 / 点击 / Spend / 销售额 / 订单")
    print("里面埋了这些问题：")
    print("  · 高花费零转化：water bottle（broad）$236.40、gym water bottle（broad）$104.35")
    print("  · ACOS 爆表：sports water bottle（exact）约 96%、gallon water bottle（exact）约 94%")
    print("  · 点击率极低但转化好：1 gallon water bottle（exact），CTR 0.23%、CVR 19%")
    print("  · 点击率高但转化差：bottle（phrase），CTR 3.0%、CVR 3.3%")
    print("  · 金额是文本（leak proof water bottle）、销售额为空（glass water bottle）、曝光为 0（bpa free water bottle）各一处")
    print("\n接着跑：check 广告报表.xlsx　然后　analyze 广告报表.xlsx --target-acos 0.25")
    return 0


def main(argv=None):
    hk.cmd_doctor = doctor
    # 开发时 hk_route 在 _common 里，references/routes.json 在本技能目录：指回来，find/list 才能用
    hk.ROOT = Path(__file__).resolve().parent.parent
    p = argparse.ArgumentParser(prog="aa.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)

    c = s.add_parser("sample", help="造一份带问题的示例广告报表")
    c.add_argument("--out", help="输出文件名（默认 广告报表.xlsx）")

    c = s.add_parser("check", help="校验表头、数值、空行、重复，逐条报告")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里指定工作表")

    c = s.add_parser("analyze", help="诊断：算指标、按三层汇总、出 Excel 和 Word")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里指定工作表")
    c.add_argument("--target-acos", help="目标 ACOS，默认 0.25（写 25%% 也行）")
    c.add_argument("--high-spend", help="花费前百分之多少算高花费，默认 20")
    c.add_argument("--min-clicks", type=int, help="零转化至少要几次点击，默认 10")
    c.add_argument("--low-ctr", help="低点击率阈值，默认 0.003（0.3%%）")
    c.add_argument("--acos-mult", type=float, help="ACOS 超过目标几倍算爆表，默认 1.5")
    c.add_argument("--scaling-orders", type=int, help="至少几单才谈放量，默认 2")
    c.add_argument("--longtail-words", type=int, help="关键词拆出几个词算长尾，默认 3")
    c.add_argument("--currency", help="输出用的货币符号，默认 $")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "analyze": cmd_analyze}, argv)


if __name__ == "__main__":
    hk.cmd_doctor = doctor
    sys.exit(main())
