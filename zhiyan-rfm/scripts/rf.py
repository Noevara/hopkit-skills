"""客户分层·RFM 分析：读订单表（客户、订单号、日期、金额），按客户算 R（最近一次购买距参考日
多少天）、F（购买次数）、M（累计金额），用分位打 1–5 分，分成 8 类客户，出《客户分层.xlsx》
（客户明细、各层汇总、口径）和《运营建议.docx》（每层人数/金额占比、该做什么、不该做什么、
要补的数据）；另查数据质量（缺列、客户空、日期认不出、金额非数字/负数、重复订单号）。
全部在本机算，不联网、不调模型、不上传订单。"""
from __future__ import annotations

import argparse
import csv
import io
import math
import random
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("报告只按这张订单表里的数算，不补数、不猜数。参考日取的是表里最近一笔订单的日期，"
            "不是运行当天的日期；换一份数据，参考日和窗口会跟着变，对照的时候先看清这两个数。")

ROLE_NAME = {"customer": "客户", "order_id": "订单号", "date": "日期", "amount": "金额"}
ROLE_ORDER = ["order_id", "date", "amount", "customer"]
DISPLAY = ["customer", "order_id", "date", "amount"]

ALIASES = {
    "order_id": ["订单编号", "订单编码", "订单号码", "交易单号", "订单号", "单号", "订单id", "订单ID",
                 "流水号", "orderid", "order_id", "order no", "订单"],
    "date": ["下单日期", "订单日期", "下单时间", "交易时间", "成交时间", "支付时间", "购买时间",
             "消费时间", "创建时间", "订单时间", "日期", "时间", "date", "time"],
    "amount": ["订单金额", "实付金额", "成交金额", "支付金额", "付款金额", "应付金额", "商品金额",
               "消费金额", "合计金额", "实收金额", "金额", "实付", "销售额", "amount", "total"],
    "customer": ["客户名称", "客户姓名", "买家昵称", "买家名称", "会员名称", "客户", "买家", "会员",
                 "顾客", "消费者", "用户名", "customer", "buyer", "client"],
}
EXCLUDE = ["备注", "说明", "状态", "类型", "渠道", "来源", "商品", "品类", "数量", "单价", "折扣",
           "地址", "电话", "手机", "时间差"]

SEG_ORDER = ["重要价值", "重要保持", "重要发展", "重要挽留", "一般价值", "一般保持", "一般发展", "流失"]

GUIDES = {
    "重要价值": {
        "do": ["一对一维护：固定对接人，季度回访一次，合同到期、换季、上新这些节点提前打招呼。",
               "给专属权益：优先发货、专属价、老客专场，把「你不一样」做实，而不是每次发券。",
               "交叉推荐：按他买过的品类推关联品，一次不超过两个，先小单试。",
               "让他带客：转介绍、案例授权、真实评价，比投广告便宜，也更容易成。"],
        "dont": ["别用大额折扣去「促」——本来就会买，券只是纯让利。",
                 "别群发大促短信和通用券，掉客单价，也伤关系。",
                 "别频繁换对接人，交接一次掉一次信任。"],
        "watch": "复购间隔有没有变长、客单价有没有掉、是不是只买一个品类。",
    },
    "重要保持": {
        "do": ["定向唤回：按上次买的品类做补货提醒（耗材、季节品），一句「上次那批快用完了吧」比群发管用。",
               "老客专享：只给这一层的回归礼，限本人、限时间，别做成公开券。",
               "先查原因：断货、交付延误、换了采购、价格变了，查清比发券重要。"],
        "dont": ["别当新客发首单券，钱花了也未必回。",
                 "别只在大促群发——这层人对「被区别对待」最敏感。",
                 "别一次给到底价，先给权益，再谈价格。"],
        "watch": "唤回率（发出去多少人回来）和回来后的第二单。",
    },
    "重要发展": {
        "do": ["提频次：周期购、订阅、组合装、第二单券，把一次性大单变成稳定复购。",
               "按大单的品类横向扩：同品类不同规格、配套件、耗材，比推新品更容易成。",
               "摸清决策人，把个人客户往账户客户走——对公、开票、账期，锁住后面的单。"],
        "dont": ["别一上来降价，金额高说明认你，先把下单路径缩短。",
                 "别把一次性项目单当成稳定需求去备货、去排产。"],
        "watch": "单客年订单数、第二单转化、大单是不是一次性的。",
    },
    "重要挽留": {
        "do": ["人工回访：问清为什么不来（价格、质量、售后、换了供应商），一次电话胜过十张券。",
               "给回归礼：限时、限本人、金额和上次订单挂钩，别给通用券。",
               "先查售后和投诉记录，把问题解决掉再谈复购。"],
        "dont": ["别群发大促信息，容易被当垃圾短信，也显得不重视。",
                 "别只给通用券——这层人缺的不是那几块钱。",
                 "别在原因没查清前反复触达，越推越烦。"],
        "watch": "回访接通率、唤回率、流失原因分布。",
    },
    "一般价值": {
        "do": ["提客单价：满减、套装、加购、升级款，一次加一点，别指望一步到位。",
               "保持频次：固定周期的小额优惠，节奏别断。",
               "用内容做连带：搭配清单、使用场景，比硬推有效。"],
        "dont": ["别硬推高价新品，先从小额加购开始。",
                 "别给大额补贴，这层人对价格最敏感，容易只在有券时买。"],
        "watch": "客单价、连带率、对大促的依赖度。",
    },
    "一般发展": {
        "do": ["拉第二次购买：首复购券、新手引导，首单后 7 天内再触达一次。",
               "走自动化：短信、公众号、邮件，低成本跑量，别上人工。",
               "用低价引流款做入口，再引导到主推款。"],
        "dont": ["别投入人工一对一，算不过账。",
                 "别在没复购之前就上会员权益，成本收不回来。"],
        "watch": "二次购买率、首单到二单的天数。",
    },
    "一般保持": {
        "do": ["低成本唤回：自动化短信、邮件、公众号，一年两三次就够。",
               "给低价引流款加小额券，别给大额。",
               "分清是价格型还是品类型，价格型只在大促触达。"],
        "dont": ["别给大额券，频次高的低价客户最容易薅。",
                 "别花人工时间，投入产出不划算。"],
        "watch": "唤回成本、唤回后的客单价。",
    },
    "流失": {
        "do": ["先算值不值得：历史金额 × 可能的唤回率，低于触达成本就放弃。",
               "做一次低成本触达测试（短信或邮件），不回来就降到一年一次。",
               "从流失客户里找共性：是不是都来自某个渠道、都买过某个品类。"],
        "dont": ["别持续投入，也别把他们算进活跃客户数。",
                 "别用「最后一天」这类话术反复轰炸，伤品牌。"],
        "watch": "自然回流率和流失原因，别只看单次唤回率。",
    },
}

SEG_RULE = [
    ("重要价值", "高", "高", "高", "最近买、买得多、花得多，是现在的现金牛"),
    ("重要保持", "低", "高", "高", "以前买得多、花得多，最近没来，要唤回"),
    ("重要发展", "高", "低", "高", "最近买过、金额高但次数少，有提频空间"),
    ("重要挽留", "低", "低", "高", "金额高但很久没买、次数也少，流失就亏了"),
    ("一般价值", "高", "高", "低", "最近买、买得勤，但金额小"),
    ("一般保持", "低", "高", "低", "以前买得勤、金额小，最近没来"),
    ("一般发展", "高", "低", "低", "刚买过一两次、金额小，还在观望"),
    ("流失", "低", "低", "低", "很久没买、次数少、金额小"),
]

EXTRA_CHECKS = [
    (["退款", "退货", "状态", "作废", "取消"], "订单状态 / 退款标记",
     "现在分不出成交、退款、取消，M 会偏高，F 也会把退掉的单算进去。"),
    (["渠道", "来源", "门店", "平台", "店铺", "店铺名"], "渠道 / 来源",
     "拆不开线上线下的客户，也没法按渠道给不同的运营动作。"),
    (["品类", "商品", "产品", "sku", "SKU", "类目", "货号"], "商品 / 品类",
     "说不出高价值客户在买什么，运营动作只能停在「多买」这种空话上。"),
    (["成本", "毛利", "进价", "利润"], "成本 / 毛利",
     "只能按金额分层，看不出谁真赚钱；大额低毛利的客户会被高估。"),
    (["优惠", "折扣", "券", "满减"], "优惠金额",
     "看不出谁是靠折扣拉来的，券的成本也算不进客户价值。"),
    (["手机", "电话", "微信", "邮箱", "联系"], "联系方式",
     "名单出来了也触达不到；补上才能做短信、企微、邮件。"),
    (["会员", "注册", "开卡", "首单", "入会"], "注册 / 开卡时间",
     "分不出新客老客，算不了新客占比和留存。"),
]

MONTH_DAYS = (7, 30, 90, 180)


# ---------- 通用小工具 ----------

def dw(s):
    """显示宽度：中文算 2"""
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    if not rows:
        return
    widths = [max(dw(h), *(dw(r[i]) for r in rows)) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0)) for i, v in enumerate(r)))


def fmt_num(x, nd=0):
    if x is None:
        return "—"
    return f"{x:,.{nd}f}"


def fmt_money(x):
    if x is None:
        return "—"
    if abs(x - round(x)) < 0.005:
        return f"{x:,.0f}"
    return f"{x:,.2f}"


def fmt_pct(x, nd=1):
    if x is None:
        return "—"
    return f"{x * 100:.{nd}f}%"


def half_up(x):
    return int(math.floor(x + 0.5))


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def unit_of(h):
    s = str(h or "")
    if "亿元" in s:
        return 1e8
    if "千元" in s:
        return 1e3
    if "万元" in s or "万" in s:
        return 1e4
    return 1


def detect_columns(headers):
    """按表头认列：先精确匹配，再按最长别名匹配，避免「订单金额」被当成订单号"""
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
            if i in used or not h or any(t.lower() in h for t in EXCLUDE):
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


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:12]):
        cols = detect_columns(r)
        score = len(cols) * 2 + (3 if "amount" in cols else 0) + (2 if "customer" in cols else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = unicodedata.normalize("NFKC", str(v)).strip()
    s = s.replace(",", "").replace("￥", "").replace("¥", "").replace("$", "").replace("元", "")
    s = s.replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    if s.startswith("负"):
        neg, s = True, s[1:]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*万", s)
    if m:
        return float(m.group(1)) * 1e4
    m = re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s)
    if not m:
        return None
    x = float(s)
    return -x if neg else x


def day_of(v):
    """认日期：datetime、date、Excel 序列号、2026-06-30、2026/6/30、2026年6月30日、20260630"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        x = int(v)
        s = str(x)
        if len(s) == 8 and 19000101 <= x <= 21001231:
            return _mk(int(s[:4]), int(s[4:6]), int(s[6:]))
        if 20000 <= x <= 80000:
            try:
                from openpyxl.utils.datetime import from_excel
                d = from_excel(x)
                return d.date() if isinstance(d, datetime) else d
            except Exception:  # noqa: BLE001
                return None
        return None
    s = unicodedata.normalize("NFKC", str(v)).strip()
    if not s:
        return None
    s = re.split(r"[ T]", s)[0]
    s = s.replace("年", "-").replace("月", "-").replace("日", "").replace("/", "-").replace(".", "-")
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if not m:
        m = re.match(r"^(\d{4})(\d{2})(\d{2})$", s)
    if not m:
        return None
    return _mk(int(m.group(1)), int(m.group(2)), int(m.group(3)))


def _mk(y, mo, d):
    try:
        return date(y, mo, d)
    except ValueError:
        return None


def norm_name(v):
    s = unicodedata.normalize("NFKC", str(v or ""))
    return re.sub(r"\s+", " ", s).strip()


def read_rows(f):
    """读成二维表；返回 (行, sheet 名)"""
    suffix = f.suffix.lower()
    if suffix == ".csv":
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)], "CSV"
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：先用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{f.name}）：确认没加密、不是 .xls 改了后缀")
    try:
        best = None
        for name in wb.sheetnames:
            ws = wb[name]
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            if len(rows) > 50000:
                rows = rows[:50000]
            if not rows:
                continue
            hr, cols = find_header(rows)
            score = len(cols) * 2 + (3 if "amount" in cols else 0) + (2 if "customer" in cols else 0)
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError("这个 Excel 是空的")
        return best[2], best[1]
    finally:
        wb.close()


def parse_orders(rows, hrow, cols, unit):
    """返回 (订单, 问题)：订单 = 客户/订单号/日期/金额/行号"""
    orders, bad = [], {"客户空": [], "日期认不出": [], "金额为空": [], "金额不是数字": [], "退款负数": []}
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx] or []
        if all(c is None or str(c).strip() == "" for c in r):
            continue
        rn = idx + 1
        first = str(next((c for c in r if c is not None and str(c).strip()), "")).strip()
        if re.match(r"^(合\s*计|总\s*计|小\s*计)$", first):
            continue

        def cell(role):
            i = cols.get(role)
            return r[i] if i is not None and i < len(r) else None

        cust = norm_name(cell("customer"))
        if not cust:
            bad["客户空"].append(rn)
            continue
        day = day_of(cell("date")) if "date" in cols else None
        if "date" in cols and day is None:
            bad["日期认不出"].append((rn, str(cell("date") or "")[:14]))
            continue
        raw_amt = cell("amount") if "amount" in cols else None
        amt = to_num(raw_amt)
        if amt is None:
            if raw_amt is None or str(raw_amt).strip() == "":
                bad["金额为空"].append(rn)
            else:
                bad["金额不是数字"].append((rn, str(raw_amt)[:14]))
            continue
        amt *= unit
        if amt < 0:
            bad["退款负数"].append((rn, amt))
            continue
        oid = str(cell("order_id") or "").strip()
        orders.append({"customer": cust, "oid": oid or f"__row{rn}", "has_id": bool(oid),
                       "day": day, "amount": amt, "row": rn})
    return orders, bad


def dedupe(orders):
    seen, out, dups = {}, [], []
    for o in orders:
        if o["has_id"]:
            if o["oid"] in seen:
                dups.append((seen[o["oid"]], o["row"], o["oid"]))
                continue
            seen[o["oid"]] = o["row"]
        out.append(o)
    return out, dups


# ---------- 打分和分层 ----------

def quantile_cuts(vals):
    s = sorted(vals)
    n = len(s)
    return [s[min(n - 1, max(0, math.ceil(q * n) - 1))] for q in (0.2, 0.4, 0.6, 0.8)]


def _fallback(vals, kind):
    if kind == "R":
        out = []
        for v in vals:
            s = 1
            for lim, sc in ((7, 5), (30, 4), (90, 3), (180, 2)):
                if v <= lim:
                    s = sc
                    break
            out.append(s)
        return out
    if kind == "F":
        out = []
        for v in vals:
            s = 1
            for c, sc in ((8, 5), (5, 4), (3, 3), (2, 2)):
                if v >= c:
                    s = sc
                    break
            out.append(s)
        return out
    uniq = sorted(set(vals))
    k = len(uniq)
    if k <= 1:
        return [3] * len(vals)
    pos = {v: i for i, v in enumerate(uniq)}
    return [min(5, max(1, 1 + half_up(4 * pos[v] / (k - 1)))) for v in vals]


def score_series(vals, kind):
    """1–5 分。R 越小越好，F/M 越大越好。
    正常按 20/40/60/80 分位切 5 档（并列同分、按低档）；
    客户少于 8 个、或这个指标只有两三种取值时，R/F 退回固定阈值、M 按排序位置分档。
    返回 (分数, 说明, 切点)"""
    n = len(vals)
    if n == 0:
        raise hk.UserError("没有一个客户能打分：检查一下订单表的日期和金额列")
    if max(vals) == min(vals):
        return [3] * n, "所有客户这个指标一样，统一 3 分", None
    distinct = sorted(set(vals))
    if n < 8 or len(distinct) < 3:
        why = f"客户只有 {n} 个" if n < 8 else f"这个指标只有 {len(distinct)} 种取值"
        return _fallback(vals, kind), f"{why}，按固定阈值/排序位置打分", None
    cuts = quantile_cuts(vals)
    high = kind != "R"
    out = [1 + sum(1 for t in cuts if (v > t if high else v < t)) for v in vals]
    return [min(5, max(1, s)) for s in out], "按 20/40/60/80 分位打分，并列按低档", cuts


def segment(r, f, m):
    pre = "重要" if m >= 4 else "一般"
    if r >= 4 and f >= 4:
        return pre + "价值"
    if r >= 4:
        return pre + "发展"
    if f >= 4:
        return pre + "保持"
    return "重要挽留" if m >= 4 else "流失"


def build_customers(orders, ref):
    g = {}
    for o in orders:
        c = g.setdefault(o["customer"], {"name": o["customer"], "f": 0, "m": 0.0,
                                         "last": o["day"], "first": o["day"]})
        c["f"] += 1
        c["m"] += o["amount"]
        c["last"] = max(c["last"], o["day"])
        c["first"] = min(c["first"], o["day"])
    rows = list(g.values())
    for c in rows:
        c["r"] = (ref - c["last"]).days
        c["m"] = round(c["m"], 2)
        c["avg"] = round(c["m"] / c["f"], 2) if c["f"] else 0.0
    return rows


def assign(rows):
    rs, rnote, rcuts = score_series([c["r"] for c in rows], "R")
    fs, fnote, fcuts = score_series([c["f"] for c in rows], "F")
    ms, mnote, mcuts = score_series([c["m"] for c in rows], "M")
    for c, a, b, d in zip(rows, rs, fs, ms):
        c["rs"], c["fs"], c["ms"] = a, b, d
        c["seg"] = segment(a, b, d)
    return {"R": (rnote, rcuts), "F": (fnote, fcuts), "M": (mnote, mcuts)}


def layer_stats(rows):
    total_n, total_m = len(rows), sum(c["m"] for c in rows)
    out = []
    for seg in SEG_ORDER:
        cs = [c for c in rows if c["seg"] == seg]
        if not cs:
            continue
        amt = sum(c["m"] for c in cs)
        out.append({
            "seg": seg, "n": len(cs), "n_pct": len(cs) / total_n if total_n else 0,
            "orders": sum(c["f"] for c in cs), "amount": amt,
            "amt_pct": amt / total_m if total_m else 0,
            "avg_amount": round(amt / len(cs), 2),
            "avg_r": round(sum(c["r"] for c in cs) / len(cs), 1),
            "avg_f": round(sum(c["f"] for c in cs) / len(cs), 1),
            "avg_m": round(amt / len(cs), 2),
        })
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


def missing_extras(headers, cols):
    hs = [str(h or "") for h in headers]
    out = []
    if "order_id" not in cols:
        out.append(("订单号", "没有订单号，重复导出没法去重，F 会多算，也没法按单号回查。"))
    for kws, label, why in EXTRA_CHECKS:
        if not any(k.lower() in h.lower() for h in hs for k in kws):
            out.append((label, why))
    return out


def report_docx(out, ctx):
    d = Doc()
    d.p("客户分层与运营建议", 20, "黑体", True, center=True, after=2)
    d.p(f"参考日 {ctx['ref']}　｜　客户 {ctx['n']} 个　｜　订单 {ctx['orders']} 笔　｜　"
        f"数据来源：{ctx['source']}", 9.5, color=(110, 110, 110), center=True, after=10)

    d.h("一、先看结论")
    for t in ctx["overview"]:
        d.p(t, 11, after=3)

    d.h("二、怎么分的")
    d.p("2.1 三个指标", 11, "黑体", True, before=4)
    d.table(["指标", "怎么算", "注意"], ctx["metric_rows"], [2.4, 7.0, 6.8])
    d.p("2.2 参考日为什么不用今天", 11, "黑体", True, before=6)
    for t in ctx["ref_notes"]:
        d.p(t, 11, after=2)
    d.p("2.3 怎么打 1–5 分", 11, "黑体", True, before=6)
    for t in ctx["score_notes"]:
        d.p("· " + t, 11, after=1)
    d.p("2.4 八类怎么定", 11, "黑体", True, before=6)
    d.table(["分层", "R", "F", "M", "一句话"],
            [[s, r, f, m, desc] for s, r, f, m, desc in SEG_RULE], [2.4, 1.0, 1.0, 1.0, 10.8])
    d.hint("R 高 = 4–5 分（最近买过），F 高 = 4–5 分（买得勤），M 高 = 4–5 分（花得多）。")

    d.h("三、分层结果")
    d.table(["分层", "客户数", "人数占比", "订单数", "金额（元）", "金额占比", "平均R（天）", "平均F"],
            ctx["layer_rows"], [2.6, 1.9, 2.0, 1.9, 3.0, 2.0, 2.4, 1.6])
    d.hint("逐个客户的名字、R/F/M 分数和最近购买日见《客户分层.xlsx》的「客户明细」页。")

    d.h("四、每层怎么做")
    d.p("按金额从高到低排。先做金额占比大的两层，别八层一起上。", 10.5, color=(110, 110, 110), after=4)
    for L in ctx["layers"]:
        g = GUIDES[L["seg"]]
        d.p(f"{L['seg']}（{L['n']} 人，金额占 {fmt_pct(L['amt_pct'])}，人均 {fmt_money(L['avg_amount'])} 元）",
            12, "黑体", True, before=8, after=2)
        d.p("做什么：", 11, "黑体", True, after=1)
        for t in g["do"]:
            d.p("· " + t, 11, after=1)
        d.p("别做什么：", 11, "黑体", True, before=3, after=1)
        for t in g["dont"]:
            d.p("· " + t, 11, after=1)
        d.p("盯什么：" + g["watch"], 10.5, before=3, after=2)

    d.h("五、要补的数据")
    if ctx["extras"]:
        d.p("下面这些字段表里没有，补上之后分层的结论会准很多：", 11)
        for label, why in ctx["extras"]:
            d.p(f"· {label}：{why}", 11, after=2)
    else:
        d.p("这张表要用的字段基本齐了（客户、订单号、日期、金额，以及退款、渠道、品类、成本、优惠、联系方式、"
            "注册时间）。下一步是核对口径，不是补字段。", 11)

    d.h("六、口径和没算的")
    for t in ctx["notes"]:
        d.p("· " + t)
    d.p()
    d.hint(DISCLAIM)
    d.save(out)


# ---------- Excel ----------

def report_xlsx(out, rows, layers, meta, scores):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "客户明细"
    head = ["客户", "分层", "R分", "F分", "M分", "最近购买日", "R（天）", "F（次）",
            "M（累计金额）", "平均每单", "首单日期", "重点盯"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"
    order = {s: i for i, s in enumerate(SEG_ORDER)}
    rows = sorted(rows, key=lambda c: (order.get(c["seg"], 9), -c["m"], c["r"]))
    fills = {"重要": PatternFill("solid", fgColor="FCE4D6"), "一般": PatternFill("solid", fgColor="DEEBF7"),
             "流失": PatternFill("solid", fgColor="EDEDED")}
    for i, c in enumerate(rows, 2):
        vals = [c["name"], c["seg"], c["rs"], c["fs"], c["ms"], c["last"], c["r"], c["f"],
                c["m"], c["avg"], c["first"], GUIDES[c["seg"]]["watch"]]
        for j, v in enumerate(vals, 1):
            cell = ws.cell(i, j, v)
            if j in (9, 10):
                cell.number_format = "#,##0.00"
        ws.cell(i, 6).number_format = "yyyy-mm-dd"
        ws.cell(i, 11).number_format = "yyyy-mm-dd"
        f = fills.get("流失" if c["seg"] == "流失" else c["seg"][:2])
        if f:
            ws.cell(i, 2).fill = f
    ws.auto_filter.ref = f"A1:{get_column_letter(len(head))}{len(rows) + 1}"
    for j, w in enumerate([14, 11, 6, 6, 6, 12, 8, 7, 14, 12, 12, 34], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("分层汇总")
    head2 = ["分层", "客户数", "人数占比", "订单数", "金额（元）", "金额占比", "人均金额",
             "平均R（天）", "平均F（次）", "建议先做的事"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    ws2.freeze_panes = "A2"
    for i, L in enumerate(layers, 2):
        vals = [L["seg"], L["n"], L["n_pct"], L["orders"], L["amount"], L["amt_pct"],
                L["avg_amount"], round(L["avg_r"], 1), round(L["avg_f"], 1), GUIDES[L["seg"]]["do"][0]]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i, j, v)
            if j in (3, 6):
                c.number_format = "0.0%"
            elif j in (5, 7):
                c.number_format = "#,##0"
            elif j in (8, 9):
                c.number_format = "0.0"
    r = len(layers) + 2
    ws2.cell(r, 1, "合计").font = Font(bold=True)
    ws2.cell(r, 2, len(rows)).font = Font(bold=True)
    ws2.cell(r, 3, 1).number_format = "0.0%"
    ws2.cell(r, 4, sum(L["orders"] for L in layers)).font = Font(bold=True)
    ws2.cell(r, 5, sum(L["amount"] for L in layers)).number_format = "#,##0"
    ws2.cell(r, 5).font = Font(bold=True)
    ws2.cell(r, 6, 1).number_format = "0.0%"
    for j, w in enumerate([12, 9, 10, 9, 14, 10, 13, 12, 11, 46], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("口径")
    ws3["A1"] = "口径和数据处理说明"
    ws3["A1"].font = Font(bold=True, size=12)
    ws3.column_dimensions["A"].width = 18
    ws3.column_dimensions["B"].width = 90
    i = 3
    for k, v in meta:
        ws3.cell(i, 1, k).font = Font(bold=True)
        ws3.cell(i, 2, v).alignment = Alignment(wrap_text=True, vertical="top")
        i += 1
    i += 1
    ws3.cell(i, 1, "打分切点").font = Font(bold=True)
    i += 1
    for kind, (note, cuts) in scores.items():
        txt = ("20/40/60/80 分位切点 = " + " / ".join(fmt_num(x, 0) for x in cuts)) if cuts else note
        ws3.cell(i, 1, kind)
        ws3.cell(i, 2, txt)
        i += 1
    wb.save(str(out))


# ---------- 命令 ----------

def cmd_analyze(a):
    f = hk.need_file(a.file)
    if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv", ".xls"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；老的 .xls 先用 Excel 另存为 .xlsx")
    rows_raw, sheet = read_rows(f)
    hrow, cols = find_header(rows_raw)
    if hrow is None or not cols:
        raise hk.UserError("没找到表头：第一行写列名（客户、订单号、日期、金额），第二行开始写订单")
    headers = rows_raw[hrow]
    for role in ("customer", "date", "amount"):
        if role not in cols:
            names = "、".join(str(h) for h in headers if str(h or "").strip())[:120]
            raise hk.UserError(f"没认出{ROLE_NAME[role]}列。表头是：{names}。"
                               f"把表头改成「客户」「日期」「金额」（或 客户名称 / 下单时间 / 实付金额）再跑")
    unit = unit_of(headers[cols["amount"]])

    orders, bad = parse_orders(rows_raw, hrow, cols, unit)
    if not orders:
        raise hk.UserError("一笔有效订单都没有：检查日期、金额列是不是空的，或者表里是公式（先用 Excel 另存一次）")
    orders, dups = dedupe(orders)
    if not orders:
        raise hk.UserError("去掉重复订单号之后没有订单了：检查是不是同一批数据导了两遍")

    ref = max(o["day"] for o in orders)
    days = a.days if a.days is not None else 365
    if days > 0:
        start = ref - timedelta(days=days)
        out_win = [o for o in orders if o["day"] < start]
        inwin = [o for o in orders if o["day"] >= start]
        win_note = f"最近 {days} 天（{start} 至 {ref}）"
    else:
        out_win = []
        inwin = orders
        start = min(o["day"] for o in orders)
        win_note = f"全表（{start} 至 {ref}，--days {days} 表示不截断）"
    if not inwin:
        raise hk.UserError("窗口内一笔订单都没有：把 --days 加大，或者用 --days 0 用全表")

    customers = build_customers(inwin, ref)
    scores = assign(customers)
    layers = layer_stats(customers)
    total_amount = sum(c["m"] for c in customers)

    print(f"读到：{f.name}（sheet：{sheet}，表头第 {hrow + 1} 行）")
    print("认出：" + "　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in DISPLAY if r in cols)
          + (f"（金额单位 ×{unit:,.0f}）" if unit > 1 else ""))
    print(f"参考日：{ref}（取表里最近一笔订单的日期，不用系统时间）")
    print(f"窗口：{win_note}")
    print(f"有效订单 {len(inwin)} 笔，客户 {len(customers)} 个，累计金额 {fmt_money(total_amount)} 元")

    notes = []
    label = {"客户空": "客户空", "日期认不出": "日期认不出", "金额为空": "金额为空",
             "金额不是数字": "金额不是数字", "退款负数": "退款（负数）"}
    for k in ("客户空", "日期认不出", "金额为空", "金额不是数字", "退款负数"):
        if bad[k]:
            notes.append(f"{label[k]} {len(bad[k])} 行")
    if dups:
        notes.append(f"重复订单号 {len(dups)} 笔（同一单号只算一次）")
    if notes:
        print("没算：" + "、".join(notes) + "（跑 check 看是哪几行）")
    if out_win:
        lost = len({o["customer"] for o in out_win} - {c["name"] for c in customers})
        if lost:
            print(f"窗口外：{len(out_win)} 笔订单、{lost} 个客户没参与分层（最近 {days} 天没下单的，"
                  f"要一起看就用 --days 0）")
        else:
            print(f"窗口外：{len(out_win)} 笔订单没算进 F/M（超过 {days} 天的老单）")

    print("\n== 分层 ==")
    print_table(["分层", "客户", "人数占比", "订单", "金额（元）", "金额占比", "平均R", "平均F"],
                [[L["seg"], str(L["n"]), fmt_pct(L["n_pct"]), str(L["orders"]), fmt_money(L["amount"]),
                  fmt_pct(L["amt_pct"]), f"{L['avg_r']:.0f}", f"{L['avg_f']:.1f}"] for L in layers])

    print("\n== 打分 ==")
    for kind, label in (("R", "R（天，越小越好）"), ("F", "F（次，越大越好）"), ("M", "M（元，越大越好）")):
        note, cuts = scores[kind]
        extra = "；20/40/60/80 切点 = " + " / ".join(fmt_num(x) for x in cuts) if cuts else ""
        print(f"{label}：{note}{extra}")
    print("4–5 分算高，1–3 分算低；R 高 + F 高 + M 高 = 重要价值。")

    max_r = max(c["r"] for c in customers)
    if max_r <= 90:
        print(f"注意：最久没买的客户也才 {max_r} 天，R 分是组内相对高低，「流失」不一定真流失，"
              f"以名单里的 R（天）原值为准。")
    top = max(layers, key=lambda L: L["amt_pct"])
    many = max(layers, key=lambda L: L["n"])
    print(f"\n金额最集中：{top['seg']} {top['n']} 人，占金额 {fmt_pct(top['amt_pct'])}；"
          f"人最多：{many['seg']} {many['n']} 人（{fmt_pct(many['n_pct'])}）。")

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx_out = hk.new_path(outdir / "客户分层.xlsx")
    docx_out = hk.new_path(outdir / "运营建议.docx")

    meta = [
        ("数据来源", f"{f.name}（sheet：{sheet}）"),
        ("参考日", f"{ref}（取表里最近一笔订单的日期，不取系统时间）"),
        ("统计窗口", win_note),
        ("客户 / 订单 / 金额", f"{len(customers)} 个客户、{len(inwin)} 笔订单、{fmt_money(total_amount)} 元"),
        ("R（最近购买）", "参考日 − 该客户最近一次下单日期，按天算；越小越好。"),
        ("F（购买次数）", "窗口内该客户的订单笔数，同一个订单号只算一次；越大越好。"),
        ("M（累计金额）", "窗口内该客户的金额合计（元）；越大越好。"),
        ("打分", "每项按 20/40/60/80 分位切 1–5 分，并列同分、按低档；客户少于 8 个或取值少于 3 种时改用固定阈值。"),
        ("分层", "R/F/M 各按 4–5 分算高、1–3 分算低，组合成 8 类（见「分层汇总」和 Word 报告）。"),
        ("金额口径", f"按表里的金额原值合计，表头写了万元/千元的已换算成元；未扣退款（退款行未计入）。"),
    ]
    ctx = {
        "ref": ref, "n": len(customers), "orders": len(inwin), "source": f"{f.name}（sheet：{sheet}）",
        "overview": build_overview(customers, layers, total_amount, ref, win_note, out_win, days),
        "metric_rows": [
            ["R：最近一次购买", "参考日 − 该客户最近一次下单日期（天）", "越小越好；参考日取表里最近一笔订单的日期"],
            ["F：购买次数", "窗口内该客户的订单笔数", "同一订单号只算一次；退款、取消单不算"],
            ["M：累计金额", "窗口内该客户的金额合计（元）", "按实付金额；表头写万元会自动换算"],
        ],
        "ref_notes": [
            f"参考日取这张表里最近一笔订单的日期 {ref}，运行当天为什么不作数：订单表常是历史导出、补录、"
            f"或者从别的系统那边导出来的，用系统时间会把所有客户都算成「很久没买」，R 全掉到低分，"
            f"分层就废了。",
            f"统计窗口是参考日往前 {days if days > 0 else 0} 天：{win_note}。窗口外的订单不计入 F 和 M，"
            f"窗口外没下单的客户不参与分层；他们是不是真流失，要用 --days 0 跑一遍全表再看。",
        ],
        "score_notes": [
            "每个指标按 20/40/60/80 分位切 5 档，1 分最低、5 分最高；数值相同的客户同分，并列时按低档。",
            "客户少于 8 个、或某个指标只有两三种取值时，改用固定阈值：R ≤7/≤30/≤90/≤180 天打 5/4/3/2 分，"
            "F ≥8/≥5/≥3/≥2 次打 5/4/3/2 分，M 按排序位置分档。客户很少时分数会很粗，只当参考。",
            "4–5 分算高，1–3 分算低。这个分界线是经验值；改成 3 分线，各层人数会变，名单也会变，"
            "所以同一份报告里不要中途换口径。",
        ],
        "layer_rows": [[L["seg"], str(L["n"]), fmt_pct(L["n_pct"]), str(L["orders"]),
                        fmt_money(L["amount"]), fmt_pct(L["amt_pct"]),
                        f"{L['avg_r']:.0f}", f"{L['avg_f']:.1f}"] for L in layers],
        "layers": sorted(layers, key=lambda L: -L["amt_pct"]),
        "extras": missing_extras(headers, cols),
        "notes": build_notes(bad, dups, out_win, customers),
    }
    report_xlsx(xlsx_out, customers, layers, meta, scores)
    report_docx(docx_out, ctx)

    print("\n已出：")
    print(f"  {xlsx_out}")
    print(f"  {docx_out}")
    print("\n下一步：名单在 Excel「客户明细」页，按分层和金额排序；先做金额占比最大的两层。")
    print("要拿去做汇报 PPT，把《运营建议.docx》交给 hopkit-report-ppt；要客户分布图，找 hopkit-imagegen（收费）。")
    print("\n" + DISCLAIM)
    return 0


def build_overview(customers, layers, total, ref, win_note, out_win, days):
    out = []
    top = max(layers, key=lambda L: L["amt_pct"])
    many = max(layers, key=lambda L: L["n"])
    out.append(f"一共 {len(customers)} 个客户、{sum(c['f'] for c in customers)} 笔订单，"
               f"累计 {fmt_money(total)} 元；统计窗口 {win_note}，参考日 {ref}（表里最近的订单日期）。")
    out.append(f"金额最集中在「{top['seg']}」：{top['n']} 人，占人数 {fmt_pct(top['n_pct'])}、"
               f"占金额 {fmt_pct(top['amt_pct'])}，人均 {fmt_money(top['avg_amount'])} 元。")
    out.append(f"人数最多的是「{many['seg']}」：{many['n']} 人（{fmt_pct(many['n_pct'])}），"
               f"但只占金额 {fmt_pct(many['amt_pct'])}。")
    risky = [L for L in layers if L["seg"] in ("重要保持", "重要挽留")]
    if risky:
        amt = sum(L["amount"] for L in risky)
        ppl = sum(L["n"] for L in risky)
        out.append(f"有流失风险的高价值客户 {ppl} 个（重要保持 + 重要挽留），涉及金额 {fmt_money(amt)} 元，"
                   f"占 {fmt_pct(amt / total if total else 0)}；这层人要人工回访，不能只发券。")
    acts = []
    if top["seg"] not in ("重要保持", "重要挽留", "流失"):
        acts.append(f"先把「{top['seg']}」的服务做稳，他们贡献了 {fmt_pct(top['amt_pct'])} 的金额")
    if risky:
        r0 = risky[0]
        acts.append(f"对「{r0['seg']}」{r0['n']} 人逐个回访、定向唤回，问清为什么没再来")
    if len(acts) < 2:
        acts.append("把名单里金额前 20 的客户过一遍，看最近一次下单离现在多久")
    out.append("先做的两件事：" + "；".join(acts[:2]) + "。")
    if out_win:
        out.append(f"窗口外还有 {len(out_win)} 笔订单没算（{len({o['customer'] for o in out_win})} 个客户），"
                   f"要判断真流失，用 --days 0 再跑一遍全表。")
    if len(customers) < 8:
        out.append("注意：客户不到 8 个，分位数切不出五档，这次用的是固定阈值，结论只能当参考；"
                   "样本这么小，分层更像一份名单，别当成客户结构。")
    max_r = max(c["r"] for c in customers)
    if max_r <= 90:
        out.append(f"注意：这批客户最久没买的也才 {max_r} 天，R 分是按组内相对高低切的，"
                   f"标成「流失」的并不一定真流失，看名单里的 R（天）原值再判断。")
    return out


def build_notes(bad, dups, out_win, customers):
    notes = [
        "只按这张订单表的客户、订单号、日期、金额算，没有成本和毛利，所以分层看的是「花了多少钱」，"
        "不是「赚了多少钱」；要有毛利维度，得把成本或毛利率补进表里。",
        "客户身份按名字合并（去首尾空格、全角半角统一）。一个人多个账号、重名，都会算成两个或一个客户；"
        "有会员号、手机号的话，按会员号合并更准。",
        "退款、取消的单没有算：表里没有订单状态，金额是负数的行没计入 M，也没算进 F；正数退款按正常订单算，M 会偏高。",
    ]
    if dups:
        notes.append(f"重复订单号 {len(dups)} 笔只算了一次；如果确实是两笔不同的单用了同一个号，得先把单号改对。")
    if bad["日期认不出"]:
        notes.append(f"有 {len(bad['日期认不出'])} 行日期认不出，没进分析（第 "
                     f"{'、'.join(str(x[0]) for x in bad['日期认不出'][:5])} 行）。")
    if bad["客户空"]:
        notes.append(f"有 {len(bad['客户空'])} 行客户为空，没进分析（第 "
                     f"{'、'.join(str(x) for x in bad['客户空'][:5])} 行）。")
    if bad["金额为空"] or bad["金额不是数字"]:
        n = len(bad["金额为空"]) + len(bad["金额不是数字"])
        notes.append(f"有 {n} 行金额为空或不是数字，没进分析。")
    if out_win:
        notes.append(f"窗口外还有 {len(out_win)} 笔订单没算；这些客户如果窗口内一单没下，"
                     f"在本次分层里根本不会出现，别把他们当成「没有流失」。")
    notes.append("打分只反映这张表里客户之间的相对位置，不是行业标准；客户少、金额高度集中时，"
                 "分位切点会扎堆，分数要结合名单一起看。")
    return notes


def cmd_check(a):
    f = hk.need_file(a.file)
    if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv", ".xls"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；老的 .xls 先用 Excel 另存为 .xlsx")
    rows, sheet = read_rows(f)
    hrow, cols = find_header(rows)
    if hrow is None or not cols:
        raise hk.UserError("没找到表头：第一行写列名（客户、订单号、日期、金额）")
    headers = rows[hrow]
    unit = unit_of(headers[cols["amount"]]) if "amount" in cols else 1
    orders, bad = parse_orders(rows, hrow, cols, unit)
    orders, dups = dedupe(orders)
    data_rows = [i for i in range(hrow + 1, len(rows))
                 if rows[i] and any(c is not None and str(c).strip() != "" for c in rows[i])]

    print(f"检查：{f.name}（sheet：{sheet}，表头第 {hrow + 1} 行，数据 {len(data_rows)} 行）")
    print("认出的列：" + ("　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in DISPLAY if r in cols)
                          or "一列都没认出来"))
    if hrow > 0:
        print(f"· 表头在第 {hrow + 1} 行，前面 {hrow} 行当作标题跳过了；两行表头的话合并成一行更稳。")
    ok_orders = len(orders)
    if ok_orders:
        days = [o["day"] for o in orders if o["day"]]
        custs = {o["customer"] for o in orders}
        span = f"日期 {min(days)} 至 {max(days)}" if days else "日期列没认出，看不出时间范围"
        print(f"· 能用的订单 {ok_orders} 笔，客户 {len(custs)} 个，{span}，"
              f"金额合计 {fmt_money(sum(o['amount'] for o in orders))} 元。")
    print()

    issues = []
    for role in ("customer", "date", "amount"):
        if role not in cols:
            fix = {"customer": "加一列「客户」或「客户名称」，一行一笔订单写清是谁买的；空着分不了层。",
                   "date": "加一列「日期」或「下单时间」，写成 2026-06-30、2026/6/30 都行；没有日期算不了 R。",
                   "amount": "加一列「金额」或「实付金额」，只写数字，单位写进表头（如「金额（元）」）。"}[role]
            issues.append(("✘", f"没认出{ROLE_NAME[role]}列", fix))
    if "order_id" not in cols:
        issues.append(("⚠", "没认出订单号列",
                       "加一列「订单号」。没有单号，同一笔订单一导两遍会被算成两单，F 虚高，也没法回查。"))

    if bad["客户空"]:
        issues.append(("✘", f"客户为空的有 {len(bad['客户空'])} 行（第 "
                             f"{'、'.join(str(x) for x in bad['客户空'][:5])}{' 等' if len(bad['客户空']) > 5 else ''} 行）",
                       "补上客户名；实在不知道是谁的（比如散客），统一写「散客」，别留空——留空的行不会进分析，"
                       "金额就对不上了。"))
    if bad["日期认不出"]:
        ex = bad["日期认不出"][0][1]
        issues.append(("✘", f"日期认不出的有 {len(bad['日期认不出'])} 行（第 "
                             f"{'、'.join(str(x[0]) for x in bad['日期认不出'][:5])} 行，如「{ex}」）",
                       "统一成 2026-06-30 或 2026/6/30，Excel 里设成「日期」格式也行；认不出的行不会进分析，"
                       "这个客户的 R 会算错。"))
    if bad["金额为空"]:
        issues.append(("✘", f"金额为空的有 {len(bad['金额为空'])} 行（第 "
                             f"{'、'.join(str(x) for x in bad['金额为空'][:5])} 行）",
                       "补上实付金额；0 元的赠品单写 0，别留空——空着会被跳过，F 和 M 都会少算。"))
    if bad["金额不是数字"]:
        ex = bad["金额不是数字"][0][1]
        issues.append(("✘", f"金额不是数字的有 {len(bad['金额不是数字'])} 行（第 "
                             f"{'、'.join(str(x[0]) for x in bad['金额不是数字'][:5])} 行，如「{ex}」）",
                       "去掉「元」「￥」「约」「待定」这类字，只留数字；负数用 -329 或 (329)。"))
    if bad["退款负数"]:
        issues.append(("⚠", f"金额是负数的有 {len(bad['退款负数'])} 行（第 "
                             f"{'、'.join(str(x[0]) for x in bad['退款负数'][:5])} 行）",
                       "负数多半是退款、冲销。现在这些行没算进 M，也没算进 F；要按净额算，就补一列订单状态，"
                       "把退款和原订单对上。"))
    if dups:
        issues.append(("✘", f"重复订单号 {len(dups)} 笔（第 "
                             f"{'、'.join(f'{a} 和 {b}' for a, b, _ in dups[:4])} 行）",
                       "同一单号出现两次，多半是导了两遍或者拆单没改号：删掉多余的那笔，否则 F 和 M 都会多算。"))
    blank_oid = [o["row"] for o in orders if not o["has_id"]]
    if blank_oid:
        issues.append(("⚠", f"订单号为空的有 {len(blank_oid)} 行（第 "
                             f"{'、'.join(str(x) for x in blank_oid[:5])} 行）",
                       "补上订单号；没单号的行按独立订单算，重复导出查不出来。"))

    # 客户名写法不一
    groups = {}
    for rn in data_rows:
        if "customer" not in cols:
            break
        r = rows[rn]
        raw = norm_name(r[cols["customer"]] if cols["customer"] < len(r) else "")
        if not raw:
            continue
        key = re.sub(r"\s+", "", raw).lower()
        groups.setdefault(key, set()).add(raw)
    variants = [(k, v) for k, v in groups.items() if len(v) > 1]
    if variants:
        issues.append(("⚠", f"客户名有 {len(variants)} 组写法不一样（如「{'」「'.join(sorted(variants[0][1]))}」）",
                       "去空格、全角半角统一之后是同一个名字的，会被合并成一个客户；如果其实是两个人，"
                       "改名区分；如果确实是同一个人，保持一种写法就行。"))

    # 金额合理性
    amounts = [o["amount"] for o in orders]
    if amounts:
        if max(amounts) == 0:
            issues.append(("⚠", "所有金额都是 0", "确认是不是金额列认错了，或者引用了没算出来的公式。"))
        elif len(amounts) >= 20 and sum(amounts) > 0 and max(amounts) / sum(amounts) > 0.5:
            issues.append(("⚠", f"单笔最大金额占总金额的 {fmt_pct(max(amounts) / sum(amounts))}",
                           "金额高度集中，可能是把汇总行、合计行当成订单读进来了；核对一下最大那几笔。"))

    for lv, title, fix in issues:
        print(f"{lv} {title}")
        print(f"   怎么补：{fix}\n")
    if not issues:
        print("✔ 没查出明显问题，可以直接 analyze。")
    else:
        n_bad = sum(1 for x in issues if x[0] == "✘")
        print(f"共 {len(issues)} 条：✘ {n_bad} 条必须先改，其余留意。改完再跑：analyze {f.name}")
    return 0


SAMPLE_REF = date(2026, 6, 30)
SAMPLE_DAYS = 365
NAMES = ["王芳", "李伟", "张敏", "刘洋", "陈静", "杨帆", "赵磊", "黄丽", "周涛", "吴倩",
         "徐强", "孙悦", "马超", "朱婷", "胡军", "郭晶", "何平", "高翔", "林娜", "罗刚",
         "梁雪", "宋佳", "郑昊", "谢琳", "韩冰", "唐磊", "冯欣", "曹阳", "邓超", "彭悦",
         "曾辉", "肖楠", "田甜", "董浩", "袁梦", "潘峰", "蒋雯", "蔡宇", "余乐", "杜鹏",
         "于涛", "程琳", "魏强", "苏晴"]
# 分层 / 客户数 / 订单数下限 / 上限 / 最近一单距参考日（下限、上限）/ 单笔金额（下限、上限）
GROUPS = [
    ("重要价值", 6, 9, 14, 2, 25, 900, 2200),
    ("重要保持", 5, 8, 12, 60, 130, 1200, 2500),
    ("重要发展", 4, 2, 3, 3, 30, 4000, 7000),
    ("重要挽留", 4, 1, 2, 200, 330, 6000, 10000),
    ("一般价值", 6, 5, 8, 2, 30, 120, 380),
    ("一般发展", 6, 1, 2, 3, 40, 100, 350),
    ("一般保持", 5, 5, 8, 60, 140, 100, 360),
    ("流失", 4, 1, 2, 250, 355, 60, 200),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "订单示例.xlsx")
    rng = random.Random(20260630)
    win_start = SAMPLE_REF - timedelta(days=SAMPLE_DAYS)
    orders, n, k = [], 0, 0
    force_ref = True
    for seg, cnt, nmin, nmax, dmin, dmax, amin, amax in GROUPS:
        for _ in range(cnt):
            name = NAMES[n]
            n += 1
            cnt_orders = rng.randint(nmin, nmax)
            last = SAMPLE_REF - timedelta(days=rng.randint(dmin, dmax))
            if force_ref and seg == "重要价值":   # 保证参考日就是 2026-06-30
                last = SAMPLE_REF
                force_ref = False
            lo = max(win_start, last - timedelta(days=300))   # 历史订单落在 365 天窗口内
            span = max((last - lo).days, 1)
            days = sorted({last - timedelta(days=rng.randint(1, span)) for _ in range(cnt_orders - 1)})
            days = [d for d in days if d < last] + [last]
            for d in days:
                k += 1
                orders.append([f"SO{d:%Y%m%d}{k:04d}", name,
                               datetime(d.year, d.month, d.day, rng.randint(9, 21), rng.randint(0, 59)),
                               round(rng.uniform(amin, amax), 2)])
    orders.sort(key=lambda r: r[2])
    orders = [[f"SO{r[2]:%Y%m%d}{i:04d}", r[1], r[2], r[3]] for i, r in enumerate(orders, 1)]

    dup_src = orders[10]
    orders.extend([
        ["SO202606290088", "", datetime(2026, 6, 29, 10, 12), 268.00],          # 客户空
        [dup_src[0], dup_src[1], datetime(2026, 6, 20, 9, 5), dup_src[3]],       # 重复订单号
        ["SO202606300099", "孙丽娜", "六月五号", 399.00],                        # 日期认不出
        ["SO202606280077", "王芳", datetime(2026, 6, 28, 15, 40), -329.00],      # 负数（退款）
    ])

    wb = Workbook()
    ws = wb.active
    ws.title = "订单"
    ws["A1"] = "示例订单表（40 个客户、约 200 笔订单，数字是编的，只用来试 analyze / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["订单号", "客户名称", "下单时间", "实付金额"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(orders, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 3 and isinstance(v, datetime):
                c.number_format = "yyyy-mm-dd hh:mm"
            elif j == 4:
                c.number_format = "#,##0.00"
    for j, w in enumerate([20, 12, 18, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(out))

    print(f"已存：{out}")
    print(f"共 {len(orders)} 行订单、40 个客户，最晚一笔是 {SAMPLE_REF}（参考日会是这天）。")
    print("这份示例里故意留了 4 个问题，用来试 check 能不能查出来：")
    print("  · 1 行客户名空着")
    print("  · 1 笔订单号重复（同一单导了两遍）")
    print("  · 1 行日期写成「六月五号」，认不出")
    print("  · 1 行金额是 -329（退款），会被当成冲销跳过")
    print("\n接着跑：check 订单示例.xlsx　和　analyze 订单示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读订单表、能写客户分层表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写运营建议报告")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传订单，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="rf.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("analyze", help="读订单表，算 R/F/M 分层，出客户分层.xlsx 和运营建议.docx")
    c.add_argument("file")
    c.add_argument("--days", type=int, default=365, help="统计窗口天数（默认 365，0 表示用全表）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="数据质量检查：缺列、客户空、日期认不出、金额异常、重复订单号")
    c.add_argument("file")
    c = s.add_parser("sample", help="造一份 40 个客户、约 200 笔订单的示例表")
    c.add_argument("--out")
    return hk.run(p, {"analyze": cmd_analyze, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
