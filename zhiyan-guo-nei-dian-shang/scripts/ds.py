"""电商直播财税合规自查：读经营数据（月份、平台、店铺、直播销售额、退货退款、平台佣金、
坑位费、达人佣金、推广费、成本、开票金额、纳税人类型），算净收入、各项费用率、可扣除凭证
齐全率，按纳税人类型查小规模季度免税额度、提示一般纳税人销项进项匹配；查退款超销售额、
佣金率超限、开票超收入、成本缺失、月份缺失或重复、平台或店铺为空、纳税人类型不认识、负数。
出合规自查表、风险清单、汇总三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("这份自查表只按表里的经营数据算：净收入 = 直播销售额 − 退货退款，费用率 = 各项费用 ÷ 净收入，"
            "可扣除凭证齐全率 = 开票金额 ÷（成本 + 费用）。不是审计报告，也不是税务意见；"
            "要不要补税、能不能享受免税，以主管税务机关的口径为准。")

D0 = Decimal("0")
CENT = Decimal("0.01")
WAN = Decimal("10000")
MAX_COMMISSION = Decimal("0.20")     # 佣金率上限
VAT_FREE = Decimal("300000")         # 小规模纳税人季度免税额度（30 万/季）

# ---------- 表头 ----------

DS_ALIASES = {
    "month": ("月份", "所属月份", "月", "期间", "账期", "销售月份", "所属期", "月度"),
    "platform": ("平台", "销售平台", "平台名称", "电商平台", "渠道", "平台渠道"),
    "shop": ("店铺", "店铺名称", "店铺名", "网店", "门店", "店名", "网店名称"),
    "sales": ("直播销售额", "销售额", "成交金额", "销售金额", "销售收入", "gmv",
              "直播成交额", "营业额", "直播gmv"),
    "refund": ("退货退款", "退款", "退货", "退款金额", "退货金额", "退货退款金额", "退货款"),
    "comm": ("平台佣金", "平台服务费", "平台手续费", "技术服务费", "佣金"),
    "slot": ("坑位费", "坑位", "坑位费用", "坑位成本", "固定坑位费", "坑位服务费"),
    "talent": ("达人佣金", "达人分成", "主播佣金", "达人费用", "达人服务费", "主播分成", "达人推广佣金"),
    "promo": ("推广费", "推广", "推广费用", "广告费", "投流", "投流费", "营销费", "营销推广费", "投放费用"),
    "cost": ("成本", "商品成本", "采购成本", "营业成本", "货物成本", "成本金额"),
    "inv": ("开票金额", "已开票金额", "开票额", "发票金额", "已开票", "开票"),
    "tp": ("纳税人类型", "纳税人身份", "纳税人", "计税方式", "征收方式", "纳税人资格"),
}
DS_ORDER = ["month", "platform", "shop", "sales", "refund", "comm", "slot", "talent",
            "promo", "cost", "inv", "tp"]
DS_NAME = {"month": "月份", "platform": "平台", "shop": "店铺", "sales": "直播销售额",
           "refund": "退货退款", "comm": "平台佣金", "slot": "坑位费", "talent": "达人佣金",
           "promo": "推广费", "cost": "成本", "inv": "开票金额", "tp": "纳税人类型"}
MONEY_KEYS = ["sales", "refund", "comm", "slot", "talent", "promo", "cost", "inv"]

TP_LABEL = {"small": "小规模纳税人", "individual": "个体户", "general": "一般纳税人", None: "认不出"}


def norm(h):
    t = unicodedata.normalize("NFKC", str(h or "")).strip().lower()
    t = re.sub(r"[\s　]+", "", t)
    t = re.sub(r"[（(][^)）]*[)）]", "", t)
    return t


def detect_columns(headers, aliases, order):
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


def score_ds(cols):
    if not all(k in cols for k in ("month", "sales", "tp")):
        return -1
    return (len(cols) + (2 if "refund" in cols else 0) + (2 if "comm" in cols else 0)
            + (2 if "cost" in cols else 0) + (2 if "inv" in cols else 0))


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, DS_ALIASES, DS_ORDER)
        sc = score_ds(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


# ---------- 读文件 ----------

def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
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


# ---------- 月份、金额 ----------

MONTH_RX = (
    re.compile(r"(?P<y>(?:19|20)\d{2})\s*[-/.年]\s*(?P<m>\d{1,2})"),
    re.compile(r"^(?P<y>(?:19|20)\d{2})(?P<m>\d{2})$"),
    re.compile(r"^(?P<m>\d{1,2})\s*月?$"),
)


def parse_month(v):
    """返回 (年, 月)；年认不出时年是 None。认不出返回 None。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return (v.year, v.month)
    if isinstance(v, date):
        return (v.year, v.month)
    if isinstance(v, (int, float)):
        x = int(v)
        if 190001 <= x <= 210012:
            y, m = x // 100, x % 100
            return (y, m) if 1 <= m <= 12 else None
        if 1 <= x <= 12:
            return (None, x)
        return None
    s = str(v).strip()
    if not s:
        return None
    for rx in MONTH_RX:
        m = rx.search(s)
        if not m:
            continue
        mm = int(m.group("m"))
        if not 1 <= mm <= 12:
            return None
        y = m.groupdict().get("y")
        return (int(y) if y else None, mm)
    return None


def fmt_month(m):
    if not m:
        return ""
    y, mm = m
    return f"{y}-{mm:02d}" if y else f"{mm} 月"


def quarter_of(m):
    y, mm = m
    return (y, (mm - 1) // 3 + 1)


def fmt_quarter(q):
    y, n = q
    return f"{y} 年第 {n} 季度" if y else f"（没写年）第 {n} 季度"


def blank(v):
    return v is None or (isinstance(v, str) and not v.strip())


def to_dec(v):
    """金额。空、认不出都返回 None，由调用方区分。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = unicodedata.normalize("NFKC", str(v)).strip()
    if not s:
        return None
    s = s.replace(",", "").replace("¥", "").replace("￥", "").replace("元", "").replace(" ", "")
    neg = False
    m = re.fullmatch(r"\((.+)\)", s)
    if m:
        neg, s = True, m.group(1).strip()
    if s.endswith("%"):
        try:
            return q(Decimal(s[:-1]) / Decimal(100))
        except InvalidOperation:
            return None
    try:
        d = Decimal(s)
    except InvalidOperation:
        return None
    return -d if neg else d


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def dsum(xs):
    return q(sum((x for x in xs if x is not None), D0))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def pct(x, digits=2):
    return "—" if x is None else f"{x * 100:.{digits}f}%"


def sval(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, float) and float(v).is_integer():
        return str(int(v))
    return str(v).strip()


def tp_kind(v):
    t = norm(v)
    if not t:
        return None
    if "小规模" in t:
        return "small"
    if "个体" in t:
        return "individual"
    if "一般" in t:
        return "general"
    return None


def dec_arg(text, default, flag):
    if text is None:
        return default
    d = to_dec(text)
    if d is None:
        raise hk.UserError(f"{flag} 要写数字：{text}")
    return d


def rate_arg(text, default, flag):
    if text is None:
        return default
    d = to_dec(text)
    if d is None:
        raise hk.UserError(f"{flag} 要写数字（比如 20 或 0.2）：{text}")
    if d < 0:
        raise hk.UserError(f"{flag} 不能是负数：{text}")
    return d / Decimal(100) if d > 1 else d


# ---------- 解析 ----------

def parse_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not r or all(blank(x) for x in r):
            continue

        def get(k):
            j = cols.get(k)
            return r[j] if j is not None and j < len(r) else None

        rec = {"row": i + 1, "raw_month": sval(get("month")),
               "platform": sval(get("platform")), "shop": sval(get("shop")),
               "tp": sval(get("tp")), "bad": [], "vals": {}, "flags": []}
        rec["month"] = parse_month(get("month")) if not blank(get("month")) else None
        for k in MONEY_KEYS:
            raw = get(k)
            if blank(raw):
                rec["vals"][k] = D0
                continue
            d = to_dec(raw)
            if d is None:
                rec["vals"][k] = D0
                rec["bad"].append((f"金额认不出", f"{DS_NAME[k]}「{raw}」不是数字",
                                   "改成纯数字（去掉单位、文字），或者留空"))
            else:
                rec["vals"][k] = d
        out.append(rec)
    return out


# ---------- 计算 ----------

def analyze(rows, opt):
    max_comm = opt["max_comm"]
    vat_free = opt["vat_free"]
    problems = []
    tags = {}

    def add(row, lv, item, what, fix="", tag=True):
        problems.append({"row": row, "lv": lv, "item": item, "what": what, "fix": fix})
        if tag and row:
            tags.setdefault(row, []).append(item)

    seen = {}
    for rec in rows:
        v = rec["vals"]
        net = q(v["sales"] - v["refund"])
        fees = q(v["comm"] + v["slot"] + v["talent"] + v["promo"])
        base = q(v["cost"] + fees)
        rec["net"] = net
        rec["fees"] = fees
        rec["fee_rate"] = (fees / net) if net > 0 else None
        rec["comm_rate"] = (v["comm"] / net) if net > 0 else None
        rec["talent_rate"] = (v["talent"] / net) if net > 0 else None
        rec["voucher"] = (v["inv"] / base) if base > 0 else None
        rec["kind"] = tp_kind(rec["tp"])

        for item, what, fix in rec["bad"]:
            add(rec["row"], "✘", item, what, fix)

        neg = [DS_NAME[k] for k in MONEY_KEYS if v[k] < 0]
        if neg:
            add(rec["row"], "✘", "负数", "、".join(neg) + "写成负数了（金额一般写正数，退货退款另列）",
                "确认是不是把红字、冲减写成负数了；确实为负就在备注里说明")

        if rec["month"] is None:
            add(rec["row"], "✘", "月份缺失",
                "月份空着或认不出" + (f"（「{rec['raw_month']}」）" if rec["raw_month"] else ""),
                "填成 2026-01、2026年1月 或 202601 这种；月份是季度免税和按月汇总的依据")

        if v["refund"] > v["sales"]:
            add(rec["row"], "✘", "退款超销售额",
                f"退货退款 {money(v['refund'])} 大于直播销售额 {money(v['sales'])}，净收入 {money(net)}",
                "退款不可能超过销售额：核对是不是把累计退款填进了当月，或者销售额漏了一部分")

        if rec["comm_rate"] is not None and rec["comm_rate"] > max_comm:
            add(rec["row"], "⚠", "佣金率超限",
                f"平台佣金 {money(v['comm'])} ÷ 净收入 {money(net)} = {pct(rec['comm_rate'])}，"
                f"超过 {pct(max_comm, 0)}",
                "核对佣金口径（技术服务费、支付手续费别重复计）；比率异常会被重点看")
        if rec["talent_rate"] is not None and rec["talent_rate"] > max_comm:
            add(rec["row"], "⚠", "佣金率超限",
                f"达人佣金 {money(v['talent'])} ÷ 净收入 {money(net)} = {pct(rec['talent_rate'])}，"
                f"超过 {pct(max_comm, 0)}",
                "核对达人分成比例和结算单；佣金要有发票或合同支持")

        if net > 0 and v["inv"] > net:
            add(rec["row"], "⚠", "开票超收入",
                f"开票金额 {money(v['inv'])} 大于净收入 {money(net)}",
                "开票金额不该超过实际收入：核对是否多开、或者销售额漏了一部分")

        if v["cost"] <= 0:
            add(rec["row"], "⚠", "成本缺失",
                "成本是 0 或空着，算不出毛利，也算不准凭证齐全率",
                "补上商品成本（采购价 × 数量）；确实是代发、没成本的，备注里写清楚")

        if not rec["platform"]:
            add(rec["row"], "⚠", "平台为空", "平台那一格是空的", "补上平台（抖音、淘宝、快手、视频号等）")
        if not rec["shop"]:
            add(rec["row"], "⚠", "店铺为空", "店铺那一格是空的", "补上店铺名称，多店要能分开")

        if not rec["tp"]:
            add(rec["row"], "✘", "类型不认识", "纳税人类型空着",
                "填 个体户 / 小规模 / 一般纳税人 三选一")
        elif rec["kind"] is None:
            add(rec["row"], "✘", "类型不认识", f"纳税人类型「{rec['tp']}」认不出",
                "只能填 个体户 / 小规模 / 一般纳税人（小规模纳税人、一般纳税人 也认）")

        if rec["kind"] == "general" and net > 0 and v["inv"] < net:
            add(rec["row"], "·", "未开票收入",
                f"净收入 {money(net)}，开票 {money(v['inv'])}，差 {money(q(net - v['inv']))} 没开票",
                "一般纳税人未开票收入也要申报销项；确认这部分是不是个人消费者不要票")

        if rec["month"] is not None:
            key = (rec["month"], rec["platform"], rec["shop"])
            if key in seen:
                add(rec["row"], "⚠", "月份重复",
                    f"{fmt_month(rec['month'])} / {rec['platform'] or '（空平台）'} / "
                    f"{rec['shop'] or '（空店铺）'} 和第 {seen[key]} 行重复",
                    "同一个店铺同一个月只能一行：合并，或者确认是不是两个渠道漏填了平台")
            else:
                seen[key] = rec["row"]

    # 汇总
    t = {k: dsum(r["vals"][k] for r in rows) for k in MONEY_KEYS}
    t["n"] = len(rows)
    t["net"] = q(t["sales"] - t["refund"])
    t["fees"] = q(t["comm"] + t["slot"] + t["talent"] + t["promo"])
    t["base"] = q(t["cost"] + t["fees"])
    t["voucher"] = (t["inv"] / t["base"]) if t["base"] > 0 else None
    t["refund_rate"] = (t["refund"] / t["sales"]) if t["sales"] > 0 else None

    by_platform, by_month = {}, {}
    for r in rows:
        p = r["platform"] or "（空平台）"
        b = by_platform.setdefault(p, {"n": 0, "sales": D0, "refund": D0, "net": D0,
                                       "fees": D0, "cost": D0, "inv": D0})
        b["n"] += 1
        for k in ("sales", "refund", "cost", "inv"):
            b[k] = q(b[k] + r["vals"][k])
        b["fees"] = q(b["fees"] + r["fees"])
        b["net"] = q(b["net"] + r["net"])

        m = fmt_month(r["month"]) or "（月份缺失）"
        c = by_month.setdefault(m, {"n": 0, "sales": D0, "refund": D0, "net": D0, "fees": D0,
                                    "cost": D0, "inv": D0})
        c["n"] += 1
        for k in ("sales", "refund", "cost", "inv"):
            c[k] = q(c[k] + r["vals"][k])
        c["fees"] = q(c["fees"] + r["fees"])
        c["net"] = q(c["net"] + r["net"])

    quarters = {}
    for r in rows:
        if r["kind"] not in ("small", "individual") or r["month"] is None:
            continue
        kq = quarter_of(r["month"])
        qq = quarters.setdefault(kq, {"n": 0, "net": D0, "rows": []})
        qq["n"] += 1
        qq["net"] = q(qq["net"] + r["net"])
        qq["rows"].append(r["row"])
    qlist = []
    for kq in sorted(quarters):
        qq = quarters[kq]
        over = vat_free > 0 and qq["net"] > vat_free
        qlist.append({"key": kq, "label": fmt_quarter(kq), "n": qq["n"], "net": qq["net"],
                      "limit": vat_free, "over": over,
                      "over_amt": q(qq["net"] - vat_free) if over else D0})
        if over:
            add(None, "⚠", "季度免税额度",
                f"{fmt_quarter(kq)}：小规模净收入 {money(qq['net'])} 超过免税额度 "
                f"{money(vat_free)}，超出 {money(q(qq['net'] - vat_free))}",
                "小规模季度销售额超过免税额度的，按销售额全额计税（不是只对超出部分计税）；"
                "确认征收率，必要时提前把收入拆到不同季度——但不能跨期调节", tag=False)

    kinds = {"small": 0, "individual": 0, "general": 0, None: 0}
    for r in rows:
        kinds[r["kind"]] = kinds.get(r["kind"], 0) + 1
    general = [r for r in rows if r["kind"] == "general"]
    gen_note = None
    if general:
        g_sales = dsum(r["vals"]["sales"] for r in general)
        g_inv = dsum(r["vals"]["inv"] for r in general)
        gen_note = (f"一般纳税人 {len(general)} 行（销售额 {money(g_sales)}，开票 {money(g_inv)}）："
                    "要做销项与进项匹配——销项按开票收入 + 未开票收入申报，"
                    "进项要有合规的专票或海关缴款书；本技能只自查数据，不算应纳税额。")

    problems.sort(key=lambda p: (p["row"] is None, p["row"] or 0,
                                 {"✘": 0, "⚠": 1, "·": 2}.get(p["lv"], 3)))
    return {"rows": rows, "problems": problems, "tags": tags, "totals": t,
            "by_platform": by_platform, "by_month": by_month, "quarters": qlist,
            "kinds": kinds, "general": general, "gen_note": gen_note}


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.%—]+", str(v)))))
                       for i, v in enumerate(r)))


def build_summary(res, opt):
    t = res["totals"]
    print(f"\n一、经营概览（{t['n']} 行）")
    print(f"  直播销售额 {money(t['sales'])}　退货退款 {money(t['refund'])}"
          f"（占销售额 {pct(t['refund_rate'])}）　净收入 {money(t['net'])}")
    for k, nm in (("comm", "平台佣金"), ("slot", "坑位费"), ("talent", "达人佣金"), ("promo", "推广费")):
        r = (t[k] / t["net"]) if t["net"] > 0 else None
        print(f"  {nm} {money(t[k])}" + (f"（{pct(r)}）" if r is not None else ""))
    fr = (t["fees"] / t["net"]) if t["net"] > 0 else None
    print(f"  费用合计 {money(t['fees'])}" + (f"（{pct(fr)}）" if fr is not None else ""))
    print(f"  成本 {money(t['cost'])}　成本 + 费用 {money(t['base'])}")
    print(f"  开票金额 {money(t['inv'])}　可扣除凭证齐全率 {pct(t['voucher'])}")

    k = res["kinds"]
    print(f"\n二、纳税人类型：小规模 {k.get('small', 0)} 行、个体户 {k.get('individual', 0)} 行、"
          f"一般纳税人 {k.get('general', 0)} 行、认不出 {k.get(None, 0)} 行")

    print(f"\n三、小规模季度免税额度（{money(opt['vat_free'])} 元/季）")
    if opt["vat_free"] == 0:
        print("  已用 --vat-free 0 关掉季度免税判断")
    elif not res["quarters"]:
        print("  没有小规模/个体户的行，季度免税不涉及")
    else:
        for qq in res["quarters"]:
            flag = f"✘ 超 {money(qq['over_amt'])}，要全额计税" if qq["over"] else "✔ 在额度内"
            print(f"  {qq['label']}：净收入 {money(qq['net'])}（{qq['n']} 行）　{flag}")

    if res["gen_note"]:
        print("\n四、一般纳税人")
        for line in res["gen_note"].split("；"):
            print("  " + line.replace("：", "："))

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n五、风险：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "季度"
        print(f"  {p['lv']} {where}　{p['item']}：{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见风险清单和 check）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- Excel ----------

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    return {
        "head_fill": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=Side(style="thin", color="B0B0B0"),
                      right=Side(style="thin", color="B0B0B0"),
                      top=Side(style="thin", color="B0B0B0"),
                      bottom=Side(style="thin", color="B0B0B0")),
        "center": Alignment(horizontal="center", vertical="center"),
    }


def _head_row(ws, head, row=1):
    from openpyxl.styles import Font
    st = _styles()
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = st["head_fill"]
        c.alignment = st["center"]
        c.border = st["box"]


def fnum(x):
    return None if x is None else float(x)


def build_check_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    st = _styles()
    red, yellow = st["red"], st["yellow"]
    wb = Workbook()
    ws = wb.active
    ws.title = "合规自查"
    ws["A1"] = f"电商直播财税合规自查表　{meta['file']}（工作表「{meta['sheet']}」）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = DISCLAIM
    head = ["序号", "月份", "平台", "店铺", "直播销售额", "退货退款", "净收入",
            "平台佣金", "佣金率", "坑位费", "达人佣金", "达人佣金率", "推广费",
            "费用合计", "费用率", "成本", "开票金额", "凭证齐全率", "纳税人类型", "备注"]
    _head_row(ws, head, 3)
    r0 = 4
    for i, r in enumerate(res["rows"], 1):
        v = r["vals"]
        note = "；".join(dict.fromkeys(res["tags"].get(r["row"], [])))
        ws.append([i, fmt_month(r["month"]), r["platform"], r["shop"],
                   fnum(v["sales"]), fnum(v["refund"]), fnum(r["net"]),
                   fnum(v["comm"]), fnum(r["comm_rate"]), fnum(v["slot"]),
                   fnum(v["talent"]), fnum(r["talent_rate"]), fnum(v["promo"]),
                   fnum(r["fees"]), fnum(r["fee_rate"]), fnum(v["cost"]), fnum(v["inv"]),
                   fnum(r["voucher"]), TP_LABEL.get(r["kind"], r["tp"] or ""), note])
        rr = r0 + i - 1
        lv = 0
        for p in res["problems"]:
            if p["row"] == r["row"]:
                lv = max(lv, {"✘": 2, "⚠": 1}.get(p["lv"], 0))
        fill = red if lv == 2 else (yellow if lv == 1 else None)
        for j in range(1, len(head) + 1):
            c = ws.cell(rr, j)
            c.border = st["box"]
            c.alignment = Alignment(vertical="top", wrap_text=(j == len(head)))
            if fill:
                c.fill = fill
            if j in (5, 6, 7, 8, 10, 11, 13, 14, 16, 17):
                c.number_format = "#,##0.00"
            if j in (9, 12, 15, 18):
                c.number_format = "0.00%"
    tr = r0 + len(res["rows"])
    t = res["totals"]
    ws.cell(tr, 1, "合计").font = Font(bold=True)
    ws.cell(tr, 2, f"{t['n']} 行").font = Font(bold=True)
    for j, val in ((5, t["sales"]), (6, t["refund"]), (7, t["net"]), (8, t["comm"]),
                   (10, t["slot"]), (11, t["talent"]), (13, t["promo"]), (14, t["fees"]),
                   (16, t["cost"]), (17, t["inv"])):
        c = ws.cell(tr, j, fnum(val))
        c.number_format = "#,##0.00"
    for j, val in ((9, t["comm"] / t["net"] if t["net"] > 0 else None),
                   (15, t["fees"] / t["net"] if t["net"] > 0 else None),
                   (18, t["voucher"])):
        c = ws.cell(tr, j, fnum(val))
        c.number_format = "0.00%"
    for j in range(1, len(head) + 1):
        ws.cell(tr, j).font = Font(bold=True)
        ws.cell(tr, j).fill = st["green"]
        ws.cell(tr, j).border = st["box"]
    for j, w in enumerate([6, 10, 10, 14, 14, 12, 13, 12, 9, 11, 11, 10, 11, 13, 9,
                           12, 13, 10, 15, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "E4"

    sh = wb.create_sheet("口径")
    lines = [
        DISCLAIM,
        "",
        "净收入 = 直播销售额 − 退货退款。",
        "费用合计 = 平台佣金 + 坑位费 + 达人佣金 + 推广费。",
        "各项费用率 = 该项费用 ÷ 净收入（净收入 ≤ 0 时不算，留空）。",
        f"佣金率上限 {pct(meta['max_comm'], 0)}：平台佣金率、达人佣金率分别比。",
        "可扣除凭证齐全率 = 开票金额 ÷（成本 + 费用）。低于 100% 说明有一部分成本费用还没拿到发票，"
        "汇算清缴时可能不能税前扣除。",
        f"小规模季度免税额度 {money(meta['vat_free'])} 元/季：按自然季度汇总小规模、个体户的净收入，"
        "超过的按销售额全额计税（不是只对超出部分计税）。",
        "一般纳税人：本技能只提示做销项进项匹配，不算增值税、不算附加税。",
        "标红 = ✘ 必须改，标黄 = ⚠ 留意。",
    ]
    for i, line in enumerate(lines, 1):
        sh.cell(i, 1, line)
    sh.column_dimensions["A"].width = 100
    wb.save(str(out))


def build_risk_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "风险清单"
    ws["A1"] = "风险清单（✘ 必须改、⚠ 留意、· 看一眼）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = DISCLAIM
    head = ["序号", "级别", "行号", "项目", "问题", "怎么改"]
    _head_row(ws, head, 3)
    fills = {"✘": st["red"], "⚠": st["yellow"]}
    for i, p in enumerate(res["problems"], 1):
        ws.append([i, p["lv"], p["row"] or "", p["item"], p["what"], p["fix"]])
        rr = 3 + i
        for j in range(1, len(head) + 1):
            c = ws.cell(rr, j)
            c.border = st["box"]
            c.alignment = Alignment(vertical="top", wrap_text=(j >= 5))
            if p["lv"] in fills:
                c.fill = fills[p["lv"]]
    for j, w in enumerate([6, 6, 7, 14, 52, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    sh = wb.create_sheet("统计")
    sh["A1"] = "按级别"
    sh["A1"].font = Font(bold=True)
    _head_row(sh, ["级别", "条数"], 2)
    cnt = {"✘": 0, "⚠": 0, "·": 0}
    for p in res["problems"]:
        cnt[p["lv"]] = cnt.get(p["lv"], 0) + 1
    for i, (lv, nm) in enumerate((("✘", "必须改"), ("⚠", "留意"), ("·", "看一眼")), 3):
        sh.cell(i, 1, f"{lv} {nm}")
        sh.cell(i, 2, cnt.get(lv, 0))
    r = 7
    sh.cell(r, 1, "按项目").font = Font(bold=True)
    _head_row(sh, ["项目", "条数"], r + 1)
    items = {}
    for p in res["problems"]:
        items[p["item"]] = items.get(p["item"], 0) + 1
    for i, (it, n) in enumerate(sorted(items.items(), key=lambda x: (-x[1], x[0])), r + 2):
        sh.cell(i, 1, it)
        sh.cell(i, 2, n)
    sh.column_dimensions["A"].width = 22
    sh.column_dimensions["B"].width = 10
    wb.save(str(out))


def build_summary_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws["A1"] = f"经营与财税汇总　{meta['file']}（工作表「{meta['sheet']}」）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = DISCLAIM
    t = res["totals"]
    head = ["项目", "金额", "占净收入", "说明"]
    _head_row(ws, head, 3)
    rows = [
        ("直播销售额", t["sales"], None, f"{t['n']} 行"),
        ("退货退款", t["refund"], -t["refund"] / t["net"] if t["net"] > 0 else None,
         f"占销售额 {pct(t['refund_rate'])}"),
        ("净收入", t["net"], Decimal(1) if t["net"] > 0 else None, "销售额 − 退货退款"),
        ("平台佣金", t["comm"], t["comm"] / t["net"] if t["net"] > 0 else None, "平台服务费/技术服务费"),
        ("坑位费", t["slot"], t["slot"] / t["net"] if t["net"] > 0 else None, ""),
        ("达人佣金", t["talent"], t["talent"] / t["net"] if t["net"] > 0 else None, "达人分成"),
        ("推广费", t["promo"], t["promo"] / t["net"] if t["net"] > 0 else None, "投流、广告"),
        ("费用合计", t["fees"], t["fees"] / t["net"] if t["net"] > 0 else None,
         "佣金 + 坑位费 + 达人佣金 + 推广费"),
        ("成本", t["cost"], t["cost"] / t["net"] if t["net"] > 0 else None, "商品/采购成本"),
        ("成本 + 费用", t["base"], t["base"] / t["net"] if t["net"] > 0 else None,
         "可扣除凭证齐全率的分母"),
        ("开票金额", t["inv"], t["inv"] / t["net"] if t["net"] > 0 else None, ""),
        ("可扣除凭证齐全率", t["voucher"], None, "开票金额 ÷（成本 + 费用）"),
    ]
    r0 = 4
    for i, (nm, val, share, note) in enumerate(rows, 1):
        ws.append([nm, fnum(val), fnum(share), note])
        rr = r0 + i - 1
        for j in range(1, 5):
            c = ws.cell(rr, j)
            c.border = st["box"]
            if j in (2,):
                c.number_format = "#,##0.00"
                if nm == "可扣除凭证齐全率":
                    c.number_format = "0.00%"
            if j == 3:
                c.number_format = "0.00%"
        ws.cell(rr, 1).font = Font(bold=(nm in ("净收入", "费用合计", "成本 + 费用", "可扣除凭证齐全率")))

    sh2 = wb.create_sheet("按平台")
    head2 = ["平台", "行数", "直播销售额", "退货退款", "净收入", "费用合计", "费用率",
             "成本", "开票金额", "凭证齐全率"]
    _head_row(sh2, head2, 1)
    for p, b in sorted(res["by_platform"].items(), key=lambda x: (-x[1]["sales"], x[0])):
        base = q(b["cost"] + b["fees"])
        sh2.append([p, b["n"], fnum(b["sales"]), fnum(b["refund"]), fnum(b["net"]),
                    fnum(b["fees"]), fnum(b["fees"] / b["net"] if b["net"] > 0 else None),
                    fnum(b["cost"]), fnum(b["inv"]),
                    fnum(b["inv"] / base if base > 0 else None)])
        rr = sh2.max_row
        for j in (3, 4, 5, 6, 8, 9):
            sh2.cell(rr, j).number_format = "#,##0.00"
        sh2.cell(rr, 7).number_format = "0.00%"
        sh2.cell(rr, 10).number_format = "0.00%"
    sh2.append(["合计", t["n"], fnum(t["sales"]), fnum(t["refund"]), fnum(t["net"]),
                fnum(t["fees"]), fnum(t["fees"] / t["net"] if t["net"] > 0 else None),
                fnum(t["cost"]), fnum(t["inv"]), fnum(t["voucher"])])
    rr = sh2.max_row
    for j in range(1, len(head2) + 1):
        sh2.cell(rr, j).font = Font(bold=True)
        sh2.cell(rr, j).fill = st["green"]
    for j in (3, 4, 5, 6, 8, 9):
        sh2.cell(rr, j).number_format = "#,##0.00"
    for j, w in enumerate([16, 7, 15, 13, 14, 14, 9, 13, 14, 11], 1):
        sh2.column_dimensions[get_column_letter(j)].width = w

    sh3 = wb.create_sheet("按月")
    head3 = ["月份", "行数", "直播销售额", "退货退款", "净收入", "费用合计", "成本", "开票金额"]
    _head_row(sh3, head3, 1)
    for m, b in sorted(res["by_month"].items()):
        sh3.append([m, b["n"], fnum(b["sales"]), fnum(b["refund"]), fnum(b["net"]),
                    fnum(b["fees"]), fnum(b["cost"]), fnum(b["inv"])])
        for j in (3, 4, 5, 6, 7, 8):
            sh3.cell(sh3.max_row, j).number_format = "#,##0.00"
    for j, w in enumerate([14, 7, 15, 13, 14, 14, 13, 14], 1):
        sh3.column_dimensions[get_column_letter(j)].width = w

    sh4 = wb.create_sheet("季度免税")
    head4 = ["季度", "小规模行数", "净收入", "免税额度", "超出", "结论"]
    _head_row(sh4, head4, 1)
    if not res["quarters"]:
        sh4.append(["没有小规模/个体户的行", "", "", fnum(meta["vat_free"]), "", ""])
    for qq in res["quarters"]:
        sh4.append([qq["label"], qq["n"], fnum(qq["net"]), fnum(qq["limit"]),
                    fnum(qq["over_amt"]),
                    "超过额度，按销售额全额计税" if qq["over"] else "在额度内，免征增值税"
                    if qq["limit"] > 0 else "未判断（--vat-free 0）"])
        rr = sh4.max_row
        for j in (3, 4, 5):
            sh4.cell(rr, j).number_format = "#,##0.00"
    r = sh4.max_row + 2
    sh4.cell(r, 1, "口径：小规模纳税人（含按小规模征收的个体户）按自然季度汇总净收入；"
                   "季度销售额超过免税额度即全额计税，不是只对超出部分计税。")
    sh4.cell(r + 1, 1, res["gen_note"] or "本表没有一般纳税人的行。")
    for i in (r, r + 1):
        sh4.cell(i, 1).alignment = Alignment(wrap_text=True, vertical="top")
    for j, w in enumerate([22, 12, 16, 14, 14, 34], 1):
        sh4.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


# ---------- 命令 ----------

def load_file(path, sheet=None):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, sheet)
    if sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_header(rows)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("没找到经营数据表：表头里要有「月份」「直播销售额」「纳税人类型」三列")
        name, rows = best[1]
    hrow, cols, _ = find_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到经营数据表头：需要「月份」「直播销售额」「纳税人类型」，"
                           "表头放在前几行，别合并单元格")
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"「{name}」里只有表头，没有经营数据；先跑 sample 看看表该怎么填")
    return {"f": f, "sheet": name, "rows": recs, "cols": cols}


def read_opts(a):
    return {"max_comm": rate_arg(getattr(a, "max_commission", None), MAX_COMMISSION,
                                 "--max-commission"),
            "vat_free": dec_arg(getattr(a, "vat_free", None), VAT_FREE, "--vat-free")}


def write_all(a, data, opt, res):
    od = getattr(a, "out_dir", None)
    out_dir = Path(od).expanduser() if od else Path.cwd()
    x1 = hk.new_path(out_dir / "合规自查表.xlsx")
    x2 = hk.new_path(out_dir / "风险清单.xlsx")
    x3 = hk.new_path(out_dir / "汇总.xlsx")
    meta = {"file": data["f"].name, "sheet": data["sheet"], "max_comm": opt["max_comm"],
            "vat_free": opt["vat_free"]}
    build_check_xlsx(x1, res, meta)
    build_risk_xlsx(x2, res, meta)
    build_summary_xlsx(x3, res, meta)
    return x1, x2, x3


def cmd_audit(a):
    data = load_file(a.file, a.sheet)
    opt = read_opts(a)
    res = analyze(data["rows"], opt)
    x1, x2, x3 = write_all(a, data, opt, res)
    print(f"读表：{data['f'].name}（工作表「{data['sheet']}」）　{len(data['rows'])} 行")
    print("认出 " + str(len(data["cols"])) + " 列："
          + "、".join(DS_NAME[r] for r in DS_ORDER if r in data["cols"]))
    build_summary(res, opt)
    print("\n已生成：")
    print(f"  {x1}")
    print("    合规自查表（逐行净收入、各项费用率、凭证齐全率，问题行标红标黄）+ 口径")
    print(f"  {x2}")
    print("    风险清单（✘ 必须改、⚠ 留意、· 看一眼）+ 统计")
    print(f"  {x3}")
    print("    总览 + 按平台 + 按月 + 季度免税额度")
    print("\n佣金率上限和季度免税额度可以改：--max-commission 20 --vat-free 300000。"
          "改完重跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    if not a.file:
        print("内置例子自检（电商直播财税合规自查）")
        return selftest()
    data = load_file(a.file, a.sheet)
    opt = read_opts(a)
    res = analyze(data["rows"], opt)
    x1, x2, x3 = write_all(a, data, opt, res)
    print(f"体检：{data['f'].name}（工作表「{data['sheet']}」）　{len(data['rows'])} 行")
    print("认出 " + str(len(data["cols"])) + " 列："
          + "、".join(DS_NAME[r] for r in DS_ORDER if r in data["cols"]))
    build_summary(res, opt)
    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"]:
        where = f"第 {p['row']} 行" if p["row"] else "季度"
        print(f"  {p['lv']} {where}　{p['item']}：{p['what']}")
        if p["fix"]:
            print(f"     怎么改：{p['fix']}")
    if not res["problems"]:
        print("  ✔ 没发现问题")
    print(f"\n三份表也一起出了：{x1.name}、{x2.name}、{x3.name}（在当前目录）")
    return 0


def _rec(row, month, platform, shop, sales, refund, comm, slot, talent, promo,
         cost, inv, tp):
    return {"row": row, "raw_month": month, "month": parse_month(month),
            "platform": platform, "shop": shop, "tp": tp, "bad": [], "flags": [],
            "vals": {"sales": Decimal(str(sales)), "refund": Decimal(str(refund)),
                     "comm": Decimal(str(comm)), "slot": Decimal(str(slot)),
                     "talent": Decimal(str(talent)), "promo": Decimal(str(promo)),
                     "cost": Decimal(str(cost)), "inv": Decimal(str(inv))}}


def selftest():
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    opt = {"max_comm": MAX_COMMISSION, "vat_free": VAT_FREE}

    print("\n例子 1：净收入、费用率、凭证齐全率")
    r = analyze([_rec(2, "2026-01", "抖音", "A 店", 100000, 10000, 18000, 5000, 10000,
                      5000, 60000, 70000, "小规模")], opt)
    x = r["rows"][0]
    ok(x["net"] == Decimal("90000.00"), f"净收入 = 100,000 − 10,000 = {money(x['net'])}（应 90,000.00）")
    ok(x["fees"] == Decimal("38000.00"),
       f"费用合计 = 18,000 + 5,000 + 10,000 + 5,000 = {money(x['fees'])}（应 38,000.00）")
    ok(x["comm_rate"] == Decimal("0.200000"), f"平台佣金率 = 18,000 ÷ 90,000 = {pct(x['comm_rate'])}（应 20.00%）")
    ok(x["fee_rate"].quantize(Decimal("0.0001")) == Decimal("0.4222"),
       f"费用率 = 38,000 ÷ 90,000 = {pct(x['fee_rate'])}（应 42.22%）")
    ok(x["voucher"].quantize(Decimal("0.0001")) == Decimal("0.7143"),
       f"凭证齐全率 = 70,000 ÷ (60,000 + 38,000) = {pct(x['voucher'])}（应 71.43%）")
    ok(not any(p["item"] == "佣金率超限" for p in r["problems"]),
       "佣金率正好 20%，不超过上限 → 不报")

    print("\n例子 2：佣金率刚过 20% 就报")
    r2 = analyze([_rec(2, "2026-01", "抖音", "A 店", 100000, 10000, 18001, 0, 0, 0,
                       60000, 70000, "小规模")], opt)
    ok(any(p["item"] == "佣金率超限" and p["lv"] == "⚠" for p in r2["problems"]),
       "18,001 ÷ 90,000 = 20.001% → 报 ⚠ 佣金率超限")
    r2b = analyze([_rec(2, "2026-01", "抖音", "A 店", 100000, 10000, 0, 0, 18001, 0,
                        60000, 70000, "小规模")], opt)
    ok(any("达人佣金" in p["what"] for p in r2b["problems"]), "达人佣金超限也报，并写清是达人佣金")

    print("\n例子 3：退款超销售额")
    r3 = analyze([_rec(2, "2026-01", "抖音", "A 店", 30000, 35000, 6000, 0, 0, 1000,
                       20000, 25000, "小规模")], opt)
    ok(any(p["item"] == "退款超销售额" and p["lv"] == "✘" for p in r3["problems"]),
       "退款 35,000 > 销售额 30,000 → 报 ✘")
    ok(not any(p["item"] == "开票超收入" for p in r3["problems"]),
       "净收入为负时不重复报开票超收入")

    print("\n例子 4：开票超收入、成本缺失")
    r4 = analyze([_rec(2, "2026-01", "抖音", "A 店", 90000, 20000, 9000, 0, 0, 0,
                       50000, 80000, "小规模")], opt)
    items4 = [p["item"] for p in r4["problems"]]
    ok("开票超收入" in items4, "开票 80,000 > 净收入 70,000 → 报 ⚠ 开票超收入")
    r4b = analyze([_rec(2, "2026-01", "抖音", "A 店", 90000, 0, 9000, 5000, 6000, 0,
                        0, 80000, "小规模")], opt)
    ok(any(p["item"] == "成本缺失" for p in r4b["problems"]), "成本 0 → 报 ⚠ 成本缺失")

    print("\n例子 5：月份缺失、月份重复")
    r5 = analyze([_rec(2, "", "抖音", "A 店", 20000, 1000, 2000, 0, 0, 0, 10000, 15000, "小规模"),
                  _rec(3, "2026-02", "抖音", "A 店", 50000, 2000, 8000, 0, 0, 0, 25000, 40000, "小规模"),
                  _rec(4, "2026-02", "抖音", "A 店", 10000, 0, 1000, 0, 0, 0, 5000, 8000, "小规模")],
                 opt)
    ok(any(p["item"] == "月份缺失" and p["row"] == 2 and p["lv"] == "✘" for p in r5["problems"]),
       "第 2 行月份空 → 报 ✘ 月份缺失")
    dup = [p for p in r5["problems"] if p["item"] == "月份重复"]
    ok(len(dup) == 1 and dup[0]["row"] == 4,
       f"第 4 行和第 3 行 2026-02 / 抖音 / A 店 重复 → 只报 1 条，指到第 4 行（实际 {len(dup)} 条）")

    print("\n例子 6：纳税人类型、平台空、店铺空、负数")
    r6 = analyze([_rec(2, "2026-01", "", "A 店", 100000, 0, 1000, 0, 0, 0, 50000, 60000, "合伙企业")], opt)
    items6 = [p["item"] for p in r6["problems"]]
    ok("类型不认识" in items6, "纳税人类型「合伙企业」→ 报 ✘ 类型不认识")
    ok("平台为空" in items6, "平台空 → 报 ⚠")
    r6b = analyze([_rec(2, "2026-01", "抖音", "", 100000, 0, 1000, 0, 0, 0, 50000, 60000, "一般纳税人")], opt)
    ok(any(p["item"] == "店铺为空" for p in r6b["problems"]), "店铺空 → 报 ⚠")
    r6c = analyze([_rec(2, "2026-01", "抖音", "A 店", 45000, 0, 5000, 0, 0, -2000, 20000, 30000, "小规模")], opt)
    ok(any(p["item"] == "负数" and p["lv"] == "✘" and "推广费" in p["what"] for p in r6c["problems"]),
       "推广费 −2,000 → 报 ✘ 负数，并指出是推广费")

    print("\n例子 7：季度免税额度（小规模 + 个体户，按自然季度）")
    q_rows = [_rec(2, "2026-01", "抖音", "A 店", 100000, 0, 0, 0, 0, 0, 60000, 60000, "小规模"),
              _rec(3, "2026-02", "抖音", "A 店", 100000, 0, 0, 0, 0, 0, 60000, 60000, "个体户"),
              _rec(4, "2026-03", "抖音", "A 店", 100000, 0, 0, 0, 0, 0, 60000, 60000, "小规模")]
    r7 = analyze(q_rows, opt)
    ok(r7["quarters"][0]["net"] == Decimal("300000.00"),
       f"2026 年第 1 季度小规模净收入 300,000.00（实际 {money(r7['quarters'][0]['net'])}）")
    ok(not r7["quarters"][0]["over"], "正好 300,000（不超过）→ 不报超额度")
    q_over = q_rows + [_rec(5, "2026-03", "抖音", "A 店", 1, 0, 0, 0, 0, 0, 0, 0, "小规模")]
    r7b = analyze(q_over, opt)
    ok(r7b["quarters"][0]["over"] and r7b["quarters"][0]["over_amt"] == Decimal("1.00"),
       "多 1 元（300,001）→ 报超额度，超出 1.00")
    ok(any(p["item"] == "季度免税额度" and not p["row"] for p in r7b["problems"]),
       "超额度报在季度上，不挂在某一行")

    print("\n例子 8：一般纳税人提示销项进项匹配")
    r8 = analyze([_rec(2, "2026-01", "快手", "B 店", 50000, 5000, 10000, 6000, 8000, 2000,
                       30000, 40000, "一般纳税人")], opt)
    ok(r8["kinds"]["general"] == 1 and "销项" in (r8["gen_note"] or ""),
       "有一般纳税人 → 出销项进项匹配提示")
    ok(not any(p["item"] == "季度免税额度" for p in r8["problems"]),
       "一般纳税人不参与小规模季度免税判断")
    ok(any(p["item"] == "未开票收入" and p["lv"] == "·" for p in r8["problems"]),
       "一般纳税人开票 40,000 < 净收入 45,000 → · 提示未开票收入")

    print("\n例子 9：月份写法")
    for v, want in (("2026-01", (2026, 1)), ("2026/2", (2026, 2)), ("2026年3月", (2026, 3)),
                    ("202604", (2026, 4)), (202605, (2026, 5)), ("6月", (None, 6))):
        ok(parse_month(v) == want, f"「{v}」→ {fmt_month(parse_month(v))}")

    print("\n例子 10：参数容错")
    ok(rate_arg("20", MAX_COMMISSION, "-") == Decimal("0.20"), "--max-commission 20 → 20%")
    ok(rate_arg("0.15", MAX_COMMISSION, "-") == Decimal("0.15"), "--max-commission 0.15 → 15%")
    try:
        rate_arg("abc", MAX_COMMISSION, "--max-commission")
        ok(False, "参数不是数字要报错")
    except hk.UserError:
        ok(True, "参数不是数字 → 中文报错")

    print("\n例子 11：三份 Excel 真的写得出来")
    import tempfile
    with tempfile.TemporaryDirectory() as td:
        data = {"f": Path("经营数据.xlsx"), "sheet": "经营数据", "rows": q_rows,
                "cols": {k: i for i, k in enumerate(DS_ORDER)}}
        x1, x2, x3 = write_all(type("A", (), {"out_dir": td})(), data, opt,
                               analyze(q_rows, opt))
        sizes = [p.stat().st_size for p in (x1, x2, x3)]
        ok(all(s > 4000 for s in sizes), f"合规自查表/风险清单/汇总 都写出内容（{sizes} 字节）")
        n2 = hk.new_path(Path(td) / "汇总.xlsx")
        ok(n2.name == "汇总_2.xlsx", f"同名再加一次 → {n2.name}")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：净收入、各项费用率、凭证齐全率、退款超销售额、佣金率（含 20% 边界）、"
          "开票超收入、成本缺失、月份缺失/重复、类型不认识、负数、季度免税（含 30 万边界）、"
          "一般纳税人提示、月份写法、参数容错、三份表输出都对。")
    return 0


SAMPLE_ROWS = [
    # (月份, 平台, 店铺, 销售额, 退款, 平台佣金, 坑位费, 达人佣金, 推广费, 成本, 开票, 纳税人)
    ("2026-01", "抖音", "云帆旗舰店", 120000, 12000, 18000, 8000, 12000, 6000, 70000, 85000, "小规模"),
    ("2026-01", "抖音", "云帆女装店", 80000, 6000, 14000, 0, 8000, 3000, 48000, 65000, "小规模"),
    ("2026-02", "抖音", "云帆旗舰店", 150000, 15000, 30000, 10000, 15000, 8000, 80000, 110000, "小规模"),
    ("2026-02", "淘宝", "云帆女装店", 60000, 7000, 6000, 0, 0, 2000, 36000, 52000, "小规模"),
    ("2026-03", "抖音", "云帆旗舰店", 90000, 20000, 9000, 5000, 6000, 4000, 50000, 80000, "小规模"),
    ("2026-03", "淘宝", "云帆旗舰店", 40000, 0, 4000, 0, 0, 1000, 0, 38000, "个体户"),
    ("2026-03", "快手", "云帆新店", 50000, 5000, 9000, 6000, 8000, 2000, 30000, 40000, "一般纳税人"),
    ("2026-03", "抖音", "云帆女装店", 30000, 35000, 6000, 0, 0, 1000, 20000, 24000, "小规模"),
    ("2026-02", "抖音", "云帆旗舰店", 50000, 2000, 8000, 0, 0, 1000, 25000, 38000, "小规模"),
    ("", "淘宝", "云帆女装店", 20000, 1000, 2000, 0, 0, 500, 10000, 14000, "小规模"),
    ("2026-04", "", "云帆旗舰店", 25000, 0, 3000, 0, 0, 1000, 12000, 18000, "小规模"),
    ("2026-04", "抖音", "", 35000, 2000, 4000, 0, 0, 1000, 18000, 28000, "合伙企业"),
    ("2026-04", "淘宝", "云帆女装店", 45000, 0, 5000, 0, 0, -2000, 20000, 30000, "小规模"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "经营数据.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "经营数据.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "经营数据"
    ws["A1"] = "经营数据（示例，数字是编的）：一行 = 一个店铺一个月"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["月份", "平台", "店铺", "直播销售额", "退货退款", "平台佣金", "坑位费", "达人佣金",
            "推广费", "成本", "开票金额", "纳税人类型"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (4, 5, 6, 7, 8, 9, 10, 11):
                c.number_format = "#,##0.00"
    for j, w in enumerate([10, 9, 14, 14, 12, 12, 10, 12, 11, 12, 12, 13], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "13 行，2026-01 到 2026-04，抖音/淘宝/快手，四个店铺，三种纳税人类型。",
        "退款超销售额：2026-03 抖音 云帆女装店，销售额 30,000、退款 35,000，净收入 −5,000（✘）。",
        "佣金率超限：2026-02 抖音 云帆旗舰店，平台佣金 30,000 ÷ 净收入 135,000 = 22.22%（⚠，默认上限 20%）。",
        "开票超收入：2026-03 抖音 云帆旗舰店，开票 80,000 > 净收入 70,000（⚠）。",
        "成本缺失：2026-03 淘宝 云帆旗舰店，成本 0（⚠）。",
        "月份缺失：第 13 行（表里第 4 行数据）月份空着（✘）。",
        "月份重复：2026-02 抖音 云帆旗舰店 出现两次（⚠）。",
        "平台为空：2026-04 那行平台空；店铺为空：2026-04 抖音 那行店铺空（⚠）。",
        "类型不认识：「合伙企业」认不出（✘）。",
        "负数：2026-04 淘宝 云帆女装店 推广费 −2,000（✘）。",
        "一般纳税人 1 行（快手 云帆新店）：只提示做销项进项匹配，不算税额。",
        "",
        "手算核对（全表）：销售额 795,000.00；退款 105,000.00；净收入 690,000.00；",
        "平台佣金 118,000.00 + 坑位费 29,000.00 + 达人佣金 49,000.00 + 推广费 28,500.00",
        "= 费用合计 224,500.00；成本 419,000.00；开票 622,000.00；",
        "可扣除凭证齐全率 = 622,000 ÷ (419,000 + 224,500) = 96.66%。",
        "小规模 2026 年第 1 季度净收入 523,000.00，超过 30 万免税额度 223,000.00。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 96

    wb.save(str(out))
    print(f"已存：{out}")
    print("13 行经营数据，含退款超销售额、佣金率超限、开票超收入、成本缺失、"
          "月份缺失/重复、平台店铺为空、类型不认识、负数。")
    print("\n接着跑：check 经营数据.xlsx　或　audit 经营数据.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读写 Excel"
        except Exception:  # noqa: BLE001
            can, ok = "能 import，但写不了文件", False
        print(f"openpyxl {openpyxl.__version__}：{can}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import hk_route as _hk
        mod = Path(getattr(_hk, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(_hk, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    try:
        from decimal import Decimal as _D
        if _D("0.1") + _D("0.2") != _D("0.3"):
            ok = False
            print("Decimal 算得不对，Python 环境有问题")
    except Exception:  # noqa: BLE001
        ok = False
        print("标准库 decimal 用不了")
    print("只用 openpyxl 和标准库（decimal 做金额），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ds.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("audit", help="主命令：出合规自查表、风险清单、汇总三份 Excel")
    c.add_argument("file", help="经营数据表（xlsx/csv：月份、平台、店铺、直播销售额、退货退款、"
                                "平台佣金、坑位费、达人佣金、推广费、成本、开票金额、纳税人类型）")
    c.add_argument("--sheet", help="经营数据在 Excel 的第几张表")
    c.add_argument("--max-commission", help="佣金率上限（百分数），默认 20")
    c.add_argument("--vat-free", help="小规模季度免税额度，默认 300000（30 万/季）；0 = 不判断")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=体检并列出问题")
    c.add_argument("file", nargs="?", help="经营数据表（给了就体检）")
    c.add_argument("--sheet")
    c.add_argument("--max-commission")
    c.add_argument("--vat-free")
    c.add_argument("--out-dir", help="体检时三份表出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例 经营数据.xlsx（13 行，含问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"audit": cmd_audit, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
