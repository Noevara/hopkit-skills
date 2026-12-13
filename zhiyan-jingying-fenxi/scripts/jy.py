"""经营分析·经营复盘：读 Excel/CSV 里的经营数据（日期、营收、成本、费用、人数），按月汇总，
算同比环比、毛利率、费用率、人效、客单价、复购率，标出异常（营收环比超过 ±30%、毛利率低于
自身均值 2 个标准差、费用率突增），出 Word 报告和指标 Excel；另查数据质量（缺列、空值、负值、
断月、重复行）。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import statistics
import sys
import unicodedata
from datetime import date, datetime
from pathlib import Path

import hk_route as hk

DISCLAIM = ("报告里的「可能原因」是按常见情况列的候选，不是结论；要拿业务事实（订单、采购、考勤、"
            "审批单）核实过再写进经营会材料。指标口径以公司财务为准。")

# 指标口径：名称、公式、注意点
METRICS = [
    ("营业收入（营收）", "本月确认的收入合计，不含税、扣掉退货和折扣之后的净额",
     ["含税和不含税要前后一致，临时换口径会让同比、环比全部失真",
      "预收款、押金不是收入；按权责发生制，发货或服务完成才算收入",
      "退货、折扣、返利、平台补贴要冲减收入，别顺手记到费用里",
      "一次性大单单独标出来，否则会带歪后面几个月的同比"]),
    ("毛利", "毛利 = 营业收入 − 营业成本",
     ["成本只放直接成本：材料、直接人工、制造或履约费用（包材、运费、平台佣金放不放要一次定死）",
      "销售费用、管理费用、财务费用不进成本，否则毛利率和同行没法比",
      "直接人工只算做货、履约的人，销售和行政的人不放进来",
      "成本含不含税，要和收入那一边一致"]),
    ("毛利率", "毛利率 = 毛利 ÷ 营业收入 × 100%",
     ["负数说明卖一件亏一件，先看是不是成本算重了，还是在亏本冲量",
      "结构变化会拉低整体毛利率：低毛利产品、渠道占比上升，单品一个没降也会掉",
      "口径一变（运费从费用挪到成本）毛利率会突然跳几个点，先确认口径没改",
      "不同行业、不同规模不能直接比，和自己历史比、和同规模同行比"]),
    ("费用率", "费用率 = 期间费用 ÷ 营业收入；期间费用 = 销售 + 管理 + 研发 + 财务费用",
     ["单月会骗人，展会、装修、罚款、年会这类一次性支出会把费用率顶起来，看三个月趋势",
      "收入下降时费用率会被动升高（分母效应），先看费用绝对额有没有变",
      "人员成本放销售还是管理要固定，招聘费、社保补缴要单独标出来",
      "和毛利率一起看：毛利率掉、费用率涨，利润是被两头挤的"]),
    ("人效", "人效 = 营业收入 ÷ 平均员工人数（人均月营收或人均年营收，报告里要写明周期）",
     ["人数口径一次定死：全职、兼职按工时折算、外包算不算",
      "月度人数用（月初 + 月末）÷ 2，只用月末数会低估或高估",
      "人效高不等于赚钱：低价走量也能把人效做高，要配合毛利率看",
      "招人超前于收入，人效会先掉几个月，正常；一直掉才是问题"]),
    ("客单价", "客单价 = 营业收入 ÷ 成交订单数（B 端按成交客户数更准）",
     ["订单口径要固定：含不含退款单、含不含运费、一单多件怎么算",
      "客单价涨可能是涨价，也可能是低价品卖少了，配合订单量和毛利率一起看",
      "B 端一个客户一年多单，按订单算会失真，按客户算",
      "去掉最大的一单再看一次，别被单个大单带偏"]),
    ("复购率", "复购率 = 期内复购客户数 ÷ 期内成交客户数 × 100%",
     ["统计周期决定数值：30 天复购和 12 个月复购能差一倍，报告里写明周期",
      "新客首单不算复购；同一个人多账号、多手机号会重复计数",
      "B 端用续约率、续费率代替，按合同到期算",
      "复购率高但客单价低，可能只是老客在买便宜货，要和新客获取成本一起看"]),
    ("存货周转", "存货周转次数 = 营业成本 ÷ 平均存货；周转天数 = 期间天数 ÷ 周转次数（月度按 30 天）",
     ["平均存货 =（期初 + 期末）÷ 2，只用期末数在旺季会严重失真",
      "营业成本用不含税口径，和利润表对得上",
      "季节性强的行业看 12 个月滚动，别拿单月下结论",
      "存货跌价准备、在途库存算不算，一次定死"]),
]

# 经营分析五步：步骤、这步要回答什么、必问问题、这步的产出
FRAMEWORK = [
    ("一、看大盘", "这个月整体怎么样，和谁比",
     ["营收、毛利、经营利润各是多少？比上月、比去年同期、比预算，各差多少？",
      "增长是量带来的还是价带来的？订单数、客户数、客单价哪个在动？",
      "毛利率、费用率、人效三个比率，哪个在恶化？恶化了几个点？",
      "钱收回来了吗？应收、库存有没有跟着营收一起涨？"],
     "一句话结论：好 / 一般 / 差，主要原因是哪一类"),
    ("二、拆结构", "钱从哪来，又花到哪去",
     ["按产品、品类：前三大占多少？增长和下滑分别来自谁？",
      "按渠道、门店、区域：哪个在掉？新客和老客各贡献多少？",
      "按客户：前十大客户占多少？有没有依赖单一客户或单一渠道？",
      "按成本费用：涨得最多的三项是什么？是量增、价涨还是结构变了？"],
     "Top 3 贡献和 Top 3 拖累，各写清金额和占比"),
    ("三、找异常", "哪里不对劲",
     ["哪个月、哪个渠道、哪个产品的数，和自己的历史比明显偏了？（环比超 30%、毛利率低于均值 2 个标准差、费用率突增）",
      "异常是一次性的还是持续的？连续几个月了？",
      "同样的异常同行、其他门店有没有？是行业性的还是自己身上的？",
      "数据本身对吗？口径、单位、重复行、缺月，先排掉再下结论"],
     "异常清单：现象 + 幅度 + 涉及金额 + 从哪个月开始"),
    ("四、归因", "为什么会这样，拿得出证据",
     ["价格、销量、结构，哪个是主因？做量价拆解：营收变化 = 量变化 × 价，再看结构",
      "是外部原因（行业、季节、政策、竞品）还是内部原因（产品、交付、人员、投放）？",
      "有没有一次性因素（大单、罚款、装修、退货集中）？剔掉之后还剩多少？",
      "这个原因能用数据验证吗？拿什么证据：订单明细、报价单、采购单、考勤、审批"],
     "每条异常 1–2 个主因，标清「已证实 / 待证实」"),
    ("五、动作", "下个月做什么，谁来做，怎么验收",
     ["针对主因，做哪 1–3 件事？明确不做什么？",
      "每件事的负责人、完成时间、验收指标是什么？",
      "要投多少？预计带来多少收入、省多少成本？多久见效？",
      "风险是什么？什么情况下停下来？",
      "下次复盘先看哪三个数？"],
     "动作清单：事项 / 负责人 / 时间 / 验收指标"),
]

ROLE_NAME = {"date": "日期", "revenue": "营收", "cost": "成本", "expense": "费用",
             "headcount": "人数", "orders": "订单数", "customers": "客户数", "repeat": "复购客户数"}
ROLE_ORDER = ["date", "expense", "cost", "revenue", "repeat", "customers", "orders", "headcount"]
DISPLAY = ["date", "revenue", "cost", "expense", "headcount", "orders", "customers", "repeat"]
MONEY_ROLES = ("revenue", "cost", "expense")
NUM_ROLES = ("revenue", "cost", "expense", "headcount", "orders", "customers", "repeat")

ALIASES = {
    "date": ["会计期间", "统计月份", "归属月份", "月份", "年月", "账期", "期间", "日期", "时间",
             "month", "period", "date"],
    "expense": ["期间费用", "三项费用", "销售费用", "管理费用", "经营费用", "运营费用", "费用合计",
                "费用总额", "总费用", "费用", "opex", "expense"],
    "cost": ["主营业务成本", "营业成本", "销售成本", "销货成本", "直接成本", "材料成本", "采购成本",
             "进货成本", "成本合计", "成本", "cogs", "cost"],
    "revenue": ["营业收入", "营业总收入", "主营业务收入", "主营收入", "销售收入", "商品销售收入",
                "销售金额", "收入合计", "销售额", "营业额", "营收", "收入", "流水", "revenue", "sales"],
    "repeat": ["复购客户数", "复购人数", "复购客户", "回头客数", "回头客", "repurchase"],
    "customers": ["成交客户数", "购买客户数", "会员数", "客户数", "成交人数", "购买人数", "消费人数",
                  "客数", "customers"],
    "orders": ["订单笔数", "成交笔数", "交易笔数", "订单数量", "订单数", "订单量", "单量", "笔数",
               "单数", "orders"],
    "headcount": ["平均员工人数", "期末员工人数", "员工人数", "在职人数", "在册人数", "期末人数",
                  "平均人数", "总人数", "员工数", "人数", "headcount", "staff"],
}
EXCLUDE = ("率", "占比", "比重", "同比", "环比", "单价", "预算", "目标", "计划", "累计", "上年", "去年")


# ---------- 通用小工具 ----------

def dw(s):
    """显示宽度：中文算 2"""
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max(dw(h), *(dw(r[i]) for r in rows)) if rows else dw(h) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0)) for i, v in enumerate(r)))


def fmt_num(x, nd=0):
    if x is None:
        return "—"
    return f"{x:,.{nd}f}"


def fmt_wan(x):
    if x is None:
        return "—"
    return f"{x / 1e4:,.1f}"


def fmt_money(x):
    if x is None:
        return "—"
    a = abs(x)
    if a >= 1e8:
        return f"{x / 1e8:,.2f} 亿元"
    if a >= 1e4:
        return f"{x / 1e4:,.1f} 万元"
    return f"{x:,.0f} 元"


def fmt_pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def fmt_chg(x, nd=1):
    return "—" if x is None else f"{x * 100:+.{nd}f}%"


def last_name(m):
    return "整体" if m and m.get("key") is None else (m or {}).get("label", "—")


def mlab(key):
    return "合计" if not key else f"{key[0]}-{key[1]:02d}"


def table_spec(cols, months, long=False):
    """月度表的列：只放表里真有的指标，缺的列不占位置"""
    spec = [("月份", lambda m: m["label"]),
            ("营收（万元）" if long else "营收(万)", lambda m: fmt_wan(m["rev"])),
            ("营收环比" if long else "环比", lambda m: fmt_chg(m["mom"]))]
    if any(m["yoy"] is not None for m in months):
        spec.append(("营收同比" if long else "同比", lambda m: fmt_chg(m["yoy"])))
    if "cost" in cols:
        spec.append(("毛利率", lambda m: fmt_pct(m["gm"])))
    if "expense" in cols:
        spec.append(("费用率", lambda m: fmt_pct(m["er"])))
    if "headcount" in cols:
        spec.append(("人效（万元）" if long else "人效(万)", lambda m: fmt_wan(m["percap"])))
    if "orders" in cols:
        spec.append(("客单价（元）" if long else "客单价", lambda m: fmt_num(m["aov"])))
    return spec


def shift(key, months=0):
    y, m = key
    k = y * 12 + (m - 1) + months
    return (k // 12, k % 12 + 1)


# ---------- 读表 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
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
    """按表头认列：先精确匹配，再按最长别名匹配，避免「复购客户数」被「客户数」抢走"""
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
            if i in used or not h or any(t in h for t in EXCLUDE):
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


def looks_wide(rows):
    """前几行里有一行出现 6 个以上的月份/日期 → 多半是一列一个月（横向表），需要转置"""
    for r in rows[:6]:
        n = sum(1 for c in (r or []) if str(c or "").strip() and month_of(c) is not None)
        if n >= 6:
            return True
    return False


def find_header(rows):
    best = (0, None, {})
    for i, r in enumerate(rows[:12]):
        cols = detect_columns(r)
        score = len(cols) + (2 if "revenue" in cols else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "").replace("$", "")
    s = s.replace("（", "(").replace("）", ")")
    s = s.replace("元", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    s = s.split("（")[0].split("(")[0]
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    neg = neg or s.startswith("负")
    s = s.lstrip("负")
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*%", s)
    if m:
        return float(m.group(1)) / 100
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*万", s)
    if m:
        return float(m.group(1)) * 1e4
    m = re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s)
    if not m:
        return None
    x = float(s)
    return -x if neg else x


def month_of(v):
    """认日期：datetime、Excel 序列号、2025-01、2025年1月、202501、2025Q1 都认"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime) or isinstance(v, date):
        return (v.year, v.month)
    if isinstance(v, (int, float)):
        x = int(v)
        s = str(x)
        if len(s) == 6 and 190001 <= x <= 210012:
            return (int(s[:4]), int(s[4:]))
        if len(s) == 8 and 19000101 <= x <= 21001231:
            return (int(s[:4]), int(s[4:6]))
        if 20000 <= x <= 60000:
            try:
                from openpyxl.utils.datetime import from_excel
                d = from_excel(x)
                return (d.year, d.month)
            except Exception:  # noqa: BLE001
                return None
        return None
    s = str(v).strip()
    if not s:
        return None
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})?", s)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        return (y, mo) if 1 <= mo <= 12 else None
    mq = re.search(r"((?:19|20)\d{2})\s*(?:年)?\s*(?:Q([1-4])|第?\s*([一二三四1-4])\s*季度)", s, re.I)
    if mq:
        g2, g3 = mq.group(2), mq.group(3)
        if g2:
            q = int(g2)
        elif g3 in ("一", "二", "三", "四"):
            q = "一二三四".index(g3) + 1
        else:
            q = int(g3)
        return (int(mq.group(1)), q * 3)
    m = re.search(r"((?:19|20)\d{2})\s*[-/.年_]\s*(\d{1,2})", s)
    if m and 1 <= int(m.group(2)) <= 12:
        return (int(m.group(1)), int(m.group(2)))
    return None


def read_rows(f, sheet=None):
    """读成二维表；返回 (行, sheet 名, 类型)"""
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)], "CSV", "csv"
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：先用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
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
        best = None
        for name in names:
            ws = wb[name]
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            if len(rows) > 20000:
                rows = rows[:20000]
            if not rows:
                continue
            hr, cols = find_header(rows)
            score = len(cols) + (3 if "revenue" in cols else 0) + (1 if "date" in cols else 0)
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError("这个 Excel 是空的")
        return best[2], best[1], "xlsx"
    finally:
        wb.close()


def parse_rows(rows, hrow, cols, units):
    recs, skipped = [], []
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx] or []
        if all(c is None or str(c).strip() == "" for c in r):
            continue
        rn = idx + 1
        dc = r[cols["date"]] if ("date" in cols and cols["date"] < len(r)) else None
        first = str(r[0] if r else "").strip()
        if re.search(r"^(合\s*计|总\s*计|小\s*计|平均)", f"{dc if dc is not None else ''} {first}".strip()):
            continue
        rec = {"row": rn, "month": None}
        if "date" in cols:
            rec["month"] = month_of(dc)
            if rec["month"] is None:
                if any(to_num(r[cols[x]]) is not None for x in MONEY_ROLES if x in cols and cols[x] < len(r)):
                    skipped.append((rn, str(dc if dc is not None else "")))
                continue
        for role in NUM_ROLES:
            if role in cols and cols[role] < len(r):
                v = to_num(r[cols[role]])
                if v is not None:
                    rec[role] = v * units.get(role, 1)
        if rec.get("revenue") is None and all(rec.get(k) is None for k in ("cost", "expense")):
            continue
        recs.append(rec)
    return recs, skipped


def aggregate(recs, has_date):
    groups = {}
    for r in recs:
        k = r["month"] if has_date else None
        g = groups.setdefault(k, {"n": 0, "v": {}})
        g["n"] += 1
        for role in NUM_ROLES:
            if r.get(role) is not None:
                g["v"].setdefault(role, []).append(r[role])
    months = []
    for k in sorted(groups, key=lambda x: (x is None, x or (0, 0))):
        g = groups[k]
        v = g["v"]
        m = {"key": k, "label": mlab(k), "n": g["n"]}
        for role, field in (("revenue", "rev"), ("cost", "cost"), ("expense", "exp"),
                            ("orders", "orders"), ("customers", "cust"), ("repeat", "rep")):
            m[field] = sum(v[role]) if v.get(role) else None
        m["head"] = (sum(v["headcount"]) / len(v["headcount"])) if v.get("headcount") else None
        months.append(m)
    return months


def enrich(months):
    by = {m["key"]: m for m in months if m["key"]}
    for m in months:
        r = m["rev"]
        m["gross"] = None if (r is None or m["cost"] is None) else r - m["cost"]
        m["gm"] = (m["gross"] / r) if (m["gross"] is not None and r) else None
        m["er"] = (m["exp"] / r) if (m["exp"] is not None and r) else None
        m["percap"] = (r / m["head"]) if (r is not None and m["head"]) else None
        m["aov"] = (r / m["orders"]) if (r is not None and m["orders"]) else None
        m["rep_rate"] = (m["rep"] / m["cust"]) if (m["cust"] and m["rep"] is not None) else None
        m["mom"] = m["yoy"] = None
        m["prev"] = m["ly"] = None
        if m["key"]:
            p = by.get(shift(m["key"], -1))
            if p is not None and r is not None and p["rev"]:
                m["mom"], m["prev"] = (r - p["rev"]) / p["rev"], p
            y = by.get((m["key"][0] - 1, m["key"][1]))
            if y is not None and r is not None and y["rev"]:
                m["yoy"], m["ly"] = (r - y["rev"]) / y["rev"], y
    return months


# ---------- 指标和异常 ----------

REASONS = {
    "rev_down": ["丢了一个大客户，或某个渠道停投、被平台限流",
                 "断货、缺人、装修、放假，营业天数比上月少",
                 "促销结束或涨价之后，订单量掉下来",
                 "上月有一笔一次性收入（大单、预收确认），这个月没有",
                 "口径变了：含税/不含税、跨月确认、退货集中冲减"],
    "rev_up": ["大促、投放加码或新渠道起量",
               "一次性的大单、团购、企业采购",
               "上月基数低（放假、断货、停业），这个月恢复正常",
               "口径变了：把别的收入并进来、确认时点提前"],
    "gm_low": ["原材料、采购价上涨，售价没跟上",
               "折扣、满减、赠品拉低了实际成交价",
               "低毛利产品、渠道占比上升（结构变化，单品没降价）",
               "返工、报废、退换货变多，成本被摊高",
               "成本口径变了：运费、包材、平台佣金、税费挪进了成本"],
    "exp_up": ["一次性支出：展会、装修、罚款、年会、审计、诉讼",
               "人员增加或调薪，社保、公积金一次性补缴",
               "投放、推广加大，但收入还没跟上来",
               "费用跨月入账：上个月的费用这个月才报",
               "收入掉下来、费用没跟着降（分母效应）"],
    "exp_ratio_up": ["收入掉下来、费用没跟着降（分母效应），固定成本占比高",
                     "收入确认推迟了，费用先发生（跨月）",
                     "上个月有一笔收入冲减，这个月没有"],
    "gm_neg": ["成本算重了：重复计入、把费用并进成本、单位弄错",
               "在做亏本冲量、清库存，或者售价低于变动成本",
               "退货、返工集中在这一个月"],
}
CHECKS = {
    "rev_down": "先看订单明细：客户数和客单价各降了多少；再对营业天数、断货天数和投放花费。",
    "rev_up": "先把一次性大单挑出来，看剔除之后还剩多少增长，再判断是不是渠道起量。",
    "gm_low": "先对采购价和售价：同款同规格的进价、成交价各变了多少；再看产品结构和退货率。",
    "exp_up": "先拉费用明细，按科目看哪一项跳了；再看是不是一次性、下个月还会不会发生。",
    "exp_ratio_up": "先看费用绝对额：如果没涨，问题在收入；把固定成本（房租、固定工资）挑出来，看它们占收入多少。",
    "gm_neg": "先核成本：同一个月采购单、入库单、付款单对不对得上；再看是不是清库存甩卖。",
}
ASKS = {
    "rev_down": ["这个月少了 {amt}，是客户少了还是客单价低了？少了哪些客户、哪些渠道？",
                 "营业天数、断货天数、停投天数分别是多少？"],
    "rev_up": ["这个月多出来的 {amt}，一次性大单占多少？去掉之后还剩多少？"],
    "gm_low": ["成本多花了 {amt}，是采购涨价、折扣变大，还是成本口径变了？",
               "这个月有没有返工、报废、退换货集中？占成本多少？"],
    "exp_up": ["多花的 {amt}是一次性支出，还是从这个月起变成常态？",
               "这笔钱对应的投放、人员，带来了多少收入？"],
    "exp_ratio_up": ["这个月收入少了 {amt}，费用没跟着降——哪些是固定费用，哪几项能压？",
                     "下个月收入如果还不回来，固定费用先砍哪几项？"],
    "gm_neg": ["这个月毛利为负，是成本算错了，还是在亏本清库存？"],
}


def find_anomalies(months):
    out = []
    for m in months:
        if m["mom"] is not None and abs(m["mom"]) > 0.30 and m["prev"] is not None:
            down = m["mom"] < 0
            out.append({
                "month": m["label"], "metric": "营收", "kind": "rev_down" if down else "rev_up",
                "level": "✘" if down else "⚠",
                "what": f"环比 {fmt_chg(m['mom'])}（{fmt_money(m['prev']['rev'])} → {fmt_money(m['rev'])}）",
                "amount": (m["prev"]["rev"] - m["rev"]) if down else (m["rev"] - m["prev"]["rev"]),
            })
    gms = [(m, m["gm"]) for m in months if m["gm"] is not None]
    mean = sd = None
    if len(gms) >= 3:
        vals = [v for _, v in gms]
        mean, sd = statistics.fmean(vals), statistics.pstdev(vals)
        if sd > 0:
            th = mean - 2 * sd
            for m, v in gms:
                if v < th:
                    gap = mean - v
                    out.append({
                        "month": m["label"], "metric": "毛利率", "kind": "gm_low", "level": "✘",
                        "what": (f"{fmt_pct(v)}，比自身均值 {fmt_pct(mean)} 低 {gap * 100:.1f} 个百分点"
                                 f"（低于均值 2 个标准差，均值 {fmt_pct(mean)}、标准差 {sd * 100:.1f} 个点）"),
                        "amount": gap * m["rev"] if m["rev"] else None,
                    })
    for m in months:
        p = m["prev"]
        if p is None or m["er"] is None or p["er"] is None:
            continue
        d = m["er"] - p["er"]
        if d >= 0.03 and m["er"] >= p["er"] * 1.2:
            up = m["exp"] > (p["exp"] or 0)
            out.append({
                "month": m["label"], "metric": "费用率", "kind": "exp_up" if up else "exp_ratio_up",
                "level": "✘" if up else "⚠",
                "what": (f"{fmt_pct(m['er'])}，上月 {fmt_pct(p['er'])}，升 {d * 100:.1f} 个百分点"
                         f"（费用 {fmt_money(p['exp'])} → {fmt_money(m['exp'])}"
                         + ("）" if up else "，费用金额没涨，是营收掉下来带起来的）")),
                "amount": ((p["rev"] - m["rev"]) if (up is False and p["rev"] and p["rev"] > (m["rev"] or 0))
                           else (d * m["rev"] if m["rev"] else None)),
            })
    for m in months:
        if m["gross"] is not None and m["gross"] < 0:
            out.append({"month": m["label"], "metric": "毛利", "kind": "gm_neg", "level": "✘",
                        "what": f"毛利为负（{fmt_money(m['gross'])}），毛利率 {fmt_pct(m['gm'])}",
                        "amount": abs(m["gross"])})
    order = {"rev_down": 0, "rev_up": 1, "gm_neg": 2, "gm_low": 3, "exp_ratio_up": 4, "exp_up": 5}
    return sorted(out, key=lambda a: (a["month"], order.get(a["kind"], 9)))


def overall_stats(months):
    s = {"n": len(months)}
    keys = [m["key"] for m in months if m["key"]]
    s["period"] = ("全部数据" if not keys else (mlab(keys[0]) if len(keys) == 1
                                               else f"{mlab(keys[0])} 至 {mlab(keys[-1])}"))
    revs = [m["rev"] for m in months if m["rev"] is not None]
    s["total_rev"] = sum(revs) if revs else None
    s["avg_rev"] = (s["total_rev"] / len(months)) if (s["total_rev"] is not None and months) else None
    pairs = [(m["rev"], m["cost"]) for m in months if m["rev"] is not None and m["cost"] is not None]
    s["gm_n"] = len(pairs)
    s["gm"] = (sum(r - c for r, c in pairs) / sum(r for r, _ in pairs)) if pairs else None
    pairs = [(m["rev"], m["exp"]) for m in months if m["rev"] is not None and m["exp"] is not None]
    s["er_n"] = len(pairs)
    s["er"] = (sum(e for _, e in pairs) / sum(r for r, _ in pairs)) if pairs else None
    pcs = [m["percap"] for m in months if m["percap"] is not None]
    s["percap"] = statistics.fmean(pcs) if pcs else None
    pairs = [(m["rev"], m["orders"]) for m in months if m["rev"] is not None and m["orders"]]
    s["aov"] = (sum(r for r, _ in pairs) / sum(o for _, o in pairs)) if pairs else None
    pairs = [(m["cust"], m["rep"]) for m in months if m["cust"] and m["rep"] is not None]
    s["rep_rate"] = (sum(p for _, p in pairs) / sum(c for c, _ in pairs)) if pairs else None
    if revs:
        hi = max(months, key=lambda m: m["rev"] if m["rev"] is not None else -1e18)
        lo = min(months, key=lambda m: m["rev"] if m["rev"] is not None else 1e18)
        s["hi"], s["lo"] = hi, lo
    last = months[-1] if months else None
    s["last"] = last
    s["first"] = months[0] if months else None
    if last and months and months[0]["rev"] and last["rev"] is not None and months[0]["rev"]:
        s["span_chg"] = (last["rev"] - months[0]["rev"]) / months[0]["rev"]
    else:
        s["span_chg"] = None
    return s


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


def report_docx(out, ctx):
    d = Doc()
    d.p("经营分析报告", 20, "黑体", True, center=True, after=2)
    d.p(f"{ctx['period']}　｜　{ctx['n']} 个月　｜　数据来源：{ctx['source']}", 9.5,
        color=(110, 110, 110), center=True, after=10)

    d.h("一、概览")
    for t in ctx["overview"]:
        d.p(t, 11, after=3)

    d.h("二、关键指标")
    d.p("2.1 整体指标", 11, "黑体", True, before=4)
    d.table(["指标", "数值", "怎么算", "怎么看"], ctx["overall_rows"], [3.4, 3.4, 5.2, 4.2])
    d.p("2.2 月度指标", 11, "黑体", True, before=4)
    d.table(ctx["m_head"], ctx["m_rows"], [16.2 / len(ctx["m_head"])] * len(ctx["m_head"]))
    d.hint("营收单位按原表数值（元）；环比、同比是百分点变化。同一格显示「—」表示这个月没有可比的上月或去年同月。")

    d.h("三、异常清单")
    if ctx["anomalies"]:
        rows = [[a["month"], a["metric"], a["what"], a["level"]] for a in ctx["anomalies"]]
        d.table(["月份", "指标", "情况", "级别"], rows, [2.2, 2.2, 10.0, 1.8])
        d.hint("✘ 是月度经营会上必须解释清楚的；⚠ 是留意。规则：营收环比波动超过 ±30%；毛利率低于自身均值的 2 个标准差；"
               "费用率比上月上升 3 个百分点以上且升幅超过 20%；毛利为负。")
    else:
        d.p("这份数据没有触发任何异常规则：营收环比波动都在 ±30% 以内，毛利率没有低于自身均值 2 个标准差，"
            "费用率没有突增。这不代表没问题，只是从这几个数上没看出来。")

    d.h("四、可能原因（待核实）")
    if ctx["anomalies"]:
        d.p("下面是按常见情况列的候选原因，不是结论。开会前用订单、采购、考勤、审批单逐条核实。", 11)
        for a in ctx["anomalies"]:
            d.p(f"{a['month']}　{a['metric']}：{a['what']}", 11, "黑体", True, before=6, after=2)
            for why in REASONS.get(a["kind"], []):
                d.p("· " + why)
            d.hint("先查：" + CHECKS.get(a["kind"], ""))
    else:
        d.p("没有异常，不需要归因。把精力放在下个月的目标和结构上。", 11)

    d.h("五、下一步问题")
    for i, q in enumerate(ctx["questions"], 1):
        d.p(f"{i}. {q}", 11, after=2)

    d.h("六、口径和没算的")
    for t in ctx["notes"]:
        d.p("· " + t)
    d.p()
    d.hint(DISCLAIM)
    d.save(out)


# ---------- Excel ----------

def report_xlsx(out, months, s, anomalies, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "月度明细"
    cols = [("月份", "label", None), ("营收", "rev", "#,##0")]
    if any(m["cost"] is not None for m in months):
        cols += [("成本", "cost", "#,##0"), ("毛利", "gross", "#,##0"), ("毛利率", "gm", "0.0%")]
    if any(m["exp"] is not None for m in months):
        cols += [("费用", "exp", "#,##0"), ("费用率", "er", "0.0%")]
    if any(m["head"] is not None for m in months):
        cols += [("人数", "head", "0.0"), ("人效", "percap", "#,##0")]
    if any(m["orders"] is not None for m in months):
        cols += [("订单数", "orders", "#,##0"), ("客单价", "aov", "#,##0")]
    if any(m["cust"] is not None for m in months):
        cols += [("客户数", "cust", "#,##0")]
    if any(m["rep"] is not None for m in months):
        cols += [("复购客户数", "rep", "#,##0"), ("复购率", "rep_rate", "0.0%")]
    has_mom = any(m["mom"] is not None for m in months)
    has_yoy = any(m["yoy"] is not None for m in months)
    if has_mom:
        cols.append(("营收环比", "mom", "0.0%"))
    if has_yoy:
        cols.append(("营收同比", "yoy", "0.0%"))

    letters = {k: get_column_letter(i + 1) for i, (_, k, _) in enumerate(cols)}
    rows_at = {m["label"]: i + 2 for i, m in enumerate(months)}
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    for j, (h, _, _) in enumerate(cols, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"

    def ref(k, r):
        return f"{letters[k]}{r}"

    for r, m in enumerate(months, 2):
        for j, (h, k, fmt) in enumerate(cols, 1):
            val = None
            if k == "label":
                val = m["label"]
            elif k in ("rev", "cost", "exp", "orders", "cust", "rep"):
                val = m[k]
            elif k == "head":
                val = round(m["head"], 2) if m["head"] is not None else None
            elif k == "gross" and m["gross"] is not None:
                val = f"={ref('rev', r)}-{ref('cost', r)}"
            elif k == "gm" and m["cost"] is not None:
                val = f'=IF({ref("rev", r)}=0,"",{ref("gross", r)}/{ref("rev", r)})'
            elif k == "er" and m["exp"] is not None:
                val = f'=IF({ref("rev", r)}=0,"",{ref("exp", r)}/{ref("rev", r)})'
            elif k == "percap" and m["head"]:
                val = f'=IF({ref("head", r)}=0,"",{ref("rev", r)}/{ref("head", r)})'
            elif k == "aov" and m["orders"]:
                val = f'=IF({ref("orders", r)}=0,"",{ref("rev", r)}/{ref("orders", r)})'
            elif k == "rep_rate" and m["cust"]:
                val = f'=IF({ref("cust", r)}=0,"",{ref("rep", r)}/{ref("cust", r)})'
            elif k == "mom" and m["prev"] is not None:
                p = rows_at.get(m["prev"]["label"])
                if p:
                    val = f'=IF({ref("rev", p)}=0,"",({ref("rev", r)}-{ref("rev", p)})/{ref("rev", p)})'
            elif k == "yoy" and m["ly"] is not None:
                y = rows_at.get(m["ly"]["label"])
                if y:
                    val = f'=IF({ref("rev", y)}=0,"",({ref("rev", r)}-{ref("rev", y)})/{ref("rev", y)})'
            c = ws.cell(r, j, val)
            if fmt and k not in ("label",):
                c.number_format = fmt
            if k == "label":
                c.alignment = Alignment(horizontal="center")

    widths = {"label": 10, "rev": 13, "cost": 13, "gross": 13, "gm": 9, "exp": 13, "er": 9,
              "head": 7, "percap": 12, "orders": 10, "aov": 10, "cust": 9, "rep": 11, "rep_rate": 9}
    for j, (h, k, _) in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(j)].width = widths.get(k, 11)

    # 指标计算
    ws2 = wb.create_sheet("指标计算")
    ws2["A1"] = "经营指标计算（数值按「月度明细」算出来；「公式」列是对应的口径）"
    ws2["A1"].font = Font(bold=True, size=12)
    head = ["指标", "数值", "公式", "口径与注意点"]
    for j, h in enumerate(head, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws2.column_dimensions["A"].width = 20
    ws2.column_dimensions["B"].width = 18
    ws2.column_dimensions["C"].width = 34
    ws2.column_dimensions["D"].width = 58

    def pct_row(name, val, formula, note):
        return (name, val, formula, note, "0.0%" if val is not None else None)

    last = s["last"] or {}
    rows = [
        ("统计期间", s["period"], "", "表里能认出的月份范围", None),
        ("月份数", s["n"], "COUNT(月份)", "月份不连续时，均值和趋势都会被少数月拉偏", "0"),
        ("总营收", s["total_rev"], "SUM(月度明细 营收)", "所有月份相加；先确认没有重复行和缺月", "#,##0"),
        ("月均营收", s["avg_rev"], "总营收 ÷ 月份数", "新开、停业月份会拉低均值，看趋势更准", "#,##0"),
        pct_row("整体毛利率", s["gm"], "(总营收 − 总成本) ÷ 总营收",
                f"按金额加权，不是各月毛利率的平均（有数据的 {s['gm_n']} 个月）" if s["gm"] is not None
                else "没算：表里缺成本列或成本有空格"),
        pct_row("整体费用率", s["er"], "总费用 ÷ 总营收",
                f"和毛利率一起看；有数据的 {s['er_n']} 个月" if s["er"] is not None else "没算：缺费用列"),
        ("人均月营收（人效）", s["percap"], "各月（营收 ÷ 人数）的平均",
         "人数口径要一致；兼职、外包算不算事先定死", "#,##0"),
        ("平均客单价", s["aov"], "总营收 ÷ 总订单数", "订单口径要固定：含不含退款、运费", "#,##0"),
        pct_row("整体复购率", s["rep_rate"], "复购客户数合计 ÷ 客户数合计",
                "这是把各行直接汇总的近似值；统计周期不同会差很多"),
        ("最近月", last_name(last), "月度明细最后一行", "看这个月的数最有用", None),
        ("最近月营收", last.get("rev"), "", "", "#,##0"),
        pct_row("最近月营收环比", last.get("mom"), "(本月 − 上月) ÷ 上月", "上月有数据才算"),
        pct_row("最近月营收同比", last.get("yoy"), "(本月 − 去年同月) ÷ 去年同月", "要有上一年同月的数据"),
        ("营收最高月", last_name(s.get("hi")), "", f"营收 {fmt_money(s['hi']['rev'])}" if s.get("hi") else "", None),
        ("营收最低月", last_name(s.get("lo")), "", f"营收 {fmt_money(s['lo']['rev'])}" if s.get("lo") else "", None),
        ("异常条数", len(anomalies), "见「经营分析报告.docx」异常清单", "✘ 必须解释，⚠ 留意", "0"),
    ]
    r = 4
    for name, val, formula, note, fmt in rows:
        ws2.cell(r, 1, name)
        c = ws2.cell(r, 2, val)
        if fmt:
            c.number_format = fmt
        ws2.cell(r, 3, formula)
        ws2.cell(r, 4, note)
        r += 1

    r += 1
    ws2.cell(r, 1, "说明").font = Font(bold=True)
    r += 1
    for line in meta:
        ws2.cell(r, 1, "· " + line)
        r += 1
    wb.save(str(out))


# ---------- 报告内容 ----------

def build_context(months, s, anomalies, cols, skipped, multi, meta):
    overview = []
    n = s["n"]
    if s["total_rev"] is not None:
        overview.append(
            f"这份数据覆盖 {s['period']}，共 {n} 个月，合计营收 {fmt_money(s['total_rev'])}，"
            f"月均 {fmt_money(s['avg_rev'])}。")
    if s.get("hi") is not None and s.get("lo") is not None:
        hi, lo = s["hi"], s["lo"]
        gap = (f"，相差 {hi['rev'] / lo['rev']:.1f} 倍" if lo["rev"] else "")
        overview.append(
            f"最高是 {hi['label']} 的 {fmt_money(hi['rev'])}，最低是 {lo['label']} 的 {fmt_money(lo['rev'])}{gap}。")
    first, last = s["first"], s["last"]
    if n >= 2 and first and last and s["span_chg"] is not None:
        trend = "整体在涨" if s["span_chg"] > 0.03 else ("整体在掉" if s["span_chg"] < -0.03 else "整体基本持平")
        overview.append(
            f"从首月 {first['label']} 到末月 {last['label']}，营收从 {fmt_money(first['rev'])}变成 "
            f"{fmt_money(last['rev'])}，{trend}（{fmt_chg(s['span_chg'])}）。"
            + (f"最近一个月环比 {fmt_chg(last['mom'])}。" if last["mom"] is not None else "")
            + (f"同比 {fmt_chg(last['yoy'])}。" if last["yoy"] is not None else ""))
    line = []
    if s["gm"] is not None:
        line.append(f"整体毛利率 {fmt_pct(s['gm'])}")
    if s["er"] is not None:
        line.append(f"整体费用率 {fmt_pct(s['er'])}")
    if s["gm"] is not None and s["er"] is not None:
        line.append(f"毛利扣掉费用后还剩 {fmt_pct(s['gm'] - s['er'])}（未考虑其他收入和税）")
    if line:
        overview.append("、".join(line) + "。")
    if s["percap"] is not None:
        overview.append(f"人均月营收 {fmt_money(s['percap'])}"
                        + (f"，平均客单价 {fmt_money(s['aov'])}" if s["aov"] is not None else "")
                        + (f"，整体复购率 {fmt_pct(s['rep_rate'])}。" if s["rep_rate"] is not None else "。"))
    if anomalies:
        top = [a for a in anomalies if a.get("amount") and a["kind"] != "exp_ratio_up"]
        top.sort(key=lambda a: -abs(a["amount"]))
        names = "、".join(f"{a['month']} {a['metric']}（约 {fmt_money(a['amount'])}）" for a in top[:3])
        overview.append(f"共触发 {len(anomalies)} 条异常，按涉及金额排前几位是：{names}。"
                        "这些是数上看出来的现象，原因要到第四部分逐条核实。")
    else:
        overview.append("没有触发异常规则。数上看不出大问题，但客户、渠道结构这些表里没有的信息，还得靠人补。")

    overall_rows = [
        ["总营收", fmt_money(s["total_rev"]), "各月营收相加", "先确认没有重复行、缺月"],
        ["月均营收", fmt_money(s["avg_rev"]), "总营收 ÷ 月份数", "新开、停业月会拉低均值"],
        ["整体毛利率", fmt_pct(s["gm"]), "（总营收 − 总成本）÷ 总营收", "按金额加权，不是各月平均"],
        ["整体费用率", fmt_pct(s["er"]), "总费用 ÷ 总营收", "和毛利率一起看"],
        ["人均月营收（人效）", fmt_money(s["percap"]), "各月营收 ÷ 人数的平均", "人数口径要一致"],
        ["平均客单价", fmt_money(s["aov"]), "总营收 ÷ 总订单数", "订单口径要固定"],
        ["整体复购率", fmt_pct(s["rep_rate"]), "复购客户数 ÷ 客户数", "统计周期要写明"],
        ["最近月", last_name(last), "月度明细最后一行", "决策先看这个月"],
        ["最近月环比 / 同比",
         f"{fmt_chg((last or {}).get('mom'))} / {fmt_chg((last or {}).get('yoy'))}",
         "对上一个自然月 / 去年同月", "缺月或不满 12 个月时显示「—」"],
        ["异常条数", str(len(anomalies)), "见第三部分", "✘ 必须解释，⚠ 留意"],
    ]

    m_spec = table_spec(cols, months, long=True)
    m_head = [t for t, _ in m_spec]
    m_rows = [[f(m) for _, f in m_spec] for m in months]

    questions = []
    for a in anomalies:
        for q in ASKS.get(a["kind"], []):
            questions.append(q.replace("{amt}", fmt_money(a.get("amount"))))
    questions += [
        "下个月的目标是多少？拆到周、拆到渠道和产品分别是多少？",
        "这个月订单量、客户数、客单价各自贡献了多少？结构有没有变化？",
        "前十大客户、前三大渠道占比多少？有没有一个客户或渠道在往下掉？",
        "回款天数变了吗？有没有大额应收逾期、库存积压？",
    ]
    seen, uniq = set(), []
    for q in questions:
        if q not in seen:
            seen.add(q)
            uniq.append(q)
    questions = uniq[:10]

    notes = []
    if "date" not in cols:
        notes.append("表里没认出日期列，只做了整体汇总，没有环比、同比；要看趋势，加一列「月份」（写成 2025-01）。")
    for role, name in (("cost", "成本"), ("expense", "费用"), ("headcount", "人数"),
                       ("orders", "订单数"), ("customers", "客户数"), ("repeat", "复购客户数")):
        if role not in cols:
            notes.append(f"表里没有{name}列：" +
                         {"cost": "没算毛利和毛利率。", "expense": "没算费用率。", "headcount": "没算人效。",
                          "orders": "没算客单价。", "customers": "没算复购率。",
                          "repeat": "没算复购率。"}[role])
    if not any(m["yoy"] is not None for m in months):
        notes.append("没有上一年同月的数据，没算同比；把表扩到 24 个月就有同比了。")
    notes.append("毛利率、费用率按原表数字算；复购率、客单价是按列名直接汇总的近似值，口径以公司财务为准。")
    notes.append("没算净利（缺费用细分和税）、现金流、应收账龄、存货周转（需要存货余额）。")
    if skipped:
        notes.append(f"有 {len(skipped)} 行日期认不出，没算进去（例：第 {skipped[0][0]} 行「{skipped[0][1]}」）。")
    if multi:
        notes.append("同一个月有多行（" + "、".join(multi[:6]) + "）：金额已加总，人数取了平均；"
                     "如果一行是一个门店或团队，人数应先合计再算人效。")

    return {"period": s["period"], "n": n, "source": meta[0], "overview": overview,
            "overall_rows": overall_rows, "m_head": m_head, "m_rows": m_rows,
            "anomalies": anomalies, "questions": questions, "notes": notes}


# ---------- 命令 ----------

def cmd_metrics(a):
    print("经营指标口径（公式 + 注意点）。口径一旦定了就别中途改，不然同比、环比全废。\n")
    for i, (name, formula, notes) in enumerate(METRICS, 1):
        print(f"{i}. {name}")
        print(f"   公式：{formula}")
        for t in notes:
            print(f"   · {t}")
        print()
    print("提醒：指标要和财务账面能对上；本技能按表里的数算，口径以公司财务为准。")
    return 0


def cmd_brief(a):
    print("经营分析五步：看大盘 → 拆结构 → 找异常 → 归因 → 动作")
    print("顺序别换：先看整体再拆结构，先找异常再归因，最后一定落到动作，否则开会等于念数。\n")
    for i, (step, goal, qs, out) in enumerate(FRAMEWORK, 1):
        print(f"【{step}】{goal}")
        for j, q in enumerate(qs, 1):
            print(f"  {j}. {q}")
        print(f"  → 这步产出：{out}")
        if i < len(FRAMEWORK):
            print()
    print("\n开会时记住三条：")
    print("· 每个异常都要落到「谁、什么时候、做什么」，没落到动作的分析白做。")
    print("· 一次只追 3 个以内的异常，追多了哪个都追不深。")
    print("· 数字先和财务对上，再谈原因；数不对，归因都是猜。")
    return 0


def cmd_analyze(a):
    f = hk.need_file(a.file)
    if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv", ".xls"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；老的 .xls 先用 Excel 另存为 .xlsx")
    rows, sheet, _ = read_rows(f, a.sheet)
    hrow, cols = find_header(rows)
    if hrow is None or not cols:
        raise hk.UserError("没找到表头：第一行写列名（月份、营业收入、营业成本、费用、员工人数），第二行开始写数")
    headers = rows[hrow]
    if looks_wide(rows):
        raise hk.UserError("这张表是一列一个月（横向排的），先转成一行一个月：第一列写月份、后面列写营收/成本/费用，"
                           "表头分别是「月份」「营业收入」「营业成本」「费用」，再跑。")
    if "revenue" not in cols:
        names = "、".join(str(h) for h in headers if str(h or "").strip())[:120]
        raise hk.UserError(f"没认出营收列。表头是：{names}。把收入那列的表头改成「营业收入」或「营收」再跑")
    units = {r: unit_of(headers[i]) for r, i in cols.items() if r in MONEY_ROLES}
    recs, skipped = parse_rows(rows, hrow, cols, units)
    if not any(r.get("revenue") is not None for r in recs):
        raise hk.UserError("营收列没读到数字：如果表里是公式，先用 Excel 或 WPS 打开、另存一次再跑")

    has_date = "date" in cols
    months = enrich(aggregate(recs, has_date))
    s = overall_stats(months)
    anomalies = find_anomalies(months)
    multi = [m["label"] for m in months if m["n"] > 1] if has_date else []

    print(f"读到：{f.name}（sheet：{sheet}，表头第 {hrow + 1} 行）")
    print("认出：" + "　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in DISPLAY if r in cols))
    if skipped:
        print(f"跳过 {len(skipped)} 行：日期认不出（第 {skipped[0][0]} 行「{skipped[0][1]}」）")
    if multi:
        print(f"注意：{'、'.join(multi[:6])} 各有多行，金额已加总、人数取平均")
    print(f"期间：{s['period']}，{s['n']} 个月\n")

    print("== 概览 ==")
    for t in (f"总营收 {fmt_money(s['total_rev'])}，月均 {fmt_money(s['avg_rev'])}。",
              f"整体毛利率 {fmt_pct(s['gm'])}，整体费用率 {fmt_pct(s['er'])}，人均月营收 {fmt_money(s['percap'])}。"
              if s["gm"] is not None or s["er"] is not None or s["percap"] is not None else "",
              f"最近月 {last_name(s['last'])}：营收 {fmt_money(s['last']['rev'])}，"
              f"环比 {fmt_chg(s['last']['mom'])}，同比 {fmt_chg(s['last']['yoy'])}。" if s["last"] else ""):
        if t:
            print("· " + t)

    print("\n== 月度 ==")
    spec = table_spec(cols, months)
    print_table([t for t, _ in spec], [[f(m) for _, f in spec] for m in months])

    print(f"\n== 异常 {len(anomalies)} 条 ==")
    if anomalies:
        for an in anomalies:
            print(f"{an['level']} {an['month']} {an['metric']}：{an['what']}"
                  + (f"，涉及约 {fmt_money(an['amount'])}" if an.get("amount") else ""))
            print(f"   可能原因：{REASONS.get(an['kind'], [''])[0]}等 {len(REASONS.get(an['kind'], []))} 种，见报告第四部分")
            print(f"   先问：{ASKS.get(an['kind'], [''])[0].replace('{amt}', fmt_money(an.get('amount')))}")
    else:
        print("没有触发异常规则（营收环比 ±30%、毛利率低于均值 2 个标准差、费用率突增）。")

    meta = [f"{f.name}（sheet：{sheet}）", f"期间：{s['period']}，{s['n']} 个月", "金额单位：按原表数值（元）"]
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    docx_out = hk.new_path(outdir / "经营分析报告.docx")
    xlsx_out = hk.new_path(outdir / "经营指标.xlsx")
    ctx = build_context(months, s, anomalies, cols, skipped, multi, meta)
    report_docx(docx_out, ctx)
    report_xlsx(xlsx_out, months, s, anomalies, meta)

    print("\n已出：")
    print(f"  {docx_out}")
    print(f"  {xlsx_out}")
    print("\n下一步：把报告第四部分的「可能原因」用业务事实核实，第五部分的问题带去经营会；")
    print("要汇报 PPT，把这份报告交给 hopkit-report-ppt。")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    f = hk.need_file(a.file)
    if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv", ".xls"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；老的 .xls 先用 Excel 另存为 .xlsx")
    rows, sheet, _ = read_rows(f, a.sheet)
    hrow, cols = find_header(rows)
    if hrow is None:
        raise hk.UserError("没找到表头：第一行写列名（月份、营业收入、营业成本、费用、员工人数）")
    headers = rows[hrow]
    units = {r: unit_of(headers[i]) for r, i in cols.items() if r in MONEY_ROLES}
    recs, skipped = parse_rows(rows, hrow, cols, units)
    multi = {}
    for r in recs:
        if r["month"]:
            multi[r["month"]] = multi.get(r["month"], 0) + 1

    if looks_wide(rows):
        print(f"检查：{f.name}（sheet：{sheet}，表头第 {hrow + 1} 行）")
        print("\n⚠ 这张表是一列一个月（横向排的），没法按月度分析。")
        print("   怎么补：转成一行一个月——第一列写月份（2025-01），后面列写营业收入、营业成本、费用、员工人数，"
              "一行一个月的数；转好再跑 check 和 analyze。")
        return 0
    print(f"检查：{f.name}（sheet：{sheet}，表头第 {hrow + 1} 行，数据 {len(recs)} 行）")
    print("认出的列：" + ("　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in DISPLAY if r in cols)
                          or "一列都没认出来"))
    print()
    issues = []

    if hrow > 0:
        print(f"· 表头在第 {hrow + 1} 行，前面 {hrow} 行当作标题跳过了；如果是两行表头，合并成一行更稳。\n")

    if "revenue" not in cols:
        issues.append(("✘", "没认出营收列",
                       "加一列收入，表头写「营业收入」「营收」「收入」「销售额」之一；单位写进表头，如「营业收入（万元）」。"))
    if "date" not in cols:
        issues.append(("⚠", "没认出日期列",
                       "加一列「月份」，一行一个月的写成 2025-01 或 2025年1月；没有日期就出不了环比、同比。"))
    for role, why, fix in (
            ("cost", "没认出成本列，算不了毛利和毛利率",
             "加一列「营业成本」，只放直接成本（材料、直接人工、包材运费这类履约费用）；"
             "别把销售、管理费用并进来，否则毛利率和同行没法比。"),
            ("expense", "没认出费用列，算不了费用率",
             "加一列「费用」或「期间费用」，放销售、管理、研发、财务费用的合计；人员和投放要能拆开。"),
            ("headcount", "没认出人数列，算不了人效",
             "加一列「员工人数」，写每个月在册人数（月初月末平均）；兼职按工时折算，外包算不算要定死。")):
        if role not in cols:
            issues.append(("⚠", why, fix))

    data_rows = [i for i in range(hrow + 1, len(rows))
                 if rows[i] and any(c is not None and str(c).strip() != "" for c in rows[i])]


    # 空值 / 非数字
    for role in ("date", "revenue", "cost", "expense", "headcount"):
        if role not in cols:
            continue
        i = cols[role]
        blank, nonnum = [], []
        for rn in data_rows:
            r = rows[rn]
            cell = r[i] if i < len(r) else None
            if cell is None or str(cell).strip() == "":
                blank.append(rn + 1)
            elif role != "date" and to_num(cell) is None:
                nonnum.append((rn + 1, str(cell)[:12]))
        if blank:
            issues.append(("⚠", f"{ROLE_NAME[role]}列有 {len(blank)} 个空格子（第 "
                                 f"{'、'.join(str(x) for x in blank[:5])}{' 等' if len(blank) > 5 else ''} 行）",
                           "补上原数；确实没有的写 0 并在备注里说明原因，不要留空——空着会被当成缺数据，"
                           "这一列对应的指标整月都算不出来。"))
        if nonnum:
            issues.append(("⚠", f"{ROLE_NAME[role]}列有 {len(nonnum)} 个不是数字（第 "
                                 f"{'、'.join(str(x[0]) for x in nonnum[:5])} 行，如「{nonnum[0][1]}」）",
                           "去掉「元」「万」「，」「—」这些字符，只留数字；负数用 -1200 或 (1200)。"))

    # 负值
    for role in ("revenue", "cost", "expense", "headcount", "orders"):
        if role not in cols:
            continue
        neg = [(r["row"], r.get(role)) for r in recs if (r.get(role) or 0) < 0]
        if neg:
            issues.append(("⚠", f"{ROLE_NAME[role]}有 {len(neg)} 个负数（第 {'、'.join(str(x[0]) for x in neg[:5])} 行）",
                           "退货、冲销、返利单列一行并写明原因，不要直接冲减当月数，否则毛利率、环比会被算歪。"
                           if role != "headcount" else "人数不能为负：核对是不是把离职写成负数了。"))

    # 日期认不出
    if "date" in cols and skipped:
        issues.append(("✘", f"有 {len(skipped)} 行日期认不出（第 {'、'.join(str(x[0]) for x in skipped[:5])} 行，"
                             f"如「{skipped[0][1]}」）",
                       "统一成 2025-01 或 2025年1月；Excel 里设成「日期」格式也行。认不出的行不会进分析。"))

    # 月份
    keys = sorted(k for k in multi)
    if len(keys) >= 2:
        miss = []
        k = keys[0]
        while k <= keys[-1]:
            if k not in multi:
                miss.append(mlab(k))
            k = shift(k, 1)
        if miss:
            issues.append(("⚠", f"月份不连续，缺 {len(miss)} 个月：{'、'.join(miss[:12])}"
                                 + (" 等" if len(miss) > 12 else ""),
                           "缺的月份补一行，金额写 0，备注写「停业/无数据」；直接跳过会让环比、同比对错月份。"))
    dup_months = [mlab(k) for k, v in multi.items() if v > 1]
    if dup_months:
        issues.append(("·", f"同一个月有多行：{'、'.join(dup_months[:8])}" + (" 等" if len(dup_months) > 8 else ""),
                       "如果是分门店、分渠道，analyze 会自动加总（人数取平均），不用改；如果是重复导入，"
                       "用订单数或明细核一下，去掉重复的那份。"))

    # 完全重复行
    seen, dups = {}, []
    for rn in data_rows:
        key = tuple(str(c).strip() for c in rows[rn])
        if not any(key):
            continue
        if key in seen:
            dups.append((seen[key] + 1, rn + 1))
        else:
            seen[key] = rn
    if dups:
        issues.append(("✘", f"{len(dups)} 行和前面的行完全一样（第 "
                             f"{'、'.join(f'{a} 和 {b}' for a, b in dups[:4])} 行）",
                       "多半是复制粘贴或导入了两遍：删掉多余的那份，否则营收会被算成两倍。"))

    # 数值合理性
    revs = [(r["row"], r.get("revenue")) for r in recs if r.get("revenue") is not None]
    if revs:
        med = statistics.median([v for _, v in revs])
        has_wan = any(unit_of(headers[cols[r]]) > 1 for r in ("revenue", "cost", "expense") if r in cols)
        if 0 < med < 500 and not has_wan:
            issues.append(("⚠", f"营收的中位数只有 {med:,.0f}，像是用「万元」记的",
                           "如果单位是万元，把表头改成「营业收入（万元）」，技能会自动乘 10000；"
                           "不改的话人效、客单价会小 10000 倍。"))
        zero = [r["row"] for r in recs if r.get("revenue") == 0]
        if zero:
            issues.append(("·", f"有 {len(zero)} 行营收是 0（第 {'、'.join(str(x) for x in zero[:5])} 行）",
                           "确认是真的没营业，还是漏填；漏填会让环比出现假的暴跌。"))
    # 毛利率异常
    ms = enrich(aggregate(recs, "date" in cols))
    bad = [(m["label"], m["gm"]) for m in ms if m["gm"] is not None and (m["gm"] < 0 or m["gm"] > 0.9)]
    if bad:
        issues.append(("⚠", "毛利率不正常：" + "、".join(f"{k} {fmt_pct(v)}" for k, v in bad[:4]),
                       "毛利率为负，先查成本是不是算重了、把费用并进了成本；超过 90%，多半是成本列漏项"
                       "（只算了材料，没算人工和履约费用）。"))

    for lv, title, fix in issues:
        print(f"{lv} {title}")
        print(f"   怎么补：{fix}\n")
    if not issues:
        print("✔ 没查出明显问题，可以直接 analyze。")
    else:
        n_bad = sum(1 for x in issues if x[0] == "✘")
        print(f"共 {len(issues)} 条：✘ {n_bad} 条必须先改，其余留意。改完再跑：analyze {f.name}")
    return 0


SAMPLE = [
    ("2025-01", 1180000, 706000, 262000, 18, 1180, 890, 267, "正常月份"),
    ("2025-02", 1020000, 618000, 244000, 18, 1015, 760, 228, "春节，营业天数少 3 天"),
    ("2025-03", 690000, 452000, 238000, 18, 680, 520, 156, "春节后淡季，营业天数少 6 天，一个渠道停投"),
    ("2025-04", 1240000, 744000, 275000, 19, 1245, 930, 288, "恢复正常，补了一波投放"),
    ("2025-05", 1310000, 786000, 289000, 19, 1300, 980, 310, "正常月份"),
    ("2025-06", 1450000, 878000, 318000, 20, 1440, 1070, 342, "618 大促"),
    ("2025-07", 1280000, 772000, 291000, 20, 1270, 950, 304, "正常月份"),
    ("2025-08", 1190000, 916000, 272000, 20, 1180, 880, 273, "采购价上调，返工一批，成本占比升高"),
    ("2025-09", 1260000, 760000, 286000, 20, 1250, 930, 297, "正常月份"),
    ("2025-10", 1330000, 797000, 508000, 21, 1310, 980, 325, "一次性：门店装修 16 万 + 罚款 4 万"),
    ("2025-11", 1410000, 846000, 310000, 21, 1390, 1030, 350, "双十一，投放加大"),
    ("2025-12", 1520000, 924000, 336000, 21, 1480, 1100, 385, "年末冲量"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "经营示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "经营数据"
    ws["A1"] = "示例门店 2025 年月度经营台账（数字是编的，只用来试 analyze / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["月份", "营业收入（元）", "营业成本（元）", "费用（元）", "员工人数", "订单数", "客户数", "复购客户数", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if 2 <= j <= 4:
                c.number_format = "#,##0"
            elif j in (6, 7, 8):
                c.number_format = "#,##0"
    for j, w in enumerate([10, 16, 16, 12, 10, 9, 9, 12, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(out))
    print(f"已存：{out}")
    print("这份示例里故意留了 3 个问题，用来试分析能不能找出来：")
    print("  · 3 月营收环比 -32%（春节后淡季，营业天数少、一个渠道停投）")
    print("  · 8 月成本突然升高，毛利率掉到 23%（采购涨价 + 返工）")
    print("  · 10 月一笔一次性费用，费用率跳到 38%（装修 + 罚款）")
    print("\n接着跑：analyze 经营示例.xlsx　和　check 经营示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读 Excel、能写指标表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写 Word 报告")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="jy.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("metrics", help="常用经营指标的口径、公式和注意点")
    s.add_parser("brief", help="经营分析框架：看大盘→拆结构→找异常→归因→动作")
    c = s.add_parser("analyze", help="读经营数据，出 Word 报告和指标 Excel")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="数据质量检查：缺列、空值、负值、断月、重复行")
    c.add_argument("file")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="出一份 12 个月的示例经营表")
    c.add_argument("--out")
    return hk.run(p, {"metrics": cmd_metrics, "brief": cmd_brief, "analyze": cmd_analyze,
                      "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
