"""直播复盘：读直播场次数据（场次、开播时间、时长、场观、峰值人数、平均停留、新增粉丝、
成交人数、成交金额、订单数、退款金额、商品点击、讲解次数），算转化率、UV 价值、客单价、
退款率、GPM、涨粉率，按 5 条规则找问题，出《直播复盘表.xlsx》和《复盘报告.docx》。
全部在本机算，不联网、不调模型，只读用户指定的那个文件。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import statistics
import sys
import unicodedata
from datetime import date, datetime, timedelta, time as dtime
from pathlib import Path

import hk_route as hk

hk.ROOT = Path(__file__).resolve().parent.parent  # find/list 读技能目录的 references/routes.json

DISCLAIM = ("报告只按表里的数算，没有的数一律留空、不估。退款、结算金额以平台后台为准；"
            "「可能原因」是按常见情况列的候选，要拿直播间回放、投放报表、商品明细核实过再写进汇报。")

# ---------- 口径与规则 ----------

METRIC_DOCS = [
    ("转化率", "转化率 = 成交人数 ÷ 场观 × 100%",
     ["分母用场观（观看人数 / UV），不是曝光量；同一批场次必须用同一种口径",
      "转化率低先分清是「人不对」还是「货不对」：对照商品点击和讲解节奏看",
      "和 UV 价值一起看：转化低但客单价高，UV 价值可能并不差"]),
    ("UV 价值", "UV 价值 = 成交金额 ÷ 场观（元/人）",
     ["每个进来的人值多少钱，投流算投产比时用它乘场观",
      "比转化率更综合：转化率和客单价任一变化都会体现在这里",
      "低于同批场次均值的 70%，基本可以判定承接有问题"]),
    ("客单价", "客单价 = 成交金额 ÷ 成交人数；有订单数时也可以按订单算（单均价）",
     ["按成交人数算，和按订单算不是一个数，报告里写清用的是哪个",
      "客单价高可能是卖了贵的，也可能是低价品没卖动，配合成交人数一起看",
      "专场和日常场不要直接比，货盘不一样"]),
    ("退款率", "退款率 = 退款金额 ÷ 成交金额 × 100%",
     ["用金额不用单数：一笔大额退款和几十笔小额退款，对 GMV 的影响完全不同",
      "退款有滞后：报告里要写清是「本场产生的退款」还是「本场结算的退款」",
      "超过 15% 先查货品和描述是否一致，再看物流和尺码"]),
    ("GPM（千次观看成交）", "GPM = 成交金额 ÷ 场观 × 1000（元/千次观看）",
     ["每 1000 个观看带来多少成交额，是平台的流量效率指标，投流时用它算投产比",
      "GPM = 转化率 × 客单价 × 1000，拆开就知道该提转化还是提客单",
      "只和同一账号的其他场次比，别跨品类比"]),
    ("平均停留", "平均停留 = 总观看时长 ÷ 场观（秒）；表里直接给就按表里的",
     ["停留是转化的前提，低于 60 秒基本没机会把一个品讲清楚",
      "停留短多半是开场没钩子、画面或声音有问题，或者进来的人不是目标人群",
      "按场观加权算整体停留，不要用各场停留的简单平均"]),
    ("涨粉率", "涨粉率 = 新增粉丝 ÷ 场观 × 100%",
     ["衡量这场除了卖货，有没有把人留下来",
      "涨粉率高、成交低，说明内容有人看但货没接住；反过来是纯卖货场",
      "涨粉要和投放花费一起看，别只看数字大小"]),
]

AGG_DOCS = [
    ("场均场观", "总场观 ÷ 场次数（简单平均，用来判断哪一场「场观高」）",
     "判断「场观高不高」用场均；判断「转化率好不好」用整体加权，两个不能混"),
    ("整体转化率", "总成交人数 ÷ 总场观（加权，不是各场转化率的平均）",
     "简单平均会让小场次和大场次同权，一场 3000 人 10% 的场会带偏结论"),
    ("整体 UV 价值", "总成交金额 ÷ 总场观",
     "这就是「同场次均值」，规则五拿它做基准"),
    ("整体平均停留", "Σ(每场平均停留 × 该场场观) ÷ 总场观（按场观加权）",
     "大场次停留短，对整体的影响比小场次大，所以要加权"),
]

RULES = [
    ("场观高转化低", "高",
     "场观 ≥ 场均场观 × 1.2，且转化率 < 整体转化率 × 0.8",
     "流量比平时多，但没有被接住。要么人群泛（投放或短视频带来的不是目标客群），"
     "要么开场的话术、货品、福利没跟上，人进来就走。",
     ["这场投了什么、自然流量占多少，人群包和平时一样吗",
      "开场 10 分钟讲了什么：有没有引流款、福利机制、明确的停留理由",
      "评论区问得最多的是哪个品，主播有没有接住"],
     ["开场 10 分钟内把引流款和福利机制讲清楚，先把停留和互动拉起来，再进正价品",
      "把本场卖得最好的 1–2 个品挪到前 30 分钟，用它们承接泛流量",
      "核对投放人群包；泛流量场次加一道「关注 + 加购」的钩子，别只冲人数"]),
    ("停留短", "中",
     "平均停留 < 60 秒，或低于整体平均停留的 70%",
     "人留不住，后面的讲解、逼单、成交都无从谈起。停留是整场的地基。",
     ["开播前 3 分钟的画面、声音、贴片、福利口播是否正常",
      "进来的流量来源：推荐流量还是关注/私域，两者的停留基线不一样",
      "是不是一开场就在讲正价品，没有钩子"],
     ["开场 5 分钟固定「福利 + 抽奖 + 下一个品预告」，把平均停留拉到 90 秒以上",
      "每 15–20 分钟做一次留人动作（抽奖、秒杀、答疑），不要连续讲 30 分钟一个品",
      "检查画质、声音、网络；画面卡顿和声音小的场次，停留一定低"]),
    ("退款率高", "高",
     "退款率 > 15%，或高于整体退款率 5 个百分点以上",
     "卖出去的钱又退回来了，等于白干一场，还会拉低账号权重和后续流量。",
     ["退款集中在哪几个品：尺码、色差、质量和描述不符，哪一类",
      "是不是冲动下单多（低价秒杀、福袋），发货和物流跟不跟得上",
      "退款是当场退还是签收后退，两者原因不一样"],
     ["把退款最高的 1–2 个品单独拉出来，对照详情页和直播话术，改描述、补尺码表",
      "发货时效和包装写进流程，承诺的时间要留余量",
      "下一场开场口播里加一段「售后无忧」，把退货顾虑提前说掉"]),
    ("讲解多成交少", "中",
     "讲解次数 ≥ 场均讲解次数 × 1.2，且成交人数 < 场均成交人数 × 0.8",
     "讲得多、卖得少，说明讲的方式或货品本身有问题：讲的是卖点不是买点，或者价格没有优势。",
     ["每讲一个品平均成交几个人，哪些品讲了两遍还没人买",
      "讲解时长和逼单环节够不够，还是只念了参数",
      "这些品的价格、赠品、库存和竞品比有没有优势"],
     ["砍掉讲了两遍还不出单的品，把时间让给转化率高的品",
      "每个品固定「痛点 → 演示 → 价格锚点 → 限时机制」四步，讲完立刻逼单",
      "按「每讲 1 次成交人数」给商品排名，下一场按排名排品"]),
    ("UV 价值低", "高",
     "UV 价值 < 同批场次 UV 价值均值的 70%",
     "每个进来的人只贡献了很少的钱，要么转化差，要么客单价低，要么两者都差。",
     ["拆开看：是转化率低还是客单价低（UV 价值 = 转化率 × 客单价）",
      "这场的人群和货盘，和前几场正常场次差在哪",
      "有没有把流量浪费在和目标客群不匹配的品上"],
     ["按拆解结果动手：转化差就改承接和逼单，客单价低就加组合装、提高客单的搭售",
      "把高 UV 价值的场次做成模板：开场、排品、话术、机制照抄一遍",
      "下一场把 UV 价值当第一指标，每 30 分钟对一次"]),
]

GENERAL_ACTS = [
    "每场结束 30 分钟内把数填进同一张表，别等一周后凭记忆补",
    "下一场开播前，只看三个数：上一场的 UV 价值、转化率、退款率，定一个要改的点",
    "固定排品结构：引流款 1–2 个、利润款 2–3 个、福利款 1 个，每场不临时大改",
]

ROLE_NAME = {"session": "场次", "start": "开播时间", "dur": "时长", "uv": "场观",
             "peak": "峰值人数", "stay": "平均停留", "fans": "新增粉丝", "buyers": "成交人数",
             "gmv": "成交金额", "orders": "订单数", "refund": "退款金额", "clicks": "商品点击",
             "explain": "讲解次数"}

ROLE_ORDER = ["session", "start", "dur", "uv", "gmv", "buyers", "orders", "refund",
              "peak", "stay", "fans", "clicks", "explain"]
DISPLAY = ["session", "start", "dur", "uv", "peak", "stay", "fans", "buyers", "gmv",
           "orders", "refund", "clicks", "explain"]
NUM_ROLES = ("uv", "peak", "fans", "buyers", "gmv", "orders", "refund", "clicks", "explain")

ALIASES = {
    "session": ["直播场次", "场次名称", "场次编号", "直播场号", "场次", "场号", "日期",
                "session", "liveid"],
    "start": ["开播时间", "直播开始时间", "开播日期时间", "开播日期", "开始时间", "开播",
              "starttime", "start", "begintime"],
    "dur": ["直播时长", "开播时长", "播时长", "时长", "duration", "livetime"],
    "uv": ["场观人数", "观看人数", "观看人次", "总观看人数", "累计观看人数", "场观", "uv"],
    "gmv": ["成交金额", "成交总额", "支付金额", "销售额", "成交额", "gmv", "sales"],
    "buyers": ["成交人数", "成交用户数", "成交客户数", "购买人数", "下单人数", "买家数",
               "buyers", "buyercount"],
    "orders": ["成交订单数", "支付订单数", "成交笔数", "订单数量", "成交订单", "订单数",
               "订单量", "orders", "ordercount"],
    "refund": ["退款金额", "退货金额", "售后金额", "退款", "退货", "refund"],
    "peak": ["峰值在线人数", "最高在线人数", "峰值人数", "最高在线", "在线峰值", "峰值", "peak"],
    "stay": ["平均停留秒数", "平均停留时长", "平均停留时间", "平均观看时长", "平均停留",
             "人均停留", "停留时长", "停留", "stay"],
    "fans": ["新增粉丝数", "新增关注数", "新增粉丝", "新增关注", "涨粉数", "涨粉", "fans"],
    "clicks": ["商品点击次数", "商品点击数", "点击次数", "商品点击", "点击量", "clicks"],
    "explain": ["商品讲解次数", "讲品次数", "讲解次数", "上架次数", "讲解", "explain"],
}
EXCLUDE = ("率", "占比", "比重", "同比", "环比", "单价", "人均", "预算", "目标", "计划",
           "累计", "价值", "gpm", "排名")


# ---------- 通用小工具 ----------

def dw(s):
    """显示宽度：中文算 2"""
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
        print("  ".join(pad(v, widths[i], right=(i > 0)) for i, v in enumerate(r)))


def fmt_num(x, nd=0):
    return "—" if x is None else f"{x:,.{nd}f}"


def fmt_pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def fmt_money(x):
    if x is None:
        return "—"
    a = abs(x)
    if a >= 1e8:
        return f"{x / 1e8:,.2f} 亿元"
    if a >= 1e4:
        return f"{x / 1e4:,.1f} 万元"
    return f"{x:,.0f} 元"


def fmt_uvv(x):
    """UV 价值：元/人，保留两位"""
    return "—" if x is None else f"{x:.2f} 元"


def fmt_sec(x):
    return "—" if x is None else f"{x:.0f} 秒"


# ---------- 读表 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def unit_of(h):
    s = str(h or "")
    if "亿" in s:
        return 1e8
    if "千" in s:
        return 1e3
    if "万" in s:
        return 1e4
    return 1


def detect_columns(headers):
    """按表头认列：先精确匹配，再按最长别名匹配，避免「成交金额」被「成交」抢走"""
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


def find_header(rows):
    best = (0, None, {})
    for i, r in enumerate(rows[:12]):
        cols = detect_columns(r)
        score = len(cols) + (2 if ("uv" in cols or "gmv" in cols) else 0)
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
    s = s.split("(")[0]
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
    if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s):
        return None
    x = float(s)
    return -x if neg else x


def parse_duration(v, hint=1.0):
    """时长统一成分钟：210、3.5 小时、3小时30分、03:30、01:02:03、Excel 时间格式都认"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, dtime):
        return v.hour * 60 + v.minute + v.second / 60
    if isinstance(v, timedelta):
        return v.total_seconds() / 60
    if isinstance(v, (int, float)):
        return float(v) * hint
    s = str(v).strip().replace("：", ":")
    if not s:
        return None
    m = re.fullmatch(r"(\d+):(\d{1,2})(?::(\d{1,2}))?", s)
    if m:
        if m.group(3) is not None:
            return int(m.group(1)) * 60 + int(m.group(2)) + int(m.group(3)) / 60
        return int(m.group(1)) * 60 + int(m.group(2))
    h = re.search(r"(\d+(?:\.\d+)?)\s*(?:小时|个?时|h(?![a-z]))", s, re.I)
    mi = re.search(r"(\d+(?:\.\d+)?)\s*(?:分钟|分|min)", s, re.I)
    se = re.search(r"(\d+(?:\.\d+)?)\s*(?:秒|s(?![a-z]))", s, re.I)
    if h or mi or se:
        return ((float(h.group(1)) * 60 if h else 0.0)
                + (float(mi.group(1)) if mi else 0.0)
                + (float(se.group(1)) / 60 if se else 0.0))
    x = to_num(v)
    return None if x is None else x * hint


def parse_seconds(v, hint=1.0):
    """停留统一成秒：118、118秒、1分58秒、01:58、1:02:03 都认"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, dtime):
        return v.hour * 3600 + v.minute * 60 + v.second
    if isinstance(v, timedelta):
        return v.total_seconds()
    if isinstance(v, (int, float)):
        return float(v) * hint
    s = str(v).strip().replace("：", ":")
    if not s:
        return None
    m = re.fullmatch(r"(\d+):(\d{1,2}):(\d{1,2})", s)
    if m:
        return int(m.group(1)) * 3600 + int(m.group(2)) * 60 + int(m.group(3))
    m = re.fullmatch(r"(\d+):(\d{1,2})", s)
    if m:
        return int(m.group(1)) * 60 + int(m.group(2))
    mi = re.search(r"(\d+(?:\.\d+)?)\s*(?:分钟|分)", s)
    se = re.search(r"(\d+(?:\.\d+)?)\s*(?:秒|s(?![a-z]))", s, re.I)
    if mi or se:
        return (float(mi.group(1)) * 60 if mi else 0.0) + (float(se.group(1)) if se else 0.0)
    x = to_num(v)
    return None if x is None else x * hint


def parse_start(v):
    """开播时间：datetime、Excel 序列号、2025-11-03 19:30、11-03 19:30、11月3日 19:30 都认。
    没有年份的按 1900 年存，显示时只显示月日。"""
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day)
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        x = float(v)
        if 20000 <= x <= 80000:
            try:
                from openpyxl.utils.datetime import from_excel
                return from_excel(x)
            except Exception:  # noqa: BLE001
                return None
        return None
    s = str(v).strip().replace("：", ":")
    if not s:
        return None
    m = re.search(r"((?:19|20)\d{2})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?"
                  r"(?:[ T]*(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?", s)
    if m:
        try:
            return datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)),
                            int(m.group(4) or 0), int(m.group(5) or 0), int(m.group(6) or 0))
        except ValueError:
            return None
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})(?:[ T]?(\d{2})(\d{2}))?", s)
    if m:
        try:
            return datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)),
                            int(m.group(4) or 0), int(m.group(5) or 0))
        except ValueError:
            return None
    m = re.search(r"(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?(?:[ T]*(\d{1,2}):(\d{1,2}))?", s)
    if m:
        try:
            return datetime(1900, int(m.group(1)), int(m.group(2)),
                            int(m.group(3) or 0), int(m.group(4) or 0))
        except ValueError:
            return None
    return None


def fmt_start(d):
    if d is None:
        return "—"
    s = d.strftime("%m-%d") if d.year == 1900 else d.strftime("%Y-%m-%d")
    if d.hour or d.minute:
        s += d.strftime(" %H:%M")
    return s


def read_rows(f):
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
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        best = None
        for name in wb.sheetnames:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if len(rows) > 20000:
                rows = rows[:20000]
            if not rows:
                continue
            _, cs = find_header(rows)
            score = len(cs) + (3 if ("uv" in cs or "gmv" in cs) else 0)
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError("这个 Excel 是空的")
        return best[2], best[1]
    finally:
        wb.close()


def sess_label(v, idx):
    if v is None or str(v).strip() == "":
        return f"第{idx}场"
    if isinstance(v, datetime):
        return fmt_start(v)
    if isinstance(v, (int, float)) and not isinstance(v, bool) and float(v).is_integer():
        return f"第{int(v)}场"
    s = str(v).strip()
    return f"第{s}场" if s.isdigit() else s


def parse_sessions(rows, hrow, cols, units, dur_hint, stay_hint):
    ss, bad_time = [], []
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx] or []
        if all(c is None or str(c).strip() == "" for c in r):
            continue
        head = str(r[0] if r else "").strip()
        if re.search(r"^(合\s*计|总\s*计|小\s*计|平\s*均)", head):
            continue
        s = {"row": idx + 1}
        if "session" in cols and cols["session"] < len(r):
            s["label"] = sess_label(r[cols["session"]], len(ss) + 1)
        else:
            s["label"] = f"第{len(ss) + 1}场"
        for role in NUM_ROLES:
            if role in cols and cols[role] < len(r):
                x = to_num(r[cols[role]])
                if x is not None:
                    s[role] = x * units.get(role, 1.0)
        if "dur" in cols and cols["dur"] < len(r):
            x = parse_duration(r[cols["dur"]], dur_hint)
            if x is not None:
                s["dur"] = x
        if "stay" in cols and cols["stay"] < len(r):
            x = parse_seconds(r[cols["stay"]], stay_hint)
            if x is not None:
                s["stay"] = x
        sc = cols.get("start")
        from_sess = False
        if sc is None and "session" in cols:
            # 没「开播时间」但有「日期」式的场次列，借它当时间；纯编号 1、2、3 不算
            v = r[cols["session"]] if cols["session"] < len(r) else None
            if isinstance(v, (datetime, date)) or (isinstance(v, str)
                                                   and re.search(r"\d{1,2}\s*[-/.月]\s*\d{1,2}", v)):
                sc = cols["session"]
                from_sess = True
        if sc is not None and sc < len(r):
            cell = r[sc]
            d = parse_start(cell)
            if d is not None:
                s["start"] = d
                if not from_sess:
                    s["start_txt"] = fmt_start(d)
            elif cell is not None and str(cell).strip():
                bad_time.append((idx + 1, str(cell)[:20]))
        if not any(k in s for k in NUM_ROLES):
            continue
        ss.append(s)
    return ss, bad_time


def metrics(s):
    uv, gmv = s.get("uv"), s.get("gmv")
    buyers, orders = s.get("buyers"), s.get("orders")
    m = {}
    m["conv"] = buyers / uv if (uv and buyers is not None) else None
    m["uv_value"] = gmv / uv if (uv and gmv is not None) else None
    base = buyers if (buyers not in (None, 0)) else orders
    m["aov"] = gmv / base if (gmv is not None and base) else None
    m["refund_rate"] = s.get("refund", 0) / gmv if (gmv and "refund" in s) else None
    m["gpm"] = gmv / uv * 1000 if (uv and gmv is not None) else None
    m["fans_rate"] = s.get("fans", 0) / uv if (uv and "fans" in s) else None
    return m


def summarize(ss, ms):
    def tot(k):
        v = [s[k] for s in ss if s.get(k) is not None]
        return sum(v) if v else None

    def cnt(k):
        return len([s for s in ss if s.get(k) is not None])

    a = {"n": len(ss)}
    for k in ("uv", "gmv", "buyers", "orders", "refund", "fans", "peak", "clicks", "explain"):
        a[k] = tot(k)
    n_uv = cnt("uv") or 1
    a["mean_uv"] = a["uv"] / n_uv if a["uv"] is not None else None
    a["conv"] = a["buyers"] / a["uv"] if (a["uv"] and a["buyers"] is not None) else None
    a["uv_value"] = a["gmv"] / a["uv"] if (a["uv"] and a["gmv"] is not None) else None
    base = a["buyers"] if a["buyers"] else a["orders"]
    a["aov"] = a["gmv"] / base if (a["gmv"] is not None and base) else None
    a["refund_rate"] = a["refund"] / a["gmv"] if (a["gmv"] and a["refund"] is not None) else None
    a["gpm"] = a["gmv"] / a["uv"] * 1000 if (a["uv"] and a["gmv"] is not None) else None
    a["fans_rate"] = a["fans"] / a["uv"] if (a["uv"] and a["fans"] is not None) else None
    st = [(s["stay"], s.get("uv") or 1) for s in ss if s.get("stay") is not None]
    a["stay"] = (sum(v * w for v, w in st) / sum(w for _, w in st)) if st else None
    a["mean_stay"] = statistics.mean([v for v, _ in st]) if st else None
    a["mean_buyers"] = a["buyers"] / cnt("buyers") if a["buyers"] is not None and cnt("buyers") else None
    a["mean_explain"] = a["explain"] / cnt("explain") if a["explain"] is not None and cnt("explain") else None
    a["mean_gmv"] = a["gmv"] / cnt("gmv") if a["gmv"] is not None and cnt("gmv") else None
    return a


def find_issues(ss, ms, a):
    out = []

    def add(i, kind, what):
        level, rule = next((lv, ru) for nm, lv, ru, *_ in RULES if nm == kind)
        out.append({"i": i, "label": ss[i]["label"], "kind": kind, "name": kind,
                    "level": level, "rule": rule, "what": what})

    for i, (s, m) in enumerate(zip(ss, ms)):
        uv, conv, stay = s.get("uv"), m.get("conv"), s.get("stay")
        if uv is not None and conv is not None and a["mean_uv"] and a["conv"]:
            if uv >= a["mean_uv"] * 1.2 and conv < a["conv"] * 0.8:
                add(i, "场观高转化低",
                    f"场观 {uv:,.0f}（场均 {a['mean_uv']:,.0f} 的 {uv / a['mean_uv']:.1f} 倍），"
                    f"转化率 {fmt_pct(conv, 2)}（整体 {fmt_pct(a['conv'], 2)}，只有整体的 "
                    f"{conv / a['conv'] * 100:.0f}%）")
        if stay is not None and a["stay"] is not None:
            if stay < 60 or stay < a["stay"] * 0.7:
                add(i, "停留短",
                    f"平均停留 {stay:.0f} 秒（整体 {a['stay']:.0f} 秒），"
                    f"只够讲 {max(stay / 60, 0.1):.1f} 分钟")
        rr = m.get("refund_rate")
        if rr is not None and (rr > 0.15 or (a["refund_rate"] is not None and rr > a["refund_rate"] + 0.05)):
            add(i, "退款率高",
                f"退款率 {fmt_pct(rr)}（整体 {fmt_pct(a['refund_rate'])}），"
                f"退款 {fmt_num(s.get('refund'))} 元 / 成交 {fmt_num(s.get('gmv'))} 元")
        ex, by = s.get("explain"), s.get("buyers")
        if ex and by is not None and a["mean_explain"] and a["mean_buyers"]:
            if ex >= a["mean_explain"] * 1.2 and by < a["mean_buyers"] * 0.8:
                add(i, "讲解多成交少",
                    f"讲解 {ex:,.0f} 次（场均 {a['mean_explain']:,.0f} 次），成交人数 {by:,.0f}"
                    f"（场均 {a['mean_buyers']:,.0f} 人），每讲 1 次只成交 {by / ex:.1f} 人")
        uvv = m.get("uv_value")
        if uvv is not None and a["uv_value"] and uvv < a["uv_value"] * 0.7:
            add(i, "UV 价值低",
                f"UV 价值 {uvv:.2f} 元（整体 {a['uv_value']:.2f} 元，只有整体的 "
                f"{uvv / a['uv_value'] * 100:.0f}%）")
    return out


def grade(m, a, n_issues):
    if n_issues >= 2:
        return "差"
    if n_issues == 1:
        return "偏弱"
    if m.get("uv_value") is not None and a.get("uv_value") and m["uv_value"] >= a["uv_value"] * 1.05:
        return "好"
    return "一般"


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
    d.p("直播复盘报告", 20, "黑体", True, center=True, after=2)
    d.p(f"{ctx['period']}　｜　{ctx['n']} 场　｜　数据来源：{ctx['source']}", 9.5,
        color=(110, 110, 110), center=True, after=10)

    d.h("一、概览")
    for t in ctx["overview"]:
        d.p(t, 11, after=3)

    d.h("二、本场好坏")
    d.p(ctx["best_line"], 11, after=3)
    d.p(ctx["worst_line"], 11, after=3)
    d.p("逐场评价：", 11, "黑体", True, before=4)
    d.table(ctx["grade_head"], ctx["grade_rows"], [2.4, 2.9, 2.4, 2.4, 2.0, 1.8, 2.3])
    d.hint("评价口径：触发 2 条以上问题为「差」，1 条为「偏弱」，0 条且 UV 价值高于整体 5% 为「好」，"
           "其余为「一般」。只做描述，不做打分排名给人看。")

    d.h("三、问题定位")
    if ctx["issues"]:
        rows = [[x["label"], x["name"], x["what"], x["rule"]] for x in ctx["issues"]]
        d.table(["场次", "问题", "具体数据", "触发规则"], rows, [2.2, 2.6, 8.2, 3.2])
        d.p(f"共触发 {len(ctx['issues'])} 条，涉及 {ctx['bad_n']} 场、{len(ctx['by_kind'])} 类。按问题类型看：",
            11, before=4)
        for kind, hits in ctx["by_kind"]:
            item = next(x for x in RULES if x[0] == kind)
            d.p(f"{kind}（{len(hits)} 场：{'、'.join(hits)}）", 11, "黑体", True, before=6, after=2)
            d.p(item[3], 11, after=2)
            d.p("先查：" + "；".join(item[4]) + "。", 10, color=(90, 90, 90))
    else:
        d.p("这份数据没有触发任何问题规则：场观、转化率、停留、退款率、讲解和成交的关系都在正常范围内。"
            "这不代表没问题，只是从这几个数上看不出来——下一步补上流量来源、退款原因再复盘。", 11)

    d.h("四、下场动作")
    if ctx["by_kind"]:
        for kind, hits in ctx["by_kind"]:
            item = next(x for x in RULES if x[0] == kind)
            d.p(f"针对「{kind}」（{'、'.join(hits)}）：", 11, "黑体", True, before=6, after=2)
            for k, act in enumerate(item[5], 1):
                d.p(f"{k}. {act}", 11, after=2)
    d.p("不管有没有问题，下面这三件固定做：", 11, "黑体", True, before=6, after=2)
    for k, act in enumerate(GENERAL_ACTS, 1):
        d.p(f"{k}. {act}", 11, after=2)

    d.h("五、要补的数据")
    for t in ctx["todo"]:
        d.p("· " + t, 11, after=3)

    d.h("六、指标口径与公式")
    d.table(["指标", "公式", "注意点"], [[n, f, "；".join(nt[:2])] for n, f, nt in METRIC_DOCS],
            [3.4, 6.4, 6.4])
    d.p("汇总口径：", 11, "黑体", True, before=4, after=2)
    for n, f, why in AGG_DOCS:
        d.p(f"{n}：{f}", 10, after=1)
    d.p()
    d.hint(ctx["notes"])
    d.p()
    d.hint(DISCLAIM)
    d.save(out)


# ---------- Excel ----------

def report_xlsx(out, ss, ms, a, issues, cols):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter as col

    n = len(ss)
    wb = Workbook()
    ws = wb.active
    ws.title = "逐场指标"

    raw_defs = [("场次", "label", None), ("开播时间", "start_txt", None),
                ("时长(分钟)", "dur", "0.0"), ("场观", "uv", "#,##0"),
                ("峰值人数", "peak", "#,##0"), ("平均停留(秒)", "stay", "0"),
                ("新增粉丝", "fans", "#,##0"), ("成交人数", "buyers", "#,##0"),
                ("成交金额", "gmv", "#,##0"), ("订单数", "orders", "#,##0"),
                ("退款金额", "refund", "#,##0"), ("商品点击", "clicks", "#,##0"),
                ("讲解次数", "explain", "#,##0")]
    raw = []
    for t, k, f in raw_defs:
        if k == "label" or k in cols or (k == "start_txt" and "start" in cols):
            raw.append((t, k, f))
    letters = {}
    for i, (_, k, _) in enumerate(raw):
        letters["start" if k == "start_txt" else k] = col(i + 1)

    met = []
    if "uv" in letters and "buyers" in letters:
        met.append(("转化率", "0.00%", lambda r: f'=IFERROR({letters["buyers"]}{r}/{letters["uv"]}{r},"")'))
    if "uv" in letters and "gmv" in letters:
        met.append(("UV价值", "0.00", lambda r: f'=IFERROR({letters["gmv"]}{r}/{letters["uv"]}{r},"")'))
    if "gmv" in letters and ("buyers" in letters or "orders" in letters):
        b = letters.get("buyers") or letters.get("orders")
        met.append(("客单价", "0.0", lambda r: f'=IFERROR({letters["gmv"]}{r}/{b}{r},"")'))
    if "gmv" in letters and "refund" in letters:
        met.append(("退款率", "0.0%", lambda r: f'=IFERROR({letters["refund"]}{r}/{letters["gmv"]}{r},"")'))
    if "uv" in letters and "gmv" in letters:
        met.append(("GPM", "#,##0", lambda r: f'=IFERROR({letters["gmv"]}{r}/{letters["uv"]}{r}*1000,"")'))
    if "uv" in letters and "fans" in letters:
        met.append(("涨粉率", "0.0%", lambda r: f'=IFERROR({letters["fans"]}{r}/{letters["uv"]}{r},"")'))

    mlet = {t: col(len(raw) + i + 1) for i, (t, _, _) in enumerate(met)}
    comp = []
    for t in ("转化率", "UV价值"):
        if t in mlet:
            src = mlet[t]
            comp.append((f"{t}vs均值", "0.0%",
                         (lambda r, k=src: f'=IFERROR({k}{r}/{k}$' + '{MEAN}' + f'-1,"")')))
    if "stay" in letters and a["stay"]:
        comp.append(("平均停留vs均值", "0.0%",
                     lambda r: f'=IFERROR({letters["stay"]}{r}/{letters["stay"]}$'
                               + '{MEAN}' + f'-1,"")'))

    ncol = len(raw) + len(met) + len(comp) + 1
    MEAN = n + 3

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    head_row = [t for t, _, _ in raw] + [t for t, _, _ in met] + [t for t, _, _ in comp] + ["问题"]
    for j, h in enumerate(head_row, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28

    by_sess = {}
    for x in issues:
        by_sess.setdefault(x["i"], []).append(x["name"])

    fmts = [f for _, _, f in raw] + [f for _, f, _ in met] + [f for _, f, _ in comp] + [None]
    for i, s in enumerate(ss):
        r = i + 2
        for j, (t, k, _) in enumerate(raw, 1):
            ws.cell(r, j, s.get(k))
        for j, (t, f, fn) in enumerate(met, len(raw) + 1):
            ws.cell(r, j, fn(r).replace("{MEAN}", str(MEAN)))
        for j, (t, f, fn) in enumerate(comp, len(raw) + len(met) + 1):
            ws.cell(r, j, fn(r).replace("{MEAN}", str(MEAN)))
        ws.cell(r, ncol, "、".join(by_sess.get(i, [])) or "—")
        for j in range(1, ncol + 1):
            if fmts[j - 1]:
                ws.cell(r, j).number_format = fmts[j - 1]

    # 合计 / 加权行
    a_label = ws.cell(MEAN, 1, "全场合计（比率按加权算）")
    a_label.font = Font(bold=True)
    a_label.fill = PatternFill("solid", fgColor="F2F2F2")

    def rng(role):
        return f"{letters[role]}2:{letters[role]}{n + 1}"

    for j, (t, k, f) in enumerate(raw, 1):
        role = "start" if k == "start_txt" else k
        if role in ("label", "start"):
            continue
        if role == "stay" and "uv" in letters:
            v = f'=IFERROR(SUMPRODUCT({rng("stay")},{rng("uv")})/SUM({rng("uv")}),"")'
        elif role == "dur":
            v = f"=IFERROR(AVERAGE({rng('dur')}),\"\")"
        elif role == "peak":
            v = f"=IFERROR(AVERAGE({rng('peak')}),\"\")"
        else:
            v = f'=IFERROR(SUM({rng(role)}),"")'
        ws.cell(MEAN, j, v).number_format = f or "General"
    aov_base = "buyers" if "buyers" in letters else "orders"
    mean_formulas = {
        "转化率": lambda: f'=IFERROR(SUM({rng("buyers")})/SUM({rng("uv")}),"")',
        "UV价值": lambda: f'=IFERROR(SUM({rng("gmv")})/SUM({rng("uv")}),"")',
        "客单价": lambda: f'=IFERROR(SUM({rng("gmv")})/SUM({rng(aov_base)}),"")',
        "退款率": lambda: f'=IFERROR(SUM({rng("refund")})/SUM({rng("gmv")}),"")',
        "GPM": lambda: f'=IFERROR(SUM({rng("gmv")})/SUM({rng("uv")})*1000,"")',
        "涨粉率": lambda: f'=IFERROR(SUM({rng("fans")})/SUM({rng("uv")}),"")',
    }
    for j, (t, f, _) in enumerate(met, len(raw) + 1):
        ws.cell(MEAN, j, mean_formulas[t]()).number_format = f
    for j, (t, f, _) in enumerate(comp, len(raw) + len(met) + 1):
        ws.cell(MEAN, j, "—")
    ws.cell(MEAN, ncol, f"{len(issues)} 条")

    # 整列格式
    for j in range(1, ncol + 1):
        ws.cell(MEAN, j).font = Font(bold=True)
    widths = {"场次": 9, "开播时间": 17, "时长(分钟)": 11, "场观": 10, "峰值人数": 10,
              "平均停留(秒)": 12, "新增粉丝": 10, "成交人数": 10, "成交金额": 12,
              "订单数": 9, "退款金额": 11, "商品点击": 10, "讲解次数": 10,
              "转化率": 9, "UV价值": 9, "客单价": 9, "退款率": 9, "GPM": 10, "涨粉率": 9,
              "转化率vs均值": 12, "UV价值vs均值": 12, "平均停留vs均值": 14, "问题": 24}
    for j, h in enumerate(head_row, 1):
        ws.column_dimensions[col(j)].width = widths.get(h, 12)
    ws.freeze_panes = "B2"
    note = MEAN + 2
    ws.cell(note, 1, "公式：转化率=成交人数÷场观；UV价值=成交金额÷场观；客单价=成交金额÷成交人数；"
                     "退款率=退款金额÷成交金额；GPM=成交金额÷场观×1000；涨粉率=新增粉丝÷场观；"
                     "「vs均值」=本场 ÷ 全场合计行 − 1。改上面的数，下面自动重算。")
    ws.cell(note, 1).font = Font(size=9, color="808080")

    # 汇总对比
    ws2 = wb.create_sheet("汇总对比")
    head2 = ["指标", "全场（合计/加权）", "场均", "中位数", "最高（哪场）", "最低（哪场）", "公式"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)

    def hi_lo(vals, f):
        v = [(l, x) for l, x in vals if x is not None]
        if not v:
            return "—", "—"
        hi = max(v, key=lambda t: t[1])
        lo = min(v, key=lambda t: t[1])
        return f"{f(hi[1])}（{hi[0]}）", f"{f(lo[1])}（{lo[0]}）"

    def med(vals):
        v = [x for x in vals if x is not None]
        return statistics.median(v) if v else None

    def mean(vals):
        v = [x for x in vals if x is not None]
        return sum(v) / len(v) if v else None

    def pick(key, fn=None):
        """[(场次名, 该场这个指标的值)]，没有值的场次跳过"""
        out = []
        for s, m in zip(ss, ms):
            v = fn(m) if fn else s.get(key)
            if v is not None:
                out.append((s["label"], v))
        return out

    rows2 = [
        ("场观", a["uv"], a["mean_uv"], med([s.get("uv") for s in ss]),
         *hi_lo(pick("uv"), lambda x: fmt_num(x)), "总场观；场均=总场观÷场次数；对比用场均", "#,##0"),
        ("成交金额", a["gmv"], a["mean_gmv"], med([s.get("gmv") for s in ss]),
         *hi_lo(pick("gmv"), lambda x: fmt_num(x)), "Σ成交金额", "#,##0"),
        ("成交人数", a["buyers"], a["mean_buyers"], med([s.get("buyers") for s in ss]),
         *hi_lo(pick("buyers"), lambda x: fmt_num(x)), "Σ成交人数", "#,##0"),
        ("订单数", a["orders"], mean([s.get("orders") for s in ss]), med([s.get("orders") for s in ss]),
         *hi_lo(pick("orders"), lambda x: fmt_num(x)), "Σ订单数", "#,##0"),
        ("退款金额", a["refund"], mean([s.get("refund") for s in ss]), med([s.get("refund") for s in ss]),
         *hi_lo(pick("refund"), lambda x: fmt_num(x)), "Σ退款金额", "#,##0"),
        ("转化率", a["conv"], mean([m["conv"] for m in ms]), med([m["conv"] for m in ms]),
         *hi_lo(pick("conv", lambda m: m["conv"]), lambda x: fmt_pct(x, 2)),
         "成交人数÷场观（全场合计行是加权值）", "0.00%"),
        ("UV 价值", a["uv_value"], mean([m["uv_value"] for m in ms]), med([m["uv_value"] for m in ms]),
         *hi_lo(pick("uv_value", lambda m: m["uv_value"]), lambda x: f"{x:.2f}"),
         "成交金额÷场观（元/人）", "0.00"),
        ("客单价", a["aov"], mean([m["aov"] for m in ms]), med([m["aov"] for m in ms]),
         *hi_lo(pick("aov", lambda m: m["aov"]), lambda x: f"{x:,.0f}"),
         "成交金额÷成交人数（元）", "#,##0.0"),
        ("退款率", a["refund_rate"], mean([m["refund_rate"] for m in ms]),
         med([m["refund_rate"] for m in ms]),
         *hi_lo(pick("refund_rate", lambda m: m["refund_rate"]), lambda x: fmt_pct(x, 2)),
         "退款金额÷成交金额", "0.00%"),
        ("GPM", a["gpm"], mean([m["gpm"] for m in ms]), med([m["gpm"] for m in ms]),
         *hi_lo(pick("gpm", lambda m: m["gpm"]), lambda x: f"{x:,.0f}"),
         "成交金额÷场观×1000（元/千次观看）", "#,##0"),
        ("平均停留(秒)", a["stay"], a["mean_stay"], med([s.get("stay") for s in ss]),
         *hi_lo(pick("stay"), lambda x: f"{x:,.0f}"),
         "全场按场观加权；场均、中位数是各场简单值", "0"),
        ("涨粉率", a["fans_rate"], mean([m["fans_rate"] for m in ms]), med([m["fans_rate"] for m in ms]),
         *hi_lo(pick("fans_rate", lambda m: m["fans_rate"]), lambda x: fmt_pct(x, 2)),
         "新增粉丝÷场观", "0.00%"),
    ]
    for i, (name, tot_v, mean_v, med_v, hi, lo, formula, fmt) in enumerate(rows2, 2):
        ws2.cell(i, 1, name).font = Font(bold=True)
        for j, v in ((2, tot_v), (3, mean_v), (4, med_v)):
            c = ws2.cell(i, j, v)
            c.number_format = fmt
        ws2.cell(i, 5, hi)
        ws2.cell(i, 6, lo)
        ws2.cell(i, 7, formula)
    for j, w in enumerate([14, 16, 14, 14, 20, 20, 34], 1):
        ws2.column_dimensions[col(j)].width = w
    ws2.cell(len(rows2) + 3, 1,
             "说明：这一页是快照（数值），改数不会自动重算；要重算请重跑 review。").font = Font(size=9, color="808080")

    # 问题清单
    ws3 = wb.create_sheet("问题清单")
    head3 = ["场次", "问题", "具体数据", "触发规则", "级别", "第一条动作"]
    for j, h in enumerate(head3, 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, x in enumerate(issues, 2):
        item = next(r for r in RULES if r[0] == x["kind"])
        for j, v in enumerate([x["label"], x["name"], x["what"], x["rule"], x["level"], item[5][0]], 1):
            c = ws3.cell(i, j, v)
            c.alignment = Alignment(wrap_text=True, vertical="top")
    if not issues:
        ws3.cell(2, 1, "没有触发问题规则")
    for j, w in enumerate([10, 16, 56, 40, 8, 46], 1):
        ws3.column_dimensions[col(j)].width = w

    # 判定规则
    ws4 = wb.create_sheet("判定规则")
    head4 = ["规则", "条件", "级别", "为什么看这条", "先查什么"]
    for j, h in enumerate(head4, 1):
        c = ws4.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, (nm, lv, cond, why, checks, _) in enumerate(RULES, 2):
        for j, v in enumerate([nm, cond, lv, why, "；".join(checks)], 1):
            c = ws4.cell(i, j, v)
            c.alignment = Alignment(wrap_text=True, vertical="top")
    for j, w in enumerate([16, 42, 8, 56, 52], 1):
        ws4.column_dimensions[col(j)].width = w

    # 指标公式
    ws5 = wb.create_sheet("指标公式")
    head5 = ["指标", "公式", "注意点"]
    for j, h in enumerate(head5, 1):
        c = ws5.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, (nm, f, notes) in enumerate(METRIC_DOCS, 2):
        ws5.cell(i, 1, nm).font = Font(bold=True)
        ws5.cell(i, 2, f)
        ws5.cell(i, 3, "；".join(notes))
        for j in (2, 3):
            ws5.cell(i, j).alignment = Alignment(wrap_text=True, vertical="top")
    r = len(METRIC_DOCS) + 3
    ws5.cell(r, 1, "汇总口径").font = Font(bold=True)
    for k, (nm, f, why) in enumerate(AGG_DOCS, 1):
        ws5.cell(r + k, 1, nm)
        ws5.cell(r + k, 2, f)
        ws5.cell(r + k, 3, why)
    for j, w in enumerate([16, 58, 60], 1):
        ws5.column_dimensions[col(j)].width = w

    wb.save(str(out))


# ---------- 命令 ----------

def load(f):
    rows, sheet = read_rows(f)
    hrow, cols = find_header(rows)
    if hrow is None or not cols:
        raise hk.UserError("没找到表头：第一行写列名（场次、开播时间、场观、成交人数、成交金额）")
    headers = rows[hrow]
    units = {r: unit_of(headers[i]) for r, i in cols.items() if r in NUM_ROLES}
    dur_hint = 60.0 if ("dur" in cols and re.search(r"小时|h", str(headers[cols["dur"]]), re.I)) else 1.0
    stay_hint = 60.0 if ("stay" in cols and "分" in str(headers[cols["stay"]])) else 1.0
    ss, bad_time = parse_sessions(rows, hrow, cols, units, dur_hint, stay_hint)
    return {"rows": rows, "sheet": sheet, "hrow": hrow, "cols": cols, "headers": headers,
            "sessions": ss, "bad_time": bad_time, "f": f}


def cmd_review(a):
    f = hk.need_file(a.file)
    if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv", ".xls"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；老的 .xls 先用 Excel 另存为 .xlsx")
    d = load(f)
    ss, cols = d["sessions"], d["cols"]
    if "uv" not in cols and "gmv" not in cols:
        raise hk.UserError("没认出「场观」和「成交金额」，算不了指标：表头里加这两列"
                           "（写「场观」「观看人数」「UV」和「成交金额」「GMV」「销售额」都行）")
    if len(ss) < 1:
        raise hk.UserError("表里没有读到场次数据：确认数据在表头下面，一行一场")

    ms = [metrics(s) for s in ss]
    a_ = summarize(ss, ms)
    issues = find_issues(ss, ms, a_)
    grades = [grade(m, a_, len([x for x in issues if x["i"] == i])) for i, m in enumerate(ms)]
    by_label = {s["label"]: i for i, s in enumerate(ss)}

    print(f"读表：{f.name}（sheet：{d['sheet']}，表头第 {d['hrow'] + 1} 行，数据 {len(ss)} 场）")
    print("认出的列：" + "　".join(f"{ROLE_NAME[r]}={d['headers'][cols[r]]}" for r in DISPLAY if r in cols))
    miss = [ROLE_NAME[r] for r in DISPLAY if r not in cols]
    if miss:
        print("没认出的列：" + "、".join(miss) + "（对应的指标不出，报告里会说明）")
    if d["bad_time"]:
        print(f"⚠ {len(d['bad_time'])} 行开播时间认不出（第 "
              f"{'、'.join(str(x[0]) for x in d['bad_time'][:5])} 行），这些场次用「场次」列定位")
    print()

    head = ["场次", "开播", "场观", "成交金额", "转化率", "UV价值", "客单价", "退款率", "GPM",
            "停留", "涨粉率", "评价"]
    rows = []
    for s, m, g in zip(ss, ms, grades):
        rows.append([s["label"], s.get("start_txt", "—"), fmt_num(s.get("uv")),
                     fmt_money(s.get("gmv")), fmt_pct(m["conv"], 2),
                     "—" if m["uv_value"] is None else f"{m['uv_value']:.2f} 元",
                     fmt_num(m["aov"], 1), fmt_pct(m["refund_rate"]),
                     fmt_num(m["gpm"]), f"{s['stay']:.0f} 秒" if s.get("stay") is not None else "—",
                     fmt_pct(m["fans_rate"], 2), g])
    print_table(head, rows)
    print()

    print(f"全场合计：场观 {fmt_num(a_['uv'])}，成交 {fmt_money(a_['gmv'])}，"
          f"成交人数 {fmt_num(a_['buyers'])}，转化率 {fmt_pct(a_['conv'], 2)}，"
          f"UV 价值 {fmt_uvv(a_['uv_value'])}，GPM {fmt_num(a_['gpm'])}，"
          f"退款率 {fmt_pct(a_['refund_rate'])}，平均停留 {fmt_sec(a_['stay'])}")
    print()

    if issues:
        print(f"问题定位：命中 {len(issues)} 条，涉及 {len({x['i'] for x in issues})} 场")
        for x in issues:
            print(f"  {x['level'] == '高' and '✘' or '⚠'} {x['label']}　{x['name']}：{x['what']}")
    else:
        print("问题定位：5 条规则都没触发。")
    print()

    # 报告
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(out_dir / "直播复盘表.xlsx")
    docx = hk.new_path(out_dir / "复盘报告.docx")
    report_xlsx(xlsx, ss, ms, a_, issues, cols)

    starts = [s["start"] for s in ss if s.get("start")]
    period = (f"{fmt_start(min(starts))} 至 {fmt_start(max(starts))}" if starts
              else f"{len(ss)} 场（表里没有可用的开播时间）")
    seen_kinds = list(dict.fromkeys(x["kind"] for x in issues))
    by_kind = [(k, [x["label"] for x in issues if x["kind"] == k]) for k in seen_kinds]

    best_i = min(range(len(ss)), key=lambda i: (grades[i] != "好", -(ms[i].get("uv_value") or -1)))
    worst_i = min(range(len(ss)), key=lambda i: (grades[i] != "差", ms[i].get("uv_value") or 1e18))
    b, w = ss[best_i], ss[worst_i]

    def desc(i):
        s, m = ss[i], ms[i]
        bits = []
        if m["conv"] is not None:
            bits.append(f"转化率 {fmt_pct(m['conv'], 2)}（整体 {fmt_pct(a_['conv'], 2)}）")
        if m["uv_value"] is not None:
            bits.append(f"UV 价值 {fmt_uvv(m['uv_value'])}（整体 {fmt_uvv(a_['uv_value'])}）")
        if m["refund_rate"] is not None:
            bits.append(f"退款率 {fmt_pct(m['refund_rate'])}")
        return "，".join(bits) or "数据不全，只能看场观"

    overview = [
        f"本批 {len(ss)} 场，{period}。场观合计 {fmt_num(a_['uv'])} 人次，场均 "
        f"{fmt_num(a_['mean_uv'])} 人次。",
        f"成交金额合计 {fmt_money(a_['gmv'])}，成交人数 {fmt_num(a_['buyers'])} 人，订单 "
        f"{fmt_num(a_['orders'])} 单；UV 价值 {fmt_uvv(a_['uv_value'])}，GPM "
        f"{fmt_num(a_['gpm'])} 元（每千次观看带来多少成交）。",
        f"整体转化率 {fmt_pct(a_['conv'], 2)}，客单价 {fmt_num(a_['aov'], 1)} 元，退款率 "
        f"{fmt_pct(a_['refund_rate'])}，平均停留 {fmt_sec(a_['stay'])}（按场观加权），"
        f"涨粉率 {fmt_pct(a_['fans_rate'], 2)}。",
        f"一句话：最该先改的是「{w['label']}」（{desc(worst_i)}），最值得照抄的是「{b['label']}」"
        f"（{desc(best_i)}）；"
        + (f"共触发 {len(issues)} 条问题，涉及 {len({x['i'] for x in issues})} 场、{len(by_kind)} 类。"
           if issues else "5 条问题规则都没有触发。"),
    ]

    todo = []
    if "start" not in cols:
        todo.append("加一列「开播时间」：每周几、几点开播的效果差很多，没有时间就做不了时段对比。")
    if "refund" not in cols:
        todo.append("加一列「退款金额」：退款率是直播最容易被忽略的指标，卖得多退得多等于白干。")
    if "stay" not in cols:
        todo.append("加一列「平均停留（秒）」：停留是转化的前提，没有它只能看结果，看不出过程。")
    if "explain" not in cols:
        todo.append("加一列「讲解次数」：才能算「每讲 1 次成交多少人」，判断讲品效率。")
    if "clicks" not in cols:
        todo.append("加一列「商品点击」：能算出点击率，把「没人买」拆成「没人点」还是「点了不买」。")
    if "fans" not in cols:
        todo.append("加一列「新增粉丝」：涨粉率反映这场有没有沉淀人。")
    todo += [
        "流量来源拆分（自然推荐 / 付费投放 / 关注 / 私域）：场观高但转化低的场次，先看流量结构。",
        "商品维度的数据（每个品讲了几次、点击多少、成交多少）：现在的指标是整场的，没法定位到品。",
        "投放消耗和投产比：UV 价值要和花了多少钱一起看，否则不知道是赚是亏。",
        "退款原因：尺码、色差、质量问题、物流慢，分清楚才知道改什么。",
        "下一场开播前，把「要改的那一个点」写进复盘表备注，播完对照看有没有改到。",
    ]
    if not issues:
        todo.insert(0, "这次没有触发的规则，加一列「商品点击」和「流量来源」，才能把问题拆得更细。")

    notes = (f"数据来自 {f.name} 的「{d['sheet']}」表，共 {len(ss)} 场；"
             f"没认出的列：{'、'.join(ROLE_NAME[r] for r in DISPLAY if r not in cols) or '无'}。")
    ctx = {
        "period": period, "n": len(ss), "source": f.name, "overview": overview,
        "best_line": f"最好的是「{b['label']}」：{desc(best_i)}。",
        "worst_line": f"最差的是「{w['label']}」：{desc(worst_i)}。",
        "grade_head": ["场次", "开播", "场观", "成交金额", "转化率", "UV价值", "评价"],
        "grade_rows": [[s["label"], s.get("start_txt", "—"), fmt_num(s.get("uv")),
                        fmt_money(s.get("gmv")), fmt_pct(m["conv"], 2),
                        "—" if m["uv_value"] is None else f"{m['uv_value']:.2f}", g]
                       for s, m, g in zip(ss, ms, grades)],
        "issues": issues, "by_kind": by_kind,
        "bad_n": len({x["i"] for x in issues}),
        "todo": todo, "notes": notes,
    }
    report_docx(docx, ctx)

    print(f"已存：{xlsx}")
    print(f"已存：{docx}")
    print("接着可以：把 复盘报告.docx 交给 hopkit-report-ppt 做成汇报 PPT；"
          "要图表、封面就用 hopkit-imagegen（收费，先报价）。")
    return 0


def cmd_check(a):
    f = hk.need_file(a.file)
    if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv", ".xls"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；老的 .xls 先用 Excel 另存为 .xlsx")
    d = load(f)
    rows, hrow, cols, ss = d["rows"], d["hrow"], d["cols"], d["sessions"]
    headers = d["headers"]
    print(f"检查：{f.name}（sheet：{d['sheet']}，表头第 {hrow + 1} 行，数据 {len(ss)} 场）")
    print("认出的列：" + ("　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in DISPLAY if r in cols)
                          or "一列都没认出来"))
    print()
    issues = []

    if hrow > 0:
        print(f"· 表头在第 {hrow + 1} 行，前面 {hrow} 行当作标题跳过了；两行表头合成一行更稳。\n")

    for role, lv, why, fix in (
            ("uv", "✘", "没认出「场观」列：转化率、UV 价值、GPM、涨粉率全都算不了",
             "加一列，表头写「场观」「观看人数」「观看人次」「UV」之一。"),
            ("gmv", "✘", "没认出「成交金额」列：UV 价值、客单价、GPM、退款率全都算不了",
             "加一列，表头写「成交金额」「GMV」「销售额」「成交额」之一。"),
            ("buyers", "⚠", "没认出「成交人数」列：转化率和客单价算不了（客单价会退化成按订单算）",
             "加一列，表头写「成交人数」「买家数」「成交用户数」之一。"),
            ("start", "⚠", "没认出「开播时间」列：做不了时段对比，也查不了时间填错的行",
             "加一列，写 2025-11-03 19:30 这种格式；至少要有月日和时分。"),
            ("stay", "⚠", "没认出「平均停留」列：规则二「停留短」用不上",
             "加一列，表头写「平均停留（秒）」或「平均停留」；写成 118 或 1分58秒 都行。"),
            ("refund", "⚠", "没认出「退款金额」列：退款率算不了，规则三用不上",
             "加一列，表头写「退款金额」；用金额不用单数。"),
            ("explain", "⚠", "没认出「讲解次数」列：规则四「讲解多成交少」用不上",
             "加一列，表头写「讲解次数」，填这场一共讲了多少次品。")):
        if role not in cols:
            issues.append((lv, why, fix))
    if "session" not in cols:
        issues.append(("·", "没认出「场次」列，按行号叫第 N 场",
                       "加一列「场次」，写 1、2、3 或「11-03 晚场」都行，复盘时对得上账。"))

    # 空值 / 非数字
    data_rows = [i for i in range(hrow + 1, len(rows))
                 if rows[i] and any(c is not None and str(c).strip() != "" for c in rows[i])]
    for role in DISPLAY:
        if role not in cols:
            continue
        i = cols[role]
        blank, nonnum = [], []
        for rn in data_rows:
            r = rows[rn]
            cell = r[i] if i < len(r) else None
            if cell is None or str(cell).strip() == "":
                blank.append(rn + 1)
            elif role not in ("session", "start") and to_num(cell) is None:
                if role == "stay" and parse_seconds(cell) is not None:
                    continue
                if role == "dur" and parse_duration(cell) is not None:
                    continue
                nonnum.append((rn + 1, str(cell)[:12]))
        if blank:
            issues.append(("⚠", f"{ROLE_NAME[role]}列有 {len(blank)} 个空格子（第 "
                                 f"{'、'.join(str(x) for x in blank[:5])}{' 等' if len(blank) > 5 else ''} 行）",
                           "补上原数；确实没有的写 0 并在备注里说明，别留空——空着这一项指标就算不出来。"))
        if nonnum:
            issues.append(("✘" if role in ("uv", "gmv", "buyers") else "⚠",
                           f"{ROLE_NAME[role]}列有 {len(nonnum)} 个不是数字（第 "
                           f"{'、'.join(str(x[0]) for x in nonnum[:5])} 行，如「{nonnum[0][1]}」）",
                           "去掉「元」「万」「，」「—」这些字符，只留数字；负数写 -1200 或 (1200)。"))

    # 负值
    neg = [(s["label"], k, s[k]) for s in ss for k in ("uv", "gmv", "buyers", "refund")
           if s.get(k) is not None and s[k] < 0]
    if neg:
        l, k, v = neg[0]
        issues.append(("✘", f"{len(neg)} 处负值（如 {l} 的{ROLE_NAME[k]} {fmt_num(v)}）",
                       "场观、成交金额、成交人数、退款金额都不应该是负数。退货冲减要单独记一行并写明原因，"
                       "直接写成负数会让 UV 价值、客单价、退款率全部变味（甚至出现负的 UV 价值）。"))

    # 场观为 0
    zero = [s["label"] for s in ss if s.get("uv") == 0]
    if zero:
        issues.append(("✘", f"{len(zero)} 场场观是 0：{'、'.join(zero[:6])}",
                       "转化率、UV 价值、GPM 的分母都是场观，0 会让这些指标变成空。"
                       "确认是真的没开播，还是数据没导出来；没开播的行删掉。"))

    # 退款大于成交金额
    bad_ref = [(s["label"], s.get("refund"), s.get("gmv")) for s in ss
               if s.get("refund") is not None and s.get("gmv") is not None and s["refund"] > s["gmv"]]
    if bad_ref:
        l, rf, gm = bad_ref[0]
        issues.append(("✘", f"{len(bad_ref)} 场退款金额大于成交金额（如 {l}：退款 {fmt_num(rf)} > 成交 {fmt_num(gm)}）",
                       "多半是三种情况：退款记成了累计值、把其他场次的退款算进来了、或者成交金额漏了。"
                       "退款率超过 100% 在业务上说不通，先按平台后台的「本场成交 / 本场退款」重新对一遍。"))

    # 时间认不出
    if d["bad_time"]:
        b = d["bad_time"]
        issues.append(("⚠", f"开播时间有 {len(b)} 行认不出（第 {'、'.join(str(x[0]) for x in b[:5])} 行，"
                             f"如「{b[0][1]}」）",
                       "统一成 2025-11-03 19:30（年月日 时:分）；只有月日的写成 11-03 19:30 也认。"
                       "认不出的行照样算指标，只是排不了时段、找不到是哪一场。"))

    # 场次重复
    seen, dup = {}, []
    for s in ss:
        if s["label"] in seen:
            dup.append(s["label"])
        seen[s["label"]] = 1
    if dup:
        issues.append(("⚠", f"场次重复：{'、'.join(dup[:6])}",
                       "同一场次出现两次会把两行的数分开算，总场观和 GMV 就对不上。"
                       "确认是不是分主播、分渠道导出的两段，是的话合成一行再跑。"))

    # 数值合理性
    uvs = [s["uv"] for s in ss if s.get("uv") is not None]
    if uvs:
        med = statistics.median(uvs)
        if 0 < med < 200:
            issues.append(("⚠", f"场观的中位数只有 {med:,.0f}，像是按「万」或「千」记的",
                           "如果单位是万，把表头改成「场观（万）」，技能会自动乘 10000；不改会小一万倍。"))
        p = [(s["label"], s["peak"], s["uv"]) for s in ss
             if s.get("peak") is not None and s.get("uv") and s["peak"] > s["uv"]]
        if p:
            issues.append(("⚠", f"{len(p)} 场峰值人数大于场观（如 {p[0][0]}：峰值 {fmt_num(p[0][1])} > 场观 {fmt_num(p[0][2])}）",
                           "峰值是同时在线，场观是累计人数，峰值不可能大于场观——多半是两列填反了，或者场观填成了新增观看。"))
    durs = [s["dur"] for s in ss if s.get("dur") is not None]
    if durs and statistics.median(durs) < 10:
        issues.append(("⚠", f"直播时长中位数只有 {statistics.median(durs):.1f} 分钟",
                       "看着像按小时记的（3.5 = 3.5 小时）。表头改成「直播时长（小时）」会自动乘 60；"
                       "不改的话时长会小 60 倍。"))
    gms = [(s["label"], s.get("gmv"), s.get("buyers")) for s in ss
           if s.get("gmv") is not None and s.get("buyers") and s["gmv"] / s["buyers"] < 1]
    if gms:
        issues.append(("⚠", f"{len(gms)} 场客单价不到 1 元（如 {gms[0][0]}）",
                       "成交金额可能按「万元」记的，或者成交人数填成了订单数、场观。对着平台后台核一下量级。"))

    for lv, title, fix in issues:
        print(f"{lv} {title}")
        print(f"   怎么补：{fix}\n")
    if not issues:
        print("✔ 没查出明显问题，可以直接 review。")
    else:
        n_bad = sum(1 for x in issues if x[0] == "✘")
        print(f"共 {len(issues)} 条：✘ {n_bad} 条必须先改，其余留意。改完再跑：review {f.name}")
    return 0


SAMPLE = [
    (1, "2025-11-03 19:30", 210, 26000, 610, 118, 220, 610, 62800, 680, 4400, 5200, 18, "常规晚场"),
    (2, "2025-11-08 20:00", 240, 46000, 970, 104, 300, 430, 90300, 510, 6100, 8300, 32,
     "投了 2 万流量，场观翻倍，但转化只有 0.93%，讲了很多次也没出单"),
    (3, "2025-11-13 19:30", 195, 24000, 580, 125, 205, 590, 61300, 640, 3900, 4900, 17, "常规晚场"),
    (4, "2025-11-18 20:00", 225, 31000, 700, 132, 260, 780, 82600, 840, 5000, 6100, 20, "新品专场"),
    (5, "2025-11-23 19:00", 180, 36000, 760, 52, 180, 430, 45200, 470, 13600, 3900, 19,
     "尺码问题集中退款，停留只有 52 秒，开场没钩子"),
    (6, "2025-11-28 20:00", 220, 27000, 640, 121, 235, 650, 68400, 700, 4600, 5400, 19, "老客专场"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "直播示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "直播数据"
    ws["A1"] = "示例直播间 2025 年 11 月场次数据（数字是编的，只用来试 review / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["场次", "开播时间", "直播时长(分钟)", "场观", "峰值人数", "平均停留(秒)", "新增粉丝",
            "成交人数", "成交金额", "订单数", "退款金额", "商品点击", "讲解次数", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j in (4, 5, 7, 8, 9, 10, 11, 12, 13):
                c.number_format = "#,##0"
    for j, w in enumerate([7, 18, 14, 9, 10, 13, 10, 10, 11, 9, 11, 10, 10, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(out))
    print(f"已存：{out}")
    print("这份示例里故意留了 2 场问题数据，用来试 review 能不能找出来：")
    print("  · 第 2 场：场观 46,000（场均 1.5 倍），转化只有 0.93%，讲解 32 次也没出单"
          " → 触发「场观高转化低」「讲解多成交少」")
    print("  · 第 5 场：停留 52 秒、退款率 30%、UV 价值只有全场 58%"
          " → 触发「停留短」「退款率高」「UV 价值低」")
    print("\n接着跑：review 直播示例.xlsx　和　check 直播示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读 Excel、能写复盘表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写复盘报告")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="lr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("review", help="读直播场次数据，出复盘表和复盘报告")
    c.add_argument("file")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="数据检查：缺列、非数字、场观为 0、退款大于成交、时间认不出")
    c.add_argument("file")
    c = s.add_parser("sample", help="造一份 6 场的示例直播数据")
    c.add_argument("--out")
    return hk.run(p, {"review": cmd_review, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
